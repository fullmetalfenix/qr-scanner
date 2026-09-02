import { Router } from 'express';
import { validateToken } from '../models/qrToken.js';
import { createSubmission, updateSubmissionStatus, getSubmissionById, SubmissionStatus } from '../models/submission.js';
import { getCompanyById } from '../models/company.js';
import { uploadMiddleware, uploadMultipleMiddleware } from '../middleware/upload.js';
import { extractTextFromImage, analyzeMixedPallet } from '../services/ocr.js';
import { syncIntakeToMicrosoftGraph } from '../services/microsoftGraph.js';
import { config } from '../config.js';
import { mkdirSync } from 'fs';

const NOT_VISIBLE = 'Not Visible';

// Ensure uploads directory exists at startup
mkdirSync('uploads', { recursive: true });

const router = Router();

// GET /intake/:token — serve the mobile intake page
router.get('/:token', (req, res) => {
  const { valid, reason, record } = validateToken(req.params.token);
  if (!valid) {
    return res.status(401).send(invalidPage(reason));
  }
  const company = getCompanyById(record.companyId);
  const requestedFlow = typeof req.query?.flow === 'string' ? req.query.flow.toLowerCase() : '';
  const initialFlow = requestedFlow === 'label' || requestedFlow === 'mixed'
    ? requestedFlow
    : 'fork';
  res.set('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
  res.set('Pragma', 'no-cache');
  res.set('Expires', '0');
  res.set('Surrogate-Control', 'no-store');
  res.send(intakePage(req.params.token, company?.name ?? 'Unknown', initialFlow));
});

// POST /intake/:token/upload — store image, run OCR, return extracted text
router.post('/:token/upload', (req, res) => {
  const { valid, reason, record } = validateToken(req.params.token);
  if (!valid) return res.status(401).json({ error: 'Invalid or expired token', reason });

  uploadMiddleware(req, res, async (err) => {
    if (err) {
      const status = err.message?.includes('Unsupported') ? 415 : 400;
      return res.status(status).json({ error: err.message });
    }
    if (!req.file) {
      return res.status(400).json({ error: 'No image file provided' });
    }

    const company = getCompanyById(record.companyId);
    const submission = createSubmission({
      companyId: record.companyId,
      token: req.params.token,
      imagePath: req.file.path,
    });

    // Run OCR — surface errors clearly so the client can offer retry
    let ocrText = '';
    let extractedFields = emptyExtractedFields();
    let ocrError = null;
    try {
      const extraction = await extractTextFromImage(req.file.path);
      ocrText = extraction.rawText ?? '';
      extractedFields = normalizeExtractedFields(extraction.extractedFields, ocrText);
      updateSubmissionStatus(submission.id, SubmissionStatus.OCR_PROCESSED, {
        ocrText,
        extractedFields,
      });
    } catch (e) {
      ocrError = e.message;
      // Status stays CREATED — user can correct text manually or retry OCR
    }

    res.status(201).json({
      submissionId: submission.id,
      companyName: company?.name ?? 'Unknown',
      imageUrl: toPublicUploadPath(req.file.path),
      ocrText,
      extractedFields,
      ocrError,  // null on success
    });
  });
});

// POST /intake/:token/confirm/:submissionId — save confirmed text, advance status
router.post('/:token/confirm/:submissionId', async (req, res) => {
  const { valid, reason, record } = validateToken(req.params.token);
  if (!valid) return res.status(401).json({ error: 'Invalid or expired token', reason });

  const submission = getSubmissionById(req.params.submissionId);
  if (!submission) return res.status(404).json({ error: 'Submission not found' });
  if (submission.token !== req.params.token) return res.status(403).json({ error: 'Token mismatch' });

  const confirmedText = typeof req.body?.confirmedText === 'string'
    ? req.body.confirmedText.trim()
    : '';
  const confirmedFields = sanitizeConfirmedFields(req.body?.confirmedFields, confirmedText || submission.ocrText);
  const company = getCompanyById(record.companyId);
  const companyName = company?.name ?? 'Unknown';
  const quantity = typeof req.body?.quantity === 'string' ? req.body.quantity.trim() : '';
  const additionalNotes = typeof req.body?.additionalNotes === 'string' ? req.body.additionalNotes.trim() : '';

  if (!confirmedText && !req.body?.confirmedFields) {
    return res.status(400).json({ error: 'Provide confirmed fields to confirm the OCR result' });
  }
  if (!quantity) {
    return res.status(400).json({ error: 'Quantity is required' });
  }

  const updated = updateSubmissionStatus(submission.id, SubmissionStatus.SENT_TO_SUPERVISOR, {
    ocrText: confirmedFields.additionalInformation === NOT_VISIBLE
      ? (confirmedText || submission.ocrText)
      : confirmedFields.additionalInformation,
    confirmedFields,
    companyName: companyName || null,
    quantity: quantity || null,
    additionalNotes: additionalNotes || null,
  });

  try {
    const fields = buildUniformIntakeFields({
      company,
      status: updated.status,
      confirmedFields,
      quantity,
      additionalNotes,
    });

    await syncIntakeToMicrosoftGraph({
      fields,
      photoAttachments: submission.imagePath
        ? [{
            diskPath: submission.imagePath,
            fileName: `uniform-${updated.id}${fileExtension(submission.imagePath)}`,
          }]
        : [],
    });
  } catch (error) {
    return res.status(502).json({ error: error?.message ?? 'SharePoint sync failed' });
  }

  res.json({
    submissionId: updated.id,
    status: updated.status,
    confirmedFields: updated.confirmedFields,
    sent: true,
    message: 'Sent for confirmation',
  });
});

// POST /intake/:token/mixed-submit — send final mixed intake payload to SharePoint list
router.post('/:token/mixed-submit', (req, res) => {
  const { valid, reason, record } = validateToken(req.params.token);
  if (!valid) return res.status(401).json({ error: 'Invalid or expired token', reason });

  uploadMultipleMiddleware(req, res, async (err) => {
    if (err) {
      const status = err.message?.includes('Unsupported') ? 415 : 400;
      return res.status(status).json({ error: err.message });
    }

    const company = getCompanyById(record.companyId);
    const companyName = company?.name ?? 'Unknown';
    const summary = typeof req.body?.summary === 'string' ? req.body.summary.trim() : '';
    const additionalNotes = typeof req.body?.additionalNotes === 'string' ? req.body.additionalNotes.trim() : '';
    const quantity = typeof req.body?.quantity === 'string' ? req.body.quantity.trim() : '';
    const csvText = typeof req.body?.csvText === 'string' ? req.body.csvText : '';
    const rows = parseMixedRows(req.body?.rowsJson);
    const sourceImageLinks = Array.isArray(req.files)
      ? req.files.map(file => toPublicUploadPath(file.path)).filter(Boolean).join('\n')
      : '';

    if (!summary) {
      return res.status(400).json({ error: 'Summary is required' });
    }
    if (!rows.length) {
      return res.status(400).json({ error: 'At least one mixed item row is required' });
    }
    if (!req.files || req.files.length === 0) {
      return res.status(400).json({ error: 'At least one image is required' });
    }

    try {
      const fields = buildMixedIntakeFields({
        company,
        companyName,
        status: SubmissionStatus.SENT_TO_SUPERVISOR,
        summary,
        rows,
        quantity,
        additionalNotes,
        csvText,
        sourceImageLinks,
        photoCount: req.files.length,
      });

      const submissionId = `mixed-${Date.now()}`;
      const syncResult = await syncIntakeToMicrosoftGraph({
        fields,
        photoAttachments: req.files.map((file, index) => ({
          diskPath: file.path,
          fileName: `mixed-${submissionId}-${index + 1}${fileExtension(file.originalname || file.path)}`,
          contentType: file.mimetype,
        })),
        csvAttachment: csvText
          ? {
              fileName: `mixed-${submissionId}.csv`,
              content: csvText,
            }
          : null,
      });

      res.json({
        sent: true,
        status: SubmissionStatus.SENT_TO_SUPERVISOR,
        listItemId: syncResult.listItemId,
      });
    } catch (error) {
      res.status(502).json({ error: error?.message ?? 'SharePoint sync failed' });
    }
  });
});

// POST /intake/:token/mixed-pallet — accept up to 10 images, run Gemini mixed-pallet analysis
router.post('/:token/mixed-pallet', (req, res) => {
  const { valid, reason } = validateToken(req.params.token);
  if (!valid) return res.status(401).json({ error: 'Invalid or expired token', reason });

  uploadMultipleMiddleware(req, res, async (err) => {
    if (err) {
      const status = err.message?.includes('Unsupported') ? 415 : 400;
      return res.status(status).json({ error: err.message });
    }
    if (!req.files || req.files.length === 0) {
      return res.status(400).json({ error: 'No image files provided' });
    }

    try {
      const imagePaths = req.files.map(f => f.path);
      const result = await analyzeMixedPallet(imagePaths);
      res.json(result);
    } catch (e) {
      res.status(502).json({ error: e.message });
    }
  });
});

// POST /intake/:token/retry-ocr/:submissionId — re-run OCR on an already-stored image
router.post('/:token/retry-ocr/:submissionId', async (req, res) => {
  const { valid, reason } = validateToken(req.params.token);
  if (!valid) return res.status(401).json({ error: 'Invalid or expired token', reason });

  const submission = getSubmissionById(req.params.submissionId);
  if (!submission) return res.status(404).json({ error: 'Submission not found' });
  if (submission.token !== req.params.token) return res.status(403).json({ error: 'Token mismatch' });
  if (!submission.imagePath) return res.status(400).json({ error: 'No image on record' });

  try {
    const extraction = await extractTextFromImage(submission.imagePath);
    const ocrText = extraction.rawText ?? '';
    const extractedFields = normalizeExtractedFields(extraction.extractedFields, ocrText);
    updateSubmissionStatus(submission.id, SubmissionStatus.OCR_PROCESSED, { ocrText, extractedFields });
    const company = getCompanyById(submission.companyId);
    res.json({
      submissionId: submission.id,
      companyName: company?.name ?? 'Unknown',
      imageUrl: toPublicUploadPath(submission.imagePath),
      ocrText,
      extractedFields,
      ocrError: null,
    });
  } catch (e) {
    res.status(502).json({
      submissionId: submission.id,
      companyName: getCompanyById(submission.companyId)?.name ?? 'Unknown',
      imageUrl: toPublicUploadPath(submission.imagePath),
      ocrText: '',
      extractedFields: emptyExtractedFields(),
      ocrError: e.message,
    });
  }
});

export default router;

function emptyExtractedFields() {
  return {
    expirationDate: NOT_VISIBLE,
    expirationDateRaw: NOT_VISIBLE,
    lotNumber: NOT_VISIBLE,
    serialNumber: NOT_VISIBLE,
    modelNumber: NOT_VISIBLE,
    manufacturer: NOT_VISIBLE,
    additionalInformation: NOT_VISIBLE,
    rawOcrText: NOT_VISIBLE,
  };
}

function normalizeExtractedFields(fields, rawText = '') {
  const fallback = emptyExtractedFields();
  if (!fields || typeof fields !== 'object') {
    return {
      ...fallback,
      rawOcrText: rawText?.trim() || NOT_VISIBLE,
    };
  }

  return {
    expirationDate: normalizeVisibleString(fields.expirationDate),
    expirationDateRaw: normalizeVisibleString(fields.expirationDateRaw ?? fields.expirationRaw),
    lotNumber: normalizeVisibleString(fields.lotNumber),
    serialNumber: normalizeVisibleString(fields.serialNumber),
    modelNumber: normalizeVisibleString(fields.modelNumber),
    manufacturer: normalizeVisibleString(fields.manufacturer),
    additionalInformation: normalizeVisibleString(fields.additionalInformation ?? fields.rawOcrText ?? rawText),
    rawOcrText: normalizeVisibleString(fields.rawOcrText ?? fields.additionalInformation ?? rawText),
  };
}

function sanitizeConfirmedFields(value, fallbackRawOcrText = '') {
  const normalized = normalizeExtractedFields(value, fallbackRawOcrText);
  const normalizedExpiration = normalized.expirationDate === NOT_VISIBLE
    ? null
    : normalizeDateToIso(normalized.expirationDate);
  const normalizedExpirationRaw = normalized.expirationDateRaw === NOT_VISIBLE
    ? null
    : normalized.expirationDateRaw;

  return {
    expirationDate: normalizedExpiration ?? (normalized.expirationDate === NOT_VISIBLE ? NOT_VISIBLE : normalized.expirationDate),
    expirationDateRaw: normalizedExpirationRaw ?? (normalized.expirationDateRaw === NOT_VISIBLE ? NOT_VISIBLE : normalized.expirationDateRaw),
    lotNumber: normalized.lotNumber,
    serialNumber: normalized.serialNumber,
    modelNumber: normalized.modelNumber,
    manufacturer: normalized.manufacturer,
    additionalInformation: normalized.additionalInformation,
    rawOcrText: normalized.rawOcrText === NOT_VISIBLE ? normalized.additionalInformation : normalized.rawOcrText,
  };
}

function normalizeVisibleString(value) {
  if (typeof value !== 'string') return NOT_VISIBLE;
  const trimmed = value.trim();
  return trimmed.length ? trimmed : NOT_VISIBLE;
}

function normalizeDateToIso(input) {
  if (!input || typeof input !== 'string') return null;

  const value = input.trim();
  const ymd = value.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/);
  if (ymd) return toIso(ymd[1], ymd[2], ymd[3]);

  const mdy = value.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})$/);
  if (mdy) {
    const year = mdy[3].length === 2 ? `20${mdy[3]}` : mdy[3];
    return toIso(year, mdy[1], mdy[2]);
  }

  const named = Date.parse(value);
  if (!Number.isNaN(named)) {
    const d = new Date(named);
    return toIso(String(d.getUTCFullYear()), String(d.getUTCMonth() + 1), String(d.getUTCDate()));
  }

  return null;
}

function toIso(year, month, day) {
  const y = Number(year);
  const m = Number(month);
  const d = Number(day);
  if (!Number.isInteger(y) || !Number.isInteger(m) || !Number.isInteger(d)) return null;
  if (m < 1 || m > 12 || d < 1 || d > 31) return null;
  return `${String(y).padStart(4, '0')}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
}

function toPublicUploadPath(filePath) {
  if (!filePath || typeof filePath !== 'string') return null;
  const normalized = filePath.replace(/\\/g, '/').replace(/^\.?\/?/, '');
  return `/${normalized}`;
}

function fileExtension(fileName) {
  const match = String(fileName ?? '').toLowerCase().match(/\.[a-z0-9]+$/i);
  return match?.[0] ?? '.jpg';
}

function toEmptyIfNotVisible(value) {
  return value === NOT_VISIBLE ? '' : (value ?? '');
}

function firstMeaningfulUniformItem(fields) {
  const candidates = [
    fields.modelNumber,
    fields.manufacturer,
    fields.lotNumber,
    fields.serialNumber,
  ];
  for (const candidate of candidates) {
    if (candidate && candidate !== NOT_VISIBLE) {
      return candidate;
    }
  }
  return '';
}

function buildIntakeTitle(typeOfDonation, companyName) {
  const now = new Date();
  const datePart = now.toISOString().replace('T', ' ').slice(0, 16);
  return `${typeOfDonation} ${datePart} ${companyName}`.trim();
}

function toSharePointDateOnly(value) {
  if (typeof value !== 'string') return '';
  const normalized = value.trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(normalized) ? normalized : '';
}

function buildUniformIntakeFields({ company, status, confirmedFields, quantity, additionalNotes }) {
  const fields = {
    [config.microsoftGraphIntakesFieldTitle]: buildIntakeTitle('uniform', company?.name ?? 'Unknown'),
    [config.microsoftGraphIntakesFieldTypeOfDonation]: 'uniform',
    [config.microsoftGraphIntakesFieldCompanyName]: company?.name ?? 'Unknown',
    [config.microsoftGraphIntakesFieldCompanyId]: company?.id ?? '',
    [config.microsoftGraphIntakesFieldIntakeStatus]: status,
    [config.microsoftGraphIntakesFieldSubmittedAt]: new Date().toISOString(),
    [config.microsoftGraphIntakesFieldIntakeSummary]: toEmptyIfNotVisible(confirmedFields.additionalInformation),
    [config.microsoftGraphIntakesFieldUniformItemName]: firstMeaningfulUniformItem(confirmedFields),
    [config.microsoftGraphIntakesFieldQuantity]: quantity,
    [config.microsoftGraphIntakesFieldExpirationDate]: toSharePointDateOnly(confirmedFields.expirationDate),
    [config.microsoftGraphIntakesFieldExpirationDateRaw]: toEmptyIfNotVisible(confirmedFields.expirationDateRaw),
    [config.microsoftGraphIntakesFieldLotNumber]: toEmptyIfNotVisible(confirmedFields.lotNumber),
    [config.microsoftGraphIntakesFieldSerialNumber]: toEmptyIfNotVisible(confirmedFields.serialNumber),
    [config.microsoftGraphIntakesFieldModelNumber]: toEmptyIfNotVisible(confirmedFields.modelNumber),
    [config.microsoftGraphIntakesFieldManufacturer]: toEmptyIfNotVisible(confirmedFields.manufacturer),
    [config.microsoftGraphIntakesFieldAdditionalInformation]: toEmptyIfNotVisible(confirmedFields.additionalInformation),
    [config.microsoftGraphIntakesFieldAdditionalNotes]: additionalNotes,
    [config.microsoftGraphIntakesFieldRawOcrText]: toEmptyIfNotVisible(confirmedFields.rawOcrText),
  };

  return removeEmptyFields(fields);
}

function parseMixedRows(rowsJson) {
  if (!rowsJson || typeof rowsJson !== 'string') return [];

  try {
    const parsed = JSON.parse(rowsJson);
    if (!Array.isArray(parsed)) return [];

    return parsed
      .map(row => ({
        itemName: typeof row?.itemName === 'string' ? row.itemName.trim() : '',
        itemQuantity: typeof row?.itemQuantity === 'string' ? row.itemQuantity.trim() : '',
        confidenceScore: typeof row?.confidenceScore === 'string'
          ? row.confidenceScore.trim()
          : String(row?.confidenceScore ?? '').trim(),
      }))
      .filter(row => row.itemName || row.itemQuantity || row.confidenceScore);
  } catch {
    return [];
  }
}

function buildMixedIntakeFields({ company, companyName, status, summary, rows, quantity, additionalNotes, csvText, sourceImageLinks, photoCount }) {
  const fields = {
    [config.microsoftGraphIntakesFieldTitle]: buildIntakeTitle('miscellaneous', companyName),
    [config.microsoftGraphIntakesFieldTypeOfDonation]: 'miscellaneous',
    [config.microsoftGraphIntakesFieldCompanyName]: companyName,
    [config.microsoftGraphIntakesFieldCompanyId]: company?.id ?? '',
    [config.microsoftGraphIntakesFieldIntakeStatus]: status,
    [config.microsoftGraphIntakesFieldSubmittedAt]: new Date().toISOString(),
    [config.microsoftGraphIntakesFieldIntakeSummary]: summary,
    [config.microsoftGraphIntakesFieldQuantity]: quantity,
    [config.microsoftGraphIntakesFieldAdditionalInformation]: summary,
    [config.microsoftGraphIntakesFieldAdditionalNotes]: additionalNotes,
    [config.microsoftGraphIntakesFieldRawOcrText]: summary,
    [config.microsoftGraphIntakesFieldMixedItemsJson]: JSON.stringify(rows),
    [config.microsoftGraphIntakesFieldMixedImageCount]: photoCount,
    [config.microsoftGraphIntakesFieldSourceImageLinks]: sourceImageLinks,
  };

  return removeEmptyFields(fields);
}

function removeEmptyFields(value) {
  const result = {};
  for (const [key, fieldValue] of Object.entries(value || {})) {
    if (!key) continue;
    if (fieldValue === null || fieldValue === undefined) continue;
    if (typeof fieldValue === 'string' && !fieldValue.trim()) continue;
    result[key] = fieldValue;
  }
  return result;
}

// ---------------------------------------------------------------------------
// HTML helpers
// ---------------------------------------------------------------------------

function intakePage(token, companyName, initialFlow = 'fork') {
  return /* html */ `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0" />
  <title>Document Intake</title>
  <style>
    *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
      background: #f5f5f5; color: #111;
      min-height: 100dvh;
      display: flex; flex-direction: column; align-items: center;
      padding: 24px 16px;
    }
    h1  { font-size: 1.4rem; margin-bottom: 8px; text-align: center; }
    p.sub { font-size: 0.9rem; color: #555; text-align: center; margin-bottom: 28px; }
    .card {
      background: #fff; border-radius: 12px;
      box-shadow: 0 2px 12px rgba(0,0,0,.1);
      padding: 24px; width: 100%; max-width: 520px;
    }
    .choice-grid { display: grid; grid-template-columns: 1fr; gap: 12px; }
    .choice-btn {
      display: block;
      width: 100%; text-align: left;
      border: 1px solid #e5e7eb; border-radius: 10px;
      background: #fff; padding: 14px; cursor: pointer;
      color: inherit; text-decoration: none;
    }
    .choice-btn strong { display: block; font-size: 1rem; color: #111827; margin-bottom: 4px; }
    .choice-btn span { color: #4b5563; font-size: 0.9rem; }
    .choice-btn:hover { border-color: #2563eb; }
    label.upload-box {
      display: flex; flex-direction: column; align-items: center;
      justify-content: center; gap: 12px;
      border: 2px dashed #bbb; border-radius: 8px;
      padding: 24px 16px; cursor: pointer; transition: border-color .2s;
    }
    label.upload-box:hover, label.upload-box.has-file { border-color: #2563eb; }
    label.upload-box svg { width: 44px; height: 44px; color: #999; }
    label.upload-box span { font-size: 0.95rem; color: #555; text-align: center; }
    label.upload-box span.hint { font-size: 0.78rem; color: #aaa; }
    input[type=file] { display: none; }
    #preview { display: none; margin-top: 16px; text-align: center; }
    #preview img { max-width: 100%; max-height: 200px; border-radius: 8px; }
    #confirmStep, #labelFlow, #mixedFlow, #mixedResultStep, #doneStep { display: none; }
    .section-label {
      font-size: 0.78rem; font-weight: 600; color: #888;
      text-transform: uppercase; letter-spacing: .05em; margin-bottom: 6px;
    }
    .fields-grid {
      display: grid; grid-template-columns: 1fr; gap: 12px; margin-bottom: 18px;
    }
    .field {
      display: flex; flex-direction: column; gap: 6px;
    }
    .field span {
      font-size: 0.85rem; color: #4b5563; font-weight: 600;
    }
    .field input {
      width: 100%; padding: 12px;
      border: 1px solid #ddd; border-radius: 8px;
      font-size: 0.95rem;
    }
    .field input:focus {
      outline: none; border-color: #2563eb;
    }
    .field input[readonly] {
      background: #f3f4f6;
      color: #6b7280;
    }
    textarea {
      width: 100%; min-height: 140px; padding: 12px;
      border: 1px solid #ddd; border-radius: 8px;
      font-size: 0.95rem; line-height: 1.5; resize: vertical;
    }
    textarea:focus { outline: none; border-color: #2563eb; }
    .ocr-error-box {
      background: #fef2f2; border: 1px solid #fecaca;
      border-radius: 8px; padding: 12px 14px; margin-bottom: 12px;
      font-size: 0.88rem; color: #b91c1c;
    }
    .thumb-grid {
      margin-top: 14px;
      display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 8px;
    }
    .persisted-preview {
      margin-bottom: 16px;
      border: 1px solid #e5e7eb;
      border-radius: 10px;
      overflow: hidden;
      background: #fff;
    }
    .persisted-preview img {
      width: 100%;
      max-height: 260px;
      object-fit: contain;
      display: block;
      background: #f9fafb;
    }
    .thumb {
      border: 1px solid #ddd; border-radius: 8px; padding: 6px;
      background: #fff;
    }
    .thumb img { width: 100%; height: 110px; object-fit: cover; border-radius: 6px; display: block; }
    .thumb button {
      margin-top: 6px; width: 100%; border: 1px solid #e5e7eb; border-radius: 6px;
      background: #fff; padding: 6px 8px; color: #374151;
    }
    table { width: 100%; border-collapse: collapse; margin-top: 10px; }
    th, td { border: 1px solid #e5e7eb; padding: 8px; font-size: 0.85rem; text-align: left; }
    th { background: #f9fafb; }
    .table-input {
      width: 100%;
      padding: 8px;
      border: 1px solid #d1d5db;
      border-radius: 6px;
      font-size: 0.85rem;
    }
    .table-btn {
      width: auto;
      margin-top: 0;
      padding: 8px 10px;
      border: 1px solid #e5e7eb;
      background: #fff;
      border-radius: 6px;
      color: #374151;
      cursor: pointer;
    }
    .btn {
      display: block; width: 100%; margin-top: 16px; padding: 14px;
      background: #2563eb; color: #fff; border: none; border-radius: 8px;
      font-size: 1rem; font-weight: 600; cursor: pointer; transition: background .2s;
    }
    .btn:disabled { background: #93b4f7; cursor: not-allowed; }
    .btn:not(:disabled):hover { background: #1d4ed8; }
    .btn.secondary { background: #f3f4f6; color: #374151; }
    .btn.secondary:hover { background: #e5e7eb; }
    #status { margin-top: 14px; font-size: 0.9rem; text-align: center; color: #555; min-height: 1.2em; }
    #status.error   { color: #dc2626; }
    #status.success { color: #16a34a; }
    .spinner {
      display: inline-block; width: 18px; height: 18px;
      border: 3px solid #ccc; border-top-color: #2563eb;
      border-radius: 50%; animation: spin .7s linear infinite;
      vertical-align: middle; margin-right: 6px;
    }
    @keyframes spin { to { transform: rotate(360deg); } }
    #doneStep { text-align: center; padding: 16px 0; }
    #doneStep svg { width: 56px; height: 56px; color: #16a34a; margin-bottom: 12px; }
    #doneStep p { color: #555; font-size: 0.95rem; }
  </style>
</head>
<body>
  <h1>Donation Intake</h1>
  <p class="sub">Choose intake type, then upload image(s) for OCR analysis.</p>

  <div class="card">
    <div id="forkStep">
      <p class="section-label">Choose Intake Path</p>
      <div class="choice-grid">
        <a id="chooseLabelFlow" class="choice-btn" href="/intake/${token}?flow=label">
          <strong>Scan Label</strong>
          <span>Single photo label extraction and manual review.</span>
        </a>
        <a id="chooseMixedFlow" class="choice-btn" href="/intake/${token}?flow=mixed">
          <strong>Miscellaneous / Mixed Pallet</strong>
          <span>Capture up to 10 photos and generate summary + item CSV.</span>
        </a>
      </div>
    </div>

    <div id="labelFlow">
      <div id="uploadStep">
        <form id="uploadForm">
          <label class="upload-box" id="dropLabel" for="imageInput">
            <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" stroke="currentColor">
              <path stroke-linecap="round" stroke-linejoin="round" stroke-width="1.5"
                d="M3 16.5v2.25A2.25 2.25 0 005.25 21h13.5A2.25 2.25 0 0021 18.75V16.5m-13.5-9L12 3m0 0l4.5 4.5M12 3v13.5"/>
            </svg>
            <span id="labelText">Tap to take a photo or choose a file</span>
            <span class="hint">JPEG, PNG, WEBP · max 10 MB</span>
            <input type="file" id="imageInput" name="image" accept="image/*" capture="environment" />
          </label>
          <div id="preview"><img id="previewImg" src="" alt="Preview" /></div>
          <button type="submit" class="btn" id="uploadBtn" disabled>Upload Document</button>
          <button type="button" class="btn secondary" id="backToForkFromLabelUpload">Back</button>
        </form>
      </div>

      <div id="confirmStep">
        <div id="ocrErrorBox" class="ocr-error-box" style="display:none"></div>
        <div id="confirmPreview" class="persisted-preview" style="display:none">
          <img id="confirmPreviewImg" src="" alt="Uploaded document preview" />
        </div>
        <p class="section-label">Donation Details</p>
        <div class="fields-grid">
          <label class="field">
            <span>Company Name</span>
            <input id="companyNameInput" type="text" placeholder="Company name" readonly />
          </label>
          <label class="field">
            <span>Quantity</span>
            <input id="quantityInput" type="text" placeholder="Quantity" required />
          </label>
        </div>

        <p class="section-label">Extracted Fields — review and edit if needed</p>
        <div class="fields-grid">
          <label class="field">
            <span>Expiration Date</span>
            <input id="expirationDateInput" type="text" placeholder="YYYY-MM-DD or Not Visible" />
          </label>
          <label class="field">
            <span>Expiration Date (Raw)</span>
            <input id="expirationDateRawInput" type="text" placeholder="Original date text" />
          </label>
          <label class="field">
            <span>Lot Number</span>
            <input id="lotNumberInput" type="text" placeholder="Lot number" />
          </label>
          <label class="field">
            <span>Serial Number</span>
            <input id="serialNumberInput" type="text" placeholder="Serial number" />
          </label>
          <label class="field">
            <span>Model Number</span>
            <input id="modelNumberInput" type="text" placeholder="Model number" />
          </label>
          <label class="field">
            <span>Manufacturer</span>
            <input id="manufacturerInput" type="text" placeholder="Manufacturer" />
          </label>
        </div>
        <p class="section-label" style="margin-top:12px">All Extracted Information</p>
        <textarea id="additionalInformationArea" placeholder="Any additional OCR text or notes."></textarea>
        <p class="section-label" style="margin-top:12px">Additional Notes</p>
        <textarea id="additionalNotesArea" placeholder="Any extra notes for staff or supervisor."></textarea>
        <button class="btn" id="confirmBtn">Send for Approval</button>
        <button class="btn secondary" id="retryOcrBtn" style="display:none;margin-top:10px">Retry OCR</button>
        <button class="btn secondary" id="reUploadBtn" style="margin-top:10px">Upload a Different Image</button>
      </div>
    </div>

    <div id="mixedFlow">
      <p class="section-label">Mixed Pallet Photos (up to 10)</p>
      <label class="upload-box" for="mixedImageInput">
        <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" stroke="currentColor">
          <path stroke-linecap="round" stroke-linejoin="round" stroke-width="1.5"
            d="M3 16.5v2.25A2.25 2.25 0 005.25 21h13.5A2.25 2.25 0 0021 18.75V16.5m-13.5-9L12 3m0 0l4.5 4.5M12 3v13.5"/>
        </svg>
        <span id="mixedLabelText">Tap to add photo</span>
        <span class="hint">JPEG, PNG, WEBP · max 10 MB each</span>
        <input type="file" id="mixedImageInput" accept="image/*" capture="environment" />
      </label>

      <div id="mixedThumbGrid" class="thumb-grid"></div>
      <button type="button" class="btn" id="analyzeMixedBtn" disabled>Analyze Mixed Pallet</button>
      <button type="button" class="btn secondary" id="backToForkFromMixed">Back</button>
    </div>

    <div id="mixedResultStep">
      <p class="section-label">Details</p>
      <div class="fields-grid" style="margin-bottom:0">
        <label class="field" style="grid-column:1 / -1;">
          <span>Company Name</span>
          <input id="mixedCompanyNameInput" type="text" placeholder="Company name" readonly />
        </label>
      </div>

      <p class="section-label" style="margin-top:14px">Summary</p>
      <div id="mixedResultThumbGrid" class="thumb-grid"></div>
      <textarea id="mixedSummaryArea" placeholder="Summary" style="min-height:120px"></textarea>

      <p class="section-label" style="margin-top:12px">Identified Items</p>
      <table>
        <thead>
          <tr>
            <th>Item Name</th>
            <th>Item Quantity</th>
            <th>Confidence Score</th>
            <th>Actions</th>
          </tr>
        </thead>
        <tbody id="mixedRowsBody"></tbody>
      </table>

      <button type="button" class="btn secondary" id="addMixedRowBtn">Add Row</button>
      <button type="button" class="btn secondary" id="downloadCsvBtn">Download CSV</button>

      <p class="section-label" style="margin-top:14px">Additional Notes</p>
      <textarea id="mixedAdditionalNotesArea" placeholder="Any extra notes for staff or supervisor."></textarea>

      <button type="button" class="btn" id="sendMixedBtn">Send for Approval</button>
      <button type="button" class="btn secondary" id="backToMixedUpload">Back to Photos</button>
    </div>

    <div id="doneStep">
      <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" stroke="currentColor">
        <path stroke-linecap="round" stroke-linejoin="round" stroke-width="1.5"
          d="M9 12.75L11.25 15 15 9.75M21 12a9 9 0 11-18 0 9 9 0 0118 0z"/>
      </svg>
      <p>Your document has been submitted successfully.</p>
      <button type="button" class="btn secondary" id="startOverBtn">Start Over</button>
    </div>

    <p id="status"></p>
  </div>

  <script>
    const TOKEN = ${JSON.stringify(token)};
    const COMPANY_NAME = ${JSON.stringify(companyName)};
    const INITIAL_FLOW = ${JSON.stringify(initialFlow)};
    let submissionId = null;
    let currentLabelImageUrl = '';
    let mixedFiles = [];
    let mixedCsvText = '';
    const $ = id => document.getElementById(id);

    function setStepVisibility(activeId) {
      const ids = ['forkStep', 'labelFlow', 'mixedFlow', 'mixedResultStep', 'doneStep'];
      for (const id of ids) {
        const el = $(id);
        if (el) el.style.display = id === activeId ? 'block' : 'none';
      }
    }

    function openForkStep() {
      setStepVisibility('forkStep');
      setStatus('', '');
    }

    function openLabelFlow() {
      setStepVisibility('labelFlow');
      $('uploadStep').style.display = '';
      $('confirmStep').style.display = 'none';
      setStatus('', '');
    }

    function openMixedFlow() {
      setStepVisibility('mixedFlow');
      setStatus('', '');
    }

    function openMixedResultStep() {
      setStepVisibility('mixedResultStep');
      $('mixedCompanyNameInput').value = COMPANY_NAME;
      setStatus('', '');
    }

    function openDoneStep() {
      setStepVisibility('doneStep');
      setStatus('success', '');
    }

    window.openLabelFlow = openLabelFlow;
    window.openMixedFlow = openMixedFlow;

    function bindClick(id, handler) {
      const element = $(id);
      if (!element) return;
      element.onclick = handler;
    }

    bindClick('chooseLabelFlow', openLabelFlow);
    bindClick('chooseMixedFlow', openMixedFlow);

    document.addEventListener('click', event => {
      const choiceButton = event.target.closest('.choice-btn');
      if (!choiceButton) return;

      if (choiceButton.id === 'chooseLabelFlow') {
        openLabelFlow();
      } else if (choiceButton.id === 'chooseMixedFlow') {
        openMixedFlow();
      }
    });

    $('backToForkFromLabelUpload').addEventListener('click', () => {
      resetLabelFlow();
      openForkStep();
    });

    $('backToForkFromMixed').addEventListener('click', () => {
      resetMixedFlow();
      openForkStep();
    });

    $('backToMixedUpload').addEventListener('click', () => {
      openMixedFlow();
    });

    $('startOverBtn').addEventListener('click', () => {
      resetLabelFlow();
      resetMixedFlow();
      openForkStep();
      $('doneStep').style.display = 'none';
      setStatus('', '');
    });

    $('imageInput').addEventListener('change', () => {
      const file = $('imageInput').files[0];
      if (!file) return;
      $('labelText').textContent = file.name;
      $('dropLabel').classList.add('has-file');
      $('previewImg').src = URL.createObjectURL(file);
      $('preview').style.display = 'block';
      $('uploadBtn').disabled = false;
    });

    $('uploadForm').addEventListener('submit', async e => {
      e.preventDefault();
      if (!$('imageInput').files[0]) return;
      setStatus('', '<span class="spinner"></span>Uploading and reading document\u2026');
      $('uploadBtn').disabled = true;

      const fd = new FormData();
      fd.append('image', $('imageInput').files[0]);

      try {
        const res = await fetch('/intake/' + TOKEN + '/upload', { method: 'POST', body: fd });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error ?? 'Upload failed');
        submissionId = data.submissionId;
        showConfirmStep(data);
      } catch (err) {
        setStatus('error', 'Upload failed: ' + err.message);
        $('uploadBtn').disabled = false;
      }
    });

    $('confirmBtn').addEventListener('click', async () => {
      const confirmedFields = collectConfirmedFields();
      const companyName = $('companyNameInput').value.trim();
      const quantity = $('quantityInput').value.trim();
      const additionalNotes = $('additionalNotesArea').value.trim();
      setStatus('', '<span class="spinner"></span>Submitting\u2026');
      $('confirmBtn').disabled = true;

      try {
        const res = await fetch('/intake/' + TOKEN + '/confirm/' + submissionId, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            confirmedText: confirmedFields.rawOcrText,
            confirmedFields,
            companyName,
            quantity,
            additionalNotes,
          }),
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error ?? 'Confirmation failed');
        openDoneStep();
      } catch (err) {
        setStatus('error', err.message);
        $('confirmBtn').disabled = false;
      }
    });

    $('retryOcrBtn').addEventListener('click', async () => {
      setStatus('', '<span class="spinner"></span>Retrying OCR\u2026');
      $('retryOcrBtn').disabled = true;

      try {
        const res = await fetch('/intake/' + TOKEN + '/retry-ocr/' + submissionId, { method: 'POST' });
        const data = await res.json();
        showConfirmStep(data);
      } catch (err) {
        setStatus('error', 'Retry failed: ' + err.message);
      } finally {
        $('retryOcrBtn').disabled = false;
      }
    });

    $('reUploadBtn').addEventListener('click', () => {
      submissionId = null;
      $('imageInput').value = '';
      $('previewImg').src = '';
      $('preview').style.display = 'none';
      $('labelText').textContent = 'Tap to take a photo or choose a file';
      $('dropLabel').classList.remove('has-file');
      $('uploadBtn').disabled = true;
      resetConfirmFields();
      $('confirmStep').style.display = 'none';
      $('uploadStep').style.display = '';
      setStatus('', '');
    });

    $('mixedImageInput').addEventListener('change', () => {
      const file = $('mixedImageInput').files[0];
      if (!file) return;
      if (mixedFiles.length >= 10) {
        setStatus('error', 'You can upload up to 10 photos.');
        $('mixedImageInput').value = '';
        return;
      }
      mixedFiles.push(file);
      $('mixedImageInput').value = '';
      renderMixedThumbs();
      setStatus('', '');
    });

    $('analyzeMixedBtn').addEventListener('click', async () => {
      if (!mixedFiles.length) return;
      $('analyzeMixedBtn').disabled = true;
      setStatus('', '<span class="spinner"></span>Analyzing mixed pallet\u2026');

      const fd = new FormData();
      for (const file of mixedFiles) {
        fd.append('images', file);
      }

      try {
        const res = await fetch('/intake/' + TOKEN + '/mixed-pallet', {
          method: 'POST',
          body: fd,
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error ?? 'Mixed pallet analysis failed');

        mixedCsvText = typeof data.csvText === 'string' ? data.csvText : '';
        renderMixedResults(data.summary, data.rows);
        openMixedResultStep();
      } catch (err) {
        setStatus('error', err.message);
      } finally {
        $('analyzeMixedBtn').disabled = mixedFiles.length === 0;
      }
    });

    $('downloadCsvBtn').addEventListener('click', () => {
      mixedCsvText = buildMixedCsvFromTable();
      if (!mixedCsvText) return;
      const blob = new Blob([mixedCsvText], { type: 'text/csv;charset=utf-8;' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'mixed-pallet-items.csv';
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
    });

    $('sendMixedBtn').addEventListener('click', async () => {
      const summary = $('mixedSummaryArea').value.trim();
      const rows = collectMixedRowsFromTable();
      mixedCsvText = buildMixedCsvFromTable();

      if (!summary) {
        setStatus('error', 'Summary is required.');
        return;
      }
      if (!rows.length) {
        setStatus('error', 'Add at least one item row before sending.');
        return;
      }
      if (!mixedFiles.length) {
        setStatus('error', 'Add at least one photo before sending.');
        return;
      }

      $('sendMixedBtn').disabled = true;
      setStatus('', '<span class="spinner"></span>Submitting…');

      const additionalNotes = $('mixedAdditionalNotesArea').value.trim();

      const fd = new FormData();
      for (const file of mixedFiles) {
        fd.append('images', file);
      }
      fd.append('summary', summary);
      fd.append('rowsJson', JSON.stringify(rows));
      fd.append('csvText', mixedCsvText);
      fd.append('additionalNotes', additionalNotes);

      try {
        const res = await fetch('/intake/' + TOKEN + '/mixed-submit', {
          method: 'POST',
          body: fd,
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error ?? 'Mixed submission failed');
        openDoneStep();
      } catch (err) {
        setStatus('error', err.message);
      } finally {
        $('sendMixedBtn').disabled = false;
      }
    });

    $('addMixedRowBtn').addEventListener('click', () => {
      const body = $('mixedRowsBody');
      const emptyState = body.querySelector('td[colspan="4"]');
      if (emptyState) {
        body.innerHTML = '';
      }
      body.appendChild(createMixedRow({ itemName: '', itemQuantity: '', confidenceScore: '' }));
    });

    function showConfirmStep(payload) {
      const data = payload || {};
      const ocrText = typeof data.ocrText === 'string' ? data.ocrText : '';
      const fields = normalizeClientFields(data.extractedFields, ocrText);
      const ocrError = data.ocrError;
      currentLabelImageUrl = typeof data.imageUrl === 'string' ? data.imageUrl : currentLabelImageUrl;

      $('uploadStep').style.display = 'none';
      $('confirmStep').style.display = 'block';
      $('companyNameInput').value = COMPANY_NAME;

      if (currentLabelImageUrl) {
        $('confirmPreviewImg').src = currentLabelImageUrl;
        $('confirmPreview').style.display = 'block';
      } else {
        $('confirmPreviewImg').src = '';
        $('confirmPreview').style.display = 'none';
      }

      setFieldValue('expirationDateInput', fields.expirationDate);
      setFieldValue('expirationDateRawInput', fields.expirationDateRaw);
      setFieldValue('lotNumberInput', fields.lotNumber);
      setFieldValue('serialNumberInput', fields.serialNumber);
      setFieldValue('modelNumberInput', fields.modelNumber);
      setFieldValue('manufacturerInput', fields.manufacturer);
      setFieldValue('additionalInformationArea', fields.additionalInformation);

      if (ocrError) {
        showOcrError(ocrError);
        $('retryOcrBtn').style.display = '';
      } else {
        $('ocrErrorBox').style.display = 'none';
        $('retryOcrBtn').style.display = 'none';
      }
      setStatus('', '');
    }

    function normalizeClientFields(fields, ocrText) {
      const source = fields && typeof fields === 'object' ? fields : {};
      const fallbackText = (typeof ocrText === 'string' && ocrText.trim().length)
        ? ocrText.trim()
        : 'Not Visible';

      return {
        expirationDate: visibleValue(source.expirationDate),
        expirationDateRaw: visibleValue(source.expirationDateRaw ?? source.expirationRaw),
        lotNumber: visibleValue(source.lotNumber),
        serialNumber: visibleValue(source.serialNumber),
        modelNumber: visibleValue(source.modelNumber),
        manufacturer: visibleValue(source.manufacturer),
        additionalInformation: visibleValue(source.additionalInformation ?? source.rawOcrText ?? fallbackText),
        rawOcrText: visibleValue(source.rawOcrText ?? source.additionalInformation ?? fallbackText),
      };
    }

    function visibleValue(value) {
      if (typeof value !== 'string') return 'Not Visible';
      const trimmed = value.trim();
      return trimmed.length ? trimmed : 'Not Visible';
    }

    function setFieldValue(id, value) {
      const element = $(id);
      if (!element) return;
      element.value = visibleValue(value);
    }

    function collectConfirmedFields() {
      return {
        expirationDate: $('expirationDateInput').value.trim() || 'Not Visible',
        expirationDateRaw: $('expirationDateRawInput').value.trim() || 'Not Visible',
        lotNumber: $('lotNumberInput').value.trim() || 'Not Visible',
        serialNumber: $('serialNumberInput').value.trim() || 'Not Visible',
        modelNumber: $('modelNumberInput').value.trim() || 'Not Visible',
        manufacturer: $('manufacturerInput').value.trim() || 'Not Visible',
        additionalInformation: $('additionalInformationArea').value.trim() || 'Not Visible',
        rawOcrText: $('additionalInformationArea').value.trim() || 'Not Visible',
      };
    }

    function resetConfirmFields() {
      $('companyNameInput').value = COMPANY_NAME;
      $('quantityInput').value = '';
      $('expirationDateInput').value = 'Not Visible';
      $('expirationDateRawInput').value = 'Not Visible';
      $('lotNumberInput').value = 'Not Visible';
      $('serialNumberInput').value = 'Not Visible';
      $('modelNumberInput').value = 'Not Visible';
      $('manufacturerInput').value = 'Not Visible';
      $('additionalInformationArea').value = 'Not Visible';
      $('additionalNotesArea').value = '';
      $('confirmPreviewImg').src = '';
      $('confirmPreview').style.display = 'none';
      $('ocrErrorBox').style.display = 'none';
      $('retryOcrBtn').style.display = 'none';
      $('confirmBtn').disabled = false;
    }

    function showOcrError(msg) {
      $('ocrErrorBox').style.display = '';
      $('ocrErrorBox').textContent = 'OCR could not read this image: ' + msg + '. You can type the content manually or retry.';
    }

    function renderMixedThumbs() {
      const container = $('mixedThumbGrid');
      container.innerHTML = '';

      mixedFiles.forEach((file, index) => {
        const div = document.createElement('div');
        div.className = 'thumb';
        const img = document.createElement('img');
        img.src = URL.createObjectURL(file);
        img.alt = 'Photo ' + (index + 1);

        const removeBtn = document.createElement('button');
        removeBtn.type = 'button';
        removeBtn.textContent = 'Remove';
        removeBtn.addEventListener('click', () => {
          mixedFiles.splice(index, 1);
          renderMixedThumbs();
        });

        div.appendChild(img);
        div.appendChild(removeBtn);
        container.appendChild(div);
      });

      $('mixedLabelText').textContent = mixedFiles.length
        ? 'Add another photo (' + mixedFiles.length + '/10)'
        : 'Tap to add photo';
      $('analyzeMixedBtn').disabled = mixedFiles.length === 0;
    }

    function renderMixedResults(summary, rows) {
      $('mixedSummaryArea').value = typeof summary === 'string' ? summary : '';
      renderMixedResultThumbs();
      const body = $('mixedRowsBody');
      body.innerHTML = '';

      const safeRows = Array.isArray(rows) ? rows : [];
      if (!safeRows.length) {
        const tr = document.createElement('tr');
        tr.innerHTML = '<td colspan="4">No medical goods identified.</td>';
        body.appendChild(tr);
        return;
      }

      for (const row of safeRows) {
        body.appendChild(createMixedRow({
          itemName: row.itemName ?? '',
          itemQuantity: row.itemQuantity ?? '',
          confidenceScore: row.confidenceScore ?? '',
        }));
      }
    }

    function createMixedRow(row = {}) {
      const tr = document.createElement('tr');

      const tdName = document.createElement('td');
      const nameInput = document.createElement('input');
      nameInput.className = 'table-input';
      nameInput.type = 'text';
      nameInput.value = row.itemName ?? '';
      tdName.appendChild(nameInput);

      const tdQty = document.createElement('td');
      const qtyInput = document.createElement('input');
      qtyInput.className = 'table-input';
      qtyInput.type = 'text';
      qtyInput.value = row.itemQuantity ?? '';
      tdQty.appendChild(qtyInput);

      const tdScore = document.createElement('td');
      const scoreInput = document.createElement('input');
      scoreInput.className = 'table-input';
      scoreInput.type = 'text';
      scoreInput.value = row.confidenceScore ?? '';
      tdScore.appendChild(scoreInput);

      const tdActions = document.createElement('td');
      const removeBtn = document.createElement('button');
      removeBtn.type = 'button';
      removeBtn.className = 'table-btn';
      removeBtn.textContent = 'Remove';
      removeBtn.addEventListener('click', () => {
        tr.remove();
      });
      tdActions.appendChild(removeBtn);

      tr.appendChild(tdName);
      tr.appendChild(tdQty);
      tr.appendChild(tdScore);
      tr.appendChild(tdActions);
      return tr;
    }

    function renderMixedResultThumbs() {
      const container = $('mixedResultThumbGrid');
      container.innerHTML = '';

      mixedFiles.forEach((file, index) => {
        const div = document.createElement('div');
        div.className = 'thumb';
        const img = document.createElement('img');
        img.src = URL.createObjectURL(file);
        img.alt = 'Photo ' + (index + 1);
        div.appendChild(img);
        container.appendChild(div);
      });
    }

    function buildMixedCsvFromTable() {
      const rows = Array.from($('mixedRowsBody').querySelectorAll('tr'));
      const csvRows = rows
        .map(tr => {
          const inputs = tr.querySelectorAll('input');
          if (inputs.length < 3) return null;
          const itemName = inputs[0].value.trim();
          const itemQuantity = inputs[1].value.trim();
          const confidenceScore = inputs[2].value.trim();
          if (!itemName && !itemQuantity && !confidenceScore) return null;
          return [csvEscapeClient(itemName), csvEscapeClient(itemQuantity), csvEscapeClient(confidenceScore)].join(',');
        })
        .filter(Boolean);

      return ['item name,item quantity,confidence score', ...csvRows].join('\\r\\n');
    }

    function collectMixedRowsFromTable() {
      const rows = Array.from($('mixedRowsBody').querySelectorAll('tr'));
      return rows
        .map(tr => {
          const inputs = tr.querySelectorAll('input');
          if (inputs.length < 3) return null;
          const itemName = inputs[0].value.trim();
          const itemQuantity = inputs[1].value.trim();
          const confidenceScore = inputs[2].value.trim();
          if (!itemName && !itemQuantity && !confidenceScore) return null;
          return { itemName, itemQuantity, confidenceScore };
        })
        .filter(Boolean);
    }

    function csvEscapeClient(value) {
      const str = String(value ?? '');
      if (str.includes(',') || str.includes('"') || str.includes('\\n')) {
        return '"' + str.replace(/"/g, '""') + '"';
      }
      return str;
    }

    function resetLabelFlow() {
      submissionId = null;
      currentLabelImageUrl = '';
      $('imageInput').value = '';
      $('previewImg').src = '';
      $('preview').style.display = 'none';
      $('labelText').textContent = 'Tap to take a photo or choose a file';
      $('dropLabel').classList.remove('has-file');
      $('uploadBtn').disabled = true;
      resetConfirmFields();
      $('confirmStep').style.display = 'none';
      $('uploadStep').style.display = '';
    }

    function resetMixedFlow() {
      mixedFiles = [];
      mixedCsvText = '';
      $('mixedImageInput').value = '';
      $('mixedSummaryArea').value = '';
      $('mixedAdditionalNotesArea').value = '';
      $('mixedCompanyNameInput').value = COMPANY_NAME;
      $('mixedRowsBody').innerHTML = '';
      $('mixedResultThumbGrid').innerHTML = '';
      renderMixedThumbs();
    }

    function showDoneStep() {
      openDoneStep();
    }

    function setStatus(cls, html) {
      const el = $('status');
      el.className = cls;
      el.innerHTML = html;
    }

    if (INITIAL_FLOW === 'label') {
      openLabelFlow();
    } else if (INITIAL_FLOW === 'mixed') {
      openMixedFlow();
    } else {
      openForkStep();
    }
    renderMixedThumbs();
  </script>
</body>
</html>`;
}

function invalidPage(reason) {
  const messages = {
    not_found: 'This QR code is not recognised.',
    inactive:  'This QR code has been deactivated. Please request a new one.',
    expired:   'This QR code has expired. Please request a new one.',
  };
  const msg = messages[reason] ?? 'This link is invalid.';
  return /* html */ `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Invalid Link</title>
  <style>
    body { font-family: -apple-system, sans-serif; display: flex; align-items: center;
           justify-content: center; min-height: 100dvh; background: #f5f5f5; padding: 24px; }
    .card { background: #fff; border-radius: 12px; padding: 32px 24px; max-width: 360px;
            text-align: center; box-shadow: 0 2px 12px rgba(0,0,0,.1); }
    h1 { font-size: 1.2rem; color: #dc2626; margin-bottom: 12px; }
    p  { color: #555; font-size: 0.95rem; }
  </style>
</head>
<body>
  <div class="card">
    <h1>Link Invalid</h1>
    <p>${msg}</p>
  </div>
</body>
</html>`;
}
