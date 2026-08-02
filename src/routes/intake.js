import { Router } from 'express';
import { validateToken } from '../models/qrToken.js';
import { createSubmission, updateSubmissionStatus, getSubmissionById, SubmissionStatus } from '../models/submission.js';
import { getCompanyById } from '../models/company.js';
import { uploadMiddleware } from '../middleware/upload.js';
import { extractTextFromImage } from '../services/ocr.js';
import { mkdirSync } from 'fs';

// Ensure uploads directory exists at startup
mkdirSync('uploads', { recursive: true });

const router = Router();

// GET /intake/:token — serve the mobile intake page
router.get('/:token', (req, res) => {
  const { valid, reason } = validateToken(req.params.token);
  if (!valid) {
    return res.status(401).send(invalidPage(reason));
  }
  res.send(intakePage(req.params.token));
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
    let ocrError = null;
    try {
      ocrText = await extractTextFromImage(req.file.path);
      updateSubmissionStatus(submission.id, SubmissionStatus.OCR_PROCESSED, { ocrText });
    } catch (e) {
      ocrError = e.message;
      // Status stays CREATED — user can correct text manually or retry OCR
    }

    res.status(201).json({
      submissionId: submission.id,
      companyName: company?.name ?? 'Unknown',
      ocrText,
      ocrError,  // null on success
    });
  });
});

// POST /intake/:token/confirm/:submissionId — save confirmed text, advance status
router.post('/:token/confirm/:submissionId', jsonBody, (req, res) => {
  const { valid, reason } = validateToken(req.params.token);
  if (!valid) return res.status(401).json({ error: 'Invalid or expired token', reason });

  const submission = getSubmissionById(req.params.submissionId);
  if (!submission) return res.status(404).json({ error: 'Submission not found' });
  if (submission.token !== req.params.token) return res.status(403).json({ error: 'Token mismatch' });

  const { confirmedText } = req.body;
  if (typeof confirmedText !== 'string' || !confirmedText.trim()) {
    return res.status(400).json({ error: 'confirmedText is required' });
  }

  const updated = updateSubmissionStatus(submission.id, SubmissionStatus.USER_CONFIRMED, {
    ocrText: confirmedText.trim(),
  });

  res.json({ submissionId: updated.id, status: updated.status });
});

// POST /intake/:token/retry-ocr/:submissionId — re-run OCR on an already-stored image
router.post('/:token/retry-ocr/:submissionId', jsonBody, async (req, res) => {
  const { valid, reason } = validateToken(req.params.token);
  if (!valid) return res.status(401).json({ error: 'Invalid or expired token', reason });

  const submission = getSubmissionById(req.params.submissionId);
  if (!submission) return res.status(404).json({ error: 'Submission not found' });
  if (submission.token !== req.params.token) return res.status(403).json({ error: 'Token mismatch' });
  if (!submission.imagePath) return res.status(400).json({ error: 'No image on record' });

  try {
    const ocrText = await extractTextFromImage(submission.imagePath);
    updateSubmissionStatus(submission.id, SubmissionStatus.OCR_PROCESSED, { ocrText });
    res.json({ submissionId: submission.id, ocrText, ocrError: null });
  } catch (e) {
    res.status(502).json({ submissionId: submission.id, ocrText: '', ocrError: e.message });
  }
});

export default router;

// ---------------------------------------------------------------------------
// Minimal JSON body parser for confirm/retry routes
// ---------------------------------------------------------------------------
function jsonBody(req, res, next) {
  let body = '';
  req.on('data', chunk => (body += chunk));
  req.on('end', () => {
    try { req.body = body ? JSON.parse(body) : {}; } catch { req.body = {}; }
    next();
  });
}

// ---------------------------------------------------------------------------
// HTML helpers
// ---------------------------------------------------------------------------

function intakePage(token) {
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
      padding: 24px; width: 100%; max-width: 480px;
    }
    label.upload-box {
      display: flex; flex-direction: column; align-items: center;
      justify-content: center; gap: 12px;
      border: 2px dashed #bbb; border-radius: 8px;
      padding: 32px 16px; cursor: pointer; transition: border-color .2s;
    }
    label.upload-box:hover, label.upload-box.has-file { border-color: #2563eb; }
    label.upload-box svg { width: 48px; height: 48px; color: #999; }
    label.upload-box span { font-size: 0.95rem; color: #555; text-align: center; }
    label.upload-box span.hint { font-size: 0.78rem; color: #aaa; }
    input[type=file] { display: none; }
    #preview { display: none; margin-top: 16px; text-align: center; }
    #preview img { max-width: 100%; max-height: 200px; border-radius: 8px; }
    #confirmStep { display: none; }
    .section-label {
      font-size: 0.78rem; font-weight: 600; color: #888;
      text-transform: uppercase; letter-spacing: .05em; margin-bottom: 6px;
    }
    textarea {
      width: 100%; min-height: 180px; padding: 12px;
      border: 1px solid #ddd; border-radius: 8px;
      font-size: 0.95rem; line-height: 1.5; resize: vertical;
    }
    textarea:focus { outline: none; border-color: #2563eb; }
    .ocr-error-box {
      background: #fef2f2; border: 1px solid #fecaca;
      border-radius: 8px; padding: 12px 14px; margin-bottom: 12px;
      font-size: 0.88rem; color: #b91c1c;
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
    #doneStep { display: none; text-align: center; padding: 16px 0; }
    #doneStep svg { width: 56px; height: 56px; color: #16a34a; margin-bottom: 12px; }
    #doneStep p { color: #555; font-size: 0.95rem; }
  </style>
</head>
<body>
  <h1>Upload Document</h1>
  <p class="sub">Take a photo or select an image to submit for processing.</p>

  <div class="card">
    <!-- Step 1: Upload -->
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
      </form>
    </div>

    <!-- Step 2: Review & confirm extracted text -->
    <div id="confirmStep">
      <div id="ocrErrorBox" class="ocr-error-box" style="display:none"></div>
      <p class="section-label">Extracted Text — review and edit if needed</p>
      <textarea id="ocrTextArea" placeholder="No text was extracted. You can type or paste the content here."></textarea>
      <button class="btn" id="confirmBtn">Send to Supervisor</button>
      <button class="btn secondary" id="retryOcrBtn" style="display:none;margin-top:10px">Retry OCR</button>
      <button class="btn secondary" id="reUploadBtn" style="margin-top:10px">Upload a Different Image</button>
    </div>

    <!-- Step 3: Done -->
    <div id="doneStep">
      <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" stroke="currentColor">
        <path stroke-linecap="round" stroke-linejoin="round" stroke-width="1.5"
          d="M9 12.75L11.25 15 15 9.75M21 12a9 9 0 11-18 0 9 9 0 0118 0z"/>
      </svg>
      <p>Your document has been submitted successfully.</p>
    </div>

    <p id="status"></p>
  </div>

  <script>
    const TOKEN = ${JSON.stringify(token)};
    let submissionId = null;
    const $ = id => document.getElementById(id);

    // Step 1: file selection
    $('imageInput').addEventListener('change', () => {
      const file = $('imageInput').files[0];
      if (!file) return;
      $('labelText').textContent = file.name;
      $('dropLabel').classList.add('has-file');
      $('previewImg').src = URL.createObjectURL(file);
      $('preview').style.display = 'block';
      $('uploadBtn').disabled = false;
    });

    // Step 1: upload + OCR
    $('uploadForm').addEventListener('submit', async e => {
      e.preventDefault();
      if (!$('imageInput').files[0]) return;
      setStatus('', '<span class="spinner"></span>Uploading and reading document\u2026');
      $('uploadBtn').disabled = true;

      const fd = new FormData();
      fd.append('image', $('imageInput').files[0]);

      try {
        const res  = await fetch('/intake/' + TOKEN + '/upload', { method: 'POST', body: fd });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error ?? 'Upload failed');
        submissionId = data.submissionId;
        showConfirmStep(data.ocrText, data.ocrError);
      } catch (err) {
        setStatus('error', 'Upload failed: ' + err.message);
        $('uploadBtn').disabled = false;
      }
    });

    // Step 2: confirm text
    $('confirmBtn').addEventListener('click', async () => {
      const text = $('ocrTextArea').value.trim();
      setStatus('', '<span class="spinner"></span>Submitting\u2026');
      $('confirmBtn').disabled = true;

      try {
        const res  = await fetch('/intake/' + TOKEN + '/confirm/' + submissionId, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ confirmedText: text }),
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error ?? 'Confirmation failed');
        showDoneStep();
      } catch (err) {
        setStatus('error', err.message);
        $('confirmBtn').disabled = false;
      }
    });

    // Step 2: retry OCR
    $('retryOcrBtn').addEventListener('click', async () => {
      setStatus('', '<span class="spinner"></span>Retrying OCR\u2026');
      $('retryOcrBtn').disabled = true;

      try {
        const res  = await fetch('/intake/' + TOKEN + '/retry-ocr/' + submissionId, { method: 'POST' });
        const data = await res.json();
        if (data.ocrError) {
          showOcrError(data.ocrError);
        } else {
          $('ocrErrorBox').style.display = 'none';
          $('retryOcrBtn').style.display = 'none';
          $('ocrTextArea').value = data.ocrText;
          setStatus('', '');
        }
      } catch (err) {
        setStatus('error', 'Retry failed: ' + err.message);
      } finally {
        $('retryOcrBtn').disabled = false;
      }
    });

    // Step 2: go back and re-upload
    $('reUploadBtn').addEventListener('click', () => {
      submissionId = null;
      $('imageInput').value = '';
      $('previewImg').src = '';
      $('preview').style.display = 'none';
      $('labelText').textContent = 'Tap to take a photo or choose a file';
      $('dropLabel').classList.remove('has-file');
      $('uploadBtn').disabled = true;
      $('confirmStep').style.display = 'none';
      $('uploadStep').style.display = '';
      setStatus('', '');
    });

    function showConfirmStep(ocrText, ocrError) {
      $('uploadStep').style.display = 'none';
      $('ocrTextArea').value = ocrText ?? '';
      if (ocrError) {
        showOcrError(ocrError);
        $('retryOcrBtn').style.display = '';
      } else {
        $('ocrErrorBox').style.display = 'none';
        $('retryOcrBtn').style.display = 'none';
      }
      $('confirmStep').style.display = '';
      setStatus('', '');
    }

    function showOcrError(msg) {
      $('ocrErrorBox').style.display = '';
      $('ocrErrorBox').textContent = 'OCR could not read this image: ' + msg + '. You can type the content manually or retry.';
    }

    function showDoneStep() {
      $('confirmStep').style.display = 'none';
      $('doneStep').style.display = '';
      setStatus('success', '');
    }

    function setStatus(cls, html) {
      const el = $('status');
      el.className = cls;
      el.innerHTML = html;
    }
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
