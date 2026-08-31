import { readFileSync } from 'fs';
import path from 'path';
import { config } from '../config.js';

const NOT_VISIBLE = 'Not Visible';

/**
 * Sends up to 10 images to Gemini and returns a summary + CSV of medical goods identified.
 * Returns { summary, csvText, rows } where rows = [{ itemName, itemQuantity, confidenceScore }].
 */
export async function analyzeMixedPallet(imagePaths) {
  if (!config.geminiApiKey) {
    throw new Error('GOOGLE_GENAI_API_KEY (or GEMINI_API_KEY) is not configured');
  }

  const imageParts = imagePaths.map(p => ({
    inlineData: {
      mimeType: mimeTypeForImage(p),
      data: readFileSync(p).toString('base64'),
    },
  }));

  const prompt = [
    'You are analyzing photos of a donation pallet or collection of medical goods.',
    'ONLY identify medical goods, medical devices, and medical supplies.',
    'IGNORE and EXCLUDE: pallets, boxes/shipping materials, packing foam/wrap, furniture,',
    'shelving, carts, or anything that is not a medical good.',
    'If some visible medical-related items cannot be identified specifically, include them as generic line items.',
    'Examples: "3 Generic Medium Sized Boxes", "2 Unidentified Wrapped Medical Device Units",',
    'or "40 square feet of wrapped unidentified medical items".',
    'Use these generic fallback items only for likely medical goods that are not discernable enough to name precisely.',
    '',
    'Return ONLY valid JSON (no markdown, no extra text) with exactly two keys:',
    '  "summary": a plain-English paragraph summarizing what medical goods are present overall.',
    '  "items": an array of objects, each with:',
    '    "itemName": string — the name/description of the medical item',
    '    "itemQuantity": string — estimated quantity (e.g. "12 boxes", "3 units")',
    '    "confidenceScore": number between 0 and 1 (e.g. 0.85)',
    '',
    'If no medical goods are identifiable, return an empty items array and say so in summary.',
  ].join('\n');

  const modelCandidates = candidateGeminiModels(config.geminiModel);
  let json = null;
  let lastError = null;

  for (const modelName of modelCandidates) {
    const response = await fetch(
      `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(modelName)}:generateContent?key=${config.geminiApiKey}`,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          contents: [{ parts: [{ text: prompt }, ...imageParts] }],
          generationConfig: { temperature: 0, responseMimeType: 'application/json' },
        }),
      }
    );

    if (response.ok) {
      json = await response.json();
      break;
    }

    const errText = await response.text();
    lastError = `Gemini model '${modelName}' failed (${response.status}): ${errText}`;
    if (response.status !== 404) {
      throw new Error(`Gemini API error ${response.status}: ${errText}`);
    }
  }

  if (!json) {
    throw new Error(lastError ?? 'Gemini API error: no model returned a successful response');
  }

  const modelText = extractGeminiText(json);
  let parsed = null;

  try {
    parsed = JSON.parse(modelText);
  } catch {
    const fenced = modelText.match(/```(?:json)?\s*([\s\S]*?)\s*```/i);
    if (fenced?.[1]) {
      try { parsed = JSON.parse(fenced[1]); } catch { /* continue */ }
    }
    if (!parsed) {
      const first = modelText.indexOf('{');
      const last = modelText.lastIndexOf('}');
      if (first >= 0 && last > first) {
        try { parsed = JSON.parse(modelText.slice(first, last + 1)); } catch { /* continue */ }
      }
    }
  }

  const summary = typeof parsed?.summary === 'string' ? parsed.summary.trim() : modelText.trim();
  const rawItems = Array.isArray(parsed?.items) ? parsed.items : [];

  const rows = rawItems.map(item => ({
    itemName: String(item.itemName ?? item.name ?? '').trim(),
    itemQuantity: String(item.itemQuantity ?? item.quantity ?? '').trim(),
    confidenceScore: typeof item.confidenceScore === 'number'
      ? Math.round(item.confidenceScore * 100) / 100
      : parseFloat(item.confidenceScore) || 0,
  })).filter(r => r.itemName.length > 0);

  const csvLines = [
    'item name,item quantity,confidence score',
    ...rows.map(r =>
      [csvEscape(r.itemName), csvEscape(r.itemQuantity), String(r.confidenceScore)].join(',')
    ),
  ];
  const csvText = csvLines.join('\r\n');

  return { summary, csvText, rows };
}

function csvEscape(value) {
  const str = String(value ?? '');
  if (str.includes(',') || str.includes('"') || str.includes('\n')) {
    return '"' + str.replace(/"/g, '""') + '"';
  }
  return str;
}

/**
 * Calls Google Vision Document Text Detection on a local image file.
 * Returns extracted text and parsed expiration-label fields.
 */
export async function extractTextFromImage(imagePath) {
  if (config.extractionProvider === 'gemini') {
    return extractTextFromImageWithGemini(imagePath);
  }

  return extractTextFromImageWithVision(imagePath);
}

async function extractTextFromImageWithVision(imagePath) {
  if (!config.googleVisionApiKey) {
    throw new Error('GOOGLE_VISION_API_KEY is not configured');
  }

  const imageBytes = readFileSync(imagePath).toString('base64');

  const response = await fetch(
    `https://vision.googleapis.com/v1/images:annotate?key=${config.googleVisionApiKey}`,
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        requests: [
          {
            image: { content: imageBytes },
            features: [{ type: 'DOCUMENT_TEXT_DETECTION' }],
          },
        ],
      }),
    }
  );

  if (!response.ok) {
    const err = await response.text();
    throw new Error(`Vision API error ${response.status}: ${err}`);
  }

  const json = await response.json();
  const annotation = json.responses?.[0];

  if (annotation?.error) {
    throw new Error(`Vision API returned error: ${annotation.error.message}`);
  }

  const rawText = annotation?.fullTextAnnotation?.text ?? '';
  return {
    rawText,
    extractedFields: extractExpirationLabelFields(rawText),
  };
}

async function extractTextFromImageWithGemini(imagePath) {
  if (!config.geminiApiKey) {
    throw new Error('GOOGLE_GENAI_API_KEY (or GEMINI_API_KEY) is not configured');
  }

  const imageBytes = readFileSync(imagePath).toString('base64');
  const mimeType = mimeTypeForImage(imagePath);
  const modelCandidates = candidateGeminiModels(config.geminiModel);
  let json = null;
  let lastError = null;

  for (const modelName of modelCandidates) {
    const response = await fetch(
      `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(modelName)}:generateContent?key=${config.geminiApiKey}`,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          contents: [
            {
              parts: [
                {
                  text: [
                    'Extract information from this medical label image.',
                    'Return ONLY JSON (no markdown, no extra text) with EXACT keys:',
                    'expirationDate, expirationDateRaw, lotNumber, serialNumber, modelNumber, manufacturer, additionalInformation',
                    "Rules:",
                    "- Use 'Not Visible' when missing",
                    "- expirationDate must be YYYY-MM-DD when possible",
                    "- Put all other readable text into additionalInformation",
                  ].join('\n'),
                },
                {
                  inlineData: {
                    mimeType,
                    data: imageBytes,
                  },
                },
              ],
            },
          ],
          generationConfig: {
            temperature: 0,
            responseMimeType: 'application/json',
          },
        }),
      }
    );

    if (response.ok) {
      json = await response.json();
      break;
    }

    const errText = await response.text();
    lastError = `Gemini model '${modelName}' failed (${response.status}): ${errText}`;

    if (response.status !== 404) {
      throw new Error(`Gemini API error ${response.status}: ${errText}`);
    }
  }

  if (!json) {
    throw new Error(lastError ?? 'Gemini API error: no model returned a successful response');
  }

  const modelText = extractGeminiText(json);
  const parsed = tryParseGeminiExtractionJson(modelText);

  const extractedFields = parsed
    ? normalizeGeminiFields(parsed)
    : extractExpirationLabelFields(modelText);

  return {
    rawText: extractedFields.additionalInformation === NOT_VISIBLE ? modelText : extractedFields.additionalInformation,
    extractedFields,
  };
}

function candidateGeminiModels(primaryModel) {
  return [primaryModel].filter(value => typeof value === 'string' && value.trim().length > 0);
}

function extractGeminiText(responseJson) {
  const text = responseJson?.candidates?.[0]?.content?.parts
    ?.map(part => part?.text ?? '')
    .join('\n')
    .trim();
  return text || '';
}

function tryParseGeminiExtractionJson(text) {
  if (!text) return null;

  try {
    return JSON.parse(text);
  } catch {
    // continue
  }

  const fenced = text.match(/```(?:json)?\s*([\s\S]*?)\s*```/i);
  if (fenced?.[1]) {
    try {
      return JSON.parse(fenced[1]);
    } catch {
      // continue
    }
  }

  const firstBrace = text.indexOf('{');
  const lastBrace = text.lastIndexOf('}');
  if (firstBrace >= 0 && lastBrace > firstBrace) {
    const candidate = text.slice(firstBrace, lastBrace + 1);
    try {
      return JSON.parse(candidate);
    } catch {
      return null;
    }
  }

  return null;
}

function normalizeGeminiFields(value) {
  const source = value && typeof value === 'object' ? value : {};
  const expirationDateRaw = normalizeVisible(source.expirationDateRaw);
  const normalizedDate = normalizeDateToIso(source.expirationDate);
  const additionalInformation = normalizeVisible(source.additionalInformation);

  return {
    expirationDate: normalizedDate ?? (normalizeVisible(source.expirationDate) === NOT_VISIBLE ? NOT_VISIBLE : normalizeVisible(source.expirationDate)),
    expirationDateRaw,
    lotNumber: normalizeVisible(source.lotNumber),
    serialNumber: normalizeVisible(source.serialNumber),
    modelNumber: normalizeVisible(source.modelNumber),
    manufacturer: normalizeVisible(source.manufacturer),
    additionalInformation,
    rawOcrText: additionalInformation,
  };
}

function normalizeVisible(value) {
  if (typeof value !== 'string') return NOT_VISIBLE;
  const trimmed = value.trim();
  return trimmed.length ? trimmed : NOT_VISIBLE;
}

function mimeTypeForImage(imagePath) {
  const ext = path.extname(imagePath).toLowerCase();
  if (ext === '.png') return 'image/png';
  if (ext === '.webp') return 'image/webp';
  if (ext === '.heic') return 'image/heic';
  if (ext === '.heif') return 'image/heif';
  return 'image/jpeg';
}

function extractExpirationLabelFields(rawText) {
  const text = rawText ?? '';
  const compact = text.replace(/\r/g, '');

  const expirationDateRaw =
    firstCapture(
      compact,
      /(?:exp(?:iration)?\s*(?:date)?|use\s*by|best\s*by|expires?)\s*[:\-]?\s*(\d{4}[-\/.]\d{1,2}[-\/.]\d{1,2}|\d{1,2}[-\/.]\d{1,2}[-\/.]\d{2,4}|\d{1,2}\s*[A-Za-z]{3,9}\s*\d{2,4})/i
    )
    ?? firstCapture(compact, /\b(\d{4}[-\/.]\d{1,2}[-\/.]\d{1,2})\b/)
    ?? firstCapture(compact, /\b(\d{1,2}[-\/.]\d{1,2}[-\/.]\d{2,4})\b/)
    ?? firstCapture(compact, /\b(\d{1,2}\s*[A-Za-z]{3,9}\s*\d{2,4})\b/)
    ?? firstCapture(compact, /\b([A-Za-z]{3,9}\s+\d{1,2},?\s+\d{2,4})\b/);

  const expirationDate = normalizeDateToIso(expirationDateRaw);

  const lotNumber =
    firstCapture(compact, /\b(?:lot|batch|lot\s*#|batch\s*#)\b\s*[:\-]?\s*([A-Z0-9][A-Z0-9\-\.]*)/i)
    ?? NOT_VISIBLE;
  const serialNumber =
    firstCapture(compact, /\b(?:serial|s\/?n|sn|serial\s*#)\b\s*[:\-]?\s*([A-Z0-9][A-Z0-9\-\.]*)/i)
    ?? NOT_VISIBLE;
  const modelNumber =
    firstCapture(compact, /\b(?:model|part|p\/?n|part\s*#|model\s*#)\b\s*[:\-]?\s*([A-Z0-9][A-Z0-9\-\.]*)/i)
    ?? NOT_VISIBLE;
  const manufacturer =
    firstCapture(compact, /\b(?:manufacturer|mfg|mfr)\b\s*[:\-]?\s*([^\n]+)/i)
    ?? NOT_VISIBLE;

  return {
    expirationDate: expirationDate ?? NOT_VISIBLE,
    expirationDateRaw: expirationDateRaw?.trim() ?? NOT_VISIBLE,
    lotNumber,
    serialNumber,
    modelNumber,
    manufacturer: manufacturer?.trim() ?? NOT_VISIBLE,
    additionalInformation: text.trim() || NOT_VISIBLE,
    rawOcrText: text.trim() || NOT_VISIBLE,
  };
}

function firstCapture(text, pattern) {
  const match = text.match(pattern);
  return match?.[1]?.trim() ?? null;
}

function normalizeDateToIso(input) {
  if (!input) return null;

  const value = input.trim();

  const compactNamed = value.replace(/\s+/g, '');
  const dmyNamed = compactNamed.match(/^(\d{1,2})([A-Za-z]{3,9})(\d{2,4})$/);
  if (dmyNamed) {
    const monthIndex = monthTokenToNumber(dmyNamed[2]);
    if (monthIndex) {
      const year = dmyNamed[3].length === 2 ? `20${dmyNamed[3]}` : dmyNamed[3];
      return toIso(year, String(monthIndex), dmyNamed[1]);
    }
  }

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

function monthTokenToNumber(token) {
  const normalized = token.toLowerCase();
  const months = {
    jan: 1,
    january: 1,
    feb: 2,
    february: 2,
    mar: 3,
    march: 3,
    apr: 4,
    april: 4,
    may: 5,
    jun: 6,
    june: 6,
    jul: 7,
    july: 7,
    aug: 8,
    august: 8,
    sep: 9,
    sept: 9,
    september: 9,
    oct: 10,
    october: 10,
    nov: 11,
    november: 11,
    dec: 12,
    december: 12,
  };
  return months[normalized] ?? null;
}

function toIso(year, month, day) {
  const y = Number(year);
  const m = Number(month);
  const d = Number(day);
  if (!Number.isInteger(y) || !Number.isInteger(m) || !Number.isInteger(d)) return null;
  if (m < 1 || m > 12 || d < 1 || d > 31) return null;
  return `${String(y).padStart(4, '0')}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
}
