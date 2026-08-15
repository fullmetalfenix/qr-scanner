import { readFileSync } from 'fs';
import { config } from '../config.js';

const NOT_VISIBLE = 'Not Visible';

/**
 * Calls Google Vision Document Text Detection on a local image file.
 * Returns extracted text and parsed expiration-label fields.
 */
export async function extractTextFromImage(imagePath) {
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
