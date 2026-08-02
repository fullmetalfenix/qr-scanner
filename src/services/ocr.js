import { readFileSync } from 'fs';
import { config } from '../config.js';

/**
 * Calls Google Vision Document Text Detection on a local image file.
 * Returns the full extracted text string, or throws on failure.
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

  return annotation?.fullTextAnnotation?.text ?? '';
}
