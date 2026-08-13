# OCR Implementation Guide (Medical Expiration Labels)

This guide walks through the current QR intake app integration for OCR on medical equipment expiration labels.

## 1) What this implementation does

- Uploads a label photo from the intake page.
- Runs OCR using Google Vision Document Text Detection.
- Extracts editable fields:
  - expirationDate (normalized to YYYY-MM-DD when possible)
  - lotNumber
  - serialNumber
  - modelNumber
  - manufacturer
  - rawOcrText (fallback)
- Lets user edit fields before final submit.
- Shows local "Sent for confirmation" popup only (no external email/SMS yet).

## 2) Required signups and setup

### Google Cloud

1. Sign in at Google Cloud Console.
2. Create or select a project.
3. Enable billing for that project.
4. Enable Vision API.
5. Create credentials:
   - Option A: API key restricted to Vision API
   - Option B: Service account key JSON (preferred for server-to-server)
6. Set quota and budget alerts.

## 3) Local secrets and env setup

1. Copy .env.local.example to .env.local.
2. Fill in required values:
   - PORT
   - BASE_URL
   - GOOGLE_CLOUD_PROJECT_ID
   - one of:
     - GOOGLE_VISION_API_KEY
     - GOOGLE_APPLICATION_CREDENTIALS (absolute path to service account JSON)
3. Store credential JSON outside tracked source paths (recommended: secrets/ local only).
4. Confirm .gitignore prevents committing secrets.

## 4) Code path overview

- OCR service: src/services/ocr.js
- Upload middleware: src/middleware/upload.js
- Intake flow/API + UI template: src/routes/intake.js
- Submission persistence model: src/models/submission.js
- Runtime config: src/config.js

## 5) Implementation steps

### Step 1 — OCR output contract

In src/services/ocr.js:

- Keep existing Vision OCR call.
- Return an object containing:
  - text
  - extractedFields
  - extractionMeta (optional confidence flags)
- Add parser helpers for common label patterns:
  - EXP, EXPIRATION, EXP DATE
  - LOT, BATCH
  - SN, SERIAL
  - MODEL, PART
  - MFR, MANUFACTURER

### Step 2 — Date normalization

Normalize recognized date formats to YYYY-MM-DD:

- MM/DD/YYYY
- M/D/YY
- YYYY-MM-DD
- DD-MMM-YYYY (if month token recognized)

If uncertain, preserve original token in extractedFields.expirationDateRaw and leave expirationDate null.

### Step 3 — Persist extracted and confirmed fields

In src/models/submission.js:

- Add fields for extractedFields and confirmedFields.
- Keep ocrText for audit and manual fallback.

### Step 4 — Update upload endpoint response

In src/routes/intake.js upload route:

- After OCR, return:
  - submissionId
  - companyName
  - ocrText
  - extractedFields
  - ocrError (if any)

### Step 5 — Editable UI fields

In src/routes/intake.js HTML template:

- Replace textarea-only confirm step with inputs for:
  - expirationDate
  - lotNumber
  - serialNumber
  - modelNumber
  - manufacturer
  - rawOcrText textarea
- Prefill values from upload response.
- Keep manual edits allowed for all fields.

### Step 6 — Confirm endpoint payload

In src/routes/intake.js confirm route:

- Accept JSON payload:

{
  "confirmedFields": {
    "expirationDate": "2027-04-30",
    "lotNumber": "L-23118",
    "serialNumber": "SN-99812",
    "modelNumber": "MD-44",
    "manufacturer": "Acme Med",
    "rawOcrText": "..."
  }
}

- Re-normalize expirationDate server-side.
- Persist confirmedFields.
- Return success status for popup UX.

### Step 7 — Local popup confirmation only

In intake front-end logic:

- On successful confirm response, show popup/toast:
  - "Sent for confirmation"
- Do not call any email/SMS provider yet.

## 6) API contract (MVP)

### POST /intake/:token/upload

Response example:

{
  "submissionId": "sub_123",
  "companyName": "Northside Clinic",
  "ocrText": "EXP 04/30/2027 LOT L-23118 ...",
  "extractedFields": {
    "expirationDate": "2027-04-30",
    "expirationDateRaw": "04/30/2027",
    "lotNumber": "L-23118",
    "serialNumber": "SN-99812",
    "modelNumber": "MD-44",
    "manufacturer": "Acme Med",
    "rawOcrText": "EXP 04/30/2027 LOT L-23118 ..."
  },
  "ocrError": null
}

### POST /intake/:token/confirm/:submissionId

Request body:

{
  "confirmedFields": {
    "expirationDate": "2027-04-30",
    "lotNumber": "L-23118",
    "serialNumber": "SN-99812",
    "modelNumber": "MD-44",
    "manufacturer": "Acme Med",
    "rawOcrText": "EXP 04/30/2027 LOT L-23118 ..."
  }
}

Response body:

{
  "submissionId": "sub_123",
  "status": "user_confirmed",
  "sent": true
}

## 7) Sanity checklist

1. Upload a clear label photo and verify fields populate.
2. Upload a blurry label and verify fallback raw text remains editable.
3. Edit extracted values and submit.
4. Verify local popup appears.
5. Verify status and confirmed fields stored for submission.
6. Verify no secrets appear in git status.

## 8) Common issues

- Empty OCR text:
  - Check Vision API enabled and billing active.
  - Verify credential env values.
- Date not parsed:
  - Keep raw value and correct manually.
- Secret leakage risk:
  - Confirm .env.local and key files are git-ignored.
