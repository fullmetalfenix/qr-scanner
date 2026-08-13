# QR Scanner MVP Plan

## Step-by-Step Implementation Guides
- OCR implementation guide: [docs/ocr-implementation-guide.md](docs/ocr-implementation-guide.md)

## Stage 0 — Requirements and Setup
- Confirm required company fields: company name, address, contact person name, contact email.
- Confirm submission button text must be exactly: **send to supervisor**.
- Define image/data retention policy and supervisor access rules.
- Create Google Cloud project and enable Vision API.
- Set up Node.js project, environment variables, and secrets handling.

## Stage 1 — Core Data and QR Backend
- Create data models: `Company`, `QrToken`, `Submission`, `SubmissionStatus`, `SupervisorNotification`.
- Build company CRUD endpoints.
- Generate unique, non-guessable QR token per company.
- Generate QR image that points to company intake URL.
- Add token validation and expiration/rotation support.

## Stage 2 — Mobile Intake Portal
- Build responsive mobile web page opened by QR scan.
- Add camera capture/image upload flow for smartphone users.
- Add upload validation (file type, size, basic abuse checks).
- Store uploaded images in object storage.
- Create submission record linked to company and token.

## Stage 3 — OCR + User Confirmation
- Send uploaded image to Google Vision OCR (Document Text Detection).
- Parse OCR response and return extracted text.
- Show editable confirmation form with extracted text.
- Add clear error/retry handling for OCR failures.
- Keep UX simple and fast for MVP.

## Stage 4 — Send to Supervisor Workflow
- Add **send to supervisor** action on confirmation form.
- Save finalized text and move submission status to `sent_to_supervisor`.
- Add supervisor dashboard queue to view incoming submissions.
- Send supervisor email notification with secure submission link.
- Track status lifecycle: `created → ocr_processed → user_confirmed → sent_to_supervisor → reviewed`.

## Stage 5 — Security and Operational Hardening
- Add API rate limiting and request throttling.
- Add authentication/authorization for admin and supervisor areas.
- Add audit logs for sensitive actions.
- Add monitoring/alerts for OCR failures and queue/email failures.
- Add retry strategy and dead-letter handling for async jobs.

## Stage 6 — Testing and MVP Release
- Unit tests: token logic, status transitions, OCR parsing, notification triggers.

- End
- Integration tests: QR scan flow end-to-end to supervisor queue/email.
- Manual mobile QA: iOS/Android, camera behavior, poor network handling.
- Security checks: invalid token, replay attempts, bad files, unauthorized access.
- Run pilot with limited companies and monitor correction rate + completion rate.

## Notes
- Google Vision OCR pricing supports an MVP-friendly free tier (first ~1000 OCR units/month at time of planning).
- Keep MVP focused on editable free-text OCR output; defer advanced field extraction until post-MVP.
- 8/8/26 Added companies/admin page for entering company info and getting qr code.