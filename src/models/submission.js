import { randomUUID } from 'crypto';
import { submissions } from '../store.js';

/**
 * SubmissionStatus enum
 */
export const SubmissionStatus = Object.freeze({
  CREATED:            'created',
  OCR_PROCESSED:      'ocr_processed',
  USER_CONFIRMED:     'user_confirmed',
  SENT_TO_SUPERVISOR: 'sent_to_supervisor',
  REVIEWED:           'reviewed',
});

/**
 * Submission fields:
 *   id, companyId, token, imagePath, ocrText, status, createdAt, updatedAt
 */

export function createSubmission({ companyId, token, imagePath }) {
  const id = randomUUID();
  const now = new Date().toISOString();
  const submission = {
    id,
    companyId,
    token,
    imagePath: imagePath ?? null,
    ocrText: null,
    extractedFields: null,
    confirmedFields: null,
    status: SubmissionStatus.CREATED,
    createdAt: now,
    updatedAt: now,
  };
  submissions.set(id, submission);
  return submission;
}

export function getSubmissionById(id) {
  return submissions.get(id) ?? null;
}

export function updateSubmissionStatus(id, status, extra = {}) {
  const existing = submissions.get(id);
  if (!existing) return null;
  const updated = { ...existing, ...extra, status, updatedAt: new Date().toISOString() };
  submissions.set(id, updated);
  return updated;
}

export function getSubmissionsByCompany(companyId) {
  return Array.from(submissions.values()).filter(s => s.companyId === companyId);
}

export function getAllSubmissions() {
  return Array.from(submissions.values());
}
