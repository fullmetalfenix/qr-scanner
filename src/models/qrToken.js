import { randomBytes } from 'crypto';
import { qrTokens } from '../store.js';

const TOKEN_EXPIRY_DAYS = 365;

/**
 * QrToken fields:
 *   token, companyId, createdAt, expiresAt, active
 */

export function generateToken(companyId) {
  // Invalidate any existing active token for this company
  for (const [tok, data] of qrTokens.entries()) {
    if (data.companyId === companyId && data.active) {
      qrTokens.set(tok, { ...data, active: false });
    }
  }

  const token = randomBytes(32).toString('hex');
  const createdAt = new Date();
  const expiresAt = new Date(createdAt);
  expiresAt.setDate(expiresAt.getDate() + TOKEN_EXPIRY_DAYS);

  const record = {
    token,
    companyId,
    createdAt: createdAt.toISOString(),
    expiresAt: expiresAt.toISOString(),
    active: true,
  };
  qrTokens.set(token, record);
  return record;
}

export function validateToken(token) {
  const record = qrTokens.get(token);
  if (!record) return { valid: false, reason: 'not_found' };
  if (!record.active) return { valid: false, reason: 'inactive' };
  if (new Date() > new Date(record.expiresAt)) return { valid: false, reason: 'expired' };
  return { valid: true, record };
}

export function getTokensByCompany(companyId) {
  return Array.from(qrTokens.values()).filter(t => t.companyId === companyId);
}
