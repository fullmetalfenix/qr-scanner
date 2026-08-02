import { randomUUID } from 'crypto';
import { companies } from '../store.js';

/**
 * Company fields:
 *   id, name, address, contactName, contactEmail, createdAt
 */

export function createCompany({ name, address, contactName, contactEmail }) {
  const id = randomUUID();
  const company = { id, name, address, contactName, contactEmail, createdAt: new Date().toISOString() };
  companies.set(id, company);
  return company;
}

export function getAllCompanies() {
  return Array.from(companies.values());
}

export function getCompanyById(id) {
  return companies.get(id) ?? null;
}

export function updateCompany(id, fields) {
  const existing = companies.get(id);
  if (!existing) return null;
  const updated = { ...existing, ...fields };
  companies.set(id, updated);
  return updated;
}

export function deleteCompany(id) {
  return companies.delete(id);
}
