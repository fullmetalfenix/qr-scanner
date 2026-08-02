/**
 * In-memory data store — MVP only.
 * Replace with a real database (e.g. PostgreSQL, SQLite) post-MVP.
 */

export const companies = new Map();      // id → Company
export const qrTokens  = new Map();      // token → QrToken
export const submissions = new Map();    // id → Submission
