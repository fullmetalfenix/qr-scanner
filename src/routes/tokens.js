import { Router } from 'express';
import QRCode from 'qrcode';
import { mkdirSync } from 'fs';
import { generateToken, validateToken, getTokensByCompany } from '../models/qrToken.js';
import { getCompanyById } from '../models/company.js';
import { config } from '../config.js';
import { syncCompanyToMicrosoftGraph, getMicrosoftGraphStatus } from '../services/microsoftGraph.js';

const router = Router();
mkdirSync('uploads/qr', { recursive: true });

// POST /companies/:id/token  — generate (or rotate) a QR token for a company
router.post('/:id/token', async (req, res) => {
  const company = getCompanyById(req.params.id);
  if (!company) return res.status(404).json({ error: 'Company not found' });

  const tokenRecord = generateToken(company.id);
  const intakeUrl = `${config.baseUrl}/intake/${tokenRecord.token}`;
  const qrDataUrl = await QRCode.toDataURL(intakeUrl);
  const qrFileName = `${company.id}.png`;
  const qrDiskPath = `uploads/qr/${qrFileName}`;
  const qrPublicPath = `/uploads/qr/${qrFileName}`;
  await QRCode.toFile(qrDiskPath, intakeUrl);

  const graphStatus = await syncCompanyToMicrosoftGraph({
    company,
    qrDiskPath,
    qrFileName,
    intakeUrl,
  });

  res.status(201).json({
    token: tokenRecord.token,
    expiresAt: tokenRecord.expiresAt,
    intakeUrl,
    qrDataUrl,   // base64 PNG — render in an <img> tag
    qrImagePath: qrPublicPath,
    microsoftGraph: graphStatus,
  });
});

// GET /companies/:id/tokens  — list all tokens for a company
router.get('/:id/tokens', (req, res) => {
  const company = getCompanyById(req.params.id);
  if (!company) return res.status(404).json({ error: 'Company not found' });
  res.json(getTokensByCompany(company.id));
});

// GET /tokens/:token/validate  — validate a token
router.get('/tokens/:token/validate', (req, res) => {
  const result = validateToken(req.params.token);
  if (!result.valid) return res.status(401).json({ valid: false, reason: result.reason });
  res.json({ valid: true, companyId: result.record.companyId, expiresAt: result.record.expiresAt });
});

export default router;
