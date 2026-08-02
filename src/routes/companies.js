import { Router } from 'express';
import {
  createCompany,
  getAllCompanies,
  getCompanyById,
  updateCompany,
  deleteCompany,
} from '../models/company.js';

const router = Router();

// GET /companies
router.get('/', (_req, res) => {
  res.json(getAllCompanies());
});

// GET /companies/:id
router.get('/:id', (req, res) => {
  const company = getCompanyById(req.params.id);
  if (!company) return res.status(404).json({ error: 'Company not found' });
  res.json(company);
});

// POST /companies
router.post('/', (req, res) => {
  const { name, address, contactName, contactEmail } = req.body;
  if (!name || !address || !contactName || !contactEmail) {
    return res.status(400).json({ error: 'name, address, contactName, and contactEmail are required' });
  }
  const company = createCompany({ name, address, contactName, contactEmail });
  res.status(201).json(company);
});

// PATCH /companies/:id
router.patch('/:id', (req, res) => {
  const updated = updateCompany(req.params.id, req.body);
  if (!updated) return res.status(404).json({ error: 'Company not found' });
  res.json(updated);
});

// DELETE /companies/:id
router.delete('/:id', (req, res) => {
  const deleted = deleteCompany(req.params.id);
  if (!deleted) return res.status(404).json({ error: 'Company not found' });
  res.status(204).send();
});

export default router;
