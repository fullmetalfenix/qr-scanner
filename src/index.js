import express from 'express';
import dotenv from 'dotenv';
import { config } from './config.js';
import companiesRouter from './routes/companies.js';
import tokensRouter from './routes/tokens.js';
import intakeRouter from './routes/intake.js';
import adminRouter from './routes/admin.js';
import microsoftRouter from './routes/microsoft.js';

dotenv.config();

const app = express();
app.use(express.json());
app.use('/uploads', express.static('uploads'));

// Health check
app.get('/health', (_req, res) => {
  res.json({ status: 'ok' });
});

// Admin routes (internal setup)
app.use('/admin', adminRouter);
app.use('/microsoft', microsoftRouter);

// Stage 1 routes
app.use('/companies', companiesRouter);
app.use('/companies', tokensRouter);   // POST /companies/:id/token, GET /companies/:id/tokens
app.use('/', tokensRouter);             // GET /tokens/:token/validate

// Stage 2 routes
app.use('/intake', intakeRouter);      // GET /intake/:token  POST /intake/:token/upload

app.listen(config.port, () => {
  console.log(`QR Scanner API listening on port ${config.port}`);
});