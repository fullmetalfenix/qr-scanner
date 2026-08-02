import express from 'express';
import dotenv from 'dotenv';
import { config } from './config.js';
import companiesRouter from './routes/companies.js';
import tokensRouter from './routes/tokens.js';

dotenv.config();

const app = express();
app.use(express.json());

// Health check
app.get('/health', (_req, res) => {
  res.json({ status: 'ok' });
});

// Stage 1 routes
app.use('/companies', companiesRouter);
app.use('/companies', tokensRouter);   // POST /companies/:id/token, GET /companies/:id/tokens
app.use('/', tokensRouter);             // GET /tokens/:token/validate

app.listen(config.port, () => {
  console.log(`QR Scanner API listening on port ${config.port}`);
});