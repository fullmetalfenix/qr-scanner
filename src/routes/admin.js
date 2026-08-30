import { Router } from 'express';
import { getAllSubmissions } from '../models/submission.js';
import { getCompanyById } from '../models/company.js';

const router = Router();

// GET /admin/setup — serve company setup form
router.get('/setup', (_req, res) => {
  res.send(setupPage());
});

// GET /admin/submissions — view intake submissions
router.get('/submissions', (_req, res) => {
  const rows = getAllSubmissions()
    .slice()
    .sort((a, b) => String(b.createdAt).localeCompare(String(a.createdAt)))
    .map(submission => {
      const company = getCompanyById(submission.companyId);
      const confirmed = submission.confirmedFields || {};
      return {
        id: submission.id,
        createdAt: submission.createdAt,
        status: submission.status,
        companyFromToken: company?.name ?? 'Unknown',
        companyName: typeof submission.companyName === 'string' ? submission.companyName : '',
        quantity: typeof submission.quantity === 'string' ? submission.quantity : '',
        expirationDate: confirmed.expirationDate ?? 'Not Visible',
        lotNumber: confirmed.lotNumber ?? 'Not Visible',
        serialNumber: confirmed.serialNumber ?? 'Not Visible',
        modelNumber: confirmed.modelNumber ?? 'Not Visible',
        manufacturer: confirmed.manufacturer ?? 'Not Visible',
      };
    });

  res.send(submissionsPage(rows));
});

export default router;

// ---------------------------------------------------------------------------
// HTML helpers
// ---------------------------------------------------------------------------

function setupPage() {
  return /* html */ `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Company Setup — QR Scanner</title>
  <style>
    *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
      background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
      min-height: 100dvh;
      display: flex;
      align-items: center;
      justify-content: center;
      padding: 24px;
    }
    .container {
      background: #fff;
      border-radius: 12px;
      box-shadow: 0 20px 60px rgba(0,0,0,.3);
      padding: 40px;
      width: 100%;
      max-width: 600px;
    }
    h1 { font-size: 1.8rem; margin-bottom: 8px; color: #111; }
    p.subtitle { font-size: 0.95rem; color: #666; margin-bottom: 32px; }
    .form-group {
      margin-bottom: 20px;
    }
    label {
      display: block;
      font-size: 0.9rem;
      font-weight: 600;
      color: #333;
      margin-bottom: 6px;
    }
    input {
      width: 100%;
      padding: 12px;
      border: 1px solid #ddd;
      border-radius: 8px;
      font-size: 0.95rem;
    }
    input:focus { outline: none; border-color: #667eea; box-shadow: 0 0 0 3px rgba(102,126,234,.1); }
    .btn {
      width: 100%;
      padding: 14px;
      background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
      color: #fff;
      border: none;
      border-radius: 8px;
      font-size: 1rem;
      font-weight: 600;
      cursor: pointer;
      transition: transform .2s, box-shadow .2s;
      margin-top: 24px;
    }
    .btn:hover { transform: translateY(-2px); box-shadow: 0 10px 20px rgba(102,126,234,.3); }
    .btn:disabled { background: #ccc; cursor: not-allowed; transform: none; }
    #status {
      margin-top: 16px;
      font-size: 0.9rem;
      text-align: center;
      min-height: 1.2em;
    }
    #status.error { color: #dc2626; }
    #status.success { color: #16a34a; }
    .spinner {
      display: inline-block;
      width: 16px;
      height: 16px;
      border: 3px solid #ccc;
      border-top-color: #667eea;
      border-radius: 50%;
      animation: spin .7s linear infinite;
      vertical-align: middle;
      margin-right: 6px;
    }
    @keyframes spin { to { transform: rotate(360deg); } }
    #result {
      display: none;
      margin-top: 32px;
      padding-top: 32px;
      border-top: 1px solid #eee;
      text-align: center;
    }
    #result.shown { display: block; }
    #result h2 { font-size: 1.2rem; color: #16a34a; margin-bottom: 16px; }
    #qrImage { max-width: 100%; height: auto; border-radius: 8px; }
    #resultInfo {
      background: #f0fdf4;
      border: 1px solid #dcfce7;
      border-radius: 8px;
      padding: 16px;
      margin-top: 12px;
      font-size: 0.9rem;
      color: #166534;
      text-align: left;
    }
    .info-row { margin: 6px 0; word-break: break-all; }
    .btn-secondary {
      background: #f3f4f6;
      color: #374151;
      margin-top: 12px;
    }
    .btn-secondary:hover { background: #e5e7eb; }
    .link-row { margin-top: 12px; font-size: 0.9rem; }
    .link-row a { color: #2563eb; text-decoration: none; }
    .link-row a:hover { text-decoration: underline; }
  </style>
</head>
<body>
  <div class="container">
    <h1>Company Setup</h1>
    <p class="subtitle">Create a new company, generate a QR code, and optionally sync the record to Microsoft Lists with the QR attached.</p>
    <p class="link-row"><a href="/microsoft" target="_blank" rel="noreferrer">Connect Microsoft account</a></p>
    <p class="link-row"><a href="/admin/submissions">View intake submissions</a></p>

    <form id="setupForm">
      <div class="form-group">
        <label for="companyName">Company Name *</label>
        <input type="text" id="companyName" name="companyName" required />
      </div>

      <div class="form-group">
        <label for="address">Address *</label>
        <input type="text" id="address" name="address" required />
      </div>

      <div class="form-group">
        <label for="contactName">Contact Person Name *</label>
        <input type="text" id="contactName" name="contactName" required />
      </div>

      <div class="form-group">
        <label for="contactEmail">Contact Email *</label>
        <input type="email" id="contactEmail" name="contactEmail" required />
      </div>

      <button type="submit" class="btn" id="submitBtn">Create Company & Generate QR</button>
    </form>

    <div id="status"></div>

    <div id="result">
      <h2>✓ Company Created Successfully</h2>
      <img id="qrImage" src="" alt="QR Code" />
      <div id="resultInfo"></div>
      <button class="btn btn-secondary" onclick="resetForm()">Create Another Company</button>
    </div>
  </div>

  <script>
    const $ = id => document.getElementById(id);

    $('setupForm').addEventListener('submit', async e => {
      e.preventDefault();

      const formData = {
        name: $('companyName').value.trim(),
        address: $('address').value.trim(),
        contactName: $('contactName').value.trim(),
        contactEmail: $('contactEmail').value.trim(),
      };

      if (!formData.name || !formData.address || !formData.contactName || !formData.contactEmail) {
        setStatus('error', 'All fields are required.');
        return;
      }

      setStatus('', '<span class="spinner"></span>Creating company…');
      $('submitBtn').disabled = true;

      try {
        // Create company
        const companyRes = await fetch('/companies', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(formData),
        });
        const company = await companyRes.json();
        if (!companyRes.ok) throw new Error(company.error ?? 'Failed to create company');

        // Generate token + QR
        setStatus('', '<span class="spinner"></span>Generating QR code…');
        const tokenRes = await fetch('/companies/' + company.id + '/token', { method: 'POST' });
        const token = await tokenRes.json();
        if (!tokenRes.ok) throw new Error(token.error ?? 'Failed to generate token');

        // Show result
        showResult(company, token);
        setStatus('success', 'QR code generated! Print or save the image above.');
      } catch (err) {
        setStatus('error', err.message);
        $('submitBtn').disabled = false;
      }
    });

    function showResult(company, token) {
      $('qrImage').src = token.qrDataUrl;
      const graph = token.microsoftGraph || {};
      const listAttachment = graph.documentLink
        ? '<a href="' + graph.documentLink + '" target="_blank" rel="noreferrer">Open QR attachment</a>'
        : 'Not connected';
      const listSync = graph.rowAdded ? 'Completed' : (graph.skipped ? 'Skipped' : 'Pending');
      const syncNote = graph.warning ? '<div class="info-row"><strong>Sync note:</strong> ' + graph.warning + '</div>' : '';
      const resultHtml =
        '<div class="info-row"><strong>Company:</strong> ' + company.name + '</div>' +
        '<div class="info-row"><strong>Contact:</strong> ' + company.contactName + ' (' + company.contactEmail + ')</div>' +
        '<div class="info-row"><strong>Token:</strong> ' + token.token.substring(0, 16) + '…</div>' +
        '<div class="info-row"><strong>Expires:</strong> ' + new Date(token.expiresAt).toLocaleDateString() + '</div>' +
        '<div class="info-row"><strong>Intake URL:</strong> ' + token.intakeUrl + '</div>' +
        '<div class="info-row"><strong>List QR attachment:</strong> ' + listAttachment + '</div>' +
        '<div class="info-row"><strong>List sync:</strong> ' + listSync + '</div>' +
        syncNote;
      $('resultInfo').innerHTML = resultHtml;
      $('result').classList.add('shown');
      $('setupForm').style.display = 'none';
    }

    function resetForm() {
      $('setupForm').reset();
      $('setupForm').style.display = '';
      $('result').classList.remove('shown');
      setStatus('', '');
      $('submitBtn').disabled = false;
    }

    function setStatus(cls, html) {
      const el = $('status');
      el.className = cls;
      el.innerHTML = html;
    }
  </script>
</body>
</html>`;
}

function submissionsPage(rows) {
  const bodyRows = rows.length
    ? rows.map(row => (
      '<tr>' +
        '<td>' + escapeHtml(row.createdAt || '') + '</td>' +
        '<td>' + escapeHtml(row.status || '') + '</td>' +
        '<td>' + escapeHtml(row.companyFromToken || '') + '</td>' +
        '<td>' + escapeHtml(row.companyName || '') + '</td>' +
        '<td>' + escapeHtml(row.quantity || '') + '</td>' +
        '<td>' + escapeHtml(row.expirationDate || '') + '</td>' +
        '<td>' + escapeHtml(row.lotNumber || '') + '</td>' +
        '<td>' + escapeHtml(row.serialNumber || '') + '</td>' +
        '<td>' + escapeHtml(row.modelNumber || '') + '</td>' +
        '<td>' + escapeHtml(row.manufacturer || '') + '</td>' +
        '<td style="font-size:.75rem;word-break:break-all">' + escapeHtml(row.id || '') + '</td>' +
      '</tr>'
    )).join('')
    : '<tr><td colspan="11" style="text-align:center;color:#6b7280">No submissions yet.</td></tr>';

  return /* html */ `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Intake Submissions — QR Scanner</title>
  <style>
    *, *::before, *::after { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
      background: #f9fafb;
      color: #111827;
      padding: 18px;
    }
    .topbar {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 14px;
      gap: 12px;
      flex-wrap: wrap;
    }
    h1 { margin: 0; font-size: 1.2rem; }
    a { color: #2563eb; text-decoration: none; }
    a:hover { text-decoration: underline; }
    .table-wrap {
      width: 100%;
      overflow: auto;
      background: #fff;
      border: 1px solid #e5e7eb;
      border-radius: 10px;
    }
    table {
      width: 100%;
      min-width: 1120px;
      border-collapse: collapse;
      font-size: 0.85rem;
    }
    th, td {
      padding: 10px 8px;
      border-bottom: 1px solid #e5e7eb;
      text-align: left;
      vertical-align: top;
    }
    th {
      position: sticky;
      top: 0;
      background: #f3f4f6;
      font-weight: 600;
      z-index: 1;
    }
    tr:hover td { background: #f9fafb; }
  </style>
</head>
<body>
  <div class="topbar">
    <h1>Intake Submissions</h1>
    <a href="/admin/setup">Back to company setup</a>
  </div>

  <div class="table-wrap">
    <table>
      <thead>
        <tr>
          <th>Created</th>
          <th>Status</th>
          <th>Company (Token)</th>
          <th>Company Name (Form)</th>
          <th>Quantity</th>
          <th>Expiration Date</th>
          <th>Lot Number</th>
          <th>Serial Number</th>
          <th>Model Number</th>
          <th>Manufacturer</th>
          <th>Submission ID</th>
        </tr>
      </thead>
      <tbody>${bodyRows}</tbody>
    </table>
  </div>
</body>
</html>`;
}

function escapeHtml(value) {
  const text = String(value ?? '');
  return text
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&#39;');
}
