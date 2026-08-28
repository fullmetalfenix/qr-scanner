import { Router } from 'express';
import {
  disconnectMicrosoftGraph,
  getMicrosoftGraphDiagnostics,
  getMicrosoftGraphStatus,
  startMicrosoftGraphDeviceCodeFlow,
} from '../services/microsoftGraph.js';

const router = Router();

router.get('/', (_req, res) => {
  res.send(microsoftPage());
});

router.get('/status', (_req, res) => {
  res.json(getMicrosoftGraphStatus());
});

router.get('/diagnostics', async (_req, res) => {
  try {
    const diagnostics = await getMicrosoftGraphDiagnostics();
    res.status(diagnostics.ok ? 200 : 400).json(diagnostics);
  } catch (error) {
    res.status(500).json({
      ok: false,
      message: error?.message ?? 'Failed to run diagnostics',
    });
  }
});

router.post('/connect', async (_req, res) => {
  try {
    const deviceCode = await startMicrosoftGraphDeviceCodeFlow();
    res.json({
      ok: true,
      userCode: deviceCode.user_code,
      verificationUri: deviceCode.verification_uri,
      message: deviceCode.message,
      expiresIn: deviceCode.expires_in,
    });
  } catch (error) {
    res.status(400).json({ ok: false, error: error?.message ?? 'Failed to start connection' });
  }
});

router.post('/disconnect', async (_req, res) => {
  await disconnectMicrosoftGraph();
  res.json({ ok: true });
});

export default router;

function microsoftPage() {
  return /* html */ `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Microsoft Sync — QR Scanner</title>
  <style>
    body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif; background: #f5f7fb; min-height: 100dvh; display: flex; align-items: center; justify-content: center; padding: 24px; }
    .card { background: #fff; border-radius: 16px; box-shadow: 0 20px 60px rgba(15, 23, 42, .12); width: 100%; max-width: 760px; padding: 32px; }
    h1 { margin-bottom: 8px; color: #0f172a; }
    p { color: #475569; line-height: 1.5; }
    .panel { background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 12px; padding: 16px; margin-top: 16px; }
    .btn { margin-top: 16px; padding: 12px 16px; border: 0; border-radius: 10px; background: #2563eb; color: #fff; font-weight: 600; cursor: pointer; }
    .btn.secondary { background: #e2e8f0; color: #0f172a; margin-left: 8px; }
    .btn:disabled { opacity: .6; cursor: not-allowed; }
    code { background: #e2e8f0; padding: 2px 6px; border-radius: 6px; }
    .row { margin-top: 10px; word-break: break-word; }
    .muted { color: #64748b; font-size: .92rem; }
    a { color: #2563eb; }
  </style>
</head>
<body>
  <div class="card">
    <h1>Microsoft Lists Sync</h1>
    <p>Connect your Microsoft 365 business account to create a List item for each company and attach the generated QR code image.</p>

    <div class="panel" id="statusBox">Loading status…</div>

    <button class="btn" id="connectBtn">Connect Microsoft account</button>
    <button class="btn secondary" id="disconnectBtn">Disconnect</button>

    <div class="panel">
      <div class="row"><strong>Site ID:</strong> <span id="listSiteId"></span></div>
      <div class="row"><strong>List ID:</strong> <span id="listId"></span></div>
      <div class="row"><strong>List name:</strong> <span id="listName"></span></div>
      <div class="row"><strong>QR folder:</strong> <span id="qrFolderPath"></span></div>
      <div class="row muted">If you have not connected yet, click Connect and follow the device-code prompt from Microsoft.</div>
    </div>
  </div>

  <script>
    const $ = id => document.getElementById(id);

    async function refreshStatus() {
      const res = await fetch('/microsoft/status');
      const data = await res.json();
      $('listSiteId').textContent = data.listSiteId || 'Not configured';
      $('listId').textContent = data.listId || 'Not configured';
      $('listName').textContent = data.listName || 'Not configured';
      $('qrFolderPath').textContent = data.qrFolderPath || 'Not configured';

      if (!data.configured) {
        $('statusBox').innerHTML = 'Microsoft Graph is not configured yet. Add MICROSOFT_GRAPH_CLIENT_ID and Microsoft List settings.';
      } else if (data.connected) {
        $('statusBox').innerHTML = 'Connected. List item creation and QR attachment will run automatically on the next company creation.';
      } else if (data.pendingAuth) {
        $('statusBox').innerHTML = 'Pending sign-in. Go to <a href="' + data.pendingAuth.verificationUri + '" target="_blank" rel="noreferrer">' + data.pendingAuth.verificationUri + '</a> and enter code <code>' + data.pendingAuth.userCode + '</code>.';
      } else {
        $('statusBox').textContent = 'Not connected yet.';
      }
    }

    $('connectBtn').addEventListener('click', async () => {
      $('connectBtn').disabled = true;
      try {
        const res = await fetch('/microsoft/connect', { method: 'POST' });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error || 'Failed to start sign-in');
        $('statusBox').innerHTML = 'Go to <a href="' + data.verificationUri + '" target="_blank" rel="noreferrer">' + data.verificationUri + '</a> and enter code <code>' + data.userCode + '</code>.';
      } catch (err) {
        $('statusBox').textContent = err.message;
      } finally {
        $('connectBtn').disabled = false;
        refreshStatus();
      }
    });

    $('disconnectBtn').addEventListener('click', async () => {
      await fetch('/microsoft/disconnect', { method: 'POST' });
      refreshStatus();
    });

    refreshStatus();
    setInterval(refreshStatus, 5000);
  </script>
</body>
</html>`;
}