import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'fs';
import path from 'path';
import { config } from '../config.js';

const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';
const OAUTH_BASE = `https://login.microsoftonline.com/${encodeURIComponent(config.microsoftGraphTenantId)}/oauth2/v2.0`;
const TOKEN_CACHE_PATH = config.microsoftGraphTokenCachePath;

let pendingDeviceCode = null;
let pollingPromise = null;

export function isMicrosoftGraphConfigured() {
  return Boolean(config.microsoftGraphClientId && config.microsoftGraphListSiteId && config.microsoftGraphListId);
}

export function getMicrosoftGraphStatus() {
  const cache = readTokenCache();
  const connected = Boolean(cache?.refresh_token);
  return {
    configured: isMicrosoftGraphConfigured(),
    tenantId: config.microsoftGraphTenantId,
    listSiteId: config.microsoftGraphListSiteId,
    listId: config.microsoftGraphListId,
    listName: config.microsoftGraphListName,
    qrFolderPath: config.microsoftGraphQrFolderPath,
    connected,
    tokenCachePath: TOKEN_CACHE_PATH,
    pendingAuth: pendingDeviceCode
      ? {
          userCode: pendingDeviceCode.user_code,
          verificationUri: pendingDeviceCode.verification_uri,
          message: pendingDeviceCode.message,
          expiresAt: pendingDeviceCode.expiresAt,
        }
      : null,
  };
}

export async function startMicrosoftGraphDeviceCodeFlow() {
  if (!config.microsoftGraphClientId) {
    throw new Error('MICROSOFT_GRAPH_CLIENT_ID is not configured');
  }

  const response = await fetch(`${OAUTH_BASE}/devicecode`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      client_id: config.microsoftGraphClientId,
      scope: config.microsoftGraphScopes.join(' '),
    }),
  });

  const json = await response.json();
  if (!response.ok) {
    throw new Error(json.error_description ?? 'Failed to start Microsoft sign-in');
  }

  pendingDeviceCode = {
    ...json,
    expiresAt: Date.now() + Number(json.expires_in ?? 900) * 1000,
  };

  if (!pollingPromise) {
    pollingPromise = pollForDeviceCodeTokens(pendingDeviceCode).finally(() => {
      pollingPromise = null;
    });
  }

  return pendingDeviceCode;
}

export async function disconnectMicrosoftGraph() {
  pendingDeviceCode = null;
  if (existsSync(TOKEN_CACHE_PATH)) {
    try {
      writeFileSync(TOKEN_CACHE_PATH, '', 'utf8');
    } catch {
      // ignore
    }
  }
}

export async function getMicrosoftGraphDiagnostics() {
  const diagnostics = {
    configured: isMicrosoftGraphConfigured(),
    connected: Boolean(readTokenCache()?.refresh_token),
    checks: {
      token: { ok: false },
      site: { ok: false },
      list: { ok: false },
      fields: { ok: false, missing: [] },
    },
  };

  if (!diagnostics.configured) {
    return {
      ...diagnostics,
      ok: false,
      message: 'Microsoft Graph is not configured. Set MICROSOFT_GRAPH_CLIENT_ID, MICROSOFT_GRAPH_LIST_SITE_ID, and MICROSOFT_GRAPH_LIST_ID.',
    };
  }

  let accessToken;
  try {
    accessToken = await getValidAccessToken();
    diagnostics.checks.token = { ok: true };
  } catch (error) {
    return {
      ...diagnostics,
      ok: false,
      message: error?.message ?? 'Microsoft Graph token validation failed',
    };
  }

  const siteResponse = await graphGet(
    accessToken,
    `${GRAPH_BASE}/sites/${encodeURIComponent(config.microsoftGraphListSiteId)}?$select=id,displayName,webUrl`
  );
  if (!siteResponse.ok) {
    const siteError = await siteResponse.json().catch(() => null);
    return {
      ...diagnostics,
      ok: false,
      checks: {
        ...diagnostics.checks,
        site: {
          ok: false,
          error: siteError?.error?.message ?? 'Unable to access site',
        },
      },
      message: 'Site check failed',
    };
  }

  const site = await siteResponse.json();
  diagnostics.checks.site = {
    ok: true,
    id: site.id,
    displayName: site.displayName,
    webUrl: site.webUrl,
  };

  const listResponse = await graphGet(
    accessToken,
    `${GRAPH_BASE}/sites/${encodeURIComponent(config.microsoftGraphListSiteId)}/lists/${encodeURIComponent(config.microsoftGraphListId)}?$select=id,name,displayName,webUrl`
  );
  if (!listResponse.ok) {
    const listError = await listResponse.json().catch(() => null);
    return {
      ...diagnostics,
      ok: false,
      checks: {
        ...diagnostics.checks,
        site: diagnostics.checks.site,
        list: {
          ok: false,
          error: listError?.error?.message ?? 'Unable to access list',
        },
      },
      message: 'List check failed',
    };
  }

  const list = await listResponse.json();
  diagnostics.checks.list = {
    ok: true,
    id: list.id,
    name: list.name,
    displayName: list.displayName,
    webUrl: list.webUrl,
  };

  const columnsResponse = await graphGet(
    accessToken,
    `${GRAPH_BASE}/sites/${encodeURIComponent(config.microsoftGraphListSiteId)}/lists/${encodeURIComponent(config.microsoftGraphListId)}/columns?$select=name,displayName`
  );
  if (!columnsResponse.ok) {
    const columnsError = await columnsResponse.json().catch(() => null);
    diagnostics.checks.fields = {
      ok: false,
      missing: [],
      error: columnsError?.error?.message ?? 'Unable to read list columns',
    };
    return {
      ...diagnostics,
      ok: false,
      checks: diagnostics.checks,
      message: 'Field validation failed',
    };
  }

  const columnsJson = await columnsResponse.json();
  const availableFieldNames = new Set((columnsJson.value ?? []).map(column => String(column.name ?? '')));
  const requiredFieldNames = [
    config.microsoftGraphListFieldCompanyName,
    config.microsoftGraphListFieldAddress,
    config.microsoftGraphListFieldContactName,
    config.microsoftGraphListFieldContactEmail,
    config.microsoftGraphListFieldTimeCreated,
    config.microsoftGraphListFieldDocumentLink,
  ].filter(Boolean);

  const missingFieldNames = requiredFieldNames.filter(fieldName => !availableFieldNames.has(fieldName));
  diagnostics.checks.fields = {
    ok: missingFieldNames.length === 0,
    missing: missingFieldNames,
    required: requiredFieldNames,
  };

  return {
    ...diagnostics,
    ok: diagnostics.checks.fields.ok,
    message: diagnostics.checks.fields.ok
      ? 'Microsoft List diagnostics passed'
      : 'List is reachable but one or more configured field internal names are missing',
  };
}

export async function syncCompanyToMicrosoftGraph({ company, qrDiskPath, qrFileName }) {
  if (!isMicrosoftGraphConfigured()) {
    return { skipped: true, reason: 'graph_not_configured' };
  }

  try {
    const accessToken = await getValidAccessToken();
    const listItem = await createMicrosoftListItem(accessToken, company);
    const attachmentUpload = await uploadQrAsListAttachment(accessToken, listItem.id, qrDiskPath, qrFileName);
    const documentLink = attachmentUpload.webUrl ?? attachmentUpload['@microsoft.graph.downloadUrl'] ?? null;

    if (documentLink) {
      await updateMicrosoftListDocumentLink(accessToken, listItem.id, documentLink);
    }

    return {
      skipped: false,
      rowAdded: true,
      itemCreated: true,
      listItemId: listItem.id,
      documentLink,
      qrAttachment: {
        id: attachmentUpload.id,
        name: attachmentUpload.name,
        webUrl: attachmentUpload.webUrl,
      },
    };
  } catch (error) {
    return {
      skipped: false,
      rowAdded: false,
      itemCreated: false,
      warning: error?.message ?? 'Microsoft Graph sync failed',
    };
  }
}

async function pollForDeviceCodeTokens(deviceCode) {
  const expiresAt = Number(deviceCode?.expiresAt ?? 0);
  let intervalSeconds = Number(deviceCode?.interval ?? 5);

  while (pendingDeviceCode && Date.now() < expiresAt) {
    await sleep(intervalSeconds * 1000);

    const tokenResponse = await fetch(`${OAUTH_BASE}/token`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({
        client_id: config.microsoftGraphClientId,
        grant_type: 'urn:ietf:params:oauth:grant-type:device_code',
        device_code: deviceCode.device_code,
      }),
    });

    const json = await tokenResponse.json();
    if (tokenResponse.ok) {
      saveTokenCache(json);
      pendingDeviceCode = null;
      return;
    }

    if (json.error === 'authorization_pending') {
      continue;
    }

    if (json.error === 'slow_down') {
      intervalSeconds += 5;
      continue;
    }

    if (json.error === 'expired_token' || json.error === 'access_denied') {
      pendingDeviceCode = null;
      return;
    }

    throw new Error(json.error_description ?? json.error ?? 'Microsoft sign-in failed');
  }

  pendingDeviceCode = null;
}

async function getValidAccessToken() {
  const cache = readTokenCache();
  if (!cache) {
    throw new Error('Microsoft Graph is not connected yet. Open /microsoft and connect your account first.');
  }

  const expiresAt = Number(cache.expires_at ?? 0);
  if (cache.access_token && Date.now() < expiresAt - 60_000) {
    return cache.access_token;
  }

  if (!cache.refresh_token) {
    throw new Error('Microsoft Graph token cache is missing a refresh token. Reconnect your account.');
  }

  const response = await fetch(`${OAUTH_BASE}/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      client_id: config.microsoftGraphClientId,
      grant_type: 'refresh_token',
      refresh_token: cache.refresh_token,
      scope: config.microsoftGraphScopes.join(' '),
    }),
  });

  const json = await response.json();
  if (!response.ok) {
    throw new Error(json.error_description ?? 'Failed to refresh Microsoft access token');
  }

  saveTokenCache({
    ...cache,
    ...json,
    refresh_token: json.refresh_token ?? cache.refresh_token,
    expires_at: Date.now() + Number(json.expires_in ?? 3600) * 1000,
  });

  return json.access_token;
}

async function createMicrosoftListItem(accessToken, company) {
  const fields = {
    [config.microsoftGraphListFieldCompanyName]: company.name,
    [config.microsoftGraphListFieldAddress]: company.address,
    [config.microsoftGraphListFieldContactName]: company.contactName,
    [config.microsoftGraphListFieldContactEmail]: company.contactEmail,
    [config.microsoftGraphListFieldTimeCreated]: company.createdAt,
  };

  const response = await fetch(
    `${GRAPH_BASE}/sites/${encodeURIComponent(config.microsoftGraphListSiteId)}/lists/${encodeURIComponent(config.microsoftGraphListId)}/items`,
    {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({ fields }),
    }
  );

  const json = await response.json().catch(() => null);
  if (!response.ok) {
    throw new Error(json?.error?.message ?? 'Failed to create Microsoft List item');
  }

  return json;
}

async function uploadQrAsListAttachment(accessToken, listItemId, qrDiskPath, qrFileName) {
  const attachmentFolderPath = `/Lists/${config.microsoftGraphListName}/Attachments/${listItemId}`;
  await ensureSiteDriveFolderPath(accessToken, attachmentFolderPath);

  const fileBytes = readFileSync(qrDiskPath);
  const uploadPath = `${attachmentFolderPath}/${qrFileName}`;
  const response = await fetch(
    `${GRAPH_BASE}/sites/${encodeURIComponent(config.microsoftGraphListSiteId)}/drive/root:/${encodeOneDrivePath(uploadPath)}:/content`,
    {
      method: 'PUT',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'image/png',
      },
      body: fileBytes,
    }
  );

  const json = await response.json().catch(() => null);
  if (!response.ok) {
    throw new Error(json?.error?.message ?? 'Failed to upload QR attachment to Microsoft List item');
  }

  return json;
}

async function updateMicrosoftListDocumentLink(accessToken, listItemId, documentLink) {
  const fieldName = config.microsoftGraphListFieldDocumentLink;
  if (!fieldName) {
    return;
  }

  const response = await fetch(
    `${GRAPH_BASE}/sites/${encodeURIComponent(config.microsoftGraphListSiteId)}/lists/${encodeURIComponent(config.microsoftGraphListId)}/items/${encodeURIComponent(listItemId)}/fields`,
    {
      method: 'PATCH',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({
        [fieldName]: documentLink,
      }),
    }
  );

  if (!response.ok) {
    const json = await response.json().catch(() => null);
    throw new Error(json?.error?.message ?? 'List item was created but failed to update document link field');
  }
}

async function ensureSiteDriveFolderPath(accessToken, folderPath) {
  const segments = folderPath
    .split('/')
    .filter(Boolean);

  let currentPath = '';
  for (const segment of segments) {
    const nextPath = `${currentPath}/${segment}`;
    const existing = await graphGet(
      accessToken,
      `${GRAPH_BASE}/sites/${encodeURIComponent(config.microsoftGraphListSiteId)}/drive/root:/${encodeOneDrivePath(nextPath)}:`
    );

    if (existing.ok) {
      currentPath = nextPath;
      continue;
    }

    if (existing.status !== 404) {
      const text = await existing.text();
      throw new Error(`Failed to check List attachment folder ${nextPath}: ${text}`);
    }

    const parentPath = currentPath || '/';
    const createUrl = currentPath
      ? `${GRAPH_BASE}/sites/${encodeURIComponent(config.microsoftGraphListSiteId)}/drive/root:/${encodeOneDrivePath(currentPath)}:/children`
      : `${GRAPH_BASE}/sites/${encodeURIComponent(config.microsoftGraphListSiteId)}/drive/root/children`;

    const createResponse = await fetch(createUrl, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({
        name: segment,
        folder: {},
        '@microsoft.graph.conflictBehavior': 'rename',
      }),
    });

    if (!createResponse.ok) {
      const text = await createResponse.text();
      throw new Error(`Failed to create List attachment folder ${nextPath} (parent ${parentPath}): ${text}`);
    }

    currentPath = nextPath;
  }
}

async function graphGet(accessToken, url) {
  return fetch(url, {
    method: 'GET',
    headers: {
      Authorization: `Bearer ${accessToken}`,
    },
  });
}

function readTokenCache() {
  try {
    if (!existsSync(TOKEN_CACHE_PATH)) return null;
    const content = readFileSync(TOKEN_CACHE_PATH, 'utf8').trim();
    return content ? JSON.parse(content) : null;
  } catch {
    return null;
  }
}

function saveTokenCache(payload) {
  mkdirSync(path.dirname(TOKEN_CACHE_PATH), { recursive: true });
  writeFileSync(TOKEN_CACHE_PATH, JSON.stringify({
    ...payload,
    expires_at: payload.expires_at ?? Date.now() + Number(payload.expires_in ?? 3600) * 1000,
  }, null, 2), 'utf8');
}

function encodeOneDrivePath(oneDrivePath) {
  return oneDrivePath
    .split('/')
    .filter(Boolean)
    .map(segment => encodeURIComponent(segment))
    .join('/');
}

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}