import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'fs';
import path from 'path';
import { config } from '../config.js';

const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';
const OAUTH_BASE = `https://login.microsoftonline.com/${encodeURIComponent(config.microsoftGraphTenantId)}/oauth2/v2.0`;
const TOKEN_CACHE_PATH = config.microsoftGraphTokenCachePath;

let pendingDeviceCode = null;
let pollingPromise = null;

export function isMicrosoftGraphConfigured() {
  return Boolean(config.microsoftGraphClientId && config.microsoftGraphWorkbookPath && config.microsoftGraphTableName);
}

export function getMicrosoftGraphStatus() {
  const cache = readTokenCache();
  const connected = Boolean(cache?.refresh_token);
  const account = readMicrosoftAccountFromCache(cache);
  return {
    configured: isMicrosoftGraphConfigured(),
    tenantId: config.microsoftGraphTenantId,
    workbookPath: config.microsoftGraphWorkbookPath,
    tableName: config.microsoftGraphTableName,
    qrFolderPath: config.microsoftGraphQrFolderPath,
    connected,
    account,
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

export async function syncCompanyToMicrosoftGraph({ company, qrDiskPath, qrFileName }) {
  if (!isMicrosoftGraphConfigured()) {
    return { skipped: true, reason: 'graph_not_configured' };
  }

  try {
    const accessToken = await getValidAccessToken();
    await ensureOneDriveFolderPath(accessToken, config.microsoftGraphQrFolderPath);
    const qrUpload = await uploadQrToOneDrive(accessToken, qrDiskPath, qrFileName);
    const documentLink = qrUpload.webUrl ?? qrUpload['@microsoft.graph.downloadUrl'] ?? null;

    if (!documentLink) {
      return {
        skipped: false,
        rowAdded: false,
        warning: 'QR uploaded to OneDrive, but no document link was returned.',
        qrUpload,
      };
    }

    const workbookItem = await getWorkbookItem(accessToken, config.microsoftGraphWorkbookPath);

    await appendExcelRow(accessToken, workbookItem.id, [
      company.name,
      company.address,
      company.contactName,
      company.contactEmail,
      company.createdAt,
      documentLink,
    ]);

    return {
      skipped: false,
      rowAdded: true,
      documentLink,
      qrUpload: {
        id: qrUpload.id,
        name: qrUpload.name,
        webUrl: qrUpload.webUrl,
      },
    };
  } catch (error) {
    return {
      skipped: false,
      rowAdded: false,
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

async function uploadQrToOneDrive(accessToken, qrDiskPath, qrFileName) {
  const fileBytes = readFileSync(qrDiskPath);
  const targetPath = joinOneDrivePath(config.microsoftGraphQrFolderPath, qrFileName);
  const response = await fetch(`${GRAPH_BASE}/me/drive/root:/${encodeOneDrivePath(targetPath)}:/content`, {
    method: 'PUT',
    headers: {
      Authorization: `Bearer ${accessToken}`,
      'Content-Type': 'image/png',
    },
    body: fileBytes,
  });

  const json = await response.json();
  if (!response.ok) {
    throw new Error(json.error?.message ?? 'Failed to upload QR code to OneDrive');
  }

  return json;
}

async function getWorkbookItem(accessToken, workbookPath) {
  if (looksLikeUrl(workbookPath)) {
    console.log(`[getWorkbookItem] Attempting workbook lookup by URL: ${workbookPath}`);
    const sharedItem = await getWorkbookItemByUrl(accessToken, workbookPath);
    if (sharedItem) {
      console.log(`[getWorkbookItem] Found workbook by URL: ${sharedItem.name} (${sharedItem.id})`);
      return sharedItem;
    }
  }

  const normalizedWorkbookPath = normalizeOneDrivePath(workbookPath);
  const fileName = getWorkbookReferenceFileName(workbookPath) ?? normalizedWorkbookPath.split('/').filter(Boolean).pop();
  const directUrl = `${GRAPH_BASE}/me/drive/root:/${encodeOneDrivePath(normalizedWorkbookPath)}:`;

  console.log(`[getWorkbookItem] Looking for workbook at configured path: ${normalizedWorkbookPath}`);

  if (!looksLikeOfficeDocUrl(workbookPath)) {
    const directResponse = await graphGet(accessToken, directUrl);
    if (directResponse.ok) {
      const directItem = await directResponse.json();
      console.log(`[getWorkbookItem] Found workbook by direct path: ${directItem.name} (${directItem.id})`);
      return directItem;
    }

    const directError = await directResponse.json().catch(() => null);
    console.log(
      `[getWorkbookItem] Direct path lookup failed (${directResponse.status}):`,
      directError?.error?.message ?? directError ?? 'unknown error'
    );
  }

  if (!fileName) {
    throw new Error(`Workbook path is invalid: ${workbookPath}`);
  }

  const exactMatches = await searchDriveItems(accessToken, fileName, '[getWorkbookItem] exact search');
  const preferredExactMatch = selectWorkbookMatch(exactMatches, fileName, normalizedWorkbookPath);
  if (preferredExactMatch) {
    console.log(`[getWorkbookItem] Using workbook found by exact search at ${getDriveItemPath(preferredExactMatch)}`);
    return preferredExactMatch;
  }

  const fileStem = fileName.replace(/\.[^.]+$/, '');
  const stemMatches = fileStem && fileStem !== fileName
    ? await searchDriveItems(accessToken, fileStem, '[getWorkbookItem] stem search')
    : [];
  const preferredStemMatch = selectWorkbookMatch(stemMatches, fileName, normalizedWorkbookPath);
  if (preferredStemMatch) {
    console.log(`[getWorkbookItem] Using workbook found by stem search at ${getDriveItemPath(preferredStemMatch)}`);
    return preferredStemMatch;
  }

  const recentMatches = await getRecentDriveItems(accessToken, '[getWorkbookItem] recent files');
  const preferredRecentMatch = selectWorkbookMatch(recentMatches, fileName, normalizedWorkbookPath);
  if (preferredRecentMatch) {
    console.log(`[getWorkbookItem] Using workbook found in recent files at ${getDriveItemPath(preferredRecentMatch)}`);
    return preferredRecentMatch;
  }

  const crawledDocumentsMatch = await crawlForWorkbook(accessToken, fileName, '[getWorkbookItem] documents crawl', 'documents');
  if (crawledDocumentsMatch) {
    console.log(`[getWorkbookItem] Using workbook found by documents crawl at ${getDriveItemPath(crawledDocumentsMatch)}`);
    return crawledDocumentsMatch;
  }

  const crawledRootMatch = await crawlForWorkbook(accessToken, fileName, '[getWorkbookItem] root crawl', 'root');
  if (crawledRootMatch) {
    console.log(`[getWorkbookItem] Using workbook found by root crawl at ${getDriveItemPath(crawledRootMatch)}`);
    return crawledRootMatch;
  }

  throw new Error(`Workbook not found at ${normalizedWorkbookPath}. Graph can access your drive, but it does not see a file named ${fileName}.`);
}

async function getWorkbookItemByUrl(accessToken, workbookUrl) {
  const shareId = encodeSharingUrl(workbookUrl);
  const response = await graphGet(
    accessToken,
    `${GRAPH_BASE}/shares/${shareId}/driveItem?$select=id,name,webUrl,parentReference,file`
  );

  if (!response.ok) {
    const error = await response.json().catch(() => null);
    console.log(
      `[getWorkbookItem] URL lookup failed (${response.status}):`,
      error?.error?.message ?? error ?? 'unknown error'
    );
    return null;
  }

  const item = await response.json();
  return item?.file ? item : null;
}

async function ensureOneDriveFolderPath(accessToken, folderPath) {
  const segments = folderPath
    .split('/')
    .filter(Boolean);

  let currentPath = '';
  for (const segment of segments) {
    const nextPath = `${currentPath}/${segment}`;
    const existing = await graphGet(accessToken, `${GRAPH_BASE}/me/drive/root:/${encodeOneDrivePath(nextPath)}:`);
    if (existing.ok) {
      currentPath = nextPath;
      continue;
    }

    if (existing.status !== 404) {
      const text = await existing.text();
      throw new Error(`Failed to check OneDrive folder ${nextPath}: ${text}`);
    }

    const parentPath = currentPath || '/';
    const createUrl = currentPath
      ? `${GRAPH_BASE}/me/drive/root:/${encodeOneDrivePath(currentPath)}:/children`
      : `${GRAPH_BASE}/me/drive/root/children`;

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
      throw new Error(`Failed to create OneDrive folder ${nextPath} (parent ${parentPath}): ${text}`);
    }

    currentPath = nextPath;
  }
}

async function appendExcelRow(accessToken, workbookItemId, rowValues) {
  const tableName = encodeURIComponent(config.microsoftGraphTableName);
  const tableCheck = await graphGet(
    accessToken,
    `${GRAPH_BASE}/me/drive/items/${encodeURIComponent(workbookItemId)}/workbook/tables/${tableName}`
  );

  if (tableCheck.status === 404) {
    throw new Error(`Excel table '${config.microsoftGraphTableName}' was not found in ${config.microsoftGraphWorkbookPath}`);
  }

  if (!tableCheck.ok) {
    const tableError = await tableCheck.json().catch(() => null);
    throw new Error(tableError?.error?.message ?? `Failed to access Excel table '${config.microsoftGraphTableName}'`);
  }

  const response = await fetch(`${GRAPH_BASE}/me/drive/items/${encodeURIComponent(workbookItemId)}/workbook/tables/${tableName}/rows/add`, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${accessToken}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({ values: [rowValues] }),
  });

  const json = await response.json();
  if (!response.ok) {
    throw new Error(json.error?.message ?? 'Failed to append row to Excel');
  }

  return json;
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

function normalizeOneDrivePath(oneDrivePath) {
  if (looksLikeOfficeDocUrl(oneDrivePath)) {
    return String(oneDrivePath);
  }

  const normalized = `/${String(oneDrivePath ?? '')
    .replace(/^https?:\/\/[^/]+/i, '')
    .replace(/^\/personal\/[^/]+/i, '')
    .replace(/^\/+/, '')}`;

  return normalized.replace(/\/+/g, '/').replace(/\/$/, '');
}

function escapeGraphSearchTerm(value) {
  return String(value ?? '').replace(/'/g, "''");
}

function looksLikeUrl(value) {
  return /^https?:\/\//i.test(String(value ?? '').trim());
}

function looksLikeOfficeDocUrl(value) {
  return /\/(_layouts\/15\/Doc\.aspx)(\?|$)/i.test(String(value ?? ''));
}

function getWorkbookReferenceFileName(value) {
  const stringValue = String(value ?? '').trim();

  if (looksLikeUrl(stringValue)) {
    try {
      const url = new URL(stringValue);
      const fileParam = url.searchParams.get('file');
      if (fileParam) {
        return fileParam;
      }
    } catch {
      // ignore malformed URL
    }
  }

  return stringValue.split('/').filter(Boolean).pop() ?? null;
}

function encodeSharingUrl(url) {
  const base64 = Buffer.from(String(url), 'utf8').toString('base64');
  const base64Url = base64.replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/g, '');
  return `u!${base64Url}`;
}

function getDriveItemPath(item) {
  const parentPath = item?.parentReference?.path ?? '';
  const rootPrefix = '/drive/root:';
  const normalizedParent = parentPath.startsWith(rootPrefix)
    ? parentPath.slice(rootPrefix.length)
    : parentPath;

  return `${normalizedParent || ''}/${item?.name ?? ''}`.replace(/\/+/g, '/');
}

async function searchDriveItems(accessToken, searchTerm, logPrefix) {
  const searchUrl = `${GRAPH_BASE}/me/drive/root/search(q='${escapeGraphSearchTerm(searchTerm)}')?$select=id,name,webUrl,parentReference,file`;
  console.log(`${logPrefix} url: ${searchUrl}`);

  const searchResponse = await graphGet(accessToken, searchUrl);
  if (!searchResponse.ok) {
    const searchError = await searchResponse.json().catch(() => null);
    console.log(`${logPrefix} failed (${searchResponse.status}):`, searchError?.error?.message ?? searchError ?? 'unknown error');
    return [];
  }

  const searchJson = await searchResponse.json();
  const items = (searchJson.value ?? []).filter(item => item?.file);
  console.log(`${logPrefix} returned ${items.length} file results`);
  if (items.length > 0) {
    console.log(`${logPrefix} candidates:`, items.map(item => ({
      name: item.name,
      path: getDriveItemPath(item),
      id: item.id,
    })));
  }

  return items;
}

async function getRecentDriveItems(accessToken, logPrefix) {
  const recentUrl = `${GRAPH_BASE}/me/drive/recent?$select=id,name,webUrl,parentReference,file`;
  console.log(`${logPrefix} url: ${recentUrl}`);

  const recentResponse = await graphGet(accessToken, recentUrl);
  if (!recentResponse.ok) {
    const recentError = await recentResponse.json().catch(() => null);
    console.log(`${logPrefix} failed (${recentResponse.status}):`, recentError?.error?.message ?? recentError ?? 'unknown error');
    return [];
  }

  const recentJson = await recentResponse.json();
  const items = (recentJson.value ?? []).filter(item => item?.file);
  console.log(`${logPrefix} returned ${items.length} file results`);
  if (items.length > 0) {
    console.log(`${logPrefix} candidates:`, items.map(item => ({
      name: item.name,
      path: getDriveItemPath(item),
      id: item.id,
    })));
  }

  return items;
}

async function crawlForWorkbook(accessToken, fileName, logPrefix, startLocation) {
  const startItem = await getCrawlStartItem(accessToken, startLocation, logPrefix);
  if (!startItem?.id) {
    return null;
  }

  const queue = [{ id: startItem.id, path: getDriveItemPath(startItem) || '/' }];
  const visited = new Set();
  const maxFolders = 200;
  let processedFolders = 0;

  while (queue.length > 0 && processedFolders < maxFolders) {
    const current = queue.shift();
    if (!current || visited.has(current.id)) {
      continue;
    }

    visited.add(current.id);
    processedFolders += 1;
    console.log(`${logPrefix} scanning folder ${current.path}`);

    const children = await listDriveChildren(accessToken, current.id, logPrefix);
    for (const item of children) {
      if (item?.file && item?.name?.toLowerCase() === fileName.toLowerCase()) {
        return item;
      }

      if (item?.folder && item?.id && !visited.has(item.id)) {
        queue.push({ id: item.id, path: getDriveItemPath(item) });
      }
    }
  }

  console.log(`${logPrefix} found no workbook after scanning ${processedFolders} folders`);
  return null;
}

async function getCrawlStartItem(accessToken, startLocation, logPrefix) {
  if (startLocation === 'root') {
    const response = await graphGet(accessToken, `${GRAPH_BASE}/me/drive/root?$select=id,name,parentReference,folder`);
    if (!response.ok) {
      const error = await response.json().catch(() => null);
      console.log(`${logPrefix} root lookup failed (${response.status}):`, error?.error?.message ?? error ?? 'unknown error');
      return null;
    }

    return response.json();
  }

  if (startLocation === 'documents') {
    const response = await graphGet(accessToken, `${GRAPH_BASE}/me/drive/special/documents?$select=id,name,parentReference,folder`);
    if (!response.ok) {
      const error = await response.json().catch(() => null);
      console.log(`${logPrefix} documents lookup failed (${response.status}):`, error?.error?.message ?? error ?? 'unknown error');
      return null;
    }

    return response.json();
  }

  return null;
}

async function listDriveChildren(accessToken, itemId, logPrefix) {
  const items = [];
  let nextUrl = `${GRAPH_BASE}/me/drive/items/${encodeURIComponent(itemId)}/children?$select=id,name,parentReference,folder,file`;

  while (nextUrl) {
    const response = await graphGet(accessToken, nextUrl);
    if (!response.ok) {
      const error = await response.json().catch(() => null);
      console.log(`${logPrefix} children lookup failed (${response.status}):`, error?.error?.message ?? error ?? 'unknown error');
      return items;
    }

    const json = await response.json();
    items.push(...(json.value ?? []));
    nextUrl = json['@odata.nextLink'] ?? null;
  }

  return items;
}

function selectWorkbookMatch(items, fileName, normalizedWorkbookPath) {
  const exactPathMatch = items.find(item => getDriveItemPath(item) === normalizedWorkbookPath);
  if (exactPathMatch) {
    return exactPathMatch;
  }

  const exactNameMatches = items.filter(item => item?.name?.toLowerCase() === fileName.toLowerCase());
  return exactNameMatches.find(item => getDriveItemPath(item).endsWith(`/${fileName}`))
    ?? exactNameMatches[0]
    ?? null;
}

function joinOneDrivePath(folderPath, fileName) {
  const safeFolder = folderPath?.trim() ? folderPath.trim() : '/';
  return `${safeFolder.replace(/\/+$/, '')}/${fileName}`;
}

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

function readMicrosoftAccountFromCache(cache) {
  const payload = decodeJwtPayload(cache?.id_token) ?? decodeJwtPayload(cache?.access_token);
  if (!payload) {
    return null;
  }

  return {
    name: payload.name ?? null,
    email: payload.preferred_username ?? payload.upn ?? payload.email ?? null,
    oid: payload.oid ?? payload.sub ?? null,
  };
}

function decodeJwtPayload(token) {
  if (!token || typeof token !== 'string') {
    return null;
  }

  const [, payload] = token.split('.');
  if (!payload) {
    return null;
  }

  try {
    const base64 = payload.replace(/-/g, '+').replace(/_/g, '/');
    const padded = base64.padEnd(base64.length + ((4 - (base64.length % 4)) % 4), '=');
    return JSON.parse(Buffer.from(padded, 'base64').toString('utf8'));
  } catch {
    return null;
  }
}