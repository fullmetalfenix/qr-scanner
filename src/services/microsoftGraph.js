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

export function isMicrosoftGraphIntakesConfigured() {
  return Boolean(config.microsoftGraphClientId && config.microsoftGraphIntakesListSiteId && config.microsoftGraphIntakesListId);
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
    const siteInfo = await getGraphSiteInfo(accessToken, config.microsoftGraphListSiteId);
    const sharePointAccessToken = await getSharePointAccessToken(siteInfo.webUrl);
    const formDigestValue = await getSharePointFormDigest(siteInfo.webUrl, sharePointAccessToken);
    const listItem = await createMicrosoftListItem(accessToken, company);
    const attachmentUpload = await uploadQrAsListAttachment({
      siteUrl: siteInfo.webUrl,
      accessToken: sharePointAccessToken,
      formDigestValue,
      listId: config.microsoftGraphListId,
      listName: config.microsoftGraphListName,
      listItemId: String(listItem.id),
      qrDiskPath,
      qrFileName,
    });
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

export async function syncIntakeToMicrosoftGraph({
  fields,
  photoAttachments = [],
  csvAttachment = null,
}) {
  if (!isMicrosoftGraphIntakesConfigured()) {
    throw new Error('Microsoft Graph Intakes sync is not configured. Set MICROSOFT_GRAPH_INTAKES_LIST_SITE_ID and MICROSOFT_GRAPH_INTAKES_LIST_ID.');
  }

  const accessToken = await getValidAccessToken();
  const siteInfo = await getGraphSiteInfo(accessToken, config.microsoftGraphIntakesListSiteId);
  const sharePointAccessToken = await getSharePointAccessToken(siteInfo.webUrl);
  const formDigestValue = await getSharePointFormDigest(siteInfo.webUrl, sharePointAccessToken);
  const sanitizedFields = compactFields(fields);
  await validateListFields(accessToken, {
    siteId: config.microsoftGraphIntakesListSiteId,
    listId: config.microsoftGraphIntakesListId,
    fields: sanitizedFields,
  });

  // Create item with only safe string fields first; patch the rest individually
  // so any value error is reported with the exact field name.
  const createOnlyKeys = new Set([
    config.microsoftGraphIntakesFieldTitle,
    config.microsoftGraphIntakesFieldTypeOfDonation,
    config.microsoftGraphIntakesFieldCompanyName,
    config.microsoftGraphIntakesFieldCompanyId,
    config.microsoftGraphIntakesFieldIntakeStatus,
  ].filter(Boolean));

  const createFields = {};
  const deferredFields = {};
  for (const [key, value] of Object.entries(sanitizedFields)) {
    if (createOnlyKeys.has(key)) {
      createFields[key] = value;
    } else {
      deferredFields[key] = value;
    }
  }

  const listItem = await createListItem(accessToken, {
    siteId: config.microsoftGraphIntakesListSiteId,
    listId: config.microsoftGraphIntakesListId,
    fields: createFields,
  });

  // Patch all deferred fields one-by-one for precise error reporting
  if (Object.keys(deferredFields).length) {
    await patchListItemFields(accessToken, {
      siteId: config.microsoftGraphIntakesListSiteId,
      listId: config.microsoftGraphIntakesListId,
      listItemId: String(listItem.id),
      fields: deferredFields,
    });
  }

  const uploadedPhotos = [];
  for (const file of photoAttachments) {
    const fileName = sanitizeAttachmentFileName(file?.fileName || 'photo.jpg');
    const contentType = file?.contentType || mimeTypeForFileName(fileName);
    const fileBytes = readAttachmentBytes(file);
    const upload = await uploadFileAsSharePointListItemAttachment({
      siteUrl: siteInfo.webUrl,
      accessToken: sharePointAccessToken,
      formDigestValue,
      listId: config.microsoftGraphIntakesListId,
      listName: config.microsoftGraphIntakesListName,
      listItemId: String(listItem.id),
      fileName,
      contentType,
      fileBytes,
    });
    uploadedPhotos.push(upload);
  }

  let csvUpload = null;
  if (csvAttachment?.content) {
    csvUpload = await uploadFileAsSharePointListItemAttachment({
      siteUrl: siteInfo.webUrl,
      accessToken: sharePointAccessToken,
      formDigestValue,
      listId: config.microsoftGraphIntakesListId,
      listName: config.microsoftGraphIntakesListName,
      listItemId: String(listItem.id),
      fileName: sanitizeAttachmentFileName(csvAttachment.fileName || 'mixed-pallet-items.csv'),
      contentType: 'text/csv',
      fileBytes: Buffer.from(String(csvAttachment.content), 'utf8'),
    });
  }

  const sourceLinks = uploadedPhotos
    .map(file => file.webUrl || file['@microsoft.graph.downloadUrl'])
    .filter(Boolean);
  const attachmentFolderLink = uploadedPhotos[0]?.attachmentFolderWebUrl
    || csvUpload?.attachmentFolderWebUrl
    || null;

  const patchFields = {};
  if (sourceLinks.length && config.microsoftGraphIntakesFieldSourceImageLinks) {
    patchFields[config.microsoftGraphIntakesFieldSourceImageLinks] = sourceLinks.join('\n');
  }
  // Note: CsvAttachmentLink and AttachmentFolderLink are Hyperlink columns.
  // To write URL values, change those columns in SharePoint to 'Single line of text'.
  // The attachments themselves are already uploaded to the list item above.

  if (Object.keys(patchFields).length) {
    await patchListItemFields(accessToken, {
      siteId: config.microsoftGraphIntakesListSiteId,
      listId: config.microsoftGraphIntakesListId,
      listItemId: String(listItem.id),
      fields: patchFields,
    });
  }

  return {
    listItemId: String(listItem.id),
    listItemWebUrl: listItem.webUrl || null,
    sourceImageLinks: sourceLinks,
    csvAttachmentLink: csvUpload?.webUrl || csvUpload?.['@microsoft.graph.downloadUrl'] || null,
    attachmentFolderLink,
  };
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

async function getSharePointAccessToken(siteUrl) {
  const cache = readTokenCache();
  if (!cache?.refresh_token) {
    throw new Error('Microsoft Graph token cache is missing a refresh token. Reconnect your account.');
  }

  const origin = new URL(siteUrl).origin;
  const requestedScope = `${origin}/.default offline_access`;
  const response = await fetch(`${OAUTH_BASE}/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      client_id: config.microsoftGraphClientId,
      grant_type: 'refresh_token',
      refresh_token: cache.refresh_token,
      scope: requestedScope,
    }),
  });

  const json = await response.json().catch(() => null);
  if (!response.ok) {
    throw buildGraphError('SharePoint token request failed', response, json, {
      siteUrl,
      requestedScope,
    });
  }

  return json.access_token;
}

async function getGraphSiteInfo(accessToken, siteId) {
  const response = await graphGet(
    accessToken,
    `${GRAPH_BASE}/sites/${encodeURIComponent(siteId)}?$select=id,webUrl,displayName`
  );
  const json = await response.json().catch(() => null);
  if (!response.ok) {
    throw buildGraphError('Graph site lookup failed', response, json, { siteId });
  }
  return json;
}

async function getSharePointFormDigest(siteUrl, accessToken) {
  const response = await fetch(`${siteUrl}/_api/contextinfo`, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${accessToken}`,
      Accept: 'application/json;odata=verbose',
      'Content-Type': 'application/json;odata=verbose',
    },
  });

  const json = await response.json().catch(() => null);
  if (!response.ok) {
    throw buildGraphError('SharePoint contextinfo failed', response, json, { siteUrl });
  }

  return json?.d?.GetContextWebInformation?.FormDigestValue
    || json?.FormDigestValue
    || null;
}

async function createMicrosoftListItem(accessToken, company) {
  const fields = {
    [config.microsoftGraphListFieldCompanyName]: company.name,
    [config.microsoftGraphListFieldAddress]: company.address,
    [config.microsoftGraphListFieldContactName]: company.contactName,
    [config.microsoftGraphListFieldContactEmail]: company.contactEmail,
    [config.microsoftGraphListFieldTimeCreated]: company.createdAt,
  };

  return createListItem(accessToken, {
    siteId: config.microsoftGraphListSiteId,
    listId: config.microsoftGraphListId,
    fields,
  });
}

async function createListItem(accessToken, { siteId, listId, fields }) {
  const response = await fetch(
    `${GRAPH_BASE}/sites/${encodeURIComponent(siteId)}/lists/${encodeURIComponent(listId)}/items`,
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
    throw buildGraphError('Create list item failed', response, json, {
      siteId,
      listId,
      fieldNames: Object.keys(fields || {}),
    });
  }

  return json;
}

async function uploadQrAsListAttachment({
  siteUrl,
  accessToken,
  formDigestValue,
  listId,
  listName,
  listItemId,
  qrDiskPath,
  qrFileName,
}) {
  const fileBytes = readFileSync(qrDiskPath);
  return uploadFileAsSharePointListItemAttachment({
    siteUrl,
    accessToken,
    formDigestValue,
    listId,
    listName,
    listItemId: String(listItemId),
    fileName: sanitizeAttachmentFileName(qrFileName),
    contentType: 'image/png',
    fileBytes,
  });
}

async function uploadFileAsSharePointListItemAttachment({
  siteUrl,
  accessToken,
  formDigestValue,
  listId,
  listName,
  listItemId,
  fileName,
  contentType,
  fileBytes,
}) {
  const escapedFileName = encodeSharePointAttachmentFileName(fileName);
  const response = await fetch(
    `${siteUrl}/_api/web/lists(guid'${encodeURIComponent(listId)}')/items(${encodeURIComponent(listItemId)})/AttachmentFiles/add(FileName='${escapedFileName}')`,
    {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        Accept: 'application/json;odata=verbose',
        'Content-Type': contentType || 'application/octet-stream',
        'X-RequestDigest': formDigestValue,
      },
      body: fileBytes,
    }
  );

  const json = await response.json().catch(() => null);
  if (!response.ok) {
    throw buildGraphError('SharePoint attachment upload failed', response, json, {
      siteUrl,
      listId,
      listName,
      listItemId,
      fileName,
      contentType,
    });
  }

  const attachment = json?.d || json;
  const serverRelativeUrl = attachment?.ServerRelativeUrl || attachment?.ServerRelativePath?.DecodedUrl || null;
  const webUrl = serverRelativeUrl ? new URL(serverRelativeUrl, siteUrl).toString() : null;
  return {
    ...attachment,
    webUrl,
    serverRelativeUrl,
    attachmentFolderWebUrl: serverRelativeUrl ? new URL(serverRelativeUrl.substring(0, serverRelativeUrl.lastIndexOf('/')), siteUrl).toString() : null,
    attachmentFolderPath: serverRelativeUrl ? serverRelativeUrl.substring(0, serverRelativeUrl.lastIndexOf('/')) : null,
  };
}

async function uploadFileAsListAttachment(accessToken, { siteId, listName, listItemId, fileName, contentType, fileBytes }) {
  const folder = await ensureListAttachmentFolder(accessToken, siteId, listName, listItemId);
  const uploadPath = `${folder.path}/${fileName}`;
  const response = await fetch(
    `${GRAPH_BASE}/sites/${encodeURIComponent(siteId)}/drive/root:/${encodeOneDrivePath(uploadPath)}:/content`,
    {
      method: 'PUT',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': contentType,
      },
      body: fileBytes,
    }
  );

  const json = await response.json().catch(() => null);
  if (!response.ok) {
    throw buildGraphError('Attachment upload failed', response, json, {
      siteId,
      listName,
      listItemId,
      fileName,
      contentType,
    });
  }

  return {
    ...json,
    attachmentFolderWebUrl: folder.webUrl,
    attachmentFolderPath: folder.path,
  };
}

async function updateMicrosoftListDocumentLink(accessToken, listItemId, documentLink) {
  const fieldName = config.microsoftGraphListFieldDocumentLink;
  if (!fieldName) {
    return;
  }

  await patchListItemFields(accessToken, {
    siteId: config.microsoftGraphListSiteId,
    listId: config.microsoftGraphListId,
    listItemId,
    fields: {
      [fieldName]: documentLink,
    },
  });
}

async function patchListItemFields(accessToken, { siteId, listId, listItemId, fields }) {
  if (!fields || !Object.keys(fields).length) {
    return;
  }

  for (const [fieldName, fieldValue] of Object.entries(fields)) {
    const response = await fetch(
      `${GRAPH_BASE}/sites/${encodeURIComponent(siteId)}/lists/${encodeURIComponent(listId)}/items/${encodeURIComponent(listItemId)}/fields`,
      {
        method: 'PATCH',
        headers: {
          Authorization: `Bearer ${accessToken}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({ [fieldName]: fieldValue }),
      }
    );

    if (!response.ok) {
      const json = await response.json().catch(() => null);
      throw buildGraphError('List item field patch failed', response, json, {
        siteId,
        listId,
        listItemId,
        fieldName,
        fieldValue,
      });
    }
  }
}

async function validateListFields(accessToken, { siteId, listId, fields }) {
  const response = await graphGet(
    accessToken,
    `${GRAPH_BASE}/sites/${encodeURIComponent(siteId)}/lists/${encodeURIComponent(listId)}/columns?$select=name,displayName,choice,dateTime,number,text,hyperlinkOrPicture`
  );

  const json = await response.json().catch(() => null);
  if (!response.ok) {
    throw buildGraphError('List schema lookup failed', response, json, { siteId, listId });
  }

  const columns = new Map((json?.value ?? []).map(column => [String(column?.name ?? ''), column]));
  const unknownFields = Object.keys(fields || {}).filter(fieldName => !columns.has(fieldName));
  if (unknownFields.length) {
    throw new Error(`SharePoint rejected these unknown field internal names: ${unknownFields.join(', ')}`);
  }

  for (const [fieldName, fieldValue] of Object.entries(fields || {})) {
    const column = columns.get(fieldName);
    const choices = column?.choice?.choices;
    if (Array.isArray(choices) && choices.length && typeof fieldValue === 'string') {
      const isAllowed = choices.some(choice => String(choice) === fieldValue);
      if (!isAllowed) {
        throw new Error(`Field ${fieldName} has invalid choice value '${fieldValue}'. Allowed values: ${choices.join(', ')}`);
      }
    }
  }
}

async function ensureListAttachmentFolder(accessToken, siteId, listName, listItemId) {
  const attachmentFolderPath = `/Lists/${listName}/Attachments/${listItemId}`;
  await ensureSiteDriveFolderPath(accessToken, siteId, attachmentFolderPath);

  const folderResponse = await graphGet(
    accessToken,
    `${GRAPH_BASE}/sites/${encodeURIComponent(siteId)}/drive/root:/${encodeOneDrivePath(attachmentFolderPath)}:`
  );

  if (!folderResponse.ok) {
    const text = await folderResponse.text();
    throw new Error(`Failed to resolve List attachment folder metadata: ${text}`);
  }

  const folderJson = await folderResponse.json();
  return {
    path: attachmentFolderPath,
    webUrl: folderJson.webUrl || null,
  };
}

async function ensureSiteDriveFolderPath(accessToken, siteId, folderPath) {
  const segments = folderPath
    .split('/')
    .filter(Boolean);

  let currentPath = '';
  for (const segment of segments) {
    const nextPath = `${currentPath}/${segment}`;
    const existing = await graphGet(
      accessToken,
      `${GRAPH_BASE}/sites/${encodeURIComponent(siteId)}/drive/root:/${encodeOneDrivePath(nextPath)}:`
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
      ? `${GRAPH_BASE}/sites/${encodeURIComponent(siteId)}/drive/root:/${encodeOneDrivePath(currentPath)}:/children`
      : `${GRAPH_BASE}/sites/${encodeURIComponent(siteId)}/drive/root/children`;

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

function sanitizeAttachmentFileName(fileName) {
  return String(fileName ?? 'attachment.bin').replace(/[\\/:*?"<>|']/g, '_');
}

function encodeSharePointAttachmentFileName(fileName) {
  return String(fileName ?? 'attachment.bin').replaceAll("'", "''");
}

function readAttachmentBytes(attachment) {
  if (attachment?.diskPath) {
    return readFileSync(attachment.diskPath);
  }
  if (attachment?.fileBytes) {
    return Buffer.isBuffer(attachment.fileBytes)
      ? attachment.fileBytes
      : Buffer.from(attachment.fileBytes);
  }
  throw new Error('Attachment is missing diskPath or fileBytes');
}

function mimeTypeForFileName(fileName) {
  const ext = path.extname(String(fileName ?? '')).toLowerCase();
  if (ext === '.png') return 'image/png';
  if (ext === '.webp') return 'image/webp';
  if (ext === '.heic') return 'image/heic';
  if (ext === '.heif') return 'image/heif';
  if (ext === '.csv') return 'text/csv';
  return 'image/jpeg';
}

function compactFields(fields) {
  const result = {};
  for (const [key, value] of Object.entries(fields || {})) {
    if (!key) continue;
    if (value === undefined || value === null) continue;
    if (typeof value === 'string' && !value.trim()) continue;
    result[key] = value;
  }
  return result;
}

function buildGraphError(action, response, json, context = {}) {
  const code = json?.error?.code
    ? String(json.error.code)
    : (json?.error ? String(json.error) : '');
  const message = json?.error?.message
    ? String(json.error.message)
    : (json?.error_description
        ? String(json.error_description)
        : (json?.message ? String(json.message) : `HTTP ${response.status}`));
  const requestId = response.headers.get('request-id') || response.headers.get('x-ms-request-id') || '';
  const date = response.headers.get('date') || '';
  const contextPairs = Object.entries(context)
    .filter(([, value]) => value !== undefined && value !== null && value !== '')
    .map(([key, value]) => `${key}=${typeof value === 'string' ? value : JSON.stringify(value)}`);
  const contextText = contextPairs.length ? ` Context: ${contextPairs.join('; ')}` : '';
  const requestText = requestId ? ` requestId=${requestId}` : '';
  const dateText = date ? ` timestamp=${date}` : '';
  const codeText = code ? ` code=${code}` : '';
  return new Error(`${action}: ${message}${codeText}${requestText}${dateText}.${contextText}`);
}

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}