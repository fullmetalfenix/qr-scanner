import dotenv from 'dotenv';

dotenv.config();
dotenv.config({ path: '.env.local', override: true });

export const config = {
  port: Number(process.env.PORT ?? 3000),
  baseUrl: process.env.BASE_URL ?? 'http://localhost:3000',
  googleCloudProjectId: process.env.GOOGLE_CLOUD_PROJECT_ID ?? '',
  googleVisionApiKey: process.env.GOOGLE_VISION_API_KEY ?? '',
  googleApplicationCredentials: process.env.GOOGLE_APPLICATION_CREDENTIALS ?? '',
  extractionProvider: (process.env.EXTRACTION_PROVIDER ?? 'vision').toLowerCase(),
  geminiApiKey: process.env.GOOGLE_GENAI_API_KEY ?? process.env.GEMINI_API_KEY ?? '',
  geminiModel: process.env.GEMINI_MODEL ?? 'gemini-2.5-flash',
  imageRetentionDays: Number(process.env.IMAGE_RETENTION_DAYS ?? 30),
  microsoftGraphClientId: process.env.MICROSOFT_GRAPH_CLIENT_ID ?? '',
  microsoftGraphTenantId: process.env.MICROSOFT_GRAPH_TENANT_ID ?? 'organizations',
  microsoftGraphScopes: (process.env.MICROSOFT_GRAPH_SCOPES
    ?? 'openid profile offline_access User.Read Sites.ReadWrite.All Files.ReadWrite.All').split(/\s+/).filter(Boolean),
  microsoftGraphTokenCachePath: process.env.MICROSOFT_GRAPH_TOKEN_CACHE_PATH ?? 'secrets/microsoft-graph-token.json',
  microsoftGraphListSiteId: process.env.MICROSOFT_GRAPH_LIST_SITE_ID ?? '',
  microsoftGraphListId: process.env.MICROSOFT_GRAPH_LIST_ID ?? '',
  microsoftGraphListName: process.env.MICROSOFT_GRAPH_LIST_NAME ?? 'Companies',
  microsoftGraphListFieldCompanyName: process.env.MICROSOFT_GRAPH_LIST_FIELD_COMPANY_NAME ?? 'Title',
  microsoftGraphListFieldAddress: process.env.MICROSOFT_GRAPH_LIST_FIELD_ADDRESS ?? 'Address',
  microsoftGraphListFieldContactName: process.env.MICROSOFT_GRAPH_LIST_FIELD_CONTACT_NAME ?? 'ContactPersonName',
  microsoftGraphListFieldContactEmail: process.env.MICROSOFT_GRAPH_LIST_FIELD_CONTACT_EMAIL ?? 'ContactEmail',
  microsoftGraphListFieldTimeCreated: process.env.MICROSOFT_GRAPH_LIST_FIELD_TIME_CREATED ?? 'TimeCreated',
  microsoftGraphListFieldDocumentLink: process.env.MICROSOFT_GRAPH_LIST_FIELD_DOCUMENT_LINK ?? 'DocumentLink',
  microsoftGraphQrFolderPath: process.env.MICROSOFT_GRAPH_QR_FOLDER_PATH ?? '/Documents/qr-poc/qr-codes',
};