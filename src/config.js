import dotenv from 'dotenv';

dotenv.config();

export const config = {
  port: Number(process.env.PORT ?? 3000),
  baseUrl: process.env.BASE_URL ?? 'http://localhost:3000',
  googleCloudProjectId: process.env.GOOGLE_CLOUD_PROJECT_ID ?? '',
  googleVisionApiKey: process.env.GOOGLE_VISION_API_KEY ?? '',
  googleApplicationCredentials: process.env.GOOGLE_APPLICATION_CREDENTIALS ?? '',
  imageRetentionDays: Number(process.env.IMAGE_RETENTION_DAYS ?? 30),
};