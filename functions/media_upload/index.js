// Cloud Run functions の入口。設定は環境変数（秘密情報は Secret Manager 経由）から読む。
const functions = require('@google-cloud/functions-framework');
const { Storage } = require('@google-cloud/storage');
const { createApp } = require('./app');

const MB = 1024 * 1024;

const app = createApp({
  storage: new Storage(),
  bucketName: process.env.BUCKET,
  passcode: process.env.UPLOAD_PASSCODE,
  notionToken: process.env.NOTION_TOKEN,
  notionDatabaseId: process.env.NOTION_DATABASE_ID,
  allowedOrigins: (process.env.ALLOWED_ORIGINS || 'https://seisdiamantes-glitch.github.io')
    .split(',')
    .map(s => s.trim())
    .filter(Boolean),
  maxImageBytes: Number(process.env.MAX_IMAGE_MB || 20) * MB,
  maxVideoBytes: Number(process.env.MAX_VIDEO_MB || 300) * MB,
});

functions.http('mediaUpload', app);
