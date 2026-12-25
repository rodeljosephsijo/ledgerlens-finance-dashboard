import dotenv from 'dotenv';
import crypto from 'node:crypto';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
dotenv.config({ path: path.resolve(__dirname, '../../.env') });

const nodeEnv = process.env.NODE_ENV || 'development';
const envSecret = process.env.JWT_SECRET && process.env.JWT_SECRET.trim();
const disableAuth = process.env.DISABLE_AUTH
  ? process.env.DISABLE_AUTH === 'true'
  : nodeEnv !== 'production' && nodeEnv !== 'test';

if (nodeEnv === 'production' && (!envSecret || envSecret.length < 32)) {
  throw new Error('JWT_SECRET must be set to at least 32 characters in production.');
}

// Ephemeral fallback for local dev/test when JWT_SECRET is omitted (never logged).
const jwtSecret = envSecret || crypto.randomBytes(48).toString('hex');

export const config = {
  port: Number(process.env.PORT) || 4000,
  nodeEnv,
  isProd: nodeEnv === 'production',
  disableAuth,
  clientOrigin: process.env.CLIENT_ORIGIN || 'http://localhost:5173',
  mongoUri: (process.env.MONGODB_URI || '').trim(),
  usePersistentMemoryDb: process.env.USE_PERSISTENT_MEMORY_DB !== 'false',
  memoryDbPath: path.resolve(__dirname, '../../.mongo-data'),
  jwtSecret,
  jwtExpiresIn: '7d',
  cookieName: 'll_session',
  maxUploadBytes: 20 * 1024 * 1024, // 20 MB per file
  maxUploadFiles: 10,
};
