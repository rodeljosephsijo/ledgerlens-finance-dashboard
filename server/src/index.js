import express from 'express';
import cors from 'cors';
import helmet from 'helmet';
import cookieParser from 'cookie-parser';
import rateLimit from 'express-rate-limit';
import path from 'node:path';
import fs from 'node:fs';
import { fileURLToPath } from 'node:url';
import { config } from './config.js';
import { connectDB, disconnectDB, isUsingEmbeddedDb } from './db.js';
import { errorHandler } from './middleware/errorHandler.js';
import authRoutes from './routes/auth.js';
import workbookRoutes from './routes/workbooks.js';
import importRoutes from './routes/imports.js';
import sheetRoutes from './routes/sheets.js';
import recordRoutes from './routes/records.js';
import categoryRoutes from './routes/categories.js';
import dashboardRoutes from './routes/dashboard.js';
import exportRoutes from './routes/export.js';
import linkRoutes from './routes/links.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));

export function createApp() {
  const app = express();

  app.use(helmet({ contentSecurityPolicy: false }));
  app.use(
    cors({
      origin: config.clientOrigin.split(',').map((s) => s.trim()),
      credentials: true,
    })
  );
  app.use(cookieParser());
  app.use(express.json({ limit: '5mb' }));

  const authLimiter = rateLimit({
    windowMs: 15 * 60 * 1000,
    max: 60,
    standardHeaders: true,
    legacyHeaders: false,
  });

  app.get('/api/health', (_req, res) => {
    res.json({
      ok: true,
      embeddedDb: isUsingEmbeddedDb(),
      authDisabled: config.disableAuth,
      time: new Date().toISOString(),
    });
  });

  app.use('/api/auth', authLimiter, authRoutes);
  app.use('/api/workbooks', workbookRoutes);
  app.use('/api/workbooks', importRoutes);
  app.use('/api/workbooks', sheetRoutes);
  app.use('/api/workbooks', recordRoutes);
  app.use('/api/workbooks', categoryRoutes);
  app.use('/api/workbooks', dashboardRoutes);
  app.use('/api/workbooks', exportRoutes);
  app.use('/api/workbooks', linkRoutes);

  // Serve built client static assets if present (production single-server mode).
  const clientDist = path.resolve(__dirname, '../../client/dist');
  if (fs.existsSync(clientDist)) {
    app.use(express.static(clientDist));
    app.get(/^(?!\/api).*/, (_req, res) => {
      res.sendFile(path.join(clientDist, 'index.html'));
    });
  }

  app.use((req, res) => {
    if (req.path.startsWith('/api')) {
      return res.status(404).json({ error: 'API route not found.' });
    }
    return res.status(404).send('Not found');
  });

  app.use(errorHandler);
  return app;
}

const isMain = process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);
if (isMain) {
  connectDB()
    .then(() => {
      const app = createApp();
      const server = app.listen(config.port, () => {
        console.log(
          `[LedgerLens] Server listening on http://localhost:${config.port}` +
            (isUsingEmbeddedDb() ? ' (embedded MongoDB active)' : ' (external MongoDB connected)')
        );
      });
      const shutdown = async () => {
        server.close();
        await disconnectDB();
        process.exit(0);
      };
      process.on('SIGINT', shutdown);
      process.on('SIGTERM', shutdown);
    })
    .catch((err) => {
      console.error('[LedgerLens] Failed to start server:', err);
      process.exit(1);
    });
}
