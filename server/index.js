import { existsSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import cors from 'cors';
import express from 'express';
import inspectRouter from './routes/inspect.js';
import reconcileRouter from './routes/reconcile.js';

export const HOST = '127.0.0.1';
const __dirname = dirname(fileURLToPath(import.meta.url));
export const CLIENT_DIST_DIR = resolve(__dirname, '..', 'client', 'dist');

export function createApp() {
  const app = express();

  app.use(cors());
  app.use(express.json({ limit: '10mb' }));

  app.get('/api/health', (_req, res) => {
    res.json({ status: 'ok', service: 'gst-reconciler-server' });
  });

  app.use('/api/inspect', inspectRouter);
  app.use('/api/reconcile', reconcileRouter);

  if (existsSync(CLIENT_DIST_DIR)) {
    app.use(express.static(CLIENT_DIST_DIR));
    app.get('*', (req, res, next) => {
      if (req.path.startsWith('/api/')) return next();
      return res.sendFile(resolve(CLIENT_DIST_DIR, 'index.html'));
    });
  }

  return app;
}

const isDirectRun =
  process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1];

if (isDirectRun) {
  const app = createApp();
  const PORT = Number(process.env.PORT) || 3001;
  app.listen(PORT, HOST, () => {
    console.log(`GST Reconciliation Workbench running at http://${HOST}:${PORT}`);
  });
}
