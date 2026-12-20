import fs from 'node:fs';
import https from 'node:https';
import os from 'node:os';
import path from 'node:path';
import { serve } from '@hono/node-server';
import { createApp } from './app.js';
import { loadConfig } from './config/store.js';

const app = createApp();
loadConfig();

const isDevHttp = process.env.GEMINI_OFFICE_DEV_HTTP === '1';

if (isDevHttp) {
  const port = Number(process.env.GEMINI_OFFICE_HTTP_PORT || 3444);
  serve(
    {
      fetch: app.fetch,
      hostname: '127.0.0.1',
      port,
    },
    (info) => {
      console.log(`[gemini-office-hub] Dev HTTP API listening at http://127.0.0.1:${info.port}`);
    },
  );
} else {
  const port = Number(process.env.PORT || 3443);
  const certDir = path.join(os.homedir(), '.office-addin-dev-certs');
  const keyPath = process.env.SSL_KEY_PATH || path.join(certDir, 'localhost.key');
  const certPath = process.env.SSL_CERT_PATH || path.join(certDir, 'localhost.crt');

  if (!fs.existsSync(keyPath) || !fs.existsSync(certPath)) {
    console.error('[gemini-office-hub] 未找到本机受信任 HTTPS 证书！');
    console.error(`  期望路径: ${certPath}`);
    console.error('  请先运行: npm run certs:install');
    process.exit(1);
  }

  serve(
    {
      fetch: app.fetch,
      hostname: 'localhost',
      port,
      createServer: https.createServer,
      serverOptions: {
        key: fs.readFileSync(keyPath),
        cert: fs.readFileSync(certPath),
      },
    },
    (info) => {
      console.log(`[gemini-office-hub] HTTPS Local Hub running at https://localhost:${info.port}`);
      console.log(`[gemini-office-hub] Task Pane URL: https://localhost:${info.port}/taskpane.html`);
    },
  );
}
