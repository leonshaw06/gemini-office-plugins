import fs from 'node:fs';
import https from 'node:https';
import os from 'node:os';
import path from 'node:path';
import { createAdaptorServer, serve } from '@hono/node-server';
import { createApp } from './app.js';
import { loadConfig } from './config/store.js';

const app = createApp();
loadConfig();

const isDevHttp = process.env.GEMINI_OFFICE_DEV_HTTP === '1';

function configureServerTimeouts(server: unknown): void {
  // Keep idle HTTP/1.1 sockets open longer than Node's 5s default so WebView2
  // does not hit a closed socket race when sending non-idempotent PUT/POST requests.
  if (server && typeof server === 'object') {
    const httpLike = server as { keepAliveTimeout?: number; headersTimeout?: number };
    if (typeof httpLike.keepAliveTimeout === 'number') {
      httpLike.keepAliveTimeout = 65_000;
    }
    if (typeof httpLike.headersTimeout === 'number') {
      httpLike.headersTimeout = 66_000;
    }
  }
}

if (isDevHttp) {
  const port = Number(process.env.GEMINI_OFFICE_HTTP_PORT || 3444);
  const devServer = serve(
    {
      fetch: app.fetch,
      hostname: '127.0.0.1',
      port,
    },
    (info) => {
      console.log(`[gemini-office-hub] Dev HTTP API listening at http://127.0.0.1:${info.port}`);
    },
  );
  configureServerTimeouts(devServer);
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

  const serverOptions = {
    key: fs.readFileSync(keyPath),
    cert: fs.readFileSync(certPath),
  };

  const primaryServer = serve(
    {
      fetch: app.fetch,
      hostname: 'localhost',
      port,
      createServer: https.createServer,
      serverOptions,
    },
    (info) => {
      console.log(`[gemini-office-hub] HTTPS Local Hub running at https://localhost:${info.port}`);
      console.log(`[gemini-office-hub] Task Pane URL: https://localhost:${info.port}/taskpane.html`);

      // On Windows, hostname: 'localhost' binds only to ::1 (or only 127.0.0.1).
      // Mirror on the other loopback family so IPv4/IPv6 clients both succeed
      // while remaining strictly loopback-only.
      const mirrorHost =
        info.address === '::1' ? '127.0.0.1' : info.address === '127.0.0.1' ? '::1' : null;
      if (mirrorHost) {
        const mirrorServer = createAdaptorServer({
          fetch: app.fetch,
          createServer: https.createServer,
          serverOptions,
        });
        configureServerTimeouts(mirrorServer);
        mirrorServer.on('error', (err: NodeJS.ErrnoException) => {
          if (err.code === 'EADDRNOTAVAIL' || err.code === 'EAFNOSUPPORT') {
            return;
          }
          console.warn(
            `[gemini-office-hub] Secondary loopback listener (${mirrorHost}:${port}) error:`,
            err.message,
          );
        });
        mirrorServer.listen(port, mirrorHost, () => {
          console.log(`[gemini-office-hub] Loopback mirror listening at https://${mirrorHost === '::1' ? '[::1]' : mirrorHost}:${port}`);
        });
      }
    },
  );
  configureServerTimeouts(primaryServer);
}
