import { spawn } from 'node:child_process';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');

const isWin = process.platform === 'win32';
const npmCmd = isWin ? 'npm.cmd' : 'npm';

console.log('[dev] Starting Gemini Office Local Hub (HTTP 127.0.0.1:3444) + Vite HTTPS (https://localhost:3443)...');

const server = spawn(npmCmd, ['run', 'dev', '--workspace=@gemini-office/server'], {
  cwd: rootDir,
  stdio: 'inherit',
  shell: isWin,
  env: {
    ...process.env,
    GEMINI_OFFICE_DEV_HTTP: '1',
    GEMINI_OFFICE_HTTP_PORT: '3444',
  },
});

const addin = spawn(npmCmd, ['run', 'dev', '--workspace=@gemini-office/addin'], {
  cwd: rootDir,
  stdio: 'inherit',
  shell: isWin,
  env: process.env,
});

function shutdown(signal) {
  console.log(`\n[dev] Stopping processes (${signal})...`);
  if (!server.killed) server.kill();
  if (!addin.killed) addin.kill();
  process.exit(0);
}

process.on('SIGINT', () => shutdown('SIGINT'));
process.on('SIGTERM', () => shutdown('SIGTERM'));

server.on('exit', (code) => {
  if (code && code !== 0) {
    console.error(`[dev] Server exited with code ${code}`);
    if (!addin.killed) addin.kill();
    process.exit(code);
  }
});

addin.on('exit', (code) => {
  if (code && code !== 0) {
    console.error(`[dev] Addin Vite exited with code ${code}`);
    if (!server.killed) server.kill();
    process.exit(code);
  }
});
