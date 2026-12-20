import { spawn } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');
const serverEntry = path.join(rootDir, 'packages', 'server', 'dist', 'index.js');

const stateDir = path.join(os.homedir(), '.gemini-office');
const logsDir = path.join(stateDir, 'logs');
const pidFile = path.join(stateDir, 'hub.pid');
const logFile = path.join(logsDir, 'hub.log');

fs.mkdirSync(logsDir, { recursive: true });

// Keep log file compact (< 5 MB)
try {
  if (fs.existsSync(logFile) && fs.statSync(logFile).size > 5 * 1024 * 1024) {
    fs.renameSync(logFile, path.join(logsDir, 'hub.prev.log'));
  }
} catch {
  // ignore rotation failure
}

function writeLog(line) {
  const ts = new Date().toISOString();
  try {
    fs.appendFileSync(logFile, `[${ts}] ${line}\n`, 'utf8');
  } catch {
    // ignore
  }
}

// Single-instance check using PID file
if (fs.existsSync(pidFile)) {
  try {
    const existingPid = Number.parseInt(fs.readFileSync(pidFile, 'utf8').trim(), 10);
    if (Number.isFinite(existingPid) && existingPid > 0 && existingPid !== process.pid) {
      process.kill(existingPid, 0);
      writeLog(`Daemon already running (PID ${existingPid}), exiting duplicate instance.`);
      process.exit(0);
    }
  } catch {
    // Stale PID file; continue
  }
}

fs.writeFileSync(pidFile, String(process.pid), 'utf8');
writeLog(`Supervisor started (PID ${process.pid})`);

let child = null;
let shuttingDown = false;
let consecutiveFastCrashes = 0;

function startServer() {
  if (shuttingDown) return;
  if (!fs.existsSync(serverEntry)) {
    writeLog(`ERROR: Missing server build at ${serverEntry}`);
    process.exit(1);
  }

  const startedAt = Date.now();
  const outFd = fs.openSync(logFile, 'a');
  child = spawn(process.execPath, [serverEntry], {
    cwd: rootDir,
    stdio: ['ignore', outFd, outFd],
    windowsHide: true,
    env: process.env,
  });

  writeLog(`Spawned server worker (PID ${child.pid})`);

  child.on('exit', (code, signal) => {
    try {
      fs.closeSync(outFd);
    } catch {
      // ignore
    }
    writeLog(`Server worker exited (code=${code}, signal=${signal})`);
    child = null;
    if (shuttingDown) return;

    const uptimeMs = Date.now() - startedAt;
    if (uptimeMs < 5000) {
      consecutiveFastCrashes += 1;
    } else {
      consecutiveFastCrashes = 0;
    }

    if (consecutiveFastCrashes >= 5) {
      writeLog('Too many consecutive startup failures; stopping supervisor.');
      cleanupAndExit(1);
      return;
    }

    const delay = Math.min(10000, 1500 * Math.pow(2, consecutiveFastCrashes));
    writeLog(`Restarting server worker in ${delay}ms...`);
    setTimeout(startServer, delay);
  });
}

function cleanupAndExit(code = 0) {
  shuttingDown = true;
  if (child && !child.killed) {
    try {
      child.kill();
    } catch {
      // ignore
    }
  }
  try {
    if (fs.existsSync(pidFile) && fs.readFileSync(pidFile, 'utf8').trim() === String(process.pid)) {
      fs.unlinkSync(pidFile);
    }
  } catch {
    // ignore
  }
  process.exit(code);
}

process.on('SIGINT', () => cleanupAndExit(0));
process.on('SIGTERM', () => cleanupAndExit(0));

startServer();
