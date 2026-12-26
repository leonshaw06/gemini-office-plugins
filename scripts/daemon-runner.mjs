import { spawn } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');
const serverEntry = path.join(rootDir, 'packages', 'server', 'dist', 'index.js');
const bubbleExe = path.join(rootDir, 'native', 'windows-bubble', 'bin', 'GeminiOfficeBubble.exe');
const pdfSidebarExe = path.join(rootDir, 'native', 'windows-pdf-sidebar', 'bin', 'GeminiPdfSidebar.exe');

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
let bubbleChild = null;
let pdfSidebarChild = null;
let shuttingDown = false;
let consecutiveFastCrashes = 0;
let consecutiveBubbleCrashes = 0;
let consecutivePdfSidebarCrashes = 0;

function startBubble() {
  if (shuttingDown || process.platform !== 'win32') return;
  if (!fs.existsSync(bubbleExe)) {
    writeLog(`Bubble companion not built yet at ${bubbleExe}; skipping.`);
    return;
  }

  const startedAt = Date.now();
  bubbleChild = spawn(bubbleExe, [], {
    cwd: rootDir,
    stdio: 'ignore',
    windowsHide: true,
    env: process.env,
  });

  writeLog(`Spawned floating bubble companion (PID ${bubbleChild.pid})`);

  bubbleChild.on('exit', (code, signal) => {
    writeLog(`Floating bubble companion exited (code=${code}, signal=${signal})`);
    bubbleChild = null;
    if (shuttingDown) return;

    const uptimeMs = Date.now() - startedAt;
    if (uptimeMs < 5000) {
      consecutiveBubbleCrashes += 1;
    } else {
      consecutiveBubbleCrashes = 0;
    }

    if (consecutiveBubbleCrashes >= 5) {
      writeLog('Too many bubble companion failures; leaving server running without bubble.');
      return;
    }

    const delay = Math.min(10000, 1500 * Math.pow(2, consecutiveBubbleCrashes));
    setTimeout(startBubble, delay);
  });
}

function startPdfSidebar() {
  if (shuttingDown || process.platform !== 'win32') return;
  if (!fs.existsSync(pdfSidebarExe)) {
    writeLog(`PDF sidebar companion not built yet at ${pdfSidebarExe}; skipping.`);
    return;
  }

  const startedAt = Date.now();
  pdfSidebarChild = spawn(pdfSidebarExe, [], {
    cwd: rootDir,
    stdio: 'ignore',
    windowsHide: true,
    env: process.env,
  });

  writeLog(`Spawned PDF sidebar companion (PID ${pdfSidebarChild.pid})`);

  pdfSidebarChild.on('exit', (code, signal) => {
    writeLog(`PDF sidebar companion exited (code=${code}, signal=${signal})`);
    pdfSidebarChild = null;
    if (shuttingDown) return;

    const uptimeMs = Date.now() - startedAt;
    if (uptimeMs < 5000) {
      consecutivePdfSidebarCrashes += 1;
    } else {
      consecutivePdfSidebarCrashes = 0;
    }

    if (consecutivePdfSidebarCrashes >= 5) {
      writeLog('Too many PDF sidebar companion failures; leaving server running without PDF sidebar.');
      return;
    }

    const delay = Math.min(10000, 1500 * Math.pow(2, consecutivePdfSidebarCrashes));
    setTimeout(startPdfSidebar, delay);
  });
}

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
  if (bubbleChild && !bubbleChild.killed) {
    try {
      bubbleChild.kill();
    } catch {
      // ignore
    }
  }
  if (pdfSidebarChild && !pdfSidebarChild.killed) {
    try {
      pdfSidebarChild.kill();
    } catch {
      // ignore
    }
  }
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
setTimeout(startBubble, 1000);
setTimeout(startPdfSidebar, 1400);
