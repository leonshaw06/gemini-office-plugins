import { execFile } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import type { ToolResultImage } from '@gemini-office/shared';

const MAX_OUTPUT_CHARS = 64_000;
const MAX_RETURN_IMAGES = 4;
const MAX_IMAGE_BYTES = 4 * 1024 * 1024;
const DEFAULT_TIMEOUT_MS = 20_000;
const MAX_TIMEOUT_MS = 60_000;

export interface PythonStatusResult {
  ok: boolean;
  executable: string;
  version?: string;
  packages: Record<string, boolean>;
  error?: string;
}

export interface PythonInputFile {
  name: string;
  content: string;
  base64?: boolean;
}

export interface PythonExecRequest {
  code: string;
  pythonPath?: string;
  timeoutSec?: number;
  inputs?: PythonInputFile[];
}

export interface PythonExecResult {
  ok: boolean;
  stdout: string;
  stderr: string;
  exitCode: number | null;
  timedOut: boolean;
  elapsedMs: number;
  images: ToolResultImage[];
  outputFiles: Array<{ name: string; sizeBytes: number }>;
  error?: string;
}

export function isSafePythonExecutablePath(rawPath?: string): boolean {
  const trimmed = rawPath?.trim();
  if (!trimmed) return true;
  if (/[\r\n\0]/.test(trimmed)) return false;
  const base = path.basename(trimmed).toLowerCase();
  return /^(?:python(?:\d+(?:\.\d+)*)?|py)(?:\.exe)?$/.test(base);
}

function defaultPythonExecutable(customPath?: string): string {
  const trimmed = customPath?.trim();
  if (trimmed) {
    if (!isSafePythonExecutablePath(trimmed)) {
      throw new Error(`不允许的 Python 解释器路径：${trimmed}（可执行文件名必须为 python / python3 / py）`);
    }
    return trimmed;
  }
  return process.platform === 'win32' ? 'python' : 'python3';
}

function truncateText(raw: string, maxChars = MAX_OUTPUT_CHARS): string {
  if (raw.length <= maxChars) return raw;
  return `${raw.slice(0, maxChars)}\n... (输出已截断，共 ${raw.length} 字符)`;
}

function sanitizeInputFileName(raw: string): string {
  const base = path.basename(raw || '').replace(/[^\w.\-\u4e00-\u9fa5]/g, '_');
  if (!base || base === '.' || base === '..') {
    throw new Error(`无效的输入文件名：${raw}`);
  }
  return base;
}

const ALLOWED_PYTHON_ENV_KEYS = [
  'PATH',
  'PATHEXT',
  'SYSTEMROOT',
  'WINDIR',
  'COMSPEC',
  'OS',
  'NUMBER_OF_PROCESSORS',
  'PROCESSOR_ARCHITECTURE',
  'PROGRAMFILES',
  'PROGRAMFILES(X86)',
  'COMMONPROGRAMFILES',
  'LANG',
  'LC_ALL',
  'LC_CTYPE',
  'VIRTUAL_ENV',
  'CONDA_PREFIX',
  'PYTHONHOME',
] as const;

/**
 * Builds a minimal child-process environment for local Python execution so parent
 * secrets (API keys, proxy credentials, cloud tokens, etc.) are never exposed to scripts.
 */
export function buildMinimalPythonEnv(tmpDir?: string): NodeJS.ProcessEnv {
  const minimal: NodeJS.ProcessEnv = {};
  for (const key of ALLOWED_PYTHON_ENV_KEYS) {
    const val = process.env[key];
    if (typeof val === 'string' && val.length > 0) {
      minimal[key] = val;
    }
  }
  if (tmpDir) {
    minimal.TEMP = tmpDir;
    minimal.TMP = tmpDir;
    minimal.TMPDIR = tmpDir;
    minimal.HOME = tmpDir;
    minimal.USERPROFILE = tmpDir;
    minimal.MPLCONFIGDIR = tmpDir;
    minimal.GEMINI_OFFICE_OUTPUT_DIR = tmpDir;
  } else {
    if (process.env.TEMP) minimal.TEMP = process.env.TEMP;
    if (process.env.TMP) minimal.TMP = process.env.TMP;
  }
  minimal.PYTHONIOENCODING = 'utf-8';
  minimal.PYTHONUTF8 = '1';
  minimal.PYTHONDONTWRITEBYTECODE = '1';
  minimal.MPLBACKEND = 'Agg';
  return minimal;
}

export function probePythonRuntime(customPath?: string): Promise<PythonStatusResult> {
  let exe: string;
  try {
    exe = defaultPythonExecutable(customPath);
  } catch (err) {
    return Promise.resolve({
      ok: false,
      executable: String(customPath || ''),
      packages: {},
      error: err instanceof Error ? err.message : String(err),
    });
  }
  const probeScript = [
    'import json, sys',
    'pkgs = {}',
    'for p in ["numpy", "pandas", "matplotlib", "openpyxl", "scipy", "PIL"]:',
    '  try:',
    '    __import__(p)',
    '    pkgs[p] = True',
    '  except Exception:',
    '    pkgs[p] = False',
    'print(json.dumps({"version": sys.version.split()[0], "packages": pkgs}))',
  ].join('\n');

  return new Promise((resolve) => {
    execFile(
      exe,
      ['-c', probeScript],
      {
        encoding: 'utf8',
        windowsHide: true,
        timeout: 8_000,
        env: buildMinimalPythonEnv(),
      },
      (err, stdout, stderr) => {
        if (err) {
          resolve({
            ok: false,
            executable: exe,
            packages: {},
            error: (stderr || err.message || '无法调用 Python 解释器').trim(),
          });
          return;
        }
        try {
          const parsed = JSON.parse((stdout || '').trim()) as {
            version?: string;
            packages?: Record<string, boolean>;
          };
          resolve({
            ok: true,
            executable: exe,
            version: parsed.version,
            packages: parsed.packages || {},
          });
        } catch {
          resolve({
            ok: false,
            executable: exe,
            packages: {},
            error: '解析 Python 版本探测输出失败',
          });
        }
      },
    );
  });
}

function imageMimeFromExt(ext: string): string | null {
  switch (ext.toLowerCase()) {
    case '.png':
      return 'image/png';
    case '.jpg':
    case '.jpeg':
      return 'image/jpeg';
    case '.webp':
      return 'image/webp';
    default:
      return null;
  }
}

export async function runPythonInSandbox(req: PythonExecRequest): Promise<PythonExecResult> {
  const code = String(req.code || '').trim();
  if (!code) {
    return {
      ok: false,
      stdout: '',
      stderr: '',
      exitCode: null,
      timedOut: false,
      elapsedMs: 0,
      images: [],
      outputFiles: [],
      error: 'Python code 不能为空',
    };
  }

  const exe = defaultPythonExecutable(req.pythonPath);
  const timeoutMs =
    typeof req.timeoutSec === 'number' && Number.isFinite(req.timeoutSec)
      ? Math.max(1_000, Math.min(MAX_TIMEOUT_MS, Math.round(req.timeoutSec * 1_000)))
      : DEFAULT_TIMEOUT_MS;

  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-office-py-'));
  const scriptPath = path.join(tmpDir, '_gemini_run.py');
  const start = Date.now();

  try {
    const inputNames = new Set<string>(['_gemini_run.py']);
    if (Array.isArray(req.inputs)) {
      for (const f of req.inputs.slice(0, 10)) {
        if (!f || typeof f.name !== 'string' || typeof f.content !== 'string') continue;
        const safeName = sanitizeInputFileName(f.name);
        const dest = path.join(tmpDir, safeName);
        if (f.base64) {
          fs.writeFileSync(dest, Buffer.from(f.content, 'base64'));
        } else {
          fs.writeFileSync(dest, f.content, 'utf8');
        }
        inputNames.add(safeName);
      }
    }

    // Wrap script to configure headless matplotlib backend & clean UTF-8 output safely
    const wrapped = [
      'import os, sys',
      'os.environ.setdefault("MPLBACKEND", "Agg")',
      code,
      '',
    ].join('\n');
    fs.writeFileSync(scriptPath, wrapped, 'utf8');

    const execOutcome = await new Promise<{
      stdout: string;
      stderr: string;
      exitCode: number | null;
      timedOut: boolean;
      spawnErr?: string;
    }>((resolve) => {
      let didTimeout = false;
      let settled = false;
      const child = execFile(
        exe,
        [scriptPath],
        {
          cwd: tmpDir,
          encoding: 'utf8',
          windowsHide: true,
          maxBuffer: 4 * 1024 * 1024,
          env: buildMinimalPythonEnv(tmpDir),
        },
        (err, stdout, stderr) => {
          clearTimeout(killTimer);
          if (settled) return;
          settled = true;
          if (err) {
            const codeVal =
              typeof (err as NodeJS.ErrnoException & { code?: unknown }).code === 'number'
                ? (err as { code: number }).code
                : null;
            const killed = didTimeout || Boolean((err as { killed?: boolean }).killed);
            resolve({
              stdout: stdout || '',
              stderr: stderr || '',
              exitCode: codeVal,
              timedOut: killed,
              spawnErr: codeVal === null && !killed ? err.message : undefined,
            });
            return;
          }
          resolve({
            stdout: stdout || '',
            stderr: stderr || '',
            exitCode: 0,
            timedOut: false,
          });
        },
      );

      const killTimer = setTimeout(() => {
        didTimeout = true;
        if (process.platform === 'win32' && child.pid) {
          execFile(
            'taskkill',
            ['/PID', String(child.pid), '/T', '/F'],
            { windowsHide: true },
            () => {
              try {
                child.kill('SIGKILL');
              } catch {
                // ignore
              }
            },
          );
        } else {
          try {
            child.kill('SIGKILL');
          } catch {
            // ignore
          }
        }
      }, timeoutMs);
    });

    const images: ToolResultImage[] = [];
    const outputFiles: Array<{ name: string; sizeBytes: number }> = [];
    for (const entry of fs.readdirSync(tmpDir)) {
      if (inputNames.has(entry)) continue;
      const fullPath = path.join(tmpDir, entry);
      let stat: fs.Stats;
      try {
        stat = fs.lstatSync(fullPath);
      } catch {
        continue;
      }
      if (stat.isSymbolicLink() || !stat.isFile()) continue;
      outputFiles.push({ name: entry, sizeBytes: stat.size });
      const mimeType = imageMimeFromExt(path.extname(entry));
      if (mimeType && images.length < MAX_RETURN_IMAGES && stat.size > 0 && stat.size <= MAX_IMAGE_BYTES) {
        images.push({
          mimeType,
          dataBase64: fs.readFileSync(fullPath).toString('base64'),
          label: entry,
        });
      }
    }

    const ok = execOutcome.exitCode === 0 && !execOutcome.timedOut && !execOutcome.spawnErr;
    const errMsg = execOutcome.timedOut
      ? `Python 脚本执行超时（>${Math.round(timeoutMs / 1000)}s）`
      : execOutcome.spawnErr
        ? `启动 Python 失败：${execOutcome.spawnErr}`
        : !ok
          ? truncateText((execOutcome.stderr || `退出码 ${execOutcome.exitCode}`).trim(), 2000)
          : undefined;

    return {
      ok,
      stdout: truncateText(execOutcome.stdout),
      stderr: truncateText(execOutcome.stderr),
      exitCode: execOutcome.exitCode,
      timedOut: execOutcome.timedOut,
      elapsedMs: Date.now() - start,
      images,
      outputFiles,
      error: errMsg,
    };
  } finally {
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true, maxRetries: 3, retryDelay: 50 });
    } catch {
      // Never mask the primary execution result if a lingering handle temporarily locks tmpDir on Windows
    }
  }
}
