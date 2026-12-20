import { execFile } from 'node:child_process';
import fs from 'node:fs';
import { resolveConversationsDir } from '../config/store.js';

export interface PickFolderResult {
  canceled: boolean;
  path: string | null;
}

const WIN_PICK_FOLDER_SCRIPT = [
  '[Console]::OutputEncoding = [System.Text.Encoding]::UTF8',
  'Add-Type -AssemblyName System.Windows.Forms',
  'Add-Type -AssemblyName System.Drawing',
  '$dialog = New-Object System.Windows.Forms.FolderBrowserDialog',
  "$dialog.Description = '选择会话存储目录'",
  '$dialog.ShowNewFolderButton = $true',
  '$init = $env:GEMINI_OFFICE_INITIAL_DIR',
  'if ($init -and (Test-Path -LiteralPath $init -PathType Container)) { $dialog.SelectedPath = $init }',
  '$owner = New-Object System.Windows.Forms.Form',
  '$owner.TopMost = $true',
  "$owner.StartPosition = 'CenterScreen'",
  '$owner.ShowInTaskbar = $false',
  '$owner.Opacity = 0',
  '$owner.Size = New-Object System.Drawing.Size(1, 1)',
  '$owner.Show()',
  'try {',
  '  if ($dialog.ShowDialog($owner) -eq [System.Windows.Forms.DialogResult]::OK) {',
  '    Write-Output $dialog.SelectedPath',
  '  }',
  '} finally {',
  '  $owner.Close()',
  '  $owner.Dispose()',
  '  $dialog.Dispose()',
  '}',
].join('\n');

export function pickLocalFolder(initialDir?: string): Promise<PickFolderResult> {
  let safeInitial = '';
  try {
    const resolved = resolveConversationsDir(initialDir);
    if (fs.existsSync(resolved) && fs.statSync(resolved).isDirectory()) {
      safeInitial = resolved;
    }
  } catch {
    safeInitial = '';
  }

  return new Promise((resolve, reject) => {
    if (process.platform === 'win32') {
      execFile(
        'powershell.exe',
        ['-NoProfile', '-NonInteractive', '-STA', '-Command', WIN_PICK_FOLDER_SCRIPT],
        {
          env: { ...process.env, GEMINI_OFFICE_INITIAL_DIR: safeInitial },
          encoding: 'utf8',
          windowsHide: true,
          timeout: 120_000,
        },
        (err, stdout) => {
          if (err) {
            reject(new Error(`无法打开文件夹选择器：${err.message}`));
            return;
          }
          const picked = stdout.trim();
          resolve(picked ? { canceled: false, path: picked } : { canceled: true, path: null });
        },
      );
      return;
    }

    if (process.platform === 'darwin') {
      const script = safeInitial
        ? 'on run argv\nPOSIX path of (choose folder with prompt "选择会话存储目录" default location (POSIX file (item 1 of argv)))\nend run'
        : 'POSIX path of (choose folder with prompt "选择会话存储目录")';
      const args = safeInitial ? ['-e', script, '--', safeInitial] : ['-e', script];
      execFile('osascript', args, { encoding: 'utf8', timeout: 120_000 }, (err, stdout) => {
        if (err) {
          if (/User canceled|-128/i.test(err.message)) {
            resolve({ canceled: true, path: null });
            return;
          }
          reject(new Error(`无法打开文件夹选择器：${err.message}`));
          return;
        }
        const picked = stdout.trim();
        resolve(picked ? { canceled: false, path: picked } : { canceled: true, path: null });
      });
      return;
    }

    const args = ['--file-selection', '--directory', '--title=选择会话存储目录'];
    if (safeInitial) {
      args.push(`--filename=${safeInitial}/`);
    }
    execFile('zenity', args, { encoding: 'utf8', timeout: 120_000 }, (err, stdout) => {
      if (err) {
        if ((err as { code?: number }).code === 1) {
          resolve({ canceled: true, path: null });
          return;
        }
        reject(new Error(`无法打开文件夹选择器：${err.message}`));
        return;
      }
      const picked = stdout.trim();
      resolve(picked ? { canceled: false, path: picked } : { canceled: true, path: null });
    });
  });
}
