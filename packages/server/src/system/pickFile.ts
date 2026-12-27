import { execFile } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';

export interface PickFileResult {
  canceled: boolean;
  path: string | null;
}

const WIN_PICK_PDF_SCRIPT = [
  '[Console]::OutputEncoding = [System.Text.Encoding]::UTF8',
  'Add-Type -AssemblyName System.Windows.Forms',
  'Add-Type -AssemblyName System.Drawing',
  '$dialog = New-Object System.Windows.Forms.OpenFileDialog',
  "$dialog.Title = '选择 PDF 文件'",
  "$dialog.Filter = 'PDF 文件 (*.pdf)|*.pdf'",
  '$dialog.CheckFileExists = $true',
  '$dialog.Multiselect = $false',
  '$init = $env:GEMINI_OFFICE_INITIAL_DIR',
  'if ($init -and (Test-Path -LiteralPath $init -PathType Container)) { $dialog.InitialDirectory = $init }',
  '$owner = New-Object System.Windows.Forms.Form',
  '$owner.TopMost = $true',
  "$owner.StartPosition = 'CenterScreen'",
  '$owner.ShowInTaskbar = $false',
  '$owner.Opacity = 0',
  '$owner.Size = New-Object System.Drawing.Size(1, 1)',
  '$owner.Show()',
  'try {',
  '  if ($dialog.ShowDialog($owner) -eq [System.Windows.Forms.DialogResult]::OK) {',
  '    Write-Output $dialog.FileName',
  '  }',
  '} finally {',
  '  $owner.Close()',
  '  $owner.Dispose()',
  '  $dialog.Dispose()',
  '}',
].join('\n');

export function pickLocalPdfFile(initialDir?: string): Promise<PickFileResult> {
  if (process.platform !== 'win32') {
    return Promise.resolve({ canceled: true, path: null });
  }
  let safeInitial = '';
  if (initialDir && initialDir.trim()) {
    try {
      const resolved = path.resolve(initialDir.trim());
      if (fs.existsSync(resolved) && fs.statSync(resolved).isDirectory()) {
        safeInitial = resolved;
      }
    } catch {
      safeInitial = '';
    }
  }
  return new Promise((resolve, reject) => {
    const encoded = Buffer.from(WIN_PICK_PDF_SCRIPT, 'utf16le').toString('base64');
    execFile(
      'powershell.exe',
      ['-NoProfile', '-STA', '-EncodedCommand', encoded],
      {
        windowsHide: true,
        timeout: 180_000,
        encoding: 'utf8',
        env: {
          ...process.env,
          GEMINI_OFFICE_INITIAL_DIR: safeInitial,
        },
      },
      (err, stdout) => {
        if (err) {
          reject(new Error(`无法打开系统文件选择框: ${err.message}`));
          return;
        }
        const selected = stdout.trim().split(/\r?\n/).pop()?.trim() || '';
        if (!selected) {
          resolve({ canceled: true, path: null });
          return;
        }
        resolve({ canceled: false, path: selected });
      },
    );
  });
}
