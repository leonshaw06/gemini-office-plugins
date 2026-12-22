const EXT_TO_MIME: Readonly<Record<string, string>> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  webp: 'image/webp',
  gif: 'image/gif',
  bmp: 'image/bmp',
  svg: 'image/svg+xml',
  pdf: 'application/pdf',
  txt: 'text/plain',
  md: 'text/markdown',
  csv: 'text/csv',
  json: 'application/json',
};

const MIME_TO_EXT: Readonly<Record<string, string>> = {
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/jpg': 'jpg',
  'image/webp': 'webp',
  'image/gif': 'gif',
  'image/bmp': 'bmp',
};

const GENERIC_CLIPBOARD_IMAGE_RE = /^(?:image|blob)(?:\.[a-z0-9]+)?$/i;
const DATA_IMAGE_SRC_RE =
  /<img\b[^>]*\bsrc\s*=\s*["'](data:(image\/(?:png|jpe?g|webp|gif|bmp));base64,([A-Za-z0-9+/=\s]+))["']/gi;

export interface ClipboardFileItemLike {
  kind: string;
  type?: string;
  getAsFile: () => File | null;
}

export interface ClipboardDataLike {
  getData: (format: string) => string;
  items?: ArrayLike<ClipboardFileItemLike>;
  files?: ArrayLike<File>;
}

export interface ClipboardPastePayload {
  files: File[];
  plainText: string;
}

export function inferMimeType(file: Pick<File, 'name' | 'type'>): string {
  const raw = (file.type || '').trim().toLowerCase();
  if (raw && raw !== 'application/octet-stream') {
    return raw === 'image/jpg' ? 'image/jpeg' : raw;
  }
  const dotIdx = file.name.lastIndexOf('.');
  if (dotIdx >= 0) {
    const ext = file.name.slice(dotIdx + 1).toLowerCase();
    const mapped = EXT_TO_MIME[ext];
    if (mapped) return mapped;
  }
  return 'application/octet-stream';
}

function isImageLikeFile(file: File): boolean {
  return inferMimeType(file).startsWith('image/');
}

function isGenericClipboardImageName(name: string): boolean {
  const trimmed = (name || '').trim();
  return !trimmed || GENERIC_CLIPBOARD_IMAGE_RE.test(trimmed);
}

function formatTimeStamp(now: Date): string {
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`;
}

function normalizePastedFile(file: File, index: number, total: number, stamp: string): File {
  const mime = inferMimeType(file);
  const needsRename = mime.startsWith('image/') && isGenericClipboardImageName(file.name);
  const needsMimeFix = mime !== file.type;
  if (!needsRename && !needsMimeFix) {
    return file;
  }
  const ext = MIME_TO_EXT[mime] || 'png';
  const name = needsRename
    ? `pasted-image-${stamp}${total > 1 ? `-${index + 1}` : ''}.${ext}`
    : file.name;
  return new File([file], name, {
    type: mime,
    lastModified: file.lastModified || Date.now(),
  });
}

function extractDataUrlImages(html: string, stamp: string): File[] {
  if (!html) return [];
  const files: File[] = [];
  DATA_IMAGE_SRC_RE.lastIndex = 0;
  let match: RegExpExecArray | null;
  let idx = 0;
  while ((match = DATA_IMAGE_SRC_RE.exec(html)) !== null) {
    const mimeRaw = (match[2] || '').toLowerCase();
    const mime = mimeRaw === 'image/jpg' ? 'image/jpeg' : mimeRaw;
    const base64 = (match[3] || '').replace(/\s+/g, '');
    if (!base64) continue;
    try {
      const bin = atob(base64);
      if (bin.length === 0) continue;
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i += 1) {
        bytes[i] = bin.charCodeAt(i);
      }
      const ext = MIME_TO_EXT[mime] || 'png';
      idx += 1;
      files.push(
        new File([bytes], `pasted-image-${stamp}-${idx}.${ext}`, {
          type: mime,
          lastModified: Date.now(),
        }),
      );
    } catch {
      // skip malformed inline data URLs
    }
  }
  if (files.length === 1 && files[0]) {
    const only = files[0];
    const ext = MIME_TO_EXT[only.type] || 'png';
    return [new File([only], `pasted-image-${stamp}.${ext}`, { type: only.type, lastModified: only.lastModified })];
  }
  return files;
}

/**
 * Extracts pasted files (screenshots, Explorer files, inline HTML data-URI images)
 * and plain text from a DOM paste event's clipboardData.
 *
 * When copying cells/shapes/text from Office apps on Windows, the clipboard often
 * carries both meaningful text and a synthetic `image.png` bitmap preview; in that
 * case we drop only the generic synthetic bitmap so text pasting stays clean while
 * preserving real named files and pure image pastes.
 */
export function extractClipboardPaste(
  clipboardData: ClipboardDataLike | null | undefined,
  now: Date = new Date(),
): ClipboardPastePayload {
  if (!clipboardData) {
    return { files: [], plainText: '' };
  }

  const rawPlain = clipboardData.getData('text/plain') || '';
  const hasMeaningfulText = rawPlain.replace(/[\s\uFFFC]+/g, '').length > 0;
  const stamp = formatTimeStamp(now);

  const rawFiles: File[] = [];
  if (clipboardData.items) {
    for (let i = 0; i < clipboardData.items.length; i += 1) {
      const item = clipboardData.items[i];
      if (!item || item.kind !== 'file') continue;
      const file = item.getAsFile();
      if (file) rawFiles.push(file);
    }
  }
  if (rawFiles.length === 0 && clipboardData.files) {
    for (let i = 0; i < clipboardData.files.length; i += 1) {
      const file = clipboardData.files[i];
      if (file) rawFiles.push(file);
    }
  }

  if (hasMeaningfulText) {
    const kept = rawFiles.filter(
      (file) => !(isImageLikeFile(file) && isGenericClipboardImageName(file.name)),
    );
    return {
      files: kept.map((file, idx) => normalizePastedFile(file, idx, kept.length, stamp)),
      plainText: rawPlain,
    };
  }

  if (rawFiles.length > 0) {
    return {
      files: rawFiles.map((file, idx) => normalizePastedFile(file, idx, rawFiles.length, stamp)),
      plainText: '',
    };
  }

  const html = clipboardData.getData('text/html') || '';
  const htmlImages = extractDataUrlImages(html, stamp);
  return {
    files: htmlImages,
    plainText: '',
  };
}
