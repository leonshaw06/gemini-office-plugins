import type { AttachmentItem } from '@gemini-office/shared';

export interface NormalizedCropBox {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

export function stripDataUrlPrefix(raw: string): string {
  return raw.replace(/^data:[^;]+;base64,/i, '').replace(/\s+/g, '');
}

export function estimateBase64Bytes(base64: string): number {
  const len = base64.length;
  if (len === 0) return 0;
  const padding = base64.endsWith('==') ? 2 : base64.endsWith('=') ? 1 : 0;
  return Math.max(0, Math.floor((len * 3) / 4) - padding);
}

export function sanitizeImageFileName(raw: string): string {
  const cleaned = raw
    .replace(/[\\/:*?"<>|\r\n\t]+/g, '-')
    .replace(/\s+/g, '_')
    .replace(/-+/g, '-')
    .replace(/^[-_]+|[-_]+$/g, '')
    .slice(0, 40);
  return cleaned || 'shape';
}

export function loadHtmlImage(dataUrl: string): Promise<HTMLImageElement | null> {
  if (typeof Image === 'undefined' || typeof document === 'undefined') {
    return Promise.resolve(null);
  }
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => resolve(null);
    img.src = dataUrl;
  });
}

export async function cropImageRegionToPng(
  base64: string,
  mimeType: string,
  normBox: NormalizedCropBox,
  padPx = 0,
  maxLongEdge = 1024,
): Promise<{ mimeType: string; dataBase64: string } | null> {
  const img = await loadHtmlImage(`data:${mimeType};base64,${base64}`);
  if (!img || !img.naturalWidth || !img.naturalHeight) return null;

  const iw = img.naturalWidth;
  const ih = img.naturalHeight;
  const sx = Math.max(0, Math.floor(normBox.left * iw - padPx));
  const sy = Math.max(0, Math.floor(normBox.top * ih - padPx));
  const ex = Math.min(iw, Math.ceil((1 - normBox.right) * iw + padPx));
  const ey = Math.min(ih, Math.ceil((1 - normBox.bottom) * ih + padPx));
  const sw = Math.max(1, ex - sx);
  const sh = Math.max(1, ey - sy);

  const scale = Math.max(sw, sh) > maxLongEdge ? maxLongEdge / Math.max(sw, sh) : 1;
  const dw = Math.max(1, Math.round(sw * scale));
  const dh = Math.max(1, Math.round(sh * scale));

  try {
    const canvas = document.createElement('canvas');
    canvas.width = dw;
    canvas.height = dh;
    const ctx = canvas.getContext('2d');
    if (!ctx) return null;
    ctx.drawImage(img, sx, sy, sw, sh, 0, 0, dw, dh);
    const out = stripDataUrlPrefix(canvas.toDataURL('image/png'));
    return out ? { mimeType: 'image/png', dataBase64: out } : null;
  } catch {
    return null;
  }
}

export async function normalizeExtractedImageToAttachment(
  extracted: {
    mimeType: string;
    dataBase64: string;
    fileName: string;
    crop?: NormalizedCropBox;
  },
  attachmentNameBase: string,
  idPrefix = 'att_img',
): Promise<AttachmentItem | null> {
  const directMimes = new Set(['image/png', 'image/jpeg', 'image/webp', 'image/gif']);
  const needsCanvas = Boolean(extracted.crop) || !directMimes.has(extracted.mimeType);
  let mimeType = extracted.mimeType;
  let dataBase64 = stripDataUrlPrefix(extracted.dataBase64);

  if (!dataBase64) return null;

  if (needsCanvas) {
    const box = extracted.crop || { left: 0, top: 0, right: 0, bottom: 0 };
    const converted = await cropImageRegionToPng(dataBase64, mimeType, box, 0, 1024);
    if (converted) {
      mimeType = converted.mimeType;
      dataBase64 = converted.dataBase64;
    } else if (!directMimes.has(mimeType)) {
      return null;
    }
  } else {
    const img = await loadHtmlImage(`data:${mimeType};base64,${dataBase64}`);
    if (img && Math.max(img.naturalWidth, img.naturalHeight) > 1280) {
      const resized = await cropImageRegionToPng(
        dataBase64,
        mimeType,
        { left: 0, top: 0, right: 0, bottom: 0 },
        0,
        1024,
      );
      if (resized) {
        mimeType = resized.mimeType;
        dataBase64 = resized.dataBase64;
      }
    }
  }

  const ext =
    mimeType === 'image/jpeg'
      ? 'jpg'
      : mimeType === 'image/webp'
        ? 'webp'
        : mimeType === 'image/gif'
          ? 'gif'
          : 'png';

  return {
    id: `${idPrefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
    name: `${attachmentNameBase}.${ext}`,
    mimeType,
    dataBase64,
    sizeBytes: estimateBase64Bytes(dataBase64),
  };
}

function parseHexColorRgb(raw?: string): [number, number, number] | null {
  if (!raw || typeof raw !== 'string') return null;
  const hex = raw.replace(/^#/, '').trim();
  if (!/^[0-9a-fA-F]{6}$/.test(hex)) return null;
  return [
    Number.parseInt(hex.slice(0, 2), 16),
    Number.parseInt(hex.slice(2, 4), 16),
    Number.parseInt(hex.slice(4, 6), 16),
  ];
}

function medianNumber(values: number[]): number {
  if (values.length === 0) return 255;
  const sorted = [...values].sort((a, b) => a - b);
  return sorted[Math.floor(sorted.length / 2)]!;
}

export async function detectBlankBorderTrim(
  base64: string,
  mimeType: string,
  options: {
    shapeWidthPt: number;
    shapeHeightPt: number;
    paddingPt: number;
    tolerance: number;
    bgColor?: string;
  },
): Promise<
  | {
      ok: true;
      crop: NormalizedCropBox;
      detectedBg: string;
    }
  | { ok: false; reason: string }
> {
  const img = await loadHtmlImage(`data:${mimeType};base64,${base64}`);
  if (!img || !img.naturalWidth || !img.naturalHeight) {
    return { ok: false, reason: '无法解码图片像素以检测空白边框。' };
  }

  const maxScanEdge = 1024;
  const scale =
    Math.max(img.naturalWidth, img.naturalHeight) > maxScanEdge
      ? maxScanEdge / Math.max(img.naturalWidth, img.naturalHeight)
      : 1;
  const w = Math.max(1, Math.round(img.naturalWidth * scale));
  const h = Math.max(1, Math.round(img.naturalHeight * scale));

  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d');
  if (!ctx) return { ok: false, reason: '当前环境不支持 Canvas 像素读取。' };
  ctx.drawImage(img, 0, 0, w, h);

  let data: Uint8ClampedArray;
  try {
    data = ctx.getImageData(0, 0, w, h).data;
  } catch {
    return { ok: false, reason: '无法读取图片像素数据。' };
  }

  const sampleCorner = (cx: number, cy: number, out: Array<[number, number, number, number]>) => {
    for (let dy = 0; dy < 3; dy++) {
      for (let dx = 0; dx < 3; dx++) {
        const px = Math.min(w - 1, Math.max(0, cx + dx));
        const py = Math.min(h - 1, Math.max(0, cy + dy));
        const idx = (py * w + px) * 4;
        out.push([data[idx]!, data[idx + 1]!, data[idx + 2]!, data[idx + 3]!]);
      }
    }
  };

  const corners: Array<[number, number, number, number]> = [];
  sampleCorner(0, 0, corners);
  sampleCorner(w - 3, 0, corners);
  sampleCorner(0, h - 3, corners);
  sampleCorner(w - 3, h - 3, corners);

  const tol = Math.max(0, Math.min(80, options.tolerance));
  const explicitRgb = parseHexColorRgb(options.bgColor);
  const transparentCornerCount = corners.filter((p) => p[3] <= 20).length;
  const isTransparentBg = !explicitRgb && transparentCornerCount >= Math.ceil(corners.length * 0.6);

  let bgR = 255;
  let bgG = 255;
  let bgB = 255;
  let detectedBg = 'transparent';

  if (!isTransparentBg) {
    if (explicitRgb) {
      [bgR, bgG, bgB] = explicitRgb;
    } else {
      bgR = medianNumber(corners.map((p) => p[0]));
      bgG = medianNumber(corners.map((p) => p[1]));
      bgB = medianNumber(corners.map((p) => p[2]));
      const matching = corners.filter(
        (p) =>
          p[3] <= 20 ||
          Math.max(Math.abs(p[0] - bgR), Math.abs(p[1] - bgG), Math.abs(p[2] - bgB)) <=
            Math.max(24, tol * 2.2),
      ).length;
      if (matching < Math.ceil(corners.length * 0.6)) {
        return {
          ok: false,
          reason: '图片四角颜色不一致，未检测到统一空白背景；请使用 mode: "manual" 或指定 bgColor。',
        };
      }
    }
    const toHex = (n: number) => n.toString(16).padStart(2, '0').toUpperCase();
    detectedBg = `#${toHex(bgR)}${toHex(bgG)}${toHex(bgB)}`;
  }

  const alphaBlankThresh = Math.max(12, tol);
  const isBlank = (idx: number): boolean => {
    const a = data[idx + 3]!;
    if (isTransparentBg) return a <= alphaBlankThresh;
    if (a <= 15) return true;
    const dr = Math.abs(data[idx]! - bgR);
    const dg = Math.abs(data[idx + 1]! - bgG);
    const db = Math.abs(data[idx + 2]! - bgB);
    return dr <= tol && dg <= tol && db <= tol;
  };

  let minX = w;
  let minY = h;
  let maxX = -1;
  let maxY = -1;

  for (let y = 0; y < h; y++) {
    const rowOff = y * w * 4;
    for (let x = 0; x < w; x++) {
      if (!isBlank(rowOff + x * 4)) {
        if (x < minX) minX = x;
        if (x > maxX) maxX = x;
        if (y < minY) minY = y;
        if (y > maxY) maxY = y;
      }
    }
  }

  if (maxX < minX || maxY < minY) {
    return { ok: false, reason: '整张图片均为背景/空白像素，已取消裁剪避免清空画面。' };
  }

  const padPt = Math.max(0, Math.min(60, options.paddingPt));
  const padPxX = options.shapeWidthPt > 0 ? Math.round((padPt / options.shapeWidthPt) * w) : 0;
  const padPxY = options.shapeHeightPt > 0 ? Math.round((padPt / options.shapeHeightPt) * h) : 0;

  const paddedMinX = Math.max(0, minX - padPxX);
  const paddedMaxX = Math.min(w - 1, maxX + padPxX);
  const paddedMinY = Math.max(0, minY - padPxY);
  const paddedMaxY = Math.min(h - 1, maxY + padPxY);

  const left = Math.max(0, Math.min(0.9, paddedMinX / w));
  const top = Math.max(0, Math.min(0.9, paddedMinY / h));
  const right = Math.max(0, Math.min(0.9, (w - 1 - paddedMaxX) / w));
  const bottom = Math.max(0, Math.min(0.9, (h - 1 - paddedMaxY) / h));

  return {
    ok: true,
    crop: {
      left: Number(left.toFixed(4)),
      top: Number(top.toFixed(4)),
      right: Number(right.toFixed(4)),
      bottom: Number(bottom.toFixed(4)),
    },
    detectedBg,
  };
}
