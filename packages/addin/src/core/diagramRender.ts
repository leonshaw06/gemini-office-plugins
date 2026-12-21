import { stripDataUrlPrefix } from './imageTrim';

export interface RenderDiagramOptions {
  format: 'mermaid' | 'svg';
  code: string;
  theme?: 'default' | 'neutral' | 'forest' | 'dark';
  background?: 'white' | 'transparent';
  scale?: number;
}

export interface RenderedDiagramPng {
  mimeType: 'image/png';
  dataBase64: string;
  widthPx: number;
  heightPx: number;
}

function parseSvgDimensions(svgEl: SVGSVGElement): { width: number; height: number } {
  const wAttr = parseFloat(svgEl.getAttribute('width') || '');
  const hAttr = parseFloat(svgEl.getAttribute('height') || '');
  const vb = (svgEl.getAttribute('viewBox') || '').trim().split(/[\s,]+/).map(Number);

  if (Number.isFinite(wAttr) && wAttr > 0 && Number.isFinite(hAttr) && hAttr > 0) {
    return { width: wAttr, height: hAttr };
  }
  if (vb.length === 4 && vb.every((n) => Number.isFinite(n)) && vb[2]! > 0 && vb[3]! > 0) {
    return { width: vb[2]!, height: vb[3]! };
  }
  return { width: 960, height: 540 };
}

/**
 * Strips scripts, inline event handlers, foreignObject HTML (which taints Canvas in Chromium),
 * and javascript:/external references so the SVG can be safely rasterized to PNG.
 */
export function sanitizeSvgForCanvas(rawSvg: string): {
  svgText: string;
  width: number;
  height: number;
} {
  const parser = new DOMParser();
  const doc = parser.parseFromString(rawSvg, 'image/svg+xml');
  const parseErr = doc.querySelector('parsererror');
  if (parseErr) {
    throw new Error(`SVG 解析失败：${(parseErr.textContent || '').slice(0, 160)}`);
  }

  const root = doc.documentElement;
  if (!root || root.tagName.toLowerCase() !== 'svg') {
    throw new Error('输入内容不是有效的 <svg> 文档');
  }

  // Ensure XMLNS exists for standalone data-URI rasterization
  if (!root.getAttribute('xmlns')) {
    root.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
  }

  // Strip potentially dangerous or canvas-tainting elements
  for (const tag of ['script', 'foreignObject', 'iframe', 'object', 'embed']) {
    for (const el of Array.from(root.getElementsByTagName(tag))) {
      el.remove();
    }
  }

  const allEls = [root, ...Array.from(root.getElementsByTagName('*'))];
  for (const el of allEls) {
    for (const attr of Array.from(el.attributes)) {
      const name = attr.name.toLowerCase();
      const val = attr.value.trim().toLowerCase();
      if (name.startsWith('on')) {
        el.removeAttribute(attr.name);
        continue;
      }
      if ((name === 'href' || name === 'xlink:href') && !val.startsWith('#')) {
        if (val.startsWith('javascript:') || val.startsWith('http:') || val.startsWith('https:') || val.startsWith('//')) {
          el.removeAttribute(attr.name);
        }
      }
    }
  }

  const svgEl = root as unknown as SVGSVGElement;
  const dims = parseSvgDimensions(svgEl);
  root.setAttribute('width', String(Math.ceil(dims.width)));
  root.setAttribute('height', String(Math.ceil(dims.height)));

  const serializer = new XMLSerializer();
  return {
    svgText: serializer.serializeToString(root),
    width: Math.ceil(dims.width),
    height: Math.ceil(dims.height),
  };
}

let mermaidModulePromise: Promise<(typeof import('mermaid'))['default']> | null = null;
let mermaidCounter = 0;

async function renderMermaidToSvg(
  code: string,
  theme: 'default' | 'neutral' | 'forest' | 'dark',
): Promise<string> {
  if (!mermaidModulePromise) {
    mermaidModulePromise = import('mermaid').then((m) => m.default);
  }
  const mermaid = await mermaidModulePromise;
  // Mermaid 13 renders pure SVG labels natively; 'stricter' + imageLabels:false avoids external URLs / tainted canvas
  mermaid.initialize({
    startOnLoad: false,
    securityLevel: 'stricter',
    imageLabels: false,
    theme,
    fontFamily: 'Microsoft YaHei, Segoe UI, sans-serif',
  });
  mermaidCounter += 1;
  const id = `gemini_mermaid_${Date.now().toString(36)}_${mermaidCounter}`;
  const { svg } = await mermaid.render(id, code.trim());
  return svg;
}

export async function renderDiagramToPng(opts: RenderDiagramOptions): Promise<RenderedDiagramPng> {
  const rawCode = opts.code.trim();
  if (!rawCode) {
    throw new Error('图表代码不能为空');
  }

  const rawSvg =
    opts.format === 'mermaid'
      ? await renderMermaidToSvg(rawCode, opts.theme || 'default')
      : rawCode;

  const { svgText, width, height } = sanitizeSvgForCanvas(rawSvg);
  const scaleReq = typeof opts.scale === 'number' && Number.isFinite(opts.scale) ? opts.scale : 2;
  const maxLongEdge = 2400;
  const baseLong = Math.max(width, height, 1);
  const effectiveScale = Math.min(Math.max(1, scaleReq), maxLongEdge / baseLong);
  const outW = Math.max(64, Math.round(width * effectiveScale));
  const outH = Math.max(64, Math.round(height * effectiveScale));

  const svgDataUrl = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svgText)}`;

  const pngBase64 = await new Promise<string>((resolve, reject) => {
    const img = new Image();
    img.onload = () => {
      try {
        const canvas = document.createElement('canvas');
        canvas.width = outW;
        canvas.height = outH;
        const ctx = canvas.getContext('2d');
        if (!ctx) {
          reject(new Error('无法创建 Canvas 2D 上下文'));
          return;
        }
        if ((opts.background || 'white') === 'white') {
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, outW, outH);
        }
        ctx.drawImage(img, 0, 0, outW, outH);
        resolve(stripDataUrlPrefix(canvas.toDataURL('image/png')));
      } catch (err) {
        reject(err instanceof Error ? err : new Error(String(err)));
      }
    };
    img.onerror = () => {
      reject(new Error('SVG 栅格化为 PNG 失败，请检查 Mermaid/SVG 语法'));
    };
    img.src = svgDataUrl;
  });

  if (!pngBase64) {
    throw new Error('导出的 PNG 内容为空');
  }

  return {
    mimeType: 'image/png',
    dataBase64: pngBase64,
    widthPx: outW,
    heightPx: outH,
  };
}
