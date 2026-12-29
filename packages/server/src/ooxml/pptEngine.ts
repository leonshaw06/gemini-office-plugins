import JSZip from 'jszip';
import { XMLParser } from 'fast-xml-parser';
import PptxGenJS from 'pptxgenjs';
import type {
  PptBuildRequest,
  PptChartSpec,
  PptSlideSpec,
  PptThemeInfo,
} from '@gemini-office/shared';

const EMU_PER_INCH = 914400;

export const DEFAULT_PPT_THEME: PptThemeInfo = {
  slideWidthInches: 13.333,
  slideHeightInches: 7.5,
  colors: {
    dk1: '1E293B',
    lt1: 'FFFFFF',
    dk2: '334155',
    lt2: 'F1F5F9',
    accent1: '2563EB',
    accent2: '0EA5E9',
    accent3: '10B981',
    accent4: 'F59E0B',
    accent5: '8B5CF6',
    accent6: 'EC4899',
  },
  fonts: {
    major: 'Microsoft YaHei',
    minor: 'Microsoft YaHei',
  },
  layouts: [],
};

function cleanHex(val: unknown, fallback: string): string {
  if (typeof val !== 'string') return fallback;
  const cleaned = val.replace(/^#/, '').trim().toUpperCase();
  return /^[0-9A-F]{6}$/.test(cleaned) ? cleaned : fallback;
}

function extractColorFromNode(node: unknown, fallback: string): string {
  if (!node || typeof node !== 'object') return fallback;
  const obj = node as Record<string, unknown>;
  const srgb = obj['a:srgbClr'] as Record<string, unknown> | undefined;
  if (srgb && typeof srgb['@_val'] === 'string') {
    return cleanHex(srgb['@_val'], fallback);
  }
  const sys = obj['a:sysClr'] as Record<string, unknown> | undefined;
  if (sys && typeof sys['@_lastClr'] === 'string') {
    return cleanHex(sys['@_lastClr'], fallback);
  }
  return fallback;
}

function extractFontFromNode(node: unknown, fallback: string): string {
  if (!node || typeof node !== 'object') return fallback;
  const obj = node as Record<string, unknown>;
  const ea = obj['a:ea'] as Record<string, unknown> | undefined;
  if (ea && typeof ea['@_typeface'] === 'string' && ea['@_typeface'].trim()) {
    return ea['@_typeface'].trim();
  }
  const latin = obj['a:latin'] as Record<string, unknown> | undefined;
  if (latin && typeof latin['@_typeface'] === 'string' && latin['@_typeface'].trim()) {
    return latin['@_typeface'].trim();
  }
  return fallback;
}

/**
 * Parses a Base64-encoded .pptx package (typically obtained from
 * Office.context.document.getFileAsync(Office.FileType.Compressed))
 * to extract slide dimensions, slide master theme colors, font scheme, and layout names.
 */
export async function parsePptxTheme(base64Pptx: string): Promise<PptThemeInfo> {
  const buf = Buffer.from(base64Pptx, 'base64');
  const zip = await JSZip.loadAsync(buf);
  const parser = new XMLParser({
    ignoreAttributes: false,
    attributeNamePrefix: '@_',
  });

  const theme: PptThemeInfo = {
    slideWidthInches: DEFAULT_PPT_THEME.slideWidthInches,
    slideHeightInches: DEFAULT_PPT_THEME.slideHeightInches,
    colors: { ...DEFAULT_PPT_THEME.colors },
    fonts: { ...DEFAULT_PPT_THEME.fonts },
    layouts: [],
  };

  // 1. Slide size from ppt/presentation.xml
  const presFile = zip.file('ppt/presentation.xml');
  if (presFile) {
    const presXml = parser.parse(await presFile.async('string')) as Record<string, unknown>;
    const pres = presXml['p:presentation'] as Record<string, unknown> | undefined;
    const sldSz = pres?.['p:sldSz'] as Record<string, unknown> | undefined;
    const cx = Number(sldSz?.['@_cx']);
    const cy = Number(sldSz?.['@_cy']);
    if (Number.isFinite(cx) && cx > 0 && Number.isFinite(cy) && cy > 0) {
      theme.slideWidthInches = Number((cx / EMU_PER_INCH).toFixed(3));
      theme.slideHeightInches = Number((cy / EMU_PER_INCH).toFixed(3));
    }
  }

  // 2. Theme colors & fonts from ppt/theme/theme1.xml
  const themeFile = zip.file('ppt/theme/theme1.xml');
  if (themeFile) {
    const themeXml = parser.parse(await themeFile.async('string')) as Record<string, unknown>;
    const root = themeXml['a:theme'] as Record<string, unknown> | undefined;
    const elements = root?.['a:themeElements'] as Record<string, unknown> | undefined;
    const clrScheme = elements?.['a:clrScheme'] as Record<string, unknown> | undefined;

    if (clrScheme) {
      theme.colors.dk1 = extractColorFromNode(clrScheme['a:dk1'], theme.colors.dk1);
      theme.colors.lt1 = extractColorFromNode(clrScheme['a:lt1'], theme.colors.lt1);
      theme.colors.dk2 = extractColorFromNode(clrScheme['a:dk2'], theme.colors.dk2);
      theme.colors.lt2 = extractColorFromNode(clrScheme['a:lt2'], theme.colors.lt2);
      theme.colors.accent1 = extractColorFromNode(clrScheme['a:accent1'], theme.colors.accent1);
      theme.colors.accent2 = extractColorFromNode(clrScheme['a:accent2'], theme.colors.accent2);
      theme.colors.accent3 = extractColorFromNode(clrScheme['a:accent3'], theme.colors.accent3);
      theme.colors.accent4 = extractColorFromNode(clrScheme['a:accent4'], theme.colors.accent4);
      theme.colors.accent5 = extractColorFromNode(clrScheme['a:accent5'], theme.colors.accent5);
      theme.colors.accent6 = extractColorFromNode(clrScheme['a:accent6'], theme.colors.accent6);
    }

    const fontScheme = elements?.['a:fontScheme'] as Record<string, unknown> | undefined;
    if (fontScheme) {
      theme.fonts.major = extractFontFromNode(fontScheme['a:majorFont'], theme.fonts.major);
      theme.fonts.minor = extractFontFromNode(fontScheme['a:minorFont'], theme.fonts.minor);
    }
  }

  // 3. Available slide layout names
  const layoutFiles = Object.keys(zip.files)
    .filter((name) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/i.test(name))
    .sort();
  for (const lf of layoutFiles) {
    const file = zip.file(lf);
    if (!file) continue;
    try {
      const parsed = parser.parse(await file.async('string')) as Record<string, unknown>;
      const sldLayout = parsed['p:sldLayout'] as Record<string, unknown> | undefined;
      const cSld = sldLayout?.['p:cSld'] as Record<string, unknown> | undefined;
      const layoutName = cSld?.['@_name'];
      if (typeof layoutName === 'string' && layoutName.trim()) {
        theme.layouts.push(layoutName.trim());
      }
    } catch {
      // ignore malformed layout xml
    }
  }

  return theme;
}

function mergeTheme(partial?: Partial<PptThemeInfo>): PptThemeInfo {
  return {
    slideWidthInches: partial?.slideWidthInches || DEFAULT_PPT_THEME.slideWidthInches,
    slideHeightInches: partial?.slideHeightInches || DEFAULT_PPT_THEME.slideHeightInches,
    colors: {
      ...DEFAULT_PPT_THEME.colors,
      ...(partial?.colors || {}),
    },
    fonts: {
      ...DEFAULT_PPT_THEME.fonts,
      ...(partial?.fonts || {}),
    },
    layouts: partial?.layouts || [],
  };
}

function mapChartType(
  pptx: PptxGenJS,
  type: PptChartSpec['type'],
): PptxGenJS.CHART_NAME {
  switch (type) {
    case 'bar':
      return pptx.ChartType.bar;
    case 'column':
      return pptx.ChartType.bar;
    case 'line':
      return pptx.ChartType.line;
    case 'pie':
      return pptx.ChartType.pie;
    case 'doughnut':
      return pptx.ChartType.doughnut;
    case 'area':
      return pptx.ChartType.area;
    default:
      return pptx.ChartType.bar;
  }
}

function addChartToSlide(
  pptx: PptxGenJS,
  slide: PptxGenJS.Slide,
  spec: PptChartSpec,
  theme: PptThemeInfo,
  box: { x: number; y: number; w: number; h: number },
) {
  const palette = [
    theme.colors.accent1,
    theme.colors.accent2,
    theme.colors.accent3,
    theme.colors.accent4,
    theme.colors.accent5,
    theme.colors.accent6,
  ];
  const chartData = spec.series.map((s) => ({
    name: s.name,
    labels: spec.categories,
    values: s.values,
  }));

  const isHorizontalBar = spec.type === 'bar';
  const isPieLike = spec.type === 'pie' || spec.type === 'doughnut';

  slide.addChart(mapChartType(pptx, spec.type), chartData, {
    x: spec.x ?? box.x,
    y: spec.y ?? box.y,
    w: spec.w ?? box.w,
    h: spec.h ?? box.h,
    barDir: isHorizontalBar ? 'bar' : 'col',
    chartColors: palette,
    showTitle: Boolean(spec.title),
    title: spec.title,
    titleColor: theme.colors.dk1,
    titleFontFace: theme.fonts.major,
    titleFontSize: 13,
    showLegend: spec.series.length > 1 || isPieLike,
    legendPos: isPieLike ? 'r' : 'b',
    legendFontSize: 10,
    legendColor: theme.colors.dk2,
    showValue: isPieLike ? false : true,
    showPercent: isPieLike,
    dataLabelFontSize: 9,
    dataLabelColor: theme.colors.dk1,
    valAxisLabelFontSize: 9,
    catAxisLabelFontSize: 10,
    valAxisLabelColor: theme.colors.dk2,
    catAxisLabelColor: theme.colors.dk2,
    valGridLine: { color: 'E2E8F0', size: 0.75, style: 'solid' },
  });
}

function readImageDimensionsFromBuffer(
  buf: Buffer,
): { width: number; height: number } | null {
  if (buf.length < 24) return null;
  // PNG: 8-byte signature + IHDR chunk (width at 16, height at 20, big-endian uint32)
  if (buf[0] === 0x89 && buf[1] === 0x50 && buf[2] === 0x4e && buf[3] === 0x47) {
    const width = buf.readUInt32BE(16);
    const height = buf.readUInt32BE(20);
    if (width > 0 && height > 0) return { width, height };
  }
  // JPEG: scan SOF0..SOF3/SOF5..SOF7/SOF9..SOF11/SOF13..SOF15 markers
  if (buf[0] === 0xff && buf[1] === 0xd8) {
    let offset = 2;
    while (offset + 9 < buf.length) {
      if (buf[offset] !== 0xff) {
        offset += 1;
        continue;
      }
      const marker = buf[offset + 1]!;
      offset += 2;
      if (marker === 0xd8 || marker === 0xd9) continue;
      if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) continue;
      if (offset + 2 > buf.length) break;
      const segLen = buf.readUInt16BE(offset);
      if (segLen < 2 || offset + segLen > buf.length) break;
      if (
        (marker >= 0xc0 && marker <= 0xc3) ||
        (marker >= 0xc5 && marker <= 0xc7) ||
        (marker >= 0xc9 && marker <= 0xcb) ||
        (marker >= 0xcd && marker <= 0xcf)
      ) {
        if (offset + 7 <= buf.length) {
          const height = buf.readUInt16BE(offset + 3);
          const width = buf.readUInt16BE(offset + 5);
          if (width > 0 && height > 0) return { width, height };
        }
        break;
      }
      offset += segLen;
    }
  }
  return null;
}

function addContainedImage(
  slide: PptxGenJS.Slide,
  image: NonNullable<PptSlideSpec['image']>,
  boxX: number,
  boxY: number,
  boxW: number,
  boxH: number,
): void {
  const cleanMime = image.mimeType.startsWith('image/') ? image.mimeType : 'image/png';
  const rawBase64 = image.dataBase64.replace(/^data:[^;]+;base64,/, '');
  const dims = readImageDimensionsFromBuffer(Buffer.from(rawBase64, 'base64'));

  let x = boxX;
  let y = boxY;
  let w = boxW;
  let h = boxH;

  if (dims && dims.width > 0 && dims.height > 0) {
    const scale = Math.min(boxW / dims.width, boxH / dims.height);
    w = dims.width * scale;
    h = dims.height * scale;
    x = boxX + (boxW - w) / 2;
    y = boxY + (boxH - h) / 2;
  }

  // Pass exact contained geometry instead of PptxGenJS sizing:'contain' which stretches ultra-wide PNGs
  slide.addImage({
    data: `${cleanMime};base64,${rawBase64}`,
    x,
    y,
    w,
    h,
  });
}

function normalizeHexColor(hex: string, fallback = '111827'): string {
  const cleaned = String(hex || '').trim().replace(/^#/, '').toUpperCase();
  if (/^[0-9A-F]{6}$/.test(cleaned)) return cleaned;
  return fallback;
}

function relativeLuminance(hex: string): number {
  const h = normalizeHexColor(hex, 'FFFFFF');
  const r = parseInt(h.slice(0, 2), 16) / 255;
  const g = parseInt(h.slice(2, 4), 16) / 255;
  const b = parseInt(h.slice(4, 6), 16) / 255;
  const toLin = (c: number) => (c <= 0.03928 ? c / 12.92 : Math.pow((c + 0.055) / 1.055, 2.4));
  return 0.2126 * toLin(r) + 0.7152 * toLin(g) + 0.0722 * toLin(b);
}

function contrastRatio(hexA: string, hexB: string): number {
  const l1 = relativeLuminance(hexA);
  const l2 = relativeLuminance(hexB);
  const lighter = Math.max(l1, l2);
  const darker = Math.min(l1, l2);
  return (lighter + 0.05) / (darker + 0.05);
}

function pickReadableColor(
  bgHex: string,
  preferredHex: string,
  minRatio = 4.5,
  darkFallback = '111827',
  lightFallback = 'F8FAFC',
): string {
  const bg = normalizeHexColor(bgHex, 'FFFFFF');
  const pref = normalizeHexColor(preferredHex, darkFallback);
  if (contrastRatio(bg, pref) >= minRatio) {
    return pref;
  }
  const cDark = contrastRatio(bg, darkFallback);
  const cLight = contrastRatio(bg, lightFallback);
  return cLight >= cDark ? lightFallback : darkFallback;
}

function deriveSlidePalette(theme: PptThemeInfo) {
  const slideBg = normalizeHexColor(theme.colors.lt1, 'FFFFFF');
  const isDarkSlide = relativeLuminance(slideBg) < 0.25;
  const rawLt2 = normalizeHexColor(theme.colors.lt2, isDarkSlide ? '1E293B' : 'F8FAFC');

  // Ensure card / panel / zebra-row surfaces remain distinct and harmonious on both light & dark themes
  let surfaceBg = rawLt2;
  if (isDarkSlide) {
    const lt2Lum = relativeLuminance(rawLt2);
    if (lt2Lum > 0.35 || contrastRatio(slideBg, rawLt2) < 1.15) {
      surfaceBg = '1E293B';
    }
  } else {
    const lt2Lum = relativeLuminance(rawLt2);
    if (lt2Lum < 0.55) {
      surfaceBg = 'F8FAFC';
    }
  }

  const borderColor = isDarkSlide ? '334155' : 'E2E8F0';
  const tableBorderColor = isDarkSlide ? '475569' : 'CBD5E1';
  const slideText = pickReadableColor(slideBg, theme.colors.dk1, 4.5);
  const slideSubtext = pickReadableColor(slideBg, theme.colors.dk2, 3.8, '475569', 'CBD5E1');
  const surfaceText = pickReadableColor(surfaceBg, theme.colors.dk1, 4.5);
  const surfaceSubtext = pickReadableColor(surfaceBg, theme.colors.dk2, 3.8, '475569', 'CBD5E1');
  const accent1 = normalizeHexColor(theme.colors.accent1, '1D4ED8');
  const tableHeaderText = pickReadableColor(accent1, theme.colors.lt1, 4.5, '111827', 'FFFFFF');
  const surfaceAccent = pickReadableColor(surfaceBg, accent1, 3.5, accent1, '38BDF8');

  return {
    slideBg,
    isDarkSlide,
    surfaceBg,
    borderColor,
    tableBorderColor,
    slideText,
    slideSubtext,
    surfaceText,
    surfaceSubtext,
    accent1,
    tableHeaderText,
    surfaceAccent,
  };
}

function renderSlide(pptx: PptxGenJS, spec: PptSlideSpec, theme: PptThemeInfo) {
  const slide = pptx.addSlide();
  const W = theme.slideWidthInches;
  const H = theme.slideHeightInches;
  const padX = W * 0.055;
  const contentW = W - padX * 2;
  const palette = deriveSlidePalette(theme);
  const accents = [
    theme.colors.accent1,
    theme.colors.accent2,
    theme.colors.accent3,
    theme.colors.accent4,
    theme.colors.accent5,
    theme.colors.accent6,
  ];

  slide.background = { color: palette.slideBg };

  const layout =
    spec.layout ||
    (spec.image && !spec.chart && !spec.table && !spec.cards?.length
      ? 'image'
      : spec.chart && (spec.bullets?.length || spec.cards?.length)
        ? 'chart-with-insights'
        : spec.chart
          ? 'chart'
          : spec.table
            ? 'table'
            : spec.cards?.length
              ? 'cards'
              : spec.rightBullets?.length
                ? 'two-column'
                : 'bullets');

  if (layout === 'title') {
    // Clean executive cover slide with left accent bar
    slide.addShape(pptx.ShapeType.rect, {
      x: 0,
      y: 0,
      w: 0.35,
      h: H,
      fill: { color: theme.colors.accent1 },
      line: { type: 'none' },
    });
    slide.addText(String(spec.title || ''), {
      x: padX + 0.3,
      y: H * 0.3,
      w: contentW - 0.5,
      h: 1.4,
      fontFace: theme.fonts.major,
      fontSize: 34,
      bold: true,
      color: palette.slideText,
      valign: 'bottom',
    });
    if (spec.subtitle) {
      slide.addText(spec.subtitle, {
        x: padX + 0.3,
        y: H * 0.3 + 1.55,
        w: contentW - 0.5,
        h: 0.9,
        fontFace: theme.fonts.minor,
        fontSize: 16,
        color: palette.slideSubtext,
        valign: 'top',
      });
    }
    if (spec.notes) slide.addNotes(spec.notes);
    return;
  }

  if (layout === 'image' && spec.image && !spec.title.trim()) {
    const pad = 0.35;
    const imgX = spec.image.x ?? pad;
    const imgY = spec.image.y ?? pad;
    const imgW = spec.image.w ?? W - pad * 2;
    const imgH = spec.image.h ?? H - pad * 2;
    addContainedImage(slide, spec.image, imgX, imgY, imgW, imgH);
    if (spec.footer) {
      slide.addText(spec.footer, {
        x: padX,
        y: H - 0.38,
        w: contentW,
        h: 0.28,
        fontFace: theme.fonts.minor,
        fontSize: 9,
        color: '94A3B8',
      });
    }
    if (spec.notes) slide.addNotes(spec.notes);
    return;
  }

  // Standard slide top accent bar + title header
  slide.addShape(pptx.ShapeType.rect, {
    x: 0,
    y: 0,
    w: W,
    h: 0.08,
    fill: { color: theme.colors.accent1 },
    line: { type: 'none' },
  });

  slide.addText(String(spec.title || ''), {
    x: padX,
    y: 0.32,
    w: contentW,
    h: 0.65,
    fontFace: theme.fonts.major,
    fontSize: 22,
    bold: true,
    color: palette.slideText,
    valign: 'middle',
  });

  let bodyY = 1.08;
  if (spec.subtitle) {
    slide.addText(spec.subtitle, {
      x: padX,
      y: 0.96,
      w: contentW,
      h: 0.38,
      fontFace: theme.fonts.minor,
      fontSize: 12.5,
      color: palette.slideSubtext,
    });
    bodyY = 1.42;
  }

  const bodyH = H - bodyY - 0.55;

  if (layout === 'image' && spec.image) {
    const imgX = spec.image.x ?? padX;
    const imgY = spec.image.y ?? bodyY;
    const imgW = spec.image.w ?? contentW;
    const imgH = spec.image.h ?? bodyH;
    addContainedImage(slide, spec.image, imgX, imgY, imgW, imgH);
  } else if (layout === 'chart' && spec.chart) {
    addChartToSlide(pptx, slide, spec.chart, theme, {
      x: padX,
      y: bodyY,
      w: contentW,
      h: bodyH,
    });
  } else if (layout === 'chart-with-insights' && spec.chart) {
    const chartW = contentW * 0.6;
    const rightX = padX + chartW + 0.35;
    const rightW = contentW - chartW - 0.35;

    addChartToSlide(pptx, slide, spec.chart, theme, {
      x: padX,
      y: bodyY,
      w: chartW,
      h: bodyH,
    });

    slide.addShape(pptx.ShapeType.roundRect, {
      x: rightX,
      y: bodyY,
      w: rightW,
      h: bodyH,
      rectRadius: 0.12,
      fill: { color: palette.surfaceBg },
      line: { color: palette.borderColor, pt: 0.75 },
    });

    const insightBullets =
      spec.bullets && spec.bullets.length > 0
        ? spec.bullets
        : (spec.cards || []).map((c) => `${c.metric ? `${c.metric} — ` : ''}${c.title}: ${c.body}`);

    slide.addText('核心洞察', {
      x: rightX + 0.22,
      y: bodyY + 0.18,
      w: rightW - 0.44,
      h: 0.38,
      fontFace: theme.fonts.major,
      fontSize: 14,
      bold: true,
      color: palette.surfaceAccent,
    });

    slide.addText(
      insightBullets.map((line) => ({
        text: line,
        options: { bullet: { indent: 14 }, paraSpaceAfter: 10 },
      })),
      {
        x: rightX + 0.22,
        y: bodyY + 0.62,
        w: rightW - 0.44,
        h: bodyH - 0.8,
        fontFace: theme.fonts.minor,
        fontSize: 12.5,
        color: palette.surfaceText,
        valign: 'top',
      },
    );
  } else if (layout === 'table' && spec.table && Array.isArray(spec.table.headers) && spec.table.headers.length > 0) {
    const headers = spec.table.headers.map((h) => String(h ?? ''));
    const colCount = headers.length;
    const safeBodyRows: unknown[][] = (Array.isArray(spec.table.rows) ? (spec.table.rows as unknown[]) : []).filter(
      (r): r is unknown[] => Array.isArray(r),
    );
    const rows: PptxGenJS.TableRow[] = [
      headers.map((h) => ({
        text: h,
        options: {
          bold: true,
          color: palette.tableHeaderText,
          fill: { color: palette.accent1 },
          fontFace: theme.fonts.major,
          fontSize: 11.5,
          align: 'left' as const,
          valign: 'middle' as const,
        },
      })),
      ...safeBodyRows.map((r, rIdx) => {
        const rowFill = rIdx % 2 === 1 ? palette.surfaceBg : palette.slideBg;
        const rowText = rIdx % 2 === 1 ? palette.surfaceText : palette.slideText;
        const normalizedRow = Array.from({ length: colCount }, (_, cIdx) =>
          cIdx < r.length && r[cIdx] !== null && r[cIdx] !== undefined ? String(r[cIdx]) : '',
        );
        return normalizedRow.map((cell) => ({
          text: cell,
          options: {
            color: rowText,
            fill: { color: rowFill },
            fontFace: theme.fonts.minor,
            fontSize: 11,
            valign: 'middle' as const,
          },
        }));
      }),
    ];

    slide.addTable(rows, {
      x: spec.table.x ?? padX,
      y: spec.table.y ?? bodyY,
      w: spec.table.w ?? contentW,
      h: spec.table.h ?? Math.min(bodyH, 0.45 * rows.length + 0.2),
      border: { type: 'solid', pt: 0.5, color: palette.tableBorderColor },
      margin: [0.06, 0.1, 0.06, 0.1],
    });
  } else if (layout === 'cards' && spec.cards && spec.cards.length > 0) {
    const cards = spec.cards.slice(0, 4);
    const gap = 0.25;
    const cardW = (contentW - gap * (cards.length - 1)) / cards.length;
    const cardH = Math.min(bodyH, 4.4);

    cards.forEach((card, i) => {
      const cx = padX + i * (cardW + gap);
      const accentColor = accents[(card.accentIndex ?? i) % accents.length] || palette.accent1;
      const metricColor = pickReadableColor(palette.surfaceBg, accentColor, 3.5, '1D4ED8', '38BDF8');

      slide.addShape(pptx.ShapeType.roundRect, {
        x: cx,
        y: bodyY + 0.15,
        w: cardW,
        h: cardH,
        rectRadius: 0.1,
        fill: { color: palette.surfaceBg },
        line: { color: palette.borderColor, pt: 0.75 },
      });

      slide.addShape(pptx.ShapeType.rect, {
        x: cx,
        y: bodyY + 0.15,
        w: cardW,
        h: 0.1,
        fill: { color: accentColor },
        line: { type: 'none' },
      });

      let innerY = bodyY + 0.4;
      if (card.metric) {
        slide.addText(card.metric, {
          x: cx + 0.2,
          y: innerY,
          w: cardW - 0.4,
          h: 0.7,
          fontFace: theme.fonts.major,
          fontSize: 28,
          bold: true,
          color: metricColor,
        });
        innerY += 0.75;
      }

      slide.addText(card.title, {
        x: cx + 0.2,
        y: innerY,
        w: cardW - 0.4,
        h: 0.5,
        fontFace: theme.fonts.major,
        fontSize: 15,
        bold: true,
        color: palette.surfaceText,
      });

      slide.addText(card.body, {
        x: cx + 0.2,
        y: innerY + 0.55,
        w: cardW - 0.4,
        h: cardH - (innerY - bodyY) - 0.7,
        fontFace: theme.fonts.minor,
        fontSize: 12,
        color: palette.surfaceSubtext,
        valign: 'top',
      });
    });
  } else if (layout === 'two-column') {
    const gap = 0.35;
    const colW = (contentW - gap) / 2;
    const leftItems = spec.bullets || [];
    const rightItems = spec.rightBullets || [];

    [
      { x: padX, items: leftItems, accent: theme.colors.accent1 },
      { x: padX + colW + gap, items: rightItems, accent: theme.colors.accent2 },
    ].forEach((col) => {
      slide.addShape(pptx.ShapeType.roundRect, {
        x: col.x,
        y: bodyY,
        w: colW,
        h: bodyH,
        rectRadius: 0.1,
        fill: { color: palette.surfaceBg },
        line: { color: palette.borderColor, pt: 0.75 },
      });
      slide.addShape(pptx.ShapeType.rect, {
        x: col.x,
        y: bodyY,
        w: colW,
        h: 0.08,
        fill: { color: col.accent },
        line: { type: 'none' },
      });
      slide.addText(
        col.items.map((text) => ({
          text,
          options: { bullet: { indent: 16 }, paraSpaceAfter: 10 },
        })),
        {
          x: col.x + 0.25,
          y: bodyY + 0.28,
          w: colW - 0.5,
          h: bodyH - 0.45,
          fontFace: theme.fonts.minor,
          fontSize: 13.5,
          color: palette.surfaceText,
          valign: 'top',
        },
      );
    });
  } else {
    // Clean executive bullet layout
    const bullets = spec.bullets || [];
    slide.addText(
      bullets.map((text) => ({
        text,
        options: { bullet: { indent: 18 }, paraSpaceAfter: 12 },
      })),
      {
        x: padX,
        y: bodyY + 0.1,
        w: contentW,
        h: bodyH - 0.1,
        fontFace: theme.fonts.minor,
        fontSize: 15,
        color: palette.slideText,
        valign: 'top',
      },
    );
  }

  if (spec.footer) {
    slide.addText(spec.footer, {
      x: padX,
      y: H - 0.38,
      w: contentW,
      h: 0.28,
      fontFace: theme.fonts.minor,
      fontSize: 9,
      color: '94A3B8',
    });
  }

  if (spec.notes) {
    slide.addNotes(spec.notes);
  }
}

/**
 * Generates a Base64-encoded native .pptx file strictly matching the target
 * presentation's dimensions, color palette, and font scheme, ready to be inserted
 * via PowerPoint's presentation.insertSlidesFromBase64().
 */
export async function buildNativeSlidesBase64(req: PptBuildRequest): Promise<string> {
  if (!Array.isArray(req.slides) || req.slides.length === 0) {
    throw new Error('slides 数组不能为空。');
  }

  const theme = mergeTheme(req.theme);
  const pptx = new PptxGenJS();
  pptx.defineLayout({
    name: 'GEMINI_CUSTOM',
    width: theme.slideWidthInches,
    height: theme.slideHeightInches,
  });
  pptx.layout = 'GEMINI_CUSTOM';
  pptx.theme = {
    headFontFace: theme.fonts.major,
    bodyFontFace: theme.fonts.minor,
  };

  for (const slideSpec of req.slides) {
    renderSlide(pptx, slideSpec, theme);
  }

  const base64 = await pptx.write({ outputType: 'base64' });
  if (typeof base64 !== 'string') {
    throw new Error('PptxGenJS 未返回有效的 Base64 数据。');
  }
  return base64;
}

export interface ExtractedShapeImage {
  mimeType: string;
  dataBase64: string;
  fileName: string;
  sheetName?: string;
  shapeId?: string;
  shapeName?: string;
  matchedBy?: 'id' | 'name' | 'inlineIndex';
  crop?: {
    left: number;
    top: number;
    right: number;
    bottom: number;
  };
}

function asArray<T>(val: T | T[] | undefined | null): T[] {
  if (val === undefined || val === null) return [];
  return Array.isArray(val) ? val : [val];
}

function resolveZipRelativePath(baseDir: string, target: string): string {
  const cleaned = target.replace(/\\/g, '/').trim();
  if (cleaned.startsWith('/')) {
    return cleaned.replace(/^\/+/, '');
  }
  const segments = [...baseDir.split('/').filter(Boolean), ...cleaned.split('/')];
  const resolved: string[] = [];
  for (const seg of segments) {
    if (!seg || seg === '.') continue;
    if (seg === '..') {
      resolved.pop();
    } else {
      resolved.push(seg);
    }
  }
  return resolved.join('/');
}

function mimeFromMediaExt(filePath: string): string {
  const lower = filePath.toLowerCase();
  if (lower.endsWith('.png')) return 'image/png';
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
  if (lower.endsWith('.gif')) return 'image/gif';
  if (lower.endsWith('.webp')) return 'image/webp';
  if (lower.endsWith('.bmp')) return 'image/bmp';
  if (lower.endsWith('.svg')) return 'image/svg+xml';
  if (lower.endsWith('.tif') || lower.endsWith('.tiff')) return 'image/tiff';
  if (lower.endsWith('.emf')) return 'image/x-emf';
  if (lower.endsWith('.wmf')) return 'image/x-wmf';
  return 'application/octet-stream';
}

function parseRelationshipsMap(
  parser: XMLParser,
  xmlText: string,
): Map<string, string> {
  const map = new Map<string, string>();
  const doc = parser.parse(xmlText) as Record<string, unknown>;
  const root = doc['Relationships'] as Record<string, unknown> | undefined;
  const rels = asArray(root?.['Relationship'] as Record<string, unknown> | Record<string, unknown>[] | undefined);
  for (const rel of rels) {
    const id = typeof rel['@_Id'] === 'string' ? rel['@_Id'] : '';
    const target = typeof rel['@_Target'] === 'string' ? rel['@_Target'] : '';
    if (id && target) {
      map.set(id, target);
    }
  }
  return map;
}

function parseSrcRectCrop(blipFill: Record<string, unknown> | undefined): ExtractedShapeImage['crop'] {
  const rect = blipFill?.['a:srcRect'] as Record<string, unknown> | undefined;
  if (!rect) return undefined;
  const toFrac = (v: unknown) => {
    const n = Number(v);
    if (!Number.isFinite(n) || n <= 0) return 0;
    return Math.min(0.9, n / 100000);
  };
  const left = toFrac(rect['@_l']);
  const top = toFrac(rect['@_t']);
  const right = toFrac(rect['@_r']);
  const bottom = toFrac(rect['@_b']);
  if (left === 0 && top === 0 && right === 0 && bottom === 0) return undefined;
  if (left + right >= 0.95 || top + bottom >= 0.95) return undefined;
  return { left, top, right, bottom };
}

interface CandidateBlip {
  id: string;
  name: string;
  embedId: string;
  crop?: ExtractedShapeImage['crop'];
}

function getPptChildrenByLocalName(
  obj: Record<string, unknown> | undefined,
  localName: string,
): Record<string, unknown>[] {
  if (!obj) return [];
  const out: Record<string, unknown>[] = [];
  const suffix = `:${localName}`;
  for (const [k, v] of Object.entries(obj)) {
    if (k.startsWith('@_')) continue;
    if (k === localName || k.endsWith(suffix)) {
      for (const item of asArray(v as Record<string, unknown> | Record<string, unknown>[] | undefined)) {
        if (item && typeof item === 'object') out.push(item);
      }
    }
  }
  return out;
}

function getPptChildByLocalName(
  obj: Record<string, unknown> | undefined,
  localName: string,
): Record<string, unknown> | undefined {
  return getPptChildrenByLocalName(obj, localName)[0];
}

function collectShapeBlips(container: Record<string, unknown> | undefined, out: CandidateBlip[]): void {
  if (!container) return;

  const inspectNode = (node: Record<string, unknown>, nvLocal: string) => {
    const nv = getPptChildByLocalName(node, nvLocal);
    const cNvPr = getPptChildByLocalName(nv, 'cNvPr');
    const id = cNvPr?.['@_id'] !== undefined ? String(cNvPr['@_id']) : '';
    const name = typeof cNvPr?.['@_name'] === 'string' ? cNvPr['@_name'] : '';

    const spPr = getPptChildByLocalName(node, 'spPr');
    const blipFill = getPptChildByLocalName(node, 'blipFill') || getPptChildByLocalName(spPr, 'blipFill');
    const blip = getPptChildByLocalName(blipFill, 'blip');
    let embedId = typeof blip?.['@_r:embed'] === 'string' ? blip['@_r:embed'] : '';
    if (!embedId && blip) {
      for (const [k, v] of Object.entries(blip)) {
        if (k.startsWith('@_') && k.endsWith(':embed') && typeof v === 'string' && v) {
          embedId = v;
          break;
        }
      }
    }

    if (embedId) {
      out.push({
        id,
        name,
        embedId,
        crop: parseSrcRectCrop(blipFill),
      });
    }
  };

  for (const pic of getPptChildrenByLocalName(container, 'pic')) {
    inspectNode(pic, 'nvPicPr');
  }
  for (const sp of getPptChildrenByLocalName(container, 'sp')) {
    inspectNode(sp, 'nvSpPr');
  }
  for (const cxn of getPptChildrenByLocalName(container, 'cxnSp')) {
    inspectNode(cxn, 'nvCxnSpPr');
  }
  for (const grp of getPptChildrenByLocalName(container, 'grpSp')) {
    collectShapeBlips(grp, out);
  }
  for (const alt of getPptChildrenByLocalName(container, 'AlternateContent')) {
    const before = out.length;
    for (const choice of getPptChildrenByLocalName(alt, 'Choice')) {
      collectShapeBlips(choice, out);
    }
    if (out.length === before) {
      for (const fallback of getPptChildrenByLocalName(alt, 'Fallback')) {
        collectShapeBlips(fallback, out);
      }
    }
  }
}

/**
 * Fallback extractor for older PowerPoint versions without PowerPointApi 1.8/1.10
 * getImageAsBase64 support: locates the embedded <a:blip> media binary for a shape
 * on a 1-based slideIndex directly from a Base64-encoded .pptx package.
 */
export async function extractShapeImageFromPptx(
  base64Pptx: string,
  req: { slideIndex: number; shapeId?: string; shapeName?: string },
): Promise<ExtractedShapeImage | null> {
  const slideIdx = Math.floor(req.slideIndex);
  if (!Number.isFinite(slideIdx) || slideIdx < 1) return null;

  const buf = Buffer.from(base64Pptx, 'base64');
  const zip = await JSZip.loadAsync(buf);
  const parser = new XMLParser({
    ignoreAttributes: false,
    attributeNamePrefix: '@_',
  });

  // Resolve real slide XML path using presentation.xml + presentation.xml.rels
  let slidePath: string | null = `ppt/slides/slide${slideIdx}.xml`;
  const presFile = zip.file('ppt/presentation.xml');
  const presRelsFile = zip.file('ppt/_rels/presentation.xml.rels');
  if (presFile && presRelsFile) {
    const presDoc = parser.parse(await presFile.async('string')) as Record<string, unknown>;
    const pres = getPptChildByLocalName(presDoc, 'presentation');
    const sldIdLst = getPptChildByLocalName(pres, 'sldIdLst');
    const sldIds = getPptChildrenByLocalName(sldIdLst, 'sldId');
    if (sldIds.length > 0) {
      // Never fall back to an orphaned ppt/slides/slideN.xml when presentation.xml defines slide order
      if (slideIdx > sldIds.length) {
        return null;
      }
      const targetSld = sldIds[slideIdx - 1];
      let rId = typeof targetSld?.['@_r:id'] === 'string' ? targetSld['@_r:id'] : '';
      if (!rId && targetSld) {
        for (const [k, v] of Object.entries(targetSld)) {
          if (k.startsWith('@_') && k.endsWith(':id') && typeof v === 'string' && v) {
            rId = v;
            break;
          }
        }
      }
      if (!rId) return null;
      const presRels = parseRelationshipsMap(parser, await presRelsFile.async('string'));
      const rawTarget = presRels.get(rId);
      if (!rawTarget) return null;
      slidePath = resolveZipRelativePath('ppt', rawTarget);
    }
  }

  if (!slidePath) return null;
  const slideFile = zip.file(slidePath);
  if (!slideFile) return null;
  const lastSlash = slidePath.lastIndexOf('/');
  const slideDir = lastSlash >= 0 ? slidePath.slice(0, lastSlash) : '';
  const slideFileName = lastSlash >= 0 ? slidePath.slice(lastSlash + 1) : slidePath;
  const relsPath = slideDir ? `${slideDir}/_rels/${slideFileName}.rels` : `_rels/${slideFileName}.rels`;
  const slideRelsFile = zip.file(relsPath);
  if (!slideRelsFile) return null;

  const slideRels = parseRelationshipsMap(parser, await slideRelsFile.async('string'));
  const slideDoc = parser.parse(await slideFile.async('string')) as Record<string, unknown>;
  const sld = slideDoc['p:sld'] as Record<string, unknown> | undefined;
  const cSld = sld?.['p:cSld'] as Record<string, unknown> | undefined;
  const spTree = cSld?.['p:spTree'] as Record<string, unknown> | undefined;

  const candidates: CandidateBlip[] = [];
  collectShapeBlips(spTree, candidates);
  if (candidates.length === 0) return null;

  const wantId = req.shapeId ? String(req.shapeId).trim() : '';
  const wantName = req.shapeName ? String(req.shapeName).trim() : '';

  let matched: CandidateBlip | undefined;
  let matchedBy: 'id' | 'name' | undefined;

  if (wantId) {
    // Explicit shapeId must never silently degrade to name-based lookup when the ID is stale or missing
    matched = candidates.find((c) => c.id === wantId);
    if (!matched) return null;
    matchedBy = 'id';
  } else if (wantName) {
    const byName = candidates.filter((c) => c.name.trim() === wantName);
    if (byName.length === 0) return null;
    if (byName.length > 1) {
      throw new Error(
        `第 ${slideIdx} 页存在 ${byName.length} 个同名图片形状「${wantName}」（shapeId: ${byName.map((b) => b.id).join(', ')}），请指定精确 shapeId 以免取错对象`,
      );
    }
    matched = byName[0];
    matchedBy = 'name';
  } else {
    return null;
  }

  if (!matched) return null;

  const rawMediaTarget = slideRels.get(matched.embedId);
  if (!rawMediaTarget) return null;
  const mediaPath = resolveZipRelativePath(slideDir, rawMediaTarget);
  const mediaFile = zip.file(mediaPath);
  if (!mediaFile) return null;

  const mediaBytes = await mediaFile.async('base64');
  const mimeType = mimeFromMediaExt(mediaPath);
  const mediaBaseName = mediaPath.split('/').pop() || 'shape.png';
  return {
    mimeType,
    dataBase64: mediaBytes,
    fileName: mediaBaseName,
    shapeId: matched.id || undefined,
    shapeName: matched.name || undefined,
    matchedBy,
    crop: matched.crop,
  };
}
