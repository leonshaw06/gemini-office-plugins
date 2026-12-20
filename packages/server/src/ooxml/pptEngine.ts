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

function renderSlide(pptx: PptxGenJS, spec: PptSlideSpec, theme: PptThemeInfo) {
  const slide = pptx.addSlide();
  const W = theme.slideWidthInches;
  const H = theme.slideHeightInches;
  const padX = W * 0.055;
  const contentW = W - padX * 2;
  const accents = [
    theme.colors.accent1,
    theme.colors.accent2,
    theme.colors.accent3,
    theme.colors.accent4,
    theme.colors.accent5,
    theme.colors.accent6,
  ];

  slide.background = { color: theme.colors.lt1 };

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
    slide.addText(spec.title, {
      x: padX + 0.3,
      y: H * 0.3,
      w: contentW - 0.5,
      h: 1.4,
      fontFace: theme.fonts.major,
      fontSize: 34,
      bold: true,
      color: theme.colors.dk1,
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
        color: theme.colors.dk2,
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
    const cleanMime = spec.image.mimeType.startsWith('image/')
      ? spec.image.mimeType
      : 'image/png';
    const rawBase64 = spec.image.dataBase64.replace(/^data:[^;]+;base64,/, '');
    slide.addImage({
      data: `${cleanMime};base64,${rawBase64}`,
      x: imgX,
      y: imgY,
      w: imgW,
      h: imgH,
      sizing: { type: 'contain', w: imgW, h: imgH },
    });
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

  slide.addText(spec.title, {
    x: padX,
    y: 0.32,
    w: contentW,
    h: 0.65,
    fontFace: theme.fonts.major,
    fontSize: 22,
    bold: true,
    color: theme.colors.dk1,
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
      color: theme.colors.dk2,
    });
    bodyY = 1.42;
  }

  const bodyH = H - bodyY - 0.55;

  if (layout === 'image' && spec.image) {
    const imgX = spec.image.x ?? padX;
    const imgY = spec.image.y ?? bodyY;
    const imgW = spec.image.w ?? contentW;
    const imgH = spec.image.h ?? bodyH;
    const cleanMime = spec.image.mimeType.startsWith('image/')
      ? spec.image.mimeType
      : 'image/png';
    const rawBase64 = spec.image.dataBase64.replace(/^data:[^;]+;base64,/, '');
    slide.addImage({
      data: `${cleanMime};base64,${rawBase64}`,
      x: imgX,
      y: imgY,
      w: imgW,
      h: imgH,
      sizing: { type: 'contain', w: imgW, h: imgH },
    });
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
      fill: { color: theme.colors.lt2 },
      line: { color: 'E2E8F0', pt: 0.75 },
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
      color: theme.colors.accent1,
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
        color: theme.colors.dk1,
        valign: 'top',
      },
    );
  } else if (layout === 'table' && spec.table) {
    const rows: PptxGenJS.TableRow[] = [
      spec.table.headers.map((h) => ({
        text: h,
        options: {
          bold: true,
          color: theme.colors.lt1,
          fill: { color: theme.colors.accent1 },
          fontFace: theme.fonts.major,
          fontSize: 11.5,
          align: 'left' as const,
          valign: 'middle' as const,
        },
      })),
      ...spec.table.rows.map((r, rIdx) =>
        r.map((cell) => ({
          text: String(cell),
          options: {
            color: theme.colors.dk1,
            fill: { color: rIdx % 2 === 1 ? theme.colors.lt2 : theme.colors.lt1 },
            fontFace: theme.fonts.minor,
            fontSize: 11,
            valign: 'middle' as const,
          },
        })),
      ),
    ];

    slide.addTable(rows, {
      x: spec.table.x ?? padX,
      y: spec.table.y ?? bodyY,
      w: spec.table.w ?? contentW,
      h: spec.table.h ?? Math.min(bodyH, 0.45 * rows.length + 0.2),
      border: { type: 'solid', pt: 0.5, color: 'CBD5E1' },
      margin: [0.06, 0.1, 0.06, 0.1],
    });
  } else if (layout === 'cards' && spec.cards && spec.cards.length > 0) {
    const cards = spec.cards.slice(0, 4);
    const gap = 0.25;
    const cardW = (contentW - gap * (cards.length - 1)) / cards.length;
    const cardH = Math.min(bodyH, 4.4);

    cards.forEach((card, i) => {
      const cx = padX + i * (cardW + gap);
      const accentColor = accents[(card.accentIndex ?? i) % accents.length] || theme.colors.accent1;

      slide.addShape(pptx.ShapeType.roundRect, {
        x: cx,
        y: bodyY + 0.15,
        w: cardW,
        h: cardH,
        rectRadius: 0.1,
        fill: { color: theme.colors.lt2 },
        line: { color: 'E2E8F0', pt: 0.75 },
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
          color: accentColor,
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
        color: theme.colors.dk1,
      });

      slide.addText(card.body, {
        x: cx + 0.2,
        y: innerY + 0.55,
        w: cardW - 0.4,
        h: cardH - (innerY - bodyY) - 0.7,
        fontFace: theme.fonts.minor,
        fontSize: 12,
        color: theme.colors.dk2,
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
        fill: { color: theme.colors.lt2 },
        line: { color: 'E2E8F0', pt: 0.75 },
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
          color: theme.colors.dk1,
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
        color: theme.colors.dk1,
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
