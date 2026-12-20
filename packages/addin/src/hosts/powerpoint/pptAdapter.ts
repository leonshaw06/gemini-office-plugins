import type {
  CitationTarget,
  PptSlideSpec,
  PptThemeInfo,
  ToolCallRequest,
  ToolCallResult,
  ToolDefinition,
} from '@gemini-office/shared';
import { buildPptSlidesApi, parsePptThemeApi } from '../../core/api';
import {
  getOfficeDocumentFileName,
  subscribeOfficeSelectionChanged,
  type HostAdapter,
  type HostContextSnapshot,
  type SelectionQuote,
  type UndoCapability,
} from '../../core/hostAdapter';

function supportsPptApi(version: string): boolean {
  try {
    return Boolean(Office?.context?.requirements?.isSetSupported('PowerPointApi', version));
  } catch {
    return false;
  }
}

function uint8ToBase64(bytes: Uint8Array): string {
  const chunkSize = 0x8000;
  const parts: string[] = [];
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const sub = bytes.subarray(i, i + chunkSize);
    parts.push(String.fromCharCode(...sub));
  }
  return btoa(parts.join(''));
}

/**
 * Reads the compressed .pptx bytes of the currently open PowerPoint file using
 * Office.context.document.getFileAsync so our Local Hub can parse theme1.xml / Slide Master.
 */
function readCurrentPptxBase64(): Promise<string> {
  return new Promise((resolve, reject) => {
    if (!Office?.context?.document?.getFileAsync) {
      reject(new Error('当前宿主不支持 getFileAsync 读取母版'));
      return;
    }

    Office.context.document.getFileAsync(
      Office.FileType.Compressed,
      { sliceSize: 4 * 1024 * 1024 },
      (asyncResult) => {
        if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
          reject(new Error(asyncResult.error?.message || '读取当前 PPTX 文件失败'));
          return;
        }

        const file = asyncResult.value;
        const sliceCount = file.sliceCount;
        const slices: Uint8Array[] = [];
        let received = 0;

        const readSlice = (index: number) => {
          file.getSliceAsync(index, (sliceResult) => {
            if (sliceResult.status !== Office.AsyncResultStatus.Succeeded) {
              file.closeAsync(() => {
                reject(new Error(sliceResult.error?.message || `读取 PPTX 分片 ${index} 失败`));
              });
              return;
            }
            const raw = sliceResult.value.data;
            const arr =
              raw instanceof Uint8Array
                ? raw
                : Array.isArray(raw)
                  ? new Uint8Array(raw)
                  : new Uint8Array(0);
            slices[index] = arr;
            received++;
            if (received === sliceCount) {
              file.closeAsync(() => {
                const totalLen = slices.reduce((sum, s) => sum + s.length, 0);
                const merged = new Uint8Array(totalLen);
                let offset = 0;
                for (const s of slices) {
                  merged.set(s, offset);
                  offset += s.length;
                }
                resolve(uint8ToBase64(merged));
              });
            } else {
              readSlice(index + 1);
            }
          });
        };

        if (sliceCount === 0) {
          file.closeAsync(() => resolve(''));
        } else {
          readSlice(0);
        }
      },
    );
  });
}

interface PptUndoSnapshot {
  slideId: string;
  shapeId: string;
  previousText: string;
  label: string;
}

const PPT_TOOLS: ToolDefinition[] = [
  {
    name: 'ppt_get_deck_overview',
    description:
      '获取当前 PowerPoint 演示文稿全套大纲（每页 1-based 页码、slideId、形状数、标题/文本摘要），并可提取当前 PPT 的母版主题色板（accent1~6）、字体方案与页面尺寸。',
    category: 'read',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        includeTheme: {
          type: 'boolean',
          description: '是否同时解析底层 OOXML 提取母版主题色板与字体（默认 true）',
        },
      },
    },
  },
  {
    name: 'ppt_read_slide',
    description:
      '详细读取指定页（1-based）的全部形状：shapeId、名称、类型、精确位置尺寸（left/top/width/height）及文本框内容。就地编辑页面前必须先调用此工具获取 shapeId。',
    category: 'read',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        slideIndex: {
          type: 'integer',
          description: '1-based 页码；省略则读取当前选中的幻灯片',
        },
      },
    },
  },
  {
    name: 'ppt_update_shape_text',
    description:
      '就地精确修改某页中指定 shapeId 的文字内容，不破坏当前页的母版、图形和整体排版。支持可选调整字号、加粗和字体颜色，并自动记录回滚快照。',
    category: 'write',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        slideIndex: { type: 'integer', description: '1-based 页码' },
        shapeId: { type: 'string', description: '从 ppt_read_slide 获取的形状 ID' },
        text: { type: 'string', description: '替换后的完整文本（多行用 \\n 分隔）' },
        fontSize: { type: 'number', description: '可选：字号（pt）' },
        bold: { type: 'boolean', description: '可选：是否加粗' },
        fontColor: { type: 'string', description: '可选：字体十六进制色如 "#1E293B"' },
      },
      required: ['slideIndex', 'shapeId', 'text'],
    },
  },
  {
    name: 'ppt_add_shape',
    description: '在指定幻灯片上添加一个原生可编辑文本框或几何图形（坐标单位为 pt，16:9 宽屏为 960×540 pt）。',
    category: 'write',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        slideIndex: { type: 'integer', description: '1-based 页码（省略为当前页）' },
        shapeKind: {
          type: 'string',
          enum: ['textBox', 'rectangle', 'roundRectangle', 'ellipse', 'rightArrow'],
          description: '形状类型（默认 textBox）',
        },
        text: { type: 'string', description: '形状内文字' },
        left: { type: 'number', description: '左边距 (pt)' },
        top: { type: 'number', description: '上边距 (pt)' },
        width: { type: 'number', description: '宽度 (pt)' },
        height: { type: 'number', description: '高度 (pt)' },
        fillColor: { type: 'string', description: '可选：背景填充色如 "#EFF6FF"' },
        fontColor: { type: 'string', description: '可选：字体色如 "#1E293B"' },
        fontSize: { type: 'number', description: '可选：字号 (pt)' },
        bold: { type: 'boolean' },
      },
      required: ['text', 'left', 'top', 'width', 'height'],
    },
  },
  {
    name: 'ppt_add_table',
    description: '在现有幻灯片上直接插入一张原生可编辑 PowerPoint 表格（需要 PowerPointApi 1.8+）。',
    category: 'write',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        slideIndex: { type: 'integer', description: '1-based 页码（省略为当前页）' },
        headers: { type: 'array', items: { type: 'string' }, description: '表头行' },
        rows: {
          type: 'array',
          items: { type: 'array', items: { type: 'string' } },
          description: '数据行二维数组',
        },
        left: { type: 'number', description: '左边距 (pt)，默认 50' },
        top: { type: 'number', description: '上边距 (pt)，默认 120' },
        width: { type: 'number', description: '宽度 (pt)，默认 860' },
        height: { type: 'number', description: '高度 (pt)，默认 320' },
      },
      required: ['headers', 'rows'],
    },
  },
  {
    name: 'ppt_delete_shape',
    description: '删除指定幻灯片上的某个多余或占位形状。',
    category: 'write',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        slideIndex: { type: 'integer', description: '1-based 页码' },
        shapeId: { type: 'string', description: '形状 ID' },
      },
      required: ['slideIndex', 'shapeId'],
    },
  },
  {
    name: 'ppt_generate_native_slides',
    description:
      '【高审美原生页合成引擎】自动继承当前演示文稿的母版配色、字体与页面尺寸，生成一页或多页包含原生可编辑图表（柱状/条形/折线/饼图/环形/面积）、KPI 指标卡片、原生表格、双栏对比与演讲备注的高质量幻灯片，并直接无缝插入当前 PPT！',
    category: 'write',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        afterSlideIndex: {
          type: 'integer',
          description: '可选：插入到第几页（1-based）之后；省略则追加到当前选定页之后或文末',
        },
        useDestinationTheme: {
          type: 'boolean',
          description: '是否应用目标母版主题映射（默认 false，直接按解析出的原母版精准配色生成）',
        },
        slides: {
          type: 'array',
          description: '要生成的幻灯片结构定义列表',
          items: {
            type: 'object',
            properties: {
              layout: {
                type: 'string',
                enum: [
                  'title',
                  'bullets',
                  'two-column',
                  'cards',
                  'chart',
                  'table',
                  'chart-with-insights',
                ],
                description: '页面版式类型',
              },
              title: { type: 'string', description: '结论先行主标题 (Action Title)' },
              subtitle: { type: 'string', description: '副标题或补充说明' },
              bullets: {
                type: 'array',
                items: { type: 'string' },
                description: '要点列表（左侧/主区域，或 chart-with-insights 右侧洞察）',
              },
              rightBullets: {
                type: 'array',
                items: { type: 'string' },
                description: 'two-column 版式右侧栏要点',
              },
              cards: {
                type: 'array',
                description: 'cards 版式 KPI/观点卡片（建议 2~4 张）',
                items: {
                  type: 'object',
                  properties: {
                    metric: { type: 'string', description: '大号核心指标数字，如 "+32%"、"¥2.1亿"' },
                    title: { type: 'string', description: '卡片小标题' },
                    body: { type: 'string', description: '简洁说明文字' },
                  },
                  required: ['title', 'body'],
                },
              },
              chart: {
                type: 'object',
                description: '原生可编辑图表数据（用于 chart 或 chart-with-insights 版式）',
                properties: {
                  type: {
                    type: 'string',
                    enum: ['column', 'bar', 'line', 'pie', 'doughnut', 'area'],
                  },
                  title: { type: 'string' },
                  categories: { type: 'array', items: { type: 'string' } },
                  series: {
                    type: 'array',
                    items: {
                      type: 'object',
                      properties: {
                        name: { type: 'string' },
                        values: { type: 'array', items: { type: 'number' } },
                      },
                      required: ['name', 'values'],
                    },
                  },
                },
                required: ['type', 'categories', 'series'],
              },
              table: {
                type: 'object',
                description: '原生表格数据（用于 table 版式）',
                properties: {
                  headers: { type: 'array', items: { type: 'string' } },
                  rows: {
                    type: 'array',
                    items: { type: 'array', items: { type: 'string' } },
                  },
                },
                required: ['headers', 'rows'],
              },
              notes: { type: 'string', description: '演讲者备注（Speaker Notes）' },
              footer: { type: 'string', description: '页脚来源说明' },
            },
            required: ['title'],
          },
        },
      },
      required: ['slides'],
    },
  },
  {
    name: 'ppt_delete_slide',
    description: '删除指定页码（1-based）的幻灯片。',
    category: 'write',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        slideIndex: { type: 'integer', description: '要删除的 1-based 页码' },
      },
      required: ['slideIndex'],
    },
  },
];

async function extractShapesSummary(
  context: PowerPoint.RequestContext,
  slide: PowerPoint.Slide,
): Promise<
  Array<{
    shapeId: string;
    name: string;
    type: string;
    left: number;
    top: number;
    width: number;
    height: number;
    text?: string;
  }>
> {
  const shapes = slide.shapes;
  shapes.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height');
  await context.sync();

  // First inspect textFrame.hasText safely
  for (const s of shapes.items) {
    try {
      s.textFrame.load('hasText');
    } catch {
      // shape has no textFrame
    }
  }
  await context.sync().catch(() => {});

  const textRanges: Array<{ idx: number; range: PowerPoint.TextRange }> = [];
  shapes.items.forEach((s, idx) => {
    try {
      if (s.textFrame && s.textFrame.hasText) {
        s.textFrame.textRange.load('text');
        textRanges.push({ idx, range: s.textFrame.textRange });
      }
    } catch {
      // ignore non-text shape
    }
  });
  if (textRanges.length > 0) {
    await context.sync().catch(() => {});
  }

  const textByIdx = new Map<number, string>();
  for (const tr of textRanges) {
    try {
      textByIdx.set(tr.idx, tr.range.text);
    } catch {
      // ignore
    }
  }

  return shapes.items.map((s, idx) => ({
    shapeId: s.id,
    name: s.name,
    type: String(s.type),
    left: Math.round(s.left),
    top: Math.round(s.top),
    width: Math.round(s.width),
    height: Math.round(s.height),
    text: textByIdx.get(idx),
  }));
}

export class PowerPointHostAdapter implements HostAdapter {
  readonly host = 'powerpoint' as const;
  readonly displayName = 'PowerPoint';

  private cachedTheme: PptThemeInfo | null = null;
  private undoStack: PptUndoSnapshot[] = [];

  async detectCapabilities(): Promise<string[]> {
    const caps: string[] = ['PowerPointApi 1.1'];
    for (const v of ['1.2', '1.3', '1.4', '1.5', '1.6', '1.7', '1.8']) {
      if (supportsPptApi(v)) caps.push(`PowerPointApi ${v}`);
    }
    return caps;
  }

  getUndoState(): UndoCapability {
    const top = this.undoStack[this.undoStack.length - 1];
    return top ? { canUndo: true, label: `回退 ${top.label}` } : { canUndo: false };
  }

  async undoLastMutation(): Promise<{ ok: boolean; message: string }> {
    const snap = this.undoStack.pop();
    if (!snap) return { ok: false, message: '暂无可回退的 PPT 文本修改' };
    try {
      await PowerPoint.run(async (context) => {
        const slide = context.presentation.slides.getItem(snap.slideId);
        const shape = slide.shapes.getItem(snap.shapeId);
        shape.textFrame.textRange.text = snap.previousText;
        await context.sync();
      });
      return { ok: true, message: `已回退 ${snap.label}` };
    } catch (err) {
      return {
        ok: false,
        message: `回退失败：${err instanceof Error ? err.message : String(err)}`,
      };
    }
  }

  private async resolveTheme(forceRefresh = false): Promise<PptThemeInfo | null> {
    if (this.cachedTheme && !forceRefresh) return this.cachedTheme;
    try {
      const base64 = await readCurrentPptxBase64();
      if (!base64) return null;
      const theme = await parsePptThemeApi(base64);
      this.cachedTheme = theme;
      return theme;
    } catch {
      return this.cachedTheme;
    }
  }

  async getLiveSelection(): Promise<SelectionQuote | null> {
    const fileName = getOfficeDocumentFileName();
    if (supportsPptApi('1.5')) {
      try {
        const fromPpt = await PowerPoint.run(async (context) => {
          const slides = context.presentation.slides;
          slides.load('items/id');
          const selectedSlides = context.presentation.getSelectedSlides();
          selectedSlides.load('items/id');
          const textRange = context.presentation.getSelectedTextRangeOrNullObject();
          textRange.load('isNullObject,text');
          const selectedShapes = context.presentation.getSelectedShapes();
          selectedShapes.load('items/id,items/name');
          await context.sync();

          const selectedSlideId = selectedSlides.items[0]?.id;
          const slideIdxZero = selectedSlideId
            ? slides.items.findIndex((s) => s.id === selectedSlideId)
            : -1;
          const slideNum = slideIdxZero >= 0 ? slideIdxZero + 1 : null;
          const firstShape = selectedShapes.items[0];
          const shapeLocationPart =
            selectedShapes.items.length === 1
              ? firstShape?.name || ''
              : selectedShapes.items.length > 1
                ? `${selectedShapes.items.length} 个形状`
                : '';

          const buildLocation = (fallbackLabel: string): { source: string; label: string } => {
            const source =
              slideNum !== null
                ? firstShape?.id
                  ? `ppt:slide:${slideNum}:${firstShape.id}`
                  : `ppt:slide:${slideNum}`
                : 'PowerPoint 选区';
            const parts: string[] = [];
            if (slideNum !== null) parts.push(`第 ${slideNum} 页`);
            if (shapeLocationPart) parts.push(shapeLocationPart);
            if (parts.length === 0) parts.push(fallbackLabel);
            if (fileName) parts.push(fileName);
            return { source, label: parts.join(' · ') };
          };

          if (!textRange.isNullObject) {
            const text = textRange.text.replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
            if (text) {
              const loc = buildLocation(`PPT 选中文本 · ${text.length} 字`);
              return {
                source: loc.source,
                label: loc.label,
                text,
              };
            }
          }

          if (selectedShapes.items.length > 0) {
            for (const sh of selectedShapes.items) {
              try {
                sh.textFrame.load('hasText');
              } catch {
                // non-text shape
              }
            }
            await context.sync().catch(() => {});

            const ranges: PowerPoint.TextRange[] = [];
            for (const sh of selectedShapes.items) {
              try {
                if (sh.textFrame && sh.textFrame.hasText) {
                  sh.textFrame.textRange.load('text');
                  ranges.push(sh.textFrame.textRange);
                }
              } catch {
                // ignore
              }
            }
            if (ranges.length > 0) {
              await context.sync().catch(() => {});
              const parts = ranges
                .map((r) => r.text.replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim())
                .filter(Boolean);
              const joined = parts.join('\n\n');
              if (joined) {
                const loc = buildLocation(
                  parts.length === 1
                    ? `PPT 选中形状 · ${joined.length} 字`
                    : `PPT 选中 ${parts.length} 个形状 · ${joined.length} 字`,
                );
                return {
                  source: loc.source,
                  label: loc.label,
                  text: joined,
                };
              }
            }
          }

          return null;
        });

        if (fromPpt) return fromPpt;
      } catch {
        // fall through to Common API fallback
      }
    }

    if (typeof Office !== 'undefined' && Office?.context?.document?.getSelectedDataAsync) {
      return new Promise((resolve) => {
        Office.context.document.getSelectedDataAsync(Office.CoercionType.Text, (res) => {
          if (res.status === Office.AsyncResultStatus.Succeeded) {
            const text = String(res.value || '')
              .replace(/\r\n/g, '\n')
              .replace(/\r/g, '\n')
              .trim();
            if (text) {
              const labelParts = [`PPT 选区 · ${text.length} 字`];
              if (fileName) labelParts.push(fileName);
              resolve({
                source: 'PowerPoint 选区',
                label: labelParts.join(' · '),
                text,
              });
              return;
            }
          }
          resolve(null);
        });
      });
    }

    return null;
  }

  subscribeSelectionChanged(onChange: () => void): () => void {
    return subscribeOfficeSelectionChanged(onChange);
  }

  async getContextSnapshot(): Promise<HostContextSnapshot> {
    return PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      slides.load('items/id');
      const selected = supportsPptApi('1.5') ? context.presentation.getSelectedSlides() : null;
      if (selected) selected.load('items/id');
      await context.sync();

      const totalSlides = slides.items.length;
      const selectedId = selected?.items?.[0]?.id;
      const activeIdx = selectedId
        ? slides.items.findIndex((s) => s.id === selectedId)
        : totalSlides > 0
          ? 0
          : -1;

      let activeText = '';
      if (activeIdx >= 0 && slides.items[activeIdx]) {
        const shapes = await extractShapesSummary(context, slides.items[activeIdx]!);
        activeText = shapes
          .filter((s) => s.text && s.text.trim())
          .map((s) => `[${s.name}] ${s.text!.trim()}`)
          .join('\n');
      }

      const badge =
        activeIdx >= 0
          ? `第 ${activeIdx + 1} / ${totalSlides} 页`
          : `共 ${totalSlides} 页（空演示文稿）`;

      const promptLines = [
        `- 演示文稿共 ${totalSlides} 页，当前选中第 ${activeIdx >= 0 ? activeIdx + 1 : 0} 页`,
        activeText
          ? `- 当前页文本内容预览：\n${activeText.slice(0, 2000)}`
          : '- 当前页暂无文本内容。',
      ];

      return {
        badge,
        promptContext: promptLines.join('\n'),
        selectionText: activeText
          ? `来源: PowerPoint 第 ${activeIdx + 1} 页\n\n${activeText}`
          : undefined,
      };
    });
  }

  getSystemPromptAddon(): string {
    return [
      '你是 PowerPoint 专业汇报与视觉演示设计师（对标 Claude for PowerPoint 体验）：',
      '1. **就地微调优先**：如果用户只是修改现有页面的文案或排版，先调 `ppt_read_slide` 获取 `shapeId`，再用 `ppt_update_shape_text` 精准就地改写，不破坏原有母版。',
      '2. **新建汇报页/图表页用原生合成引擎**：需要新增含图表、KPI 指标卡片、表格、双栏对比的高审美幻灯片时，直接调用 `ppt_generate_native_slides`——它会自动解析当前 PPT 的母版主题色板、字体与尺寸，生成 100% 原生可编辑的 PowerPoint 对象与图表！',
      '3. **表达原则**：标题坚持「结论先行（Action Title）」，每页要点控制在 3~5 条且凝练易读，避免文字堆砌。',
      '4. **可点击页码引用**：提及特定幻灯片时请使用 `[[ppt:slide:3|第3页]]` 格式（页码从 1 开始）。',
    ].join('\n');
  }

  getTools(): ToolDefinition[] {
    return PPT_TOOLS;
  }

  describeActionPreview(call: ToolCallRequest): string {
    const a = call.args;
    switch (call.name) {
      case 'ppt_get_deck_overview':
        return '读取整套 PPT 大纲与母版主题色板';
      case 'ppt_read_slide':
        return a.slideIndex ? `读取第 ${String(a.slideIndex)} 页所有形状与文字` : '读取当前页形状与文字';
      case 'ppt_update_shape_text':
        return `就地更新第 ${String(a.slideIndex)} 页文本框 (${String(a.shapeId || '')})`;
      case 'ppt_add_shape':
        return `在第 ${String(a.slideIndex || '当前')} 页添加原生形状 (${String(a.shapeKind || 'textBox')})`;
      case 'ppt_add_table':
        return `在第 ${String(a.slideIndex || '当前')} 页插入原生表格`;
      case 'ppt_delete_shape':
        return `删除第 ${String(a.slideIndex)} 页形状 (${String(a.shapeId || '')})`;
      case 'ppt_generate_native_slides': {
        const count = Array.isArray(a.slides) ? a.slides.length : 0;
        return `按母版配色生成并插入 ${count} 页原生幻灯片`;
      }
      case 'ppt_delete_slide':
        return `删除第 ${String(a.slideIndex)} 页幻灯片`;
      default:
        return call.name;
    }
  }

  async executeTool(call: ToolCallRequest): Promise<ToolCallResult> {
    try {
      switch (call.name) {
        case 'ppt_get_deck_overview':
          return await this.execGetDeckOverview(call);
        case 'ppt_read_slide':
          return await this.execReadSlide(call);
        case 'ppt_update_shape_text':
          return await this.execUpdateShapeText(call);
        case 'ppt_add_shape':
          return await this.execAddShape(call);
        case 'ppt_add_table':
          return await this.execAddTable(call);
        case 'ppt_delete_shape':
          return await this.execDeleteShape(call);
        case 'ppt_generate_native_slides':
          return await this.execGenerateNativeSlides(call);
        case 'ppt_delete_slide':
          return await this.execDeleteSlide(call);
        default:
          return {
            callId: call.id,
            name: call.name,
            ok: false,
            error: `未知 PowerPoint 工具: ${call.name}`,
          };
      }
    } catch (err) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: err instanceof Error ? err.message : String(err),
      };
    }
  }

  async navigateToCitation(target: CitationTarget): Promise<void> {
    if (target.host !== 'powerpoint') return;
    if (!supportsPptApi('1.5')) {
      throw new Error('当前 PowerPoint 版本不支持 setSelectedSlides 跳转');
    }
    await PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      slides.load('items/id');
      await context.sync();
      const slide = slides.items[target.slideIndex - 1];
      if (!slide) {
        throw new Error(`未找到第 ${target.slideIndex} 页（共 ${slides.items.length} 页）`);
      }
      context.presentation.setSelectedSlides([slide.id]);
      await context.sync();
    });
  }

  private async resolveTargetSlide(
    context: PowerPoint.RequestContext,
    slideIndex?: number,
  ): Promise<{ slide: PowerPoint.Slide; slideIndex: number; slideId: string }> {
    const slides = context.presentation.slides;
    slides.load('items/id');
    const selected = supportsPptApi('1.5') ? context.presentation.getSelectedSlides() : null;
    if (selected) selected.load('items/id');
    await context.sync();

    if (slides.items.length === 0) {
      throw new Error('当前演示文稿没有任何幻灯片');
    }

    if (slideIndex !== undefined && Number.isFinite(slideIndex)) {
      const target = slides.items[slideIndex - 1];
      if (!target) {
        throw new Error(`页码 ${slideIndex} 超出范围（共 ${slides.items.length} 页）`);
      }
      return { slide: target, slideIndex, slideId: target.id };
    }

    const selId = selected?.items?.[0]?.id;
    const foundIdx = selId ? slides.items.findIndex((s) => s.id === selId) : 0;
    const safeIdx = foundIdx >= 0 ? foundIdx : 0;
    const target = slides.items[safeIdx]!;
    return { slide: target, slideIndex: safeIdx + 1, slideId: target.id };
  }

  private async execGetDeckOverview(call: ToolCallRequest): Promise<ToolCallResult> {
    const includeTheme = call.args.includeTheme !== false;

    const deck = await PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      slides.load('items/id');
      await context.sync();

      const summaries: Array<{
        slideIndex: number;
        slideId: string;
        shapeCount: number;
        titlePreview: string;
        textPreview: string;
      }> = [];

      const maxSlides = Math.min(slides.items.length, 40);
      for (let i = 0; i < maxSlides; i++) {
        const s = slides.items[i]!;
        const shapes = await extractShapesSummary(context, s);
        const texts = shapes
          .map((sh) => sh.text?.trim() || '')
          .filter((t) => t.length > 0);
        summaries.push({
          slideIndex: i + 1,
          slideId: s.id,
          shapeCount: shapes.length,
          titlePreview: (texts[0] || '').slice(0, 80),
          textPreview: texts.join(' | ').slice(0, 220),
        });
      }

      return {
        totalSlides: slides.items.length,
        slides: summaries,
      };
    });

    const theme = includeTheme ? await this.resolveTheme(true) : null;

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `共 ${deck.totalSlides} 页${theme ? ` · 主题色 #${theme.colors.accent1}` : ''}`,
      output: {
        ...deck,
        theme,
      },
    };
  }

  private async execReadSlide(call: ToolCallRequest): Promise<ToolCallResult> {
    const reqIdx = call.args.slideIndex !== undefined ? Number(call.args.slideIndex) : undefined;

    const data = await PowerPoint.run(async (context) => {
      const { slide, slideIndex, slideId } = await this.resolveTargetSlide(context, reqIdx);
      const shapes = await extractShapesSummary(context, slide);
      return { slideIndex, slideId, shapeCount: shapes.length, shapes };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `第 ${data.slideIndex} 页 · ${data.shapeCount} 个形状`,
      output: data,
    };
  }

  private async execUpdateShapeText(call: ToolCallRequest): Promise<ToolCallResult> {
    const slideIndex = Number(call.args.slideIndex);
    const shapeId = String(call.args.shapeId || '').trim();
    const text = String(call.args.text ?? '');
    if (!shapeId) {
      return { callId: call.id, name: call.name, ok: false, error: 'shapeId 不能为空' };
    }

    const out = await PowerPoint.run(async (context) => {
      const { slide, slideIndex: resolvedIdx, slideId } = await this.resolveTargetSlide(
        context,
        Number.isFinite(slideIndex) ? slideIndex : undefined,
      );
      const shape = slide.shapes.getItem(shapeId);
      shape.load('name');
      shape.textFrame.textRange.load('text');
      await context.sync();

      // Save undo snapshot
      this.undoStack.push({
        slideId,
        shapeId,
        previousText: shape.textFrame.textRange.text,
        label: `第 ${resolvedIdx} 页「${shape.name}」`,
      });
      if (this.undoStack.length > 20) this.undoStack.shift();

      shape.textFrame.textRange.text = text;
      if (typeof call.args.fontSize === 'number') {
        shape.textFrame.textRange.font.size = call.args.fontSize;
      }
      if (typeof call.args.bold === 'boolean') {
        shape.textFrame.textRange.font.bold = call.args.bold;
      }
      if (typeof call.args.fontColor === 'string') {
        shape.textFrame.textRange.font.color = call.args.fontColor;
      }
      await context.sync();
      return { slideIndex: resolvedIdx, shapeId, shapeName: shape.name };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已更新第 ${out.slideIndex} 页「${out.shapeName}」`,
      output: out,
    };
  }

  private async execAddShape(call: ToolCallRequest): Promise<ToolCallResult> {
    const reqIdx = call.args.slideIndex !== undefined ? Number(call.args.slideIndex) : undefined;
    const shapeKind = String(call.args.shapeKind || 'textBox');
    const text = String(call.args.text ?? '');
    const opts: PowerPoint.ShapeAddOptions = {
      left: Number(call.args.left ?? 60),
      top: Number(call.args.top ?? 120),
      width: Number(call.args.width ?? 360),
      height: Number(call.args.height ?? 100),
    };

    const out = await PowerPoint.run(async (context) => {
      const { slide, slideIndex } = await this.resolveTargetSlide(context, reqIdx);
      let shape: PowerPoint.Shape;

      if (shapeKind === 'textBox') {
        shape = slide.shapes.addTextBox(text, opts);
      } else {
        const geoMap: Record<string, PowerPoint.GeometricShapeType> = {
          rectangle: PowerPoint.GeometricShapeType.rectangle,
          roundRectangle: PowerPoint.GeometricShapeType.roundRectangle,
          ellipse: PowerPoint.GeometricShapeType.ellipse,
          rightArrow: PowerPoint.GeometricShapeType.rightArrow,
        };
        shape = slide.shapes.addGeometricShape(
          geoMap[shapeKind] || PowerPoint.GeometricShapeType.roundRectangle,
          opts,
        );
        if (text) shape.textFrame.textRange.text = text;
      }

      if (typeof call.args.fillColor === 'string') {
        shape.fill.setSolidColor(call.args.fillColor);
      }
      if (typeof call.args.fontColor === 'string') {
        shape.textFrame.textRange.font.color = call.args.fontColor;
      }
      if (typeof call.args.fontSize === 'number') {
        shape.textFrame.textRange.font.size = call.args.fontSize;
      }
      if (typeof call.args.bold === 'boolean') {
        shape.textFrame.textRange.font.bold = call.args.bold;
      }

      shape.load('id,name');
      await context.sync();
      return { slideIndex, shapeId: shape.id, name: shape.name };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已在第 ${out.slideIndex} 页添加「${out.name}」`,
      output: out,
    };
  }

  private async execAddTable(call: ToolCallRequest): Promise<ToolCallResult> {
    if (!supportsPptApi('1.8')) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error:
          '当前 PowerPoint 版本不支持 PowerPointApi 1.8 addTable，请改用 ppt_generate_native_slides (layout: "table") 生成原生表格页。',
      };
    }

    const reqIdx = call.args.slideIndex !== undefined ? Number(call.args.slideIndex) : undefined;
    const headers = Array.isArray(call.args.headers) ? call.args.headers.map(String) : [];
    const rows = Array.isArray(call.args.rows)
      ? call.args.rows.map((r) => (Array.isArray(r) ? r.map(String) : [String(r)]))
      : [];
    if (headers.length === 0) {
      return { callId: call.id, name: call.name, ok: false, error: 'headers 不能为空' };
    }

    const colCount = headers.length;
    const values = [
      headers,
      ...rows.map((r) => {
        const padded = [...r];
        while (padded.length < colCount) padded.push('');
        return padded.slice(0, colCount);
      }),
    ];

    const out = await PowerPoint.run(async (context) => {
      const { slide, slideIndex } = await this.resolveTargetSlide(context, reqIdx);
      const shape = slide.shapes.addTable(values.length, colCount, {
        values,
        left: Number(call.args.left ?? 50),
        top: Number(call.args.top ?? 120),
        width: Number(call.args.width ?? 860),
        height: Number(call.args.height ?? 300),
      });
      shape.load('id,name');
      await context.sync();
      return { slideIndex, shapeId: shape.id, rows: values.length, cols: colCount };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已在第 ${out.slideIndex} 页插入 ${out.rows}×${out.cols} 原生表格`,
      output: out,
    };
  }

  private async execDeleteShape(call: ToolCallRequest): Promise<ToolCallResult> {
    const slideIndex = Number(call.args.slideIndex);
    const shapeId = String(call.args.shapeId || '').trim();
    if (!shapeId) {
      return { callId: call.id, name: call.name, ok: false, error: 'shapeId 不能为空' };
    }

    await PowerPoint.run(async (context) => {
      const { slide } = await this.resolveTargetSlide(
        context,
        Number.isFinite(slideIndex) ? slideIndex : undefined,
      );
      const shape = slide.shapes.getItem(shapeId);
      shape.delete();
      await context.sync();
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已删除形状 ${shapeId}`,
      output: { slideIndex, shapeId },
    };
  }

  private async execGenerateNativeSlides(call: ToolCallRequest): Promise<ToolCallResult> {
    const slides = Array.isArray(call.args.slides) ? (call.args.slides as PptSlideSpec[]) : [];
    if (slides.length === 0) {
      return { callId: call.id, name: call.name, ok: false, error: 'slides 数组不能为空' };
    }

    // 1. Extract active presentation theme so generated slides match corporate colors & aspect ratio
    const theme = await this.resolveTheme(false);

    // 2. Build native editable .pptx Base64 via Local Hub PptxGenJS engine
    const built = await buildPptSlidesApi({
      theme: theme || undefined,
      slides,
    });

    // 3. Inject slides seamlessly into active PowerPoint presentation
    const afterSlideIndex =
      call.args.afterSlideIndex !== undefined ? Number(call.args.afterSlideIndex) : undefined;
    const useDestinationTheme = Boolean(call.args.useDestinationTheme);

    const inserted = await PowerPoint.run(async (context) => {
      const existingSlides = context.presentation.slides;
      existingSlides.load('items/id');
      await context.sync();

      let targetSlideId: string | undefined;
      if (afterSlideIndex !== undefined && existingSlides.items[afterSlideIndex - 1]) {
        targetSlideId = existingSlides.items[afterSlideIndex - 1]!.id;
      } else if (existingSlides.items.length > 0) {
        targetSlideId = existingSlides.items[existingSlides.items.length - 1]!.id;
      }

      const options: PowerPoint.InsertSlideOptions = {
        formatting: useDestinationTheme
          ? PowerPoint.InsertSlideFormatting.useDestinationTheme
          : PowerPoint.InsertSlideFormatting.keepSourceFormatting,
      };
      if (targetSlideId) {
        options.targetSlideId = targetSlideId;
      }

      context.presentation.insertSlidesFromBase64(built.base64, options);
      await context.sync();

      existingSlides.load('items/id');
      await context.sync();
      return {
        insertedCount: built.slideCount,
        newTotalSlides: existingSlides.items.length,
        themeMatched: Boolean(theme),
      };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已生成并插入 ${inserted.insertedCount} 页原生幻灯片（当前共 ${inserted.newTotalSlides} 页）`,
      output: inserted,
    };
  }

  private async execDeleteSlide(call: ToolCallRequest): Promise<ToolCallResult> {
    const slideIndex = Number(call.args.slideIndex);
    if (!Number.isFinite(slideIndex) || slideIndex < 1) {
      return { callId: call.id, name: call.name, ok: false, error: '请提供有效的 1-based slideIndex' };
    }

    await PowerPoint.run(async (context) => {
      const { slide } = await this.resolveTargetSlide(context, slideIndex);
      slide.delete();
      await context.sync();
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已删除第 ${slideIndex} 页`,
      output: { deletedSlideIndex: slideIndex },
    };
  }
}
