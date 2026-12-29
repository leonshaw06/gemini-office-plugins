import type {
  AttachmentItem,
  CitationTarget,
  GeneratedImageItem,
  PptSlideSpec,
  PptThemeInfo,
  ToolCallRequest,
  ToolCallResult,
  ToolDefinition,
} from '@gemini-office/shared';
import {
  buildPptSlidesApi,
  cropPptImageComApi,
  extractPptShapeImageApi,
  generateImageApi,
  parsePptThemeApi,
  readPptNotesComApi,
  renderPptSlideComApi,
  setPptNotesComApi,
  setPptShapeZOrderComApi,
  type PptComCropState,
} from '../../core/api';
import {
  getOfficeDocumentFileName,
  subscribeOfficeSelectionChanged,
  type HostAdapter,
  type HostContextSnapshot,
  type HostTargetLock,
  type SelectionQuote,
  type ToolExecutionContext,
  type UndoCapability,
} from '../../core/hostAdapter';
import { renderDiagramToPng } from '../../core/diagramRender';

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

interface PptFontPatchSnapshot {
  slideId: string;
  shapeId: string;
  groupPath?: string[];
  cell?: { row: number; col: number };
  fontName?: string | null;
  fontSize?: number | null;
  bold?: boolean | null;
  italic?: boolean | null;
  fontColor?: string | null;
}

type PptFontFieldName = 'name' | 'size' | 'bold' | 'italic' | 'color';

function getCurrentPptDocIdentity(): string | undefined {
  try {
    const rawUrl = Office?.context?.document?.url;
    if (typeof rawUrl === 'string' && rawUrl.trim()) {
      return rawUrl.trim().replace(/\//g, '\\').toLowerCase();
    }
  } catch {
    // ignore outside Office
  }
  const name = getOfficeDocumentFileName();
  return name ? name.trim().toLowerCase() : undefined;
}

function normalizePptTextForCompare(val: unknown): string {
  return String(val ?? '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
}

function normalizePptColorForCompare(val: unknown): string {
  return typeof val === 'string' ? val.trim().replace(/^#/, '').toUpperCase() : '';
}

function valuesDifferForPptFontField(
  field: PptFontFieldName,
  expected: unknown,
  actual: unknown,
): boolean {
  if (field === 'color') {
    return normalizePptColorForCompare(expected) !== normalizePptColorForCompare(actual);
  }
  if (field === 'name') {
    const a = typeof expected === 'string' ? expected.trim() : '';
    const b = typeof actual === 'string' ? actual.trim() : '';
    return a !== b;
  }
  if (field === 'size') {
    const a = typeof expected === 'number' && Number.isFinite(expected) ? expected : null;
    const b = typeof actual === 'number' && Number.isFinite(actual) ? actual : null;
    if (a === null && b === null) return false;
    if (a === null || b === null) return true;
    return Math.abs(a - b) > 0.05;
  }
  // bold / italic
  const a = typeof expected === 'boolean' ? expected : null;
  const b = typeof actual === 'boolean' ? actual : null;
  return a !== b;
}

type PptUndoSnapshot = (
  | {
      kind: 'text';
      slideId: string;
      shapeId: string;
      shapeName?: string;
      previousText: string;
      writtenText?: string;
      changedFontFields?: PptFontFieldName[];
      previousFontName?: string | null;
      previousFontSize?: number | null;
      previousBold?: boolean | null;
      previousItalic?: boolean | null;
      previousFontColor?: string | null;
      writtenFontName?: string | null;
      writtenFontSize?: number | null;
      writtenBold?: boolean | null;
      writtenItalic?: boolean | null;
      writtenFontColor?: string | null;
      label: string;
    }
  | {
      kind: 'font-batch';
      items: PptFontPatchSnapshot[];
      label: string;
    }
  | {
      kind: 'crop-com';
      slideIndex: number;
      slideId?: string;
      shapeId: string;
      shapeName?: string;
      fileName?: string;
      previousCrop: PptComCropState;
      label: string;
    }
  | {
      kind: 'transform';
      slideId: string;
      shapeId: string;
      previousLeft: number;
      previousTop: number;
      previousWidth: number;
      previousHeight: number;
      label: string;
    }
  | {
      kind: 'notes-com';
      slideIndex: number;
      slideId?: string;
      fileName?: string;
      previousNotes: string;
      label: string;
    }
  | {
      kind: 'zorder-com';
      slideIndex: number;
      slideId?: string;
      shapeId: string;
      shapeName?: string;
      fileName?: string;
      previousZOrderPosition: number;
      label: string;
    }
  | {
      kind: 'added-shape';
      slideId: string;
      shapeId: string;
      shapeName: string;
      label: string;
    }
  | {
      kind: 'added-slides';
      slideIds: string[];
      label: string;
    }
  | {
      kind: 'non-restorable';
      opName: string;
      reason: string;
      label: string;
    }
) & { seq: number; docId?: string; turnId?: string; turnOrder?: number };

function isNonTextShapeType(typeStr: string): boolean {
  const t = typeStr.toLowerCase();
  return t === 'image' || t === 'line' || t === 'group' || t === 'table' || t === 'unsupported';
}

function applyFontPatch(
  font: PowerPoint.ShapeFont,
  patch: {
    fontName?: string;
    fontSize?: number;
    bold?: boolean;
    italic?: boolean;
    fontColor?: string;
  },
): void {
  if (patch.fontName) font.name = patch.fontName;
  if (typeof patch.fontSize === 'number' && Number.isFinite(patch.fontSize)) {
    font.size = patch.fontSize;
  }
  if (typeof patch.bold === 'boolean') font.bold = patch.bold;
  if (typeof patch.italic === 'boolean') font.italic = patch.italic;
  if (typeof patch.fontColor === 'string' && patch.fontColor.trim()) {
    font.color = patch.fontColor.trim();
  }
}

function resolveShapeByPath(
  slide: PowerPoint.Slide,
  shapeId: string,
  groupPath?: string[],
): PowerPoint.Shape {
  if (!groupPath || groupPath.length === 0) {
    return slide.shapes.getItem(shapeId);
  }
  let current = slide.shapes.getItem(groupPath[0]!);
  for (let i = 1; i < groupPath.length; i += 1) {
    current = current.group.shapes.getItem(groupPath[i]!);
  }
  return current.group.shapes.getItem(shapeId);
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
      '就地精确修改某页中指定 shapeId 的文字内容，不破坏当前页的母版、图形和整体排版。支持可选调整字体名称（fontName）、字号、加粗、斜体和字体颜色，并自动记录回滚快照。',
    category: 'write',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        slideIndex: { type: 'integer', description: '1-based 页码' },
        shapeId: { type: 'string', description: '从 ppt_read_slide 获取的形状 ID' },
        text: { type: 'string', description: '替换后的完整文本（多行用 \\n 分隔）' },
        fontName: {
          type: 'string',
          description: '可选：字体名称（如 "微软雅黑"、"Microsoft YaHei"、"黑体"、"Arial"）',
        },
        fontSize: { type: 'number', description: '可选：字号（pt）' },
        bold: { type: 'boolean', description: '可选：是否加粗' },
        italic: { type: 'boolean', description: '可选：是否斜体' },
        fontColor: { type: 'string', description: '可选：字体十六进制色如 "#1E293B"' },
      },
      required: ['slideIndex', 'shapeId', 'text'],
    },
  },
  {
    name: 'ppt_apply_font',
    description:
      '批量修改指定页面或整套演示文稿中的文字字体样式（不改写原文内容），支持同时调整字体名称（fontName）、字号、加粗、斜体与颜色，覆盖文本框、几何形状、组合形状（PowerPointApi 1.8+）与表格单元格（PowerPointApi 1.9+），并记录可一键撤销的快照。注意：Office.js 暂不支持直接改写母版 XML 的 fontScheme，如需统一全篇字体请直接调用此工具批量应用。',
    category: 'write',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        fontName: {
          type: 'string',
          description: '目标字体名称（如 "微软雅黑"、"Microsoft YaHei"、"黑体"、"Arial"）',
        },
        slideIndices: {
          type: 'array',
          items: { type: 'integer' },
          description: '可选：1-based 页码列表（如 [1, 2, 3]）；省略则应用于整套 PPT 所有页面',
        },
        shapeIds: {
          type: 'array',
          items: { type: 'string' },
          description: '可选：仅修改指定的 shapeId 列表（建议搭配单页 slideIndices 使用）',
        },
        fontSize: { type: 'number', description: '可选：统一字号（pt）' },
        bold: { type: 'boolean', description: '可选：是否加粗' },
        italic: { type: 'boolean', description: '可选：是否斜体' },
        fontColor: { type: 'string', description: '可选：字体十六进制色如 "#1E293B"' },
        includeTables: {
          type: 'boolean',
          description: '是否同步修改表格单元格字体（默认 true，需要 PowerPointApi 1.9+）',
        },
        includeGroups: {
          type: 'boolean',
          description: '是否递归修改组合形状内的文字字体（默认 true，需要 PowerPointApi 1.8+）',
        },
      },
      required: ['fontName'],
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
        fontName: {
          type: 'string',
          description: '可选：字体名称（如 "微软雅黑"、"Microsoft YaHei"、"Arial"）',
        },
        fontSize: { type: 'number', description: '可选：字号 (pt)' },
        bold: { type: 'boolean' },
        italic: { type: 'boolean' },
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
  {
    name: 'ppt_insert_image',
    description:
      '向幻灯片插入图片（支持插入本轮/本对话刚生成的图片、用户上传的图片，或直接按 prompt 调用 Nano Banana 绘图后插入）。如果你已在当前回复中直接输出了图片，直接调用此工具并省略 imageId 和 prompt 即可把刚才生成的图片贴入指定页；否则请传入 prompt。',
    category: 'write',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        slideIndex: {
          type: 'integer',
          description: '1-based 目标页码（省略为当前选中页）',
        },
        imageId: {
          type: 'string',
          description: '可选：要插入的已生成/已上传图片 ID（省略则优先使用本轮刚生成的图片）',
        },
        prompt: {
          type: 'string',
          description: '可选：若本轮尚未生成图片，提供详细绘图提示词（中英文均可），将自动调用绘图模型生成并插入',
        },
        aspectRatio: {
          type: 'string',
          enum: ['1:1', '4:3', '3:4', '16:9', '9:16', '3:2', '2:3'],
          description: '可选：新生成图片的宽高比',
        },
        background: {
          type: 'string',
          enum: ['transparent', 'opaque'],
          description: '可选：背景模式（叠加在现有页面上的插画/人物建议 transparent；完整场景/海报建议 opaque）',
        },
        left: { type: 'number', description: '可选：左边距 (pt)，16:9 宽屏为 960×540 pt' },
        top: { type: 'number', description: '可选：上边距 (pt)' },
        width: { type: 'number', description: '可选：宽度 (pt)，自动按原图比例约束不拉伸' },
        height: { type: 'number', description: '可选：高度 (pt)，自动按原图比例约束不拉伸' },
        insertAsNewSlide: {
          type: 'boolean',
          description: '可选：设为 true 时改为新建一页图片幻灯片并插入（默认为 false，直接贴入当前页）',
        },
        title: {
          type: 'string',
          description: '可选：仅在 insertAsNewSlide 为 true 时作为新页面标题',
        },
      },
    },
  },
  {
    name: 'ppt_crop_image',
    description:
      '裁剪幻灯片中的现有图片（Windows 桌面版默认走原生无损 COM PictureFormat.Crop，保留原图画质、动画、层级与「取消裁剪」能力；非 Windows 环境自动兜底为像素裁切并原位替换）。支持自动去除四周透明/纯白/纯色空白边框（可调留白 paddingPt 与容差 tolerance），也支持手动指定四边裁剪比例。',
    category: 'write',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        slideIndex: {
          type: 'integer',
          description: '可选：1-based 目标页码（省略为当前选中页）',
        },
        shapeId: {
          type: 'string',
          description: '可选：要裁剪的图片 shapeId（省略为当前选中的图片）',
        },
        mode: {
          type: 'string',
          enum: ['auto', 'manual'],
          description: '裁剪模式：auto 自动检测并裁掉四周空白边框（默认）；manual 按四边比例裁剪',
        },
        paddingPt: {
          type: 'number',
          description: '可选：auto 模式下在内容外保留的安全留白 (pt)，默认 6',
        },
        tolerance: {
          type: 'number',
          description: '可选：auto 模式下的背景色/透明度容差 (0-80)，默认 18',
        },
        bgColor: {
          type: 'string',
          description: '可选：auto 模式下指定要裁掉的背景色（如 "#FFFFFF"），省略则自动从四角采样',
        },
        cropLeft: {
          type: 'number',
          description: '可选：manual 模式下裁掉左侧的比例 (0-0.49，如 0.1 表示 10%)',
        },
        cropTop: {
          type: 'number',
          description: '可选：manual 模式下裁掉顶部的比例 (0-0.49)',
        },
        cropRight: {
          type: 'number',
          description: '可选：manual 模式下裁掉右侧的比例 (0-0.49)',
        },
        cropBottom: {
          type: 'number',
          description: '可选：manual 模式下裁掉底部的比例 (0-0.49)',
        },
        allowReplaceFallback: {
          type: 'boolean',
          description: '可选：当 COM 不可用时是否允许像素裁切重插兜底（非 Windows 平台默认启用）',
        },
      },
    },
  },
  {
    name: 'ppt_render_slide',
    description:
      '【视觉闭环自检】将指定幻灯片导出为 PNG 截图并回传给多模态模型查看（Windows 桌面版通过 PowerPoint COM Slide.Export 实现）。新建或修改页面排版、移动缩放元素、插图或裁剪后，强烈建议调用此工具目视检查文字溢出、元素重叠、对齐与配色对比度，发现问题立即修正。',
    category: 'read',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        slideIndex: {
          type: 'integer',
          description: '可选：1-based 目标页码（省略则导出当前选中/激活页）',
        },
        widthPx: {
          type: 'integer',
          description: '可选：导出宽度像素（默认 1280，范围 320~1920，高度自动按页面比例计算）',
        },
      },
    },
  },
  {
    name: 'ppt_read_notes',
    description: '读取指定幻灯片（1-based）现有的演讲者备注（Speaker Notes）。Windows 桌面版通过 PowerPoint COM 读取。',
    category: 'read',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        slideIndex: {
          type: 'integer',
          description: '可选：1-based 页码（省略则读取当前选中页）',
        },
      },
    },
  },
  {
    name: 'ppt_set_notes',
    description: '向指定幻灯片（1-based）写入或追加演讲者备注（Speaker Notes），自动记录回滚快照。Windows 桌面版通过 PowerPoint COM 写入。',
    category: 'write',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        slideIndex: {
          type: 'integer',
          description: '可选：1-based 页码（省略则为当前选中页）',
        },
        notes: {
          type: 'string',
          description: '演讲者备注内容（多段用 \\n 分隔；传空字符串可清空备注）',
        },
        mode: {
          type: 'string',
          enum: ['replace', 'append'],
          description: '可选：replace 覆盖原备注（默认）；append 在现有备注后换行追加',
        },
      },
      required: ['notes'],
    },
  },
  {
    name: 'ppt_move_resize_shape',
    description:
      '调整现有幻灯片上指定形状的位置（left/top）、尺寸（width/height，单位 pt，16:9 为 960×540 pt）以及图层前后顺序（zOrder，需要 PowerPointApi 1.8+）。自动记录几何位置回滚快照。',
    category: 'write',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        slideIndex: {
          type: 'integer',
          description: '可选：1-based 目标页码（省略为当前选中页）',
        },
        shapeId: {
          type: 'string',
          description: '从 ppt_read_slide 获取的目标形状 ID',
        },
        left: { type: 'number', description: '可选：新的左边距 (pt)' },
        top: { type: 'number', description: '可选：新的上边距 (pt)' },
        width: { type: 'number', description: '可选：新的宽度 (pt，必须 > 0)' },
        height: { type: 'number', description: '可选：新的高度 (pt，必须 > 0)' },
        zOrder: {
          type: 'string',
          enum: ['BringToFront', 'BringForward', 'SendBackward', 'SendToBack'],
          description: '可选：调整图层叠放顺序',
        },
      },
      required: ['shapeId'],
    },
  },
  {
    name: 'ppt_insert_diagram',
    description:
      '【流程图/架构图/时序图引擎】将 Mermaid 语法代码或纯净 SVG 矢量代码在本地高清渲染为 2× PNG 并插入当前/指定幻灯片（或新建页面）。离线可用、无水印、不依赖外部 CDN。适合画系统架构图、业务流程图、泳道/时序图、甘特图与思维导图。',
    category: 'write',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        format: {
          type: 'string',
          enum: ['mermaid', 'svg'],
          description: '图表源码类型：mermaid（默认）或 svg',
        },
        code: {
          type: 'string',
          description: 'Mermaid 图表源码（如 flowchart LR; A-->B）或完整 <svg>...</svg>',
        },
        theme: {
          type: 'string',
          enum: ['default', 'neutral', 'forest', 'dark'],
          description: '可选：Mermaid 配色主题（默认 default）',
        },
        background: {
          type: 'string',
          enum: ['white', 'transparent'],
          description: '可选：背景（默认 white）',
        },
        slideIndex: { type: 'integer', description: '可选：1-based 目标页码（省略为当前页）' },
        left: { type: 'number', description: '可选：左边距 (pt)' },
        top: { type: 'number', description: '可选：上边距 (pt)' },
        width: { type: 'number', description: '可选：宽度 (pt，等比缩放)' },
        height: { type: 'number', description: '可选：高度 (pt，等比缩放)' },
        insertAsNewSlide: { type: 'boolean', description: '可选：是否新建一页图表页插入' },
        title: { type: 'string', description: '可选：仅在 insertAsNewSlide 为 true 时作为新页标题' },
      },
      required: ['code'],
    },
  },
];

interface PreparedPptImage {
  mimeType: string;
  base64: string;
  naturalWidth: number;
  naturalHeight: number;
}

function stripDataUrlPrefix(raw: string): string {
  return raw.replace(/^data:[^;]+;base64,/i, '').replace(/\s+/g, '');
}

function isDirectPptImageMime(mimeType: string): boolean {
  const normalized = (mimeType || '').toLowerCase();
  return normalized === 'image/png' || normalized === 'image/jpeg' || normalized === 'image/jpg';
}

/**
 * Reads natural pixel dimensions and converts non-PNG/JPEG formats (e.g. WebP)
 * to PNG via canvas so PowerPoint ImageCoercion accepts them without losing PNG alpha.
 */
async function prepareImageForPpt(image: GeneratedImageItem): Promise<PreparedPptImage> {
  const rawMime = image.mimeType || 'image/png';
  const rawBase64 = stripDataUrlPrefix(image.dataBase64);
  if (typeof Image === 'undefined' || typeof document === 'undefined') {
    return {
      mimeType: rawMime,
      base64: rawBase64,
      naturalWidth: 1024,
      naturalHeight: 1024,
    };
  }

  return new Promise<PreparedPptImage>((resolve) => {
    const img = new Image();
    img.onload = () => {
      const naturalWidth = img.naturalWidth || 1024;
      const naturalHeight = img.naturalHeight || 1024;
      if (isDirectPptImageMime(rawMime)) {
        resolve({
          mimeType: rawMime === 'image/jpg' ? 'image/jpeg' : rawMime,
          base64: rawBase64,
          naturalWidth,
          naturalHeight,
        });
        return;
      }

      try {
        const canvas = document.createElement('canvas');
        canvas.width = naturalWidth;
        canvas.height = naturalHeight;
        const ctx = canvas.getContext('2d');
        if (!ctx) {
          resolve({ mimeType: rawMime, base64: rawBase64, naturalWidth, naturalHeight });
          return;
        }
        ctx.drawImage(img, 0, 0, naturalWidth, naturalHeight);
        const pngDataUrl = canvas.toDataURL('image/png');
        resolve({
          mimeType: 'image/png',
          base64: stripDataUrlPrefix(pngDataUrl),
          naturalWidth,
          naturalHeight,
        });
      } catch {
        resolve({ mimeType: rawMime, base64: rawBase64, naturalWidth, naturalHeight });
      }
    };
    img.onerror = () => {
      resolve({ mimeType: rawMime, base64: rawBase64, naturalWidth: 1024, naturalHeight: 1024 });
    };
    img.src = `data:${rawMime};base64,${rawBase64}`;
  });
}

function fitSizePreserveAspect(
  naturalW: number,
  naturalH: number,
  maxW: number,
  maxH: number,
): { width: number; height: number } {
  const safeNatW = naturalW > 0 ? naturalW : 1;
  const safeNatH = naturalH > 0 ? naturalH : 1;
  const ratio = safeNatW / safeNatH;
  let width = maxW;
  let height = width / ratio;
  if (height > maxH) {
    height = maxH;
    width = height * ratio;
  }
  return {
    width: Math.max(24, Math.round(width)),
    height: Math.max(24, Math.round(height)),
  };
}

function computeImagePlacement(opts: {
  slideW: number;
  slideH: number;
  naturalW: number;
  naturalH: number;
  requestedLeft?: number;
  requestedTop?: number;
  requestedWidth?: number;
  requestedHeight?: number;
  textBoxes: Array<{ left: number; top: number; width: number; height: number }>;
}): { left: number; top: number; width: number; height: number } {
  const { slideW, slideH, naturalW, naturalH, textBoxes } = opts;
  const ratio = (naturalW > 0 ? naturalW : 1) / (naturalH > 0 ? naturalH : 1);

  const hasLeft = typeof opts.requestedLeft === 'number' && Number.isFinite(opts.requestedLeft);
  const hasTop = typeof opts.requestedTop === 'number' && Number.isFinite(opts.requestedTop);
  const hasWidth =
    typeof opts.requestedWidth === 'number' &&
    Number.isFinite(opts.requestedWidth) &&
    opts.requestedWidth > 0;
  const hasHeight =
    typeof opts.requestedHeight === 'number' &&
    Number.isFinite(opts.requestedHeight) &&
    opts.requestedHeight > 0;

  let width: number;
  let height: number;
  let boxLeft: number;
  let boxTop: number;
  let boxW: number;
  let boxH: number;

  if (textBoxes.length === 0) {
    boxW = slideW * 0.64;
    boxH = slideH * 0.76;
    boxLeft = (slideW - boxW) / 2;
    boxTop = (slideH - boxH) / 2;
  } else {
    const maxRight = Math.max(...textBoxes.map((b) => b.left + b.width));
    const maxBottom = Math.max(...textBoxes.map((b) => b.top + b.height));
    if (maxBottom <= slideH * 0.56) {
      // Wide title/subtitle block in the upper half: place illustration centered underneath
      boxLeft = 48;
      boxTop = maxBottom + 16;
      boxW = slideW - 96;
      boxH = Math.max(120, slideH - boxTop - 24);
    } else if (maxRight <= slideW * 0.62) {
      // Text occupies left side: place illustration on the right side
      boxLeft = maxRight + 24;
      boxTop = 48;
      boxW = Math.max(140, slideW - boxLeft - 32);
      boxH = slideH - 80;
    } else {
      // Default right-side placement avoiding full-canvas cover
      boxW = slideW * 0.36;
      boxH = slideH * 0.7;
      boxLeft = slideW - boxW - 32;
      boxTop = (slideH - boxH) / 2;
    }
  }

  if (hasWidth && hasHeight) {
    const fitted = fitSizePreserveAspect(naturalW, naturalH, opts.requestedWidth!, opts.requestedHeight!);
    width = fitted.width;
    height = fitted.height;
  } else if (hasWidth) {
    width = Math.max(24, Math.round(opts.requestedWidth!));
    height = Math.max(24, Math.round(width / ratio));
  } else if (hasHeight) {
    height = Math.max(24, Math.round(opts.requestedHeight!));
    width = Math.max(24, Math.round(height * ratio));
  } else {
    const fitted = fitSizePreserveAspect(naturalW, naturalH, boxW, boxH);
    width = fitted.width;
    height = fitted.height;
  }

  const left = hasLeft
    ? Math.round(opts.requestedLeft!)
    : Math.round(boxLeft + Math.max(0, (boxW - width) / 2));
  const top = hasTop
    ? Math.round(opts.requestedTop!)
    : Math.round(boxTop + Math.max(0, (boxH - height) / 2));

  return { left, top, width, height };
}

function setSelectedImageAsync(
  base64: string,
  placement: { left: number; top: number; width: number; height: number },
): Promise<void> {
  return new Promise((resolve, reject) => {
    if (typeof Office === 'undefined' || !Office?.context?.document?.setSelectedDataAsync) {
      reject(new Error('当前宿主不支持 setSelectedDataAsync 插入图片'));
      return;
    }
    try {
      const supportsImageCoercion = Office.context.requirements?.isSetSupported?.(
        'ImageCoercion',
        '1.1',
      );
      if (supportsImageCoercion === false) {
        reject(new Error('当前 PowerPoint 版本不支持 ImageCoercion 1.1，可尝试设置 insertAsNewSlide: true'));
        return;
      }
    } catch {
      // proceed and let setSelectedDataAsync report any real error
    }

    Office.context.document.setSelectedDataAsync(
      base64,
      {
        coercionType: Office.CoercionType.Image,
        imageLeft: placement.left,
        imageTop: placement.top,
        imageWidth: placement.width,
        imageHeight: placement.height,
      },
      (res) => {
        if (res.status === Office.AsyncResultStatus.Succeeded) {
          resolve();
        } else {
          reject(
            new Error(
              res.error?.message ||
                '插入图片到当前页失败（若当前正在编辑文本框，请先点击空白处退出编辑态后重试）',
            ),
          );
        }
      },
    );
  });
}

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
    fontName?: string | null;
    fontSize?: number | null;
  }>
> {
  const shapes = slide.shapes;
  shapes.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height');
  await context.sync();

  // First inspect textFrame.hasText safely
  for (const s of shapes.items) {
    if (isNonTextShapeType(String(s.type))) continue;
    try {
      s.textFrame.load('hasText');
    } catch {
      // shape has no textFrame
    }
  }
  await context.sync().catch(() => {});

  const canReadFont = supportsPptApi('1.4');
  const textRanges: Array<{ idx: number; range: PowerPoint.TextRange }> = [];
  shapes.items.forEach((s, idx) => {
    if (isNonTextShapeType(String(s.type))) return;
    try {
      if (s.textFrame && s.textFrame.hasText) {
        s.textFrame.textRange.load('text');
        if (canReadFont) {
          s.textFrame.textRange.font.load('name,size');
        }
        textRanges.push({ idx, range: s.textFrame.textRange });
      }
    } catch {
      // ignore non-text shape
    }
  });
  if (textRanges.length > 0) {
    await context.sync().catch(() => {});
  }

  const infoByIdx = new Map<
    number,
    { text: string; fontName?: string | null; fontSize?: number | null }
  >();
  for (const tr of textRanges) {
    try {
      const entry: { text: string; fontName?: string | null; fontSize?: number | null } = {
        text: tr.range.text,
      };
      if (canReadFont) {
        entry.fontName = tr.range.font.name;
        entry.fontSize = tr.range.font.size;
      }
      infoByIdx.set(tr.idx, entry);
    } catch {
      // ignore
    }
  }

  return shapes.items.map((s, idx) => {
    const info = infoByIdx.get(idx);
    return {
      shapeId: s.id,
      name: s.name,
      type: String(s.type),
      left: Math.round(s.left),
      top: Math.round(s.top),
      width: Math.round(s.width),
      height: Math.round(s.height),
      text: info?.text,
      ...(info?.fontName !== undefined ? { fontName: info.fontName } : {}),
      ...(info?.fontSize !== undefined ? { fontSize: info.fontSize } : {}),
    };
  });
}

const PURE_VISUAL_SHAPE_TYPES = new Set<string>([
  'Image',
  'Chart',
  'Graphic',
  'SmartArt',
  'Diagram',
  'Group',
  'Freeform',
  'Ink',
  'Media',
  'Model3D',
  'Ole',
]);

const SHAPE_TYPE_LABELS: Record<string, string> = {
  Image: '图片',
  Chart: '图表',
  Graphic: '矢量图',
  SmartArt: 'SmartArt',
  Diagram: '图示',
  Group: '组合图',
  GeometricShape: '图形',
  Callout: '标注',
  Freeform: '自由图形',
  Ink: '墨迹',
  Media: '媒体',
  Model3D: '3D 模型',
  Ole: '嵌入对象',
  Line: '线条',
  Placeholder: '占位对象',
  Table: '表格',
  TextBox: '文本框',
};

function getShapeTypeLabel(rawType: string | undefined | null): string {
  if (!rawType) return '图形对象';
  return SHAPE_TYPE_LABELS[rawType] || '图形对象';
}

function estimateBase64Bytes(base64: string): number {
  const len = base64.length;
  if (len === 0) return 0;
  const padding = base64.endsWith('==') ? 2 : base64.endsWith('=') ? 1 : 0;
  return Math.max(0, Math.floor((len * 3) / 4) - padding);
}

function sanitizeImageFileName(raw: string): string {
  const cleaned = raw
    .replace(/[\\/:*?"<>|\r\n\t]+/g, '-')
    .replace(/\s+/g, '_')
    .replace(/-+/g, '-')
    .replace(/^[-_]+|[-_]+$/g, '')
    .slice(0, 40);
  return cleaned || 'shape';
}

function buildShapeImageOptions(widthPt: number, heightPt: number): PowerPoint.ShapeGetImageOptions {
  if (widthPt > 0 && heightPt > 0) {
    const maxDimPt = Math.max(widthPt, heightPt);
    const targetLongPx = Math.max(256, Math.min(1024, Math.round(maxDimPt * 2)));
    return widthPt >= heightPt
      ? { format: 'Png', width: targetLongPx }
      : { format: 'Png', height: targetLongPx };
  }
  return { format: 'Png', width: 1024 };
}

function loadHtmlImage(dataUrl: string): Promise<HTMLImageElement | null> {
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

async function cropImageRegionToPng(
  base64: string,
  mimeType: string,
  normBox: { left: number; top: number; right: number; bottom: number },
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

async function normalizeExtractedImageToAttachment(
  extracted: {
    mimeType: string;
    dataBase64: string;
    fileName: string;
    crop?: { left: number; top: number; right: number; bottom: number };
  },
  attachmentNameBase: string,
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
    // Downscale very large embedded images so request payloads stay fast and within provider limits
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
    id: `att_ppt_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
    name: `${attachmentNameBase}.${ext}`,
    mimeType,
    dataBase64,
    sizeBytes: estimateBase64Bytes(dataBase64),
  };
}

function inferSlideSizePtFromRatio(
  naturalWidth: number,
  naturalHeight: number,
  cachedTheme: PptThemeInfo | null,
): { widthPt: number; heightPt: number } | null {
  if (cachedTheme && cachedTheme.slideWidthInches > 0 && cachedTheme.slideHeightInches > 0) {
    return {
      widthPt: cachedTheme.slideWidthInches * 72,
      heightPt: cachedTheme.slideHeightInches * 72,
    };
  }
  if (naturalWidth <= 0 || naturalHeight <= 0) return null;
  const ratio = naturalWidth / naturalHeight;
  if (Math.abs(ratio - 16 / 9) < 0.04) return { widthPt: 960, heightPt: 540 };
  if (Math.abs(ratio - 4 / 3) < 0.04) return { widthPt: 720, heightPt: 540 };
  return null;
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

async function detectBlankBorderTrim(
  base64: string,
  mimeType: string,
  options: {
    shapeWidthPt: number;
    shapeHeightPt: number;
    paddingPt: number;
    tolerance: number;
    bgColor?: string;
  },
): Promise<{
  ok: true;
  crop: { left: number; top: number; right: number; bottom: number };
  detectedBg: string;
} | { ok: false; reason: string }> {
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
  const padPxX =
    options.shapeWidthPt > 0 ? Math.round((padPt / options.shapeWidthPt) * w) : 0;
  const padPxY =
    options.shapeHeightPt > 0 ? Math.round((padPt / options.shapeHeightPt) * h) : 0;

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

export class PowerPointHostAdapter implements HostAdapter {
  readonly host = 'powerpoint' as const;
  readonly displayName = 'PowerPoint';

  private cachedTheme: PptThemeInfo | null = null;
  private undoStack: PptUndoSnapshot[] = [];
  private evictedMutations: Array<{
    seq: number;
    label: string;
    turnId?: string;
    turnOrder?: number;
  }> = [];
  private nextMutationSeq = 0;
  private turnSeqCounter = 0;
  private turnOrderMap = new Map<string, number>();
  private turnCheckpointMap = new Map<number, string>();
  private callTurnMap = new Map<string, string>();

  beginTurn(turnId: string): number {
    const startSeq = ++this.nextMutationSeq;
    const order = ++this.turnSeqCounter;
    this.turnOrderMap.set(turnId, order);
    this.turnCheckpointMap.set(startSeq, turnId);
    return startSeq;
  }

  bindCallToTurn(callId: string, turnId: string): void {
    if (!callId || !turnId) return;
    this.callTurnMap.set(callId, turnId);
    if (this.callTurnMap.size > 200) {
      const oldest = this.callTurnMap.keys().next().value;
      if (oldest !== undefined) this.callTurnMap.delete(oldest);
    }
  }

  private resolveCallTurnId(callId: string, execContext?: ToolExecutionContext): string | undefined {
    const mapped = this.callTurnMap.get(callId);
    if (mapped) this.callTurnMap.delete(callId);
    return execContext?.turnId ?? mapped;
  }

  private pushUndo(
    entry:
      | Omit<Extract<PptUndoSnapshot, { kind: 'text' }>, 'seq' | 'docId' | 'turnId' | 'turnOrder'>
      | Omit<Extract<PptUndoSnapshot, { kind: 'font-batch' }>, 'seq' | 'docId' | 'turnId' | 'turnOrder'>
      | Omit<Extract<PptUndoSnapshot, { kind: 'crop-com' }>, 'seq' | 'docId' | 'turnId' | 'turnOrder'>
      | Omit<Extract<PptUndoSnapshot, { kind: 'transform' }>, 'seq' | 'docId' | 'turnId' | 'turnOrder'>
      | Omit<Extract<PptUndoSnapshot, { kind: 'notes-com' }>, 'seq' | 'docId' | 'turnId' | 'turnOrder'>
      | Omit<Extract<PptUndoSnapshot, { kind: 'zorder-com' }>, 'seq' | 'docId' | 'turnId' | 'turnOrder'>
      | Omit<Extract<PptUndoSnapshot, { kind: 'added-shape' }>, 'seq' | 'docId' | 'turnId' | 'turnOrder'>
      | Omit<Extract<PptUndoSnapshot, { kind: 'added-slides' }>, 'seq' | 'docId' | 'turnId' | 'turnOrder'>
      | Omit<Extract<PptUndoSnapshot, { kind: 'non-restorable' }>, 'seq' | 'docId' | 'turnId' | 'turnOrder'>,
    turnId?: string,
  ): number {
    const seq = ++this.nextMutationSeq;
    const turnOrder = turnId ? this.turnOrderMap.get(turnId) : undefined;
    this.undoStack.push({
      ...entry,
      seq,
      docId: getCurrentPptDocIdentity(),
      ...(turnId ? { turnId } : {}),
      ...(turnOrder !== undefined ? { turnOrder } : {}),
    } as PptUndoSnapshot);
    if (this.undoStack.length > 20) {
      const evicted = this.undoStack.shift();
      if (evicted) {
        this.evictedMutations.push({
          seq: evicted.seq,
          label: evicted.label,
          turnId: evicted.turnId,
          turnOrder: evicted.turnOrder,
        });
        if (this.evictedMutations.length > 200) this.evictedMutations.shift();
      }
    }
    return seq;
  }

  async detectCapabilities(): Promise<string[]> {
    const caps: string[] = ['PowerPointApi 1.1'];
    for (const v of ['1.2', '1.3', '1.4', '1.5', '1.6', '1.7', '1.8', '1.9', '1.10']) {
      if (supportsPptApi(v)) caps.push(`PowerPointApi ${v}`);
    }
    return caps;
  }

  getUndoState(): UndoCapability {
    // Share the exact same stack-top check as undoLastMutation() so UI button state never lies
    const top = this.undoStack[this.undoStack.length - 1];
    if (!top) return { canUndo: false };
    if (top.kind === 'non-restorable') {
      return {
        canUndo: false,
        blockedReason: top.reason,
        label: `不可自动撤销：${top.label}`,
      };
    }
    return { canUndo: true, label: `回退 ${top.label}` };
  }

  getUndoDepth(): number {
    return this.undoStack.length;
  }

  getMutationSequence(): number {
    return this.nextMutationSeq;
  }

  private matchesTurnRollback(
    item: { seq: number; turnId?: string; turnOrder?: number },
    sinceSequence: number,
    ownerTurnId?: string,
    ownerOrder?: number,
  ): boolean {
    if (item.seq <= sinceSequence) return false;
    if (ownerTurnId && ownerOrder !== undefined && item.turnOrder !== undefined) {
      return item.turnOrder >= ownerOrder;
    }
    if (ownerTurnId && item.turnId) {
      return item.turnId === ownerTurnId;
    }
    return true;
  }

  getTurnUndoSummary(
    sinceSequence: number,
    turnId?: string,
  ): {
    count: number;
    restorableCount: number;
    nonRestorableLabels: string[];
  } {
    const ownerTurnId = turnId || this.turnCheckpointMap.get(sinceSequence);
    const ownerOrder = ownerTurnId ? this.turnOrderMap.get(ownerTurnId) : undefined;
    const matching = this.undoStack.filter((item) =>
      this.matchesTurnRollback(item, sinceSequence, ownerTurnId, ownerOrder),
    );
    const evicted = this.evictedMutations.filter((item) =>
      this.matchesTurnRollback(item, sinceSequence, ownerTurnId, ownerOrder),
    );
    const nonRestorableInStack = matching
      .filter((item) => item.kind === 'non-restorable')
      .map((item) => item.label);
    const evictedLabels = evicted.map((item) => `${item.label}（快照超出上限已淘汰）`);
    return {
      count: matching.length + evicted.length,
      restorableCount: matching.length - nonRestorableInStack.length,
      nonRestorableLabels: [...nonRestorableInStack, ...evictedLabels],
    };
  }

  async undoSinceSequence(
    sinceSequence: number,
    turnId?: string,
  ): Promise<{
    ok: boolean;
    undoneCount: number;
    message: string;
    restoredItems?: string[];
    unrestoredItems?: string[];
  }> {
    const ownerTurnId = turnId || this.turnCheckpointMap.get(sinceSequence);
    const ownerOrder = ownerTurnId ? this.turnOrderMap.get(ownerTurnId) : undefined;

    const targetSeqs = this.undoStack
      .filter((item) => this.matchesTurnRollback(item, sinceSequence, ownerTurnId, ownerOrder))
      .map((item) => item.seq);

    const evictedInTurn = this.evictedMutations.filter((item) =>
      this.matchesTurnRollback(item, sinceSequence, ownerTurnId, ownerOrder),
    );

    let undoneCount = 0;
    const restoredItems: string[] = [];
    const unrestoredItems: string[] = [];

    for (let i = targetSeqs.length - 1; i >= 0; i -= 1) {
      const targetSeq = targetSeqs[i]!;
      const idx = this.undoStack.findIndex((item) => item.seq === targetSeq);
      if (idx < 0) continue;
      const snap = this.undoStack[idx]!;
      if (snap.kind === 'non-restorable') {
        this.undoStack.splice(idx, 1);
        unrestoredItems.push(`${snap.label}（${snap.reason}）`);
        continue;
      }
      const res = await this.undoEntryAtIndex(idx);
      if (!res.ok) {
        unrestoredItems.push(`${snap.label}（${res.message}）`);
        // If this entry is permanently non-deletable on the current host (e.g., added-shape without delete API),
        // record it as unrestored and still continue restoring earlier restorable entries in the same turn.
        if (res.unsupported) {
          this.undoStack.splice(idx, 1);
          continue;
        }
        return {
          ok: false,
          undoneCount,
          restoredItems,
          unrestoredItems,
          message: `部分回滚未完整恢复：已恢复 ${undoneCount} 项，后续回退失败（原快照已保留）：${res.message}`,
        };
      }
      restoredItems.push(snap.label);
      undoneCount += 1;
    }

    for (const ev of evictedInTurn) {
      unrestoredItems.push(`${ev.label}（快照超出上限已淘汰）`);
    }

    if (unrestoredItems.length > 0) {
      const restoredPart =
        restoredItems.length > 0
          ? `已恢复 ${restoredItems.length} 项（${restoredItems.join('、')}）`
          : '已恢复 0 项';
      return {
        ok: false,
        undoneCount,
        restoredItems,
        unrestoredItems,
        message: `回滚未完整恢复：${restoredPart}；以下 ${unrestoredItems.length} 项未能自动恢复：${unrestoredItems.join('；')}`,
      };
    }

    return {
      ok: true,
      undoneCount,
      restoredItems,
      unrestoredItems: [],
      message: undoneCount > 0 ? `已回滚本轮 ${undoneCount} 步修改` : '无可回滚记录',
    };
  }

  async undoToDepth(
    targetDepth: number,
  ): Promise<{
    ok: boolean;
    undoneCount: number;
    message: string;
    restoredItems?: string[];
    unrestoredItems?: string[];
  }> {
    const safeTarget = Math.max(0, Math.floor(targetDepth));
    let undoneCount = 0;
    const restoredItems: string[] = [];
    const unrestoredItems: string[] = [];

    while (this.undoStack.length > safeTarget) {
      const topIdx = this.undoStack.length - 1;
      const top = this.undoStack[topIdx]!;
      if (top.kind === 'non-restorable') {
        this.undoStack.pop();
        unrestoredItems.push(`${top.label}（${top.reason}）`);
        continue;
      }
      const res = await this.undoEntryAtIndex(topIdx);
      if (!res.ok) {
        unrestoredItems.push(`${top.label}（${res.message}）`);
        if (res.unsupported) {
          this.undoStack.splice(topIdx, 1);
          continue;
        }
        return {
          ok: false,
          undoneCount,
          restoredItems,
          unrestoredItems,
          message: `部分回滚未完整恢复：已恢复 ${undoneCount} 项，后续回退失败（原快照已保留）：${res.message}`,
        };
      }
      restoredItems.push(top.label);
      undoneCount += 1;
    }

    if (unrestoredItems.length > 0) {
      const restoredPart =
        restoredItems.length > 0
          ? `已恢复 ${restoredItems.length} 项（${restoredItems.join('、')}）`
          : '已恢复 0 项';
      return {
        ok: false,
        undoneCount,
        restoredItems,
        unrestoredItems,
        message: `回滚未完整恢复：${restoredPart}；以下 ${unrestoredItems.length} 项未能自动恢复：${unrestoredItems.join('；')}`,
      };
    }

    return {
      ok: true,
      undoneCount,
      restoredItems,
      unrestoredItems: [],
      message: undoneCount > 0 ? `已回滚本轮 ${undoneCount} 步修改` : '无可回滚记录',
    };
  }

  async undoLastMutation(): Promise<{ ok: boolean; message: string }> {
    if (this.undoStack.length === 0) {
      return { ok: false, message: '暂无可回退的 PPT 修改' };
    }
    const res = await this.undoEntryAtIndex(this.undoStack.length - 1);
    return { ok: res.ok, message: res.message };
  }

  private async resolveCurrentSlideIndexById(
    slideId: string | undefined,
    fallbackIndex: number,
  ): Promise<number | null> {
    if (!slideId || typeof PowerPoint === 'undefined' || !PowerPoint?.run) {
      return fallbackIndex;
    }
    try {
      return await PowerPoint.run(async (context) => {
        const slides = context.presentation.slides;
        slides.load('items/id');
        await context.sync();
        const found = slides.items.findIndex((s) => s.id === slideId);
        return found >= 0 ? found + 1 : null;
      });
    } catch {
      return fallbackIndex;
    }
  }

  private async undoEntryAtIndex(
    idx: number,
  ): Promise<{ ok: boolean; message: string; unsupported?: boolean }> {
    // Peek first; only remove after restore succeeds so host-busy errors keep snapshot intact
    const snap = this.undoStack[idx];
    if (!snap) return { ok: false, message: '暂无可回退的 PPT 修改' };
    if (snap.kind === 'non-restorable') {
      return {
        ok: false,
        message: `无法自动撤销「${snap.label}」：${snap.reason}`,
      };
    }
    const curDocId = getCurrentPptDocIdentity();
    if (snap.docId && curDocId && snap.docId !== curDocId) {
      return {
        ok: false,
        message: `检测到撤销冲突：当前演示文稿已切换（期望 ${snap.docId}，当前 ${curDocId}），已保留撤销栈未覆盖。`,
      };
    }
    if (snap.kind === 'crop-com') {
      const curIdx = await this.resolveCurrentSlideIndexById(snap.slideId, snap.slideIndex);
      if (curIdx === null) {
        return {
          ok: false,
          message: `回退裁剪失败：原幻灯片（ID: ${snap.slideId}）已不存在，已保留撤销栈`,
        };
      }
      const res = await cropPptImageComApi({
        slideIndex: curIdx,
        shapeId: snap.shapeId,
        shapeName: snap.shapeName,
        fileName: snap.fileName,
        restoreCrop: snap.previousCrop,
      });
      if (!res.ok) {
        return {
          ok: false,
          message: `回退裁剪失败：${res.error || 'COM 恢复失败'}`,
        };
      }
      this.undoStack.splice(idx, 1);
      return { ok: true, message: `已回退 ${snap.label}` };
    }
    if (snap.kind === 'notes-com') {
      const curIdx = await this.resolveCurrentSlideIndexById(snap.slideId, snap.slideIndex);
      if (curIdx === null) {
        return {
          ok: false,
          message: `回退演讲备注失败：原幻灯片（ID: ${snap.slideId}）已不存在，已保留撤销栈`,
        };
      }
      const res = await setPptNotesComApi({
        slideIndex: curIdx,
        fileName: snap.fileName,
        notes: snap.previousNotes,
        mode: 'replace',
      });
      if (!res.ok) {
        return {
          ok: false,
          message: `回退演讲备注失败：${res.error || 'COM 恢复失败'}`,
        };
      }
      this.undoStack.splice(idx, 1);
      return { ok: true, message: `已回退 ${snap.label}` };
    }
    if (snap.kind === 'zorder-com') {
      const curIdx = await this.resolveCurrentSlideIndexById(snap.slideId, snap.slideIndex);
      if (curIdx === null) {
        return {
          ok: false,
          message: `回退图层顺序失败：原幻灯片（ID: ${snap.slideId}）已不存在，已保留撤销栈`,
        };
      }
      const res = await setPptShapeZOrderComApi({
        slideIndex: curIdx,
        shapeId: snap.shapeId,
        shapeName: snap.shapeName,
        fileName: snap.fileName,
        restoreZOrderPosition: snap.previousZOrderPosition,
      });
      if (!res.ok) {
        return {
          ok: false,
          message: `回退图层顺序失败：${res.error || 'COM 恢复失败'}`,
        };
      }
      this.undoStack.splice(idx, 1);
      return { ok: true, message: `已回退 ${snap.label}` };
    }
    try {
      const outcome = await PowerPoint.run(async (context) => {
        if (snap.kind === 'added-shape') {
          const slides = context.presentation.slides;
          slides.load('items/id');
          await context.sync();
          const slide = slides.items.find((s) => s.id === snap.slideId);
          if (!slide) {
            return {
              ok: false as const,
              message: `回退新增形状失败：目标幻灯片（ID: ${snap.slideId}）已不存在`,
            };
          }
          slide.shapes.load('items/id');
          await context.sync();
          const shape = Array.isArray(slide.shapes.items)
            ? slide.shapes.items.find((sh) => sh.id === snap.shapeId)
            : undefined;
          if (!shape) {
            return {
              ok: false as const,
              message: `回退新增形状失败：形状「${snap.shapeName}」（ID: ${snap.shapeId}）已不存在`,
            };
          }
          if (typeof shape.delete !== 'function') {
            return {
              ok: false as const,
              unsupported: true,
              message: `当前 PowerPoint 宿主不支持自动删除已新增形状「${snap.shapeName}」，请手工删除或使用 Ctrl+Z`,
            };
          }
          shape.delete();
          await context.sync();
          return { ok: true as const };
        }
        if (snap.kind === 'added-slides') {
          const slides = context.presentation.slides;
          slides.load('items/id');
          await context.sync();
          const byId = new Map(slides.items.map((s) => [s.id, s]));
          const targets = snap.slideIds.map((sid) => byId.get(sid)).filter(Boolean) as PowerPoint.Slide[];
          if (targets.length === 0) {
            return {
              ok: false as const,
              message: '回退新增幻灯片失败：目标幻灯片已全部不存在',
            };
          }
          for (const slide of targets) {
            if (typeof slide.delete !== 'function') {
              return {
                ok: false as const,
                unsupported: true,
                message: '当前 PowerPoint 宿主不支持自动删除已插入幻灯片，请使用 Ctrl+Z',
              };
            }
            slide.delete();
          }
          await context.sync();
          return { ok: true as const };
        }
        if (snap.kind === 'transform') {
          const slides = context.presentation.slides;
          slides.load('items/id');
          await context.sync();
          const slide = slides.items.find((s) => s.id === snap.slideId);
          if (!slide) {
            return {
              ok: false as const,
              message: `回退位置/尺寸失败：目标幻灯片（ID: ${snap.slideId}）已不存在`,
            };
          }
          slide.shapes.load('items/id');
          await context.sync();
          const shape = Array.isArray(slide.shapes.items)
            ? slide.shapes.items.find((sh) => sh.id === snap.shapeId)
            : undefined;
          if (!shape) {
            return {
              ok: false as const,
              message: `回退位置/尺寸失败：目标形状（ID: ${snap.shapeId}）已不存在`,
            };
          }
          shape.left = snap.previousLeft;
          shape.top = snap.previousTop;
          shape.width = snap.previousWidth;
          shape.height = snap.previousHeight;
          await context.sync();
          return { ok: true as const };
        }
        if (snap.kind === 'text') {
          const curDocId = getCurrentPptDocIdentity();
          if (snap.docId && curDocId && snap.docId !== curDocId) {
            return {
              ok: false as const,
              message: `检测到撤销冲突：当前演示文稿已切换（期望 ${snap.docId}，当前 ${curDocId}），已保留撤销栈未覆盖。`,
            };
          }

          const slides = context.presentation.slides;
          slides.load('items/id');
          await context.sync();
          const slide = slides.items.find((s) => s.id === snap.slideId);
          if (!slide) {
            return {
              ok: false as const,
              message: `检测到撤销冲突：目标幻灯片（ID: ${snap.slideId}）已不存在或已被替换，已保留撤销栈未覆盖。`,
            };
          }

          slide.shapes.load('items/id,items/name');
          await context.sync();
          const shape = slide.shapes.items.find((sh) => sh.id === snap.shapeId);
          if (!shape) {
            return {
              ok: false as const,
              message: `检测到撤销冲突：目标形状「${snap.shapeName || snap.shapeId}」（ID: ${snap.shapeId}）已不存在或已被替换（同名不同 ID 不会跨对象覆盖），已保留撤销栈未覆盖。`,
            };
          }

          const canFormatFont = supportsPptApi('1.4');
          shape.textFrame.textRange.load('text');
          if (canFormatFont) {
            shape.textFrame.textRange.font.load('name,size,bold,italic,color');
          }
          await context.sync();

          const diffs: string[] = [];
          if (snap.writtenText !== undefined) {
            const expectedTxt = normalizePptTextForCompare(snap.writtenText);
            const currentTxt = normalizePptTextForCompare(shape.textFrame.textRange.text);
            if (currentTxt !== expectedTxt) {
              diffs.push(
                `文本已变更（AI 写后期望「${expectedTxt.slice(0, 40)}」，当前为「${currentTxt.slice(0, 40)}」）`,
              );
            }
          }

          if (canFormatFont) {
            const font = shape.textFrame.textRange.font;
            const fontChecks: Array<{
              field: PptFontFieldName;
              label: string;
              written: unknown;
              actual: unknown;
            }> = [
              { field: 'name', label: '字体', written: snap.writtenFontName, actual: font.name },
              { field: 'size', label: '字号', written: snap.writtenFontSize, actual: font.size },
              { field: 'bold', label: '加粗', written: snap.writtenBold, actual: font.bold },
              { field: 'italic', label: '斜体', written: snap.writtenItalic, actual: font.italic },
              { field: 'color', label: '颜色', written: snap.writtenFontColor, actual: font.color },
            ];
            for (const chk of fontChecks) {
              if (valuesDifferForPptFontField(chk.field, chk.written, chk.actual)) {
                diffs.push(
                  `${chk.label}已变更（期望 ${String(chk.written ?? '默认')}，当前 ${String(chk.actual ?? '默认')}）`,
                );
              }
            }
          }

          if (diffs.length > 0) {
            return {
              ok: false as const,
              message: `检测到撤销冲突：${snap.label} 在 AI 修改后发生手工改动或新增格式（${diffs.join('；')}），已保留当前内容及撤销栈顶未覆盖。`,
            };
          }

          shape.textFrame.textRange.text = snap.previousText;
          if (canFormatFont) {
            const font = shape.textFrame.textRange.font;
            const restoreFields = snap.changedFontFields;
            const shouldRestore = (field: PptFontFieldName) =>
              !restoreFields || restoreFields.includes(field);
            if (shouldRestore('name') && snap.previousFontName) font.name = snap.previousFontName;
            if (shouldRestore('size') && typeof snap.previousFontSize === 'number') {
              font.size = snap.previousFontSize;
            }
            if (shouldRestore('bold') && typeof snap.previousBold === 'boolean') {
              font.bold = snap.previousBold;
            }
            if (shouldRestore('italic') && typeof snap.previousItalic === 'boolean') {
              font.italic = snap.previousItalic;
            }
            if (shouldRestore('color') && snap.previousFontColor) {
              font.color = snap.previousFontColor;
            }
          }
          await context.sync();
          return { ok: true as const };
        }

        let restoredCount = 0;
        let failedCount = 0;
        const slides = context.presentation.slides;
        slides.load('items/id');
        await context.sync();
        const slideMap = new Map(slides.items.map((s) => [s.id, s]));
        for (const item of snap.items) {
          const slide = slideMap.get(item.slideId);
          if (!slide) {
            failedCount += 1;
            continue;
          }
          try {
            const shape = resolveShapeByPath(slide, item.shapeId, item.groupPath);
            let font: PowerPoint.ShapeFont;
            if (item.cell) {
              if (!supportsPptApi('1.9')) {
                failedCount += 1;
                continue;
              }
              const cell = shape.getTable().getCellOrNullObject(item.cell.row, item.cell.col);
              cell.load('isNullObject');
              await context.sync();
              if (cell.isNullObject) {
                failedCount += 1;
                continue;
              }
              font = cell.font;
            } else {
              font = shape.textFrame.textRange.font;
            }
            if (item.fontName) font.name = item.fontName;
            if (typeof item.fontSize === 'number') font.size = item.fontSize;
            if (typeof item.bold === 'boolean') font.bold = item.bold;
            if (typeof item.italic === 'boolean') font.italic = item.italic;
            if (item.fontColor) font.color = item.fontColor;
            await context.sync();
            restoredCount += 1;
          } catch {
            failedCount += 1;
          }
        }
        if (snap.items.length > 0 && restoredCount === 0) {
          return {
            ok: false as const,
            message: `回退批量字体失败：原 ${snap.items.length} 个目标均已不存在或无法恢复，已保留撤销栈`,
          };
        }
        if (failedCount > 0) {
          return {
            ok: true as const,
            partialNote: `（成功恢复 ${restoredCount}/${snap.items.length} 项，${failedCount} 项已失效跳过）`,
          };
        }
        return { ok: true as const };
      });
      if (!outcome.ok) {
        return { ok: false, unsupported: outcome.unsupported, message: outcome.message };
      }
      this.undoStack.splice(idx, 1);
      const partialNote = 'partialNote' in outcome && outcome.partialNote ? outcome.partialNote : '';
      return { ok: true, message: `已回退 ${snap.label}${partialNote}` };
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
          selectedShapes.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height');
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
                kind: 'text' as const,
              };
            }
          }

          if (selectedShapes.items.length > 0) {
            const hasPureVisual = selectedShapes.items.some((sh) =>
              PURE_VISUAL_SHAPE_TYPES.has(String(sh.type || '')),
            );

            // For text-bearing shapes (TextBox, GeometricShape with text, Callout, Placeholder),
            // preserve existing text quote behavior when non-empty text is present.
            if (!hasPureVisual) {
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
                    kind: 'text' as const,
                  };
                }
              }
            }

            // Visual / graphical objects (Image, Chart, Graphic, SmartArt, Diagram, Group,
            // Freeform, Ink, Media, Model3D, Ole, or non-text shapes such as empty GeometricShape/Line/Callout).
            const nonTextBoxShapes = selectedShapes.items.filter(
              (sh) => String(sh.type || '') !== 'TextBox',
            );
            if (nonTextBoxShapes.length > 0) {
              const targetShapes = nonTextBoxShapes;
              const primary = targetShapes[0]!;
              const primaryTypeLabel = getShapeTypeLabel(String(primary.type || ''));

              let altText = '';
              if (supportsPptApi('1.10') && targetShapes.length === 1) {
                try {
                  primary.load('altTextTitle,altTextDescription');
                  await context.sync();
                  const title = (primary.altTextTitle || '').trim();
                  const desc = (primary.altTextDescription || '').trim();
                  altText = [title, desc].filter(Boolean).join(' — ');
                } catch {
                  // optional metadata; never fail selection detection
                }
              }

              const source =
                slideNum !== null
                  ? primary.id
                    ? `ppt:slide:${slideNum}:${primary.id}`
                    : `ppt:slide:${slideNum}`
                  : 'PowerPoint 选区';

              const labelParts: string[] = [];
              if (slideNum !== null) labelParts.push(`第 ${slideNum} 页`);
              if (targetShapes.length === 1) {
                labelParts.push(primaryTypeLabel);
                if (primary.name && primary.name.trim()) labelParts.push(primary.name.trim());
              } else {
                const typeNames = Array.from(
                  new Set(targetShapes.map((s) => getShapeTypeLabel(String(s.type || '')))),
                );
                labelParts.push(`${targetShapes.length} 个${typeNames.slice(0, 2).join('/')}`);
              }
              if (fileName) labelParts.push(fileName);

              const lines: string[] = [];
              if (targetShapes.length === 1) {
                const wPt = Math.round(primary.width || 0);
                const hPt = Math.round(primary.height || 0);
                const sizePart = wPt > 0 && hPt > 0 ? `（${wPt}×${hPt} pt）` : '';
                const namePart = primary.name?.trim() ? ` · ${primary.name.trim()}` : '';
                const slidePart = slideNum !== null ? `第 ${slideNum} 页` : '当前页';
                lines.push(`[PPT ${primaryTypeLabel}] ${slidePart}${namePart}${sizePart}`);
                if (altText) {
                  lines.push(`替代文本：${altText}`);
                }
              } else {
                const slidePart = slideNum !== null ? `第 ${slideNum} 页` : '当前页';
                const summary = targetShapes
                  .slice(0, 5)
                  .map((s) => {
                    const tl = getShapeTypeLabel(String(s.type || ''));
                    return s.name?.trim() ? `${tl}(${s.name.trim()})` : tl;
                  })
                  .join('、');
                lines.push(
                  `[PPT 选中 ${targetShapes.length} 个图形对象] ${slidePart} · ${summary}${targetShapes.length > 5 ? ' 等' : ''}`,
                );
              }

              let minLeft = Number.POSITIVE_INFINITY;
              let minTop = Number.POSITIVE_INFINITY;
              let maxRight = Number.NEGATIVE_INFINITY;
              let maxBottom = Number.NEGATIVE_INFINITY;
              for (const s of targetShapes) {
                const l = Number(s.left);
                const t = Number(s.top);
                const w = Number(s.width);
                const h = Number(s.height);
                if (Number.isFinite(l) && Number.isFinite(t) && w > 0 && h > 0) {
                  minLeft = Math.min(minLeft, l);
                  minTop = Math.min(minTop, t);
                  maxRight = Math.max(maxRight, l + w);
                  maxBottom = Math.max(maxBottom, t + h);
                }
              }
              const boundsPt =
                Number.isFinite(minLeft) && maxRight > minLeft && maxBottom > minTop
                  ? {
                      left: minLeft,
                      top: minTop,
                      width: maxRight - minLeft,
                      height: maxBottom - minTop,
                    }
                  : undefined;

              return {
                source,
                label: labelParts.join(' · '),
                text: lines.join('\n'),
                kind: 'visual' as const,
                boundsPt,
              };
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
                kind: 'text',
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

  async captureSelectionImages(quote: SelectionQuote): Promise<AttachmentItem[]> {
    if (quote.kind !== 'visual') {
      return [];
    }

    const match = /^ppt:slide:(\d+)(?::(.+))?$/.exec(quote.source || '');
    let slideNum = match ? Number.parseInt(match[1]!, 10) : null;
    const targetShapeId = match?.[2] || null;

    interface TargetMeta {
      id: string;
      name: string;
      type: string;
      left: number;
      top: number;
      width: number;
      height: number;
      level: number;
    }

    const hasApi110 = supportsPptApi('1.10');
    const hasApi18 = supportsPptApi('1.8');
    const hasApi15 = supportsPptApi('1.5');
    const hasApi14 = supportsPptApi('1.4');
    if (!hasApi14) return [];

    let targetMetas: TargetMeta[] = [];
    let tier1Results: AttachmentItem[] = [];
    const capturedShapeIds = new Set<string>();
    let slidePngBase64 = '';

    try {
      await PowerPoint.run(async (context) => {
        const slides = context.presentation.slides;
        slides.load('items/id');
        const selectedSlides = hasApi15 ? context.presentation.getSelectedSlides() : null;
        if (selectedSlides) selectedSlides.load('items/id');
        const selectedShapes = context.presentation.getSelectedShapes();
        selectedShapes.load(
          hasApi18
            ? 'items/id,items/name,items/type,items/left,items/top,items/width,items/height,items/level'
            : 'items/id,items/name,items/type,items/left,items/top,items/width,items/height',
        );
        await context.sync();

        if (slideNum === null && selectedSlides?.items?.[0]?.id) {
          const idx = slides.items.findIndex((s) => s.id === selectedSlides.items[0]!.id);
          if (idx >= 0) slideNum = idx + 1;
        }

        const activeSlide =
          slideNum !== null && slideNum >= 1 ? slides.items[slideNum - 1] : slides.items[0];

        let targets: PowerPoint.Shape[] = [];
        const selectedMatchesTarget =
          !targetShapeId || selectedShapes.items.some((s) => s.id === targetShapeId);

        if (selectedShapes.items.length > 0 && selectedMatchesTarget) {
          targets = selectedShapes.items
            .filter((s) => String(s.type || '') !== 'TextBox')
            .slice(0, 3);
        } else if (activeSlide && targetShapeId) {
          const byId = activeSlide.shapes.getItemOrNullObject(targetShapeId);
          byId.load(
            hasApi18
              ? 'isNullObject,id,name,type,left,top,width,height,level'
              : 'isNullObject,id,name,type,left,top,width,height',
          );
          await context.sync();
          if (!byId.isNullObject) {
            targets = [byId];
          }
        }

        if (targets.length === 0 && selectedShapes.items.length > 0) {
          targets = selectedShapes.items.slice(0, 3);
        }

        targetMetas = targets.map((sh) => ({
          id: String(sh.id || ''),
          name: String(sh.name || ''),
          type: String(sh.type || ''),
          left: Number(sh.left || 0),
          top: Number(sh.top || 0),
          width: Number(sh.width || 0),
          height: Number(sh.height || 0),
          level: hasApi18 ? Number((sh as PowerPoint.Shape).level || 0) : 0,
        }));

        // Tier 1: PowerPointApi 1.10+ direct Shape.getImageAsBase64
        if (hasApi110) {
          for (const sh of targets) {
            try {
              let imgResult: OfficeExtension.ClientResult<string>;
              try {
                imgResult = sh.getImageAsBase64(
                  buildShapeImageOptions(sh.width || 0, sh.height || 0),
                );
                await context.sync();
              } catch {
                imgResult = sh.getImageAsBase64();
                await context.sync();
              }
              const base64 = stripDataUrlPrefix(imgResult.value || '');
              if (!base64) continue;
              const slidePrefix = slideNum !== null ? `s${slideNum}-` : '';
              const safeName = sanitizeImageFileName(
                sh.name || getShapeTypeLabel(String(sh.type || '')),
              );
                tier1Results.push({
                  id: `att_ppt_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
                  name: `ppt-${slidePrefix}${safeName}.png`,
                  mimeType: 'image/png',
                  dataBase64: base64,
                  sizeBytes: estimateBase64Bytes(base64),
                });
                capturedShapeIds.add(String(sh.id || ''));
            } catch {
              // Fall through to Tier 2/3 below
            }
          }
        }

        // If Tier 1 didn't capture all targets and Tier 2 (PowerPointApi 1.8+) is available,
        // render the full slide once so we can crop each shape cleanly via canvas.
        if (tier1Results.length < targets.length && hasApi18 && activeSlide) {
          try {
            const slideImgRes = activeSlide.getImageAsBase64({ width: 1600 });
            await context.sync();
            slidePngBase64 = stripDataUrlPrefix(slideImgRes.value || '');
          } catch {
            slidePngBase64 = '';
          }
        }
      });
    } catch {
      // Continue to Tier 3 OOXML extraction if we have slideNum + targetShapeId
    }

    if (tier1Results.length > 0 && tier1Results.length >= targetMetas.length) {
      return tier1Results;
    }

    const slidePrefix = slideNum !== null ? `s${slideNum}-` : '';
    const collected: AttachmentItem[] = [...tier1Results];

    // Tier 2: PowerPointApi 1.8+ Slide.getImageAsBase64 + canvas crop to shape bounding box
    if (slidePngBase64 && targetMetas.length > 0) {
      const slideImg = await loadHtmlImage(`data:image/png;base64,${slidePngBase64}`);
      if (slideImg && slideImg.naturalWidth > 0 && slideImg.naturalHeight > 0) {
        let slideSize = inferSlideSizePtFromRatio(
          slideImg.naturalWidth,
          slideImg.naturalHeight,
          this.cachedTheme,
        );
        if (!slideSize) {
          const theme = await this.resolveTheme();
          if (theme && theme.slideWidthInches > 0 && theme.slideHeightInches > 0) {
            slideSize = {
              widthPt: theme.slideWidthInches * 72,
              heightPt: theme.slideHeightInches * 72,
            };
          }
        }

        if (slideSize && slideSize.widthPt > 0 && slideSize.heightPt > 0) {
          for (const meta of targetMetas) {
            const safeName = sanitizeImageFileName(meta.name || getShapeTypeLabel(meta.type));
            const fileName = `ppt-${slidePrefix}${safeName}.png`;
            if (capturedShapeIds.has(meta.id)) continue;
            // Skip Tier 2 crop for nested group children (left/top may be group-relative);
            // Tier 3 extracts the raw embedded media accurately.
            if (meta.level > 0 && meta.type === 'Image') continue;
            if (meta.width <= 0 || meta.height <= 0) continue;

            const normBox = {
              left: Math.max(0, meta.left / slideSize.widthPt),
              top: Math.max(0, meta.top / slideSize.heightPt),
              right: Math.max(0, 1 - (meta.left + meta.width) / slideSize.widthPt),
              bottom: Math.max(0, 1 - (meta.top + meta.height) / slideSize.heightPt),
            };
            if (normBox.left + normBox.right >= 0.999 || normBox.top + normBox.bottom >= 0.999) {
              continue;
            }
            const cropped = await cropImageRegionToPng(slidePngBase64, 'image/png', normBox, 4, 1024);
            if (cropped) {
              collected.push({
                id: `att_ppt_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
                name: fileName,
                mimeType: cropped.mimeType,
                dataBase64: cropped.dataBase64,
                sizeBytes: estimateBase64Bytes(cropped.dataBase64),
              });
              capturedShapeIds.add(meta.id);
            }
          }
        }
      }
    }

    // Tier 3: Universal OOXML media extraction via getFileAsync + server JSZip parser
    // (works even on older PowerPoint versions without PowerPointApi 1.8 / 1.10)
    const fallbackTargets: Array<{ id?: string; name?: string; type?: string }> =
      targetMetas.length > 0
        ? targetMetas.filter((meta) => !capturedShapeIds.has(meta.id))
        : targetShapeId
          ? [{ id: targetShapeId }]
          : [];

    if (fallbackTargets.length > 0 && slideNum !== null && slideNum >= 1) {
      try {
        const base64Pptx = await readCurrentPptxBase64();
        if (base64Pptx) {
          for (const meta of fallbackTargets) {
            try {
              const extracted = await extractPptShapeImageApi({
                base64Pptx,
                slideIndex: slideNum,
                shapeId: meta.id,
                shapeName: meta.name,
              });
              if (!extracted) continue;
              const safeName = sanitizeImageFileName(
                meta.name || getShapeTypeLabel(meta.type) || extracted.fileName.replace(/\.[^.]+$/, ''),
              );
              const att = await normalizeExtractedImageToAttachment(
                extracted,
                `ppt-${slidePrefix}${safeName}`,
              );
              if (att) {
                collected.push(att);
              }
            } catch {
              // continue trying remaining targets
            }
          }
        }
      } catch {
        // ignore getFileAsync failure if host forbids file read
      }
    }

    if (collected.length === 0) {
      console.warn(
        `[ppt-bubble] 未能导出选区图片 (api1.10=${hasApi110}, api1.8=${hasApi18}, slide=${slideNum}, shape=${targetShapeId})`,
      );
    }

    return collected;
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
      '1. **就地微调优先**：如果用户只是修改现有页面的文案或排版，先调 `ppt_read_slide` 获取 `shapeId`，再用 `ppt_update_shape_text` 精准就地改写（支持 `fontName`、`fontSize`、`bold`、`italic`、`fontColor`），不破坏原有母版。',
      '2. **批量修改字体**：如果用户要求把某几页或整套 PPT 的字体改为指定字体（如「微软雅黑」/ `Microsoft YaHei`），直接调用 `ppt_apply_font`（无需重写原文，自动覆盖文本框、几何形状、组合形状与表格单元格并支持撤销）。注意：Office.js 暂不支持直接改写母版 XML 的 `fontScheme`，请直接通过 `ppt_apply_font` 把字体批量应用到目标页面的文字上，不要声称无法修改文字字体。',
      '3. **新建汇报页/图表页用原生合成引擎**：需要新增含图表、KPI 指标卡片、表格、双栏对比的高审美幻灯片时，直接调用 `ppt_generate_native_slides`——它会自动解析当前 PPT 的母版主题色板、字体与尺寸，生成 100% 原生可编辑的 PowerPoint 对象与图表！',
      '4. **AI 绘图与插图**：用户要求画图、插画、配图或把图片放到 PPT 时，直接调用 `ppt_insert_image`（若本轮已直接生成了图片，可省略 `imageId`/`prompt` 自动贴入当前页；否则传入清晰的 `prompt`、`aspectRatio` 与 `background`）。如需流程图、架构图、时序图等结构化图表，优先调用 `ppt_insert_diagram`（支持 Mermaid / SVG 本地高清转图）。严禁用基础几何形状拼凑复杂插画，也不要只改文字而漏掉插图。',
      '5. **图片裁剪**：用户要求裁掉图片空白边框、去白边/透明边或按比例裁剪现有图片时，直接调用 `ppt_crop_image`（Windows 桌面版默认执行原生无损裁剪 `PictureFormat.Crop`，保留画质、动画与层级）。不要声称无法裁剪图片。',
      '6. **视觉自检闭环**：新建页面、批量调整排版、移动缩放元素（`ppt_move_resize_shape`）或插图裁剪后，可调用 `ppt_render_slide` 导出当前页 PNG 亲自目视检查文字是否溢出、元素是否重叠遮挡、对齐与对比度是否美观，如有问题立即修正。',
      '7. **演讲者备注**：需要查看或撰写/修改已有幻灯片的演讲备注时，直接调用 `ppt_read_notes` 与 `ppt_set_notes`（支持撤销）。',
      '8. **表达原则**：标题坚持「结论先行（Action Title）」，每页要点控制在 3~5 条且凝练易读，避免文字堆砌。',
      '9. **可点击页码引用**：提及特定幻灯片时请使用 `[[ppt:slide:3|第3页]]` 格式（页码从 1 开始）。',
    ].join('\n');
  }

  getTools(): ToolDefinition[] {
    return PPT_TOOLS;
  }

  validateToolCall(
    call: ToolCallRequest,
  ):
    | { ok: true; normalizedCall?: ToolCallRequest; preview?: string }
    | { ok: false; error: string } {
    const a = call.args || {};
    if (call.name === 'ppt_apply_font') {
      if (a.slideIndices !== undefined) {
        if (
          !Array.isArray(a.slideIndices) ||
          a.slideIndices.length === 0 ||
          a.slideIndices.some(
            (n) => typeof n !== 'number' || !Number.isSafeInteger(n) || n < 1,
          )
        ) {
          return {
            ok: false,
            error: `无效的 slideIndices 参数（${JSON.stringify(a.slideIndices)}），必须为 >= 1 的正整数非空数组，不会自动扩展为整套幻灯片。`,
          };
        }
      }
    }
    if (call.name === 'ppt_delete_slide') {
      if (
        typeof a.slideIndex !== 'number' ||
        !Number.isSafeInteger(a.slideIndex) ||
        a.slideIndex < 1
      ) {
        return { ok: false, error: 'slideIndex 必须是 >= 1 的正整数' };
      }
    }
    if (call.name === 'ppt_update_shape_text') {
      if (typeof a.shapeId !== 'string' || !a.shapeId.trim()) {
        return { ok: false, error: 'shapeId 不能为空' };
      }
      if (typeof a.text !== 'string') {
        return { ok: false, error: '缺少必填参数 text（必须为字符串，禁止缺省清空形状文本）' };
      }
    }
    if (
      [
        'ppt_update_shape_text',
        'ppt_delete_shape',
        'ppt_add_shape',
        'ppt_add_table',
        'ppt_move_resize_shape',
        'ppt_set_notes',
      ].includes(call.name) &&
      a.slideIndex !== undefined
    ) {
      if (
        typeof a.slideIndex !== 'number' ||
        !Number.isSafeInteger(a.slideIndex) ||
        a.slideIndex < 1
      ) {
        return { ok: false, error: `无效的 slideIndex=${String(a.slideIndex)}，必须为 >= 1 的正整数` };
      }
    }

    return { ok: true };
  }

  async captureTargetLock(call?: ToolCallRequest): Promise<HostTargetLock | null> {
    if (typeof PowerPoint === 'undefined' || !PowerPoint?.run) {
      return null;
    }
    const a = call?.args || {};
    const docKey = getOfficeDocumentFileName() || 'presentation';

    try {
      if (call?.name === 'ppt_apply_font') {
        const hasIndices = a.slideIndices !== undefined;
        const requested = hasIndices ? (a.slideIndices as number[]) : undefined;
        const bound = await PowerPoint.run(async (context) => {
          const slides = context.presentation.slides;
          slides.load('items/id');
          await context.sync();
          if (slides.items.length === 0) {
            throw new Error('当前演示文稿没有任何幻灯片');
          }
          const indices = requested
            ? Array.from(new Set(requested)).sort((x, y) => x - y)
            : slides.items.map((_, i) => i + 1);
          const outOfRange = indices.filter((idx) => idx < 1 || idx > slides.items.length);
          if (outOfRange.length > 0) {
            throw new Error(`页码超出范围：${outOfRange.join(', ')}（共 ${slides.items.length} 页）`);
          }
          return indices.map((idx) => ({
            slideIndex: idx,
            slideId: slides.items[idx - 1]!.id,
          }));
        });
        return {
          targetId: `${docKey}::${bound.map((b) => b.slideId).join(',')}`,
          version: bound.map((b) => `${b.slideIndex}:${b.slideId}`).join(','),
          label: `${bound.length} 页幻灯片`,
          meta: { kind: 'slides_batch', docKey, slides: bound },
        };
      }

      if (call?.name === 'ppt_generate_native_slides') {
        const afterIdx = typeof a.afterSlideIndex === 'number' ? a.afterSlideIndex : undefined;
        const bound = await PowerPoint.run(async (context) => {
          const slides = context.presentation.slides;
          slides.load('items/id');
          await context.sync();
          const anchor =
            afterIdx !== undefined && afterIdx >= 1 ? slides.items[afterIdx - 1]?.id : undefined;
          return { totalSlides: slides.items.length, afterSlideIndex: afterIdx, anchorSlideId: anchor };
        });
        return {
          targetId: `${docKey}::deck`,
          version: `${bound.totalSlides}:${bound.anchorSlideId || ''}`,
          label: docKey,
          meta: { kind: 'deck', docKey, ...bound },
        };
      }

      const reqIdx = typeof a.slideIndex === 'number' ? a.slideIndex : undefined;
      const reqShapeId =
        typeof a.shapeId === 'string' && a.shapeId.trim() ? a.shapeId.trim() : undefined;
      const resolved = await PowerPoint.run(async (context) => {
        const { slide, slideIndex, slideId } = await this.resolveTargetSlide(context, reqIdx);
        if (reqShapeId) {
          const sh = slide.shapes.getItem(reqShapeId);
          sh.load('id,name');
          await context.sync();
        }
        return { slideIndex, slideId };
      });
      return {
        targetId: `${docKey}::${resolved.slideId}${reqShapeId ? `::${reqShapeId}` : ''}`,
        version: `${resolved.slideIndex}:${resolved.slideId}`,
        label: `第 ${resolved.slideIndex} 页 (${resolved.slideId})`,
        ...(reqIdx === undefined && !a.insertAsNewSlide
          ? { frozenArgs: { slideIndex: resolved.slideIndex } }
          : {}),
        meta: {
          kind: 'slide',
          docKey,
          slideIndex: resolved.slideIndex,
          slideId: resolved.slideId,
          shapeId: reqShapeId,
        },
      };
    } catch (err) {
      throw err instanceof Error ? err : new Error(String(err));
    }
  }

  async verifyTargetLock(
    lock: HostTargetLock,
    _call?: ToolCallRequest,
  ): Promise<{ ok: true } | { ok: false; reason: string }> {
    const meta = lock.meta || {};
    const expectedDocKey = typeof meta.docKey === 'string' ? meta.docKey : '';
    const currentDocKey = getOfficeDocumentFileName() || 'presentation';
    if (expectedDocKey && currentDocKey !== expectedDocKey) {
      return {
        ok: false,
        reason: `审批期间目标演示文稿已从「${expectedDocKey}」切换为「${currentDocKey}」`,
      };
    }
    if (typeof PowerPoint === 'undefined' || !PowerPoint?.run) {
      return { ok: false, reason: 'PowerPoint 宿主不可用' };
    }

    if (meta.kind === 'slide') {
      const slideIndex = Number(meta.slideIndex);
      const slideId = String(meta.slideId || '');
      const shapeId = typeof meta.shapeId === 'string' ? meta.shapeId : undefined;
      return PowerPoint.run(async (context) => {
        const slides = context.presentation.slides;
        slides.load('items/id');
        await context.sync();
        const atIndex = slides.items[slideIndex - 1];
        if (!atIndex || atIndex.id !== slideId) {
          return {
            ok: false as const,
            reason: `审批期间第 ${slideIndex} 页已发生变化（原锁定 ID=${slideId}，当前位置为 ${atIndex ? `ID=${atIndex.id}` : '不存在'}）`,
          };
        }
        if (shapeId) {
          try {
            const sh = atIndex.shapes.getItem(shapeId);
            sh.load('id');
            await context.sync();
          } catch {
            return {
              ok: false as const,
              reason: `审批期间目标形状 ${shapeId} 在第 ${slideIndex} 页（${slideId}）中已不存在`,
            };
          }
        }
        return { ok: true as const };
      });
    }

    if (meta.kind === 'slides_batch') {
      const expectedSlides = Array.isArray(meta.slides)
        ? (meta.slides as Array<{ slideIndex: number; slideId: string }>)
        : [];
      return PowerPoint.run(async (context) => {
        const slides = context.presentation.slides;
        slides.load('items/id');
        await context.sync();
        for (const item of expectedSlides) {
          const cur = slides.items[item.slideIndex - 1];
          if (!cur || cur.id !== item.slideId) {
            return {
              ok: false as const,
              reason: `审批期间幻灯片顺序已变化（第 ${item.slideIndex} 页原为 ${item.slideId}，当前为 ${cur ? cur.id : '不存在'}）`,
            };
          }
        }
        return { ok: true as const };
      });
    }

    if (meta.kind === 'deck') {
      const expectedTotal = typeof meta.totalSlides === 'number' ? meta.totalSlides : undefined;
      const afterIdx = typeof meta.afterSlideIndex === 'number' ? meta.afterSlideIndex : undefined;
      const anchorSlideId =
        typeof meta.anchorSlideId === 'string' && meta.anchorSlideId ? meta.anchorSlideId : undefined;
      return PowerPoint.run(async (context) => {
        const slides = context.presentation.slides;
        slides.load('items/id');
        await context.sync();
        if (expectedTotal !== undefined && slides.items.length !== expectedTotal) {
          return {
            ok: false as const,
            reason: `审批期间幻灯片总数已变化（原 ${expectedTotal} 页，现 ${slides.items.length} 页），已暂停插入`,
          };
        }
        if (anchorSlideId && afterIdx !== undefined && afterIdx >= 1) {
          const cur = slides.items[afterIdx - 1];
          if (!cur || cur.id !== anchorSlideId) {
            return {
              ok: false as const,
              reason: `审批期间插入锚点第 ${afterIdx} 页已变化（原 ID=${anchorSlideId}，当前为 ${cur ? cur.id : '不存在'}）`,
            };
          }
        }
        return { ok: true as const };
      });
    }

    return { ok: true };
  }

  async prepareActionPreview(
    call: ToolCallRequest,
    targetLock?: HostTargetLock | null,
  ): Promise<string | null> {
    const base = this.describeActionPreview(call);
    const meta = targetLock?.meta;
    if (meta?.kind === 'slide' && typeof meta.slideId === 'string') {
      return `[第 ${String(meta.slideIndex)} 页 · ID:${meta.slideId}] ${base}`;
    }
    return base;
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
      case 'ppt_apply_font': {
        const fontLabel = String(a.fontName || '').trim() || '目标字体';
        const pages = Array.isArray(a.slideIndices) && a.slideIndices.length > 0
          ? `第 ${a.slideIndices.join('、')} 页`
          : '整套 PPT ';
        return `将${pages}文字字体修改为「${fontLabel}」`;
      }
      case 'ppt_add_shape':
        return `在第 ${String(a.slideIndex || '当前')} 页添加原生形状 (${String(a.shapeKind || 'textBox')})`;
      case 'ppt_add_table':
        return `在第 ${String(a.slideIndex || '当前')} 页插入原生表格`;
      case 'ppt_delete_shape':
        return `删除第 ${String(a.slideIndex)} 页形状 (${String(a.shapeId || '')})（插件不可自动恢复）`;
      case 'ppt_generate_native_slides': {
        const count = Array.isArray(a.slides) ? a.slides.length : 0;
        return `按母版配色生成并插入 ${count} 页原生幻灯片`;
      }
      case 'ppt_delete_slide':
        return `删除第 ${String(a.slideIndex)} 页幻灯片（插件不可自动恢复，请谨慎确认）`;
      case 'ppt_insert_image': {
        const target = a.insertAsNewSlide
          ? '新建图片页'
          : `第 ${String(a.slideIndex || '当前')} 页`;
        const action = typeof a.prompt === 'string' && a.prompt.trim() && !a.imageId
          ? '生成/插入图片到'
          : '插入图片到';
        return `${action}${target}`;
      }
      case 'ppt_crop_image': {
        const target = a.slideIndex ? `第 ${String(a.slideIndex)} 页` : '当前页';
        const modeLabel = a.mode === 'manual' ? '按比例裁剪' : '自动裁掉空白边框';
        return `${modeLabel}：${target}${a.shapeId ? ` (${String(a.shapeId)})` : '选中图片'}`;
      }
      case 'ppt_render_slide':
        return a.slideIndex ? `渲染第 ${String(a.slideIndex)} 页预览截图` : '渲染当前页预览截图';
      case 'ppt_read_notes':
        return a.slideIndex ? `读取第 ${String(a.slideIndex)} 页演讲备注` : '读取当前页演讲备注';
      case 'ppt_set_notes':
        return `${a.mode === 'append' ? '追加' : '写入'}第 ${String(a.slideIndex || '当前')} 页演讲备注`;
      case 'ppt_move_resize_shape':
        return `调整第 ${String(a.slideIndex || '当前')} 页形状位置/尺寸/层级 (${String(a.shapeId || '')})`;
      case 'ppt_insert_diagram':
        return `渲染并插入 ${a.format === 'svg' ? 'SVG' : 'Mermaid'} 图表到${a.insertAsNewSlide ? '新页面' : `第 ${String(a.slideIndex || '当前')} 页`}`;
      default:
        return call.name;
    }
  }

  async executeTool(
    call: ToolCallRequest,
    execContext?: ToolExecutionContext,
  ): Promise<ToolCallResult> {
    const turnId = this.resolveCallTurnId(call.id, execContext);
    try {
      switch (call.name) {
        case 'ppt_get_deck_overview':
          return await this.execGetDeckOverview(call);
        case 'ppt_read_slide':
          return await this.execReadSlide(call);
        case 'ppt_update_shape_text':
          return await this.execUpdateShapeText(call, turnId);
        case 'ppt_apply_font':
          return await this.execApplyFont(call, turnId);
        case 'ppt_add_shape':
          return await this.execAddShape(call, turnId);
        case 'ppt_add_table':
          return await this.execAddTable(call, turnId);
        case 'ppt_delete_shape':
          return await this.execDeleteShape(call, turnId);
        case 'ppt_generate_native_slides':
          return await this.execGenerateNativeSlides(call, turnId);
        case 'ppt_delete_slide':
          return await this.execDeleteSlide(call, turnId);
        case 'ppt_insert_image':
          return await this.execInsertImage(call, execContext, turnId);
        case 'ppt_crop_image':
          return await this.execCropImage(call, turnId);
        case 'ppt_render_slide':
          return await this.execRenderSlide(call);
        case 'ppt_read_notes':
          return await this.execReadNotes(call);
        case 'ppt_set_notes':
          return await this.execSetNotes(call, turnId);
        case 'ppt_move_resize_shape':
          return await this.execMoveResizeShape(call, turnId);
        case 'ppt_insert_diagram':
          return await this.execInsertDiagram(call, execContext, turnId);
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

  private async execUpdateShapeText(call: ToolCallRequest, turnId?: string): Promise<ToolCallResult> {
    const validation = this.validateToolCall(call);
    if (!validation.ok) {
      return { callId: call.id, name: call.name, ok: false, error: validation.error };
    }
    const slideIndex = Number(call.args.slideIndex);
    const shapeId = String(call.args.shapeId || '').trim();
    const text = call.args.text as string;

    const fontName =
      typeof call.args.fontName === 'string' && call.args.fontName.trim()
        ? call.args.fontName.trim()
        : undefined;
    const fontSize =
      typeof call.args.fontSize === 'number' && Number.isFinite(call.args.fontSize)
        ? call.args.fontSize
        : undefined;
    const bold = typeof call.args.bold === 'boolean' ? call.args.bold : undefined;
    const italic = typeof call.args.italic === 'boolean' ? call.args.italic : undefined;
    const fontColor =
      typeof call.args.fontColor === 'string' && call.args.fontColor.trim()
        ? call.args.fontColor.trim()
        : undefined;

    const changedFontFields: PptFontFieldName[] = [];
    if (fontName !== undefined) changedFontFields.push('name');
    if (fontSize !== undefined) changedFontFields.push('size');
    if (bold !== undefined) changedFontFields.push('bold');
    if (italic !== undefined) changedFontFields.push('italic');
    if (fontColor !== undefined) changedFontFields.push('color');

    const out = await PowerPoint.run(async (context) => {
      const { slide, slideIndex: resolvedIdx, slideId } = await this.resolveTargetSlide(
        context,
        Number.isFinite(slideIndex) ? slideIndex : undefined,
      );
      const shape = slide.shapes.getItem(shapeId);
      shape.load('name');
      shape.textFrame.textRange.load('text');
      const canFormatFont = supportsPptApi('1.4');
      if (canFormatFont) {
        shape.textFrame.textRange.font.load('name,size,bold,italic,color');
      }
      await context.sync();

      const prevText = shape.textFrame.textRange.text;
      const prevFontName = canFormatFont ? shape.textFrame.textRange.font.name : undefined;
      const prevFontSize = canFormatFont ? shape.textFrame.textRange.font.size : undefined;
      const prevBold = canFormatFont ? shape.textFrame.textRange.font.bold : undefined;
      const prevItalic = canFormatFont ? shape.textFrame.textRange.font.italic : undefined;
      const prevFontColor = canFormatFont ? shape.textFrame.textRange.font.color : undefined;

      shape.textFrame.textRange.text = text;
      if (canFormatFont) {
        applyFontPatch(shape.textFrame.textRange.font, {
          fontName,
          fontSize,
          bold,
          italic,
          fontColor,
        });
      }
      await context.sync();

      // Read back actual post-write text & font state for conflict-safe undo
      let writtenText = text;
      let writtenFontName = fontName ?? prevFontName;
      let writtenFontSize = fontSize ?? prevFontSize;
      let writtenBold = bold ?? prevBold;
      let writtenItalic = italic ?? prevItalic;
      let writtenFontColor = fontColor ?? prevFontColor;
      try {
        shape.textFrame.textRange.load('text');
        if (canFormatFont) {
          shape.textFrame.textRange.font.load('name,size,bold,italic,color');
        }
        await context.sync();
        if (typeof shape.textFrame.textRange.text === 'string') {
          writtenText = shape.textFrame.textRange.text;
        }
        if (canFormatFont) {
          writtenFontName = shape.textFrame.textRange.font.name;
          writtenFontSize = shape.textFrame.textRange.font.size;
          writtenBold = shape.textFrame.textRange.font.bold;
          writtenItalic = shape.textFrame.textRange.font.italic;
          writtenFontColor = shape.textFrame.textRange.font.color;
        }
      } catch {
        // Fallback to intended post-write values if readback fails
      }

      // Save undo snapshot after sync succeeds
      this.pushUndo(
        {
          kind: 'text',
          slideId,
          shapeId,
          shapeName: shape.name,
          previousText: prevText,
          writtenText,
          changedFontFields,
          previousFontName: prevFontName,
          previousFontSize: prevFontSize,
          previousBold: prevBold,
          previousItalic: prevItalic,
          previousFontColor: prevFontColor,
          writtenFontName,
          writtenFontSize,
          writtenBold,
          writtenItalic,
          writtenFontColor,
          label: `第 ${resolvedIdx} 页「${shape.name}」`,
        },
        turnId,
      );
      return { slideIndex: resolvedIdx, shapeId, shapeName: shape.name };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已更新第 ${out.slideIndex} 页「${out.shapeName}」${fontName ? `（字体：${fontName}）` : ''}`,
      output: out,
    };
  }

  private async execApplyFont(call: ToolCallRequest, turnId?: string): Promise<ToolCallResult> {
    if (!supportsPptApi('1.4')) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: '当前 PowerPoint 版本不支持 PowerPointApi 1.4 字体修改接口。',
      };
    }

    const validation = this.validateToolCall(call);
    if (!validation.ok) {
      return { callId: call.id, name: call.name, ok: false, error: validation.error };
    }

    const fontName = String(call.args.fontName || '').trim();
    if (!fontName) {
      return { callId: call.id, name: call.name, ok: false, error: 'fontName 不能为空' };
    }

    const fontSize =
      typeof call.args.fontSize === 'number' && Number.isFinite(call.args.fontSize)
        ? call.args.fontSize
        : undefined;
    const bold = typeof call.args.bold === 'boolean' ? call.args.bold : undefined;
    const italic = typeof call.args.italic === 'boolean' ? call.args.italic : undefined;
    const fontColor =
      typeof call.args.fontColor === 'string' && call.args.fontColor.trim()
        ? call.args.fontColor.trim()
        : undefined;
    const includeTables = call.args.includeTables !== false;
    const includeGroups = call.args.includeGroups !== false;

    const hasExplicitSlideIndices = call.args.slideIndices !== undefined;
    const requestedIndices = hasExplicitSlideIndices
      ? Array.from(new Set((call.args.slideIndices as number[]).map(Number))).sort((a, b) => a - b)
      : [];
    const requestedShapeIds = Array.isArray(call.args.shapeIds)
      ? new Set(
          call.args.shapeIds
            .map((id) => String(id || '').trim())
            .filter(Boolean),
        )
      : null;

    const patch = { fontName, fontSize, bold, italic, fontColor };
    const canGroups = includeGroups && supportsPptApi('1.8');
    const canTables = includeTables && supportsPptApi('1.9');

    const result = await PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      slides.load('items/id');
      await context.sync();

      if (slides.items.length === 0) {
        throw new Error('当前演示文稿没有任何幻灯片');
      }

      const targetIndices = hasExplicitSlideIndices
        ? requestedIndices
        : slides.items.map((_, i) => i + 1);

      const invalid = targetIndices.filter((idx) => idx < 1 || idx > slides.items.length);
      if (invalid.length > 0) {
        throw new Error(`页码超出范围：${invalid.join(', ')}（共 ${slides.items.length} 页）`);
      }

      const undoItems: PptFontPatchSnapshot[] = [];
      let updatedShapes = 0;
      let updatedTableCells = 0;
      let skippedTablesCount = 0;
      const slideStats: Array<{ slideIndex: number; updatedShapes: number; updatedTableCells: number }> = [];

      const processShapes = async (
        slideId: string,
        collection: PowerPoint.ShapeCollection | PowerPoint.ShapeScopedCollection,
        groupPath: string[],
        filterIds: Set<string> | null,
      ): Promise<{ shapes: number; cells: number; skippedTables: number }> => {
        collection.load('items/id,items/name,items/type');
        await context.sync();

        const candidates = filterIds
          ? collection.items.filter((sh) => filterIds.has(sh.id))
          : collection.items;

        let localShapes = 0;
        let localCells = 0;
        let localSkippedTables = 0;

        const textCandidates: PowerPoint.Shape[] = [];
        const groupCandidates: PowerPoint.Shape[] = [];
        const tableCandidates: PowerPoint.Shape[] = [];

        for (const sh of candidates) {
          const t = String(sh.type).toLowerCase();
          if (t === 'group') {
            if (canGroups) groupCandidates.push(sh);
          } else if (t === 'table') {
            if (canTables) tableCandidates.push(sh);
            else if (includeTables) localSkippedTables += 1;
          } else if (!isNonTextShapeType(t)) {
            textCandidates.push(sh);
          }
        }

        if (textCandidates.length > 0) {
          for (const sh of textCandidates) {
            try {
              sh.textFrame.load('hasText');
            } catch {
              // ignore non-text shape
            }
          }
          await context.sync().catch(() => {});

          const withText: PowerPoint.Shape[] = [];
          for (const sh of textCandidates) {
            try {
              if (sh.textFrame && sh.textFrame.hasText) {
                sh.textFrame.textRange.font.load('name,size,bold,italic,color');
                withText.push(sh);
              }
            } catch {
              // ignore
            }
          }

          if (withText.length > 0) {
            await context.sync().catch(() => {});
            for (const sh of withText) {
              try {
                const font = sh.textFrame.textRange.font;
                undoItems.push({
                  slideId,
                  shapeId: sh.id,
                  ...(groupPath.length > 0 ? { groupPath: [...groupPath] } : {}),
                  fontName: font.name,
                  ...(fontSize !== undefined ? { fontSize: font.size } : {}),
                  ...(bold !== undefined ? { bold: font.bold } : {}),
                  ...(italic !== undefined ? { italic: font.italic } : {}),
                  ...(fontColor !== undefined ? { fontColor: font.color } : {}),
                });
                applyFontPatch(font, patch);
                localShapes += 1;
              } catch {
                // ignore locked/read-only shapes
              }
            }
            await context.sync();
          }
        }

        for (const tblShape of tableCandidates) {
          try {
            const table = tblShape.getTable();
            table.load('rowCount,columnCount');
            await context.sync();

            const cellsToUpdate: Array<{ row: number; col: number; cell: PowerPoint.TableCell }> = [];
            for (let r = 0; r < table.rowCount; r += 1) {
              for (let c = 0; c < table.columnCount; c += 1) {
                const cell = table.getCellOrNullObject(r, c);
                cell.load('isNullObject,text');
                cellsToUpdate.push({ row: r, col: c, cell });
              }
            }
            await context.sync();

            const validCells = cellsToUpdate.filter((entry) => !entry.cell.isNullObject);
            for (const entry of validCells) {
              entry.cell.font.load('name,size,bold,italic,color');
            }
            if (validCells.length > 0) {
              await context.sync();
              for (const entry of validCells) {
                const font = entry.cell.font;
                undoItems.push({
                  slideId,
                  shapeId: tblShape.id,
                  ...(groupPath.length > 0 ? { groupPath: [...groupPath] } : {}),
                  cell: { row: entry.row, col: entry.col },
                  fontName: font.name,
                  ...(fontSize !== undefined ? { fontSize: font.size } : {}),
                  ...(bold !== undefined ? { bold: font.bold } : {}),
                  ...(italic !== undefined ? { italic: font.italic } : {}),
                  ...(fontColor !== undefined ? { fontColor: font.color } : {}),
                });
                applyFontPatch(font, patch);
                localCells += 1;
              }
              await context.sync();
            }
          } catch {
            // Skip tables that fail to inspect/update
          }
        }

        for (const grp of groupCandidates) {
          try {
            const sub = await processShapes(
              slideId,
              grp.group.shapes,
              [...groupPath, grp.id],
              null,
            );
            localShapes += sub.shapes;
            localCells += sub.cells;
            localSkippedTables += sub.skippedTables;
          } catch {
            // Skip unreadable groups
          }
        }

        return {
          shapes: localShapes,
          cells: localCells,
          skippedTables: localSkippedTables,
        };
      };

      for (const sIdx of targetIndices) {
        const slide = slides.items[sIdx - 1]!;
        const stats = await processShapes(slide.id, slide.shapes, [], requestedShapeIds);
        updatedShapes += stats.shapes;
        updatedTableCells += stats.cells;
        skippedTablesCount += stats.skippedTables;
        slideStats.push({
          slideIndex: sIdx,
          updatedShapes: stats.shapes,
          updatedTableCells: stats.cells,
        });
      }

      if (undoItems.length > 0) {
        const scopeLabel =
          requestedIndices.length > 0
            ? `第 ${targetIndices.join('、')} 页字体`
            : '整套 PPT 字体';
        this.pushUndo(
          {
            kind: 'font-batch',
            items: undoItems,
            label: `${scopeLabel}（改为 ${fontName}）`,
          },
          turnId,
        );
      }

      return {
        fontName,
        targetSlideIndices: targetIndices,
        updatedShapes,
        updatedTableCells,
        skippedTablesCount,
        slideStats,
      };
    });

    const parts = [`${result.updatedShapes} 个文本框/形状`];
    if (result.updatedTableCells > 0) {
      parts.push(`${result.updatedTableCells} 个表格单元格`);
    }
    const pageLabel =
      requestedIndices.length > 0
        ? `第 ${result.targetSlideIndices.join('、')} 页`
        : `全部 ${result.targetSlideIndices.length} 页`;
    const tableHint =
      result.skippedTablesCount > 0
        ? `（另有 ${result.skippedTablesCount} 个表格因当前 PowerPoint 版本低于 Api 1.9 未自动改动）`
        : '';

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已将${pageLabel}共 ${parts.join('、')} 字体改为「${fontName}」${tableHint}`,
      output: result,
    };
  }

  private async execAddShape(call: ToolCallRequest, turnId?: string): Promise<ToolCallResult> {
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
      const { slide, slideIndex, slideId } = await this.resolveTargetSlide(context, reqIdx);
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
      if (supportsPptApi('1.4')) {
        applyFontPatch(shape.textFrame.textRange.font, {
          fontName:
            typeof call.args.fontName === 'string' && call.args.fontName.trim()
              ? call.args.fontName.trim()
              : undefined,
          fontSize: typeof call.args.fontSize === 'number' ? call.args.fontSize : undefined,
          bold: typeof call.args.bold === 'boolean' ? call.args.bold : undefined,
          italic: typeof call.args.italic === 'boolean' ? call.args.italic : undefined,
          fontColor:
            typeof call.args.fontColor === 'string' ? call.args.fontColor : undefined,
        });
      }

      shape.load('id,name');
      await context.sync();
      return { slideIndex, slideId, shapeId: shape.id, name: shape.name };
    });

    this.pushUndo(
      {
        kind: 'added-shape',
        slideId: out.slideId,
        shapeId: out.shapeId,
        shapeName: out.name || shapeKind,
        label: `第 ${out.slideIndex} 页新增「${out.name || shapeKind}」`,
      },
      turnId,
    );

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已在第 ${out.slideIndex} 页添加「${out.name}」`,
      output: out,
    };
  }

  private async execAddTable(call: ToolCallRequest, turnId?: string): Promise<ToolCallResult> {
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
      const { slide, slideIndex, slideId } = await this.resolveTargetSlide(context, reqIdx);
      const shape = slide.shapes.addTable(values.length, colCount, {
        values,
        left: Number(call.args.left ?? 50),
        top: Number(call.args.top ?? 120),
        width: Number(call.args.width ?? 860),
        height: Number(call.args.height ?? 300),
      });
      shape.load('id,name');
      await context.sync();
      return { slideIndex, slideId, shapeId: shape.id, shapeName: shape.name, rows: values.length, cols: colCount };
    });

    this.pushUndo(
      {
        kind: 'added-shape',
        slideId: out.slideId,
        shapeId: out.shapeId,
        shapeName: out.shapeName || '表格',
        label: `第 ${out.slideIndex} 页新增 ${out.rows}×${out.cols} 表格`,
      },
      turnId,
    );

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已在第 ${out.slideIndex} 页插入 ${out.rows}×${out.cols} 原生表格`,
      output: out,
    };
  }

  private async execDeleteShape(call: ToolCallRequest, turnId?: string): Promise<ToolCallResult> {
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

    this.pushUndo(
      {
        kind: 'non-restorable',
        opName: 'ppt_delete_shape',
        label: `删除第 ${Number.isFinite(slideIndex) ? slideIndex : '当前'} 页形状 ${shapeId}`,
        reason: '已删除的形状无法通过插件自动恢复，请使用 PowerPoint 原生 Ctrl+Z',
      },
      turnId,
    );

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已删除形状 ${shapeId}（注意：删除操作不可由插件自动回滚）`,
      output: { slideIndex, shapeId, restorable: false },
    };
  }

  private async execGenerateNativeSlides(
    call: ToolCallRequest,
    turnId?: string,
  ): Promise<ToolCallResult> {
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

      const beforeIds = new Set(existingSlides.items.map((s) => s.id));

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
      const addedSlideIds = existingSlides.items
        .map((s) => s.id)
        .filter((sid) => !beforeIds.has(sid));
      return {
        insertedCount: built.slideCount,
        newTotalSlides: existingSlides.items.length,
        themeMatched: Boolean(theme),
        addedSlideIds,
      };
    });

    if (inserted.addedSlideIds.length > 0) {
      this.pushUndo(
        {
          kind: 'added-slides',
          slideIds: inserted.addedSlideIds,
          label: `生成并插入 ${inserted.insertedCount} 页原生幻灯片`,
        },
        turnId,
      );
    } else {
      this.pushUndo(
        {
          kind: 'non-restorable',
          opName: 'ppt_generate_native_slides',
          label: `生成并插入 ${inserted.insertedCount} 页原生幻灯片`,
          reason: '未能识别新增幻灯片 ID，请使用 PowerPoint 原生 Ctrl+Z',
        },
        turnId,
      );
    }

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已生成并插入 ${inserted.insertedCount} 页原生幻灯片（当前共 ${inserted.newTotalSlides} 页）`,
      output: inserted,
    };
  }

  private async execDeleteSlide(call: ToolCallRequest, turnId?: string): Promise<ToolCallResult> {
    const slideIndex = Number(call.args.slideIndex);
    if (!Number.isSafeInteger(slideIndex) || slideIndex < 1) {
      return { callId: call.id, name: call.name, ok: false, error: '请提供有效的 1-based slideIndex' };
    }

    await PowerPoint.run(async (context) => {
      const { slide } = await this.resolveTargetSlide(context, slideIndex);
      slide.delete();
      await context.sync();
    });

    this.pushUndo(
      {
        kind: 'non-restorable',
        opName: 'ppt_delete_slide',
        label: `删除第 ${slideIndex} 页幻灯片`,
        reason: '已删除的整页幻灯片无法通过插件自动恢复，请使用 PowerPoint 原生 Ctrl+Z',
      },
      turnId,
    );

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已删除第 ${slideIndex} 页（注意：删页不可由插件自动回滚）`,
      output: { deletedSlideIndex: slideIndex, restorable: false },
    };
  }

  private async placeImageOnSlide(
    image: GeneratedImageItem,
    opts: {
      slideIndex?: number;
      left?: number;
      top?: number;
      width?: number;
      height?: number;
      insertAsNewSlide?: boolean;
      title?: string;
    } = {},
  ): Promise<{
    slideIndex: number;
    left?: number;
    top?: number;
    width?: number;
    height?: number;
    insertedAsNewSlide: boolean;
  }> {
    const prepared = await prepareImageForPpt(image);
    const theme = await this.resolveTheme(false);
    const slideW = (theme?.slideWidthInches || 13.333) * 72;
    const slideH = (theme?.slideHeightInches || 7.5) * 72;

    if (opts.insertAsNewSlide) {
      const built = await buildPptSlidesApi({
        theme: theme || undefined,
        slides: [
          {
            layout: 'image',
            title: opts.title?.trim() || '',
            image: {
              dataBase64: prepared.base64,
              mimeType: prepared.mimeType,
            },
          },
        ],
      });

      const insertedSlideIndex = await PowerPoint.run(async (context) => {
        const slides = context.presentation.slides;
        slides.load('items/id');
        await context.sync();

        let targetSlideId: string | undefined;
        let insertAfterIdx = slides.items.length;
        if (
          opts.slideIndex !== undefined &&
          Number.isFinite(opts.slideIndex) &&
          slides.items[opts.slideIndex - 1]
        ) {
          targetSlideId = slides.items[opts.slideIndex - 1]!.id;
          insertAfterIdx = opts.slideIndex;
        } else if (slides.items.length > 0) {
          targetSlideId = slides.items[slides.items.length - 1]!.id;
        }

        const insertOpts: PowerPoint.InsertSlideOptions = {
          formatting: PowerPoint.InsertSlideFormatting.keepSourceFormatting,
        };
        if (targetSlideId) {
          insertOpts.targetSlideId = targetSlideId;
        }
        context.presentation.insertSlidesFromBase64(built.base64, insertOpts);
        await context.sync();
        return insertAfterIdx + 1;
      });

      return {
        slideIndex: insertedSlideIndex,
        insertedAsNewSlide: true,
      };
    }

    const slideInfo = await PowerPoint.run(async (context) => {
      const { slide, slideIndex, slideId } = await this.resolveTargetSlide(
        context,
        opts.slideIndex !== undefined && Number.isFinite(opts.slideIndex)
          ? opts.slideIndex
          : undefined,
      );
      const selected = supportsPptApi('1.5') ? context.presentation.getSelectedSlides() : null;
      if (selected) selected.load('items/id');
      const shapes = await extractShapesSummary(context, slide);
      await context.sync();

      const currentlySelectedId = selected?.items?.[0]?.id;
      const switched = Boolean(supportsPptApi('1.5') && currentlySelectedId !== slideId);
      if (switched) {
        context.presentation.setSelectedSlides([slideId]);
        await context.sync();
      }

      const textBoxes = shapes
        .filter((s) => Boolean(s.text && s.text.trim()))
        .map((s) => ({ left: s.left, top: s.top, width: s.width, height: s.height }));

      return { slideIndex, switched, textBoxes };
    });

    if (slideInfo.switched) {
      await new Promise((resolve) => setTimeout(resolve, 80));
    }

    const placement = computeImagePlacement({
      slideW,
      slideH,
      naturalW: prepared.naturalWidth,
      naturalH: prepared.naturalHeight,
      requestedLeft: opts.left,
      requestedTop: opts.top,
      requestedWidth: opts.width,
      requestedHeight: opts.height,
      textBoxes: slideInfo.textBoxes,
    });

    await setSelectedImageAsync(prepared.base64, placement);

    return {
      slideIndex: slideInfo.slideIndex,
      ...placement,
      insertedAsNewSlide: false,
    };
  }

  async insertGeneratedImage(
    image: GeneratedImageItem,
  ): Promise<{ ok: boolean; message: string }> {
    try {
      const res = await this.placeImageOnSlide(image);
      return {
        ok: true,
        message: `已插入到第 ${res.slideIndex} 页`,
      };
    } catch (err) {
      return {
        ok: false,
        message: err instanceof Error ? err.message : String(err),
      };
    }
  }

  private async execInsertImage(
    call: ToolCallRequest,
    execContext?: ToolExecutionContext,
    turnId?: string,
  ): Promise<ToolCallResult> {
    const requestedImageId =
      typeof call.args.imageId === 'string' && call.args.imageId.trim()
        ? call.args.imageId.trim()
        : undefined;
    const prompt =
      typeof call.args.prompt === 'string' && call.args.prompt.trim()
        ? call.args.prompt.trim()
        : undefined;
    const aspectRatio =
      typeof call.args.aspectRatio === 'string' && call.args.aspectRatio.trim()
        ? call.args.aspectRatio.trim()
        : undefined;
    const background =
      call.args.background === 'transparent' || call.args.background === 'opaque'
        ? call.args.background
        : undefined;

    let image: GeneratedImageItem | undefined;
    let generatedNow = false;

    if (requestedImageId) {
      image = execContext?.resolveImage(requestedImageId);
      if (!image) {
        return {
          callId: call.id,
          name: call.name,
          ok: false,
          error: `未找到 imageId「${requestedImageId}」对应的图片。`,
        };
      }
    } else {
      image = execContext?.getUninsertedTurnImage();
      if (!image && prompt) {
        const res = await generateImageApi({
          prompt,
          providerId: execContext?.providerId,
          model: execContext?.model,
          aspectRatio,
          background,
        });
        image = res.image;
        generatedNow = true;
        execContext?.registerGeneratedImage(image);
      } else if (!image) {
        image = execContext?.resolveImage(undefined);
      }
    }

    if (!image) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: '没有可插入的图片。请先生成/上传图片，或在调用 ppt_insert_image 时提供 prompt 参数。',
      };
    }

    const slideIndexArg =
      call.args.slideIndex !== undefined ? Number(call.args.slideIndex) : undefined;
    const placed = await this.placeImageOnSlide(image, {
      slideIndex: slideIndexArg,
      left: typeof call.args.left === 'number' ? call.args.left : undefined,
      top: typeof call.args.top === 'number' ? call.args.top : undefined,
      width: typeof call.args.width === 'number' ? call.args.width : undefined,
      height: typeof call.args.height === 'number' ? call.args.height : undefined,
      insertAsNewSlide: Boolean(call.args.insertAsNewSlide),
      title: typeof call.args.title === 'string' ? call.args.title : undefined,
    });

    execContext?.markImageInserted(image.id);
    this.pushUndo(
      {
        kind: 'non-restorable',
        opName: 'ppt_insert_image',
        label: placed.insertedAsNewSlide
          ? `新建第 ${placed.slideIndex} 页并插入图片`
          : `向第 ${placed.slideIndex} 页插入图片`,
        reason: '插入的图片不可由插件自动移除，请手工删除或使用 PowerPoint 原生 Ctrl+Z',
      },
      turnId ?? execContext?.turnId,
    );

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: placed.insertedAsNewSlide
        ? `已${generatedNow ? '生成并' : ''}新建第 ${placed.slideIndex} 页并插入图片`
        : `已${generatedNow ? '生成并' : ''}将图片插入第 ${placed.slideIndex} 页`,
      output: {
        imageId: image.id,
        mimeType: image.mimeType,
        generatedNow,
        ...placed,
      },
    };
  }

  private async execRenderSlide(call: ToolCallRequest): Promise<ToolCallResult> {
    const fileName = getOfficeDocumentFileName();
    let slideIndex =
      call.args.slideIndex !== undefined ? Math.floor(Number(call.args.slideIndex)) : undefined;
    if (slideIndex !== undefined && (!Number.isFinite(slideIndex) || slideIndex < 1)) {
      return { callId: call.id, name: call.name, ok: false, error: 'slideIndex 必须是 >= 1 的整数' };
    }
    if (slideIndex === undefined && supportsPptApi('1.5')) {
      try {
        slideIndex = await PowerPoint.run(async (context) => {
          const selected = context.presentation.getSelectedSlides();
          const all = context.presentation.slides;
          selected.load('items/id');
          all.load('items/id');
          await context.sync();
          const targetId = selected.items[0]?.id;
          if (!targetId) return undefined;
          const idx = all.items.findIndex((s) => s.id === targetId);
          return idx >= 0 ? idx + 1 : undefined;
        });
      } catch {
        // Let COM resolve the active slide
      }
    }
    const widthPx =
      typeof call.args.widthPx === 'number' && Number.isFinite(call.args.widthPx)
        ? Math.max(320, Math.min(1920, Math.round(call.args.widthPx)))
        : 1280;

    const res = await renderPptSlideComApi({ slideIndex, fileName, widthPx });
    if (!res.ok || !res.dataBase64) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: `渲染幻灯片预览失败：${res.error || '未知错误'}`,
      };
    }

    const actualIndex = res.slideIndex || slideIndex || 1;
    const label = `第 ${actualIndex} 页预览（${res.widthPx}×${res.heightPx}）`;
    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已导出第 ${actualIndex} 页渲染图（${res.widthPx}×${res.heightPx}px），请目视检查排版`,
      output: {
        slideIndex: actualIndex,
        slideCount: res.slideCount,
        widthPx: res.widthPx,
        heightPx: res.heightPx,
        mimeType: res.mimeType || 'image/png',
      },
      images: [
        {
          mimeType: res.mimeType || 'image/png',
          dataBase64: res.dataBase64,
          label,
          widthPx: res.widthPx,
          heightPx: res.heightPx,
        },
      ],
    };
  }

  private async resolveActiveOrGivenSlideIndex(rawArg: unknown): Promise<number | undefined> {
    if (rawArg !== undefined && rawArg !== null && String(rawArg).trim() !== '') {
      const n = Math.floor(Number(rawArg));
      if (!Number.isFinite(n) || n < 1) {
        throw new Error('slideIndex 必须是 >= 1 的整数');
      }
      return n;
    }
    if (supportsPptApi('1.5')) {
      try {
        return await PowerPoint.run(async (context) => {
          const selected = context.presentation.getSelectedSlides();
          const all = context.presentation.slides;
          selected.load('items/id');
          all.load('items/id');
          await context.sync();
          const targetId = selected.items[0]?.id;
          if (!targetId) return undefined;
          const idx = all.items.findIndex((s) => s.id === targetId);
          return idx >= 0 ? idx + 1 : undefined;
        });
      } catch {
        return undefined;
      }
    }
    return undefined;
  }

  private async execReadNotes(call: ToolCallRequest): Promise<ToolCallResult> {
    const fileName = getOfficeDocumentFileName();
    const slideIndex = await this.resolveActiveOrGivenSlideIndex(call.args.slideIndex);
    const res = await readPptNotesComApi({ slideIndex, fileName });
    if (!res.ok) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: `读取演讲备注失败：${res.error || '未知错误'}`,
      };
    }
    const idx = res.slideIndex || slideIndex || 1;
    const notes = res.notes || '';
    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: notes.trim()
        ? `已读取第 ${idx} 页演讲备注（${notes.trim().length} 字）`
        : `第 ${idx} 页当前暂无演讲备注`,
      output: {
        slideIndex: idx,
        slideCount: res.slideCount,
        hasNotes: Boolean(res.hasNotes),
        notes,
      },
    };
  }

  private async execSetNotes(call: ToolCallRequest, turnId?: string): Promise<ToolCallResult> {
    if (typeof call.args.notes !== 'string') {
      return { callId: call.id, name: call.name, ok: false, error: 'notes 必须是字符串' };
    }
    const fileName = getOfficeDocumentFileName();
    const slideIndex = await this.resolveActiveOrGivenSlideIndex(call.args.slideIndex);
    const mode = call.args.mode === 'append' ? 'append' : 'replace';
    const res = await setPptNotesComApi({
      slideIndex,
      fileName,
      notes: call.args.notes,
      mode,
    });
    if (!res.ok) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: `写入演讲备注失败：${res.error || '未知错误'}`,
      };
    }
    const idx = res.slideIndex || slideIndex || 1;
    let resolvedSlideId: string | undefined;
    if (typeof PowerPoint !== 'undefined' && PowerPoint?.run) {
      try {
        resolvedSlideId = await PowerPoint.run(async (context) => {
          const slides = context.presentation.slides;
          slides.load('items/id');
          await context.sync();
          return slides.items[idx - 1]?.id;
        });
      } catch {
        // ignore if PowerPoint API unavailable
      }
    }
    if (typeof res.previousNotes === 'string') {
      this.pushUndo(
        {
          kind: 'notes-com',
          slideIndex: idx,
          slideId: resolvedSlideId,
          fileName,
          previousNotes: res.previousNotes,
          label: `第 ${idx} 页演讲备注`,
        },
        turnId,
      );
    }
    const finalNotes = res.notes ?? call.args.notes;
    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: finalNotes.trim()
        ? `已${mode === 'append' ? '追加' : '更新'}第 ${idx} 页演讲备注（${finalNotes.trim().length} 字）`
        : `已清空第 ${idx} 页演讲备注`,
      output: {
        slideIndex: idx,
        mode,
        notes: finalNotes,
      },
    };
  }

  private async execMoveResizeShape(
    call: ToolCallRequest,
    turnId?: string,
  ): Promise<ToolCallResult> {
    const shapeId = String(call.args.shapeId || '').trim();
    if (!shapeId) {
      return { callId: call.id, name: call.name, ok: false, error: '缺少必填参数 shapeId' };
    }
    const left = typeof call.args.left === 'number' && Number.isFinite(call.args.left) ? call.args.left : undefined;
    const top = typeof call.args.top === 'number' && Number.isFinite(call.args.top) ? call.args.top : undefined;
    const width =
      typeof call.args.width === 'number' && Number.isFinite(call.args.width) ? call.args.width : undefined;
    const height =
      typeof call.args.height === 'number' && Number.isFinite(call.args.height) ? call.args.height : undefined;
    const zOrderRaw = typeof call.args.zOrder === 'string' ? call.args.zOrder.trim() : '';
    const validZOrder =
      zOrderRaw === 'BringToFront' ||
      zOrderRaw === 'BringForward' ||
      zOrderRaw === 'SendBackward' ||
      zOrderRaw === 'SendToBack'
        ? zOrderRaw
        : undefined;

    if (width !== undefined && width <= 0) {
      return { callId: call.id, name: call.name, ok: false, error: 'width 必须大于 0' };
    }
    if (height !== undefined && height <= 0) {
      return { callId: call.id, name: call.name, ok: false, error: 'height 必须大于 0' };
    }
    if (
      left === undefined &&
      top === undefined &&
      width === undefined &&
      height === undefined &&
      !validZOrder
    ) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: '请至少指定 left、top、width、height 或 zOrder 中的一项',
      };
    }

    const slideIndexArg =
      call.args.slideIndex !== undefined ? Math.floor(Number(call.args.slideIndex)) : undefined;

    const out = await PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      slides.load('items/id');
      let targetSlideId: string | undefined;
      let resolvedSlideIndex = slideIndexArg;

      if (slideIndexArg === undefined && supportsPptApi('1.5')) {
        const selected = context.presentation.getSelectedSlides();
        selected.load('items/id');
        await context.sync();
        targetSlideId = selected.items[0]?.id;
        if (targetSlideId) {
          const idx = slides.items.findIndex((s) => s.id === targetSlideId);
          if (idx >= 0) resolvedSlideIndex = idx + 1;
        }
      } else {
        await context.sync();
      }

      if (!targetSlideId) {
        const idx = (slideIndexArg ?? 1) - 1;
        if (idx < 0 || idx >= slides.items.length) {
          throw new Error(`页码 ${slideIndexArg ?? 1} 越界（共 ${slides.items.length} 页）`);
        }
        targetSlideId = slides.items[idx]!.id;
        resolvedSlideIndex = idx + 1;
      }

      const slide = slides.getItem(targetSlideId);
      const shape = slide.shapes.getItem(shapeId);
      shape.load('id,name,left,top,width,height');
      await context.sync();

      const prev = {
        left: shape.left,
        top: shape.top,
        width: shape.width,
        height: shape.height,
      };

      const geometryChanged =
        left !== undefined || top !== undefined || width !== undefined || height !== undefined;

      if (left !== undefined) shape.left = left;
      if (top !== undefined) shape.top = top;
      if (width !== undefined) shape.width = width;
      if (height !== undefined) shape.height = height;

      let zOrderApplied = false;
      let zOrderMethod: 'office-js' | 'com' | undefined;
      let zOrderNote: string | undefined;
      if (validZOrder && supportsPptApi('1.8')) {
        shape.setZOrder(validZOrder);
        zOrderApplied = true;
        zOrderMethod = 'office-js';
      }

      await context.sync();
      if (geometryChanged) {
        this.pushUndo(
          {
            kind: 'transform',
            slideId: targetSlideId,
            shapeId: shape.id,
            previousLeft: prev.left,
            previousTop: prev.top,
            previousWidth: prev.width,
            previousHeight: prev.height,
            label: `第 ${resolvedSlideIndex ?? 1} 页形状位置/尺寸 (${shape.name || shape.id})`,
          },
          turnId,
        );
      }
      if (zOrderApplied && zOrderMethod === 'office-js' && validZOrder) {
        this.pushUndo(
          {
            kind: 'non-restorable',
            opName: 'ppt_move_resize_shape',
            label: `第 ${resolvedSlideIndex ?? 1} 页形状层级 ${validZOrder} (${shape.name || shape.id})`,
            reason: 'Office.js 调整图层顺序不可由插件自动恢复，请使用 PowerPoint 原生 Ctrl+Z',
          },
          turnId,
        );
      }
      shape.load('left,top,width,height');
      await context.sync();

      return {
        slideIndex: resolvedSlideIndex ?? 1,
        slideId: targetSlideId,
        shapeId: shape.id,
        shapeName: shape.name,
        previous: prev,
        current: {
          left: Math.round(shape.left * 100) / 100,
          top: Math.round(shape.top * 100) / 100,
          width: Math.round(shape.width * 100) / 100,
          height: Math.round(shape.height * 100) / 100,
        },
        zOrderApplied,
        zOrderMethod,
        zOrder: validZOrder,
        zOrderNote,
        previousZOrderPosition: undefined as number | undefined,
        currentZOrderPosition: undefined as number | undefined,
      };
    });

    // Windows desktop fallback when PowerPoint build is below PowerPointApi 1.8
    if (validZOrder && !out.zOrderApplied) {
      const fileName = getOfficeDocumentFileName();
      const comRes = await setPptShapeZOrderComApi({
        slideIndex: out.slideIndex,
        fileName,
        shapeId: out.shapeId,
        shapeName: out.shapeName,
        zOrder: validZOrder,
      });
      if (comRes.ok) {
        out.zOrderApplied = true;
        out.zOrderMethod = 'com';
        out.previousZOrderPosition = comRes.previousZOrderPosition;
        out.currentZOrderPosition = comRes.currentZOrderPosition;
        if (
          typeof comRes.previousZOrderPosition === 'number' &&
          comRes.previousZOrderPosition >= 1 &&
          comRes.previousZOrderPosition !== comRes.currentZOrderPosition
        ) {
          this.pushUndo(
            {
              kind: 'zorder-com',
              slideIndex: out.slideIndex,
              slideId: out.slideId,
              shapeId: out.shapeId,
              shapeName: out.shapeName,
              fileName,
              previousZOrderPosition: comRes.previousZOrderPosition,
              label: `第 ${out.slideIndex} 页形状层级 (${out.shapeName || out.shapeId})`,
            },
            turnId,
          );
        }
      } else {
        out.zOrderNote = `Office.js (<1.8) 不支持且 COM 调整失败：${comRes.error || '未知错误'}`;
      }
    }

    const parts: string[] = [];
    if (left !== undefined || top !== undefined || width !== undefined || height !== undefined) {
      parts.push(
        `位置 (${out.current.left}, ${out.current.top}) 尺寸 ${out.current.width}×${out.current.height} pt`,
      );
    }
    if (out.zOrderApplied) {
      const posNote =
        typeof out.previousZOrderPosition === 'number' &&
        typeof out.currentZOrderPosition === 'number'
          ? `（${out.previousZOrderPosition}→${out.currentZOrderPosition}）`
          : '';
      parts.push(
        `层级 ${out.zOrder}${posNote}${out.zOrderMethod === 'com' ? ' [COM]' : ''}`,
      );
    } else if (out.zOrderNote) {
      parts.push(out.zOrderNote);
    }

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已更新第 ${out.slideIndex} 页形状「${out.shapeName || out.shapeId}」：${parts.join('，')}`,
      output: out,
    };
  }

  private async execInsertDiagram(
    call: ToolCallRequest,
    execContext?: ToolExecutionContext,
    turnId?: string,
  ): Promise<ToolCallResult> {
    const code = String(call.args.code || '').trim();
    if (!code) {
      return { callId: call.id, name: call.name, ok: false, error: '图表 code 不能为空' };
    }
    const format: 'mermaid' | 'svg' = call.args.format === 'svg' ? 'svg' : 'mermaid';
    const theme =
      call.args.theme === 'neutral' || call.args.theme === 'forest' || call.args.theme === 'dark'
        ? call.args.theme
        : 'default';
    const background: 'white' | 'transparent' =
      call.args.background === 'transparent' ? 'transparent' : 'white';

    const rendered = await renderDiagramToPng({ format, code, theme, background, scale: 2 });
    const imageItem: GeneratedImageItem = {
      id: `diag_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
      mimeType: rendered.mimeType,
      dataBase64: rendered.dataBase64,
      prompt: `${format.toUpperCase()} 图表`,
      sizeBytes: estimateBase64Bytes(rendered.dataBase64),
    };
    execContext?.registerGeneratedImage(imageItem);

    const placed = await this.placeImageOnSlide(imageItem, {
      slideIndex: call.args.slideIndex !== undefined ? Number(call.args.slideIndex) : undefined,
      left: typeof call.args.left === 'number' ? call.args.left : undefined,
      top: typeof call.args.top === 'number' ? call.args.top : undefined,
      width: typeof call.args.width === 'number' ? call.args.width : undefined,
      height: typeof call.args.height === 'number' ? call.args.height : undefined,
      insertAsNewSlide: Boolean(call.args.insertAsNewSlide),
      title: typeof call.args.title === 'string' ? call.args.title : undefined,
    });
    execContext?.markImageInserted(imageItem.id);
    this.pushUndo(
      {
        kind: 'non-restorable',
        opName: 'ppt_insert_diagram',
        label: `向第 ${placed.slideIndex} 页插入 ${format.toUpperCase()} 图表`,
        reason: '插入的图表图片不可由插件自动移除，请手工删除或使用 PowerPoint 原生 Ctrl+Z',
      },
      turnId ?? execContext?.turnId,
    );

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已渲染 ${format.toUpperCase()} 图表（${rendered.widthPx}×${rendered.heightPx}px）并插入第 ${placed.slideIndex} 页`,
      output: {
        imageId: imageItem.id,
        format,
        widthPx: rendered.widthPx,
        heightPx: rendered.heightPx,
        ...placed,
      },
    };
  }

  private async execCropImage(call: ToolCallRequest, turnId?: string): Promise<ToolCallResult> {
    const requestedSlideIdx =
      call.args.slideIndex !== undefined ? Math.floor(Number(call.args.slideIndex)) : undefined;
    const requestedShapeId =
      typeof call.args.shapeId === 'string' && call.args.shapeId.trim()
        ? call.args.shapeId.trim()
        : undefined;
    const mode = call.args.mode === 'manual' ? 'manual' : 'auto';
    const paddingPt =
      typeof call.args.paddingPt === 'number' && Number.isFinite(call.args.paddingPt)
        ? call.args.paddingPt
        : 6;
    const tolerance =
      typeof call.args.tolerance === 'number' && Number.isFinite(call.args.tolerance)
        ? call.args.tolerance
        : 18;
    const bgColor =
      typeof call.args.bgColor === 'string' && call.args.bgColor.trim()
        ? call.args.bgColor.trim()
        : undefined;
    const allowReplaceFallback = Boolean(call.args.allowReplaceFallback);
    const fileName = getOfficeDocumentFileName();

    // 1. Resolve exact slideIndex & target image shape metadata
    const targetInfo = await PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      slides.load('items/id');
      const selectedSlides = supportsPptApi('1.5') ? context.presentation.getSelectedSlides() : null;
      if (selectedSlides) selectedSlides.load('items/id');
      const selectedShapes = supportsPptApi('1.5') ? context.presentation.getSelectedShapes() : null;
      if (selectedShapes) {
        selectedShapes.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height');
      }
      await context.sync();

      let slideIdx = requestedSlideIdx;
      if (!slideIdx || slideIdx < 1) {
        const selSlideId = selectedSlides?.items?.[0]?.id;
        const found = selSlideId ? slides.items.findIndex((s) => s.id === selSlideId) : -1;
        slideIdx = found >= 0 ? found + 1 : 1;
      }
      if (slideIdx < 1 || slideIdx > slides.items.length) {
        throw new Error(`页码超出范围（1~${slides.items.length}）。`);
      }

      const slide = slides.items[slideIdx - 1]!;
      let shape: PowerPoint.Shape | null = null;

      if (requestedShapeId) {
        const byId = slide.shapes.getItemOrNullObject(requestedShapeId);
        byId.load('isNullObject,id,name,type,left,top,width,height');
        await context.sync();
        if (!byId.isNullObject) {
          shape = byId;
        }
      }
      if (!shape && selectedShapes && selectedShapes.items.length > 0) {
        shape =
          (requestedShapeId
            ? selectedShapes.items.find((s) => s.id === requestedShapeId)
            : undefined) ||
          selectedShapes.items.find((s) => String(s.type || '') === 'Image') ||
          selectedShapes.items[0]!;
      }
      if (!shape) {
        throw new Error('未找到目标图片，请先选中图片或传入正确的 slideIndex 与 shapeId。');
      }

      return {
        slideIndex: slideIdx,
        slideId: slide.id,
        shapeId: String(shape.id),
        shapeName: String(shape.name || ''),
        shapeType: String(shape.type || ''),
        left: Number(shape.left || 0),
        top: Number(shape.top || 0),
        width: Number(shape.width || 0),
        height: Number(shape.height || 0),
      };
    });

    if (
      targetInfo.shapeType !== 'Image' &&
      targetInfo.shapeType !== 'Placeholder' &&
      targetInfo.shapeType !== ''
    ) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: `目标对象「${targetInfo.shapeName || targetInfo.shapeId}」类型为 ${targetInfo.shapeType}，ppt_crop_image 仅支持图片对象（Image）。`,
      };
    }

    // 2. Determine trim fractions [0..0.9] relative to currently visible picture frame
    let crop: { left: number; top: number; right: number; bottom: number };
    let detectedBg: string | undefined;
    let sourceImgForFallback: { mimeType: string; dataBase64: string } | null = null;

    if (mode === 'manual') {
      const clamp = (v: unknown) => {
        const n = Number(v ?? 0);
        if (!Number.isFinite(n)) return 0;
        return Math.max(0, Math.min(0.49, n));
      };
      crop = {
        left: clamp(call.args.cropLeft),
        top: clamp(call.args.cropTop),
        right: clamp(call.args.cropRight),
        bottom: clamp(call.args.cropBottom),
      };
      if (crop.left + crop.right >= 0.95 || crop.top + crop.bottom >= 0.95) {
        return {
          callId: call.id,
          name: call.name,
          ok: false,
          error: '手动裁剪比例过大，相对两边之和须小于 0.95。',
        };
      }
      if (crop.left < 0.001 && crop.top < 0.001 && crop.right < 0.001 && crop.bottom < 0.001) {
        return {
          callId: call.id,
          name: call.name,
          ok: true,
          summary: '四边裁剪比例均为 0，未做修改。',
        };
      }
    } else {
      // Prefer raw OOXML embedded media (+ any existing srcRect crop) so detection scans
      // pure image pixels unaffected by slide background or overlapping objects.
      let scanImg: { mimeType: string; dataBase64: string } | null = null;
      try {
        const base64Pptx = await readCurrentPptxBase64();
        if (base64Pptx) {
          const extracted = await extractPptShapeImageApi({
            base64Pptx,
            slideIndex: targetInfo.slideIndex,
            shapeId: targetInfo.shapeId,
            shapeName: targetInfo.shapeName,
          });
          if (extracted?.dataBase64) {
            if (extracted.crop) {
              const croppedVisible = await cropImageRegionToPng(
                stripDataUrlPrefix(extracted.dataBase64),
                extracted.mimeType,
                extracted.crop,
                0,
                1600,
              );
              if (croppedVisible) scanImg = croppedVisible;
            } else {
              scanImg = {
                mimeType: extracted.mimeType,
                dataBase64: stripDataUrlPrefix(extracted.dataBase64),
              };
            }
          }
        }
      } catch {
        scanImg = null;
      }

      if (!scanImg) {
        const captured = await this.captureSelectionImages({
          source: `ppt:slide:${targetInfo.slideIndex}:${targetInfo.shapeId}`,
          label: targetInfo.shapeName || '图片',
          text: targetInfo.shapeName || '图片',
          kind: 'visual',
        });
        if (captured[0]?.dataBase64) {
          scanImg = {
            mimeType: captured[0].mimeType,
            dataBase64: captured[0].dataBase64,
          };
        }
      }

      if (!scanImg) {
        return {
          callId: call.id,
          name: call.name,
          ok: false,
          error: '未能读取目标图片像素以自动检测空白边框，请尝试使用 mode: "manual" 指定四边比例。',
        };
      }

      sourceImgForFallback = scanImg;
      const detected = await detectBlankBorderTrim(scanImg.dataBase64, scanImg.mimeType, {
        shapeWidthPt: targetInfo.width,
        shapeHeightPt: targetInfo.height,
        paddingPt,
        tolerance,
        bgColor,
      });
      if (!detected.ok) {
        return {
          callId: call.id,
          name: call.name,
          ok: false,
          error: detected.reason,
        };
      }
      crop = detected.crop;
      detectedBg = detected.detectedBg;

      if (
        crop.left < 0.005 &&
        crop.top < 0.005 &&
        crop.right < 0.005 &&
        crop.bottom < 0.005
      ) {
        return {
          callId: call.id,
          name: call.name,
          ok: true,
          summary: `第 ${targetInfo.slideIndex} 页「${targetInfo.shapeName || targetInfo.shapeId}」四周无明显空白边框（检测背景：${detectedBg}），未做裁剪。`,
          output: { ...targetInfo, crop, detectedBg, unchanged: true },
        };
      }
    }

    // 3. Default path: true native lossless Windows PowerPoint COM PictureFormat.Crop
    const comRes = await cropPptImageComApi({
      slideIndex: targetInfo.slideIndex,
      shapeId: targetInfo.shapeId,
      shapeName: targetInfo.shapeName,
      fileName,
      crop,
    });

    if (comRes.ok && comRes.previousCrop) {
      this.pushUndo(
        {
          kind: 'crop-com',
          slideIndex: targetInfo.slideIndex,
          slideId: targetInfo.slideId,
          shapeId: comRes.shapeId || targetInfo.shapeId,
          shapeName: comRes.shapeName || targetInfo.shapeName,
          fileName,
          previousCrop: comRes.previousCrop,
          label: `裁剪第 ${targetInfo.slideIndex} 页图片 (${targetInfo.shapeName || targetInfo.shapeId})`,
        },
        turnId,
      );
      const pct = (v: number) => `${(v * 100).toFixed(1)}%`;
      return {
        callId: call.id,
        name: call.name,
        ok: true,
        summary: `已无损裁剪第 ${targetInfo.slideIndex} 页「${targetInfo.shapeName || targetInfo.shapeId}」（左 ${pct(crop.left)}、上 ${pct(crop.top)}、右 ${pct(crop.right)}、下 ${pct(crop.bottom)}${detectedBg ? `，背景 ${detectedBg}` : ''}）`,
        output: {
          method: 'com-lossless',
          slideIndex: targetInfo.slideIndex,
          shapeId: comRes.shapeId || targetInfo.shapeId,
          shapeName: comRes.shapeName || targetInfo.shapeName,
          crop,
          detectedBg,
          previousCrop: comRes.previousCrop,
          appliedCrop: comRes.appliedCrop,
        },
      };
    }

    // 4. Fallback path: canvas pixel-crop + replace via ImageCoercion (used on non-Windows hosts
    // or when explicitly permitted via allowReplaceFallback).
    if (!comRes.unsupported && !allowReplaceFallback) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: `原生无损 COM 裁剪失败：${comRes.error || '未知错误'}（如确认允许像素裁切并重插图片，可传 allowReplaceFallback: true）`,
      };
    }

    if (!sourceImgForFallback) {
      const captured = await this.captureSelectionImages({
        source: `ppt:slide:${targetInfo.slideIndex}:${targetInfo.shapeId}`,
        label: targetInfo.shapeName || '图片',
        text: targetInfo.shapeName || '图片',
        kind: 'visual',
      });
      if (captured[0]?.dataBase64) {
        sourceImgForFallback = {
          mimeType: captured[0].mimeType,
          dataBase64: captured[0].dataBase64,
        };
      }
    }

    if (!sourceImgForFallback) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: `原生无损 COM 不可用，且兜底重插未能读取原图像素：${comRes.error || ''}`,
      };
    }

    const trimmed = await cropImageRegionToPng(
      sourceImgForFallback.dataBase64,
      sourceImgForFallback.mimeType,
      crop,
      0,
      1600,
    );
    if (!trimmed) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: '兜底裁切 PNG 生成失败。',
      };
    }

    const newLeft = targetInfo.left + crop.left * targetInfo.width;
    const newTop = targetInfo.top + crop.top * targetInfo.height;
    const newWidth = targetInfo.width * (1 - crop.left - crop.right);
    const newHeight = targetInfo.height * (1 - crop.top - crop.bottom);

    // Insert the cropped image FIRST before deleting the original shape so a failed insert never loses data.
    await this.placeImageOnSlide(
      {
        id: `crop_${Date.now().toString(36)}`,
        mimeType: 'image/png',
        dataBase64: trimmed.dataBase64,
        sizeBytes: estimateBase64Bytes(trimmed.dataBase64),
      },
      {
        slideIndex: targetInfo.slideIndex,
        left: newLeft,
        top: newTop,
        width: newWidth,
        height: newHeight,
      },
    );

    await PowerPoint.run(async (context) => {
      const slide = context.presentation.slides.getItem(targetInfo.slideId);
      const oldShape = slide.shapes.getItemOrNullObject(targetInfo.shapeId);
      oldShape.load('isNullObject');
      await context.sync();
      if (!oldShape.isNullObject) {
        oldShape.delete();
        await context.sync();
      }
    });

    this.pushUndo(
      {
        kind: 'non-restorable',
        opName: 'ppt_crop_image',
        label: `像素裁切替换第 ${targetInfo.slideIndex} 页图片 (${targetInfo.shapeName || targetInfo.shapeId})`,
        reason: '兜底像素裁切替换图片不可由插件自动恢复，请使用 PowerPoint 原生 Ctrl+Z',
      },
      turnId,
    );

    const pct = (v: number) => `${(v * 100).toFixed(1)}%`;
    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已通过兜底方式裁切并原位替换第 ${targetInfo.slideIndex} 页「${targetInfo.shapeName || targetInfo.shapeId}」（左 ${pct(crop.left)}、上 ${pct(crop.top)}、右 ${pct(crop.right)}、下 ${pct(crop.bottom)}）`,
      output: {
        method: 'canvas-replace',
        slideIndex: targetInfo.slideIndex,
        shapeId: targetInfo.shapeId,
        shapeName: targetInfo.shapeName,
        crop,
        detectedBg,
        boundsPt: { left: newLeft, top: newTop, width: newWidth, height: newHeight },
      },
    };
  }
}
