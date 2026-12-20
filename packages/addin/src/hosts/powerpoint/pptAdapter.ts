import type {
  CitationTarget,
  GeneratedImageItem,
  PptSlideSpec,
  PptThemeInfo,
  ToolCallRequest,
  ToolCallResult,
  ToolDefinition,
} from '@gemini-office/shared';
import { buildPptSlidesApi, generateImageApi, parsePptThemeApi } from '../../core/api';
import {
  getOfficeDocumentFileName,
  subscribeOfficeSelectionChanged,
  type HostAdapter,
  type HostContextSnapshot,
  type SelectionQuote,
  type ToolExecutionContext,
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

type PptUndoSnapshot =
  | {
      kind: 'text';
      slideId: string;
      shapeId: string;
      previousText: string;
      previousFontName?: string | null;
      previousFontSize?: number | null;
      previousBold?: boolean | null;
      previousItalic?: boolean | null;
      previousFontColor?: string | null;
      label: string;
    }
  | {
      kind: 'font-batch';
      items: PptFontPatchSnapshot[];
      label: string;
    };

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

export class PowerPointHostAdapter implements HostAdapter {
  readonly host = 'powerpoint' as const;
  readonly displayName = 'PowerPoint';

  private cachedTheme: PptThemeInfo | null = null;
  private undoStack: PptUndoSnapshot[] = [];

  async detectCapabilities(): Promise<string[]> {
    const caps: string[] = ['PowerPointApi 1.1'];
    for (const v of ['1.2', '1.3', '1.4', '1.5', '1.6', '1.7', '1.8', '1.9']) {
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
    if (!snap) return { ok: false, message: '暂无可回退的 PPT 修改' };
    try {
      await PowerPoint.run(async (context) => {
        if (snap.kind === 'text') {
          const slide = context.presentation.slides.getItem(snap.slideId);
          const shape = slide.shapes.getItem(snap.shapeId);
          shape.textFrame.textRange.text = snap.previousText;
          if (supportsPptApi('1.4')) {
            const font = shape.textFrame.textRange.font;
            if (snap.previousFontName) font.name = snap.previousFontName;
            if (typeof snap.previousFontSize === 'number') font.size = snap.previousFontSize;
            if (typeof snap.previousBold === 'boolean') font.bold = snap.previousBold;
            if (typeof snap.previousItalic === 'boolean') font.italic = snap.previousItalic;
            if (snap.previousFontColor) font.color = snap.previousFontColor;
          }
          await context.sync();
          return;
        }

        for (const item of snap.items) {
          try {
            const slide = context.presentation.slides.getItem(item.slideId);
            const shape = resolveShapeByPath(slide, item.shapeId, item.groupPath);
            let font: PowerPoint.ShapeFont;
            if (item.cell) {
              if (!supportsPptApi('1.9')) continue;
              const cell = shape.getTable().getCellOrNullObject(item.cell.row, item.cell.col);
              font = cell.font;
            } else {
              font = shape.textFrame.textRange.font;
            }
            if (item.fontName) font.name = item.fontName;
            if (typeof item.fontSize === 'number') font.size = item.fontSize;
            if (typeof item.bold === 'boolean') font.bold = item.bold;
            if (typeof item.italic === 'boolean') font.italic = item.italic;
            if (item.fontColor) font.color = item.fontColor;
          } catch {
            // Skip shapes/cells that may have been deleted since the batch change
          }
        }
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
      '1. **就地微调优先**：如果用户只是修改现有页面的文案或排版，先调 `ppt_read_slide` 获取 `shapeId`，再用 `ppt_update_shape_text` 精准就地改写（支持 `fontName`、`fontSize`、`bold`、`italic`、`fontColor`），不破坏原有母版。',
      '2. **批量修改字体**：如果用户要求把某几页或整套 PPT 的字体改为指定字体（如「微软雅黑」/ `Microsoft YaHei`），直接调用 `ppt_apply_font`（无需重写原文，自动覆盖文本框、几何形状、组合形状与表格单元格并支持撤销）。注意：Office.js 暂不支持直接改写母版 XML 的 `fontScheme`，请直接通过 `ppt_apply_font` 把字体批量应用到目标页面的文字上，不要声称无法修改文字字体。',
      '3. **新建汇报页/图表页用原生合成引擎**：需要新增含图表、KPI 指标卡片、表格、双栏对比的高审美幻灯片时，直接调用 `ppt_generate_native_slides`——它会自动解析当前 PPT 的母版主题色板、字体与尺寸，生成 100% 原生可编辑的 PowerPoint 对象与图表！',
      '4. **AI 绘图与插图**：用户要求画图、插画、配图或把图片放到 PPT 时，直接调用 `ppt_insert_image`（若本轮已直接生成了图片，可省略 `imageId`/`prompt` 自动贴入当前页；否则传入清晰的 `prompt`、`aspectRatio` 与 `background`）。严禁用基础几何形状拼凑复杂插画，也不要只改文字而漏掉插图。',
      '5. **表达原则**：标题坚持「结论先行（Action Title）」，每页要点控制在 3~5 条且凝练易读，避免文字堆砌。',
      '6. **可点击页码引用**：提及特定幻灯片时请使用 `[[ppt:slide:3|第3页]]` 格式（页码从 1 开始）。',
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
        return `删除第 ${String(a.slideIndex)} 页形状 (${String(a.shapeId || '')})`;
      case 'ppt_generate_native_slides': {
        const count = Array.isArray(a.slides) ? a.slides.length : 0;
        return `按母版配色生成并插入 ${count} 页原生幻灯片`;
      }
      case 'ppt_delete_slide':
        return `删除第 ${String(a.slideIndex)} 页幻灯片`;
      case 'ppt_insert_image': {
        const target = a.insertAsNewSlide
          ? '新建图片页'
          : `第 ${String(a.slideIndex || '当前')} 页`;
        const action = typeof a.prompt === 'string' && a.prompt.trim() && !a.imageId
          ? '生成/插入图片到'
          : '插入图片到';
        return `${action}${target}`;
      }
      default:
        return call.name;
    }
  }

  async executeTool(
    call: ToolCallRequest,
    execContext?: ToolExecutionContext,
  ): Promise<ToolCallResult> {
    try {
      switch (call.name) {
        case 'ppt_get_deck_overview':
          return await this.execGetDeckOverview(call);
        case 'ppt_read_slide':
          return await this.execReadSlide(call);
        case 'ppt_update_shape_text':
          return await this.execUpdateShapeText(call);
        case 'ppt_apply_font':
          return await this.execApplyFont(call);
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
        case 'ppt_insert_image':
          return await this.execInsertImage(call, execContext);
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

      // Save undo snapshot
      this.undoStack.push({
        kind: 'text',
        slideId,
        shapeId,
        previousText: shape.textFrame.textRange.text,
        previousFontName: canFormatFont ? shape.textFrame.textRange.font.name : undefined,
        previousFontSize: canFormatFont ? shape.textFrame.textRange.font.size : undefined,
        previousBold: canFormatFont ? shape.textFrame.textRange.font.bold : undefined,
        previousItalic: canFormatFont ? shape.textFrame.textRange.font.italic : undefined,
        previousFontColor: canFormatFont ? shape.textFrame.textRange.font.color : undefined,
        label: `第 ${resolvedIdx} 页「${shape.name}」`,
      });
      if (this.undoStack.length > 20) this.undoStack.shift();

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

  private async execApplyFont(call: ToolCallRequest): Promise<ToolCallResult> {
    if (!supportsPptApi('1.4')) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: '当前 PowerPoint 版本不支持 PowerPointApi 1.4 字体修改接口。',
      };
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

    const requestedIndices = Array.isArray(call.args.slideIndices)
      ? Array.from(
          new Set(
            call.args.slideIndices
              .map((n) => Number(n))
              .filter((n) => Number.isInteger(n) && n >= 1),
          ),
        ).sort((a, b) => a - b)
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

      const targetIndices =
        requestedIndices.length > 0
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
        this.undoStack.push({
          kind: 'font-batch',
          items: undoItems,
          label: `${scopeLabel}（改为 ${fontName}）`,
        });
        if (this.undoStack.length > 20) this.undoStack.shift();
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
}
