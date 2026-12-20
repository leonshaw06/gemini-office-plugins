import type {
  CitationTarget,
  ToolCallRequest,
  ToolCallResult,
  ToolDefinition,
} from '@gemini-office/shared';
import {
  getOfficeDocumentFileName,
  subscribeOfficeSelectionChanged,
  type HostAdapter,
  type HostContextSnapshot,
  type SelectionQuote,
} from '../../core/hostAdapter';

function supportsWordApi(version: string): boolean {
  try {
    return Boolean(Office?.context?.requirements?.isSetSupported('WordApi', version));
  } catch {
    return false;
  }
}

const WORD_TOOLS: ToolDefinition[] = [
  {
    name: 'word_get_outline',
    description:
      '获取当前 Word 文档的全景大纲：所有标题段落（含 0-based 段落索引）、总段落数、表格数、批注与修订数量、当前修订模式状态。适合先快速掌握全文结构。',
    category: 'read',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {},
    },
  },
  {
    name: 'word_read_paragraphs',
    description:
      '按段落索引范围分页读取 Word 正文内容与样式名（索引从 0 开始，与 word_get_outline 及引用 [[word:p:idx]] 严格一致）。',
    category: 'read',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        startIndex: {
          type: 'integer',
          description: '起始段落索引（默认 0）',
        },
        count: {
          type: 'integer',
          description: '读取段落数量（默认 40，最多 100）',
        },
      },
    },
  },
  {
    name: 'word_read_selection',
    description: '读取用户在 Word 中当前鼠标选中的文本及其所在段落上下文。',
    category: 'read',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {},
    },
  },
  {
    name: 'word_search_text',
    description: '在整篇 Word 文档中检索关键词或条款短语，返回匹配片段与上下文预览。',
    category: 'read',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        query: {
          type: 'string',
          description: '要搜索的文本短语',
        },
        matchCase: {
          type: 'boolean',
          description: '是否区分大小写（默认 false）',
        },
      },
      required: ['query'],
    },
  },
  {
    name: 'word_read_tables',
    description: '读取文档中的原生 Word 表格内容（返回每个表格的行列数与二维文本数组）。',
    category: 'read',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        tableIndex: {
          type: 'integer',
          description: '可选，只读取指定 0-based 索引的表格；省略则返回全部表格（最多前 10 张）',
        },
      },
    },
  },
  {
    name: 'word_read_comments_and_revisions',
    description: '读取文档中已有的审阅批注（Comments）与修订记录（Tracked Changes）。',
    category: 'read',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {},
    },
  },
  {
    name: 'word_propose_edit',
    description:
      '以 Word 原生「修订模式（Tracked Changes 红线修改）」精准修改文档（默认开启修订，用户可逐条接受或拒绝）。支持四种操作：replace_text（精准替换子串，推荐用于条款微调）、replace_paragraph（替换整段并保留样式）、insert_after_paragraph（在指定段落后插入新段落）、replace_selection（替换当前选区）。',
    category: 'write',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        operation: {
          type: 'string',
          enum: [
            'replace_text',
            'replace_paragraph',
            'insert_after_paragraph',
            'replace_selection',
          ],
          description: '修改类型',
        },
        paragraphIndex: {
          type: 'integer',
          description:
            '目标段落的 0-based 索引（replace_paragraph / insert_after_paragraph 必填；replace_text 可选以缩小匹配范围）',
        },
        searchText: {
          type: 'string',
          description: '当 operation 为 replace_text 时必填：要被替换的原文精确子串',
        },
        occurrenceIndex: {
          type: 'integer',
          description: '当 replace_text 存在多处匹配时，指定第几处（0-based，默认 0）',
        },
        newText: {
          type: 'string',
          description: '替换后的新文本或插入的文本内容（多段可用换行符分隔）',
        },
        style: {
          type: 'string',
          description: '可选：插入新段落时应用的 Word 样式名，如 Heading 2、Normal',
        },
        trackChanges: {
          type: 'boolean',
          description: '是否启用 Word 原生修订模式记录红线变更（强烈建议保持默认 true）',
        },
      },
      required: ['operation', 'newText'],
    },
  },
  {
    name: 'word_add_comment',
    description: '在指定段落、关键词短语或当前选区上添加 Word 原生审阅批注（适合合同风险提示与论文审稿意见）。',
    category: 'write',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        commentText: {
          type: 'string',
          description: '批注正文内容',
        },
        paragraphIndex: {
          type: 'integer',
          description: '可选：锚定到指定 0-based 段落索引',
        },
        searchText: {
          type: 'string',
          description: '可选：锚定到精确匹配的短语（优先于整段，定位更精细）',
        },
        useSelection: {
          type: 'boolean',
          description: '可选：若为 true 则锚定到用户当前选区',
        },
      },
      required: ['commentText'],
    },
  },
  {
    name: 'word_insert_table',
    description: '在文档末尾或指定段落后插入一张原生 Word 表格，并自动设置首行标题加粗。',
    category: 'write',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        headers: {
          type: 'array',
          items: { type: 'string' },
          description: '表头列名数组',
        },
        rows: {
          type: 'array',
          items: {
            type: 'array',
            items: { type: 'string' },
          },
          description: '数据行二维字符串数组',
        },
        afterParagraphIndex: {
          type: 'integer',
          description: '可选：插入到指定 0-based 段落之后；省略则插入文档末尾',
        },
      },
      required: ['headers', 'rows'],
    },
  },
  {
    name: 'word_insert_formatted_html',
    description:
      '插入带富文本排版的 HTML 内容（如标题 <h2>、加粗 <strong>、项目符号 <ul><li>），适用于起草完整新章节并保留排版层次。',
    category: 'write',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        html: {
          type: 'string',
          description: '干净的语义化 HTML 片段',
        },
        location: {
          type: 'string',
          enum: ['end', 'selection', 'after_paragraph'],
          description: '插入位置（默认 end）',
        },
        paragraphIndex: {
          type: 'integer',
          description: '当 location 为 after_paragraph 时必填（0-based）',
        },
        trackChanges: {
          type: 'boolean',
          description: '是否开启原生修订模式记录插入（默认 true）',
        },
      },
      required: ['html'],
    },
  },
  {
    name: 'word_resolve_tracked_changes',
    description: '按用户明确要求批量接受（accept）或拒绝（reject）文档中的修订记录（需要 WordApi 1.7+）。',
    category: 'write',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        action: {
          type: 'string',
          enum: ['accept', 'reject'],
          description: '执行接受还是拒绝',
        },
        containsText: {
          type: 'string',
          description: '可选：仅处理包含该关键词的修订；留空则处理全部修订',
        },
      },
      required: ['action'],
    },
  },
];

async function withTrackedChanges<T>(
  context: Word.RequestContext,
  enableTracking: boolean,
  fn: () => Promise<T>,
): Promise<{ value: T; tracked: boolean }> {
  const canTrack = enableTracking && supportsWordApi('1.4');
  if (!canTrack) {
    return { value: await fn(), tracked: false };
  }

  const doc = context.document;
  doc.load('changeTrackingMode');
  await context.sync();
  const prevMode = doc.changeTrackingMode;

  const needSwitch = prevMode === Word.ChangeTrackingMode.off;
  if (needSwitch) {
    doc.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
    await context.sync();
  }

  try {
    const value = await fn();
    return { value, tracked: true };
  } finally {
    if (needSwitch) {
      doc.changeTrackingMode = prevMode;
      await context.sync();
    }
  }
}

export class WordHostAdapter implements HostAdapter {
  readonly host = 'word' as const;
  readonly displayName = 'Word';

  async detectCapabilities(): Promise<string[]> {
    const caps: string[] = ['WordApi 1.3'];
    for (const v of ['1.4', '1.5', '1.6', '1.7', '1.8']) {
      if (supportsWordApi(v)) caps.push(`WordApi ${v}`);
    }
    return caps;
  }

  async getLiveSelection(): Promise<SelectionQuote | null> {
    return Word.run(async (context) => {
      const sel = context.document.getSelection();
      sel.load('text');
      await context.sync();
      const text = sel.text
        .replace(/\r\n/g, '\n')
        .replace(/\r/g, '\n')
        .replace(/\u0007/g, '')
        .trim();
      if (!text) return null;

      const fileName = getOfficeDocumentFileName();
      let source = 'word:selection';
      let locationParts: string[] = [];

      try {
        const selParas = sel.paragraphs;
        selParas.load('items/text,items/style');
        const cell = sel.parentTableCellOrNullObject;
        cell.load('isNullObject,rowIndex,cellIndex');
        await context.sync();

        let firstNonEmptyIdx = selParas.items.findIndex((p) => p.text.trim().length > 0);
        if (firstNonEmptyIdx < 0) firstNonEmptyIdx = 0;
        let lastNonEmptyIdx = firstNonEmptyIdx;
        for (let i = selParas.items.length - 1; i >= firstNonEmptyIdx; i--) {
          if (selParas.items[i]!.text.trim().length > 0) {
            lastNonEmptyIdx = i;
            break;
          }
        }
        const effectiveParaCount = Math.max(1, lastNonEmptyIdx - firstNonEmptyIdx + 1);
        const anchorPara = selParas.items[firstNonEmptyIdx];

        let startParaIdx: number | null = null;
        let nearestHeading = '';

        if (anchorPara) {
          try {
            const prefixRange = context.document.body
              .getRange(Word.RangeLocation.start)
              .expandTo(anchorPara.getRange(Word.RangeLocation.content));
            const prefixParas = prefixRange.paragraphs;
            prefixParas.load('items/style,items/text');
            await context.sync();

            if (prefixParas.items.length > 0) {
              startParaIdx = prefixParas.items.length - 1;
              // Walk backward to locate the nearest heading above this paragraph
              for (let i = startParaIdx - 1; i >= 0; i--) {
                const p = prefixParas.items[i]!;
                const pt = p.text.trim();
                if (pt && /heading|标题|title/i.test(p.style)) {
                  nearestHeading = pt.length > 18 ? `${pt.slice(0, 18)}…` : pt;
                  break;
                }
              }
            }
          } catch {
            // Selection may live outside main body story (e.g. header, footer, or text box)
          }
        }

        if (startParaIdx !== null) {
          const endParaIdx = startParaIdx + effectiveParaCount - 1;
          source =
            endParaIdx > startParaIdx
              ? `word:p:${startParaIdx}-${endParaIdx}`
              : `word:p:${startParaIdx}`;
          locationParts.push(
            endParaIdx > startParaIdx
              ? `第 ${startParaIdx + 1}-${endParaIdx + 1} 段`
              : `第 ${startParaIdx + 1} 段`,
          );
        }

        if (!cell.isNullObject) {
          locationParts.push(`表格 第${cell.rowIndex + 1}行第${cell.cellIndex + 1}列`);
        }

        if (nearestHeading) {
          locationParts.push(nearestHeading);
        }
      } catch {
        // Fallback cleanly if extended selection metadata cannot be queried
      }

      if (locationParts.length === 0) {
        locationParts = [`Word 选区 · ${text.length} 字`];
      }
      if (fileName) {
        locationParts.push(fileName);
      }

      return {
        source,
        label: locationParts.join(' · '),
        text,
      };
    });
  }

  subscribeSelectionChanged(onChange: () => void): () => void {
    return subscribeOfficeSelectionChanged(onChange);
  }

  async getContextSnapshot(): Promise<HostContextSnapshot> {
    return Word.run(async (context) => {
      const body = context.document.body;
      const selection = context.document.getSelection();
      const paragraphs = body.paragraphs;
      const tables = body.tables;

      selection.load('text');
      paragraphs.load('items/text,items/style');
      tables.load('items');

      const hasTrackApi = supportsWordApi('1.4');
      if (hasTrackApi) {
        context.document.load('changeTrackingMode');
      }
      await context.sync();

      const selText = selection.text.trim();
      const totalParas = paragraphs.items.length;
      const totalTables = tables.items.length;
      const trackingState = hasTrackApi ? String(context.document.changeTrackingMode) : 'Unknown';

      const headings = paragraphs.items
        .map((p, idx) => ({ idx, text: p.text.trim(), style: p.style }))
        .filter((p) => p.text.length > 0 && /heading|标题|title/i.test(p.style))
        .slice(0, 15);

      const badgeParts: string[] = [];
      if (selText.length > 0) {
        badgeParts.push(`已选中 ${selText.length} 字`);
      }
      badgeParts.push(`共 ${totalParas} 段`);
      if (totalTables > 0) badgeParts.push(`${totalTables} 表`);
      if (hasTrackApi) {
        badgeParts.push(
          trackingState === Word.ChangeTrackingMode.off ? '修订:关' : '修订:开',
        );
      }

      const promptLines = [
        `- 文档统计：共 ${totalParas} 个段落，${totalTables} 张表格，原生修订状态=${trackingState}`,
        selText
          ? `- 当前选中文本（${selText.length} 字）：\n"""\n${selText.slice(0, 3000)}\n"""`
          : '- 当前未选中特定文本（光标处无选区）。',
      ];
      if (headings.length > 0) {
        promptLines.push(
          `- 文档标题大纲预览：\n${headings
            .map((h) => `  [p:${h.idx}] (${h.style}) ${h.text.slice(0, 80)}`)
            .join('\n')}`,
        );
      }

      return {
        badge: badgeParts.join(' · '),
        promptContext: promptLines.join('\n'),
        selectionText: selText || undefined,
      };
    });
  }

  getSystemPromptAddon(): string {
    return [
      '你是 Word 专业文档编辑与合同审阅专家（对标 Claude for Word 体验）：',
      '1. 修改正文时优先调用 `word_propose_edit` 并保持 `trackChanges: true`，以 Word 原生红线修订（Tracked Changes）形式提交建议，让用户可逐条接受或拒绝。',
      '2. 局部改词优先用 `operation: "replace_text"`（配合 `paragraphIndex` 与精确 `searchText`），避免整段重写导致原有加粗/斜体/编号样式丢失。',
      '3. 审阅风险条款或学术批注时，可同时结合 `word_add_comment` 留评与 `word_propose_edit` 给修改案。',
      '4. 在总结和答复中请务必附带可点击段落引用，例如 `[[word:p:5|第6段]]` 或 `[[word:search:违约责任|违约条款]]`。',
    ].join('\n');
  }

  getTools(): ToolDefinition[] {
    return WORD_TOOLS;
  }

  describeActionPreview(call: ToolCallRequest): string {
    const a = call.args;
    switch (call.name) {
      case 'word_get_outline':
        return '获取 Word 文档大纲与结构统计';
      case 'word_read_paragraphs':
        return `读取段落 #${Number(a.startIndex ?? 0) + 1} 起共 ${Number(a.count ?? 40)} 段`;
      case 'word_read_selection':
        return '读取当前选中文本';
      case 'word_search_text':
        return `搜索文本「${String(a.query || '')}」`;
      case 'word_read_tables':
        return a.tableIndex !== undefined
          ? `读取第 ${Number(a.tableIndex) + 1} 张表格`
          : '读取文档表格';
      case 'word_read_comments_and_revisions':
        return '读取审阅批注与修订记录';
      case 'word_propose_edit': {
        const op = String(a.operation || '');
        const trackLabel = a.trackChanges === false ? '直接修改' : '红线修订';
        if (op === 'replace_text') {
          return `${trackLabel}：替换「${String(a.searchText || '').slice(0, 24)}」`;
        }
        if (op === 'replace_paragraph') {
          return `${trackLabel}：改写第 ${Number(a.paragraphIndex ?? 0) + 1} 段`;
        }
        if (op === 'insert_after_paragraph') {
          return `${trackLabel}：在第 ${Number(a.paragraphIndex ?? 0) + 1} 段后插入内容`;
        }
        return `${trackLabel}：替换当前选区`;
      }
      case 'word_add_comment':
        return `添加批注：${String(a.commentText || '').slice(0, 32)}`;
      case 'word_insert_table':
        return `插入 Word 表格（${Array.isArray(a.rows) ? a.rows.length : 0} 行）`;
      case 'word_insert_formatted_html':
        return '插入格式化章节内容 (HTML)';
      case 'word_resolve_tracked_changes':
        return a.action === 'accept' ? '批量接受修订记录' : '批量拒绝修订记录';
      default:
        return call.name;
    }
  }

  async executeTool(call: ToolCallRequest): Promise<ToolCallResult> {
    try {
      switch (call.name) {
        case 'word_get_outline':
          return await this.execGetOutline(call);
        case 'word_read_paragraphs':
          return await this.execReadParagraphs(call);
        case 'word_read_selection':
          return await this.execReadSelection(call);
        case 'word_search_text':
          return await this.execSearchText(call);
        case 'word_read_tables':
          return await this.execReadTables(call);
        case 'word_read_comments_and_revisions':
          return await this.execReadCommentsAndRevisions(call);
        case 'word_propose_edit':
          return await this.execProposeEdit(call);
        case 'word_add_comment':
          return await this.execAddComment(call);
        case 'word_insert_table':
          return await this.execInsertTable(call);
        case 'word_insert_formatted_html':
          return await this.execInsertFormattedHtml(call);
        case 'word_resolve_tracked_changes':
          return await this.execResolveTrackedChanges(call);
        default:
          return {
            callId: call.id,
            name: call.name,
            ok: false,
            error: `未知 Word 工具: ${call.name}`,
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
    if (target.host !== 'word') return;
    await Word.run(async (context) => {
      if (target.kind === 'paragraph') {
        const paragraphs = context.document.body.paragraphs;
        paragraphs.load('items');
        await context.sync();
        const para = paragraphs.items[target.index];
        if (!para) {
          throw new Error(`未找到段落索引 ${target.index}`);
        }
        para.select(Word.SelectionMode.select);
        await context.sync();
      } else if (target.kind === 'search') {
        const matches = context.document.body.search(target.query, {
          matchCase: false,
          ignorePunct: true,
        });
        matches.load('items');
        await context.sync();
        const first = matches.items[0];
        if (!first) {
          throw new Error(`文档中未找到「${target.query}」`);
        }
        first.select(Word.SelectionMode.select);
        await context.sync();
      }
    });
  }

  private async execGetOutline(call: ToolCallRequest): Promise<ToolCallResult> {
    const data = await Word.run(async (context) => {
      const body = context.document.body;
      const paragraphs = body.paragraphs;
      const tables = body.tables;
      paragraphs.load('items/text,items/style');
      tables.load('items');

      const hasComments = supportsWordApi('1.4');
      const hasTrackRead = supportsWordApi('1.6');
      const comments = hasComments ? body.getComments() : null;
      const tracked = hasTrackRead ? body.getTrackedChanges() : null;
      if (comments) comments.load('items');
      if (tracked) tracked.load('items');
      if (hasComments) context.document.load('changeTrackingMode');

      await context.sync();

      const headings = paragraphs.items
        .map((p, index) => ({ index, style: p.style, text: p.text.trim() }))
        .filter((p) => p.text.length > 0 && /heading|标题|title/i.test(p.style));

      const nonEmptyPreview = paragraphs.items
        .map((p, index) => ({ index, style: p.style, text: p.text.trim() }))
        .filter((p) => p.text.length > 0)
        .slice(0, 12)
        .map((p) => ({ index: p.index, style: p.style, snippet: p.text.slice(0, 100) }));

      return {
        totalParagraphs: paragraphs.items.length,
        totalTables: tables.items.length,
        totalComments: comments ? comments.items.length : null,
        totalTrackedChanges: tracked ? tracked.items.length : null,
        changeTrackingMode: hasComments ? String(context.document.changeTrackingMode) : null,
        headings,
        firstParagraphsPreview: headings.length === 0 ? nonEmptyPreview : undefined,
      };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `${data.totalParagraphs} 段 · ${data.headings.length} 个标题 · ${data.totalTables} 张表`,
      output: data,
    };
  }

  private async execReadParagraphs(call: ToolCallRequest): Promise<ToolCallResult> {
    const startIndex = Math.max(0, Number(call.args.startIndex ?? 0));
    const count = Math.min(100, Math.max(1, Number(call.args.count ?? 40)));

    const data = await Word.run(async (context) => {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load('items/text,items/style,items/isListItem');
      await context.sync();

      const total = paragraphs.items.length;
      const slice = paragraphs.items.slice(startIndex, startIndex + count).map((p, offset) => ({
        index: startIndex + offset,
        style: p.style,
        isListItem: p.isListItem,
        text: p.text,
      }));

      return {
        totalParagraphs: total,
        startIndex,
        returnedCount: slice.length,
        hasMore: startIndex + slice.length < total,
        paragraphs: slice,
      };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已读 ${data.returnedCount} 段（共 ${data.totalParagraphs} 段）`,
      output: data,
    };
  }

  private async execReadSelection(call: ToolCallRequest): Promise<ToolCallResult> {
    const data = await Word.run(async (context) => {
      const sel = context.document.getSelection();
      const selParas = sel.paragraphs;
      sel.load('text');
      selParas.load('items/text,items/style');
      await context.sync();

      return {
        selectedText: sel.text,
        paragraphCount: selParas.items.length,
        paragraphs: selParas.items.map((p) => ({ style: p.style, text: p.text })),
      };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: data.selectedText
        ? `已读选区（${data.selectedText.length} 字）`
        : '当前无选中内容',
      output: data,
    };
  }

  private async execSearchText(call: ToolCallRequest): Promise<ToolCallResult> {
    const query = String(call.args.query || '').trim();
    if (!query) {
      return { callId: call.id, name: call.name, ok: false, error: 'query 不能为空' };
    }
    const matchCase = Boolean(call.args.matchCase);

    const data = await Word.run(async (context) => {
      const body = context.document.body;
      const allParas = body.paragraphs;
      allParas.load('items/text');
      await context.sync();

      const needle = matchCase ? query : query.toLowerCase();
      const hits: Array<{ paragraphIndex: number; snippet: string }> = [];
      allParas.items.forEach((p, idx) => {
        const hay = matchCase ? p.text : p.text.toLowerCase();
        if (hay.includes(needle)) {
          hits.push({ paragraphIndex: idx, snippet: p.text.slice(0, 260) });
        }
      });

      return {
        query,
        matchCount: hits.length,
        matches: hits.slice(0, 30),
      };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `命中 ${data.matchCount} 个段落`,
      output: data,
    };
  }

  private async execReadTables(call: ToolCallRequest): Promise<ToolCallResult> {
    const tableIndex =
      call.args.tableIndex !== undefined ? Number(call.args.tableIndex) : undefined;

    const data = await Word.run(async (context) => {
      const tables = context.document.body.tables;
      tables.load('items/rowCount,items/values');
      await context.sync();

      const total = tables.items.length;
      const selected =
        tableIndex !== undefined
          ? tables.items[tableIndex]
            ? [{ index: tableIndex, table: tables.items[tableIndex]! }]
            : []
          : tables.items.slice(0, 10).map((table, index) => ({ index, table }));

      return {
        totalTables: total,
        tables: selected.map(({ index, table }) => ({
          index,
          rowCount: table.rowCount,
          values: table.values,
        })),
      };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已读取 ${data.tables.length}/${data.totalTables} 张表格`,
      output: data,
    };
  }

  private async execReadCommentsAndRevisions(call: ToolCallRequest): Promise<ToolCallResult> {
    const data = await Word.run(async (context) => {
      const body = context.document.body;
      const commentList: Array<{
        author: string;
        content: string;
        resolved: boolean;
        anchoredText: string;
      }> = [];
      const revisionList: Array<{
        author: string;
        type: string;
        text: string;
        date: string;
      }> = [];

      if (supportsWordApi('1.4')) {
        const comments = body.getComments();
        comments.load('items/authorName,items/content,items/resolved');
        await context.sync();
        const ranges = comments.items.slice(0, 30).map((c) => c.getRange());
        ranges.forEach((r) => r.load('text'));
        await context.sync();
        comments.items.slice(0, 30).forEach((c, i) => {
          commentList.push({
            author: c.authorName,
            content: c.content,
            resolved: c.resolved,
            anchoredText: ranges[i]?.text || '',
          });
        });
      }

      if (supportsWordApi('1.6')) {
        const changes = body.getTrackedChanges();
        changes.load('items/author,items/type,items/text,items/date');
        await context.sync();
        changes.items.slice(0, 50).forEach((tc) => {
          revisionList.push({
            author: tc.author,
            type: String(tc.type),
            text: tc.text,
            date: tc.date ? new Date(tc.date).toISOString() : '',
          });
        });
      }

      return {
        comments: commentList,
        trackedChanges: revisionList,
      };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `${data.comments.length} 条批注 · ${data.trackedChanges.length} 条修订`,
      output: data,
    };
  }

  private async execProposeEdit(call: ToolCallRequest): Promise<ToolCallResult> {
    const operation = String(call.args.operation || '');
    const newText = String(call.args.newText ?? '');
    const paragraphIndex =
      call.args.paragraphIndex !== undefined ? Number(call.args.paragraphIndex) : undefined;
    const searchText = call.args.searchText !== undefined ? String(call.args.searchText) : '';
    const occurrenceIndex = Math.max(0, Number(call.args.occurrenceIndex ?? 0));
    const style = call.args.style !== undefined ? String(call.args.style) : undefined;
    const trackChanges = call.args.trackChanges !== false;

    const result = await Word.run(async (context) => {
      return withTrackedChanges(context, trackChanges, async () => {
        const body = context.document.body;

        if (operation === 'replace_selection') {
          const sel = context.document.getSelection();
          sel.insertText(newText, Word.InsertLocation.replace);
          await context.sync();
          return { operation, detail: '已替换当前选区内容' };
        }

        if (operation === 'replace_text') {
          if (!searchText) {
            throw new Error('replace_text 必须提供 searchText 参数');
          }
          let scope: Word.Body | Word.Paragraph = body;
          if (paragraphIndex !== undefined) {
            const paragraphs = body.paragraphs;
            paragraphs.load('items');
            await context.sync();
            const targetPara = paragraphs.items[paragraphIndex];
            if (!targetPara) {
              throw new Error(`段落索引 ${paragraphIndex} 越界`);
            }
            scope = targetPara;
          }

          const matches = scope.search(searchText, { matchCase: false });
          matches.load('items');
          await context.sync();

          const hit = matches.items[occurrenceIndex];
          if (!hit) {
            throw new Error(`未找到精确匹配文本「${searchText}」`);
          }
          hit.insertText(newText, Word.InsertLocation.replace);
          await context.sync();
          return {
            operation,
            paragraphIndex,
            replacedText: searchText,
            newText,
          };
        }

        if (operation === 'replace_paragraph' || operation === 'insert_after_paragraph') {
          if (paragraphIndex === undefined) {
            throw new Error(`${operation} 必须提供 paragraphIndex 参数`);
          }
          const paragraphs = body.paragraphs;
          paragraphs.load('items/style');
          await context.sync();

          const targetPara = paragraphs.items[paragraphIndex];
          if (!targetPara) {
            throw new Error(`段落索引 ${paragraphIndex} 越界（共 ${paragraphs.items.length} 段）`);
          }

          if (operation === 'replace_paragraph') {
            const origStyle = targetPara.style;
            targetPara.insertText(newText, Word.InsertLocation.replace);
            if (style || origStyle) {
              targetPara.style = style || origStyle;
            }
            await context.sync();
            return { operation, paragraphIndex, style: style || origStyle };
          } else {
            const lines = newText.split(/\r?\n/).filter((l) => l.length > 0);
            let anchor: Word.Paragraph = targetPara;
            for (const line of lines) {
              anchor = anchor.insertParagraph(line, Word.InsertLocation.after);
              if (style) {
                anchor.style = style;
              }
            }
            await context.sync();
            return { operation, afterParagraphIndex: paragraphIndex, insertedParagraphs: lines.length };
          }
        }

        throw new Error(`不支持的 operation: ${operation}`);
      });
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: result.tracked ? '已以 Word 原生修订（红线）写入' : '已直接写入文档',
      output: { ...result.value, trackedChangesApplied: result.tracked },
    };
  }

  private async execAddComment(call: ToolCallRequest): Promise<ToolCallResult> {
    if (!supportsWordApi('1.4')) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: '当前 Word 版本不支持 WordApi 1.4 批注接口。',
      };
    }

    const commentText = String(call.args.commentText || '').trim();
    if (!commentText) {
      return { callId: call.id, name: call.name, ok: false, error: 'commentText 不能为空' };
    }
    const paragraphIndex =
      call.args.paragraphIndex !== undefined ? Number(call.args.paragraphIndex) : undefined;
    const searchText = call.args.searchText ? String(call.args.searchText) : '';
    const useSelection = Boolean(call.args.useSelection);

    const out = await Word.run(async (context) => {
      const body = context.document.body;
      let targetRange: Word.Range;

      if (useSelection) {
        targetRange = context.document.getSelection();
      } else if (searchText) {
        let scope: Word.Body | Word.Paragraph = body;
        if (paragraphIndex !== undefined) {
          const paras = body.paragraphs;
          paras.load('items');
          await context.sync();
          if (paras.items[paragraphIndex]) scope = paras.items[paragraphIndex]!;
        }
        const matches = scope.search(searchText, { matchCase: false });
        matches.load('items');
        await context.sync();
        if (!matches.items[0]) {
          throw new Error(`未找到批注锚点文本「${searchText}」`);
        }
        targetRange = matches.items[0];
      } else if (paragraphIndex !== undefined) {
        const paras = body.paragraphs;
        paras.load('items');
        await context.sync();
        const para = paras.items[paragraphIndex];
        if (!para) throw new Error(`段落索引 ${paragraphIndex} 越界`);
        targetRange = para.getRange();
      } else {
        targetRange = context.document.getSelection();
      }

      targetRange.insertComment(commentText);
      await context.sync();
      return { commentText, paragraphIndex, searchText: searchText || undefined };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: '已添加 Word 原生批注',
      output: out,
    };
  }

  private async execInsertTable(call: ToolCallRequest): Promise<ToolCallResult> {
    const headers = Array.isArray(call.args.headers)
      ? call.args.headers.map((v) => String(v))
      : [];
    const rows = Array.isArray(call.args.rows)
      ? call.args.rows.map((r) => (Array.isArray(r) ? r.map((v) => String(v)) : [String(r)]))
      : [];

    if (headers.length === 0) {
      return { callId: call.id, name: call.name, ok: false, error: 'headers 不能为空' };
    }

    const colCount = headers.length;
    const normalizedRows = rows.map((r) => {
      const padded = [...r];
      while (padded.length < colCount) padded.push('');
      return padded.slice(0, colCount);
    });
    const values = [headers, ...normalizedRows];
    const afterParagraphIndex =
      call.args.afterParagraphIndex !== undefined
        ? Number(call.args.afterParagraphIndex)
        : undefined;

    await Word.run(async (context) => {
      let table: Word.Table;
      if (afterParagraphIndex !== undefined) {
        const paras = context.document.body.paragraphs;
        paras.load('items');
        await context.sync();
        const anchor = paras.items[afterParagraphIndex];
        if (!anchor) throw new Error(`段落索引 ${afterParagraphIndex} 越界`);
        table = anchor.insertTable(values.length, colCount, Word.InsertLocation.after, values);
      } else {
        table = context.document.body.insertTable(
          values.length,
          colCount,
          Word.InsertLocation.end,
          values,
        );
      }
      table.headerRowCount = 1;
      table.styleBuiltIn = Word.BuiltInStyleName.gridTable4_Accent1;
      await context.sync();
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已插入 ${values.length}×${colCount} 原生表格`,
      output: { rows: values.length, columns: colCount },
    };
  }

  private async execInsertFormattedHtml(call: ToolCallRequest): Promise<ToolCallResult> {
    const html = String(call.args.html || '');
    if (!html.trim()) {
      return { callId: call.id, name: call.name, ok: false, error: 'html 不能为空' };
    }
    const location = String(call.args.location || 'end');
    const paragraphIndex =
      call.args.paragraphIndex !== undefined ? Number(call.args.paragraphIndex) : undefined;
    const trackChanges = call.args.trackChanges !== false;

    const res = await Word.run(async (context) => {
      return withTrackedChanges(context, trackChanges, async () => {
        if (location === 'selection') {
          context.document.getSelection().insertHtml(html, Word.InsertLocation.replace);
        } else if (location === 'after_paragraph' && paragraphIndex !== undefined) {
          const paras = context.document.body.paragraphs;
          paras.load('items');
          await context.sync();
          const anchor = paras.items[paragraphIndex];
          if (!anchor) throw new Error(`段落索引 ${paragraphIndex} 越界`);
          anchor.getRange().insertHtml(html, Word.InsertLocation.after);
        } else {
          context.document.body.insertHtml(html, Word.InsertLocation.end);
        }
        await context.sync();
        return { location, paragraphIndex };
      });
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: res.tracked ? '已插入格式化内容（修订模式）' : '已插入格式化内容',
      output: { ...res.value, trackedChangesApplied: res.tracked },
    };
  }

  private async execResolveTrackedChanges(call: ToolCallRequest): Promise<ToolCallResult> {
    if (!supportsWordApi('1.7')) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: '当前 Word 版本不支持 WordApi 1.7 自动接受/拒绝修订接口，请在 Word「审阅」选项卡中操作。',
      };
    }

    const action = call.args.action === 'reject' ? 'reject' : 'accept';
    const containsText = call.args.containsText ? String(call.args.containsText) : '';

    const count = await Word.run(async (context) => {
      const changes = context.document.body.getTrackedChanges();
      changes.load('items/text');
      await context.sync();

      let handled = 0;
      for (const tc of changes.items) {
        if (containsText && !tc.text.includes(containsText)) continue;
        if (action === 'accept') {
          tc.accept();
        } else {
          tc.reject();
        }
        handled++;
      }
      await context.sync();
      return handled;
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已${action === 'accept' ? '接受' : '拒绝'} ${count} 条修订`,
      output: { action, handledCount: count },
    };
  }
}
