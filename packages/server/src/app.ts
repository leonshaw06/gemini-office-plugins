import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { Hono } from 'hono';
import { cors } from 'hono/cors';
import { streamSSE } from 'hono/streaming';
import type {
  BubbleActionEvent,
  BubbleActionType,
  ChatStreamRequest,
  OfficeHostType,
  PdfContextChangedEvent,
  PptBuildRequest,
  SelectionBoundsPt,
  SelectionKind,
  SelectionProbeEvent,
  SelectionStateSnapshot,
  SelectionSyncReason,
  StreamEvent,
} from '@gemini-office/shared';
import {
  loadConfig,
  resolveProvider,
  saveConfig,
  toPublicConfig,
  type SaveConfigPatch,
} from './config/store.js';
import { generateGeminiImage, getProviderAdapter } from './providers/index.js';
import { fetchWebPageMarkdown, runPluggableWebSearch } from './system/webTools.js';
import { mcpManager } from './system/mcpClient.js';
import { isSafePythonExecutablePath, probePythonRuntime, runPythonInSandbox } from './system/pythonSandbox.js';
import {
  clearArtifacts,
  deleteArtifact,
  getArtifact,
  listArtifacts,
  upsertArtifact,
  type UpsertArtifactInput,
} from './workspace/store.js';
import {
  compactAllConversationMedia,
  deleteConversation,
  deleteConversations,
  getConversation,
  isValidConversationId,
  listConversations,
  saveConversation,
  type SaveConversationInput,
} from './conversations/store.js';
import { pickLocalFolder } from './system/pickFolder.js';
import { pickLocalPdfFile } from './system/pickFile.js';
import { applyPptCropViaCom, type PptComCropState } from './system/pptCropCom.js';
import {
  exportPptSlideImageViaCom,
  readPptNotesViaCom,
  setPptNotesViaCom,
  setPptShapeZOrderViaCom,
  type PptZOrderCommand,
} from './system/pptSlideCom.js';
import {
  applyOfficeCropViaCom,
  exportWordVisualViaCom,
  inspectOfficeVisualSelection,
  type ComVisualHost,
} from './system/officeVisualCom.js';
import {
  formatWordTableViaCom,
  inspectWordTablesViaCom,
  type WordCellHorizontalAlignment,
  type WordCellVerticalAlignment,
  type WordRowHeightRule,
  type WordTableAlignment,
  type WordTableAutoFitMode,
  type WordTableColumnSpec,
  type WordTableLayoutSnapshot,
  type WordTablePaddingPt,
} from './system/wordTableCom.js';
import {
  buildNativeSlidesBase64,
  extractShapeImageFromPptx,
  parsePptxTheme,
} from './ooxml/pptEngine.js';
import {
  extractExcelShapeImageFromXlsx,
  extractWordShapeImageFromDocx,
} from './ooxml/officeMedia.js';
import { getActiveAcrobatDoc, navigateAcrobatPage } from './system/acrobatCom.js';
import {
  addPdfAnnotations,
  deletePdfAnnotations,
  editPdfBodyText,
  extractPdfSelection,
  extractPdfTables,
  getActivePdfDocWithPin,
  getPdfOutline,
  insertPdfImage,
  lockPdf,
  managePdfPages,
  navigatePdfToQuote,
  probePdfEngine,
  readPdfAnnotations,
  readPdfPages,
  renderPdfPage,
  resolveActiveOrExplicitPdfPath,
  restorePdfSnapshot,
  searchPdfText,
  setPinnedPdf,
  undoPdfAnnotations,
  unlockPdf,
  type PdfAnnotationInput,
  type PdfBodyTextEditInput,
  type PdfManagePagesAction,
} from './system/pdfEngine.js';
import { listPdfBackupSnapshots } from './system/pdfBackupStore.js';
import { runPdfOp } from './system/pdfAdvanced.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ADDIN_DIST_DIR = path.resolve(__dirname, '..', '..', 'addin', 'dist');

const MIME_TYPES: Record<string, string> = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.png': 'image/png',
  '.svg': 'image/svg+xml',
  '.ico': 'image/x-icon',
  '.woff2': 'font/woff2',
  '.woff': 'font/woff',
  '.ttf': 'font/ttf',
  '.map': 'application/json',
};

export function createApp(): Hono {
  const app = new Hono();

  let currentSelection: SelectionStateSnapshot | null = null;
let lastPdfExtract: {
  filePath?: string;
  page: number;
  rect?: [number, number, number, number];
  text: string;
  at: number;
} | null = null;
  let lastSelectionTimestamp = 0;
  const selectionListeners = new Set<(snap: SelectionStateSnapshot) => void>();
  const focusTaskpaneListeners = new Set<
    (payload: { host: OfficeHostType; ts: number; expandOnly?: boolean }) => void
  >();

  interface BubbleClient {
    host?: OfficeHostType;
    clientId?: string;
    docId?: string;
    sendAction: (ev: BubbleActionEvent) => void;
    sendProbe: (ev: SelectionProbeEvent) => void;
    sendPdfContextChanged: (ev: PdfContextChangedEvent) => void;
  }

  const bubbleClients = new Set<BubbleClient>();
  const lastActiveClientByHost = new Map<OfficeHostType, string>();
  const lastActiveDocByHost = new Map<OfficeHostType, string>();
  const lastActiveWindowByHost = new Map<OfficeHostType, string>();
  const pendingWindowByHost = new Map<OfficeHostType, { windowKey: string; at: number }>();
  const probePositiveClientByGesture = new Map<string, string>();
  const pendingPdfBubbleActions: BubbleActionEvent[] = [];
  const PDF_ACTION_QUEUE_TTL_MS = 15_000;
  const PDF_ACTION_QUEUE_MAX = 5;

  const nextMonotonicTimestamp = () => {
    const now = Date.now();
    lastSelectionTimestamp = now > lastSelectionTimestamp ? now : lastSelectionTimestamp + 1;
    return lastSelectionTimestamp;
  };

  const getHostClients = (host: OfficeHostType): BubbleClient[] => {
    const matches: BubbleClient[] = [];
    for (const client of bubbleClients) {
      if (client.host === host) {
        matches.push(client);
      }
    }
    return matches;
  };

  const broadcastSelection = (snap: SelectionStateSnapshot) => {
    for (const listener of selectionListeners) {
      try {
        listener(snap);
      } catch {
        // ignore broken subscriber
      }
    }
  };

  const broadcastFocusTaskpane = (payload: {
    host: OfficeHostType;
    ts: number;
    expandOnly?: boolean;
  }) => {
    for (const listener of focusTaskpaneListeners) {
      try {
        listener(payload);
      } catch {
        // ignore broken subscriber
      }
    }
  };

  const broadcastPdfContextChanged = (payload: PdfContextChangedEvent): number => {
    const pdfClients = getHostClients('pdf');
    let delivered = 0;
    for (const client of pdfClients) {
      try {
        client.sendPdfContextChanged(payload);
        delivered += 1;
      } catch {
        // ignore broken subscriber
      }
    }
    return delivered;
  };

  const deliverBubbleAction = (
    ev: BubbleActionEvent,
  ): { deliveredCount: number; targetMissing?: boolean; ambiguousTarget?: boolean } => {
    const candidates = ev.host
      ? Array.from(bubbleClients).filter((cl) => !cl.host || cl.host === ev.host)
      : Array.from(bubbleClients);

    if (candidates.length === 0) {
      return { deliveredCount: 0 };
    }

    // 1. Strict clientId targeting: deliver ONLY to matching window/client
    if (ev.targetClientId) {
      const matched = candidates.filter((cl) => cl.clientId === ev.targetClientId);
      if (matched.length === 0) {
        return { deliveredCount: 0, targetMissing: true };
      }
      let delivered = 0;
      for (const client of matched) {
        try {
          client.sendAction(ev);
          delivered += 1;
        } catch {
          // ignore broken subscriber
        }
      }
      return { deliveredCount: delivered };
    }

    // 2. Fallback: exact docId targeting when unique
    if (ev.targetDocId) {
      const matched = candidates.filter((cl) => cl.docId && cl.docId === ev.targetDocId);
      if (matched.length === 1) {
        try {
          matched[0]!.sendAction(ev);
          return { deliveredCount: 1 };
        } catch {
          return { deliveredCount: 0 };
        }
      }
    }

    // 3. Single connected client for this host
    if (candidates.length === 1) {
      try {
        candidates[0]!.sendAction(ev);
        return { deliveredCount: 1 };
      } catch {
        return { deliveredCount: 0 };
      }
    }

    // 4. Multiple clients connected with ambiguous target -> never broadcast ask across windows
    return { deliveredCount: 0, ambiguousTarget: true };
  };

  const allowedLocalPorts = new Set<string>([
    String(process.env.PORT || '3443'),
    ...(process.env.GEMINI_OFFICE_DEV_HTTP === '1' || process.env.GEMINI_OFFICE_HTTP_PORT
      ? [String(process.env.GEMINI_OFFICE_HTTP_PORT || '3444')]
      : []),
  ]);

  const isLoopbackHost = (hostname: string): boolean => {
    const h = hostname.trim().toLowerCase();
    return h === 'localhost' || h === '127.0.0.1' || h === '::1' || h === '[::1]';
  };

  const isTrustedLocalOrigin = (rawOrigin: string): boolean => {
    try {
      const parsed = new URL(rawOrigin);
      if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
        return false;
      }
      if (!isLoopbackHost(parsed.hostname)) {
        return false;
      }
      const effectivePort = parsed.port || (parsed.protocol === 'https:' ? '443' : '80');
      return allowedLocalPorts.has(effectivePort);
    } catch {
      return false;
    }
  };

  const isTrustedHostHeader = (rawHost?: string): boolean => {
    if (!rawHost || !rawHost.trim()) return true;
    const h = rawHost.trim().toLowerCase();
    // IPv6 bracketed host: [::1] or [::1]:3443
    if (h.startsWith('[')) {
      const endBracket = h.indexOf(']');
      if (endBracket < 0) return false;
      const addr = h.slice(0, endBracket + 1);
      if (addr !== '[::1]') return false;
      const rest = h.slice(endBracket + 1);
      if (!rest) return true;
      if (!rest.startsWith(':')) return false;
      return allowedLocalPorts.has(rest.slice(1));
    }
    const colonIdx = h.lastIndexOf(':');
    const hostPart = colonIdx >= 0 ? h.slice(0, colonIdx) : h;
    const portPart = colonIdx >= 0 ? h.slice(colonIdx + 1) : '';
    if (!isLoopbackHost(hostPart)) return false;
    if (!portPart) return true;
    return allowedLocalPorts.has(portPart);
  };

  const corsMiddleware = cors({
    origin: (origin) => (origin && isTrustedLocalOrigin(origin) ? origin : ''),
    allowMethods: ['GET', 'POST', 'PUT', 'DELETE', 'OPTIONS'],
    allowHeaders: ['Content-Type', 'Authorization'],
  });
  let folderPickerInFlight = false;
  const LOCAL_ONLY_PATHS = new Set([
    '/api/config/key',
    '/api/system/pick-folder',
    '/api/system/pick-pdf-file',
    '/api/conversations/compact-media',
    '/api/mcp/tools',
    '/api/mcp/call',
    '/api/mcp/reset',
    '/api/tools/python/status',
    '/api/tools/python/exec',
    '/api/ppt/crop-image-com',
    '/api/ppt/render-slide-com',
    '/api/ppt/read-notes-com',
    '/api/ppt/set-notes-com',
    '/api/ppt/zorder-com',
    '/api/office/visual-selection',
    '/api/office/crop-image-com',
    '/api/office/export-visual-com',
    '/api/word/inspect-tables-com',
    '/api/word/format-table-com',
    '/api/pdf/status',
    '/api/pdf/active',
    '/api/pdf/context-hint',
    '/api/pdf/navigate',
    '/api/pdf/outline',
    '/api/pdf/read-pages',
    '/api/pdf/search',
    '/api/pdf/extract-selection',
    '/api/pdf/annotations/read',
    '/api/pdf/annotations/add',
    '/api/pdf/annotations/delete',
    '/api/pdf/annotations/undo',
    '/api/pdf/edit-body-text',
    '/api/pdf/render-page',
    '/api/pdf/extract-tables',
    '/api/pdf/insert-image',
    '/api/pdf/manage-pages',
    '/api/pdf/restore-snapshot',
    '/api/pdf/unlock',
    '/api/pdf/lock',
    '/api/pdf/pin',
    '/api/pdf/snapshots',
    '/api/pdf/op',
  ]);

  const validateLocalSameOrigin = (headers: {
    fetchSite?: string;
    origin?: string;
    host?: string;
  }): string | null => {
    if (headers.host && !isTrustedHostHeader(headers.host)) {
      return 'Host header not allowed';
    }
    if (headers.fetchSite && headers.fetchSite.toLowerCase() === 'cross-site') {
      return 'Cross-site access denied';
    }
    if (headers.origin && !isTrustedLocalOrigin(headers.origin)) {
      return 'Origin not allowed';
    }
    return null;
  };

  app.use('/api/*', async (c, next) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
      host: c.req.header('host'),
    });
    if (denied) {
      return c.json({ ok: false, error: denied }, 403);
    }
    const isMutatingConfig = c.req.path === '/api/config' && c.req.method !== 'GET';
    if (LOCAL_ONLY_PATHS.has(c.req.path) || isMutatingConfig) {
      return next();
    }
    return corsMiddleware(c, next);
  });

  // Health check
  app.get('/api/health', (c) => {
    const config = loadConfig();
    return c.json({
      ok: true,
      service: 'gemini-office-hub',
      activeProviderId: config.activeProviderId,
      activeModel: config.activeModel,
      timestamp: Date.now(),
    });
  });

  // Config endpoints
  app.get('/api/config', (c) => {
    return c.json(toPublicConfig(loadConfig()));
  });

  app.put('/api/config', async (c) => {
    try {
      const patch = (await c.req.json()) as SaveConfigPatch;
      const saved = saveConfig(patch);
      if (patch.mcpServers !== undefined) {
        mcpManager.resetAll();
      }
      return c.json(toPublicConfig(saved));
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return c.json({ ok: false, error: message }, 400);
    }
  });

  // Reveal a saved provider API key only to same-origin / localhost callers
  app.get('/api/config/key', (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });
    if (denied) {
      return c.json({ ok: false, error: denied }, 403);
    }

    const providerId = c.req.query('providerId')?.trim();
    if (!providerId) {
      return c.json({ ok: false, error: 'Missing providerId' }, 400);
    }

    const config = loadConfig();
    const found = config.providers.find((p) => p.id === providerId);
    if (!found) {
      return c.json({ ok: false, error: 'Provider not found' }, 404);
    }

    c.header('Cache-Control', 'no-store');
    return c.json({ ok: true, providerId: found.id, apiKey: found.apiKey || '' });
  });

  // Open native OS folder picker for selecting local conversation storage directory
  app.post('/api/system/pick-folder', async (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });
    if (denied) {
      return c.json({ ok: false, error: denied }, 403);
    }
    if (folderPickerInFlight) {
      return c.json({ ok: false, error: '文件夹选择窗口已打开，请先完成选择' }, 409);
    }

    let initialDir: string | undefined;
    try {
      const body = (await c.req.json()) as { initialDir?: string };
      if (typeof body?.initialDir === 'string') {
        initialDir = body.initialDir;
      }
    } catch {
      // Allow empty body
    }

    folderPickerInFlight = true;
    try {
      const result = await pickLocalFolder(initialDir);
      return c.json({ ok: true, canceled: result.canceled, path: result.path });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return c.json({ ok: false, error: message }, 500);
    } finally {
      folderPickerInFlight = false;
    }
  });

  // Local conversation history endpoints
  app.get('/api/conversations', (c) => {
    const hostParam = c.req.query('host') as OfficeHostType | undefined;
    const q = c.req.query('q');
    const validHost =
      hostParam && ['word', 'excel', 'powerpoint', 'pdf', 'browser'].includes(hostParam)
        ? hostParam
        : undefined;
    const result = listConversations({ host: validHost, query: q });
    return c.json({ ok: true, dir: result.dir, conversations: result.conversations });
  });

  app.get('/api/conversations/:id', (c) => {
    const id = c.req.param('id');
    if (!isValidConversationId(id)) {
      return c.json({ ok: false, error: '无效的会话 ID' }, 400);
    }
    const conversation = getConversation(id);
    if (!conversation) {
      return c.json({ ok: false, error: '未找到该会话' }, 404);
    }
    return c.json({ ok: true, conversation });
  });

  app.put('/api/conversations/:id', async (c) => {
    const id = c.req.param('id');
    if (!isValidConversationId(id)) {
      return c.json({ ok: false, error: '无效的会话 ID' }, 400);
    }
    try {
      const body = (await c.req.json()) as Partial<SaveConversationInput>;
      if (!Array.isArray(body.messages)) {
        return c.json({ ok: false, error: 'messages 必须是数组' }, 400);
      }
      const saved = saveConversation({
        id,
        title: body.title,
        host: body.host || 'browser',
        model: body.model,
        messages: body.messages,
        baseVersion: typeof body.baseVersion === 'number' ? body.baseVersion : undefined,
        patchMessageId:
          typeof body.patchMessageId === 'string' && body.patchMessageId.trim()
            ? body.patchMessageId.trim()
            : undefined,
        replaceHistory: body.replaceHistory === true,
      });
      return c.json({ ok: true, conversation: saved });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return c.json({ ok: false, error: message }, 400);
    }
  });

  app.post('/api/conversations/batch-delete', async (c) => {
    let body: { ids?: unknown };
    try {
      body = (await c.req.json()) as { ids?: unknown };
    } catch {
      return c.json({ ok: false, error: '请求体必须是有效的 JSON' }, 400);
    }
    if (
      !Array.isArray(body?.ids) ||
      body.ids.length === 0 ||
      body.ids.some((item) => typeof item !== 'string' || !item.trim())
    ) {
      return c.json({ ok: false, error: 'ids 必须是非空字符串数组' }, 400);
    }
    const result = deleteConversations(body.ids as string[]);
    return c.json({ ok: true, ...result });
  });

  app.post('/api/conversations/compact-media', (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });
    if (denied) {
      return c.json({ ok: false, error: denied }, 403);
    }
    const stats = compactAllConversationMedia();
    return c.json({ ok: true, ...stats });
  });

  app.delete('/api/conversations/:id', (c) => {
    const id = c.req.param('id');
    if (!isValidConversationId(id)) {
      return c.json({ ok: false, error: '无效的会话 ID' }, 400);
    }
    const deleted = deleteConversation(id);
    if (!deleted) {
      return c.json({ ok: false, error: '未找到该会话' }, 404);
    }
    return c.json({ ok: true, deleted: true });
  });

  // Dynamic model discovery
  app.get('/api/models', async (c) => {
    const providerId = c.req.query('providerId');
    try {
      const profile = resolveProvider(providerId);
      const adapter = getProviderAdapter(profile.kind);
      const models = await adapter.listModels(profile);
      return c.json({ ok: true, providerId: profile.id, models });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return c.json({ ok: false, error: message, models: [] }, 400);
    }
  });

  // Unified SSE streaming chat turn
  app.post('/api/chat/stream', async (c) => {
    const body = (await c.req.json()) as ChatStreamRequest;
    const config = loadConfig();
    const profile = resolveProvider(body.providerId);
    const adapter = getProviderAdapter(profile.kind);

    const requestWithDefaults: ChatStreamRequest = {
      ...body,
      model: body.model || config.activeModel || profile.defaultModel,
      thinkingLevel: body.thinkingLevel ?? config.thinkingLevel,
      enableWebSearch: body.enableWebSearch ?? config.enableWebSearch,
    };

    return streamSSE(c, async (stream) => {
      const controller = new AbortController();
      let streamClosed = false;
      stream.onAbort(() => {
        streamClosed = true;
        controller.abort();
      });

      const queue: StreamEvent[] = [];
      let flushPromise: Promise<void> = Promise.resolve();

      const emit = (ev: StreamEvent) => {
        if (streamClosed || controller.signal.aborted) return;
        queue.push(ev);
        flushPromise = flushPromise.then(async () => {
          while (queue.length > 0 && !streamClosed) {
            const next = queue.shift()!;
            try {
              await stream.writeSSE({
                event: next.type,
                data: JSON.stringify(next),
              });
            } catch {
              streamClosed = true;
              queue.length = 0;
              controller.abort();
              break;
            }
          }
        });
      };

      try {
        await adapter.streamChat(profile, requestWithDefaults, emit, controller.signal);
        await flushPromise;
      } catch (err) {
        if (!streamClosed && !controller.signal.aborted) {
          const message = err instanceof Error ? err.message : String(err);
          emit({ type: 'error', message });
          await flushPromise;
        }
      }
    });
  });

  // Dedicated image generation endpoint powered by Gemini Nano Banana / image models
  app.post('/api/images/generate', async (c) => {
    const body = (await c.req.json().catch(() => ({}))) as {
      prompt?: string;
      providerId?: string;
      model?: string;
      aspectRatio?: string;
      background?: 'transparent' | 'opaque';
    };
    const prompt = body.prompt?.trim();
    if (!prompt) {
      return c.json({ ok: false, error: 'prompt 不能为空' }, 400);
    }
    try {
      const config = loadConfig();
      const requested = body.providerId ? resolveProvider(body.providerId) : undefined;
      const geminiProfile =
        (requested?.kind === 'gemini' && requested.apiKey ? requested : undefined) ||
        config.providers.find((p) => p.kind === 'gemini' && p.apiKey);

      if (!geminiProfile) {
        return c.json(
          {
            ok: false,
            error: 'AI 绘图需要配置至少一个有效的 Google Gemini API Key。',
          },
          400,
        );
      }

      const background =
        body.background === 'transparent' || body.background === 'opaque'
          ? body.background
          : undefined;
      const result = await generateGeminiImage(geminiProfile, {
        prompt,
        model: body.model,
        aspectRatio: body.aspectRatio,
        background,
      });
      return c.json({ ok: true, ...result });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return c.json({ ok: false, error: message }, 500);
    }
  });

  // Pluggable web search tool (Gemini / Tavily / Exa / keyless DuckDuckGo)
  app.post('/api/tools/web-search', async (c) => {
    const body = (await c.req.json().catch(() => ({}))) as { query?: string; providerId?: string };
    const query = body.query?.trim();
    if (!query) {
      return c.json({ ok: false, error: 'query 不能为空' }, 400);
    }
    try {
      const config = loadConfig();
      const result = await runPluggableWebSearch(config, query, body.providerId);
      return c.json({ ok: true, ...result });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return c.json({ ok: false, error: message }, 500);
    }
  });

  // Safe external web page reader with SSRF protection
  app.post('/api/tools/web-fetch', async (c) => {
    const body = (await c.req.json().catch(() => ({}))) as { url?: string };
    const url = body.url?.trim();
    if (!url) {
      return c.json({ ok: false, error: 'url 不能为空' }, 400);
    }
    try {
      const result = await fetchWebPageMarkdown(url);
      return c.json({ ok: true, ...result });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      const isPolicyErr =
        message.includes('禁止访问') || message.includes('无效的 URL') || message.includes('仅支持');
      return c.json({ ok: false, error: message }, isPolicyErr ? 400 : 500);
    }
  });

  // Local MCP Client routes (strictly same-origin / localhost)
  app.get('/api/mcp/tools', async (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const config = loadConfig();
    const servers = config.mcpServers || [];
    if (servers.filter((s) => s.enabled).length === 0) {
      return c.json({ ok: true, tools: [], errors: [] });
    }
    const refreshParam = c.req.query('refresh');
    const forceRefresh = refreshParam === '1' || refreshParam === 'true';
    const result = await mcpManager.listAllTools(servers, { forceRefresh });
    return c.json({ ok: true, ...result });
  });

  app.post('/api/mcp/call', async (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      qualifiedName?: string;
      serverId?: string;
      toolName?: string;
      args?: Record<string, unknown>;
    };
    const config = loadConfig();
    const res = await mcpManager.callTool(config.mcpServers || [], body);
    return c.json(res, res.ok ? 200 : 400);
  });

  app.post('/api/mcp/reset', (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });
    if (denied) return c.json({ ok: false, error: denied }, 403);
    mcpManager.resetAll();
    return c.json({ ok: true });
  });

  // Local Python compute & chart sandbox (strictly same-origin + opt-in config flag)
  app.get('/api/tools/python/status', async (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
      host: c.req.header('host'),
    });
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const config = loadConfig();
    const queryPath = c.req.query('pythonPath')?.trim();
    if (queryPath && queryPath !== (config.pythonPath || '').trim()) {
      return c.json(
        {
          ok: false,
          executable: queryPath,
          packages: {},
          error: '出于安全限制，GET /api/tools/python/status 不允许指定任意可执行路径，请改用同源 POST 探测。',
        },
        403,
      );
    }
    const status = await probePythonRuntime(config.pythonPath);
    return c.json(status);
  });

  app.post('/api/tools/python/status', async (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
      host: c.req.header('host'),
    });
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const config = loadConfig();
    const body = (await c.req.json().catch(() => ({}))) as { pythonPath?: string };
    const requestedPath = typeof body.pythonPath === 'string' ? body.pythonPath.trim() : undefined;
    if (requestedPath && !isSafePythonExecutablePath(requestedPath)) {
      return c.json(
        {
          ok: false,
          executable: requestedPath,
          packages: {},
          error: `不允许的 Python 解释器路径：${requestedPath}（可执行文件名必须为 python / python3 / py）`,
        },
        400,
      );
    }
    const status = await probePythonRuntime(requestedPath || config.pythonPath);
    return c.json(status);
  });

  app.post('/api/tools/python/exec', async (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const config = loadConfig();
    if (!config.enablePythonSandbox) {
      return c.json(
        {
          ok: false,
          error: '本机 Python 执行尚未启用，请在「设置 → 扩展能力」中确认权限后勾选启用。',
        },
        403,
      );
    }
    const body = (await c.req.json().catch(() => ({}))) as {
      code?: string;
      timeoutSec?: number;
      inputs?: Array<{ name: string; content: string; base64?: boolean }>;
    };
    const result = await runPythonInSandbox({
      code: String(body.code || ''),
      pythonPath: config.pythonPath,
      timeoutSec: body.timeoutSec,
      inputs: body.inputs,
    });
    return c.json(result, result.ok ? 200 : 400);
  });

  const waitForHeartbeat = (ms: number, onCancel: (cancel: () => void) => void) =>
    new Promise<void>((resolve) => {
      const timer = setTimeout(resolve, ms);
      onCancel(() => {
        clearTimeout(timer);
        resolve();
      });
    });

  // Live selection bridge between Office Add-in and native floating bubble
  app.get('/api/selection', (c) => {
    return c.json({ ok: true, selection: currentSelection });
  });

  app.post('/api/selection', async (c) => {
    const body = (await c.req.json().catch(() => ({}))) as Partial<SelectionStateSnapshot>;
    const host: OfficeHostType =
      body.host === 'word' ||
      body.host === 'excel' ||
      body.host === 'powerpoint' ||
      body.host === 'pdf'
        ? body.host
        : 'browser';
    const hasSelection = Boolean(body.hasSelection && body.text && body.text.trim().length > 0);
    const kind: SelectionKind | undefined = hasSelection
      ? body.kind === 'visual'
        ? 'visual'
        : 'text'
      : undefined;
    const rawBounds = body.boundsPt;
    const boundsPt: SelectionBoundsPt | undefined =
      hasSelection &&
      rawBounds &&
      typeof rawBounds.left === 'number' &&
      typeof rawBounds.top === 'number' &&
      typeof rawBounds.width === 'number' &&
      typeof rawBounds.height === 'number' &&
      Number.isFinite(rawBounds.left) &&
      Number.isFinite(rawBounds.top) &&
      Number.isFinite(rawBounds.width) &&
      Number.isFinite(rawBounds.height) &&
      rawBounds.width > 0 &&
      rawBounds.height > 0
        ? {
            left: rawBounds.left,
            top: rawBounds.top,
            width: rawBounds.width,
            height: rawBounds.height,
          }
        : undefined;
    const clientId =
      typeof body.clientId === 'string' && body.clientId.trim()
        ? body.clientId.trim().slice(0, 80)
        : undefined;
    const docId =
      typeof body.docId === 'string' && body.docId.trim()
        ? body.docId.trim().slice(0, 260)
        : undefined;
    const gestureId =
      typeof body.gestureId === 'number' && Number.isFinite(body.gestureId) && body.gestureId > 0
        ? Math.floor(body.gestureId)
        : undefined;
    const reason: SelectionSyncReason | undefined =
      body.reason === 'init' ||
      body.reason === 'selection_event' ||
      body.reason === 'focus' ||
      body.reason === 'manual' ||
      body.reason === 'probe'
        ? body.reason
        : undefined;

    // Keep connected client's docId up to date
    if (clientId && docId) {
      for (const cl of bubbleClients) {
        if (cl.clientId === clientId && (!cl.host || cl.host === host)) {
          cl.docId = docId;
        }
      }
    }

    // Track active taskpane client & window binding for multi-window hosts
    if (host !== 'browser' && clientId) {
      const hostClients = getHostClients(host);
      if (
        reason === 'selection_event' ||
        reason === 'manual' ||
        (reason === 'probe' && hasSelection) ||
        hostClients.length <= 1
      ) {
        lastActiveClientByHost.set(host, clientId);
        if (docId) {
          lastActiveDocByHost.set(host, docId);
        }
        const pendingWin = pendingWindowByHost.get(host);
        if (pendingWin && Date.now() - pendingWin.at <= 5000) {
          lastActiveWindowByHost.set(host, pendingWin.windowKey);
          if (reason === 'selection_event') {
            pendingWindowByHost.delete(host);
          }
        }
      }
    }

    // If multiple clients respond to the same gesture probe, don't let a background
    // client's empty response overwrite a confirmed non-empty selection for that gesture.
    if (gestureId && clientId && host !== 'browser') {
      const gKey = `${host}:${gestureId}`;
      if (hasSelection) {
        probePositiveClientByGesture.set(gKey, clientId);
        if (probePositiveClientByGesture.size > 64) {
          const oldestKey = probePositiveClientByGesture.keys().next().value;
          if (oldestKey) probePositiveClientByGesture.delete(oldestKey);
        }
      } else {
        const winner = probePositiveClientByGesture.get(gKey);
        if (winner && winner !== clientId) {
          return c.json({ ok: true, selection: currentSelection, ignored: true });
        }
      }
    }

    const textVal = hasSelection ? String(body.text || '').slice(0, 12000) : undefined;
    let pdfAnchor: SelectionStateSnapshot['pdfAnchor'] | undefined;
    if (host === 'pdf' && hasSelection && textVal && lastPdfExtract) {
      if (Date.now() - lastPdfExtract.at <= 15_000) {
        const normPath = (p: string) => p.trim().replace(/\//g, '\\').toLowerCase();
        const extractFp = lastPdfExtract.filePath ? normPath(lastPdfExtract.filePath) : '';
        const docIdMatchesExtract = (() => {
          if (!docId || !extractFp) return true;
          const normDoc = normPath(docId);
          if (normDoc === extractFp) return true;
          // If docId is just a basename without separators, compare basenames
          if (!normDoc.includes('\\')) {
            return path.basename(extractFp) === normDoc;
          }
          return false;
        })();
        if (docIdMatchesExtract) {
          const norm = (s: string) => s.replace(/\s+/g, '');
          const a = norm(textVal);
          const b = norm(lastPdfExtract.text);
          if (a && b && (a === b || a.includes(b) || b.includes(a))) {
            pdfAnchor = {
              filePath: lastPdfExtract.filePath,
              page: lastPdfExtract.page,
              rect: lastPdfExtract.rect,
            };
          }
        }
      }
    }

    const snap: SelectionStateSnapshot = {
      host,
      hasSelection,
      kind,
      boundsPt,
      pdfAnchor,
      source: hasSelection ? String(body.source || '').slice(0, 200) : undefined,
      label: hasSelection ? String(body.label || '当前选区').slice(0, 120) : undefined,
      text: textVal,
      updatedAt: nextMonotonicTimestamp(),
      clientId,
      docId,
      gestureId,
      reason,
    };
    currentSelection = snap;
    broadcastSelection(snap);
    return c.json({ ok: true, selection: snap });
  });

  app.post('/api/selection/probe', async (c) => {
    const body = (await c.req.json().catch(() => ({}))) as {
      host?: string;
      gestureId?: number;
      windowKey?: string;
    };
    const host: OfficeHostType | null =
      body.host === 'word' ||
      body.host === 'excel' ||
      body.host === 'powerpoint' ||
      body.host === 'pdf'
        ? body.host
        : null;
    if (!host) {
      return c.json({ ok: false, error: 'host 必须是 word、excel、powerpoint 或 pdf' }, 400);
    }

    const gestureId =
      typeof body.gestureId === 'number' && Number.isFinite(body.gestureId) && body.gestureId > 0
        ? Math.floor(body.gestureId)
        : 0;
    const windowKey =
      typeof body.windowKey === 'string' && body.windowKey.trim()
        ? body.windowKey.trim().slice(0, 64)
        : '';

    const hostClients = getHostClients(host);
    if (hostClients.length === 0) {
      return c.json({
        ok: true,
        listenerCount: 0,
        probedCount: 0,
        deferred: false,
      });
    }

    const now = Date.now();
    const probeEvent: SelectionProbeEvent = { host, gestureId, ts: now };

    if (hostClients.length === 1) {
      const only = hostClients[0]!;
      if (windowKey) {
        lastActiveWindowByHost.set(host, windowKey);
        if (only.clientId) lastActiveClientByHost.set(host, only.clientId);
      }
      only.sendProbe(probeEvent);
      return c.json({
        ok: true,
        listenerCount: 1,
        probedCount: 1,
        deferred: false,
      });
    }

    // Multiple taskpanes open for the same host: only probe directly when we know
    // the mouse gesture happened in the same top-level window as the last active client.
    const activeClientId = lastActiveClientByHost.get(host);
    const activeWindowKey = lastActiveWindowByHost.get(host);
    const matchedClient = activeClientId
      ? hostClients.find((cl) => cl.clientId === activeClientId)
      : undefined;

    if (matchedClient && windowKey && activeWindowKey === windowKey) {
      matchedClient.sendProbe(probeEvent);
      return c.json({
        ok: true,
        listenerCount: hostClients.length,
        probedCount: 1,
        deferred: false,
      });
    }

    if (windowKey) {
      pendingWindowByHost.set(host, { windowKey, at: now });
    }
    return c.json({
      ok: true,
      listenerCount: hostClients.length,
      probedCount: 0,
      deferred: true,
    });
  });

  app.get('/api/selection/events', (c) => {
    return streamSSE(c, async (stream) => {
      let closed = false;
      let cancelSleep: (() => void) | null = null;
      const sendSnap = async (snap: SelectionStateSnapshot) => {
        if (closed) return;
        try {
          await stream.writeSSE({
            event: 'selection',
            data: JSON.stringify(snap),
          });
        } catch {
          closed = true;
          cancelSleep?.();
        }
      };

      const listener = (snap: SelectionStateSnapshot) => {
        void sendSnap(snap);
      };
      const focusListener = (payload: {
        host: OfficeHostType;
        ts: number;
        expandOnly?: boolean;
      }) => {
        if (closed) return;
        void stream
          .writeSSE({
            event: 'focus_taskpane',
            data: JSON.stringify(payload),
          })
          .catch(() => {
            closed = true;
            cancelSleep?.();
          });
      };
      selectionListeners.add(listener);
      focusTaskpaneListeners.add(focusListener);

      stream.onAbort(() => {
        closed = true;
        selectionListeners.delete(listener);
        focusTaskpaneListeners.delete(focusListener);
        cancelSleep?.();
      });

      if (currentSelection) {
        await sendSnap(currentSelection);
      } else {
        await sendSnap({
          host: 'browser',
          hasSelection: false,
          updatedAt: Date.now(),
        });
      }

      while (!closed) {
        await waitForHeartbeat(20000, (fn) => {
          cancelSleep = fn;
        });
        cancelSleep = null;
        if (closed) break;
        try {
          await stream.writeSSE({ event: 'ping', data: '{}' });
        } catch {
          closed = true;
        }
      }
      selectionListeners.delete(listener);
      focusTaskpaneListeners.delete(focusListener);
    });
  });

  app.post('/api/bubble/focus-taskpane', async (c) => {
    const body = (await c.req.json().catch(() => ({}))) as { host?: string };
    const host: OfficeHostType | null =
      body.host === 'word' ||
      body.host === 'excel' ||
      body.host === 'powerpoint' ||
      body.host === 'pdf'
        ? body.host
        : null;
    if (!host) {
      return c.json({ ok: false, error: 'host 必须是 word、excel、powerpoint 或 pdf' }, 400);
    }
    const payload = { host, ts: Date.now() };
    broadcastFocusTaskpane(payload);
    return c.json({ ok: true, listenerCount: focusTaskpaneListeners.size });
  });

  app.post('/api/bubble/action', async (c) => {
    const body = (await c.req.json().catch(() => ({}))) as {
      action?: string;
      prompt?: string;
      host?: string;
      clientId?: string;
      targetClientId?: string;
      docId?: string;
      targetDocId?: string;
      selection?: {
        source?: string;
        label?: string;
        text?: string;
        kind?: string;
      };
    };
    const action: BubbleActionType =
      body.action === 'ask'
        ? 'ask'
        : body.action === 'comment'
          ? 'comment'
          : 'quote';
    const prompt = typeof body.prompt === 'string' ? body.prompt.trim().slice(0, 4000) : undefined;
    const targetHost: OfficeHostType | undefined =
      body.host === 'word' ||
      body.host === 'excel' ||
      body.host === 'powerpoint' ||
      body.host === 'pdf'
        ? body.host
        : currentSelection?.host;

    const inlineSelText =
      typeof body.selection?.text === 'string' ? body.selection.text.trim() : '';
    const selectionMatchesHost =
      currentSelection?.hasSelection &&
      currentSelection.text &&
      (!targetHost || currentSelection.host === targetHost);

    const inlineSelKind: SelectionKind | undefined =
      body.selection?.kind === 'visual'
        ? 'visual'
        : body.selection?.kind === 'text'
          ? 'text'
          : undefined;

    const resolvedSelection = inlineSelText
      ? {
          source: String(body.selection?.source || '').slice(0, 200),
          label: String(body.selection?.label || '当前选区').slice(0, 120),
          text: inlineSelText.slice(0, 12000),
          kind: inlineSelKind,
        }
      : selectionMatchesHost
        ? {
            source: currentSelection!.source || '',
            label: currentSelection!.label || '当前选区',
            text: currentSelection!.text!,
            kind: currentSelection!.kind,
          }
        : undefined;

    const explicitClientId =
      typeof (body.targetClientId ?? body.clientId) === 'string' &&
      String(body.targetClientId ?? body.clientId).trim()
        ? String(body.targetClientId ?? body.clientId).trim().slice(0, 80)
        : undefined;
    const explicitDocId =
      typeof (body.targetDocId ?? body.docId) === 'string' &&
      String(body.targetDocId ?? body.docId).trim()
        ? String(body.targetDocId ?? body.docId).trim().slice(0, 260)
        : undefined;

    // Inherit clientId & docId from the selection that triggered this bubble action
    const targetClientId =
      explicitClientId ||
      (selectionMatchesHost && currentSelection?.clientId ? currentSelection.clientId : undefined) ||
      (targetHost ? lastActiveClientByHost.get(targetHost) : undefined);
    const targetDocId =
      explicitDocId ||
      (selectionMatchesHost && currentSelection?.docId ? currentSelection.docId : undefined) ||
      (targetHost ? lastActiveDocByHost.get(targetHost) : undefined);

    const ev: BubbleActionEvent = {
      id: `ba_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
      action,
      host: targetHost,
      ...(targetClientId ? { targetClientId } : {}),
      ...(targetDocId ? { targetDocId } : {}),
      prompt: action === 'ask' || action === 'comment' ? prompt : undefined,
      selection: resolvedSelection,
      createdAt: Date.now(),
    };
    let queued = false;
    let deliveredCount = 0;
    let targetMissing = false;
    let ambiguousTarget = false;
    if (targetHost === 'pdf' && getHostClients('pdf').length === 0) {
      const now = Date.now();
      while (
        pendingPdfBubbleActions.length > 0 &&
        now - pendingPdfBubbleActions[0]!.createdAt > PDF_ACTION_QUEUE_TTL_MS
      ) {
        pendingPdfBubbleActions.shift();
      }
      pendingPdfBubbleActions.push(ev);
      if (pendingPdfBubbleActions.length > PDF_ACTION_QUEUE_MAX) {
        pendingPdfBubbleActions.splice(0, pendingPdfBubbleActions.length - PDF_ACTION_QUEUE_MAX);
      }
      queued = true;
      broadcastFocusTaskpane({ host: 'pdf', ts: now });
    } else {
      const delivery = deliverBubbleAction(ev);
      deliveredCount = delivery.deliveredCount;
      targetMissing = Boolean(delivery.targetMissing);
      ambiguousTarget = Boolean(delivery.ambiguousTarget);
      if (targetHost === 'pdf') {
        broadcastFocusTaskpane({
          host: 'pdf',
          ts: Date.now(),
          expandOnly: action === 'comment',
        });
      }
    }
    return c.json({
      ok: true,
      event: ev,
      listenerCount: bubbleClients.size,
      deliveredCount,
      queued,
      ...(targetMissing ? { targetMissing: true } : {}),
      ...(ambiguousTarget ? { ambiguousTarget: true } : {}),
    });
  });

  app.get('/api/bubble/events', (c) => {
    const rawHost = c.req.query('host');
    const clientHost: OfficeHostType | undefined =
      rawHost === 'word' ||
      rawHost === 'excel' ||
      rawHost === 'powerpoint' ||
      rawHost === 'pdf'
        ? rawHost
        : undefined;
    const rawClientId = c.req.query('clientId');
    const clientId =
      typeof rawClientId === 'string' && rawClientId.trim()
        ? rawClientId.trim().slice(0, 80)
        : undefined;
    const rawDocId = c.req.query('docId');
    const docId =
      typeof rawDocId === 'string' && rawDocId.trim()
        ? rawDocId.trim().slice(0, 260)
        : undefined;

    return streamSSE(c, async (stream) => {
      let closed = false;
      let cancelSleep: (() => void) | null = null;
      const client: BubbleClient = {
        host: clientHost,
        clientId,
        docId,
        sendAction: (ev: BubbleActionEvent) => {
          if (closed) return;
          void stream
            .writeSSE({
              event: 'action',
              data: JSON.stringify(ev),
            })
            .catch(() => {
              closed = true;
              cancelSleep?.();
            });
        },
        sendProbe: (ev: SelectionProbeEvent) => {
          if (closed) return;
          void stream
            .writeSSE({
              event: 'selection_probe',
              data: JSON.stringify(ev),
            })
            .catch(() => {
              closed = true;
              cancelSleep?.();
            });
        },
        sendPdfContextChanged: (ev: PdfContextChangedEvent) => {
          if (closed) return;
          void stream
            .writeSSE({
              event: 'pdf_context_changed',
              data: JSON.stringify(ev),
            })
            .catch(() => {
              closed = true;
              cancelSleep?.();
            });
        },
      };
      bubbleClients.add(client);
      if (clientHost && clientId && !lastActiveClientByHost.has(clientHost)) {
        lastActiveClientByHost.set(clientHost, clientId);
        if (docId) lastActiveDocByHost.set(clientHost, docId);
      }

      stream.onAbort(() => {
        closed = true;
        bubbleClients.delete(client);
        cancelSleep?.();
      });

      await stream.writeSSE({
        event: 'ready',
        data: JSON.stringify({ ok: true, timestamp: Date.now() }),
      });

      if (clientHost === 'pdf' && pendingPdfBubbleActions.length > 0) {
        const now = Date.now();
        const toFlush = pendingPdfBubbleActions.splice(0, pendingPdfBubbleActions.length);
        for (const pending of toFlush) {
          if (now - pending.createdAt <= PDF_ACTION_QUEUE_TTL_MS) {
            client.sendAction(pending);
          }
        }
      }

      while (!closed) {
        await waitForHeartbeat(20000, (fn) => {
          cancelSleep = fn;
        });
        cancelSleep = null;
        if (closed) break;
        try {
          await stream.writeSSE({ event: 'ping', data: '{}' });
        } catch {
          closed = true;
        }
      }
      bubbleClients.delete(client);
      if (clientHost && clientId && lastActiveClientByHost.get(clientHost) === clientId) {
        const remaining = getHostClients(clientHost);
        const nextClient = remaining.find((cl) => cl.clientId);
        if (nextClient?.clientId) {
          lastActiveClientByHost.set(clientHost, nextClient.clientId);
        } else {
          lastActiveClientByHost.delete(clientHost);
          lastActiveWindowByHost.delete(clientHost);
        }
      }
    });
  });

  // Cross-App Shared Workspace endpoints
  app.get('/api/workspace', (c) => {
    return c.json({ ok: true, artifacts: listArtifacts() });
  });

  app.get('/api/workspace/:id', (c) => {
    const item = getArtifact(c.req.param('id'));
    if (!item) {
      return c.json({ ok: false, error: '未找到指定工作区素材' }, 404);
    }
    return c.json({ ok: true, artifact: item });
  });

  app.post('/api/workspace', async (c) => {
    const input = (await c.req.json()) as UpsertArtifactInput;
    if (!input.title || typeof input.content !== 'string') {
      return c.json({ ok: false, error: 'title 和 content 为必填项' }, 400);
    }
    const artifact = upsertArtifact({
      id: input.id,
      title: input.title,
      sourceHost: input.sourceHost || 'browser',
      kind: input.kind || 'text',
      content: input.content,
      structuredData: input.structuredData,
    });
    return c.json({ ok: true, artifact });
  });

  app.delete('/api/workspace/:id', (c) => {
    const id = c.req.param('id');
    if (id === 'all') {
      clearArtifacts();
      return c.json({ ok: true });
    }
    const removed = deleteArtifact(id);
    return c.json({ ok: removed }, removed ? 200 : 404);
  });

  // PowerPoint OOXML & PptxGenJS endpoints
  app.post('/api/ppt/parse-theme', async (c) => {
    let body: { base64Pptx?: string };
    try {
      body = (await c.req.json()) as { base64Pptx?: string };
    } catch {
      return c.json({ ok: false, error: '请求体必须是有效的 JSON' }, 400);
    }
    if (!body?.base64Pptx || typeof body.base64Pptx !== 'string') {
      return c.json({ ok: false, error: '缺少 base64Pptx 数据' }, 400);
    }
    try {
      const theme = await parsePptxTheme(body.base64Pptx);
      return c.json({ ok: true, theme });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return c.json({ ok: false, error: message }, 400);
    }
  });

  app.post('/api/ppt/build-slides', async (c) => {
    let body: PptBuildRequest;
    try {
      body = (await c.req.json()) as PptBuildRequest;
    } catch {
      return c.json({ ok: false, error: '请求体必须是有效的 JSON' }, 400);
    }
    if (!body || !Array.isArray(body.slides) || body.slides.length === 0) {
      return c.json({ ok: false, error: 'slides 必须是非空数组' }, 400);
    }
    try {
      const base64 = await buildNativeSlidesBase64(body);
      return c.json({
        ok: true,
        slideCount: body.slides.length,
        base64,
      });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return c.json({ ok: false, error: message }, 400);
    }
  });

  app.post('/api/ppt/extract-shape-image', async (c) => {
    const body = (await c.req.json().catch(() => ({}))) as {
      base64Pptx?: string;
      slideIndex?: number;
      shapeId?: string;
      shapeName?: string;
    };
    if (!body.base64Pptx || typeof body.slideIndex !== 'number') {
      return c.json({ ok: false, error: '缺少 base64Pptx 或 slideIndex 参数' }, 400);
    }
    try {
      const image = await extractShapeImageFromPptx(body.base64Pptx, {
        slideIndex: body.slideIndex,
        shapeId: body.shapeId,
        shapeName: body.shapeName,
      });
      return c.json({ ok: true, image });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return c.json({ ok: false, error: message }, 400);
    }
  });

  app.post('/api/ppt/crop-image-com', async (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });
    if (denied) {
      return c.json({ ok: false, error: denied }, 403);
    }

    const body = (await c.req.json().catch(() => ({}))) as {
      slideIndex?: number;
      shapeId?: string;
      shapeName?: string;
      fileName?: string;
      crop?: { left?: number; top?: number; right?: number; bottom?: number };
      restoreCrop?: Partial<PptComCropState>;
      dryRun?: boolean;
    };

    const slideIndex =
      typeof body.slideIndex === 'number' && Number.isFinite(body.slideIndex)
        ? Math.floor(body.slideIndex)
        : 0;
    if (slideIndex < 1) {
      return c.json({ ok: false, error: 'slideIndex 必须是 >= 1 的整数' }, 400);
    }
    const shapeId = typeof body.shapeId === 'string' ? body.shapeId.trim().slice(0, 64) : undefined;
    const shapeName =
      typeof body.shapeName === 'string' ? body.shapeName.trim().slice(0, 200) : undefined;
    if (!shapeId && !shapeName) {
      return c.json({ ok: false, error: '请提供 shapeId 或 shapeName' }, 400);
    }
    const fileName =
      typeof body.fileName === 'string' && body.fileName.trim()
        ? body.fileName.trim().slice(0, 260)
        : undefined;

    let validatedCrop: { left: number; top: number; right: number; bottom: number } | undefined;
    if (body.crop) {
      const left = Number(body.crop.left ?? 0);
      const top = Number(body.crop.top ?? 0);
      const right = Number(body.crop.right ?? 0);
      const bottom = Number(body.crop.bottom ?? 0);
      const allFinite =
        Number.isFinite(left) &&
        Number.isFinite(top) &&
        Number.isFinite(right) &&
        Number.isFinite(bottom);
      if (
        !allFinite ||
        left < 0 ||
        top < 0 ||
        right < 0 ||
        bottom < 0 ||
        left > 0.9 ||
        top > 0.9 ||
        right > 0.9 ||
        bottom > 0.9 ||
        left + right >= 0.95 ||
        top + bottom >= 0.95
      ) {
        return c.json(
          { ok: false, error: 'crop 四边比例必须在 [0, 0.9] 之间，且相对两边之和小于 0.95' },
          400,
        );
      }
      validatedCrop = { left, top, right, bottom };
    }

    let validatedRestore: PptComCropState | undefined;
    if (body.restoreCrop) {
      const rc = body.restoreCrop;
      const fields = [
        rc.shapeLeft,
        rc.shapeTop,
        rc.shapeWidth,
        rc.shapeHeight,
        rc.pictureWidth,
        rc.pictureHeight,
        rc.pictureOffsetX,
        rc.pictureOffsetY,
        rc.lockAspectRatio,
      ];
      if (!fields.every((v) => typeof v === 'number' && Number.isFinite(v))) {
        return c.json({ ok: false, error: 'restoreCrop 参数不完整或非有效数值' }, 400);
      }
      if ((rc.shapeWidth as number) <= 0 || (rc.shapeHeight as number) <= 0) {
        return c.json({ ok: false, error: 'restoreCrop 宽高必须大于 0' }, 400);
      }
      validatedRestore = {
        shapeLeft: rc.shapeLeft as number,
        shapeTop: rc.shapeTop as number,
        shapeWidth: rc.shapeWidth as number,
        shapeHeight: rc.shapeHeight as number,
        pictureWidth: rc.pictureWidth as number,
        pictureHeight: rc.pictureHeight as number,
        pictureOffsetX: rc.pictureOffsetX as number,
        pictureOffsetY: rc.pictureOffsetY as number,
        lockAspectRatio: Math.trunc(rc.lockAspectRatio as number),
      };
    }

    if (!validatedCrop && !validatedRestore && !body.dryRun) {
      return c.json({ ok: false, error: '缺少 crop 或 restoreCrop 参数' }, 400);
    }

    const result = await applyPptCropViaCom({
      slideIndex,
      shapeId,
      shapeName,
      fileName,
      crop: validatedCrop,
      restoreCrop: validatedRestore,
      dryRun: Boolean(body.dryRun),
    });

    if (!result.ok) {
      return c.json(result, result.unsupported ? 501 : 500);
    }
    return c.json(result);
  });

  app.post('/api/ppt/render-slide-com', async (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });
    if (denied) {
      return c.json({ ok: false, error: denied }, 403);
    }

    const body = (await c.req.json().catch(() => ({}))) as {
      slideIndex?: number;
      fileName?: string;
      widthPx?: number;
    };
    const slideIndex =
      typeof body.slideIndex === 'number' && Number.isFinite(body.slideIndex) && body.slideIndex >= 1
        ? Math.floor(body.slideIndex)
        : undefined;
    const widthPx =
      typeof body.widthPx === 'number' && Number.isFinite(body.widthPx)
        ? Math.max(320, Math.min(1920, Math.round(body.widthPx)))
        : 1280;
    const fileName =
      typeof body.fileName === 'string' && body.fileName.trim()
        ? body.fileName.trim().slice(0, 260)
        : undefined;

    const result = await exportPptSlideImageViaCom({ slideIndex, fileName, widthPx });
    if (!result.ok) {
      return c.json(result, result.unsupported ? 501 : 500);
    }
    return c.json(result);
  });

  app.post('/api/ppt/read-notes-com', async (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });
    if (denied) {
      return c.json({ ok: false, error: denied }, 403);
    }

    const body = (await c.req.json().catch(() => ({}))) as {
      slideIndex?: number;
      fileName?: string;
    };
    const slideIndex =
      typeof body.slideIndex === 'number' && Number.isFinite(body.slideIndex) && body.slideIndex >= 1
        ? Math.floor(body.slideIndex)
        : undefined;
    const fileName =
      typeof body.fileName === 'string' && body.fileName.trim()
        ? body.fileName.trim().slice(0, 260)
        : undefined;

    const result = await readPptNotesViaCom({ slideIndex, fileName });
    if (!result.ok) {
      return c.json(result, result.unsupported ? 501 : 500);
    }
    return c.json(result);
  });

  app.post('/api/ppt/set-notes-com', async (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });
    if (denied) {
      return c.json({ ok: false, error: denied }, 403);
    }

    const body = (await c.req.json().catch(() => ({}))) as {
      slideIndex?: number;
      fileName?: string;
      notes?: unknown;
      mode?: string;
    };
    if (typeof body.notes !== 'string') {
      return c.json({ ok: false, error: 'notes 必须是字符串' }, 400);
    }
    const slideIndex =
      typeof body.slideIndex === 'number' && Number.isFinite(body.slideIndex) && body.slideIndex >= 1
        ? Math.floor(body.slideIndex)
        : undefined;
    const fileName =
      typeof body.fileName === 'string' && body.fileName.trim()
        ? body.fileName.trim().slice(0, 260)
        : undefined;
    const mode = body.mode === 'append' ? 'append' : 'replace';

    const result = await setPptNotesViaCom({
      slideIndex,
      fileName,
      notes: body.notes.slice(0, 20000),
      mode,
    });
    if (!result.ok) {
      return c.json(result, result.unsupported ? 501 : 500);
    }
    return c.json(result);
  });

  app.post('/api/ppt/zorder-com', async (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });
    if (denied) {
      return c.json({ ok: false, error: denied }, 403);
    }

    const body = (await c.req.json().catch(() => ({}))) as {
      slideIndex?: number;
      fileName?: string;
      shapeId?: string;
      shapeName?: string;
      zOrder?: string;
      restoreZOrderPosition?: number;
    };
    const shapeId = typeof body.shapeId === 'string' ? body.shapeId.trim().slice(0, 64) : undefined;
    const shapeName =
      typeof body.shapeName === 'string' ? body.shapeName.trim().slice(0, 200) : undefined;
    if (!shapeId && !shapeName) {
      return c.json({ ok: false, error: '请提供 shapeId 或 shapeName' }, 400);
    }

    const allowedZOrder = new Set<PptZOrderCommand>([
      'BringToFront',
      'BringForward',
      'SendBackward',
      'SendToBack',
    ]);
    const validZOrder =
      typeof body.zOrder === 'string' && allowedZOrder.has(body.zOrder as PptZOrderCommand)
        ? (body.zOrder as PptZOrderCommand)
        : undefined;
    const restorePos =
      typeof body.restoreZOrderPosition === 'number' &&
      Number.isFinite(body.restoreZOrderPosition) &&
      body.restoreZOrderPosition >= 1
        ? Math.floor(body.restoreZOrderPosition)
        : undefined;
    if (!validZOrder && restorePos === undefined) {
      return c.json({ ok: false, error: '请提供合法的 zOrder 或 restoreZOrderPosition' }, 400);
    }

    const slideIndex =
      typeof body.slideIndex === 'number' && Number.isFinite(body.slideIndex) && body.slideIndex >= 1
        ? Math.floor(body.slideIndex)
        : undefined;
    const fileName =
      typeof body.fileName === 'string' && body.fileName.trim()
        ? body.fileName.trim().slice(0, 260)
        : undefined;

    const result = await setPptShapeZOrderViaCom({
      slideIndex,
      fileName,
      shapeId,
      shapeName,
      zOrder: validZOrder,
      restoreZOrderPosition: restorePos,
    });
    if (!result.ok) {
      return c.json(result, result.unsupported ? 501 : 500);
    }
    return c.json(result);
  });

  app.post('/api/office/visual-selection', async (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });
    if (denied) return c.json({ ok: false, error: denied }, 403);

    const body = (await c.req.json().catch(() => ({}))) as { host?: string; fileName?: string };
    const host: ComVisualHost | null =
      body.host === 'word' || body.host === 'excel' ? body.host : null;
    if (!host) return c.json({ ok: false, error: 'host 必须是 word 或 excel' }, 400);

    const res = await inspectOfficeVisualSelection({
      host,
      fileName: typeof body.fileName === 'string' ? body.fileName.trim().slice(0, 260) : undefined,
    });
    if (!res.ok) return c.json(res, res.unsupported ? 501 : 500);
    return c.json(res);
  });

  app.post('/api/office/extract-visual-image', async (c) => {
    const body = (await c.req.json().catch(() => ({}))) as {
      host?: string;
      base64File?: string;
      sheetName?: string;
      shapeId?: string;
      shapeName?: string;
      inlineIndex?: number;
    };
    if (!body.base64File || (body.host !== 'word' && body.host !== 'excel')) {
      return c.json({ ok: false, error: '缺少 host (word/excel) 或 base64File 参数' }, 400);
    }
    try {
      const image =
        body.host === 'word'
          ? await extractWordShapeImageFromDocx(body.base64File, {
              shapeId: body.shapeId,
              shapeName: body.shapeName,
              inlineIndex: body.inlineIndex,
            })
          : await extractExcelShapeImageFromXlsx(body.base64File, {
              sheetName: body.sheetName,
              shapeId: body.shapeId,
              shapeName: body.shapeName,
            });
      return c.json({ ok: true, image });
    } catch (err) {
      return c.json({ ok: false, error: err instanceof Error ? err.message : String(err) }, 400);
    }
  });

  app.post('/api/office/export-visual-com', async (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });
    if (denied) return c.json({ ok: false, error: denied }, 403);

    const body = (await c.req.json().catch(() => ({}))) as {
      fileName?: string;
      shapeId?: string;
      shapeName?: string;
      inlineIndex?: number;
    };
    const res = await exportWordVisualViaCom({
      fileName: typeof body.fileName === 'string' ? body.fileName.trim().slice(0, 260) : undefined,
      shapeId: typeof body.shapeId === 'string' ? body.shapeId.trim().slice(0, 64) : undefined,
      shapeName:
        typeof body.shapeName === 'string' ? body.shapeName.trim().slice(0, 200) : undefined,
      inlineIndex:
        typeof body.inlineIndex === 'number' && Number.isFinite(body.inlineIndex)
          ? Math.floor(body.inlineIndex)
          : undefined,
    });
    if (!res.ok) return c.json(res, res.unsupported ? 501 : 500);
    return c.json(res);
  });

  app.post('/api/office/crop-image-com', async (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });
    if (denied) return c.json({ ok: false, error: denied }, 403);

    const body = (await c.req.json().catch(() => ({}))) as {
      host?: string;
      fileName?: string;
      sheetName?: string;
      shapeId?: string;
      shapeName?: string;
      inlineIndex?: number;
      crop?: { left?: number; top?: number; right?: number; bottom?: number };
      restoreCrop?: Partial<PptComCropState>;
      dryRun?: boolean;
    };

    const host: ComVisualHost | null =
      body.host === 'word' || body.host === 'excel' ? body.host : null;
    if (!host) return c.json({ ok: false, error: 'host 必须是 word 或 excel' }, 400);

    let validatedCrop: { left: number; top: number; right: number; bottom: number } | undefined;
    if (body.crop) {
      const left = Number(body.crop.left ?? 0);
      const top = Number(body.crop.top ?? 0);
      const right = Number(body.crop.right ?? 0);
      const bottom = Number(body.crop.bottom ?? 0);
      if (
        !Number.isFinite(left) ||
        !Number.isFinite(top) ||
        !Number.isFinite(right) ||
        !Number.isFinite(bottom) ||
        left < 0 ||
        top < 0 ||
        right < 0 ||
        bottom < 0 ||
        left > 0.9 ||
        top > 0.9 ||
        right > 0.9 ||
        bottom > 0.9 ||
        left + right >= 0.95 ||
        top + bottom >= 0.95
      ) {
        return c.json(
          { ok: false, error: 'crop 四边比例必须在 [0, 0.9] 之间，且相对两边之和小于 0.95' },
          400,
        );
      }
      validatedCrop = { left, top, right, bottom };
    }

    let validatedRestore: PptComCropState | undefined;
    if (body.restoreCrop) {
      const rc = body.restoreCrop;
      const fields = [
        rc.shapeLeft,
        rc.shapeTop,
        rc.shapeWidth,
        rc.shapeHeight,
        rc.pictureWidth,
        rc.pictureHeight,
        rc.pictureOffsetX,
        rc.pictureOffsetY,
        rc.lockAspectRatio,
      ];
      if (
        !fields.every((v) => typeof v === 'number' && Number.isFinite(v)) ||
        (rc.shapeWidth as number) <= 0 ||
        (rc.shapeHeight as number) <= 0
      ) {
        return c.json({ ok: false, error: 'restoreCrop 参数无效' }, 400);
      }
      validatedRestore = {
        shapeLeft: rc.shapeLeft as number,
        shapeTop: rc.shapeTop as number,
        shapeWidth: rc.shapeWidth as number,
        shapeHeight: rc.shapeHeight as number,
        pictureWidth: rc.pictureWidth as number,
        pictureHeight: rc.pictureHeight as number,
        pictureOffsetX: rc.pictureOffsetX as number,
        pictureOffsetY: rc.pictureOffsetY as number,
        lockAspectRatio: Math.trunc(rc.lockAspectRatio as number),
      };
    }

    if (!validatedCrop && !validatedRestore && !body.dryRun) {
      return c.json({ ok: false, error: '缺少 crop 或 restoreCrop 参数' }, 400);
    }

    const res = await applyOfficeCropViaCom({
      host,
      fileName: typeof body.fileName === 'string' ? body.fileName.trim().slice(0, 260) : undefined,
      sheetName:
        typeof body.sheetName === 'string' ? body.sheetName.trim().slice(0, 128) : undefined,
      shapeId: typeof body.shapeId === 'string' ? body.shapeId.trim().slice(0, 64) : undefined,
      shapeName:
        typeof body.shapeName === 'string' ? body.shapeName.trim().slice(0, 200) : undefined,
      inlineIndex:
        typeof body.inlineIndex === 'number' && Number.isFinite(body.inlineIndex)
          ? Math.floor(body.inlineIndex)
          : undefined,
      crop: validatedCrop,
      restoreCrop: validatedRestore,
      dryRun: Boolean(body.dryRun),
    });
    if (!res.ok) return c.json(res, res.unsupported ? 501 : 500);
    return c.json(res);
  });

  app.post('/api/word/inspect-tables-com', async (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });
    if (denied) return c.json({ ok: false, error: denied }, 403);

    const body = (await c.req.json().catch(() => ({}))) as {
      fileName?: unknown;
      tableIndex?: unknown;
      maxTables?: unknown;
    };

    let tableIndex: number | undefined;
    if (body.tableIndex !== undefined && body.tableIndex !== null) {
      const n = Number(body.tableIndex);
      if (!Number.isFinite(n) || !Number.isInteger(n) || n < 0) {
        return c.json({ ok: false, error: 'tableIndex 必须是 >= 0 的整数' }, 400);
      }
      tableIndex = n;
    }

    let maxTables: number | undefined;
    if (body.maxTables !== undefined && body.maxTables !== null) {
      const n = Number(body.maxTables);
      if (!Number.isFinite(n) || n < 1) {
        return c.json({ ok: false, error: 'maxTables 必须是 >= 1 的整数' }, 400);
      }
      maxTables = Math.min(10, Math.floor(n));
    }

    const res = await inspectWordTablesViaCom({
      fileName:
        typeof body.fileName === 'string' && body.fileName.trim()
          ? body.fileName.trim().slice(0, 260)
          : undefined,
      tableIndex,
      maxTables,
    });
    if (!res.ok) return c.json(res, res.unsupported ? 501 : 500);
    return c.json(res);
  });

  app.post('/api/word/format-table-com', async (c) => {
    const denied = validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });
    if (denied) return c.json({ ok: false, error: denied }, 403);

    const body = (await c.req.json().catch(() => ({}))) as Record<string, unknown>;

    const fileName =
      typeof body.fileName === 'string' && body.fileName.trim()
        ? body.fileName.trim().slice(0, 260)
        : undefined;

    let tableIndex: number | undefined;
    if (body.tableIndex !== undefined && body.tableIndex !== null) {
      const n = Number(body.tableIndex);
      if (!Number.isFinite(n) || !Number.isInteger(n) || n < 0) {
        return c.json({ ok: false, error: 'tableIndex 必须是 >= 0 的整数' }, 400);
      }
      tableIndex = n;
    }

    if (body.restoreLayout && typeof body.restoreLayout === 'object') {
      const snap = body.restoreLayout as Partial<WordTableLayoutSnapshot>;
      if (
        typeof snap.tableIndex !== 'number' ||
        !Number.isInteger(snap.tableIndex) ||
        snap.tableIndex < 0 ||
        !Array.isArray(snap.cells)
      ) {
        return c.json({ ok: false, error: 'restoreLayout 快照结构无效' }, 400);
      }
      const res = await formatWordTableViaCom({
        fileName,
        tableIndex: snap.tableIndex,
        restoreLayout: snap as WordTableLayoutSnapshot,
      });
      if (!res.ok) return c.json(res, res.unsupported ? 501 : 500);
      return c.json(res);
    }

    const allowedAutoFit = new Set<WordTableAutoFitMode>([
      'fit_single_line',
      'content',
      'window',
      'fixed',
      'distribute',
    ]);
    let autoFit: WordTableAutoFitMode | undefined;
    if (body.autoFit !== undefined && body.autoFit !== null) {
      if (typeof body.autoFit !== 'string' || !allowedAutoFit.has(body.autoFit as WordTableAutoFitMode)) {
        return c.json({ ok: false, error: 'autoFit 仅支持 fit_single_line / content / window / fixed / distribute' }, 400);
      }
      autoFit = body.autoFit as WordTableAutoFitMode;
    }

    let columnWidthsPt: number[] | undefined;
    if (body.columnWidthsPt !== undefined && body.columnWidthsPt !== null) {
      if (!Array.isArray(body.columnWidthsPt) || body.columnWidthsPt.length === 0) {
        return c.json({ ok: false, error: 'columnWidthsPt 必须是非空正数数组' }, 400);
      }
      const parsed = body.columnWidthsPt.map((v) => Number(v));
      if (parsed.some((n) => !Number.isFinite(n) || n < 12 || n > 2000)) {
        return c.json({ ok: false, error: 'columnWidthsPt 每列宽度必须在 12–2000 pt 之间' }, 400);
      }
      columnWidthsPt = parsed;
    }

    let columnWidthPercents: number[] | undefined;
    if (body.columnWidthPercents !== undefined && body.columnWidthPercents !== null) {
      if (!Array.isArray(body.columnWidthPercents) || body.columnWidthPercents.length === 0) {
        return c.json({ ok: false, error: 'columnWidthPercents 必须是非空正数数组' }, 400);
      }
      const parsed = body.columnWidthPercents.map((v) => Number(v));
      if (parsed.some((n) => !Number.isFinite(n) || n <= 0 || n > 100)) {
        return c.json({ ok: false, error: 'columnWidthPercents 每列比例必须在 (0, 100] 之间' }, 400);
      }
      columnWidthPercents = parsed;
    }

    const allowedHAlign = new Set<WordCellHorizontalAlignment>(['Left', 'Centered', 'Right', 'Justified']);
    const allowedTAlign = new Set<WordTableAlignment>(['Left', 'Centered', 'Right']);
    const allowedVAlign = new Set<WordCellVerticalAlignment>(['Top', 'Center', 'Bottom']);
    const allowedRowRule = new Set<WordRowHeightRule>(['Auto', 'AtLeast', 'Exactly']);

    let columns: WordTableColumnSpec[] | undefined;
    if (body.columns !== undefined && body.columns !== null) {
      if (!Array.isArray(body.columns) || body.columns.length === 0) {
        return c.json({ ok: false, error: 'columns 必须是非空数组' }, 400);
      }
      const parsed: WordTableColumnSpec[] = [];
      for (const item of body.columns) {
        if (!item || typeof item !== 'object') {
          return c.json({ ok: false, error: 'columns 元素必须是对象' }, 400);
        }
        const rec = item as Record<string, unknown>;
        const idx = Number(rec.index);
        if (!Number.isInteger(idx) || idx < 0) {
          return c.json({ ok: false, error: 'columns[].index 必须是 >= 0 的整数' }, 400);
        }
        const spec: WordTableColumnSpec = { index: idx };
        if (rec.widthPt !== undefined && rec.widthPt !== null) {
          const w = Number(rec.widthPt);
          if (!Number.isFinite(w) || w < 12 || w > 2000) {
            return c.json({ ok: false, error: 'columns[].widthPt 必须在 12–2000 pt 之间' }, 400);
          }
          spec.widthPt = w;
        }
        if (rec.widthPercent !== undefined && rec.widthPercent !== null) {
          const p = Number(rec.widthPercent);
          if (!Number.isFinite(p) || p <= 0 || p > 100) {
            return c.json({ ok: false, error: 'columns[].widthPercent 必须在 (0, 100] 之间' }, 400);
          }
          spec.widthPercent = p;
        }
        if (rec.horizontalAlignment !== undefined && rec.horizontalAlignment !== null) {
          if (
            typeof rec.horizontalAlignment !== 'string' ||
            !allowedHAlign.has(rec.horizontalAlignment as WordCellHorizontalAlignment)
          ) {
            return c.json({ ok: false, error: 'columns[].horizontalAlignment 无效' }, 400);
          }
          spec.horizontalAlignment = rec.horizontalAlignment as WordCellHorizontalAlignment;
        }
        parsed.push(spec);
      }
      columns = parsed;
    }

    let tableWidthPt: number | undefined;
    if (body.tableWidthPt !== undefined && body.tableWidthPt !== null) {
      const w = Number(body.tableWidthPt);
      if (!Number.isFinite(w) || w < 20 || w > 3000) {
        return c.json({ ok: false, error: 'tableWidthPt 必须在 20–3000 pt 之间' }, 400);
      }
      tableWidthPt = w;
    }

    let tableWidthPercent: number | undefined;
    if (body.tableWidthPercent !== undefined && body.tableWidthPercent !== null) {
      const p = Number(body.tableWidthPercent);
      if (!Number.isFinite(p) || p < 5 || p > 150) {
        return c.json({ ok: false, error: 'tableWidthPercent 必须在 5–150 之间' }, 400);
      }
      tableWidthPercent = p;
    }

    let cellPadding: WordTablePaddingPt | undefined;
    if (body.cellPadding !== undefined && body.cellPadding !== null) {
      if (typeof body.cellPadding !== 'object') {
        return c.json({ ok: false, error: 'cellPadding 必须是对象' }, 400);
      }
      const p = body.cellPadding as Record<string, unknown>;
      const outPad: WordTablePaddingPt = {};
      for (const side of ['top', 'bottom', 'left', 'right'] as const) {
        if (p[side] !== undefined && p[side] !== null) {
          const val = Number(p[side]);
          if (!Number.isFinite(val) || val < 0 || val > 144) {
            return c.json({ ok: false, error: `cellPadding.${side} 必须在 0–144 pt 之间` }, 400);
          }
          outPad[side] = val;
        }
      }
      if (Object.keys(outPad).length > 0) {
        cellPadding = outPad;
      }
    }

    let cellSpacingPt: number | undefined;
    if (body.cellSpacingPt !== undefined && body.cellSpacingPt !== null) {
      const s = Number(body.cellSpacingPt);
      if (!Number.isFinite(s) || s < 0 || s > 72) {
        return c.json({ ok: false, error: 'cellSpacingPt 必须在 0–72 pt 之间' }, 400);
      }
      cellSpacingPt = s;
    }

    let alignment: WordTableAlignment | undefined;
    if (body.alignment !== undefined && body.alignment !== null) {
      if (typeof body.alignment !== 'string' || !allowedTAlign.has(body.alignment as WordTableAlignment)) {
        return c.json({ ok: false, error: 'alignment 仅支持 Left / Centered / Right' }, 400);
      }
      alignment = body.alignment as WordTableAlignment;
    }

    let horizontalAlignment: WordCellHorizontalAlignment | undefined;
    if (body.horizontalAlignment !== undefined && body.horizontalAlignment !== null) {
      if (
        typeof body.horizontalAlignment !== 'string' ||
        !allowedHAlign.has(body.horizontalAlignment as WordCellHorizontalAlignment)
      ) {
        return c.json({ ok: false, error: 'horizontalAlignment 仅支持 Left / Centered / Right / Justified' }, 400);
      }
      horizontalAlignment = body.horizontalAlignment as WordCellHorizontalAlignment;
    }

    let verticalAlignment: WordCellVerticalAlignment | undefined;
    if (body.verticalAlignment !== undefined && body.verticalAlignment !== null) {
      if (
        typeof body.verticalAlignment !== 'string' ||
        !allowedVAlign.has(body.verticalAlignment as WordCellVerticalAlignment)
      ) {
        return c.json({ ok: false, error: 'verticalAlignment 仅支持 Top / Center / Bottom' }, 400);
      }
      verticalAlignment = body.verticalAlignment as WordCellVerticalAlignment;
    }

    let rowHeightPt: number | undefined;
    if (body.rowHeightPt !== undefined && body.rowHeightPt !== null) {
      const h = Number(body.rowHeightPt);
      if (!Number.isFinite(h) || h <= 0 || h > 1000) {
        return c.json({ ok: false, error: 'rowHeightPt 必须在 (0, 1000] pt 之间' }, 400);
      }
      rowHeightPt = h;
    }

    let rowHeightRule: WordRowHeightRule | undefined;
    if (body.rowHeightRule !== undefined && body.rowHeightRule !== null) {
      if (typeof body.rowHeightRule !== 'string' || !allowedRowRule.has(body.rowHeightRule as WordRowHeightRule)) {
        return c.json({ ok: false, error: 'rowHeightRule 仅支持 Auto / AtLeast / Exactly' }, 400);
      }
      rowHeightRule = body.rowHeightRule as WordRowHeightRule;
    }

    let fontSizePt: number | undefined;
    if (body.fontSizePt !== undefined && body.fontSizePt !== null) {
      const fs = Number(body.fontSizePt);
      if (!Number.isFinite(fs) || fs < 4 || fs > 72) {
        return c.json({ ok: false, error: 'fontSizePt 必须在 4–72 pt 之间' }, 400);
      }
      fontSizePt = fs;
    }

    const clearCellIndents = typeof body.clearCellIndents === 'boolean' ? body.clearCellIndents : undefined;
    const fillPageWidth = typeof body.fillPageWidth === 'boolean' ? body.fillPageWidth : undefined;
    const headerRowRepeat = typeof body.headerRowRepeat === 'boolean' ? body.headerRowRepeat : undefined;
    const allowBreakAcrossPages =
      typeof body.allowBreakAcrossPages === 'boolean' ? body.allowBreakAcrossPages : undefined;

    const hasAnyMutation = Boolean(
      autoFit ||
        columnWidthsPt ||
        columnWidthPercents ||
        columns ||
        tableWidthPt !== undefined ||
        tableWidthPercent !== undefined ||
        cellPadding ||
        cellSpacingPt !== undefined ||
        alignment ||
        horizontalAlignment ||
        verticalAlignment ||
        rowHeightPt !== undefined ||
        fontSizePt !== undefined ||
        clearCellIndents ||
        headerRowRepeat !== undefined ||
        allowBreakAcrossPages !== undefined,
    );
    if (!hasAnyMutation) {
      return c.json({ ok: false, error: '请至少指定一项表格排版调整参数（如 autoFit、columnWidthsPt、cellPadding 等）' }, 400);
    }

    const res = await formatWordTableViaCom({
      fileName,
      tableIndex,
      autoFit,
      fillPageWidth,
      columnWidthsPt,
      columnWidthPercents,
      columns,
      tableWidthPt,
      tableWidthPercent,
      cellPadding,
      cellSpacingPt,
      alignment,
      horizontalAlignment,
      verticalAlignment,
      rowHeightPt,
      rowHeightRule,
      fontSizePt,
      clearCellIndents,
      headerRowRepeat,
      allowBreakAcrossPages,
    });
    if (!res.ok) return c.json(res, res.unsupported ? 501 : 500);
    return c.json(res);
  });

  // =========================================================================
  // Adobe Acrobat PDF COM & PyMuPDF Endpoints (strictly local same-origin)
  // =========================================================================
  const checkPdfLocalOrigin = (c: { req: { header: (name: string) => string | undefined } }) =>
    validateLocalSameOrigin({
      fetchSite: c.req.header('sec-fetch-site'),
      origin: c.req.header('origin'),
    });

  app.get('/api/pdf/status', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const status = await probePdfEngine();
    return c.json(status, status.ok ? 200 : 500);
  });

  app.get('/api/pdf/active', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const active = await getActivePdfDocWithPin();
    return c.json(active, active.ok ? 200 : 500);
  });

  app.post('/api/pdf/context-hint', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      reason?: unknown;
      windowTitle?: unknown;
    };
    const reason =
      typeof body.reason === 'string' && body.reason.trim()
        ? body.reason.trim().slice(0, 64)
        : 'unknown';
    const windowTitle =
      typeof body.windowTitle === 'string' ? body.windowTitle.trim().slice(0, 260) : undefined;
    const deliveredCount = broadcastPdfContextChanged({
      reason,
      windowTitle,
      ts: Date.now(),
    });
    return c.json({ ok: true, deliveredCount });
  });

  app.post('/api/system/pick-pdf-file', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as { initialDir?: string };
    try {
      const res = await pickLocalPdfFile(body.initialDir);
      return c.json({ ok: true, ...res });
    } catch (err) {
      return c.json({ ok: false, error: err instanceof Error ? err.message : String(err) }, 500);
    }
  });

  app.post('/api/pdf/pin', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as { filePath?: string | null };
    const raw =
      body.filePath === null || body.filePath === undefined
        ? null
        : typeof body.filePath === 'string'
          ? body.filePath
          : null;
    const res = setPinnedPdf(raw);
    if (res.ok) {
      const nextNorm = res.filePath ? res.filePath.trim().replace(/\//g, '\\').toLowerCase() : '';
      if (lastPdfExtract?.filePath) {
        const prevNorm = lastPdfExtract.filePath.trim().replace(/\//g, '\\').toLowerCase();
        if (!nextNorm || prevNorm !== nextNorm) {
          lastPdfExtract = null;
        }
      }
      if (currentSelection?.host === 'pdf') {
        const selPath = currentSelection.pdfAnchor?.filePath || currentSelection.docId || '';
        const selNorm = selPath.trim().replace(/\//g, '\\').toLowerCase();
        if (!selNorm || !nextNorm || selNorm !== nextNorm) {
          currentSelection = {
            host: 'pdf',
            hasSelection: false,
            updatedAt: nextMonotonicTimestamp(),
          };
          broadcastSelection(currentSelection);
        }
      }
    }
    return c.json(res, res.ok ? 200 : 400);
  });

  app.post('/api/pdf/unlock', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      filePath?: string;
      password?: string;
    };
    const res = await unlockPdf(
      typeof body.filePath === 'string' ? body.filePath : undefined,
      typeof body.password === 'string' ? body.password : '',
    );
    return c.json(res, res.ok ? 200 : 400);
  });

  app.post('/api/pdf/lock', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as { filePath?: string };
    const res = await lockPdf(typeof body.filePath === 'string' ? body.filePath : undefined);
    return c.json(res);
  });

  app.post('/api/pdf/snapshots', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as { filePath?: string };
    const resolved = await resolveActiveOrExplicitPdfPath(
      typeof body.filePath === 'string' ? body.filePath : undefined,
    );
    if (!resolved.ok) return c.json({ ok: false, error: resolved.error }, 400);
    const list = listPdfBackupSnapshots(resolved.filePath).map((s) => ({
      snapshotId: s.snapshotId,
      description: s.description,
      createdAt: s.createdAt,
      sizeBytes: s.sizeBytes,
    }));
    return c.json({ ok: true, filePath: resolved.filePath, snapshots: list });
  });

  app.post('/api/pdf/op', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      op?: string;
      args?: Record<string, unknown>;
      providerId?: string;
      model?: string;
      expectedDocVersion?: string;
    };
    if (!body.op || typeof body.op !== 'string' || !body.op.trim()) {
      return c.json({ ok: false, error: 'op 不能为空' }, 400);
    }
    try {
      const res = await runPdfOp(body.op, body.args, {
        providerId: typeof body.providerId === 'string' ? body.providerId : undefined,
        model: typeof body.model === 'string' ? body.model : undefined,
        expectedDocVersion:
          typeof body.expectedDocVersion === 'string' ? body.expectedDocVersion : undefined,
      });
      if (res.unknownOp) {
        return c.json(res, 400);
      }
      return c.json(res, res.ok === false ? 400 : 200);
    } catch (err) {
      return c.json({ ok: false, error: err instanceof Error ? err.message : String(err) }, 500);
    }
  });

  app.post('/api/pdf/navigate', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      filePath?: string;
      page?: number;
      searchText?: string;
    };
    const page = Number(body.page);
    if (!Number.isFinite(page) || page < 1) {
      return c.json({ ok: false, error: 'page 必须是 >= 1 的整数' }, 400);
    }
    const searchText = typeof body.searchText === 'string' && body.searchText.trim() ? body.searchText.trim() : undefined;
    const filePath = typeof body.filePath === 'string' ? body.filePath : undefined;
    let res;
    if (searchText) {
      try {
        res = await navigatePdfToQuote({
          filePath,
          page: Math.floor(page),
          searchText,
        });
      } catch {
        res = await navigateAcrobatPage({
          filePath,
          page: Math.floor(page),
          searchText,
        });
      }
    } else {
      res = await navigateAcrobatPage({
        filePath,
        page: Math.floor(page),
      });
    }
    return c.json(res, res.ok ? 200 : res.unsupported ? 501 : 400);
  });

  app.post('/api/pdf/outline', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as { filePath?: string };
    const res = await getPdfOutline(typeof body.filePath === 'string' ? body.filePath : undefined);
    return c.json(res, res.ok ? 200 : 400);
  });

  app.post('/api/pdf/read-pages', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      filePath?: string;
      startPage?: unknown;
      endPage?: unknown;
      includeBlocks?: unknown;
    };
    if (body.startPage !== undefined && (typeof body.startPage !== 'number' || !Number.isSafeInteger(body.startPage) || body.startPage < 1)) {
      return c.json({ ok: false, error: `无效的起始页码 startPage=${String(body.startPage)}` }, 400);
    }
    if (body.endPage !== undefined && (typeof body.endPage !== 'number' || !Number.isSafeInteger(body.endPage) || body.endPage < 1)) {
      return c.json({ ok: false, error: `无效的结束页码 endPage=${String(body.endPage)}` }, 400);
    }
    if (body.includeBlocks !== undefined && typeof body.includeBlocks !== 'boolean') {
      return c.json({ ok: false, error: 'includeBlocks 必须为布尔值' }, 400);
    }
    const res = await readPdfPages({
      filePath: typeof body.filePath === 'string' ? body.filePath : undefined,
      startPage: typeof body.startPage === 'number' ? body.startPage : undefined,
      endPage: typeof body.endPage === 'number' ? body.endPage : undefined,
      includeBlocks: body.includeBlocks === true,
    });
    return c.json(res, res.ok ? 200 : 400);
  });

  app.post('/api/pdf/search', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      filePath?: string;
      query?: string;
      startPage?: unknown;
      endPage?: unknown;
      maxMatches?: unknown;
    };
    if (!body.query || !String(body.query).trim()) {
      return c.json({ ok: false, error: 'query 不能为空' }, 400);
    }
    if (body.startPage !== undefined && (typeof body.startPage !== 'number' || !Number.isSafeInteger(body.startPage) || body.startPage < 1)) {
      return c.json({ ok: false, error: `无效的 startPage=${String(body.startPage)}` }, 400);
    }
    if (body.endPage !== undefined && (typeof body.endPage !== 'number' || !Number.isSafeInteger(body.endPage) || body.endPage < 1)) {
      return c.json({ ok: false, error: `无效的 endPage=${String(body.endPage)}` }, 400);
    }
    if (typeof body.startPage === 'number' && typeof body.endPage === 'number' && body.endPage < body.startPage) {
      return c.json({ ok: false, error: `endPage (${body.endPage}) 不能小于 startPage (${body.startPage})` }, 400);
    }
    if (body.maxMatches !== undefined && (typeof body.maxMatches !== 'number' || !Number.isSafeInteger(body.maxMatches) || body.maxMatches < 1)) {
      return c.json({ ok: false, error: `无效的 maxMatches=${String(body.maxMatches)}` }, 400);
    }
    const res = await searchPdfText({
      filePath: typeof body.filePath === 'string' ? body.filePath : undefined,
      query: String(body.query),
      startPage: typeof body.startPage === 'number' ? body.startPage : undefined,
      endPage: typeof body.endPage === 'number' ? body.endPage : undefined,
      maxMatches: typeof body.maxMatches === 'number' ? body.maxMatches : undefined,
    });
    return c.json(res, res.ok ? 200 : 400);
  });

  app.post('/api/pdf/extract-selection', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      filePath?: string;
      fileName?: string;
      page?: number;
      x0?: number;
      y0?: number;
      x1?: number;
      y1?: number;
      clickCount?: number;
    };
    const res = await extractPdfSelection({
      filePath: typeof body.filePath === 'string' ? body.filePath : undefined,
      fileName: typeof body.fileName === 'string' ? body.fileName : undefined,
      page: typeof body.page === 'number' ? body.page : 1,
      x0: typeof body.x0 === 'number' ? body.x0 : 0,
      y0: typeof body.y0 === 'number' ? body.y0 : 0,
      x1: typeof body.x1 === 'number' ? body.x1 : 0,
      y1: typeof body.y1 === 'number' ? body.y1 : 0,
      clickCount: typeof body.clickCount === 'number' ? body.clickCount : 1,
    });
    if (res.ok && res.hasSelection && typeof res.text === 'string' && res.text.trim()) {
      const rawRect = Array.isArray(res.rect) && res.rect.length === 4
        ? (res.rect.map(Number) as [number, number, number, number])
        : undefined;
      lastPdfExtract = {
        filePath:
          typeof res.filePath === 'string'
            ? res.filePath
            : typeof body.filePath === 'string'
              ? body.filePath
              : undefined,
        page: typeof res.page === 'number' ? res.page : typeof body.page === 'number' ? body.page : 1,
        rect: rawRect,
        text: res.text,
        at: Date.now(),
      };
    }
    return c.json(res, res.ok ? 200 : 400);
  });

  app.post('/api/pdf/annotations/read', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      filePath?: string;
      startPage?: unknown;
      endPage?: unknown;
      author?: string;
      offset?: unknown;
      limit?: unknown;
    };
    if (body.startPage !== undefined && (typeof body.startPage !== 'number' || !Number.isSafeInteger(body.startPage) || body.startPage < 1)) {
      return c.json({ ok: false, error: `无效的起始页码 startPage=${String(body.startPage)}` }, 400);
    }
    if (body.endPage !== undefined && (typeof body.endPage !== 'number' || !Number.isSafeInteger(body.endPage) || body.endPage < 1)) {
      return c.json({ ok: false, error: `无效的结束页码 endPage=${String(body.endPage)}` }, 400);
    }
    if (body.offset !== undefined && (typeof body.offset !== 'number' || !Number.isSafeInteger(body.offset) || body.offset < 0)) {
      return c.json({ ok: false, error: `无效的分页偏移 offset=${String(body.offset)}` }, 400);
    }
    if (body.limit !== undefined && (typeof body.limit !== 'number' || !Number.isSafeInteger(body.limit) || body.limit < 1 || body.limit > 500)) {
      return c.json({ ok: false, error: `无效的分页大小 limit=${String(body.limit)}（须为 1–500 的整数）` }, 400);
    }
    const res = await readPdfAnnotations({
      filePath: typeof body.filePath === 'string' ? body.filePath : undefined,
      startPage: typeof body.startPage === 'number' ? body.startPage : undefined,
      endPage: typeof body.endPage === 'number' ? body.endPage : undefined,
      author: typeof body.author === 'string' ? body.author : undefined,
      offset: typeof body.offset === 'number' ? body.offset : undefined,
      limit: typeof body.limit === 'number' ? body.limit : undefined,
    });
    return c.json(res, res.ok ? 200 : 400);
  });

  app.post('/api/pdf/annotations/add', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      filePath?: string;
      annotations?: PdfAnnotationInput[];
      author?: string;
      expectedDocVersion?: string;
    };
    if (!Array.isArray(body.annotations) || body.annotations.length === 0) {
      return c.json({ ok: false, error: 'annotations 必须是非空数组' }, 400);
    }
    for (let i = 0; i < body.annotations.length; i += 1) {
      const item = body.annotations[i] as unknown as Record<string, unknown> | null;
      if (!item || typeof item !== 'object') {
        return c.json({ ok: false, error: `annotations[${i}] 必须是对象` }, 400);
      }
      if (typeof item.page !== 'number' || !Number.isSafeInteger(item.page) || item.page < 1) {
        return c.json({ ok: false, error: `annotations[${i}].page=${String(item.page)} 必须为 >= 1 的整数` }, 400);
      }
      if (item.occurrence !== undefined && (typeof item.occurrence !== 'number' || !Number.isSafeInteger(item.occurrence) || item.occurrence < 0)) {
        return c.json({ ok: false, error: `annotations[${i}].occurrence=${String(item.occurrence)} 必须为 >= 0 的整数` }, 400);
      }
    }
    try {
      const res = await addPdfAnnotations({
        filePath: typeof body.filePath === 'string' ? body.filePath : undefined,
        annotations: body.annotations,
        author: typeof body.author === 'string' ? body.author : undefined,
        expectedDocVersion:
          typeof body.expectedDocVersion === 'string' ? body.expectedDocVersion : undefined,
      });
      return c.json(res, res.ok ? 200 : 400);
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return c.json({ ok: false, error: message }, 500);
    }
  });

  app.post('/api/pdf/annotations/delete', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      filePath?: string;
      annotIds?: unknown;
      page?: unknown;
      author?: string;
      scope?: unknown;
      deleteAllOnPage?: unknown;
      expectedDocVersion?: string;
    };
    if (body.annotIds !== undefined) {
      if (!Array.isArray(body.annotIds) || body.annotIds.length === 0) {
        return c.json(
          { ok: false, deletedCount: 0, deletedIds: [], error: 'annotIds 必须为非空字符串数组（不可为空数组）' },
          400,
        );
      }
      if (body.annotIds.some((id) => typeof id !== 'string' || !id.trim())) {
        return c.json(
          { ok: false, deletedCount: 0, deletedIds: [], error: 'annotIds 包含空白或非法批注 ID，已整批拒绝' },
          400,
        );
      }
    }
    if (body.page !== undefined) {
      if (typeof body.page !== 'number' || !Number.isSafeInteger(body.page) || body.page < 1) {
        return c.json(
          { ok: false, deletedCount: 0, deletedIds: [], error: `无效的页码 page=${String(body.page)}（必须为 >= 1 的整数）` },
          400,
        );
      }
    }
    if (body.deleteAllOnPage !== undefined && typeof body.deleteAllOnPage !== 'boolean') {
      return c.json({ ok: false, deletedCount: 0, deletedIds: [], error: 'deleteAllOnPage 必须为布尔值' }, 400);
    }
    if (body.scope !== undefined && (typeof body.scope !== 'string' || !['ids', 'author', 'page'].includes(body.scope))) {
      return c.json({ ok: false, deletedCount: 0, deletedIds: [], error: 'scope 仅支持 ids / author / page' }, 400);
    }
    try {
      const res = await deletePdfAnnotations({
        filePath: typeof body.filePath === 'string' ? body.filePath : undefined,
        annotIds: body.annotIds,
        page: body.page,
        author: typeof body.author === 'string' ? body.author : undefined,
        scope: typeof body.scope === 'string' ? (body.scope as 'ids' | 'author' | 'page') : undefined,
        deleteAllOnPage: typeof body.deleteAllOnPage === 'boolean' ? body.deleteAllOnPage : undefined,
        expectedDocVersion:
          typeof body.expectedDocVersion === 'string' ? body.expectedDocVersion : undefined,
      });
      return c.json(res, res.ok ? 200 : 400);
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return c.json({ ok: false, error: message }, 500);
    }
  });

  app.post('/api/pdf/edit-body-text', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      filePath?: string;
      edits?: PdfBodyTextEditInput[];
      expectedDocVersion?: string;
    };
    if (!Array.isArray(body.edits) || body.edits.length === 0) {
      return c.json({ ok: false, error: 'edits 必须是非空数组' }, 400);
    }
    try {
      const res = await editPdfBodyText({
        filePath: typeof body.filePath === 'string' ? body.filePath : undefined,
        edits: body.edits,
        expectedDocVersion:
          typeof body.expectedDocVersion === 'string' ? body.expectedDocVersion : undefined,
      });
      return c.json(res, res.ok ? 200 : 400);
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return c.json({ ok: false, error: message }, 500);
    }
  });

  app.post('/api/pdf/render-page', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      filePath?: string;
      page?: unknown;
      dpi?: unknown;
      rect?: unknown;
      cropNormalized?: unknown;
    };
    if (body.page !== undefined && (typeof body.page !== 'number' || !Number.isSafeInteger(body.page) || body.page < 1)) {
      return c.json({ ok: false, error: `无效的 page=${String(body.page)}（必须为 >= 1 的整数）` }, 400);
    }
    if (body.dpi !== undefined && (typeof body.dpi !== 'number' || !Number.isFinite(body.dpi) || body.dpi < 36 || body.dpi > 600)) {
      return c.json({ ok: false, error: `无效的 dpi=${String(body.dpi)}（必须在 36–600 之间）` }, 400);
    }
    let validatedRect: [number, number, number, number] | undefined;
    if (body.rect !== undefined) {
      if (
        !Array.isArray(body.rect) ||
        body.rect.length !== 4 ||
        body.rect.some((v) => typeof v !== 'number' || !Number.isFinite(v)) ||
        (body.rect[2] as number) <= (body.rect[0] as number) ||
        (body.rect[3] as number) <= (body.rect[1] as number)
      ) {
        return c.json({ ok: false, error: 'rect 必须是有效的 4 元数字数组 [x0, y0, x1, y1]（满足 x1 > x0 且 y1 > y0）' }, 400);
      }
      validatedRect = body.rect as [number, number, number, number];
    }
    const res = await renderPdfPage({
      filePath: typeof body.filePath === 'string' ? body.filePath : undefined,
      page: typeof body.page === 'number' ? body.page : 1,
      dpi: typeof body.dpi === 'number' ? body.dpi : 150,
      rect: validatedRect,
      cropNormalized: body.cropNormalized as { x: number; y: number; w: number; h: number } | undefined,
    });
    return c.json(res, res.ok ? 200 : 400);
  });

  app.post('/api/pdf/extract-tables', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      filePath?: string;
      startPage?: unknown;
      endPage?: unknown;
    };
    if (body.startPage !== undefined && (typeof body.startPage !== 'number' || !Number.isSafeInteger(body.startPage) || body.startPage < 1)) {
      return c.json({ ok: false, error: `无效的 startPage=${String(body.startPage)}` }, 400);
    }
    if (body.endPage !== undefined && (typeof body.endPage !== 'number' || !Number.isSafeInteger(body.endPage) || body.endPage < 1)) {
      return c.json({ ok: false, error: `无效的 endPage=${String(body.endPage)}` }, 400);
    }
    if (typeof body.startPage === 'number' && typeof body.endPage === 'number' && body.endPage < body.startPage) {
      return c.json({ ok: false, error: `endPage (${body.endPage}) 不能小于 startPage (${body.startPage})` }, 400);
    }
    const res = await extractPdfTables({
      filePath: typeof body.filePath === 'string' ? body.filePath : undefined,
      startPage: typeof body.startPage === 'number' ? body.startPage : 1,
      endPage: typeof body.endPage === 'number' ? body.endPage : undefined,
    });
    return c.json(res, res.ok ? 200 : 400);
  });

  app.post('/api/pdf/insert-image', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      filePath?: string;
      page?: unknown;
      newPage?: unknown;
      imageBase64?: string;
      mimeType?: string;
      rect?: unknown;
      expectedDocVersion?: string;
    };
    if (!body.imageBase64 || typeof body.imageBase64 !== 'string') {
      return c.json({ ok: false, error: '缺少 imageBase64 图片数据' }, 400);
    }
    if (body.page !== undefined && (typeof body.page !== 'number' || !Number.isSafeInteger(body.page) || body.page < 1)) {
      return c.json({ ok: false, error: `无效的 page=${String(body.page)}（必须为 >= 1 的整数）` }, 400);
    }
    if (body.newPage !== undefined && typeof body.newPage !== 'boolean') {
      return c.json({ ok: false, error: 'newPage 必须为布尔值' }, 400);
    }
    let validatedRect: [number, number, number, number] | undefined;
    if (body.rect !== undefined) {
      if (
        !Array.isArray(body.rect) ||
        body.rect.length !== 4 ||
        body.rect.some((v) => typeof v !== 'number' || !Number.isFinite(v)) ||
        (body.rect[2] as number) <= (body.rect[0] as number) ||
        (body.rect[3] as number) <= (body.rect[1] as number)
      ) {
        return c.json({ ok: false, error: 'rect 必须是有效的 4 元数字数组 [x0, y0, x1, y1]（满足 x1 > x0 且 y1 > y0）' }, 400);
      }
      validatedRect = body.rect as [number, number, number, number];
    }
    try {
      const res = await insertPdfImage({
        filePath: typeof body.filePath === 'string' ? body.filePath : undefined,
        page: typeof body.page === 'number' ? body.page : 1,
        newPage: body.newPage === true,
        imageBase64: body.imageBase64,
        mimeType: typeof body.mimeType === 'string' ? body.mimeType : undefined,
        rect: validatedRect,
        expectedDocVersion:
          typeof body.expectedDocVersion === 'string' ? body.expectedDocVersion : undefined,
      });
      return c.json(res, res.ok ? 200 : 400);
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return c.json({ ok: false, error: message }, 500);
    }
  });

  app.post('/api/pdf/manage-pages', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      filePath?: string;
      action?: PdfManagePagesAction;
      pages?: number[];
      angle?: number;
      outputPath?: string;
      afterPage?: number;
      count?: number;
      newOrder?: number[];
      sourcePath?: string;
      sourcePages?: number[];
      ranges?: Array<[number, number]>;
      outputDir?: string;
      margins?: { top?: number; right?: number; bottom?: number; left?: number };
      labels?: Array<{ startpage: number; prefix?: string; style?: string; firstpagenum?: number }>;
      expectedDocVersion?: string;
    };
    const validActions = new Set<string>([
      'rotate',
      'delete_pages',
      'extract_pages',
      'save_copy',
      'insert_blank',
      'reorder',
      'merge',
      'split',
      'crop',
      'set_page_labels',
    ]);
    if (!body.action || !validActions.has(body.action)) {
      return c.json(
        {
          ok: false,
          error:
            'action 仅支持 rotate / delete_pages / extract_pages / save_copy / insert_blank / reorder / merge / split / crop / set_page_labels',
        },
        400,
      );
    }
    if (body.afterPage !== undefined && (typeof body.afterPage !== 'number' || !Number.isSafeInteger(body.afterPage) || body.afterPage < 0)) {
      return c.json({ ok: false, error: `无效的 afterPage=${String(body.afterPage)}（必须为 >= 0 的整数）` }, 400);
    }
    if (body.count !== undefined && (typeof body.count !== 'number' || !Number.isSafeInteger(body.count) || body.count < 1 || body.count > 50)) {
      return c.json({ ok: false, error: `无效的 count=${String(body.count)}（必须为 1–50 的整数）` }, 400);
    }
    try {
      const res = await managePdfPages({
        filePath: typeof body.filePath === 'string' ? body.filePath : undefined,
        action: body.action,
        pages: body.pages as number[] | undefined,
        angle: body.angle,
        outputPath: typeof body.outputPath === 'string' ? body.outputPath : undefined,
        afterPage: body.afterPage,
        count: body.count,
        newOrder: body.newOrder as number[] | undefined,
        sourcePath: typeof body.sourcePath === 'string' ? body.sourcePath : undefined,
        sourcePages: body.sourcePages as number[] | undefined,
        ranges: Array.isArray(body.ranges) ? body.ranges : undefined,
        outputDir: typeof body.outputDir === 'string' ? body.outputDir : undefined,
        margins: body.margins && typeof body.margins === 'object' ? body.margins : undefined,
        labels: Array.isArray(body.labels) ? body.labels : undefined,
        expectedDocVersion:
          typeof body.expectedDocVersion === 'string' ? body.expectedDocVersion : undefined,
      });
      return c.json(res, res.ok ? 200 : 400);
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return c.json({ ok: false, error: message }, 500);
    }
  });

  app.post('/api/pdf/annotations/undo', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      snapshotId?: string;
      annotIds?: unknown;
      filePath?: string;
    };
    if (!body.snapshotId || typeof body.snapshotId !== 'string' || !body.snapshotId.trim()) {
      return c.json({ ok: false, error: '缺少 snapshotId' }, 400);
    }
    if (!Array.isArray(body.annotIds) || body.annotIds.length === 0) {
      return c.json({ ok: false, error: 'annotIds 必须是非空数组' }, 400);
    }
    const annotIds = body.annotIds
      .filter((x): x is string => typeof x === 'string')
      .map((s) => s.trim())
      .filter(Boolean);
    if (annotIds.length === 0) {
      return c.json({ ok: false, error: 'annotIds 必须是非空字符串数组' }, 400);
    }
    try {
      const res = await undoPdfAnnotations({
        snapshotId: body.snapshotId.trim(),
        annotIds,
        filePath: typeof body.filePath === 'string' ? body.filePath : undefined,
      });
      return c.json(res, res.ok ? 200 : 400);
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return c.json({ ok: false, error: message }, 500);
    }
  });

  app.post('/api/pdf/restore-snapshot', async (c) => {
    const denied = checkPdfLocalOrigin(c);
    if (denied) return c.json({ ok: false, error: denied }, 403);
    const body = (await c.req.json().catch(() => ({}))) as {
      snapshotId?: string;
      backupCurrent?: boolean;
      expectedFilePath?: string;
    };
    if (!body.snapshotId || typeof body.snapshotId !== 'string') {
      return c.json({ ok: false, error: '缺少 snapshotId' }, 400);
    }
    if (body.backupCurrent !== undefined && typeof body.backupCurrent !== 'boolean') {
      return c.json({ ok: false, error: 'backupCurrent 必须为布尔值' }, 400);
    }
    try {
      const res = await restorePdfSnapshot(body.snapshotId.trim(), {
        backupCurrent: body.backupCurrent === true,
        expectedFilePath:
          typeof body.expectedFilePath === 'string' ? body.expectedFilePath : undefined,
      });
      return c.json(res, res.ok ? 200 : 400);
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return c.json({ ok: false, error: message }, 500);
    }
  });

  // Static hosting for built Office Add-in (same-origin HTTPS in daily production mode)
  app.get('*', (c) => {
    const rawReqPath = c.req.path === '/' ? '/taskpane.html' : c.req.path;
    const relReq = rawReqPath.replace(/^[/\\]+/, '');
    if (relReq.includes('\0')) {
      return c.text('Forbidden', 403);
    }

    let realDistDir: string;
    try {
      realDistDir = fs.realpathSync(ADDIN_DIST_DIR);
    } catch {
      return c.text(
        'Gemini Office Add-in 前端尚未构建。请先运行 `npm run build` 或使用 `npm run dev` 启动开发模式。',
        404,
      );
    }

    const fullPath = path.resolve(realDistDir, relReq);
    const relCheck = path.relative(realDistDir, fullPath);
    if (relCheck.startsWith('..') || path.isAbsolute(relCheck)) {
      return c.text('Forbidden', 403);
    }

    if (fs.existsSync(fullPath)) {
      let realFile: string;
      try {
        realFile = fs.realpathSync(fullPath);
      } catch {
        return c.text('Forbidden', 403);
      }
      const realRel = path.relative(realDistDir, realFile);
      if (realRel.startsWith('..') || path.isAbsolute(realRel)) {
        return c.text('Forbidden', 403);
      }
      if (fs.statSync(realFile).isFile()) {
        const ext = path.extname(realFile).toLowerCase();
        const contentType = MIME_TYPES[ext] || 'application/octet-stream';
        const data = fs.readFileSync(realFile);
        const headers: Record<string, string> = {
          'Content-Type': contentType,
          'X-Content-Type-Options': 'nosniff',
          'Cache-Control':
            ext === '.html' ? 'no-store, no-cache, must-revalidate' : 'public, max-age=3600',
        };
        if (ext === '.html') {
          headers['Content-Security-Policy'] =
            "default-src 'self'; script-src 'self' 'unsafe-inline' https://appsforoffice.microsoft.com; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; font-src 'self' data:; connect-src 'self' https://localhost:* http://localhost:* https://127.0.0.1:* http://127.0.0.1:*; object-src 'none'; base-uri 'self'";
        }
        return new Response(data, {
          status: 200,
          headers,
        });
      }
    }

    return c.text(
      'Gemini Office Add-in 前端尚未构建。请先运行 `npm run build` 或使用 `npm run dev` 启动开发模式。',
      404,
    );
  });

  return app;
}
