import type {
  AppConfigPublic,
  BubbleActionEvent,
  ChatStreamRequest,
  ConversationRecord,
  ConversationSummary,
  GeneratedImageItem,
  GroundingSource,
  ModelInfo,
  OfficeHostType,
  PdfContextChangedEvent,
  PptBuildRequest,
  PptThemeInfo,
  ProviderKind,
  SelectionBoundsPt,
  SelectionKind,
  SelectionProbeEvent,
  SelectionStateSnapshot,
  SelectionSyncReason,
  StreamEvent,
  UIMessage,
  WorkspaceArtifact,
} from '@gemini-office/shared';

export interface SaveConfigPayload {
  activeProviderId?: string;
  activeModel?: string;
  proxyUrl?: string;
  thinkingLevel?: AppConfigPublic['thinkingLevel'];
  enableWebSearch?: boolean;
  webSearchBackend?: AppConfigPublic['webSearchBackend'];
  webSearchApiKey?: string;
  customSystemPrompt?: string;
  brandMemory?: string;
  brandRulesEnabled?: AppConfigPublic['brandRulesEnabled'];
  brandRules?: AppConfigPublic['brandRules'];
  customSkills?: AppConfigPublic['customSkills'];
  enablePythonSandbox?: boolean;
  pythonPath?: string;
  mcpServers?: AppConfigPublic['mcpServers'];
  chatHistoryDir?: string;
  providers?: Array<{
    id: string;
    name: string;
    kind: ProviderKind;
    apiKey?: string;
    baseUrl?: string;
    defaultModel: string;
    customHeaders?: Record<string, string>;
  }>;
}

async function jsonOrThrow<T>(res: Response): Promise<T> {
  const data = (await res.json().catch(() => ({}))) as T & { error?: string };
  if (!res.ok) {
    throw new Error(data.error || `请求失败 (${res.status})`);
  }
  return data;
}

export async function fetchConfig(): Promise<AppConfigPublic> {
  const res = await fetch('/api/config');
  return jsonOrThrow<AppConfigPublic>(res);
}

export async function saveConfig(patch: SaveConfigPayload): Promise<AppConfigPublic> {
  const init: RequestInit = {
    method: 'PUT',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(patch),
  };

  let res: Response;
  try {
    res = await fetch('/api/config', init);
  } catch (err) {
    // PUT /api/config is idempotent; retry once on transient dropped socket / restart errors
    if (err instanceof TypeError) {
      await new Promise((resolve) => setTimeout(resolve, 250));
      try {
        res = await fetch('/api/config', init);
      } catch (retryErr) {
        const detail = retryErr instanceof Error ? retryErr.message : String(retryErr);
        throw new Error(`无法连接本地服务（${detail}），请确认 Gemini Office 后台服务正在运行后重试`);
      }
    } else {
      throw err;
    }
  }
  return jsonOrThrow<AppConfigPublic>(res);
}

export async function fetchProviderApiKey(providerId: string): Promise<string> {
  const res = await fetch(`/api/config/key?providerId=${encodeURIComponent(providerId)}`, {
    cache: 'no-store',
  });
  const data = await jsonOrThrow<{ ok: boolean; apiKey: string }>(res);
  return data.apiKey || '';
}

export async function pickLocalFolder(
  initialDir?: string,
): Promise<{ canceled: boolean; path: string | null }> {
  const res = await fetch('/api/system/pick-folder', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ initialDir }),
  });
  const data = await jsonOrThrow<{ ok: boolean; canceled: boolean; path: string | null }>(res);
  return { canceled: Boolean(data.canceled), path: data.path || null };
}

const MODELS_CACHE_KEY = 'gemini-office:models-cache:v1';

export function loadCachedModels(): Record<string, ModelInfo[]> {
  try {
    const raw = localStorage.getItem(MODELS_CACHE_KEY);
    if (!raw) return {};
    return JSON.parse(raw) as Record<string, ModelInfo[]>;
  } catch {
    return {};
  }
}

export function saveCachedModels(providerId: string, models: ModelInfo[]): void {
  try {
    const map = loadCachedModels();
    map[providerId] = models;
    localStorage.setItem(MODELS_CACHE_KEY, JSON.stringify(map));
  } catch {
    // ignore storage quota errors
  }
}

export async function fetchModels(providerId: string): Promise<ModelInfo[]> {
  const res = await fetch(`/api/models?providerId=${encodeURIComponent(providerId)}`);
  const data = await jsonOrThrow<{ ok: boolean; models: ModelInfo[] }>(res);
  return data.models || [];
}

export async function listConversations(params?: {
  host?: OfficeHostType;
  q?: string;
}): Promise<{ dir: string; conversations: ConversationSummary[] }> {
  const qs = new URLSearchParams();
  if (params?.host) qs.set('host', params.host);
  if (params?.q) qs.set('q', params.q);
  const query = qs.toString();
  const res = await fetch(`/api/conversations${query ? `?${query}` : ''}`);
  const data = await jsonOrThrow<{
    ok: boolean;
    dir: string;
    conversations: ConversationSummary[];
  }>(res);
  return { dir: data.dir || '', conversations: data.conversations || [] };
}

export async function getConversation(id: string): Promise<ConversationRecord> {
  const res = await fetch(`/api/conversations/${encodeURIComponent(id)}`);
  const data = await jsonOrThrow<{ ok: boolean; conversation: ConversationRecord }>(res);
  return data.conversation;
}

export async function saveConversation(
  id: string,
  payload: {
    host: OfficeHostType;
    model?: string;
    title?: string;
    messages: UIMessage[];
    baseVersion?: number;
    patchMessageId?: string;
    replaceHistory?: boolean;
  },
): Promise<ConversationRecord> {
  const res = await fetch(`/api/conversations/${encodeURIComponent(id)}`, {
    method: 'PUT',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  const data = await jsonOrThrow<{ ok: boolean; conversation: ConversationRecord }>(res);
  return data.conversation;
}

export async function deleteConversation(id: string): Promise<void> {
  const res = await fetch(`/api/conversations/${encodeURIComponent(id)}`, {
    method: 'DELETE',
  });
  await jsonOrThrow<{ ok: boolean }>(res);
}

export interface BatchDeleteConversationsResult {
  deletedIds: string[];
  missingIds: string[];
  invalidIds: string[];
  failedIds: string[];
}

export async function deleteConversations(ids: string[]): Promise<BatchDeleteConversationsResult> {
  const res = await fetch('/api/conversations/batch-delete', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ ids }),
  });
  const data = await jsonOrThrow<{ ok: boolean } & BatchDeleteConversationsResult>(res);
  return {
    deletedIds: data.deletedIds || [],
    missingIds: data.missingIds || [],
    invalidIds: data.invalidIds || [],
    failedIds: data.failedIds || [],
  };
}

export async function streamChatTurn(
  req: ChatStreamRequest,
  onEvent: (event: StreamEvent) => void,
  signal: AbortSignal,
): Promise<void> {
  const res = await fetch('/api/chat/stream', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(req),
    signal,
  });

  if (!res.ok || !res.body) {
    const errText = await res.text().catch(() => '');
    throw new Error(errText || `流式请求失败 (${res.status})`);
  }

  const reader = res.body.getReader();
  const decoder = new TextDecoder('utf-8');
  let buffer = '';

  const dispatchBlock = (block: string) => {
    const lines = block.split(/\r?\n/);
    for (const line of lines) {
      if (line.startsWith('data:')) {
        const raw = line.slice(5).trim();
        if (!raw) continue;
        try {
          const ev = JSON.parse(raw) as StreamEvent;
          onEvent(ev);
        } catch {
          // ignore partial/non-JSON comment lines
        }
      }
    }
  };

  while (true) {
    const { value, done } = await reader.read();
    if (done) break;
    buffer += decoder.decode(value, { stream: true });
    const parts = buffer.split(/\r?\n\r?\n/);
    buffer = parts.pop() || '';
    for (const part of parts) {
      dispatchBlock(part);
    }
  }
  if (buffer.trim()) {
    dispatchBlock(buffer);
  }
}

export async function generateImageApi(input: {
  prompt: string;
  providerId?: string;
  model?: string;
  aspectRatio?: string;
  background?: 'transparent' | 'opaque';
}): Promise<{ model: string; image: GeneratedImageItem }> {
  const res = await fetch('/api/images/generate', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(input),
  });
  return jsonOrThrow<{ model: string; image: GeneratedImageItem }>(res);
}

export async function runWebSearchTool(
  query: string,
  providerId?: string,
): Promise<{ answer: string; sources: GroundingSource[]; backend?: string }> {
  const res = await fetch('/api/tools/web-search', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ query, providerId }),
  });
  return jsonOrThrow<{ answer: string; sources: GroundingSource[]; backend?: string }>(res);
}

export async function runWebFetchTool(url: string): Promise<{
  url: string;
  finalUrl: string;
  title: string;
  contentType: string;
  content: string;
  truncated: boolean;
}> {
  const res = await fetch('/api/tools/web-fetch', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ url }),
  });
  return jsonOrThrow<{
    url: string;
    finalUrl: string;
    title: string;
    contentType: string;
    content: string;
    truncated: boolean;
  }>(res);
}

export async function fetchMcpToolsApi(options?: {
  forceRefresh?: boolean;
  timeoutMs?: number;
  signal?: AbortSignal;
}): Promise<{
  tools: import('@gemini-office/shared').McpToolInfo[];
  errors: Array<{ serverId: string; serverName: string; error: string }>;
}> {
  const url = options?.forceRefresh ? '/api/mcp/tools?refresh=1' : '/api/mcp/tools';
  const controller = new AbortController();
  let timer: ReturnType<typeof setTimeout> | undefined;
  const onParentAbort = () => controller.abort();

  if (options?.signal) {
    if (options.signal.aborted) {
      controller.abort();
    } else {
      options.signal.addEventListener('abort', onParentAbort, { once: true });
    }
  }
  if (typeof options?.timeoutMs === 'number' && options.timeoutMs > 0) {
    timer = setTimeout(() => controller.abort(), options.timeoutMs);
  }

  try {
    const res = await fetch(url, { signal: controller.signal });
    return await jsonOrThrow(res);
  } finally {
    if (timer !== undefined) clearTimeout(timer);
    options?.signal?.removeEventListener('abort', onParentAbort);
  }
}

export async function callMcpToolApi(payload: {
  qualifiedName: string;
  args: Record<string, unknown>;
}): Promise<{
  ok: boolean;
  summary?: string;
  output?: unknown;
  images?: import('@gemini-office/shared').ToolResultImage[];
  error?: string;
}> {
  const res = await fetch('/api/mcp/call', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  return (await res.json().catch(() => ({ ok: false, error: `MCP 调用失败 (${res.status})` }))) as {
    ok: boolean;
    summary?: string;
    output?: unknown;
    images?: import('@gemini-office/shared').ToolResultImage[];
    error?: string;
  };
}

export async function fetchPythonStatusApi(pythonPath?: string): Promise<{
  ok: boolean;
  executable: string;
  version?: string;
  packages: Record<string, boolean>;
  error?: string;
}> {
  const trimmed = pythonPath?.trim();
  const res = trimmed
    ? await fetch('/api/tools/python/status', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ pythonPath: trimmed }),
      })
    : await fetch('/api/tools/python/status');
  return (await res.json().catch(() => ({
    ok: false,
    executable: 'python',
    packages: {},
    error: `HTTP ${res.status}`,
  }))) as {
    ok: boolean;
    executable: string;
    version?: string;
    packages: Record<string, boolean>;
    error?: string;
  };
}

export async function runPythonExecTool(payload: {
  code: string;
  timeoutSec?: number;
  inputs?: Array<{ name: string; content: string; base64?: boolean }>;
}): Promise<{
  ok: boolean;
  stdout: string;
  stderr: string;
  exitCode: number | null;
  timedOut: boolean;
  elapsedMs: number;
  images: import('@gemini-office/shared').ToolResultImage[];
  outputFiles: Array<{ name: string; sizeBytes: number }>;
  error?: string;
}> {
  const res = await fetch('/api/tools/python/exec', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  return (await res.json().catch(() => ({
    ok: false,
    stdout: '',
    stderr: '',
    exitCode: null,
    timedOut: false,
    elapsedMs: 0,
    images: [],
    outputFiles: [],
    error: `HTTP ${res.status}`,
  }))) as {
    ok: boolean;
    stdout: string;
    stderr: string;
    exitCode: number | null;
    timedOut: boolean;
    elapsedMs: number;
    images: import('@gemini-office/shared').ToolResultImage[];
    outputFiles: Array<{ name: string; sizeBytes: number }>;
    error?: string;
  };
}

export async function listWorkspaceArtifacts(): Promise<WorkspaceArtifact[]> {
  const res = await fetch('/api/workspace');
  const data = await jsonOrThrow<{ ok: boolean; artifacts: WorkspaceArtifact[] }>(res);
  return data.artifacts || [];
}

export async function getWorkspaceArtifact(idOrTitle: string): Promise<WorkspaceArtifact> {
  const res = await fetch(`/api/workspace/${encodeURIComponent(idOrTitle)}`);
  const data = await jsonOrThrow<{ ok: boolean; artifact: WorkspaceArtifact }>(res);
  return data.artifact;
}

export async function pushWorkspaceArtifact(input: {
  id?: string;
  title: string;
  sourceHost: OfficeHostType;
  kind: WorkspaceArtifact['kind'];
  content: string;
  structuredData?: unknown;
}): Promise<WorkspaceArtifact> {
  const res = await fetch('/api/workspace', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(input),
  });
  const data = await jsonOrThrow<{ ok: boolean; artifact: WorkspaceArtifact }>(res);
  return data.artifact;
}

export async function deleteWorkspaceArtifact(id: string): Promise<void> {
  const res = await fetch(`/api/workspace/${encodeURIComponent(id)}`, { method: 'DELETE' });
  await jsonOrThrow<{ ok: boolean }>(res);
}

export async function parsePptThemeApi(base64Pptx: string): Promise<PptThemeInfo> {
  const res = await fetch('/api/ppt/parse-theme', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ base64Pptx }),
  });
  const data = await jsonOrThrow<{ ok: boolean; theme: PptThemeInfo }>(res);
  return data.theme;
}

export async function buildPptSlidesApi(
  req: PptBuildRequest,
): Promise<{ slideCount: number; base64: string }> {
  const res = await fetch('/api/ppt/build-slides', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(req),
  });
  return jsonOrThrow<{ slideCount: number; base64: string }>(res);
}

export interface ExtractedPptShapeImage {
  mimeType: string;
  dataBase64: string;
  fileName: string;
  crop?: {
    left: number;
    top: number;
    right: number;
    bottom: number;
  };
}

export async function extractPptShapeImageApi(payload: {
  base64Pptx: string;
  slideIndex: number;
  shapeId?: string;
  shapeName?: string;
}): Promise<ExtractedPptShapeImage | null> {
  const res = await fetch('/api/ppt/extract-shape-image', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  const data = await jsonOrThrow<{ ok: boolean; image: ExtractedPptShapeImage | null }>(res);
  return data.image || null;
}

export interface PptComCropState {
  shapeLeft: number;
  shapeTop: number;
  shapeWidth: number;
  shapeHeight: number;
  pictureWidth: number;
  pictureHeight: number;
  pictureOffsetX: number;
  pictureOffsetY: number;
  lockAspectRatio: number;
}

export interface PptCropComApiResponse {
  ok: boolean;
  unsupported?: boolean;
  method?: 'com-lossless';
  shapeId?: string;
  shapeName?: string;
  previousCrop?: PptComCropState;
  nextCrop?: PptComCropState;
  appliedCrop?: PptComCropState;
  error?: string;
}

export async function cropPptImageComApi(payload: {
  slideIndex: number;
  shapeId?: string;
  shapeName?: string;
  fileName?: string;
  crop?: { left: number; top: number; right: number; bottom: number };
  restoreCrop?: PptComCropState;
  dryRun?: boolean;
}): Promise<PptCropComApiResponse> {
  const res = await fetch('/api/ppt/crop-image-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  const data = (await res.json().catch(() => ({}))) as PptCropComApiResponse;
  if (!data || typeof data.ok !== 'boolean') {
    return {
      ok: false,
      unsupported: res.status === 501,
      error: `裁剪接口异常 (HTTP ${res.status})`,
    };
  }
  return data;
}

export interface PptRenderSlideComApiResponse {
  ok: boolean;
  unsupported?: boolean;
  slideIndex?: number;
  slideCount?: number;
  mimeType?: string;
  dataBase64?: string;
  widthPx?: number;
  heightPx?: number;
  error?: string;
}

export async function renderPptSlideComApi(payload: {
  slideIndex?: number;
  fileName?: string;
  widthPx?: number;
}): Promise<PptRenderSlideComApiResponse> {
  const res = await fetch('/api/ppt/render-slide-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  const data = (await res.json().catch(() => ({}))) as PptRenderSlideComApiResponse;
  if (!data || typeof data.ok !== 'boolean') {
    return {
      ok: false,
      unsupported: res.status === 501,
      error: `渲染幻灯片接口异常 (HTTP ${res.status})`,
    };
  }
  return data;
}

export interface PptNotesComApiResponse {
  ok: boolean;
  unsupported?: boolean;
  slideIndex?: number;
  slideCount?: number;
  notes?: string;
  previousNotes?: string;
  hasNotes?: boolean;
  error?: string;
}

export async function readPptNotesComApi(payload: {
  slideIndex?: number;
  fileName?: string;
}): Promise<PptNotesComApiResponse> {
  const res = await fetch('/api/ppt/read-notes-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  const data = (await res.json().catch(() => ({}))) as PptNotesComApiResponse;
  if (!data || typeof data.ok !== 'boolean') {
    return {
      ok: false,
      unsupported: res.status === 501,
      error: `读取演讲备注接口异常 (HTTP ${res.status})`,
    };
  }
  return data;
}

export async function setPptNotesComApi(payload: {
  slideIndex?: number;
  fileName?: string;
  notes: string;
  mode?: 'replace' | 'append';
}): Promise<PptNotesComApiResponse> {
  const res = await fetch('/api/ppt/set-notes-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  const data = (await res.json().catch(() => ({}))) as PptNotesComApiResponse;
  if (!data || typeof data.ok !== 'boolean') {
    return {
      ok: false,
      unsupported: res.status === 501,
      error: `写入演讲备注接口异常 (HTTP ${res.status})`,
    };
  }
  return data;
}

export interface PptZOrderComApiResponse {
  ok: boolean;
  unsupported?: boolean;
  method?: 'com';
  slideIndex?: number;
  shapeId?: string;
  shapeName?: string;
  previousZOrderPosition?: number;
  currentZOrderPosition?: number;
  zOrder?: string;
  error?: string;
}

export async function setPptShapeZOrderComApi(payload: {
  slideIndex?: number;
  fileName?: string;
  shapeId?: string;
  shapeName?: string;
  zOrder?: 'BringToFront' | 'BringForward' | 'SendBackward' | 'SendToBack';
  restoreZOrderPosition?: number;
}): Promise<PptZOrderComApiResponse> {
  const res = await fetch('/api/ppt/zorder-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  const data = (await res.json().catch(() => ({}))) as PptZOrderComApiResponse;
  if (!data || typeof data.ok !== 'boolean') {
    return {
      ok: false,
      unsupported: res.status === 501,
      error: `调整图层顺序接口异常 (HTTP ${res.status})`,
    };
  }
  return data;
}

export interface OfficeVisualSelectionInfo {
  host: 'word' | 'excel';
  shapeKind: 'inline' | 'floating' | 'chart' | 'shape';
  shapeId: string;
  shapeName: string;
  shapeType: string;
  typeLabel: string;
  widthPt: number;
  heightPt: number;
  leftPt?: number;
  topPt?: number;
  altText?: string;
  sheetName?: string;
  pageNumber?: number;
  inlineIndex?: number;
  fileName?: string;
  count: number;
}

export async function inspectOfficeVisualSelectionApi(payload: {
  host: 'word' | 'excel';
  fileName?: string;
}): Promise<OfficeVisualSelectionInfo | null> {
  try {
    const res = await fetch('/api/office/visual-selection', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });
    if (!res.ok) return null;
    const data = (await res.json()) as { ok?: boolean; visual?: OfficeVisualSelectionInfo | null };
    return data.ok && data.visual ? data.visual : null;
  } catch {
    return null;
  }
}

export async function extractOfficeVisualImageApi(payload: {
  host: 'word' | 'excel';
  base64File: string;
  sheetName?: string;
  shapeId?: string;
  shapeName?: string;
  inlineIndex?: number;
}): Promise<ExtractedPptShapeImage | null> {
  const res = await fetch('/api/office/extract-visual-image', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  const data = await jsonOrThrow<{ ok: boolean; image: ExtractedPptShapeImage | null }>(res);
  return data.image || null;
}

export async function exportWordVisualComApi(payload: {
  fileName?: string;
  shapeId?: string;
  shapeName?: string;
  inlineIndex?: number;
}): Promise<{ ok: boolean; mimeType?: string; dataBase64?: string; error?: string }> {
  try {
    const res = await fetch('/api/office/export-visual-com', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });
    const data = (await res.json().catch(() => ({}))) as {
      ok?: boolean;
      mimeType?: string;
      dataBase64?: string;
      error?: string;
    };
    return {
      ok: Boolean(data.ok),
      mimeType: data.mimeType,
      dataBase64: data.dataBase64,
      error: data.error,
    };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export async function cropOfficeImageComApi(payload: {
  host: 'word' | 'excel';
  fileName?: string;
  sheetName?: string;
  shapeId?: string;
  shapeName?: string;
  inlineIndex?: number;
  crop?: { left: number; top: number; right: number; bottom: number };
  restoreCrop?: PptComCropState;
  dryRun?: boolean;
}): Promise<PptCropComApiResponse & { isInline?: boolean }> {
  const res = await fetch('/api/office/crop-image-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  const data = (await res.json().catch(() => ({}))) as PptCropComApiResponse & {
    isInline?: boolean;
  };
  if (!data || typeof data.ok !== 'boolean') {
    return {
      ok: false,
      unsupported: res.status === 501,
      error: `裁剪接口异常 (HTTP ${res.status})`,
    };
  }
  return data;
}

export type WordTableAutoFitMode =
  | 'fit_single_line'
  | 'content'
  | 'window'
  | 'fixed'
  | 'distribute';

export interface WordWrappedCellInfo {
  row: number;
  col: number;
  lines: number;
  cellWidthPt: number;
  textPreview: string;
}

export interface WordTableLayoutInfo {
  index: number;
  rowCount: number;
  columnCount: number;
  isUniform: boolean;
  mergedRows: number[];
  tableWidthPt: number;
  pageUsableWidthPt: number;
  columnWidthsPt: number[];
  paddingPt: {
    top: number;
    bottom: number;
    left: number;
    right: number;
  };
  cellSpacingPt: number;
  alignment: 'Left' | 'Centered' | 'Right';
  allowAutoFit: boolean;
  ommlCount: number;
  hasCellParagraphIndents: boolean;
  wrappedCellCount: number;
  wrappedCells: WordWrappedCellInfo[];
}

export interface WordTableLayoutSnapshot {
  tableIndex: number;
  isUniform: boolean;
  allowAutoFit: boolean;
  preferredWidth: number;
  preferredWidthType: number;
  alignment: number;
  topPadding: number;
  bottomPadding: number;
  leftPadding: number;
  rightPadding: number;
  cellSpacingPt: number;
  columnWidthsPt: number[];
  cells: Array<{
    rowIndex: number;
    columnIndex: number;
    widthPt: number;
    preferredWidth: number;
    preferredWidthType: number;
    leftPadding?: number;
    rightPadding?: number;
    topPadding?: number;
    bottomPadding?: number;
    verticalAlignment?: number;
    horizontalAlignment?: number;
    fontSizePt?: number;
    firstLineIndent?: number;
    leftIndent?: number;
    rightIndent?: number;
  }>;
  capturedIndents?: boolean;
  capturedFontSize?: boolean;
  capturedHorizontalAlignment?: boolean;
  capturedVerticalAlignment?: boolean;
  headerRowRepeat?: boolean | null;
  allowBreakAcrossPages?: boolean | null;
  rowHeights?: Array<{ rowIndex: number; height: number; heightRule: number }>;
}

export interface WordTableInspectComApiResponse {
  ok: boolean;
  unsupported?: boolean;
  totalTables?: number;
  selectedTableIndex?: number | null;
  tables?: WordTableLayoutInfo[];
  error?: string;
}

export interface WordTableFormatComApiRequest {
  fileName?: string;
  tableIndex?: number;
  autoFit?: WordTableAutoFitMode;
  fillPageWidth?: boolean;
  columnWidthsPt?: number[];
  columnWidthPercents?: number[];
  columns?: Array<{
    index: number;
    widthPt?: number;
    widthPercent?: number;
    horizontalAlignment?: 'Left' | 'Centered' | 'Right' | 'Justified';
  }>;
  tableWidthPt?: number;
  tableWidthPercent?: number;
  cellPadding?: { top?: number; bottom?: number; left?: number; right?: number };
  cellSpacingPt?: number;
  alignment?: 'Left' | 'Centered' | 'Right';
  horizontalAlignment?: 'Left' | 'Centered' | 'Right' | 'Justified';
  verticalAlignment?: 'Top' | 'Center' | 'Bottom';
  rowHeightPt?: number;
  rowHeightRule?: 'Auto' | 'AtLeast' | 'Exactly';
  fontSizePt?: number;
  clearCellIndents?: boolean;
  headerRowRepeat?: boolean;
  allowBreakAcrossPages?: boolean;
  restoreLayout?: WordTableLayoutSnapshot;
}

export interface WordTableFormatComApiResponse {
  ok: boolean;
  unsupported?: boolean;
  method?: 'com';
  tableIndex?: number;
  restored?: boolean;
  before?: WordTableLayoutInfo;
  after?: WordTableLayoutInfo;
  previousLayout?: WordTableLayoutSnapshot;
  appliedActions?: string[];
  warnings?: string[];
  validationError?: boolean;
  error?: string;
}

export async function inspectWordTablesComApi(payload: {
  fileName?: string;
  tableIndex?: number;
  maxTables?: number;
}): Promise<WordTableInspectComApiResponse> {
  try {
    const res = await fetch('/api/word/inspect-tables-com', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });
    const data = (await res.json().catch(() => ({}))) as WordTableInspectComApiResponse;
    if (!data || typeof data.ok !== 'boolean') {
      return {
        ok: false,
        unsupported: res.status === 501,
        error: `读取表格布局接口异常 (HTTP ${res.status})`,
      };
    }
    return data;
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export async function formatWordTableComApi(
  payload: WordTableFormatComApiRequest,
): Promise<WordTableFormatComApiResponse> {
  try {
    const res = await fetch('/api/word/format-table-com', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });
    const data = (await res.json().catch(() => ({}))) as WordTableFormatComApiResponse;
    if (!data || typeof data.ok !== 'boolean') {
      return {
        ok: false,
        unsupported: res.status === 501,
        validationError: res.status === 400,
        error: `调整表格布局接口异常 (HTTP ${res.status})`,
      };
    }
    if (!data.ok && res.status === 400) {
      return { ...data, validationError: true };
    }
    return data;
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export async function reportSelectionState(payload: {
  host: OfficeHostType;
  hasSelection: boolean;
  kind?: SelectionKind;
  boundsPt?: SelectionBoundsPt;
  source?: string;
  label?: string;
  text?: string;
  clientId?: string;
  docId?: string;
  gestureId?: number;
  reason?: SelectionSyncReason;
}): Promise<boolean> {
  try {
    const res = await fetch('/api/selection', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });
    return res.ok;
  } catch {
    // Hub may be restarting or unreachable during shutdown; ignore silently
    return false;
  }
}

export async function requestTaskpaneFocus(host: OfficeHostType): Promise<boolean> {
  if (host === 'browser') return false;
  try {
    const res = await fetch('/api/bubble/focus-taskpane', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ host }),
    });
    return res.ok;
  } catch {
    return false;
  }
}

export function subscribeBubbleActions(
  onAction: (event: BubbleActionEvent) => void,
  options?: {
    host?: OfficeHostType;
    clientId?: string;
    docId?: string;
    onSelectionProbe?: (event: SelectionProbeEvent) => void;
    onPdfContextChanged?: (event: PdfContextChangedEvent) => void;
  },
): () => void {
  if (typeof EventSource === 'undefined') {
    return () => {};
  }

  const params = new URLSearchParams();
  if (options?.host && options.host !== 'browser') {
    params.set('host', options.host);
  }
  if (options?.clientId) {
    params.set('clientId', options.clientId);
  }
  if (options?.docId) {
    params.set('docId', options.docId);
  }
  const qs = params.toString();
  const url = qs ? `/api/bubble/events?${qs}` : '/api/bubble/events';

  let es: EventSource | null = null;
  try {
    es = new EventSource(url);
    es.addEventListener('action', (raw) => {
      try {
        const msg = raw as MessageEvent<string>;
        const parsed = JSON.parse(msg.data) as BubbleActionEvent;
        onAction(parsed);
      } catch {
        // ignore malformed event payloads
      }
    });
    if (options?.onSelectionProbe) {
      const onProbe = options.onSelectionProbe;
      es.addEventListener('selection_probe', (raw) => {
        try {
          const msg = raw as MessageEvent<string>;
          const parsed = JSON.parse(msg.data) as SelectionProbeEvent;
          onProbe(parsed);
        } catch {
          // ignore malformed probe payloads
        }
      });
    }
    if (options?.onPdfContextChanged) {
      const onPdfChanged = options.onPdfContextChanged;
      es.addEventListener('pdf_context_changed', (raw) => {
        try {
          const msg = raw as MessageEvent<string>;
          const parsed = JSON.parse(msg.data) as PdfContextChangedEvent;
          onPdfChanged(parsed);
        } catch {
          // ignore malformed context hint payloads
        }
      });
    }
  } catch {
    return () => {};
  }

  return () => {
    try {
      es?.close();
    } catch {
      // ignore close errors
    }
  };
}

// ============================================================================
// Adobe Acrobat PDF Companion API Client
// ============================================================================

export interface PdfActiveDocResponse {
  ok: boolean;
  unsupported?: boolean;
  acrobatRunning: boolean;
  hasActiveDoc: boolean;
  pinned?: boolean;
  needsPassword?: boolean;
  reopening?: boolean;
  docVersion?: string;
  title?: string;
  fileName?: string;
  filePath?: string;
  pageCount?: number;
  currentPage?: number;
  dirty?: boolean;
  openDocCount?: number;
  openFileNames?: string[];
  openFilePaths?: string[];
  error?: string;
}

export interface PdfSnapshotSummary {
  snapshotId: string;
  description: string;
  createdAt: number;
  sizeBytes: number;
}

export interface PdfStatusResponse {
  ok: boolean;
  pymupdfVersion?: string;
  pythonVersion?: string;
  hasPillow?: boolean;
  availableFonts?: string[];
  error?: string;
}

export interface PdfAnnotationInput {
  kind: 'highlight' | 'underline' | 'squiggly' | 'strikeout' | 'note' | 'replace' | 'freetext';
  page: number;
  searchText?: string;
  comment?: string;
  replacementText?: string;
  color?: string;
  author?: string;
  subject?: string;
  occurrence?: number;
  rect?: [number, number, number, number];
  anchorRect?: [number, number, number, number];
  fontSize?: number;
}

export interface PdfBodyTextEditInput {
  page: number;
  operation?: 'replace' | 'delete' | 'insert';
  searchText?: string;
  newText?: string;
  occurrence?: number;
  allOccurrences?: boolean;
  rect?: [number, number, number, number];
  anchorRect?: [number, number, number, number];
  position?: 'above' | 'below' | 'right';
  mode?: 'auto' | 'inline' | 'block';
  fontSize?: number;
  color?: string;
  fontFamily?: string;
  align?: 'left' | 'center' | 'right' | 'justify';
  allowShrinkToFit?: boolean;
}

export async function fetchCurrentSelection(): Promise<SelectionStateSnapshot | null> {
  try {
    const res = await fetch('/api/selection');
    if (!res.ok) return null;
    const data = (await res.json()) as { ok?: boolean; selection?: SelectionStateSnapshot | null };
    return data.selection || null;
  } catch {
    return null;
  }
}

export async function getPdfStatusApi(): Promise<PdfStatusResponse> {
  const res = await fetch('/api/pdf/status');
  return (await res.json()) as PdfStatusResponse;
}

export async function getPdfActiveDocApi(): Promise<PdfActiveDocResponse> {
  const res = await fetch('/api/pdf/active');
  return (await res.json()) as PdfActiveDocResponse;
}

export async function navigatePdfPageApi(payload: {
  filePath?: string;
  page: number;
  searchText?: string;
}): Promise<{ ok: boolean; page?: number; foundSearch?: boolean; error?: string }> {
  const res = await fetch('/api/pdf/navigate', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  return (await res.json()) as { ok: boolean; page?: number; foundSearch?: boolean; error?: string };
}

async function postPdfJson(
  url: string,
  payload: Record<string, unknown>,
): Promise<Record<string, unknown>> {
  const res = await fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  return (await res.json()) as Record<string, unknown>;
}

export const getPdfOutlineApi = (filePath?: string) =>
  postPdfJson('/api/pdf/outline', { filePath });

export const readPdfPagesApi = (payload: {
  filePath?: string;
  startPage?: number;
  endPage?: number;
  includeBlocks?: boolean;
}) => postPdfJson('/api/pdf/read-pages', payload);

export const searchPdfTextApi = (payload: {
  filePath?: string;
  query: string;
  startPage?: number;
  endPage?: number;
  maxMatches?: number;
}) => postPdfJson('/api/pdf/search', payload);

export const readPdfAnnotationsApi = (payload: {
  filePath?: string;
  startPage?: number;
  endPage?: number;
  author?: string;
  offset?: number;
  limit?: number;
}) => postPdfJson('/api/pdf/annotations/read', payload);

export const addPdfAnnotationsApi = (payload: {
  filePath?: string;
  annotations: PdfAnnotationInput[];
  expectedDocVersion?: string;
}): Promise<
  Record<string, unknown> & {
    ok?: boolean;
    live?: boolean;
    reloaded?: boolean;
    saved?: boolean;
    addedCount?: number;
    snapshotId?: string;
    filePath?: string;
    docVersion?: string;
    warning?: string;
    error?: string;
  }
> => postPdfJson('/api/pdf/annotations/add', payload);

export const deletePdfAnnotationsApi = (payload: {
  filePath?: string;
  annotIds?: string[];
  page?: number;
  author?: string;
  scope?: 'ids' | 'author' | 'page';
  deleteAllOnPage?: boolean;
  expectedDocVersion?: string;
}) => postPdfJson('/api/pdf/annotations/delete', payload);

export const editPdfBodyTextApi = (payload: {
  filePath?: string;
  edits: PdfBodyTextEditInput[];
  expectedDocVersion?: string;
}) => postPdfJson('/api/pdf/edit-body-text', payload);

export const renderPdfPageApi = (payload: {
  filePath?: string;
  page?: number;
  dpi?: number;
  rect?: [number, number, number, number];
  cropNormalized?: { x: number; y: number; w: number; h: number };
}) => postPdfJson('/api/pdf/render-page', payload);

export const extractPdfTablesApi = (payload: {
  filePath?: string;
  startPage?: number;
  endPage?: number;
}) => postPdfJson('/api/pdf/extract-tables', payload);

export const insertPdfImageApi = (payload: {
  filePath?: string;
  page?: number;
  newPage?: boolean;
  imageBase64: string;
  mimeType?: string;
  rect?: [number, number, number, number];
  expectedDocVersion?: string;
}) => postPdfJson('/api/pdf/insert-image', payload);

export type PdfManagePagesAction =
  | 'rotate'
  | 'delete_pages'
  | 'extract_pages'
  | 'save_copy'
  | 'insert_blank'
  | 'reorder'
  | 'merge'
  | 'split'
  | 'crop'
  | 'set_page_labels';

export const managePdfPagesApi = (payload: {
  filePath?: string;
  action: PdfManagePagesAction;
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
}) => postPdfJson('/api/pdf/manage-pages', payload);

export const runPdfOpApi = (
  op: string,
  args: Record<string, unknown>,
  opts?: { providerId?: string; model?: string; expectedDocVersion?: string },
): Promise<Record<string, unknown>> =>
  postPdfJson('/api/pdf/op', {
    op,
    args,
    providerId: opts?.providerId,
    model: opts?.model,
    expectedDocVersion: opts?.expectedDocVersion,
  });

export const unlockPdfApi = async (payload: {
  filePath?: string;
  password: string;
}): Promise<{ ok: boolean; valid?: boolean; encrypted?: boolean; error?: string }> => {
  const res = await fetch('/api/pdf/unlock', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  return (await res.json()) as { ok: boolean; valid?: boolean; encrypted?: boolean; error?: string };
};

export const pinPdfApi = async (
  filePath: string | null,
): Promise<{ ok: boolean; filePath?: string | null; error?: string }> => {
  const res = await fetch('/api/pdf/pin', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ filePath }),
  });
  return (await res.json()) as { ok: boolean; filePath?: string | null; error?: string };
};

export const pickPdfFileApi = async (): Promise<{
  ok: boolean;
  canceled?: boolean;
  path?: string | null;
  error?: string;
}> => {
  const res = await fetch('/api/system/pick-pdf-file', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: '{}',
  });
  return (await res.json()) as {
    ok: boolean;
    canceled?: boolean;
    path?: string | null;
    error?: string;
  };
};

export const listPdfSnapshotsApi = async (
  filePath?: string,
): Promise<{ ok: boolean; filePath?: string; snapshots?: PdfSnapshotSummary[]; error?: string }> => {
  const res = await fetch('/api/pdf/snapshots', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ filePath }),
  });
  return (await res.json()) as {
    ok: boolean;
    filePath?: string;
    snapshots?: PdfSnapshotSummary[];
    error?: string;
  };
};

export async function undoPdfAnnotationsApi(payload: {
  snapshotId: string;
  annotIds: string[];
  filePath?: string;
}): Promise<{
  ok: boolean;
  live?: boolean;
  reloaded?: boolean;
  removedCount?: number;
  saved?: boolean;
  backupSnapshotId?: string;
  error?: string;
}> {
  const res = await fetch('/api/pdf/annotations/undo', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  return (await res.json()) as {
    ok: boolean;
    live?: boolean;
    reloaded?: boolean;
    removedCount?: number;
    saved?: boolean;
    backupSnapshotId?: string;
    error?: string;
  };
}

export async function restorePdfSnapshotApi(
  snapshotId: string,
  backupCurrent = false,
  expectedFilePath?: string,
): Promise<{
  ok: boolean;
  backupSnapshotId?: string;
  filePath?: string;
  description?: string;
  reloaded?: boolean;
  reopenedPage?: number;
  error?: string;
}> {
  const res = await fetch('/api/pdf/restore-snapshot', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ snapshotId, backupCurrent, expectedFilePath }),
  });
  return (await res.json()) as {
    ok: boolean;
    backupSnapshotId?: string;
    filePath?: string;
    description?: string;
    reloaded?: boolean;
    reopenedPage?: number;
    error?: string;
  };
}
