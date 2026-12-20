import type {
  AppConfigPublic,
  BubbleActionEvent,
  ChatStreamRequest,
  GroundingSource,
  ModelInfo,
  OfficeHostType,
  PptBuildRequest,
  PptThemeInfo,
  ProviderKind,
  SelectionProbeEvent,
  SelectionSyncReason,
  StreamEvent,
  WorkspaceArtifact,
} from '@gemini-office/shared';

export interface SaveConfigPayload {
  activeProviderId?: string;
  activeModel?: string;
  proxyUrl?: string;
  thinkingLevel?: AppConfigPublic['thinkingLevel'];
  enableWebSearch?: boolean;
  customSystemPrompt?: string;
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
  const res = await fetch('/api/config', {
    method: 'PUT',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(patch),
  });
  return jsonOrThrow<AppConfigPublic>(res);
}

export async function fetchModels(providerId: string): Promise<ModelInfo[]> {
  const res = await fetch(`/api/models?providerId=${encodeURIComponent(providerId)}`);
  const data = await jsonOrThrow<{ ok: boolean; models: ModelInfo[] }>(res);
  return data.models || [];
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

export async function runWebSearchTool(
  query: string,
  providerId?: string,
): Promise<{ answer: string; sources: GroundingSource[] }> {
  const res = await fetch('/api/tools/web-search', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ query, providerId }),
  });
  return jsonOrThrow<{ answer: string; sources: GroundingSource[] }>(res);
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

export async function reportSelectionState(payload: {
  host: OfficeHostType;
  hasSelection: boolean;
  source?: string;
  label?: string;
  text?: string;
  clientId?: string;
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

export function subscribeBubbleActions(
  onAction: (event: BubbleActionEvent) => void,
  options?: {
    host?: OfficeHostType;
    clientId?: string;
    onSelectionProbe?: (event: SelectionProbeEvent) => void;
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
