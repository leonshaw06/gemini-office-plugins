export type OfficeHostType = 'word' | 'excel' | 'powerpoint' | 'pdf' | 'browser';

export type PermissionMode = 'ask' | 'review' | 'auto';

export type ProviderKind = 'gemini' | 'openai-compatible' | 'anthropic-compatible';

export type ThinkingLevel = 'off' | 'minimal' | 'low' | 'medium' | 'high' | 'xhigh';

export type WebSearchBackend = 'auto' | 'gemini' | 'tavily' | 'exa' | 'duckduckgo';

export type McpServerTransport = 'stdio' | 'http';

export interface McpServerConfig {
  id: string;
  name: string;
  transport: McpServerTransport;
  enabled: boolean;
  command?: string;
  args?: string[];
  url?: string;
  env?: Record<string, string>;
  headers?: Record<string, string>;
  timeoutSeconds?: number;
}

export interface McpToolInfo {
  serverId: string;
  serverName: string;
  name: string;
  qualifiedName: string;
  description: string;
  inputSchema: JsonSchemaObject;
}

export interface ProviderProfile {
  id: string;
  name: string;
  kind: ProviderKind;
  apiKey: string;
  baseUrl?: string;
  defaultModel: string;
  customHeaders?: Record<string, string>;
}

export interface ProviderProfilePublic extends Omit<ProviderProfile, 'apiKey'> {
  hasApiKey: boolean;
  apiKeyMasked: string;
}

export type BrandRuleCategory = 'common' | 'word' | 'excel' | 'powerpoint' | 'pdf';

export interface BrandRuleItem {
  id: string;
  category: BrandRuleCategory;
  text: string;
  enabled: boolean;
}

export interface AppConfig {
  activeProviderId: string;
  activeModel: string;
  providers: ProviderProfile[];
  proxyUrl?: string;
  thinkingLevel: ThinkingLevel;
  enableWebSearch: boolean;
  webSearchBackend?: WebSearchBackend;
  webSearchApiKey?: string;
  customSystemPrompt?: string;
  brandMemory?: string;
  brandRulesEnabled?: boolean;
  brandRules?: BrandRuleItem[];
  customSkills?: PromptSkill[];
  enablePythonSandbox?: boolean;
  pythonPath?: string;
  mcpServers?: McpServerConfig[];
  chatHistoryDir?: string;
  pdfReopenLingerMs?: number;
}

export interface AppConfigPublic extends Omit<AppConfig, 'providers' | 'webSearchApiKey'> {
  providers: ProviderProfilePublic[];
  hasWebSearchApiKey?: boolean;
  webSearchApiKeyMasked?: string;
}

export interface ModelInfo {
  id: string;
  displayName: string;
  description?: string;
  providerKind: ProviderKind;
}

export interface JsonSchemaProperty {
  type: 'string' | 'number' | 'integer' | 'boolean' | 'array' | 'object';
  description?: string;
  enum?: string[];
  items?: JsonSchemaProperty;
  properties?: Record<string, JsonSchemaProperty>;
  required?: string[];
  additionalProperties?: boolean;
}

export interface JsonSchemaObject {
  type: 'object';
  properties: Record<string, JsonSchemaProperty>;
  required?: string[];
  additionalProperties?: boolean;
}

export interface ToolDefinition {
  name: string;
  description: string;
  category: 'read' | 'write';
  host: OfficeHostType | 'common';
  parameters: JsonSchemaObject;
}

export interface AttachmentItem {
  id: string;
  name: string;
  mimeType: string;
  dataBase64: string;
  sizeBytes: number;
  /** Internal disk reference when offloaded to .media/ inside conversation storage */
  mediaRef?: string;
}

export interface ToolCallRequest {
  id: string;
  name: string;
  args: Record<string, unknown>;
  /** Gemini 2.5/3/4 thinking models may attach thoughtSignature to functionCall parts */
  thoughtSignature?: string;
}

export interface ToolResultImage {
  mimeType: string;
  dataBase64: string;
  label?: string;
  widthPx?: number;
  heightPx?: number;
  /** Internal disk reference when offloaded to .media/ inside conversation storage */
  mediaRef?: string;
}

export interface ToolCallResult {
  callId: string;
  name: string;
  ok: boolean;
  output?: unknown;
  error?: string;
  summary?: string;
  /** Optional rendered visual previews returned by tools (e.g. slide screenshots) for multimodal inspection */
  images?: ToolResultImage[];
  /** Optional internal LLM token usage consumed by compound tools (e.g. PDF translate/summarize) */
  usage?: {
    inputTokens?: number;
    outputTokens?: number;
    requestCount?: number;
    reportedRequestCount?: number;
    partial?: boolean;
  };
}

export interface GroundingSource {
  title: string;
  uri: string;
}

export interface ThinkingBlock {
  type: 'thinking' | 'redacted_thinking';
  thinking?: string;
  signature?: string;
  data?: string;
}

export interface WireMessage {
  role: 'user' | 'assistant' | 'tool';
  text?: string;
  thinking?: string;
  /** Signed/redacted reasoning blocks required for multi-turn tool calls (e.g. Anthropic Extended Thinking) */
  thinkingBlocks?: ThinkingBlock[];
  attachments?: AttachmentItem[];
  toolCalls?: ToolCallRequest[];
  toolResults?: ToolCallResult[];
}

export interface ChatStreamRequest {
  providerId?: string;
  model?: string;
  host: OfficeHostType;
  systemPrompt: string;
  messages: WireMessage[];
  tools: ToolDefinition[];
  thinkingLevel?: ThinkingLevel;
  enableWebSearch?: boolean;
  temperature?: number;
}

export interface GeneratedImageItem {
  id: string;
  mimeType: string;
  dataBase64: string;
  prompt?: string;
  sizeBytes: number;
  /** Internal disk reference when offloaded to .media/ inside conversation storage */
  mediaRef?: string;
}

export type StreamEvent =
  | { type: 'thinking_delta'; text: string }
  | { type: 'thinking_block'; block: ThinkingBlock }
  | { type: 'text_delta'; text: string }
  | { type: 'image'; image: GeneratedImageItem }
  | { type: 'tool_call'; call: ToolCallRequest }
  | { type: 'grounding'; sources: GroundingSource[] }
  | { type: 'usage'; inputTokens?: number; outputTokens?: number }
  | { type: 'done'; finishReason?: string }
  | { type: 'error'; message: string };

export interface WorkspaceArtifact {
  id: string;
  title: string;
  sourceHost: OfficeHostType;
  kind: 'table' | 'summary' | 'outline' | 'json' | 'text';
  content: string;
  structuredData?: unknown;
  createdAt: number;
  updatedAt: number;
}

export interface PptThemeInfo {
  slideWidthInches: number;
  slideHeightInches: number;
  colors: {
    dk1: string;
    lt1: string;
    dk2: string;
    lt2: string;
    accent1: string;
    accent2: string;
    accent3: string;
    accent4: string;
    accent5: string;
    accent6: string;
  };
  fonts: {
    major: string;
    minor: string;
  };
  layouts: string[];
}

export interface PptChartSpec {
  type: 'bar' | 'column' | 'line' | 'pie' | 'doughnut' | 'area';
  title?: string;
  categories: string[];
  series: Array<{ name: string; values: number[] }>;
  x?: number;
  y?: number;
  w?: number;
  h?: number;
}

export interface PptTableSpec {
  headers: string[];
  rows: string[][];
  x?: number;
  y?: number;
  w?: number;
  h?: number;
}

export interface PptCardSpec {
  title: string;
  body: string;
  metric?: string;
  accentIndex?: number;
}

export interface PptImageSpec {
  dataBase64: string;
  mimeType: string;
  x?: number;
  y?: number;
  w?: number;
  h?: number;
}

export interface PptSlideSpec {
  layout?: 'title' | 'bullets' | 'two-column' | 'cards' | 'chart' | 'table' | 'chart-with-insights' | 'image';
  title: string;
  subtitle?: string;
  bullets?: string[];
  rightBullets?: string[];
  cards?: PptCardSpec[];
  chart?: PptChartSpec;
  table?: PptTableSpec;
  image?: PptImageSpec;
  notes?: string;
  footer?: string;
}

export interface PptBuildRequest {
  theme?: Partial<PptThemeInfo>;
  slides: PptSlideSpec[];
}

export interface PromptSkill {
  id: string;
  host: OfficeHostType | 'common';
  name: string;
  description: string;
  prompt: string;
  recommendedMode?: PermissionMode;
}

export type SelectionKind = 'text' | 'visual';

export interface SelectionBoundsPt {
  left: number;
  top: number;
  width: number;
  height: number;
}

export type SelectionSyncReason = 'init' | 'selection_event' | 'focus' | 'manual' | 'probe';

export interface SelectionStateSnapshot {
  host: OfficeHostType;
  hasSelection: boolean;
  kind?: SelectionKind;
  boundsPt?: SelectionBoundsPt;
  pdfAnchor?: {
    filePath?: string;
    page: number;
    rect?: [number, number, number, number];
  };
  source?: string;
  label?: string;
  text?: string;
  updatedAt: number;
  clientId?: string;
  docId?: string;
  gestureId?: number;
  reason?: SelectionSyncReason;
}

export interface SelectionProbeEvent {
  host: OfficeHostType;
  gestureId: number;
  ts: number;
}

export interface PdfContextChangedEvent {
  reason?: string;
  windowTitle?: string;
  ts: number;
}

export type BubbleActionType = 'quote' | 'ask' | 'comment';

export interface PendingCommentItem {
  id: string;
  host: OfficeHostType;
  source: string;
  label: string;
  quotedText: string;
  comment: string;
  createdAt: number;
  updatedAt: number;
}

export interface PendingQuoteItem {
  id: string;
  host: OfficeHostType;
  source: string;
  label: string;
  text: string;
  createdAt: number;
}

export interface BubbleActionEvent {
  id: string;
  action: BubbleActionType;
  host?: OfficeHostType;
  targetClientId?: string;
  targetDocId?: string;
  prompt?: string;
  selection?: {
    source: string;
    label: string;
    text: string;
    kind?: SelectionKind;
  };
  createdAt: number;
}

export type ToolStatus = 'pending_approval' | 'running' | 'completed' | 'rejected' | 'error';

export interface UIMessageToolRecord {
  /** Unique per-invocation record ID so duplicate model call IDs can never overwrite another record's state */
  recordId?: string;
  request: ToolCallRequest;
  category: 'read' | 'write';
  status: ToolStatus;
  preview: string;
  result?: ToolCallResult;
}

export type ComposerSegment =
  | { type: 'text'; text: string }
  | { type: 'quote'; quoteId: string };

export interface UIMessageUsage {
  inputTokens?: number;
  outputTokens?: number;
  requestCount?: number;
  reportedRequestCount?: number;
  internalInputTokens?: number;
  internalOutputTokens?: number;
  partial?: boolean;
}

export interface UIMessage {
  id: string;
  role: 'user' | 'assistant';
  text: string;
  segments?: ComposerSegment[];
  quotes?: PendingQuoteItem[];
  comments?: PendingCommentItem[];
  thinking?: string;
  attachments?: AttachmentItem[];
  generatedImages?: GeneratedImageItem[];
  toolCalls?: UIMessageToolRecord[];
  groundingSources?: GroundingSource[];
  usage?: UIMessageUsage;
  createdAt: number;
  error?: string;
}

export interface ConversationSummary {
  id: string;
  title: string;
  host: OfficeHostType;
  messageCount: number;
  model?: string;
  version?: number;
  createdAt: number;
  updatedAt: number;
}

export interface ConversationRecord extends ConversationSummary {
  messages: UIMessage[];
}
