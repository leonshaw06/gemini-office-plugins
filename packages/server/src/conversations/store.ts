import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import type {
  ConversationRecord,
  ConversationSummary,
  OfficeHostType,
  UIMessage,
} from '@gemini-office/shared';
import { getConversationsDir } from '../config/store.js';

const CONVERSATION_ID_RE = /^[a-zA-Z0-9_-]{4,80}$/;

let cachedDir: string | null = null;
let summaryCache: Map<string, ConversationSummary> | null = null;

export function isValidConversationId(id: string): boolean {
  return CONVERSATION_ID_RE.test(id);
}

function getConversationFilePath(dir: string, id: string): string {
  return path.join(dir, `${id}.json`);
}

function toSummary(record: ConversationRecord): ConversationSummary {
  return {
    id: record.id,
    title: record.title,
    host: record.host,
    messageCount: record.messageCount,
    model: record.model,
    createdAt: record.createdAt,
    updatedAt: record.updatedAt,
  };
}

function ensureSummaryCache(dir: string): Map<string, ConversationSummary> {
  if (cachedDir === dir && summaryCache) {
    return summaryCache;
  }

  const next = new Map<string, ConversationSummary>();
  if (fs.existsSync(dir)) {
    let entries: string[] = [];
    try {
      entries = fs.readdirSync(dir);
    } catch {
      entries = [];
    }
    for (const entry of entries) {
      if (!entry.endsWith('.json')) continue;
      const id = entry.slice(0, -5);
      if (!isValidConversationId(id)) continue;
      try {
        const raw = fs.readFileSync(path.join(dir, entry), 'utf8');
        const parsed = JSON.parse(raw) as Partial<ConversationRecord>;
        if (!parsed || !Array.isArray(parsed.messages)) continue;
        next.set(id, {
          id,
          title: typeof parsed.title === 'string' && parsed.title.trim() ? parsed.title.trim() : '新对话',
          host: (parsed.host || 'browser') as OfficeHostType,
          messageCount:
            typeof parsed.messageCount === 'number' ? parsed.messageCount : parsed.messages.length,
          model: typeof parsed.model === 'string' ? parsed.model : undefined,
          createdAt: typeof parsed.createdAt === 'number' ? parsed.createdAt : Date.now(),
          updatedAt: typeof parsed.updatedAt === 'number' ? parsed.updatedAt : Date.now(),
        });
      } catch {
        // Ignore unreadable or corrupted files so one bad file cannot break history listing
      }
    }
  }

  cachedDir = dir;
  summaryCache = next;
  return next;
}

export function deriveConversationTitle(messages: UIMessage[]): string {
  const firstUser = messages.find((m) => m.role === 'user');
  if (!firstUser) return '新对话';

  const candidates = [
    firstUser.text,
    firstUser.comments?.[0]?.comment,
    firstUser.quotes?.[0]?.text,
    firstUser.attachments?.[0]?.name,
  ];
  for (const raw of candidates) {
    const line = (raw || '').replace(/\s+/g, ' ').trim();
    if (line) {
      return line.length > 42 ? `${line.slice(0, 42)}…` : line;
    }
  }
  return '新对话';
}

export function listConversations(opts?: {
  host?: OfficeHostType;
  query?: string;
}): { dir: string; conversations: ConversationSummary[] } {
  const dir = getConversationsDir();
  const cache = ensureSummaryCache(dir);
  const q = opts?.query?.trim().toLowerCase() || '';

  const items = Array.from(cache.values())
    .filter((item) => {
      if (opts?.host && item.host !== opts.host) return false;
      if (q && !item.title.toLowerCase().includes(q) && !(item.model || '').toLowerCase().includes(q)) {
        return false;
      }
      return true;
    })
    .sort((a, b) => b.updatedAt - a.updatedAt);

  return { dir, conversations: items };
}

export function getConversation(id: string): ConversationRecord | undefined {
  if (!isValidConversationId(id)) return undefined;
  const dir = getConversationsDir();
  const filePath = getConversationFilePath(dir, id);
  if (!fs.existsSync(filePath)) return undefined;

  try {
    const parsed = JSON.parse(fs.readFileSync(filePath, 'utf8')) as Partial<ConversationRecord>;
    if (!parsed || !Array.isArray(parsed.messages)) return undefined;
    return {
      id,
      title: typeof parsed.title === 'string' && parsed.title.trim() ? parsed.title.trim() : '新对话',
      host: (parsed.host || 'browser') as OfficeHostType,
      messageCount:
        typeof parsed.messageCount === 'number' ? parsed.messageCount : parsed.messages.length,
      model: typeof parsed.model === 'string' ? parsed.model : undefined,
      createdAt: typeof parsed.createdAt === 'number' ? parsed.createdAt : Date.now(),
      updatedAt: typeof parsed.updatedAt === 'number' ? parsed.updatedAt : Date.now(),
      messages: parsed.messages as UIMessage[],
    };
  } catch {
    return undefined;
  }
}

export interface SaveConversationInput {
  id?: string;
  title?: string;
  host: OfficeHostType;
  model?: string;
  messages: UIMessage[];
}

export function saveConversation(input: SaveConversationInput): ConversationRecord {
  const dir = getConversationsDir();
  const id = input.id || `conv_${Date.now().toString(36)}_${crypto.randomUUID().slice(0, 6)}`;
  if (!isValidConversationId(id)) {
    throw new Error('无效的会话 ID');
  }

  fs.mkdirSync(dir, { recursive: true });
  const cache = ensureSummaryCache(dir);
  const existing = cache.get(id);
  const now = Date.now();

  const record: ConversationRecord = {
    id,
    title: input.title?.trim() || existing?.title || deriveConversationTitle(input.messages),
    host: input.host || existing?.host || 'browser',
    messageCount: input.messages.length,
    model: input.model ?? existing?.model,
    createdAt: existing?.createdAt ?? (input.messages[0]?.createdAt || now),
    updatedAt: now,
    messages: input.messages,
  };

  const filePath = getConversationFilePath(dir, id);
  const tmpPath = `${filePath}.${crypto.randomUUID().slice(0, 6)}.tmp`;
  fs.writeFileSync(tmpPath, JSON.stringify(record, null, 2), 'utf8');
  fs.renameSync(tmpPath, filePath);

  cache.set(id, toSummary(record));
  return record;
}

export function deleteConversation(id: string): boolean {
  if (!isValidConversationId(id)) return false;
  const dir = getConversationsDir();
  const filePath = getConversationFilePath(dir, id);
  const cache = ensureSummaryCache(dir);
  let removed = false;
  if (fs.existsSync(filePath)) {
    fs.unlinkSync(filePath);
    removed = true;
  }
  if (cache.delete(id)) {
    removed = true;
  }
  return removed;
}

export interface BatchDeleteResult {
  deletedIds: string[];
  missingIds: string[];
  invalidIds: string[];
  failedIds: string[];
}

export function deleteConversations(ids: string[]): BatchDeleteResult {
  const uniqueIds = Array.from(new Set(ids));
  const deletedIds: string[] = [];
  const missingIds: string[] = [];
  const invalidIds: string[] = [];
  const failedIds: string[] = [];

  for (const id of uniqueIds) {
    if (!isValidConversationId(id)) {
      invalidIds.push(id);
      continue;
    }
    try {
      if (deleteConversation(id)) {
        deletedIds.push(id);
      } else {
        missingIds.push(id);
      }
    } catch {
      failedIds.push(id);
    }
  }

  return { deletedIds, missingIds, invalidIds, failedIds };
}
