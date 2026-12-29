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
const MEDIA_DIR_NAME = '.media';
const MEDIA_REF_RE = /^[a-f0-9]{64}\.(png|jpg|webp|gif|pdf|bin)$/;
const MIN_OFFLOAD_BASE64_LEN = 256;

interface MediaSlot {
  mimeType: string;
  dataBase64: string;
  mediaRef?: string;
}

function getMediaDir(dir: string): string {
  return path.join(dir, MEDIA_DIR_NAME);
}

function mimeToExt(mimeType: string): 'png' | 'jpg' | 'webp' | 'gif' | 'pdf' | 'bin' {
  const m = (mimeType || '').toLowerCase().trim();
  if (m === 'image/png') return 'png';
  if (m === 'image/jpeg' || m === 'image/jpg') return 'jpg';
  if (m === 'image/webp') return 'webp';
  if (m === 'image/gif') return 'gif';
  if (m === 'application/pdf') return 'pdf';
  return 'bin';
}

function resolveSafeMediaPath(dir: string, mediaRef: string): string | null {
  if (!MEDIA_REF_RE.test(mediaRef)) return null;
  const mediaDir = path.resolve(getMediaDir(dir));
  const target = path.resolve(mediaDir, mediaRef);
  if (!target.startsWith(`${mediaDir}${path.sep}`)) return null;
  return target;
}

function forEachMediaSlot(messages: UIMessage[], visitor: (slot: MediaSlot) => void): void {
  for (const msg of messages) {
    if (Array.isArray(msg.attachments)) {
      for (const att of msg.attachments) {
        if (att && typeof att === 'object') visitor(att as MediaSlot);
      }
    }
    if (Array.isArray(msg.generatedImages)) {
      for (const img of msg.generatedImages) {
        if (img && typeof img === 'object') visitor(img as MediaSlot);
      }
    }
    if (Array.isArray(msg.toolCalls)) {
      for (const tc of msg.toolCalls) {
        const imgs = tc?.result?.images;
        if (Array.isArray(imgs)) {
          for (const img of imgs) {
            if (img && typeof img === 'object') visitor(img as MediaSlot);
          }
        }
      }
    }
  }
}

function offloadMessagesMedia(dir: string, messages: UIMessage[]): {
  messages: UIMessage[];
  offloadedCount: number;
  createdFiles: number;
} {
  const cloned = structuredClone(messages);
  let offloadedCount = 0;
  let createdFiles = 0;

  forEachMediaSlot(cloned, (slot) => {
    const raw = typeof slot.dataBase64 === 'string' ? slot.dataBase64.replace(/\s+/g, '') : '';
    if (!raw || raw.length < MIN_OFFLOAD_BASE64_LEN) return;
    const buf = Buffer.from(raw, 'base64');
    if (buf.length === 0) return;

    const hash = crypto.createHash('sha256').update(buf).digest('hex');
    const ext = mimeToExt(slot.mimeType);
    const ref = `${hash}.${ext}`;
    const target = resolveSafeMediaPath(dir, ref);
    if (!target) return;

    const mediaDir = getMediaDir(dir);
    fs.mkdirSync(mediaDir, { recursive: true });
    if (!fs.existsSync(target)) {
      const tmp = `${target}.${crypto.randomUUID().slice(0, 6)}.tmp`;
      fs.writeFileSync(tmp, buf);
      fs.renameSync(tmp, target);
      createdFiles += 1;
    }
    slot.mediaRef = ref;
    slot.dataBase64 = '';
    offloadedCount += 1;
  });

  return { messages: cloned, offloadedCount, createdFiles };
}

function hydrateMessagesMedia(dir: string, messages: UIMessage[]): UIMessage[] {
  forEachMediaSlot(messages, (slot) => {
    if (slot.dataBase64 && slot.dataBase64.length > 0) return;
    if (!slot.mediaRef) return;
    const target = resolveSafeMediaPath(dir, slot.mediaRef);
    if (!target || !fs.existsSync(target)) return;
    try {
      slot.dataBase64 = fs.readFileSync(target).toString('base64');
    } catch {
      // Leave empty if unreadable so one missing blob does not break history loading
    }
  });
  return messages;
}

function pruneUnreferencedMedia(dir: string): number {
  const mediaDir = getMediaDir(dir);
  if (!fs.existsSync(mediaDir)) return 0;

  const referenced = new Set<string>();
  let entries: string[] = [];
  try {
    entries = fs.readdirSync(dir);
  } catch {
    return 0;
  }

  for (const entry of entries) {
    if (!entry.endsWith('.json')) continue;
    try {
      const parsed = JSON.parse(fs.readFileSync(path.join(dir, entry), 'utf8')) as Partial<ConversationRecord>;
      if (!parsed || !Array.isArray(parsed.messages)) continue;
      forEachMediaSlot(parsed.messages as UIMessage[], (slot) => {
        if (slot.mediaRef && MEDIA_REF_RE.test(slot.mediaRef)) {
          referenced.add(slot.mediaRef);
        }
      });
    } catch {
      // Abort pruning if any conversation JSON cannot be parsed safely
      return 0;
    }
  }

  let removed = 0;
  let mediaFiles: string[] = [];
  try {
    mediaFiles = fs.readdirSync(mediaDir);
  } catch {
    return 0;
  }

  for (const file of mediaFiles) {
    if (!MEDIA_REF_RE.test(file) || referenced.has(file)) continue;
    const target = resolveSafeMediaPath(dir, file);
    if (!target) continue;
    try {
      fs.unlinkSync(target);
      removed += 1;
    } catch {
      // ignore transient delete errors
    }
  }
  return removed;
}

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
    version: record.version,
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
          version: typeof parsed.version === 'number' ? parsed.version : 1,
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

export function getConversation(id: string, overrideDir?: string): ConversationRecord | undefined {
  if (!isValidConversationId(id)) return undefined;
  const dir = overrideDir ? path.resolve(overrideDir) : getConversationsDir();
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
      version: typeof parsed.version === 'number' ? parsed.version : 1,
      createdAt: typeof parsed.createdAt === 'number' ? parsed.createdAt : Date.now(),
      updatedAt: typeof parsed.updatedAt === 'number' ? parsed.updatedAt : Date.now(),
      messages: hydrateMessagesMedia(dir, parsed.messages as UIMessage[]),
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
  /** Optional client-observed conversation version to prevent out-of-order stale overwrites */
  baseVersion?: number;
  /** When set (e.g., a late-settling stopped turn), patch only this message ID into existing disk history */
  patchMessageId?: string;
  /** When true (explicit read-only turn resend truncation), allow replacing a longer history when baseVersion is current */
  replaceHistory?: boolean;
}

function mergeStaleConversationMessages(
  diskMessages: UIMessage[],
  incomingMessages: UIMessage[],
  patchMessageId?: string,
): UIMessage[] {
  if (patchMessageId) {
    const patchTarget = incomingMessages.find((m) => m.id === patchMessageId);
    if (!patchTarget) return diskMessages;
    let found = false;
    const patched = diskMessages.map((m) => {
      if (m.id === patchMessageId) {
        found = true;
        return patchTarget;
      }
      return m;
    });
    if (found) return patched;
    // If patch target wasn't on disk yet, merge preserving order
    const diskIds = new Set(diskMessages.map((m) => m.id));
    const extras = incomingMessages.filter((m) => !diskIds.has(m.id));
    return [...diskMessages, ...extras];
  }
  const incomingById = new Map(incomingMessages.map((m) => [m.id, m]));
  const seen = new Set<string>();
  const merged: UIMessage[] = [];
  for (const m of diskMessages) {
    merged.push(incomingById.get(m.id) ?? m);
    seen.add(m.id);
  }
  for (const m of incomingMessages) {
    if (!seen.has(m.id)) {
      merged.push(m);
      seen.add(m.id);
    }
  }
  return merged;
}

export function saveConversation(
  input: SaveConversationInput,
  overrideDir?: string,
): ConversationRecord {
  const dir = overrideDir ? path.resolve(overrideDir) : getConversationsDir();
  const id = input.id || `conv_${Date.now().toString(36)}_${crypto.randomUUID().slice(0, 6)}`;
  if (!isValidConversationId(id)) {
    throw new Error('无效的会话 ID');
  }

  fs.mkdirSync(dir, { recursive: true });
  const cache = ensureSummaryCache(dir);
  const existing = cache.get(id);
  const now = Date.now();

  let effectiveMessages = input.messages;
  const filePath = getConversationFilePath(dir, id);
  const currentDiskVersion = existing?.version ?? 0;
  const shouldInspectDisk =
    Boolean(input.patchMessageId) ||
    (typeof input.baseVersion === 'number' && input.baseVersion < currentDiskVersion) ||
    (!input.replaceHistory && existing !== undefined && input.messages.length < existing.messageCount);

  if (shouldInspectDisk && fs.existsSync(filePath)) {
    const diskRecord = getConversation(id, dir);
    if (diskRecord && diskRecord.messages.length > 0) {
      if (input.patchMessageId) {
        effectiveMessages = mergeStaleConversationMessages(
          diskRecord.messages,
          input.messages,
          input.patchMessageId,
        );
      } else if (
        typeof input.baseVersion === 'number' &&
        input.baseVersion < (diskRecord.version ?? 1)
      ) {
        effectiveMessages = mergeStaleConversationMessages(diskRecord.messages, input.messages);
      } else if (
        !input.replaceHistory &&
        input.messages.length > 0 &&
        input.messages.length < diskRecord.messages.length
      ) {
        // Guard against stale late-settling turn sending an older prefix over a longer conversation
        const diskIds = new Set(diskRecord.messages.map((m) => m.id));
        const allIncomingAlreadyOnDisk = input.messages.every((m) => diskIds.has(m.id));
        if (allIncomingAlreadyOnDisk) {
          effectiveMessages = mergeStaleConversationMessages(diskRecord.messages, input.messages);
        }
      }
    }
  }

  const nextVersion = Math.max(currentDiskVersion, 0) + 1;
  const { messages: storedMessages } = offloadMessagesMedia(dir, effectiveMessages);
  const recordForDisk: ConversationRecord = {
    id,
    title: input.title?.trim() || existing?.title || deriveConversationTitle(effectiveMessages),
    host: input.host || existing?.host || 'browser',
    messageCount: effectiveMessages.length,
    model: input.model ?? existing?.model,
    version: nextVersion,
    createdAt: existing?.createdAt ?? (effectiveMessages[0]?.createdAt || now),
    updatedAt: now,
    messages: storedMessages,
  };

  const tmpPath = `${filePath}.${crypto.randomUUID().slice(0, 6)}.tmp`;
  fs.writeFileSync(tmpPath, JSON.stringify(recordForDisk, null, 2), 'utf8');
  fs.renameSync(tmpPath, filePath);

  const publicRecord: ConversationRecord = {
    ...recordForDisk,
    messages: effectiveMessages,
  };
  cache.set(id, toSummary(publicRecord));
  return publicRecord;
}

export interface CompactMediaResult {
  dir: string;
  scannedFiles: number;
  compactedFiles: number;
  bytesBefore: number;
  bytesAfter: number;
  savedBytes: number;
  mediaFilesCreated: number;
  mediaFilesPruned: number;
}

export function compactAllConversationMedia(overrideDir?: string): CompactMediaResult {
  const dir = overrideDir ? path.resolve(overrideDir) : getConversationsDir();
  if (!fs.existsSync(dir)) {
    return {
      dir,
      scannedFiles: 0,
      compactedFiles: 0,
      bytesBefore: 0,
      bytesAfter: 0,
      savedBytes: 0,
      mediaFilesCreated: 0,
      mediaFilesPruned: 0,
    };
  }

  let entries: string[] = [];
  try {
    entries = fs.readdirSync(dir);
  } catch {
    entries = [];
  }

  let scannedFiles = 0;
  let compactedFiles = 0;
  let bytesBefore = 0;
  let bytesAfter = 0;
  let mediaFilesCreated = 0;

  for (const entry of entries) {
    if (!entry.endsWith('.json')) continue;
    const id = entry.slice(0, -5);
    if (!isValidConversationId(id)) continue;
    const filePath = path.join(dir, entry);
    let raw: string;
    try {
      raw = fs.readFileSync(filePath, 'utf8');
    } catch {
      continue;
    }
    const beforeSize = Buffer.byteLength(raw, 'utf8');
    scannedFiles += 1;
    bytesBefore += beforeSize;

    let parsed: Partial<ConversationRecord>;
    try {
      parsed = JSON.parse(raw) as Partial<ConversationRecord>;
    } catch {
      bytesAfter += beforeSize;
      continue;
    }
    if (!parsed || !Array.isArray(parsed.messages)) {
      bytesAfter += beforeSize;
      continue;
    }

    const res = offloadMessagesMedia(dir, parsed.messages as UIMessage[]);
    mediaFilesCreated += res.createdFiles;
    if (res.offloadedCount > 0) {
      const updatedJson = JSON.stringify({ ...parsed, messages: res.messages }, null, 2);
      const tmpPath = `${filePath}.${crypto.randomUUID().slice(0, 6)}.tmp`;
      fs.writeFileSync(tmpPath, updatedJson, 'utf8');
      fs.renameSync(tmpPath, filePath);
      bytesAfter += Buffer.byteLength(updatedJson, 'utf8');
      compactedFiles += 1;
    } else {
      bytesAfter += beforeSize;
    }
  }

  const mediaFilesPruned = pruneUnreferencedMedia(dir);
  return {
    dir,
    scannedFiles,
    compactedFiles,
    bytesBefore,
    bytesAfter,
    savedBytes: Math.max(0, bytesBefore - bytesAfter),
    mediaFilesCreated,
    mediaFilesPruned,
  };
}

export function deleteConversation(
  id: string,
  overrideDir?: string,
  opts?: { skipPrune?: boolean },
): boolean {
  if (!isValidConversationId(id)) return false;
  const dir = overrideDir ? path.resolve(overrideDir) : getConversationsDir();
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
  if (removed && !opts?.skipPrune) {
    pruneUnreferencedMedia(dir);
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
      if (deleteConversation(id, undefined, { skipPrune: true })) {
        deletedIds.push(id);
      } else {
        missingIds.push(id);
      }
    } catch {
      failedIds.push(id);
    }
  }

  if (deletedIds.length > 0) {
    pruneUnreferencedMedia(getConversationsDir());
  }

  return { deletedIds, missingIds, invalidIds, failedIds };
}
