import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import type { OfficeHostType, WorkspaceArtifact } from '@gemini-office/shared';

function getWorkspaceFile(): string {
  const customFile = process.env.GEMINI_OFFICE_WORKSPACE_PATH?.trim();
  if (customFile) return path.resolve(customFile);
  const customDir = process.env.GEMINI_OFFICE_DATA_DIR?.trim();
  const baseDir = customDir ? path.resolve(customDir) : path.join(os.homedir(), '.gemini-office');
  return path.join(baseDir, 'workspace.json');
}

let artifactsCache: WorkspaceArtifact[] | null = null;
let cachedWorkspacePath: string | null = null;

function readFromDisk(): WorkspaceArtifact[] {
  const wsFile = getWorkspaceFile();
  if (artifactsCache && cachedWorkspacePath === wsFile) return artifactsCache;
  if (fs.existsSync(wsFile)) {
    try {
      const parsed = JSON.parse(fs.readFileSync(wsFile, 'utf8'));
      if (Array.isArray(parsed)) {
        artifactsCache = parsed as WorkspaceArtifact[];
        cachedWorkspacePath = wsFile;
        return artifactsCache;
      }
    } catch {
      // ignore corrupted file
    }
  }
  artifactsCache = [];
  cachedWorkspacePath = wsFile;
  return artifactsCache;
}

function writeToDisk(items: WorkspaceArtifact[]): void {
  const wsFile = getWorkspaceFile();
  artifactsCache = items;
  cachedWorkspacePath = wsFile;
  fs.mkdirSync(path.dirname(wsFile), { recursive: true });
  const tmpFile = `${wsFile}.${crypto.randomUUID().slice(0, 6)}.tmp`;
  fs.writeFileSync(tmpFile, JSON.stringify(items, null, 2), 'utf8');
  fs.renameSync(tmpFile, wsFile);
}

export function listArtifacts(): WorkspaceArtifact[] {
  return [...readFromDisk()].sort((a, b) => b.updatedAt - a.updatedAt);
}

export function getArtifact(idOrTitle: string): WorkspaceArtifact | undefined {
  const items = readFromDisk();
  return (
    items.find((a) => a.id === idOrTitle) ||
    items.find((a) => a.title.toLowerCase() === idOrTitle.toLowerCase()) ||
    items.find((a) => a.title.toLowerCase().includes(idOrTitle.toLowerCase()))
  );
}

export interface UpsertArtifactInput {
  id?: string;
  title: string;
  sourceHost: OfficeHostType;
  kind: WorkspaceArtifact['kind'];
  content: string;
  structuredData?: unknown;
}

export function upsertArtifact(input: UpsertArtifactInput): WorkspaceArtifact {
  const items = [...readFromDisk()];
  const now = Date.now();
  const existingIdx = input.id
    ? items.findIndex((a) => a.id === input.id)
    : items.findIndex((a) => a.title === input.title && a.sourceHost === input.sourceHost);

  if (existingIdx >= 0) {
    const existing = items[existingIdx]!;
    const updated: WorkspaceArtifact = {
      ...existing,
      title: input.title,
      kind: input.kind,
      content: input.content,
      structuredData: input.structuredData,
      updatedAt: now,
    };
    items[existingIdx] = updated;
    writeToDisk(items);
    return updated;
  }

  const created: WorkspaceArtifact = {
    id: input.id || `ws_${crypto.randomUUID().slice(0, 8)}`,
    title: input.title,
    sourceHost: input.sourceHost,
    kind: input.kind,
    content: input.content,
    structuredData: input.structuredData,
    createdAt: now,
    updatedAt: now,
  };
  items.unshift(created);
  // Keep latest 50 artifacts to avoid unbounded growth
  writeToDisk(items.slice(0, 50));
  return created;
}

export function deleteArtifact(id: string): boolean {
  const items = readFromDisk();
  const next = items.filter((a) => a.id !== id);
  if (next.length === items.length) return false;
  writeToDisk(next);
  return true;
}

export function clearArtifacts(): void {
  writeToDisk([]);
}
