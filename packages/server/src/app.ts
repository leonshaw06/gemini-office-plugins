import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { Hono } from 'hono';
import { cors } from 'hono/cors';
import { streamSSE } from 'hono/streaming';
import type {
  ChatStreamRequest,
  PptBuildRequest,
  StreamEvent,
} from '@gemini-office/shared';
import {
  loadConfig,
  resolveProvider,
  saveConfig,
  toPublicConfig,
  type SaveConfigPatch,
} from './config/store.js';
import { getProviderAdapter, runGeminiWebSearch } from './providers/index.js';
import {
  clearArtifacts,
  deleteArtifact,
  getArtifact,
  listArtifacts,
  upsertArtifact,
  type UpsertArtifactInput,
} from './workspace/store.js';
import { buildNativeSlidesBase64, parsePptxTheme } from './ooxml/pptEngine.js';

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
  '.map': 'application/json',
};

export function createApp(): Hono {
  const app = new Hono();

  app.use(
    '/api/*',
    cors({
      origin: '*',
      allowMethods: ['GET', 'POST', 'PUT', 'DELETE', 'OPTIONS'],
      allowHeaders: ['Content-Type', 'Authorization'],
    }),
  );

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
    const patch = (await c.req.json()) as SaveConfigPatch;
    const saved = saveConfig(patch);
    return c.json(toPublicConfig(saved));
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
      stream.onAbort(() => {
        controller.abort();
      });

      const queue: StreamEvent[] = [];
      let flushPromise: Promise<void> = Promise.resolve();

      const emit = (ev: StreamEvent) => {
        queue.push(ev);
        flushPromise = flushPromise.then(async () => {
          while (queue.length > 0) {
            const next = queue.shift()!;
            await stream.writeSSE({
              event: next.type,
              data: JSON.stringify(next),
            });
          }
        });
      };

      try {
        await adapter.streamChat(profile, requestWithDefaults, emit, controller.signal);
        await flushPromise;
      } catch (err) {
        if (!controller.signal.aborted) {
          const message = err instanceof Error ? err.message : String(err);
          emit({ type: 'error', message });
          await flushPromise;
        }
      }
    });
  });

  // Dedicated web search tool powered by Gemini Google Search Grounding
  app.post('/api/tools/web-search', async (c) => {
    const body = (await c.req.json()) as { query?: string; providerId?: string };
    const query = body.query?.trim();
    if (!query) {
      return c.json({ ok: false, error: 'query 不能为空' }, 400);
    }
    try {
      const config = loadConfig();
      const requested = body.providerId ? resolveProvider(body.providerId) : undefined;
      const geminiProfile =
        (requested?.kind === 'gemini' ? requested : undefined) ||
        config.providers.find((p) => p.kind === 'gemini' && p.apiKey);

      if (!geminiProfile) {
        return c.json(
          {
            ok: false,
            error: '联网搜索工具需要配置至少一个有效的 Google Gemini API Key。',
          },
          400,
        );
      }

      const result = await runGeminiWebSearch(geminiProfile, query);
      return c.json({ ok: true, ...result });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return c.json({ ok: false, error: message }, 500);
    }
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
    const body = (await c.req.json()) as { base64Pptx?: string };
    if (!body.base64Pptx) {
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
    const body = (await c.req.json()) as PptBuildRequest;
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

  // Static hosting for built Office Add-in (same-origin HTTPS in daily production mode)
  app.get('*', (c) => {
    const reqPath = c.req.path === '/' ? '/taskpane.html' : c.req.path;
    const normalized = path.normalize(reqPath).replace(/^(\.\.[/\\])+/, '');
    const fullPath = path.join(ADDIN_DIST_DIR, normalized);

    if (!fullPath.startsWith(ADDIN_DIST_DIR)) {
      return c.text('Forbidden', 403);
    }

    if (fs.existsSync(fullPath) && fs.statSync(fullPath).isFile()) {
      const ext = path.extname(fullPath).toLowerCase();
      const contentType = MIME_TYPES[ext] || 'application/octet-stream';
      const data = fs.readFileSync(fullPath);
      return new Response(data, {
        status: 200,
        headers: {
          'Content-Type': contentType,
          'Cache-Control': ext === '.html' ? 'no-cache' : 'public, max-age=3600',
        },
      });
    }

    return c.text(
      'Gemini Office Add-in 前端尚未构建。请先运行 `npm run build` 或使用 `npm run dev` 启动开发模式。',
      404,
    );
  });

  return app;
}
