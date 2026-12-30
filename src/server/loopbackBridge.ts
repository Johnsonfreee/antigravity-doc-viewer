import crypto from 'node:crypto';
import { readFileSync, rmSync } from 'node:fs';
import fs from 'node:fs/promises';
import http from 'node:http';
import path from 'node:path';
import { gzipSync } from 'node:zlib';

const MAX_API_BODY_BYTES = 8 * 1024 * 1024;
const BRIDGE_VERSION = '1.2.0';

export interface BridgeToolResult {
  isError?: boolean;
  content?: Array<{ type: string; text?: string }>;
  structuredContent?: Record<string, unknown>;
}

export interface LoopbackBridgeOptions {
  dataDir: string;
  appHtmlPath: string;
  previewOrigin?: string | null;
  readActiveFile?: (rawPath: string, useDraft: boolean) => Promise<{ buffer: Buffer; isDraft: boolean }>;
  callTool: (name: string, args: Record<string, unknown>) => Promise<BridgeToolResult>;
}

export interface LoopbackRuntimeInfo {
  pid: number;
  port: number;
  origin: string;
  token: string;
  dataDir: string;
  startedAt: number;
}

function constantTimeTokenEquals(candidate: string | null | undefined, expected: string): boolean {
  if (typeof candidate !== 'string' || !candidate) return false;
  const a = Buffer.from(candidate, 'utf8');
  const b = Buffer.from(expected, 'utf8');
  if (a.length !== b.length) return false;
  return crypto.timingSafeEqual(a, b);
}

function sendJson(
  res: http.ServerResponse,
  status: number,
  payload: unknown,
  req?: http.IncomingMessage,
): void {
  if (res.headersSent || res.writableEnded) return;
  const rawBuf = Buffer.from(JSON.stringify(payload), 'utf-8');
  const acceptEncoding =
    typeof req?.headers['accept-encoding'] === 'string' ? req.headers['accept-encoding'] : '';
  const useGzip = rawBuf.byteLength >= 16 * 1024 && /\bgzip\b/i.test(acceptEncoding);
  const bodyBuf = useGzip ? gzipSync(rawBuf) : rawBuf;
  res.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Cache-Control': 'no-store',
    'X-Content-Type-Options': 'nosniff',
    'Referrer-Policy': 'no-referrer',
    ...(useGzip ? { 'Content-Encoding': 'gzip', Vary: 'Accept-Encoding' } : {}),
    'Content-Length': bodyBuf.byteLength,
  });
  res.end(bodyBuf);
}

function sendText(res: http.ServerResponse, status: number, text: string): void {
  if (res.headersSent || res.writableEnded) return;
  res.writeHead(status, {
    'Content-Type': 'text/plain; charset=utf-8',
    'Cache-Control': 'no-store',
    'X-Content-Type-Options': 'nosniff',
    'Referrer-Policy': 'no-referrer',
    'Content-Length': Buffer.byteLength(text, 'utf-8'),
  });
  res.end(text);
}

export class LoopbackViewerBridge {
  private readonly dataDir: string;
  private readonly runtimePath: string;
  private readonly appHtmlPath: string;
  private readonly previewOrigin: string | null;
  private readonly readActiveFile: LoopbackBridgeOptions['readActiveFile'];
  private readonly callTool: LoopbackBridgeOptions['callTool'];
  private appHtmlCache: { mtimeMs: number; rawBuf: Buffer; gzipBuf: Buffer } | null = null;
  private readonly token: string;
  private readonly eventClients = new Set<{ res: http.ServerResponse; scope: string }>();
  private readonly pendingOpenByScope = new Map<string, { payload: Record<string, unknown>; expiresAt: number }>();

  private server: http.Server | null = null;
  private heartbeatTimer: NodeJS.Timeout | null = null;
  private port = 0;
  private origin: string | null = null;
  private runtimeWritten = false;
  private readonly onProcessExit = () => {
    this.removeOwnRuntimeFileSync();
  };

  constructor(opts: LoopbackBridgeOptions) {
    this.dataDir = path.resolve(opts.dataDir);
    this.runtimePath = path.join(this.dataDir, 'runtime.json');
    this.appHtmlPath = opts.appHtmlPath;
    this.previewOrigin = opts.previewOrigin ?? null;
    this.readActiveFile = opts.readActiveFile;
    this.callTool = opts.callTool;
    this.token = crypto.randomBytes(24).toString('hex');
  }

  getRuntimeInfo(): LoopbackRuntimeInfo | null {
    if (!this.origin || !this.port) return null;
    return {
      pid: process.pid,
      port: this.port,
      origin: this.origin,
      token: this.token,
      dataDir: this.dataDir,
      startedAt: Date.now(),
    };
  }

  keepAlive(): void {
    this.server?.ref();
  }

  async start(): Promise<LoopbackRuntimeInfo | null> {
    if (this.origin && this.port) {
      return this.getRuntimeInfo();
    }

    const server = http.createServer((req, res) => {
      void this.handleRequest(req, res).catch((err) => {
        const msg = err instanceof Error ? err.message : 'Internal server error';
        sendJson(res, 500, { ok: false, isError: true, errorText: msg });
      });
    });

    try {
      await new Promise<void>((resolve, reject) => {
        const onError = (err: Error) => {
          server.off('listening', onListening);
          reject(err);
        };
        const onListening = () => {
          server.off('error', onError);
          resolve();
        };
        server.once('error', onError);
        server.once('listening', onListening);
        server.listen(0, '127.0.0.1');
      });

      const addr = server.address();
      if (!addr || typeof addr === 'string') {
        server.close();
        return null;
      }

      server.unref();
      this.server = server;
      this.port = addr.port;
      this.origin = `http://127.0.0.1:${addr.port}`;

      const info: LoopbackRuntimeInfo = {
        pid: process.pid,
        port: this.port,
        origin: this.origin,
        token: this.token,
        dataDir: this.dataDir,
        startedAt: Date.now(),
      };
      await this.writeRuntimeFile(info);
      this.runtimeWritten = true;
      process.once('exit', this.onProcessExit);
      return info;
    } catch {
      try {
        server.close();
      } catch {
        // Ignore close failure after failed listen
      }
      return null;
    }
  }

  private ensureHeartbeat(): void {
    if (this.heartbeatTimer || this.eventClients.size === 0) return;
    this.heartbeatTimer = setInterval(() => {
      if (this.eventClients.size === 0) {
        this.stopHeartbeat();
        return;
      }
      for (const client of Array.from(this.eventClients)) {
        if (client.res.writableEnded || client.res.destroyed) {
          this.eventClients.delete(client);
          continue;
        }
        try {
          client.res.write(': ping\n\n');
        } catch {
          this.eventClients.delete(client);
        }
      }
      if (this.eventClients.size === 0) {
        this.stopHeartbeat();
      }
    }, 25000);
    this.heartbeatTimer.unref?.();
  }

  private stopHeartbeat(): void {
    if (!this.heartbeatTimer) return;
    clearInterval(this.heartbeatTimer);
    this.heartbeatTimer = null;
  }

  private pruneExpiredPendingOpens(now = Date.now()): void {
    for (const [key, entry] of this.pendingOpenByScope.entries()) {
      if (entry.expiresAt <= now) {
        this.pendingOpenByScope.delete(key);
      }
    }
  }

  async close(): Promise<void> {
    const srv = this.server;
    const shouldCleanRuntime = this.runtimeWritten;
    this.stopHeartbeat();
    for (const client of Array.from(this.eventClients)) {
      try {
        client.res.end();
      } catch {
        // Ignore SSE close errors
      }
    }
    this.eventClients.clear();
    this.pendingOpenByScope.clear();

    this.server = null;
    this.port = 0;
    this.origin = null;
    this.runtimeWritten = false;

    if (srv) {
      await new Promise<void>((resolve) => {
        srv.close(() => resolve());
        srv.closeAllConnections?.();
      });
    }

    if (shouldCleanRuntime) {
      process.off('exit', this.onProcessExit);
      await this.removeOwnRuntimeFile();
    }
  }

  private async writeRuntimeFile(info: LoopbackRuntimeInfo): Promise<void> {
    await fs.mkdir(this.dataDir, { recursive: true });
    const tmpPath = `${this.runtimePath}.${process.pid}.${Date.now()}.tmp`;
    await fs.writeFile(tmpPath, JSON.stringify(info, null, 2), { encoding: 'utf-8', mode: 0o600 });
    await fs.rename(tmpPath, this.runtimePath);
  }

  private async removeOwnRuntimeFile(): Promise<void> {
    try {
      const raw = await fs.readFile(this.runtimePath, 'utf-8');
      const parsed = JSON.parse(raw) as { pid?: unknown };
      if (parsed && parsed.pid === process.pid) {
        await fs.rm(this.runtimePath, { force: true });
      }
    } catch {
      // Runtime file may already be gone or owned by a newer instance
    }
  }

  private removeOwnRuntimeFileSync(): void {
    try {
      const raw = readFileSync(this.runtimePath, 'utf-8');
      const parsed = JSON.parse(raw) as { pid?: unknown };
      if (parsed && parsed.pid === process.pid) {
        rmSync(this.runtimePath, { force: true });
      }
    } catch {
      // Runtime file may already be gone or owned by a newer instance
    }
  }

  private isAllowedHostHeader(rawHost: string | undefined): boolean {
    if (!rawHost || !this.port) return false;
    const host = rawHost.trim().toLowerCase();
    return host === `127.0.0.1:${this.port}` || host === `localhost:${this.port}`;
  }

  private isAllowedOrigin(req: http.IncomingMessage): boolean {
    const originHeader = typeof req.headers.origin === 'string' ? req.headers.origin.trim() : '';
    if (originHeader && originHeader !== this.origin) {
      return false;
    }
    const fetchSite = typeof req.headers['sec-fetch-site'] === 'string' ? req.headers['sec-fetch-site'].trim().toLowerCase() : '';
    if (fetchSite && fetchSite !== 'same-origin' && fetchSite !== 'none') {
      return false;
    }
    return true;
  }

  private buildViewerCsp(): string {
    const frameSources = ["'self'", ...(this.previewOrigin ? [this.previewOrigin] : []), 'data:', 'blob:'].join(' ');
    return [
      "default-src 'self' data: blob:",
      "script-src 'self' 'unsafe-inline' 'unsafe-eval' blob:",
      "style-src 'self' 'unsafe-inline' data: blob:",
      "img-src 'self' data: blob:",
      "font-src 'self' data: blob:",
      "media-src 'self' data: blob:",
      "connect-src 'self' data: blob:",
      `frame-src ${frameSources}`,
      "object-src 'none'",
      "base-uri 'none'",
      'frame-ancestors *',
    ].join('; ');
  }

  private async readJsonBody(req: http.IncomingMessage): Promise<
    | { ok: true; value: Record<string, unknown> }
    | { ok: false; status: number; message: string }
  > {
    const chunks: Buffer[] = [];
    let total = 0;
    let tooLarge = false;

    for await (const chunk of req) {
      const buf = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
      total += buf.byteLength;
      if (total > MAX_API_BODY_BYTES) {
        tooLarge = true;
        break;
      }
      chunks.push(buf);
    }

    if (tooLarge) {
      req.resume();
      return { ok: false, status: 413, message: 'Request body exceeds 8 MiB limit' };
    }

    const rawText = Buffer.concat(chunks).toString('utf-8');
    if (!rawText.trim()) {
      return { ok: false, status: 400, message: 'Empty JSON body' };
    }
    try {
      const parsed = JSON.parse(rawText) as unknown;
      if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
        return { ok: false, status: 400, message: 'JSON body must be an object' };
      }
      return { ok: true, value: parsed as Record<string, unknown> };
    } catch {
      return { ok: false, status: 400, message: 'Malformed JSON body' };
    }
  }

  private async handleRequest(req: http.IncomingMessage, res: http.ServerResponse): Promise<void> {
    if (!this.isAllowedHostHeader(req.headers.host)) {
      sendText(res, 403, 'Forbidden host');
      return;
    }

    const baseOrigin = this.origin || 'http://127.0.0.1';
    let parsedUrl: URL;
    try {
      parsedUrl = new URL(req.url || '/', baseOrigin);
    } catch {
      sendText(res, 400, 'Bad Request');
      return;
    }

    const method = (req.method || 'GET').toUpperCase();
    const pathname = parsedUrl.pathname;
    const headerToken = typeof req.headers['x-doc-viewer-token'] === 'string' ? req.headers['x-doc-viewer-token'] : null;

    if (pathname === '/favicon.ico' && (method === 'GET' || method === 'HEAD')) {
      res.writeHead(204, { 'Cache-Control': 'no-store' });
      res.end();
      return;
    }

    if (pathname === '/health') {
      if (method !== 'GET') {
        res.setHeader('Allow', 'GET');
        sendText(res, 405, 'Method Not Allowed');
        return;
      }
      const queryToken = parsedUrl.searchParams.get('token') ?? parsedUrl.searchParams.get('dv_token');
      if (!constantTimeTokenEquals(queryToken || headerToken, this.token)) {
        sendText(res, 403, 'Forbidden');
        return;
      }
      sendJson(res, 200, {
        ok: true,
        pid: process.pid,
        origin: this.origin,
        version: BRIDGE_VERSION,
      });
      return;
    }

    if (pathname === '/viewer' || pathname === '/') {
      if (method !== 'GET') {
        res.setHeader('Allow', 'GET');
        sendText(res, 405, 'Method Not Allowed');
        return;
      }
      const queryToken = parsedUrl.searchParams.get('dv_token') ?? parsedUrl.searchParams.get('token');
      if (!constantTimeTokenEquals(queryToken, this.token)) {
        sendText(res, 403, 'Forbidden');
        return;
      }
      const st = await fs.stat(this.appHtmlPath);
      let cached = this.appHtmlCache;
      if (!cached || cached.mtimeMs !== st.mtimeMs) {
        const rawBuf = await fs.readFile(this.appHtmlPath);
        const gzipBuf = gzipSync(rawBuf);
        cached = { mtimeMs: st.mtimeMs, rawBuf, gzipBuf };
        this.appHtmlCache = cached;
      }
      const acceptEncoding =
        typeof req.headers['accept-encoding'] === 'string' ? req.headers['accept-encoding'] : '';
      const useGzip = /\bgzip\b/i.test(acceptEncoding);
      const bodyBuf = useGzip ? cached.gzipBuf : cached.rawBuf;
      res.writeHead(200, {
        'Content-Type': 'text/html; charset=utf-8',
        'Cache-Control': 'no-store',
        'X-Content-Type-Options': 'nosniff',
        'Referrer-Policy': 'no-referrer',
        'Content-Security-Policy': this.buildViewerCsp(),
        ...(useGzip ? { 'Content-Encoding': 'gzip', Vary: 'Accept-Encoding' } : {}),
        'Content-Length': bodyBuf.byteLength,
      });
      res.end(bodyBuf);
      return;
    }

    if (pathname === '/api/file') {
      if (method !== 'GET') {
        res.setHeader('Allow', 'GET');
        sendText(res, 405, 'Method Not Allowed');
        return;
      }
      if (!this.isAllowedOrigin(req)) {
        sendText(res, 403, 'Forbidden origin');
        return;
      }
      if (!constantTimeTokenEquals(headerToken, this.token)) {
        sendText(res, 403, 'Forbidden');
        return;
      }
      const rawPath = (parsedUrl.searchParams.get('path') ?? '').trim();
      if (!rawPath) {
        sendJson(res, 400, { ok: false, isError: true, errorText: 'Missing path' });
        return;
      }
      if (!this.readActiveFile) {
        sendJson(res, 501, { ok: false, isError: true, errorText: 'Binary file streaming unavailable' });
        return;
      }
      const useDraft = parsedUrl.searchParams.get('useDraft') !== '0';
      try {
        const { buffer, isDraft } = await this.readActiveFile(rawPath, useDraft);
        res.writeHead(200, {
          'Content-Type': 'application/octet-stream',
          'Cache-Control': 'no-store',
          'X-Content-Type-Options': 'nosniff',
          'Referrer-Policy': 'no-referrer',
          'X-Doc-Viewer-Draft': isDraft ? '1' : '0',
          'Content-Length': buffer.byteLength,
        });
        res.end(buffer);
      } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        const code = (err as { code?: unknown } | null)?.code;
        const missing =
          code === 'ENOENT' || code === 'ENOTDIR' || msg.includes('ENOENT') || msg.includes('Path is not a file');
        sendJson(res, missing ? 404 : 500, { ok: false, isError: true, errorText: msg });
      }
      return;
    }

    if (pathname === '/api/events') {
      if (method !== 'GET') {
        res.setHeader('Allow', 'GET');
        sendText(res, 405, 'Method Not Allowed');
        return;
      }
      if (!this.isAllowedOrigin(req)) {
        sendText(res, 403, 'Forbidden origin');
        return;
      }
      const queryToken = parsedUrl.searchParams.get('dv_token') ?? parsedUrl.searchParams.get('token');
      if (!constantTimeTokenEquals(queryToken || headerToken, this.token)) {
        sendText(res, 403, 'Forbidden');
        return;
      }
      const scope = (parsedUrl.searchParams.get('dv_scope') ?? '').trim();
      res.writeHead(200, {
        'Content-Type': 'text/event-stream; charset=utf-8',
        'Cache-Control': 'no-store, no-transform',
        Connection: 'keep-alive',
        'X-Content-Type-Options': 'nosniff',
        'Referrer-Policy': 'no-referrer',
      });
      res.flushHeaders?.();
      res.write(': connected\n\n');

      const client = { res, scope };
      this.eventClients.add(client);
      this.ensureHeartbeat();
      const cleanup = () => {
        this.eventClients.delete(client);
        if (this.eventClients.size === 0) {
          this.stopHeartbeat();
        }
      };
      req.once('close', cleanup);
      res.once('close', cleanup);

      this.pruneExpiredPendingOpens();
      if (scope) {
        const pending = this.pendingOpenByScope.get(scope);
        if (pending) {
          this.pendingOpenByScope.delete(scope);
          if (pending.expiresAt > Date.now()) {
            try {
              res.write(`event: dv-open\ndata: ${JSON.stringify(pending.payload)}\n\n`);
            } catch {
              cleanup();
            }
          }
        }
      }
      return;
    }

    if (pathname === '/api/open') {
      if (method !== 'POST') {
        res.setHeader('Allow', 'POST');
        sendText(res, 405, 'Method Not Allowed');
        return;
      }
      if (!this.isAllowedOrigin(req)) {
        sendText(res, 403, 'Forbidden origin');
        return;
      }
      if (!constantTimeTokenEquals(headerToken, this.token)) {
        sendText(res, 403, 'Forbidden');
        return;
      }

      const parsed = await this.readJsonBody(req);
      if (!parsed.ok) {
        sendJson(res, parsed.status, { ok: false, isError: true, errorText: parsed.message });
        return;
      }

      const rawPath = parsed.value.path;
      if (typeof rawPath !== 'string' || !rawPath.trim()) {
        sendJson(res, 400, { ok: false, isError: true, errorText: 'Missing path' });
        return;
      }

      const payload: Record<string, unknown> = { path: rawPath.trim() };
      if (typeof parsed.value.page === 'number' && Number.isFinite(parsed.value.page) && parsed.value.page >= 1) {
        payload.page = Math.floor(parsed.value.page);
      }
      if (typeof parsed.value.sheet === 'string' && parsed.value.sheet.trim()) {
        payload.sheet = parsed.value.sheet.trim();
      }
      if (parsed.value.theme === 'light' || parsed.value.theme === 'dark') {
        payload.theme = parsed.value.theme;
      }

      const scope = typeof parsed.value.scope === 'string' ? parsed.value.scope.trim() : '';
      const frame = `event: dv-open\ndata: ${JSON.stringify(payload)}\n\n`;
      let deliveredCount = 0;

      for (const client of Array.from(this.eventClients)) {
        if (client.res.writableEnded || client.res.destroyed) {
          this.eventClients.delete(client);
          continue;
        }
        if (scope && client.scope && client.scope !== scope) {
          continue;
        }
        try {
          client.res.write(frame);
          deliveredCount += 1;
        } catch {
          this.eventClients.delete(client);
        }
      }

      this.pruneExpiredPendingOpens();
      if (deliveredCount === 0 && scope) {
        this.pendingOpenByScope.set(scope, { payload, expiresAt: Date.now() + 5000 });
      }

      sendJson(res, 200, {
        ok: true,
        delivered: deliveredCount > 0,
        clients: deliveredCount,
      });
      return;
    }

    if (pathname === '/api/tool') {
      if (method !== 'POST') {
        res.setHeader('Allow', 'POST');
        sendText(res, 405, 'Method Not Allowed');
        return;
      }
      if (!this.isAllowedOrigin(req)) {
        sendText(res, 403, 'Forbidden origin');
        return;
      }
      if (!constantTimeTokenEquals(headerToken, this.token)) {
        sendText(res, 403, 'Forbidden');
        return;
      }

      const parsed = await this.readJsonBody(req);
      if (!parsed.ok) {
        sendJson(res, parsed.status, { ok: false, isError: true, errorText: parsed.message });
        return;
      }

      const name = parsed.value.name;
      if (typeof name !== 'string' || !name.trim()) {
        sendJson(res, 400, { ok: false, isError: true, errorText: 'Missing tool name' });
        return;
      }

      const rawArgs = parsed.value.args;
      const args =
        rawArgs && typeof rawArgs === 'object' && !Array.isArray(rawArgs)
          ? (rawArgs as Record<string, unknown>)
          : {};

      const result = await this.callTool(name.trim(), args);
      const errorText = result.content
        ?.filter((c): c is { type: string; text: string } => c.type === 'text' && typeof c.text === 'string')
        .map((c) => c.text)
        .join('\n');

      sendJson(
        res,
        200,
        {
          ok: !result.isError,
          structuredContent: result.structuredContent,
          isError: Boolean(result.isError),
          ...(result.isError && errorText ? { errorText } : {}),
        },
        req,
      );
      return;
    }

    sendText(res, 404, 'Not Found');
  }
}
