import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
  type McpUiHostContext,
} from '@modelcontextprotocol/ext-apps';
import { z } from 'zod/v4';

export interface ToolResultHandlers {
  onToolInput?: (args: Record<string, unknown>) => void;
  onToolResult?: (structured: Record<string, unknown> | undefined, isError?: boolean, errorText?: string) => void;
  onToolCancelled?: (reason?: string) => void;
  onBridgeOpenFile?: (opts: { path: string; page?: number; sheet?: string }) => void;
}

interface LoopbackBridgeConfig {
  origin: string;
  token: string;
  scope?: string;
  restored: boolean;
  initialPath?: string;
  initialPage?: number;
  initialSheet?: string;
  initialTheme?: 'light' | 'dark';
}

function detectLoopbackBridge(): LoopbackBridgeConfig | null {
  if (typeof window === 'undefined' || !window.location) return null;
  const { protocol, hostname, origin, search } = window.location;
  if (protocol !== 'http:' || (hostname !== '127.0.0.1' && hostname !== 'localhost')) {
    return null;
  }
  const params = new URLSearchParams(search);
  const token = (params.get('dv_token') ?? '').trim();
  if (!token) return null;

  const scope = (params.get('dv_scope') ?? '').trim() || undefined;
  const restored = params.get('dv_restored') === '1';
  const initialPath = (params.get('dv_path') ?? '').trim() || undefined;
  const parsedPage = Number(params.get('dv_page') ?? '');
  const initialPage = Number.isFinite(parsedPage) && parsedPage >= 1 ? Math.floor(parsedPage) : undefined;
  const initialSheet = (params.get('dv_sheet') ?? '').trim() || undefined;
  const rawTheme = params.get('dv_theme');
  const initialTheme = rawTheme === 'light' || rawTheme === 'dark' ? rawTheme : undefined;

  return { origin, token, scope, restored, initialPath, initialPage, initialSheet, initialTheme };
}

const MAX_CONCURRENT_CALLS = 6;

export function base64ToUint8Array(base64: string): Uint8Array {
  const bin = atob(base64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    bytes[i] = bin.charCodeAt(i);
  }
  return bytes;
}

export interface ReadBinaryFileOptions {
  useDraft?: boolean;
  totalBytes?: number;
  onProgress?: (loaded: number, total: number) => void;
  signal?: AbortSignal;
}

export class ViewerMcpClient {
  private readonly app = new App({ name: 'DocViewer', version: '1.0.0' }, {}, { autoResize: false });
  private readonly bridge = detectLoopbackBridge();
  private inFlight = 0;
  private readonly waitQueue: Array<() => void> = [];
  private connected = false;
  private bridgeMessageListenerBound = false;
  private bridgeEventSource: EventSource | null = null;
  private lastBridgeOpenSig = '';
  private lastBridgeOpenAt = 0;
  private recoveryReloadScheduled = false;

  isBridgeMode(): boolean {
    return Boolean(this.bridge);
  }

  getBridgeScope(): string | undefined {
    return this.bridge?.scope;
  }

  isBridgeRestored(): boolean {
    return Boolean(this.bridge?.restored);
  }

  getBridgeInitialPath(): string | undefined {
    return this.bridge?.initialPath;
  }

  getBridgeInitialPage(): number | undefined {
    return this.bridge?.initialPage;
  }

  getBridgeInitialSheet(): string | undefined {
    return this.bridge?.initialSheet;
  }

  private scheduleBridgeRecoveryReload(): void {
    if (!this.bridge || typeof window === 'undefined' || this.recoveryReloadScheduled) return;
    try {
      const lastTs = Number(window.sessionStorage?.getItem('ag_dv_recover_reload_ts') || '0');
      if (Number.isFinite(lastTs) && Date.now() - lastTs < 4000) return;
      window.sessionStorage?.setItem('ag_dv_recover_reload_ts', String(Date.now()));
    } catch {
      // Ignore sessionStorage restrictions in sandboxed frames
    }
    this.recoveryReloadScheduled = true;
    window.setTimeout(() => {
      try {
        window.location.reload();
      } catch {
        // Ignore reload errors
      }
    }, 150);
  }

  private dispatchBridgeOpen(handlers: ToolResultHandlers, msg: Record<string, unknown>): void {
    if (msg.theme === 'light' || msg.theme === 'dark') {
      applyDocumentTheme(msg.theme);
    }
    if (typeof msg.path !== 'string' || !msg.path.trim()) return;
    const cleanPath = msg.path.trim();
    const rawPage =
      typeof msg.page === 'number' && Number.isFinite(msg.page) && msg.page >= 1
        ? Math.floor(msg.page)
        : undefined;
    const sheet = typeof msg.sheet === 'string' && msg.sheet.trim() ? msg.sheet.trim() : undefined;
    const sig = `${cleanPath}|${rawPage ?? ''}|${sheet ?? ''}`;
    const now = Date.now();
    if (sig === this.lastBridgeOpenSig && now - this.lastBridgeOpenAt < 300) {
      return;
    }
    this.lastBridgeOpenSig = sig;
    this.lastBridgeOpenAt = now;
    handlers.onBridgeOpenFile?.({ path: cleanPath, page: rawPage, sheet });
  }

  async connect(handlers: ToolResultHandlers): Promise<void> {
    if (this.bridge) {
      this.connected = true;
      const prefersDark =
        typeof window !== 'undefined' &&
        typeof window.matchMedia === 'function' &&
        window.matchMedia('(prefers-color-scheme: dark)').matches;
      applyDocumentTheme(this.bridge.initialTheme ?? (prefersDark ? 'dark' : 'light'));

      if (!this.bridgeMessageListenerBound && typeof window !== 'undefined') {
        this.bridgeMessageListenerBound = true;
        window.addEventListener('message', (ev) => {
          if (!ev || !ev.data || typeof ev.data !== 'object') return;
          if (window.parent !== window && ev.source !== window.parent && ev.source !== window) return;
          const msg = ev.data as Record<string, unknown>;
          if (msg.type === 'ag-doc-viewer-theme') {
            if (msg.theme === 'light' || msg.theme === 'dark') {
              applyDocumentTheme(msg.theme);
            }
            return;
          }
          if (msg.type === 'ag-doc-viewer-open') {
            this.dispatchBridgeOpen(handlers, msg);
          }
        });
      }

      if (!this.bridgeEventSource && typeof EventSource === 'function' && typeof window !== 'undefined') {
        const eventsUrl = `${this.bridge.origin}/api/events?dv_token=${encodeURIComponent(this.bridge.token)}${
          this.bridge.scope ? `&dv_scope=${encodeURIComponent(this.bridge.scope)}` : ''
        }`;
        const es = new EventSource(eventsUrl);
        this.bridgeEventSource = es;
        let sseHealthTimer: number | undefined;
        const clearHealthTimer = () => {
          if (sseHealthTimer !== undefined) {
            window.clearTimeout(sseHealthTimer);
            sseHealthTimer = undefined;
          }
        };
        es.addEventListener('open', clearHealthTimer);
        es.addEventListener('dv-open', (ev) => {
          clearHealthTimer();
          try {
            const parsed = JSON.parse(String((ev as MessageEvent).data || '')) as Record<string, unknown>;
            if (parsed && typeof parsed === 'object') {
              this.dispatchBridgeOpen(handlers, parsed);
            }
          } catch {
            // Ignore malformed SSE payload
          }
        });
        es.onerror = () => {
          if (this.bridgeEventSource !== es || !this.bridge || sseHealthTimer !== undefined) return;
          sseHealthTimer = window.setTimeout(async () => {
            sseHealthTimer = undefined;
            if (this.bridgeEventSource !== es || !this.bridge) return;
            try {
              const healthResp = await fetch(
                `${this.bridge.origin}/health?token=${encodeURIComponent(this.bridge.token)}`,
                { cache: 'no-store' },
              );
              if (this.bridgeEventSource !== es) return;
              if (healthResp.status === 401 || healthResp.status === 403) {
                this.scheduleBridgeRecoveryReload();
              }
            } catch {
              if (this.bridgeEventSource === es) {
                this.scheduleBridgeRecoveryReload();
              }
            }
          }, 1200);
        };
        window.addEventListener('beforeunload', () => {
          clearHealthTimer();
          this.bridgeEventSource?.close();
          this.bridgeEventSource = null;
        });
      }

      if (typeof window !== 'undefined' && window.parent && window.parent !== window) {
        try {
          window.parent.postMessage({ type: 'ag-doc-viewer-ready' }, '*');
        } catch {
          // Ignore postMessage restriction from parent frame
        }
      }

      if (!this.bridge.restored && this.bridge.initialPath) {
        handlers.onToolInput?.({ path: this.bridge.initialPath });
      }
      try {
        const initArgs = this.bridge.restored
          ? {}
          : {
              ...(this.bridge.initialPath ? { path: this.bridge.initialPath } : {}),
              ...(this.bridge.initialPage
                ? { page: this.bridge.initialPage }
                : this.bridge.initialPath
                  ? { page: 1 }
                  : {}),
              ...(this.bridge.initialSheet ? { sheet: this.bridge.initialSheet } : {}),
            };
        const payload = await this.callTool<Record<string, unknown>>('open_document_viewer', initArgs);
        handlers.onToolResult?.(payload, false);
      } catch (err) {
        handlers.onToolResult?.(undefined, true, err instanceof Error ? err.message : String(err));
      }
      return;
    }

    this.app.ontoolinput = (params) => {
      handlers.onToolInput?.((params.arguments ?? {}) as Record<string, unknown>);
    };

    this.app.ontoolresult = (result) => {
      const textMsg = result.content
        ?.filter((c): c is { type: 'text'; text: string } => c.type === 'text')
        .map((c) => c.text)
        .join('\n');
      handlers.onToolResult?.(
        result.structuredContent as Record<string, unknown> | undefined,
        result.isError,
        textMsg,
      );
    };

    this.app.ontoolcancelled = (params) => {
      handlers.onToolCancelled?.(params.reason);
    };

    this.app.onhostcontextchanged = (ctx) => {
      this.applyThemeContext(ctx);
    };

    await this.app.connect();
    this.connected = true;
    const ctx = this.app.getHostContext();
    if (ctx) {
      this.applyThemeContext(ctx);
    }
  }

  private applyThemeContext(ctx: McpUiHostContext): void {
    if (ctx.theme) {
      applyDocumentTheme(ctx.theme);
    }
    if (ctx.styles?.variables) {
      applyHostStyleVariables(ctx.styles.variables);
    }
  }

  canMessage(): boolean {
    if (this.bridge) return false;
    return Boolean(this.connected && this.app.getHostCapabilities()?.message);
  }

  canUpdateContext(): boolean {
    if (this.bridge) return false;
    return Boolean(this.connected && this.app.getHostCapabilities()?.updateModelContext);
  }

  private async acquireSlot(): Promise<void> {
    if (this.inFlight < MAX_CONCURRENT_CALLS) {
      this.inFlight += 1;
      return;
    }
    await new Promise<void>((resolve) => this.waitQueue.push(resolve));
    this.inFlight += 1;
  }

  private releaseSlot(): void {
    this.inFlight = Math.max(0, this.inFlight - 1);
    const next = this.waitQueue.shift();
    if (next) next();
  }

  async callTool<T = Record<string, unknown>>(
    name: string,
    args: Record<string, unknown> = {},
  ): Promise<T> {
    await this.acquireSlot();
    try {
      if (this.bridge) {
        let resp: Response;
        try {
          resp = await fetch(`${this.bridge.origin}/api/tool`, {
            method: 'POST',
            headers: {
              'Content-Type': 'application/json',
              'x-doc-viewer-token': this.bridge.token,
            },
            body: JSON.stringify({ name, args }),
          });
        } catch (err) {
          this.scheduleBridgeRecoveryReload();
          throw err;
        }
        if (resp.status === 401 || resp.status === 403) {
          this.scheduleBridgeRecoveryReload();
        }
        let data: { ok?: boolean; structuredContent?: T; isError?: boolean; errorText?: string } = {};
        try {
          data = (await resp.json()) as typeof data;
        } catch {
          throw new Error(`HTTP ${resp.status} calling ${name}`);
        }
        if (!resp.ok || data.isError || data.ok === false) {
          throw new Error(data.errorText || `Tool ${name} failed (HTTP ${resp.status})`);
        }
        return (data.structuredContent ?? {}) as T;
      }

      const result = await this.app.callServerTool({ name, arguments: args });
      const textBlock = result.content?.find(
        (c): c is { type: 'text'; text: string } => c.type === 'text',
      )?.text;

      if (result.isError) {
        throw new Error(textBlock || `Tool ${name} failed`);
      }
      if (result.structuredContent !== undefined) {
        return result.structuredContent as T;
      }
      if (textBlock) {
        return JSON.parse(textBlock) as T;
      }
      return {} as T;
    } finally {
      this.releaseSlot();
    }
  }

  async readBinaryFile(
    filePath: string,
    opts: ReadBinaryFileOptions = {},
  ): Promise<{ bytes: Uint8Array; isDraft: boolean }> {
    const useDraft = opts.useDraft ?? true;
    const signal = opts.signal;
    if (signal?.aborted) {
      throw new Error('Cancelled');
    }

    if (this.bridge) {
      let resp: Response;
      try {
        resp = await fetch(
          `${this.bridge.origin}/api/file?path=${encodeURIComponent(filePath)}&useDraft=${useDraft ? '1' : '0'}`,
          {
            method: 'GET',
            headers: { 'x-doc-viewer-token': this.bridge.token },
            cache: 'no-store',
            signal,
          },
        );
      } catch (err) {
        if (!signal?.aborted) {
          this.scheduleBridgeRecoveryReload();
        }
        throw err;
      }

      if (resp.ok) {
        const bytes = new Uint8Array(await resp.arrayBuffer());
        const isDraft = resp.headers.get('x-doc-viewer-draft') === '1';
        opts.onProgress?.(bytes.byteLength, opts.totalBytes || bytes.byteLength);
        return { bytes, isDraft };
      }

      if (resp.status === 401 || resp.status === 403) {
        this.scheduleBridgeRecoveryReload();
        throw new Error(`HTTP ${resp.status} reading ${filePath}`);
      }

      const contentType = resp.headers.get('content-type') || '';
      const canFallback =
        (resp.status === 404 || resp.status === 405) && contentType.includes('text/plain');
      if (!canFallback) {
        let errorText = `HTTP ${resp.status} reading ${filePath}`;
        if (contentType.includes('application/json')) {
          try {
            const data = (await resp.json()) as { errorText?: string };
            if (data.errorText) errorText = data.errorText;
          } catch {
            // Keep default HTTP error text
          }
        }
        throw new Error(errorText);
      }
    }

    const chunkSize = 384 * 1024;
    type ChunkRes = {
      base64: string;
      offset: number;
      bytesRead: number;
      totalSize: number;
      eof: boolean;
      isDraft?: boolean;
    };

    const first = await this.callTool<ChunkRes>('app_read_file_chunk', {
      path: filePath,
      offset: 0,
      length: chunkSize,
      useDraft,
    });
    if (signal?.aborted) {
      throw new Error('Cancelled');
    }

    let isDraft = Boolean(first.isDraft);
    const totalSize = first.totalSize || opts.totalBytes || 0;
    const firstBytes = first.bytesRead > 0 ? base64ToUint8Array(first.base64) : new Uint8Array(0);
    let loaded = firstBytes.byteLength;
    opts.onProgress?.(loaded, totalSize);

    if (first.eof || first.bytesRead === 0 || (totalSize > 0 && loaded >= totalSize)) {
      return { bytes: firstBytes, isDraft };
    }

    if (totalSize > loaded) {
      const offsets: number[] = [];
      for (let off = loaded; off < totalSize; off += chunkSize) {
        offsets.push(off);
      }
      const fetched: Array<Uint8Array | null> = new Array(offsets.length).fill(null);
      let cursor = 0;
      const concurrency = Math.min(4, offsets.length);
      const workers = Array.from({ length: concurrency }, async () => {
        while (true) {
          if (signal?.aborted) {
            throw new Error('Cancelled');
          }
          const idx = cursor++;
          if (idx >= offsets.length) break;
          const chunk = await this.callTool<ChunkRes>('app_read_file_chunk', {
            path: filePath,
            offset: offsets[idx],
            length: chunkSize,
            useDraft,
          });
          if (chunk.isDraft) isDraft = true;
          const part = chunk.bytesRead > 0 ? base64ToUint8Array(chunk.base64) : new Uint8Array(0);
          fetched[idx] = part;
          loaded += part.byteLength;
          opts.onProgress?.(loaded, totalSize);
        }
      });
      await Promise.all(workers);

      let actualTotal = firstBytes.byteLength;
      for (const p of fetched) {
        if (p) actualTotal += p.byteLength;
      }
      const combined = new Uint8Array(actualTotal);
      combined.set(firstBytes, 0);
      let pos = firstBytes.byteLength;
      for (const p of fetched) {
        if (p && p.byteLength > 0) {
          combined.set(p, pos);
          pos += p.byteLength;
        }
      }
      return { bytes: combined, isDraft };
    }

    const parts: Uint8Array[] = [firstBytes];
    let offset = loaded;
    while (true) {
      if (signal?.aborted) {
        throw new Error('Cancelled');
      }
      const chunk = await this.callTool<ChunkRes>('app_read_file_chunk', {
        path: filePath,
        offset,
        length: chunkSize,
        useDraft,
      });
      if (chunk.isDraft) isDraft = true;
      if (chunk.bytesRead > 0) {
        const part = base64ToUint8Array(chunk.base64);
        parts.push(part);
        offset += chunk.bytesRead;
        opts.onProgress?.(offset, chunk.totalSize || totalSize);
      }
      if (chunk.eof || chunk.bytesRead === 0) break;
    }
    const combined = new Uint8Array(offset);
    let pos = 0;
    for (const p of parts) {
      combined.set(p, pos);
      pos += p.byteLength;
    }
    return { bytes: combined, isDraft };
  }

  async attachContext(text: string): Promise<void> {
    if (!this.canUpdateContext()) {
      throw new Error('当前视图不支持附加对话上下文');
    }
    await this.app.updateModelContext({
      content: [{ type: 'text', text }],
    });
  }

  async sendMessage(text: string, contextText?: string): Promise<void> {
    if (!this.canMessage()) {
      throw new Error('当前视图（如全局侧边栏）不支持直接发送对话消息');
    }
    if (contextText && this.canUpdateContext()) {
      await this.app.updateModelContext({
        content: [{ type: 'text', text: contextText }],
      });
    }
    const res = await this.app.sendMessage({
      role: 'user',
      content: [{ type: 'text', text }],
    });
    if (res.isError) {
      throw new Error('宿主拒绝了消息发送');
    }
  }

  async openInNativeFileView(filePath: string): Promise<boolean> {
    if (!this.connected || this.bridge) return false;
    const normalized = filePath.replace(/\\/g, '/');
    const uri = normalized.startsWith('/')
      ? `file://${encodeURI(normalized)}`
      : `file:///${encodeURI(normalized)}`;
    try {
      const req = {
        method: 'com.google.antigravity/toggle-aux-pane',
        params: { tabType: 'fileView', uri },
      } as unknown as Parameters<App['request']>[0];
      const res = await this.app.request(
        req,
        z.object({ isError: z.boolean().optional() }).passthrough(),
      );
      return !(res as { isError?: boolean }).isError;
    } catch {
      return false;
    }
  }
}
