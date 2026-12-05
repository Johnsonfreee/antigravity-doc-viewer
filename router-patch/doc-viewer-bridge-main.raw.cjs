'use strict';

const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');
const http = require('node:http');
const { spawn } = require('node:child_process');

const IPC_CHANNEL_GET_RUNTIME = 'agy-doc-viewer:get-runtime';
const IPC_CHANNEL_RESOLVE_PATH = 'agy-doc-viewer:resolve-path';
const IPC_CHANNEL_LOG_DIAG = 'agy-doc-viewer:log-diag';
const IPC_CHANNEL_OPEN_IN_VIEWER = 'agy-doc-viewer:open-in-viewer';
const IPC_CHANNEL_GET_STARTUP_POLICY = 'agy-doc-viewer:get-startup-policy';
const IPC_EVENT_CLEAN_STALE_TAB = 'agy-doc-viewer:clean-stale-tab';
const MAX_DIAG_ENTRIES = 30;
const STARTUP_TIMEOUT_MS = 4000;
const HEALTH_TIMEOUT_MS = 800;
const OPEN_PUSH_TIMEOUT_MS = 1500;
const RECOVERY_WINDOW_MS = 10000;
const MAX_RECOVERY_ATTEMPTS = 2;

let ownedBridgeChild = null;
let ownedBridgeDataDir = '';
let pendingStartPromise = null;
let quitHookAttached = false;
const trackedViewerWcs = new Map();
const recoveryStateByWc = new WeakMap();

function getDefaultDataDir() {
  return path.join(os.homedir(), '.gemini', 'antigravity', 'plugin_data', 'doc-viewer');
}

function getDefaultServerCjsPath() {
  return path.join(os.homedir(), '.gemini', 'config', 'plugins', 'doc-viewer', 'dist', 'server.cjs');
}

function isBlockedUncPath(rawInput) {
  if (!rawInput || typeof rawInput !== 'string') return false;
  let s = rawInput.trim();
  if (!s) return false;
  if (s.startsWith('@') && s.length > 1 && !s.startsWith('@/')) {
    s = s.slice(1).trim();
  }
  if ((s.startsWith('"') && s.endsWith('"')) || (s.startsWith("'") && s.endsWith("'"))) {
    s = s.slice(1, -1).trim();
  }
  if (/^file:\/\//i.test(s)) {
    const afterScheme = s.slice(7);
    if (!afterScheme.startsWith('/')) {
      const host = afterScheme.split(/[/?#\\]/)[0].toLowerCase();
      if (
        host &&
        host !== 'localhost' &&
        host !== '127.0.0.1' &&
        host !== '[::1]' &&
        host !== 'wsl.localhost' &&
        host !== 'wsl$' &&
        !/^[a-z]:$/i.test(host)
      ) {
        return true;
      }
    }
    try {
      s = decodeURIComponent(afterScheme);
    } catch {
      s = afterScheme;
    }
  }
  if (/^[\\/]{2}/.test(s)) {
    const rest = s.replace(/^[\\/]+/, '');
    if (/^[?.][\\/]/.test(rest)) {
      const inner = rest.slice(2).replace(/^[\\/]+/, '');
      if (/^[A-Za-z]:(?:[\\/]|$)/.test(inner)) {
        return false;
      }
      const uncMatch = inner.match(/^(?:global[\\/]+)*unc[\\/]+(.+)$/i);
      if (uncMatch) {
        const uncHost = uncMatch[1].split(/[\\/]/)[0].toLowerCase();
        return (
          uncHost !== 'localhost' &&
          uncHost !== '127.0.0.1' &&
          uncHost !== 'wsl.localhost' &&
          uncHost !== 'wsl$'
        );
      }
      return true;
    }
    const host = rest.split(/[\\/]/)[0].toLowerCase();
    return (
      host !== 'localhost' &&
      host !== '127.0.0.1' &&
      host !== 'wsl.localhost' &&
      host !== 'wsl$'
    );
  }
  return false;
}

function splitPathAndLineRange(rawInput) {
  let str = String(rawInput || '').trim();
  if (!str) return { pathPart: '', lineStart: null, lineEnd: null };
  let lineStart = null;
  let lineEnd = null;
  const hashMatch = /#L(\d+)(?:-L?(\d+))?$/i.exec(str);
  if (hashMatch) {
    lineStart = parseInt(hashMatch[1], 10);
    lineEnd = hashMatch[2] ? parseInt(hashMatch[2], 10) : null;
    str = str.slice(0, hashMatch.index);
  } else {
    const colonMatch = /:(\d+)(?:(?:-(\d+))|(?::\d+))?$/.exec(str);
    if (colonMatch && colonMatch.index > 2) {
      lineStart = parseInt(colonMatch[1], 10);
      lineEnd = colonMatch[2] ? parseInt(colonMatch[2], 10) : null;
      str = str.slice(0, colonMatch.index);
    }
  }
  return { pathPart: str, lineStart, lineEnd };
}

function parseUriOrPath(rawInput) {
  let cleaned = String(rawInput || '').trim();
  if (!cleaned) return { filePath: '', lineStart: null, lineEnd: null };
  if (cleaned.startsWith('@') && cleaned.length > 1 && !cleaned.startsWith('@/')) {
    cleaned = cleaned.slice(1).trim();
  }
  for (let i = 0; i < 2; i++) {
    if (
      cleaned.length >= 2 &&
      ((cleaned.startsWith('"') && cleaned.endsWith('"')) ||
        (cleaned.startsWith("'") && cleaned.endsWith("'")) ||
        (cleaned.startsWith('`') && cleaned.endsWith('`')))
    ) {
      cleaned = cleaned.slice(1, -1).trim();
    }
  }
  if (/^(?:antigravity|antigravity-ide|vscode|vscode-insiders):\/\/file/i.test(cleaned)) {
    cleaned = 'file://' + cleaned.replace(/^(?:antigravity|antigravity-ide|vscode|vscode-insiders):\/\/file/i, '');
  } else if (/^vscode-file:\/\/vscode-app/i.test(cleaned)) {
    cleaned = 'file://' + cleaned.replace(/^vscode-file:\/\/vscode-app/i, '');
  }

  const pre = splitPathAndLineRange(cleaned);
  let pathStr = pre.pathPart;
  if (/^file:\/\//i.test(pathStr)) {
    let rest = pathStr.replace(/^file:\/\//i, '');
    if (/^localhost\//i.test(rest)) {
      rest = rest.slice('localhost'.length);
    }
    try {
      rest = decodeURIComponent(rest);
    } catch {
      // Keep raw string if malformed %-encoding
    }
    if (/^\/[A-Za-z]:[\\/]/.test(rest)) {
      rest = rest.slice(1);
    }
    if (process.platform === 'win32' && /^[A-Za-z]:[\\/]/.test(rest)) {
      rest = rest.replace(/\//g, '\\');
    }
    pathStr = rest;
  } else {
    try {
      if (/%[0-9A-Fa-f]{2}/.test(pathStr)) {
        pathStr = decodeURIComponent(pathStr);
      }
    } catch {
      // Keep raw string if malformed %-encoding
    }
    if (/^\/[A-Za-z]:[\\/]/.test(pathStr)) {
      pathStr = pathStr.slice(1);
    }
    if (process.platform === 'win32' && /^[A-Za-z]:[\\/]/.test(pathStr)) {
      pathStr = pathStr.replace(/\//g, '\\');
    }
  }

  const post = splitPathAndLineRange(pathStr);
  let finalPath = post.pathPart || pathStr;
  const qIdx = finalPath.indexOf('?');
  if (qIdx > 3) {
    finalPath = finalPath.slice(0, qIdx);
  }
  return {
    filePath: finalPath,
    lineStart: pre.lineStart || post.lineStart || null,
    lineEnd: pre.lineEnd || post.lineEnd || null,
  };
}

function collectUniqueWorkspaceHints(params = {}) {
  const rawList = [];
  if (typeof params.workspaceHint === 'string' && params.workspaceHint.trim()) {
    rawList.push(params.workspaceHint.trim());
  }
  if (Array.isArray(params.workspaceHints)) {
    for (const item of params.workspaceHints) {
      if (typeof item === 'string' && item.trim()) {
        rawList.push(item.trim());
      }
    }
  }
  const seen = new Set();
  const out = [];
  for (const rawWs of rawList) {
    const wsPath = parseUriOrPath(rawWs).filePath;
    if (!wsPath || isBlockedUncPath(wsPath)) continue;
    const normWs = path.normalize(wsPath);
    const key = process.platform === 'win32' ? normWs.toLowerCase() : normWs;
    if (seen.has(key)) continue;
    seen.add(key);
    out.push(normWs);
  }
  return out;
}

function resolveDocViewerPath(params = {}) {
  const rawInput = typeof params.rawPath === 'string' ? params.rawPath : '';
  if (!rawInput.trim()) {
    return { ok: false, exists: false, absPath: '', lineStart: null, lineEnd: null };
  }
  if (isBlockedUncPath(rawInput)) {
    return { ok: false, blocked: true, exists: false, absPath: '', lineStart: null, lineEnd: null };
  }

  const parsed = parseUriOrPath(rawInput);
  let candidate = parsed.filePath;
  if (!candidate || isBlockedUncPath(candidate)) {
    return { ok: false, blocked: Boolean(candidate), exists: false, absPath: '', lineStart: null, lineEnd: null };
  }

  if (candidate === '~' || candidate.startsWith('~/') || candidate.startsWith('~\\')) {
    candidate = path.join(os.homedir(), candidate.slice(2));
  } else if (!path.isAbsolute(candidate)) {
    const hints = collectUniqueWorkspaceHints(params);
    if (hints.length > 0) {
      let firstNormalized = '';
      for (const wsPath of hints) {
        const resolvedCand = path.normalize(path.resolve(wsPath, candidate));
        if (isBlockedUncPath(resolvedCand)) {
          return { ok: false, blocked: true, exists: false, absPath: '', lineStart: null, lineEnd: null };
        }
        if (!firstNormalized) firstNormalized = resolvedCand;
        try {
          const st = fs.statSync(resolvedCand);
          if (st.isFile()) {
            return {
              ok: true,
              exists: true,
              absPath: resolvedCand,
              size: st.size,
              lineStart: parsed.lineStart,
              lineEnd: parsed.lineEnd,
            };
          }
        } catch {
          // Try next workspace hint
        }
      }
      return {
        ok: false,
        exists: false,
        absPath: firstNormalized || path.normalize(candidate),
        lineStart: parsed.lineStart,
        lineEnd: parsed.lineEnd,
      };
    }
  }

  const normalized = path.normalize(candidate);
  if (isBlockedUncPath(normalized)) {
    return { ok: false, blocked: true, exists: false, absPath: '', lineStart: null, lineEnd: null };
  }

  try {
    const st = fs.statSync(normalized);
    if (st.isFile()) {
      return {
        ok: true,
        exists: true,
        absPath: normalized,
        size: st.size,
        lineStart: parsed.lineStart,
        lineEnd: parsed.lineEnd,
      };
    }
  } catch {
    // Not found or inaccessible
  }

  return {
    ok: false,
    exists: false,
    absPath: normalized,
    lineStart: parsed.lineStart,
    lineEnd: parsed.lineEnd,
  };
}

function readValidRuntimeFile(dataDir) {
  const runtimePath = path.join(dataDir, 'runtime.json');
  try {
    const raw = fs.readFileSync(runtimePath, 'utf8');
    const parsed = JSON.parse(raw);
    if (!parsed || typeof parsed !== 'object') return null;
    if (typeof parsed.origin !== 'string' || !/^http:\/\/127\.0\.0\.1:\d{1,5}$/.test(parsed.origin)) {
      return null;
    }
    if (typeof parsed.token !== 'string' || !parsed.token.trim()) {
      return null;
    }
    const port = Number(parsed.port);
    if (!Number.isInteger(port) || port <= 0 || port > 65535) {
      return null;
    }
    return {
      pid: typeof parsed.pid === 'number' ? parsed.pid : 0,
      port,
      origin: parsed.origin,
      token: parsed.token,
      dataDir: typeof parsed.dataDir === 'string' ? parsed.dataDir : dataDir,
      startedAt: typeof parsed.startedAt === 'number' ? parsed.startedAt : 0,
    };
  } catch {
    return null;
  }
}

function probeBridgeHealth(runtime) {
  if (!runtime || !runtime.origin || !runtime.token) {
    return Promise.resolve(false);
  }
  return new Promise((resolve) => {
    let settled = false;
    const done = (ok) => {
      if (settled) return;
      settled = true;
      resolve(Boolean(ok));
    };

    try {
      const url = new URL('/health', runtime.origin);
      url.searchParams.set('token', runtime.token);
      if (url.hostname !== '127.0.0.1') {
        done(false);
        return;
      }

      const req = http.get(
        url,
        {
          headers: { 'x-doc-viewer-token': runtime.token },
          timeout: HEALTH_TIMEOUT_MS,
        },
        (res) => {
          const chunks = [];
          res.on('data', (chunk) => chunks.push(chunk));
          res.on('end', () => {
            if (res.statusCode !== 200) {
              done(false);
              return;
            }
            try {
              const data = JSON.parse(Buffer.concat(chunks).toString('utf8'));
              done(Boolean(data && data.ok === true));
            } catch {
              done(false);
            }
          });
          res.on('error', () => done(false));
        },
      );
      req.on('timeout', () => {
        try { req.destroy(); } catch {}
        done(false);
      });
      req.on('error', () => done(false));
    } catch {
      done(false);
    }
  });
}

function stopOwnedBridgeChild() {
  const child = ownedBridgeChild;
  ownedBridgeChild = null;
  ownedBridgeDataDir = '';
  if (!child || child.exitCode !== null || child.killed) return;
  try {
    child.kill('SIGTERM');
  } catch {
    try { child.kill(); } catch {}
  }
}

function ensureWillQuitCleanupHook() {
  if (quitHookAttached) return;
  quitHookAttached = true;
  try {
    const electron = require('electron');
    if (electron && electron.app && typeof electron.app.once === 'function') {
      electron.app.once('will-quit', stopOwnedBridgeChild);
    }
  } catch {
    // Non-Electron runtime (e.g. unit test)
  }
  process.once('exit', stopOwnedBridgeChild);
}

function spawnBridgeProcess(serverCjsPath, dataDir) {
  const args = [serverCjsPath, '--bridge-only', `--data-dir=${dataDir}`];
  const canUseProcessExecAsNode = Boolean(process.versions && process.versions.electron);

  return new Promise((resolve, reject) => {
    let settled = false;
    let triedElectronFallback = false;

    const trySpawn = (cmd, useElectronAsNode) => {
      let child;
      try {
        const env = useElectronAsNode
          ? { ...process.env, ELECTRON_RUN_AS_NODE: '1' }
          : { ...process.env };
        child = spawn(cmd, args, {
          detached: false,
          windowsHide: true,
          stdio: ['ignore', 'pipe', 'pipe'],
          env,
        });
      } catch (err) {
        if (!useElectronAsNode && !triedElectronFallback && canUseProcessExecAsNode) {
          triedElectronFallback = true;
          trySpawn(process.execPath, true);
          return;
        }
        if (!settled) {
          settled = true;
          reject(err);
        }
        return;
      }

      let stdoutBuf = '';
      let stderrBuf = '';
      const timer = setTimeout(() => {
        if (settled) return;
        settled = true;
        resolve(child);
      }, STARTUP_TIMEOUT_MS);

      child.stdout?.setEncoding?.('utf8');
      child.stdout?.on?.('data', (chunk) => {
        stdoutBuf += chunk;
        if (settled) return;
        const nl = stdoutBuf.indexOf('\n');
        if (nl !== -1) {
          const firstLine = stdoutBuf.slice(0, nl).trim();
          try {
            const msg = JSON.parse(firstLine);
            if (msg && msg.ready) {
              clearTimeout(timer);
              settled = true;
              resolve(child);
            }
          } catch {
            // Wait for valid JSON or runtime polling
          }
        }
      });

      child.stderr?.setEncoding?.('utf8');
      child.stderr?.on?.('data', (chunk) => {
        if (stderrBuf.length < 4096) stderrBuf += chunk;
      });

      child.once('error', (err) => {
        clearTimeout(timer);
        if (!useElectronAsNode && !triedElectronFallback && canUseProcessExecAsNode && err && err.code === 'ENOENT') {
          triedElectronFallback = true;
          trySpawn(process.execPath, true);
          return;
        }
        if (!settled) {
          settled = true;
          reject(err);
        }
      });

      child.once('exit', (code) => {
        clearTimeout(timer);
        if (ownedBridgeChild === child) {
          ownedBridgeChild = null;
          ownedBridgeDataDir = '';
        }
        if (!settled) {
          settled = true;
          reject(new Error(`Doc Viewer bridge exited early (code=${code}): ${stderrBuf.trim()}`));
        }
      });

      ownedBridgeChild = child;
      ownedBridgeDataDir = dataDir;
      ensureWillQuitCleanupHook();
    };

    trySpawn(canUseProcessExecAsNode ? 'node' : process.execPath, false);
  });
}

async function getDocViewerRuntime(opts = {}) {
  const dataDir = path.resolve(typeof opts.dataDir === 'string' && opts.dataDir.trim() ? opts.dataDir.trim() : getDefaultDataDir());
  const serverCjsPath = path.resolve(
    typeof opts.serverCjsPath === 'string' && opts.serverCjsPath.trim()
      ? opts.serverCjsPath.trim()
      : getDefaultServerCjsPath(),
  );

  const existing = readValidRuntimeFile(dataDir);
  if (existing && (await probeBridgeHealth(existing))) {
    return {
      ok: true,
      origin: existing.origin,
      token: existing.token,
      port: existing.port,
      pid: existing.pid,
      reused: true,
    };
  }

  if (!fs.existsSync(serverCjsPath)) {
    return {
      ok: false,
      error: `Doc Viewer server.cjs not found: ${serverCjsPath}`,
    };
  }

  if (pendingStartPromise && (!ownedBridgeDataDir || ownedBridgeDataDir === dataDir)) {
    return pendingStartPromise;
  }

  const runStart = async () => {
    const again = readValidRuntimeFile(dataDir);
    if (again && (await probeBridgeHealth(again))) {
      return {
        ok: true,
        origin: again.origin,
        token: again.token,
        port: again.port,
        pid: again.pid,
        reused: true,
      };
    }

    if (ownedBridgeChild && ownedBridgeChild.exitCode === null && ownedBridgeDataDir !== dataDir) {
      stopOwnedBridgeChild();
    }

    await spawnBridgeProcess(serverCjsPath, dataDir);
    const deadline = Date.now() + STARTUP_TIMEOUT_MS;
    while (Date.now() < deadline) {
      const info = readValidRuntimeFile(dataDir);
      if (info && (await probeBridgeHealth(info))) {
        return {
          ok: true,
          origin: info.origin,
          token: info.token,
          port: info.port,
          pid: info.pid,
          reused: false,
        };
      }
      await new Promise((r) => setTimeout(r, 60));
    }

    return { ok: false, error: 'Timed out waiting for Doc Viewer loopback bridge health check' };
  };

  pendingStartPromise = runStart().catch((err) => ({
    ok: false,
    error: err instanceof Error ? err.message : String(err),
  })).finally(() => {
    pendingStartPromise = null;
  });

  return pendingStartPromise;
}

function sanitizeDiagValue(val, depth = 0, seen = new WeakSet()) {
  if (val === null || val === undefined) return val;
  const t = typeof val;
  if (t === 'string') {
    const redacted = val.replace(/((?:dv_)?token=)[^&\s"']+/gi, '$1[redacted]');
    return redacted.length > 500 ? `${redacted.slice(0, 500)}…` : redacted;
  }
  if (t === 'number' || t === 'boolean') return val;
  if (t === 'bigint') return String(val);
  if (t !== 'object') return `[${t}]`;
  if (depth >= 5) return '[max-depth]';
  if (seen.has(val)) return '[circular]';
  seen.add(val);
  try {
    if (Array.isArray(val)) {
      return val.slice(0, 24).map((item) => sanitizeDiagValue(item, depth + 1, seen));
    }
    const out = {};
    let count = 0;
    for (const [k, v] of Object.entries(val)) {
      if (/token/i.test(k)) continue;
      if (count++ >= 32) break;
      out[k] = sanitizeDiagValue(v, depth + 1, seen);
    }
    return out;
  } finally {
    seen.delete(val);
  }
}

function appendDiagEntry(entry, opts = {}) {
  try {
    const dataDir = path.resolve(
      typeof opts.dataDir === 'string' && opts.dataDir.trim() ? opts.dataDir.trim() : getDefaultDataDir(),
    );
    const diagPath = path.join(dataDir, 'router-diag.json');
    let list = [];
    try {
      if (fs.existsSync(diagPath)) {
        const parsed = JSON.parse(fs.readFileSync(diagPath, 'utf8'));
        if (Array.isArray(parsed)) list = parsed;
      }
    } catch {
      list = [];
    }

    const baseObj =
      entry && typeof entry === 'object' && !Array.isArray(entry)
        ? sanitizeDiagValue(entry, 0)
        : { value: sanitizeDiagValue(entry, 0) };
    const record = {
      ...(baseObj && typeof baseObj === 'object' ? baseObj : {}),
      ts: new Date().toISOString(),
    };
    let encoded = JSON.stringify(record);
    if (encoded.length > 4096) {
      record.truncated = true;
      for (const dropKey of ['ancestors', 'fiberKeys', 'roots']) {
        if (dropKey in record) delete record[dropKey];
        encoded = JSON.stringify(record);
        if (encoded.length <= 4096) break;
      }
    }

    list.push(record);
    if (list.length > MAX_DIAG_ENTRIES) {
      list = list.slice(list.length - MAX_DIAG_ENTRIES);
    }

    fs.mkdirSync(dataDir, { recursive: true });
    const serialized = JSON.stringify(list, null, 2);
    const tmpPath = `${diagPath}.${process.pid}.${Date.now()}.tmp`;
    try {
      fs.writeFileSync(tmpPath, serialized, 'utf8');
      fs.renameSync(tmpPath, diagPath);
    } catch {
      try { fs.unlinkSync(tmpPath); } catch {}
      fs.writeFileSync(diagPath, serialized, 'utf8');
    }
    return { ok: true, count: list.length };
  } catch {
    return { ok: false };
  }
}

function postOpenToBridge(runtime, payload) {
  if (!runtime || !runtime.origin || !runtime.token) {
    return Promise.resolve({ ok: false, delivered: false, clients: 0 });
  }
  return new Promise((resolve) => {
    let settled = false;
    const done = (res) => {
      if (settled) return;
      settled = true;
      resolve(res);
    };

    try {
      const url = new URL('/api/open', runtime.origin);
      if (url.hostname !== '127.0.0.1') {
        done({ ok: false, delivered: false, clients: 0 });
        return;
      }
      const bodyStr = JSON.stringify(payload || {});
      const req = http.request(
        url,
        {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json',
            'x-doc-viewer-token': runtime.token,
            'Content-Length': Buffer.byteLength(bodyStr, 'utf8'),
          },
          timeout: OPEN_PUSH_TIMEOUT_MS,
        },
        (res) => {
          const chunks = [];
          res.on('data', (chunk) => chunks.push(chunk));
          res.on('end', () => {
            if (res.statusCode !== 200) {
              done({ ok: false, delivered: false, clients: 0 });
              return;
            }
            try {
              const parsed = JSON.parse(Buffer.concat(chunks).toString('utf8'));
              done({
                ok: Boolean(parsed && parsed.ok),
                delivered: Boolean(parsed && parsed.delivered),
                clients: Number(parsed && parsed.clients) || 0,
              });
            } catch {
              done({ ok: false, delivered: false, clients: 0 });
            }
          });
          res.on('error', () => done({ ok: false, delivered: false, clients: 0 }));
        },
      );
      req.on('timeout', () => {
        try { req.destroy(); } catch {}
        done({ ok: false, delivered: false, clients: 0 });
      });
      req.on('error', () => done({ ok: false, delivered: false, clients: 0 }));
      req.end(bodyStr);
    } catch {
      done({ ok: false, delivered: false, clients: 0 });
    }
  });
}

async function openInDocViewerBridge(params = {}) {
  const rawPath = typeof params.path === 'string' ? params.path.trim() : '';
  if (!rawPath) {
    return { ok: false, delivered: false, clients: 0 };
  }
  const dataDir = path.resolve(
    typeof params.dataDir === 'string' && params.dataDir.trim() ? params.dataDir.trim() : getDefaultDataDir(),
  );
  const hasExplicitRuntime =
    typeof params.origin === 'string' &&
    /^http:\/\/127\.0\.0\.1:\d{1,5}$/.test(params.origin) &&
    typeof params.token === 'string' &&
    params.token.trim().length > 0;
  const runtime = hasExplicitRuntime
    ? { origin: params.origin, token: params.token.trim() }
    : readValidRuntimeFile(dataDir);
  if (!runtime) {
    return { ok: false, delivered: false, clients: 0 };
  }
  const payload = { path: rawPath };
  if (typeof params.page === 'number' && Number.isFinite(params.page) && params.page >= 1) {
    payload.page = Math.floor(params.page);
  }
  if (typeof params.sheet === 'string' && params.sheet.trim()) {
    payload.sheet = params.sheet.trim();
  }
  if (params.theme === 'light' || params.theme === 'dark') {
    payload.theme = params.theme;
  }
  if (typeof params.scope === 'string' && params.scope.trim()) {
    payload.scope = params.scope.trim();
  }
  const pushRes = await postOpenToBridge(runtime, payload);
  if (pushRes && pushRes.delivered) {
    return pushRes;
  }

  if (payload.scope && trackedViewerWcs.size > 0) {
    for (const [wc, info] of trackedViewerWcs.entries()) {
      if (!wc || wc.isDestroyed?.()) {
        trackedViewerWcs.delete(wc);
        continue;
      }
      if (!info || info.scope !== payload.scope) continue;
      const curUrl = typeof wc.getURL === 'function' ? String(wc.getURL() || info.url || '') : String(info.url || '');
      const parsed = parseStaleViewerUrl(curUrl);
      const needsRevive = Boolean(info.stale) || !parsed || !isUrlMatchingRuntime(parsed, runtime);
      if (needsRevive && typeof wc.loadURL === 'function') {
        try {
          const freshUrl = new URL('/viewer', runtime.origin);
          freshUrl.searchParams.set('dv_token', runtime.token);
          freshUrl.searchParams.set('dv_path', payload.path);
          if (payload.page) freshUrl.searchParams.set('dv_page', String(payload.page));
          if (payload.sheet) freshUrl.searchParams.set('dv_sheet', payload.sheet);
          if (payload.theme) freshUrl.searchParams.set('dv_theme', payload.theme);
          freshUrl.searchParams.set('dv_scope', payload.scope);
          const freshUrlStr = freshUrl.toString();
          trackedViewerWcs.set(wc, { scope: payload.scope, url: freshUrlStr, stale: false });
          wc.loadURL(freshUrlStr);
          return { ok: true, delivered: true, clients: pushRes?.clients || 0, revived: true };
        } catch {
          // Fall back to pushRes
        }
      }
    }
  }

  return pushRes;
}

function parseStaleViewerUrl(rawUrl) {
  if (!rawUrl || typeof rawUrl !== 'string') return null;
  let u;
  try {
    u = new URL(rawUrl);
  } catch {
    return null;
  }
  if (u.protocol !== 'http:') return null;
  if (u.hostname !== '127.0.0.1' && u.hostname !== 'localhost') return null;
  if (u.pathname !== '/viewer') return null;
  const token = (u.searchParams.get('dv_token') || '').trim();
  if (!token) return null;
  const hasPath = Boolean((u.searchParams.get('dv_path') || '').trim());
  const hasScope = Boolean((u.searchParams.get('dv_scope') || '').trim());
  const hasRestored = u.searchParams.get('dv_restored') === '1';
  if (!hasPath && !hasScope && !hasRestored) return null;
  return u;
}

function isUrlMatchingRuntime(parsedUrl, runtime) {
  if (!parsedUrl || !runtime || !runtime.origin || !runtime.token) return false;
  const parsedOrigin = `${parsedUrl.protocol}//${parsedUrl.host}`;
  const urlToken = (parsedUrl.searchParams.get('dv_token') || '').trim();
  return parsedOrigin === runtime.origin && urlToken === runtime.token;
}

function buildRecoveredViewerUrl(rawUrl, runtime, opts = {}) {
  const parsed = rawUrl instanceof URL ? new URL(rawUrl.toString()) : parseStaleViewerUrl(rawUrl);
  if (!parsed || !runtime || !runtime.origin || !runtime.token) return '';
  const targetBase = new URL(runtime.origin);
  parsed.protocol = targetBase.protocol;
  parsed.hostname = targetBase.hostname;
  parsed.port = targetBase.port;
  parsed.searchParams.set('dv_token', runtime.token);
  if (opts.markRestored !== false) {
    parsed.searchParams.set('dv_restored', '1');
  }
  return parsed.toString();
}

function buildCleanedTabNoticeUrl(theme) {
  const isLight = theme === 'light';
  const bg = isLight ? '#f8fafc' : '#0f172a';
  const fg = isLight ? '#334155' : '#e2e8f0';
  const sub = isLight ? '#64748b' : '#94a3b8';
  const html = `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>Doc Viewer</title><style>body{margin:0;height:100vh;display:flex;align-items:center;justify-content:center;font-family:system-ui,-apple-system,sans-serif;background:${bg};color:${fg}}.box{padding:18px 22px;text-align:center;max-width:340px}.t{font-size:14px;font-weight:600;margin-bottom:6px}.s{font-size:12px;color:${sub};line-height:1.5}</style></head><body><div class="box"><div class="t">已清理失效的文档标签</div><div class="s">由于重启后旧会话连接已失效，按设置已自动清理该标签页；可在对话中重新点击文档打开。</div></div></body></html>`;
  return `data:text/html;charset=utf-8,${encodeURIComponent(html)}`;
}

function readRestartBehavior(dataDir = getDefaultDataDir()) {
  try {
    const resolvedDir = path.resolve(
      typeof dataDir === 'string' && dataDir.trim() ? dataDir.trim() : getDefaultDataDir(),
    );
    const statePath = path.join(resolvedDir, 'state.json');
    if (!fs.existsSync(statePath)) return 'restore';
    const parsed = JSON.parse(fs.readFileSync(statePath, 'utf8'));
    return parsed && parsed.settings && parsed.settings.restartBehavior === 'clean' ? 'clean' : 'restore';
  } catch {
    return 'restore';
  }
}

function getStartupPolicy(opts = {}) {
  const dataDir = path.resolve(
    typeof opts.dataDir === 'string' && opts.dataDir.trim() ? opts.dataDir.trim() : getDefaultDataDir(),
  );
  return {
    ok: true,
    restartBehavior: readRestartBehavior(dataDir),
    runtime: readValidRuntimeFile(dataDir),
  };
}

function defaultNotifyCleanStaleTab(electronMod, payload) {
  try {
    const allWcs = electronMod?.webContents?.getAllWebContents?.();
    if (!Array.isArray(allWcs)) return;
    for (const targetWc of allWcs) {
      try {
        if (!targetWc || targetWc.isDestroyed?.()) continue;
        const targetUrl = String(targetWc.getURL?.() || '');
        if (parseStaleViewerUrl(targetUrl)) continue;
        targetWc.send?.(IPC_EVENT_CLEAN_STALE_TAB, payload);
      } catch {
        // Ignore individual send failures
      }
    }
  } catch {
    // Ignore non-Electron environment
  }
}

function attachViewerRecoveryToWebContents(wc, deps = {}) {
  if (!wc || typeof wc.on !== 'function') return false;
  if (wc.__agyDvRecoveryAttached) return false;
  wc.__agyDvRecoveryAttached = true;

  const dataDir = path.resolve(
    typeof deps.dataDir === 'string' && deps.dataDir.trim() ? deps.dataDir.trim() : getDefaultDataDir(),
  );
  const getRuntimeFn =
    typeof deps.getRuntime === 'function' ? deps.getRuntime : () => getDocViewerRuntime({ dataDir });
  const readRuntimeFn =
    typeof deps.readRuntime === 'function' ? deps.readRuntime : () => readValidRuntimeFile(dataDir);
  const readBehaviorFn =
    typeof deps.readBehavior === 'function' ? deps.readBehavior : () => readRestartBehavior(dataDir);
  const logDiagFn =
    typeof deps.logDiag === 'function'
      ? deps.logDiag
      : (entry) => appendDiagEntry(entry, { dataDir });
  const notifyCleanFn =
    typeof deps.notifyClean === 'function'
      ? deps.notifyClean
      : (payload) => {
          let elec = deps.electron;
          if (!elec) {
            try { elec = require('electron'); } catch {}
          }
          defaultNotifyCleanStaleTab(elec, payload);
        };

  const getRecoveryState = () => {
    let rec = recoveryStateByWc.get(wc);
    if (!rec) {
      rec = { attempts: 0, windowStart: 0, inFlight: false };
      recoveryStateByWc.set(wc, rec);
    }
    return rec;
  };

  const handleStaleViewer = async (staleUrl, trigger) => {
    const parsed = parseStaleViewerUrl(staleUrl);
    if (!parsed) return;
    const scope = (parsed.searchParams.get('dv_scope') || '').trim();
    const theme = parsed.searchParams.get('dv_theme') === 'light' ? 'light' : 'dark';
    trackedViewerWcs.set(wc, { scope, url: staleUrl, stale: true });

    const behavior = readBehaviorFn(dataDir);
    if (behavior === 'clean') {
      const noticeUrl = buildCleanedTabNoticeUrl(theme);
      const applyClean = () => {
        try {
          if (wc.isDestroyed?.()) return;
          if (trigger === 'stale_navigation') {
            wc.stop?.();
          }
          trackedViewerWcs.delete(wc);
          wc.loadURL?.(noticeUrl);
        } catch {}
      };
      if (trigger === 'stale_navigation') {
        setImmediate(applyClean);
      } else {
        applyClean();
      }
      notifyCleanFn({ scope, url: staleUrl, reason: trigger });
      logDiagFn({
        event: 'viewer_stale_cleaned',
        trigger,
        scope,
        url: String(staleUrl).slice(0, 260),
      });
      return;
    }

    const rec = getRecoveryState();
    if (rec.inFlight) return;

    const now = Date.now();
    if (!rec.windowStart || now - rec.windowStart > RECOVERY_WINDOW_MS) {
      rec.windowStart = now;
      rec.attempts = 0;
    }
    if (rec.attempts >= MAX_RECOVERY_ATTEMPTS) {
      logDiagFn({
        event: 'viewer_recover_failed',
        reason: 'max_attempts_exceeded',
        trigger,
        scope,
        url: String(staleUrl).slice(0, 260),
      });
      return;
    }

    rec.attempts += 1;
    rec.inFlight = true;

    try {
      if (trigger === 'stale_navigation') {
        await new Promise((resolve) => {
          setImmediate(() => {
            try {
              if (!wc.isDestroyed?.()) {
                wc.stop?.();
              }
            } catch {}
            resolve();
          });
        });
      }
      const rt = await getRuntimeFn({ dataDir });
      if (!rt || !rt.ok || !rt.origin || !rt.token) {
        logDiagFn({
          event: 'viewer_recover_failed',
          reason: rt?.error || 'runtime_unavailable',
          trigger,
          scope,
          url: String(staleUrl).slice(0, 260),
        });
        return;
      }
      if (wc.isDestroyed?.()) return;
      const recoveredUrl = buildRecoveredViewerUrl(parsed, rt, { markRestored: true });
      if (!recoveredUrl) return;
      trackedViewerWcs.set(wc, { scope, url: recoveredUrl, stale: false });
      rec.inFlight = false;
      wc.loadURL?.(recoveredUrl);
      logDiagFn({
        event: 'viewer_recovered',
        trigger,
        scope,
        reused: Boolean(rt.reused),
        recoveredUrl: String(recoveredUrl).slice(0, 260),
      });
    } catch (err) {
      logDiagFn({
        event: 'viewer_recover_failed',
        reason: err instanceof Error ? err.message : String(err),
        trigger,
        scope,
        url: String(staleUrl).slice(0, 260),
      });
    } finally {
      rec.inFlight = false;
    }
  };

  wc.on('did-start-navigation', (ev, urlArg, isInPlaceArg, isMainFrameArg) => {
    let navUrl = typeof urlArg === 'string' ? urlArg : '';
    let inPlace = Boolean(isInPlaceArg);
    let mainFrame = typeof isMainFrameArg === 'boolean' ? isMainFrameArg : true;
    if (ev && typeof ev === 'object') {
      if (typeof ev.url === 'string') navUrl = ev.url;
      if (typeof ev.isInPlace === 'boolean') inPlace = ev.isInPlace;
      if (typeof ev.isMainFrame === 'boolean') mainFrame = ev.isMainFrame;
    }
    if (!mainFrame || inPlace) return;
    const parsed = parseStaleViewerUrl(navUrl);
    if (!parsed) return;
    const scope = (parsed.searchParams.get('dv_scope') || '').trim();
    const curRuntime = readRuntimeFn(dataDir);
    const matching = isUrlMatchingRuntime(parsed, curRuntime);
    trackedViewerWcs.set(wc, { scope, url: navUrl, stale: !matching });
    if (!matching) {
      void handleStaleViewer(navUrl, 'stale_navigation');
    }
  });

  wc.on('did-fail-load', (ev, errorCodeArg, _errorDescArg, validatedUrlArg, isMainFrameArg) => {
    const errCode = typeof errorCodeArg === 'number' ? errorCodeArg : Number(ev?.errorCode ?? 0);
    const mainFrame =
      typeof isMainFrameArg === 'boolean'
        ? isMainFrameArg
        : typeof ev?.isMainFrame === 'boolean'
          ? ev.isMainFrame
          : true;
    if (!mainFrame || errCode === -3) return;
    const failUrl =
      (typeof validatedUrlArg === 'string' && validatedUrlArg) ||
      String(ev?.validatedURL || '') ||
      String(wc.getURL?.() || '') ||
      String(trackedViewerWcs.get(wc)?.url || '');
    if (!parseStaleViewerUrl(failUrl)) return;
    void handleStaleViewer(failUrl, `did_fail_load:${errCode}`);
  });

  wc.on('did-navigate', (ev, urlArg, httpCodeArg) => {
    const navUrl = typeof urlArg === 'string' && urlArg ? urlArg : String(ev?.url || '');
    const status = typeof httpCodeArg === 'number' ? httpCodeArg : Number(ev?.httpResponseCode ?? 0);
    const parsed = parseStaleViewerUrl(navUrl);
    if (!parsed) return;
    const scope = (parsed.searchParams.get('dv_scope') || '').trim();
    if (status === 401 || status === 403) {
      trackedViewerWcs.set(wc, { scope, url: navUrl, stale: true });
      void handleStaleViewer(navUrl, `http_${status}`);
    } else {
      const curRuntime = readRuntimeFn(dataDir);
      trackedViewerWcs.set(wc, { scope, url: navUrl, stale: !isUrlMatchingRuntime(parsed, curRuntime) });
    }
  });

  wc.on('destroyed', () => {
    trackedViewerWcs.delete(wc);
  });

  return true;
}

function installViewerRecoveryHook(electronOverride) {
  if (global.__agyDocViewerRecoveryHookInstalled) return true;
  let electron = electronOverride;
  if (!electron) {
    try {
      electron = require('electron');
    } catch {
      return false;
    }
  }
  const app = electron && electron.app;
  if (!app || typeof app.on !== 'function') return false;

  app.on('web-contents-created', (_ev, wc) => {
    attachViewerRecoveryToWebContents(wc, { electron });
  });
  try {
    const existing = electron.webContents?.getAllWebContents?.();
    if (Array.isArray(existing)) {
      for (const wc of existing) {
        attachViewerRecoveryToWebContents(wc, { electron });
      }
    }
  } catch {}

  global.__agyDocViewerRecoveryHookInstalled = true;
  return true;
}

function registerDocViewerBridgeIpc() {
  if (global.__agyDocViewerIpcRegistered) return true;
  let electron;
  try {
    electron = require('electron');
  } catch {
    return false;
  }
  const ipcMain = electron && electron.ipcMain;
  if (!ipcMain || typeof ipcMain.handle !== 'function') {
    return false;
  }

  try {
    if (typeof ipcMain.removeHandler === 'function') {
      ipcMain.removeHandler(IPC_CHANNEL_GET_RUNTIME);
      ipcMain.removeHandler(IPC_CHANNEL_RESOLVE_PATH);
      ipcMain.removeHandler(IPC_CHANNEL_LOG_DIAG);
      ipcMain.removeHandler(IPC_CHANNEL_OPEN_IN_VIEWER);
      ipcMain.removeHandler(IPC_CHANNEL_GET_STARTUP_POLICY);
    }
  } catch {}

  ipcMain.handle(IPC_CHANNEL_GET_RUNTIME, async () => {
    return getDocViewerRuntime({});
  });
  ipcMain.handle(IPC_CHANNEL_RESOLVE_PATH, async (_event, params) => {
    return resolveDocViewerPath(params && typeof params === 'object' ? params : {});
  });
  ipcMain.handle(IPC_CHANNEL_LOG_DIAG, async (_event, entry) => {
    return appendDiagEntry(entry && typeof entry === 'object' ? entry : { value: entry }, {});
  });
  ipcMain.handle(IPC_CHANNEL_OPEN_IN_VIEWER, async (_event, params) => {
    return openInDocViewerBridge(params && typeof params === 'object' ? params : {});
  });
  ipcMain.handle(IPC_CHANNEL_GET_STARTUP_POLICY, async () => {
    return getStartupPolicy({});
  });

  installViewerRecoveryHook(electron);
  ensureWillQuitCleanupHook();
  global.__agyDocViewerIpcRegistered = true;
  return true;
}

module.exports = {
  IPC_CHANNEL_GET_RUNTIME,
  IPC_CHANNEL_RESOLVE_PATH,
  IPC_CHANNEL_LOG_DIAG,
  IPC_CHANNEL_OPEN_IN_VIEWER,
  IPC_CHANNEL_GET_STARTUP_POLICY,
  IPC_EVENT_CLEAN_STALE_TAB,
  registerDocViewerBridgeIpc,
  installViewerRecoveryHook,
  attachViewerRecoveryToWebContents,
  getDocViewerRuntime,
  resolveDocViewerPath,
  appendDiagEntry,
  openInDocViewerBridge,
  getStartupPolicy,
  readRestartBehavior,
  parseStaleViewerUrl,
  buildRecoveredViewerUrl,
  buildCleanedTabNoticeUrl,
  isBlockedUncPath,
  parseUriOrPath,
  stopOwnedBridgeChild,
};
