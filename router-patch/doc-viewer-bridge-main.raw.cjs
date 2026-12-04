'use strict';

const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');
const http = require('node:http');
const { spawn } = require('node:child_process');

const IPC_CHANNEL_GET_RUNTIME = 'agy-doc-viewer:get-runtime';
const IPC_CHANNEL_RESOLVE_PATH = 'agy-doc-viewer:resolve-path';
const STARTUP_TIMEOUT_MS = 4000;
const HEALTH_TIMEOUT_MS = 800;

let ownedBridgeChild = null;
let ownedBridgeDataDir = '';
let pendingStartPromise = null;
let quitHookAttached = false;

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
  if (/^antigravity-ide:\/\/file/i.test(cleaned)) {
    cleaned = 'file://' + cleaned.replace(/^antigravity-ide:\/\/file/i, '');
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
  }

  const post = splitPathAndLineRange(pathStr);
  return {
    filePath: post.pathPart || pathStr,
    lineStart: pre.lineStart || post.lineStart || null,
    lineEnd: pre.lineEnd || post.lineEnd || null,
  };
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
    const rawWs = typeof params.workspaceHint === 'string' ? params.workspaceHint.trim() : '';
    const wsPath = rawWs ? parseUriOrPath(rawWs).filePath : '';
    if (wsPath && !isBlockedUncPath(wsPath)) {
      candidate = path.resolve(wsPath, candidate);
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
    }
  } catch {}

  ipcMain.handle(IPC_CHANNEL_GET_RUNTIME, async () => {
    return getDocViewerRuntime({});
  });
  ipcMain.handle(IPC_CHANNEL_RESOLVE_PATH, async (_event, params) => {
    return resolveDocViewerPath(params && typeof params === 'object' ? params : {});
  });

  ensureWillQuitCleanupHook();
  global.__agyDocViewerIpcRegistered = true;
  return true;
}

module.exports = {
  IPC_CHANNEL_GET_RUNTIME,
  IPC_CHANNEL_RESOLVE_PATH,
  registerDocViewerBridgeIpc,
  getDocViewerRuntime,
  resolveDocViewerPath,
  isBlockedUncPath,
  parseUriOrPath,
  stopOwnedBridgeChild,
};
