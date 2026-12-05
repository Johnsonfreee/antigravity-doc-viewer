#!/usr/bin/env node
/**
 * Antigravity Doc Viewer Click-Interception & Aux-Pane Router Installer (Standalone & Idempotent)
 * 独立于汉化补丁的 Doc Viewer 文档自动跳转拦截器，支持与 antigravity-zh-patch 任意顺序共存
 */

import fs from 'fs';
import path from 'path';
import os from 'os';
import crypto from 'crypto';
import { execSync, spawn } from 'child_process';
import { fileURLToPath } from 'url';
import {
  resolveAntigravityPaths,
  resolveAntigravityExecutable,
  resolveAsarPrefix,
  inspectAsarEntry,
} from './locate-antigravity.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rawArgs = process.argv.slice(2);
const flagSet = new Set(['--if-needed', '--check-only', '--quiet', '--kill', '--launch', '--force']);
const checkOnly = rawArgs.includes('--check-only');
const ifNeeded = rawArgs.includes('--if-needed') && !rawArgs.includes('--force');
const quiet = rawArgs.includes('--quiet');
const killIfRunning = rawArgs.includes('--kill');
const launchAfter = rawArgs.includes('--launch');

let launchArgsStr = '';
const dirArgs = [];
for (let i = 0; i < rawArgs.length; i++) {
  const arg = rawArgs[i];
  if (arg === '--launch-args' && i + 1 < rawArgs.length) {
    launchArgsStr = rawArgs[++i];
  } else if (arg.startsWith('--launch-args=')) {
    launchArgsStr = arg.slice('--launch-args='.length);
  } else if (!flagSet.has(arg)) {
    dirArgs.push(arg);
  }
}

function splitCliArgs(str) {
  if (!str) return [];
  const matches = str.match(/"([^"]*)"|'([^']*)'|\S+/g) || [];
  return matches.map((m) =>
    ((m.startsWith('"') && m.endsWith('"')) || (m.startsWith("'") && m.endsWith("'"))) ? m.slice(1, -1) : m,
  );
}

const { installDir: INSTALL_DIR, asarPath: ASAR_PATH, origPath: ORIG_PATH } = resolveAntigravityPaths(dirArgs);
const ASAR_CMD = resolveAsarPrefix(__dirname);

const log = (...args) => { if (!quiet) console.log(...args); };

function launchAntigravityApp() {
  if (!launchAfter) return;
  const exePath = resolveAntigravityExecutable(INSTALL_DIR);
  if (!exePath) {
    console.warn('[警告] 未找到可启动的 Antigravity 可执行文件。');
    return;
  }
  const child = spawn(exePath, splitCliArgs(launchArgsStr), {
    detached: true,
    stdio: 'ignore',
    windowsHide: false,
  });
  child.unref();
}

function sleepMs(ms) {
  const until = Date.now() + ms;
  while (Date.now() < until) {}
}

function killAntigravityIfRunning() {
  if (!killIfRunning || process.platform !== 'win32') return;
  try {
    const isRunning = () => /Antigravity\.exe/i.test(
      execSync('tasklist /fi "imagename eq Antigravity.exe"', {
        encoding: 'utf8',
        stdio: ['ignore', 'pipe', 'ignore'],
      }),
    );
    if (isRunning()) {
      log('[提示] 检测到 Antigravity 正在运行，正在关闭以更新 Doc Viewer 路由补丁...');
      execSync('taskkill /f /im Antigravity.exe', { stdio: 'ignore' });
      for (let i = 0; i < 24; i++) {
        sleepMs(250);
        if (!isRunning()) break;
      }
    }
  } catch (e) {}
}

function readRawPayload(filename) {
  const raw = fs.readFileSync(path.join(__dirname, filename), 'utf8').replace(/\r\n/g, '\n');
  return raw.endsWith('\n') ? raw : raw + '\n';
}

const DOC_VIEWER_ROUTER_CONTENT = readRawPayload('doc-viewer-router.raw.cjs');
const DOC_VIEWER_BRIDGE_MAIN_CONTENT = readRawPayload('doc-viewer-bridge-main.raw.cjs');
const DOC_VIEWER_ROUTER_EXEC = DOC_VIEWER_ROUTER_CONTENT.replace(/\n$/, '');
const EXPECTED_ROUTER_HASH = crypto.createHash('sha256').update(DOC_VIEWER_ROUTER_CONTENT, 'utf8').digest('hex');
const EXPECTED_BRIDGE_MAIN_HASH = crypto.createHash('sha256').update(DOC_VIEWER_BRIDGE_MAIN_CONTENT, 'utf8').digest('hex');

if (!fs.existsSync(ASAR_PATH)) {
  console.error('[错误] 未找到 app.asar: ' + ASAR_PATH);
  process.exit(1);
}

const isAsarUpToDate = () => {
  const routerEntry = inspectAsarEntry(ASAR_PATH, ['dist', 'docViewerRouter.js']);
  const bridgeEntry = inspectAsarEntry(ASAR_PATH, ['dist', 'docViewerBridgeMain.js']);
  return Boolean(
    routerEntry && routerEntry.sha256 === EXPECTED_ROUTER_HASH &&
    bridgeEntry && bridgeEntry.sha256 === EXPECTED_BRIDGE_MAIN_HASH,
  );
};

if (checkOnly) {
  process.exit(isAsarUpToDate() ? 0 : 2);
}

if (ifNeeded && isAsarUpToDate()) {
  log('✓ 检测到当前 app.asar 已是最新 Doc Viewer 文档路由版本，跳过重复注入。');
  launchAntigravityApp();
  process.exit(0);
}

const sharedLockPath = path.join(os.tmpdir(), 'agy-asar-patch.lock');
const legacyLockPaths = [
  path.join(os.tmpdir(), 'agy-zh-patch.lock'),
  path.join(os.tmpdir(), 'agy-doc-viewer-router.lock'),
];
let lockAcquired = false;
const releaseLock = () => {
  if (!lockAcquired) return;
  lockAcquired = false;
  try { fs.unlinkSync(sharedLockPath); } catch {}
};

function isActiveLockFile(p) {
  try {
    if (!fs.existsSync(p)) return false;
    const stat = fs.statSync(p);
    if (Date.now() - stat.mtimeMs >= 120000) {
      try { fs.unlinkSync(p); } catch {}
      return false;
    }
    return true;
  } catch {
    return false;
  }
}

function acquireSharedAsarLock() {
  const deadline = Date.now() + 60000;
  let logged = false;
  while (true) {
    const legacyBusy = legacyLockPaths.some((p) => isActiveLockFile(p));
    if (!legacyBusy) {
      try {
        const fd = fs.openSync(sharedLockPath, 'wx');
        try { fs.writeFileSync(fd, `${process.pid}\n`, 'utf8'); } finally { try { fs.closeSync(fd); } catch {} }
        lockAcquired = true;
        return true;
      } catch (err) {
        if (err && err.code !== 'EEXIST') return false;
        isActiveLockFile(sharedLockPath);
      }
    }
    if (Date.now() >= deadline) break;
    if (!logged) {
      log('[提示] 检测到另一个 Antigravity 补丁进程正在执行，等待完成...');
      logged = true;
    }
    sleepMs(250);
  }
  return false;
}

acquireSharedAsarLock();
process.on('exit', releaseLock);
if (ifNeeded && isAsarUpToDate()) {
  releaseLock();
  launchAntigravityApp();
  process.exit(0);
}

log('=== Doc Viewer 文档自动跳转路由补丁安装程序 (独立幂等版) ===');
log('安装目录:', INSTALL_DIR);

killAntigravityIfRunning();

// 1. 备份原版 app.asar（兼容与汉化等其它补丁任意顺序安装，绝不覆盖纯净原版备份）
const hasAnyKnownPatch = Boolean(
  inspectAsarEntry(ASAR_PATH, ['dist', 'i18nZh.js']) ||
  inspectAsarEntry(ASAR_PATH, ['dist', 'docViewerRouter.js']) ||
  inspectAsarEntry(ASAR_PATH, ['dist', 'docViewerBridgeMain.js']),
);

if (!fs.existsSync(ORIG_PATH)) {
  if (!hasAnyKnownPatch) {
    log('[1/6] 正在备份原版 app.asar 到 app.asar.orig ...');
    fs.copyFileSync(ASAR_PATH, ORIG_PATH);
    log('      备份完成: ' + ORIG_PATH);
  } else {
    log('[1/6] 检测到 app.asar 已含其他补丁且缺少 app.asar.orig，跳过生成污染备份。');
  }
} else if (!hasAnyKnownPatch) {
  log('[1/6] 检测到官方 app.asar 已更新，正在刷新 app.asar.orig 备份...');
  fs.copyFileSync(ASAR_PATH, ORIG_PATH);
  log('      原版备份已刷新: ' + ORIG_PATH);
} else {
  log('[1/6] 检测到已有备份 app.asar.orig，保留原始备份。');
}

// 2. 提取 app.asar 到临时目录
const tempDir = fs.mkdtempSync(path.join(os.tmpdir(), 'agy-dv-router-'));
try {
  log('[2/6] 正在提取 app.asar 到临时工作区: ' + tempDir);
  execSync(`${ASAR_CMD} extract "${ASAR_PATH}" "${tempDir}"`, { stdio: quiet ? 'ignore' : 'inherit' });

  // 3. 写入 dist/docViewerRouter.js 与 dist/docViewerBridgeMain.js
  log('[3/6] 正在写入 dist/docViewerRouter.js 与 dist/docViewerBridgeMain.js ...');
  const distDir = path.join(tempDir, 'dist');
  fs.mkdirSync(distDir, { recursive: true });
  fs.writeFileSync(path.join(distDir, 'docViewerRouter.js'), DOC_VIEWER_ROUTER_CONTENT, 'utf8');
  fs.writeFileSync(path.join(distDir, 'docViewerBridgeMain.js'), DOC_VIEWER_BRIDGE_MAIN_CONTENT, 'utf8');

  // 4. 应用独立命名空间双通道注入（不触碰任何 antigravity-zh-* 标记）
  log('[4/6] 正在应用 Doc Viewer 独立拦截路由注入 (已启用防重复注入保护)...');

  // 4.1 通道 A: dist/preload.js
  const preloadPath = path.join(distDir, 'preload.js');
  if (fs.existsSync(preloadPath)) {
    let preloadContent = fs.readFileSync(preloadPath, 'utf8');
    preloadContent = preloadContent.replace(
      /\/\* \[agy-doc-viewer-preload-start\] \*\/[\s\S]*?\/\* \[agy-doc-viewer-preload-end\] \*\/\r?\n?/g,
      '',
    );

    const preloadInject = `/* [agy-doc-viewer-preload-start] */
try {
  const __agyDvElectron = require('electron');
  const __agyDocViewerBridgeApi = __agyDvElectron && __agyDvElectron.ipcRenderer ? {
    getRuntime: () => __agyDvElectron.ipcRenderer.invoke('agy-doc-viewer:get-runtime'),
    resolvePath: (params) => __agyDvElectron.ipcRenderer.invoke('agy-doc-viewer:resolve-path', params),
    logDiag: (entry) => __agyDvElectron.ipcRenderer.invoke('agy-doc-viewer:log-diag', entry),
    openInViewer: (params) => __agyDvElectron.ipcRenderer.invoke('agy-doc-viewer:open-in-viewer', params),
    getStartupPolicy: () => __agyDvElectron.ipcRenderer.invoke('agy-doc-viewer:get-startup-policy'),
    onCleanStaleTab: (cb) => {
      if (typeof cb !== 'function') return () => {};
      const listener = (_ev, payload) => {
        try { cb(payload); } catch {}
      };
      __agyDvElectron.ipcRenderer.on('agy-doc-viewer:clean-stale-tab', listener);
      return () => {
        try { __agyDvElectron.ipcRenderer.removeListener('agy-doc-viewer:clean-stale-tab', listener); } catch {}
      };
    },
  } : null;
  if (__agyDocViewerBridgeApi) {
    let __agyDvBridgeExposed = false;
    try {
      if (process.contextIsolated !== false && __agyDvElectron.contextBridge && typeof __agyDvElectron.contextBridge.exposeInMainWorld === 'function') {
        __agyDvElectron.contextBridge.exposeInMainWorld('__agyDocViewerBridge', __agyDocViewerBridgeApi);
        __agyDvBridgeExposed = true;
      }
    } catch {}
    if (!__agyDvBridgeExposed && typeof globalThis !== 'undefined' && !globalThis.__agyDocViewerBridge) {
      globalThis.__agyDocViewerBridge = __agyDocViewerBridgeApi;
    }
  }
  if (__agyDvElectron && __agyDvElectron.webFrame && typeof __agyDvElectron.webFrame.executeJavaScript === 'function') {
    __agyDvElectron.webFrame.executeJavaScript(${JSON.stringify(DOC_VIEWER_ROUTER_EXEC)}).catch(() => {});
  }
} catch (e) {
  console.error('[doc-viewer] Preload router injection failed:', e);
}
/* [agy-doc-viewer-preload-end] */
`;

    preloadContent = preloadInject + preloadContent;
    fs.writeFileSync(preloadPath, preloadContent, 'utf8');
    log('  - dist/preload.js 注入完成 (独立标记 agy-doc-viewer-preload)');
  }

  // 4.2 通道 B: dist/utils.js
  const utilsPath = path.join(distDir, 'utils.js');
  if (fs.existsSync(utilsPath)) {
    let utilsContent = fs.readFileSync(utilsPath, 'utf8');
    utilsContent = utilsContent.replace(
      /\r?\n?\/\* \[agy-doc-viewer-utils-start\] \*\/[\s\S]*?\/\* \[agy-doc-viewer-utils-end\] \*\/\r?\n?/g,
      '',
    );

    const utilsInject = `
/* [agy-doc-viewer-utils-start] */
    const __runAgyDocViewerRouter = () => {
      try {
        if (!win.isDestroyed?.() && !hubContents.isDestroyed?.()) {
          hubContents.executeJavaScript(${JSON.stringify(DOC_VIEWER_ROUTER_EXEC)}).catch(() => {});
        }
      } catch (e) {}
    };
    hubContents.on?.('dom-ready', __runAgyDocViewerRouter);
    hubContents.on?.('did-finish-load', __runAgyDocViewerRouter);
/* [agy-doc-viewer-utils-end] */
`;

    const createWindowAnchorRe = /const hubContents = getHubWebContents\(win\);\s*if \(!hubContents\) \{\s*throw new Error\(['"]Failed to initialize Hub WebContents['"]\);\s*\}/;
    const createWindowMatch = createWindowAnchorRe.exec(utilsContent);
    if (createWindowMatch) {
      const insertAt = createWindowMatch.index + createWindowMatch[0].length;
      utilsContent = utilsContent.slice(0, insertAt) + utilsInject + utilsContent.slice(insertAt);
    } else {
      const anchor = 'const hubContents = getHubWebContents(win);';
      const anchorIdx = utilsContent.indexOf(anchor);
      if (anchorIdx !== -1) {
        utilsContent =
          utilsContent.slice(0, anchorIdx + anchor.length) +
          utilsInject +
          utilsContent.slice(anchorIdx + anchor.length);
      } else {
        console.warn('[警告] 未找到 hubContents 锚点，降级跳过 utils.js 注入（依赖 preload 注入）');
      }
    }

    fs.writeFileSync(utilsPath, utilsContent, 'utf8');
    log('  - dist/utils.js 注入完成 (独立标记 agy-doc-viewer-utils)');
  }

  // 4.3 通道 C: dist/ipcHandlers.js
  const ipcHandlersPath = path.join(distDir, 'ipcHandlers.js');
  if (fs.existsSync(ipcHandlersPath)) {
    let ipcHandlersContent = fs.readFileSync(ipcHandlersPath, 'utf8');
    ipcHandlersContent = ipcHandlersContent.replace(
      /\/\* \[agy-doc-viewer-ipc-start\] \*\/[\s\S]*?\/\* \[agy-doc-viewer-ipc-end\] \*\/\r?\n?/g,
      '',
    );
    ipcHandlersContent = ipcHandlersContent.replace(
      /\/\* \[antigravity-zh-docviewer-ipc-start\] \*\/[\s\S]*?\/\* \[antigravity-zh-docviewer-ipc-end\] \*\/\r?\n?/g,
      '',
    );

    const ipcInject = `/* [agy-doc-viewer-ipc-start] */
try {
  require('./docViewerBridgeMain').registerDocViewerBridgeIpc();
} catch (e) {
  console.error('[doc-viewer] DocViewer bridge IPC registration failed:', e);
}
/* [agy-doc-viewer-ipc-end] */
`;
    ipcHandlersContent = ipcInject + ipcHandlersContent;
    fs.writeFileSync(ipcHandlersPath, ipcHandlersContent, 'utf8');
    log('  - dist/ipcHandlers.js Doc Viewer IPC 注入完成');
  }

  // 5. 重新打包为 app.asar
  log('[5/6] 正在重新打包并写回 app.asar...');
  const packedTempAsar = path.join(os.tmpdir(), 'agy-dv-app-' + Date.now() + '.asar');
  const unpackArgs = fs.existsSync(path.join(tempDir, 'node_modules', 'chrome-devtools-mcp'))
    ? ' --unpack-dir "node_modules/chrome-devtools-mcp"'
    : '';
  execSync(`${ASAR_CMD} pack "${tempDir}" "${packedTempAsar}"${unpackArgs}`, { stdio: quiet ? 'ignore' : 'inherit' });

  try {
    let lastErr = null;
    for (let attempt = 0; attempt < 6; attempt++) {
      try {
        fs.copyFileSync(packedTempAsar, ASAR_PATH);
        lastErr = null;
        break;
      } catch (e) {
        lastErr = e;
        if (e.code === 'EBUSY' && attempt < 5) {
          sleepMs(500);
          continue;
        }
        throw e;
      }
    }
    if (lastErr) throw lastErr;
  } catch (writeErr) {
    try { fs.unlinkSync(packedTempAsar); } catch {}
    if (writeErr.code === 'EBUSY' || writeErr.code === 'EPERM' || writeErr.code === 'EACCES') {
      console.error('\n[错误] app.asar 当前被 Antigravity 进程锁定或权限不足，无法直接写回！');
      console.error('请完全退出 Antigravity（若安装在 Program Files 下请使用管理员权限运行），再重新运行此脚本。');
      process.exit(1);
    }
    throw writeErr;
  }
  try { fs.unlinkSync(packedTempAsar); } catch {}

  // 6. 验证
  log('[6/6] 正在验证打包结果...');
  const verifiedRouterEntry = inspectAsarEntry(ASAR_PATH, ['dist', 'docViewerRouter.js']);
  const verifiedBridgeEntry = inspectAsarEntry(ASAR_PATH, ['dist', 'docViewerBridgeMain.js']);
  if (
    verifiedRouterEntry && verifiedRouterEntry.sha256 === EXPECTED_ROUTER_HASH &&
    verifiedBridgeEntry && verifiedBridgeEntry.sha256 === EXPECTED_BRIDGE_MAIN_HASH
  ) {
    const stat = fs.statSync(ASAR_PATH);
    log('      验证成功：docViewerRouter.js 与 docViewerBridgeMain.js 已注入，app.asar 大小: ' + stat.size + ' 字节');
    log('\n[完成] Doc Viewer 文档自动跳转路由补丁已成功启用！');
    launchAntigravityApp();
  } else {
    console.error('[警告] 验证失败：docViewerRouter.js 或 docViewerBridgeMain.js 未在打包文件中找到或哈希不匹配！');
    process.exit(1);
  }
} finally {
  try {
    fs.rmSync(tempDir, { recursive: true, force: true });
  } catch (e) {}
}
