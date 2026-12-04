#!/usr/bin/env node
/**
 * Surgical Reverter for Antigravity Doc Viewer Click-Interception Router Patch
 * 仅精确卸载 Doc Viewer 文档自动跳转补丁，完整保留汉化补丁（antigravity-zh-patch）及其他模块
 */

import fs from 'fs';
import path from 'path';
import os from 'os';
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
const flagSet = new Set(['--quiet', '--kill', '--launch']);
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

const { installDir: INSTALL_DIR, asarPath: ASAR_PATH } = resolveAntigravityPaths(dirArgs);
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
      log('[提示] 检测到 Antigravity 正在运行，正在关闭以移除 Doc Viewer 路由补丁...');
      execSync('taskkill /f /im Antigravity.exe', { stdio: 'ignore' });
      for (let i = 0; i < 24; i++) {
        sleepMs(250);
        if (!isRunning()) break;
      }
    }
  } catch (e) {}
}

if (!fs.existsSync(ASAR_PATH)) {
  console.error('[错误] 未找到 app.asar: ' + ASAR_PATH);
  process.exit(1);
}

log('=== Doc Viewer 文档自动跳转路由补丁卸载程序 (精确无损卸载) ===');
log('安装目录:', INSTALL_DIR);

killAntigravityIfRunning();

const tempDir = fs.mkdtempSync(path.join(os.tmpdir(), 'agy-dv-revert-'));
try {
  log('[1/4] 正在提取 app.asar 到临时工作区: ' + tempDir);
  execSync(`${ASAR_CMD} extract "${ASAR_PATH}" "${tempDir}"`, { stdio: quiet ? 'ignore' : 'inherit' });

  const distDir = path.join(tempDir, 'dist');
  log('[2/4] 正在清除 Doc Viewer 路由与桥接模块...');
  for (const rel of ['docViewerRouter.js', 'docViewerBridgeMain.js']) {
    const target = path.join(distDir, rel);
    if (fs.existsSync(target)) {
      fs.unlinkSync(target);
      log(`  - 已删除 dist/${rel}`);
    }
  }

  const preloadPath = path.join(distDir, 'preload.js');
  if (fs.existsSync(preloadPath)) {
    const before = fs.readFileSync(preloadPath, 'utf8');
    const after = before.replace(
      /\/\* \[agy-doc-viewer-preload-start\] \*\/[\s\S]*?\/\* \[agy-doc-viewer-preload-end\] \*\/\r?\n?/g,
      '',
    );
    if (after !== before) {
      fs.writeFileSync(preloadPath, after, 'utf8');
      log('  - 已从 dist/preload.js 移除 agy-doc-viewer-preload 注入块');
    }
  }

  const utilsPath = path.join(distDir, 'utils.js');
  if (fs.existsSync(utilsPath)) {
    const before = fs.readFileSync(utilsPath, 'utf8');
    const after = before.replace(
      /\r?\n?\/\* \[agy-doc-viewer-utils-start\] \*\/[\s\S]*?\/\* \[agy-doc-viewer-utils-end\] \*\/\r?\n?/g,
      '',
    );
    if (after !== before) {
      fs.writeFileSync(utilsPath, after, 'utf8');
      log('  - 已从 dist/utils.js 移除 agy-doc-viewer-utils 注入块');
    }
  }

  const ipcPath = path.join(distDir, 'ipcHandlers.js');
  if (fs.existsSync(ipcPath)) {
    const before = fs.readFileSync(ipcPath, 'utf8');
    const after = before
      .replace(/\/\* \[agy-doc-viewer-ipc-start\] \*\/[\s\S]*?\/\* \[agy-doc-viewer-ipc-end\] \*\/\r?\n?/g, '')
      .replace(/\/\* \[antigravity-zh-docviewer-ipc-start\] \*\/[\s\S]*?\/\* \[antigravity-zh-docviewer-ipc-end\] \*\/\r?\n?/g, '');
    if (after !== before) {
      fs.writeFileSync(ipcPath, after, 'utf8');
      log('  - 已从 dist/ipcHandlers.js 移除 agy-doc-viewer-ipc 注入块');
    }
  }

  log('[3/4] 正在重新打包并写回 app.asar...');
  const packedTempAsar = path.join(os.tmpdir(), 'agy-dv-revert-' + Date.now() + '.asar');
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
      console.error('\n[错误] app.asar 当前被 Antigravity 进程锁定或权限不足，无法写回！');
      console.error('请完全退出 Antigravity（若安装在 Program Files 下请使用管理员权限运行），再重新运行此脚本。');
      process.exit(1);
    }
    throw writeErr;
  }
  try { fs.unlinkSync(packedTempAsar); } catch {}

  log('[4/4] 正在校验卸载结果...');
  const routerRemains = inspectAsarEntry(ASAR_PATH, ['dist', 'docViewerRouter.js']);
  const bridgeRemains = inspectAsarEntry(ASAR_PATH, ['dist', 'docViewerBridgeMain.js']);
  if (routerRemains || bridgeRemains) {
    throw new Error('卸载校验失败：app.asar 中仍残留 Doc Viewer 模块！');
  }
  if (inspectAsarEntry(ASAR_PATH, ['dist', 'i18nZh.js'])) {
    log('      已完整保留简体中文汉化补丁 (dist/i18nZh.js)。');
  }
  log('[完成] Doc Viewer 文档自动跳转路由补丁已移除！');
  launchAntigravityApp();
} finally {
  try {
    fs.rmSync(tempDir, { recursive: true, force: true });
  } catch (e) {}
}
