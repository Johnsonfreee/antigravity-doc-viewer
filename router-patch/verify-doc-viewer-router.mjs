#!/usr/bin/env node
/**
 * 只读校验已安装 Antigravity app.asar 中的 Doc Viewer 文档自动跳转补丁完整性与无重复注入
 */

import fs from 'fs';
import os from 'os';
import path from 'path';
import { createRequire } from 'module';
import { execSync } from 'child_process';
import { fileURLToPath } from 'url';
import { resolveAntigravityPaths, resolveAsarPrefix } from './locate-antigravity.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const require = createRequire(import.meta.url);
const { installDir, asarPath } = resolveAntigravityPaths(process.argv.slice(2));
const ASAR_CMD = resolveAsarPrefix(__dirname);

console.log('=== Doc Viewer 文档路由补丁校验 ===');
console.log('安装目录:', installDir);
console.log('目标文件:', asarPath);

const tempDir = fs.mkdtempSync(path.join(os.tmpdir(), 'agy-dv-verify-'));
try {
  execSync(`${ASAR_CMD} extract "${asarPath}" "${tempDir}"`, { stdio: 'pipe' });

  const utilsContent = fs.readFileSync(path.join(tempDir, 'dist', 'utils.js'), 'utf8');
  const preloadContent = fs.readFileSync(path.join(tempDir, 'dist', 'preload.js'), 'utf8');
  const ipcContent = fs.readFileSync(path.join(tempDir, 'dist', 'ipcHandlers.js'), 'utf8');
  const routerPath = path.join(tempDir, 'dist', 'docViewerRouter.js');
  const bridgeMainPath = path.join(tempDir, 'dist', 'docViewerBridgeMain.js');

  if (!fs.existsSync(routerPath)) {
    throw new Error('dist/docViewerRouter.js 不存在，Doc Viewer 路由模块未注入！');
  }
  if (!fs.existsSync(bridgeMainPath)) {
    throw new Error('dist/docViewerBridgeMain.js 不存在，Doc Viewer 桥接模块未注入！');
  }

  execSync(`node --check "${routerPath}"`);
  execSync(`node --check "${bridgeMainPath}"`);

  const routerMod = require(routerPath);
  const bridgeMod = require(bridgeMainPath);
  const hasRouterExports = typeof routerMod?.createDocViewerRouter === 'function';
  const hasBridgeExports = typeof bridgeMod?.registerDocViewerBridgeIpc === 'function';

  const preloadMatches = preloadContent.match(/\[agy-doc-viewer-preload-start\]/g) || [];
  const hasBridgeApi =
    preloadContent.includes('__agyDocViewerBridge') &&
    preloadContent.includes("'agy-doc-viewer:get-runtime'") &&
    preloadContent.includes("'agy-doc-viewer:resolve-path'") &&
    preloadContent.includes("'agy-doc-viewer:log-diag'") &&
    preloadContent.includes("'agy-doc-viewer:open-in-viewer'") &&
    preloadContent.includes("'agy-doc-viewer:get-startup-policy'") &&
    preloadContent.includes("'agy-doc-viewer:clean-stale-tab'");
  const utilsMatches = utilsContent.match(/const __runAgyDocViewerRouter/g) || [];
  const hasHubAnchor = utilsContent.includes('getHubWebContents');
  const utilsCountOk = hasHubAnchor ? utilsMatches.length === 1 : utilsMatches.length <= 1;
  const ipcMatches = ipcContent.match(/\[agy-doc-viewer-ipc-start\]/g) || [];
  const legacyIpcMatches = ipcContent.match(/\[antigravity-zh-docviewer-ipc-start\]/g) || [];

  console.log(`- preload.js agy-doc-viewer 注入块次数: ${preloadMatches.length}`);
  console.log(`- preload.js __agyDocViewerBridge 与独立通道校验: ${hasBridgeApi ? '通过' : '失败'}`);
  console.log(`- utils.js __runAgyDocViewerRouter 声明次数: ${utilsMatches.length}`);
  console.log(`- ipcHandlers.js agy-doc-viewer-ipc 注入块次数: ${ipcMatches.length}`);
  console.log(`- ipcHandlers.js 旧版 antigravity-zh-docviewer 残留次数: ${legacyIpcMatches.length}`);
  console.log(`- docViewerRouter.js 导出校验: ${hasRouterExports ? '通过' : '失败'}`);
  console.log(`- docViewerBridgeMain.js 导出校验: ${hasBridgeExports ? '通过' : '失败'}`);

  if (
    preloadMatches.length !== 1 ||
    !hasBridgeApi ||
    !utilsCountOk ||
    ipcMatches.length !== 1 ||
    legacyIpcMatches.length !== 0 ||
    !hasRouterExports ||
    !hasBridgeExports
  ) {
    throw new Error('检测到重复注入、旧版残留或缺少关键 Doc Viewer 路由注入块！');
  }

  console.log('✓ 校验通过：Doc Viewer 文档路由与主进程桥接注入完整、语法与幂等性全部 PASS');
} finally {
  fs.rmSync(tempDir, { recursive: true, force: true });
}
