#!/usr/bin/env node
/**
 * Doc Viewer 独立文档点击路由、主进程 IPC 桥接、精确卸载与与汉化补丁（antigravity-zh-patch）共存测试套件
 */

import assert from 'node:assert/strict';
import { execSync, spawnSync } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import http from 'node:http';
import { createRequire } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import vm from 'node:vm';
import { inspectAsarEntry, resolveAsarPrefix } from '../router-patch/locate-antigravity.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = path.resolve(__dirname, '..');
const ROUTER_PATCH_DIR = path.join(REPO_ROOT, 'router-patch');
const ASAR_CMD = resolveAsarPrefix(ROUTER_PATCH_DIR);
const require = createRequire(import.meta.url);

function resolveDocViewerServerCjs() {
  const candidates = [
    process.env.DOC_VIEWER_SERVER_CJS,
    path.join(REPO_ROOT, 'dist', 'plugin', 'dist', 'server.cjs'),
    path.join(os.homedir(), '.gemini', 'config', 'plugins', 'doc-viewer', 'dist', 'server.cjs'),
  ].filter((p) => typeof p === 'string' && p.trim());
  for (const candidate of candidates) {
    if (fs.existsSync(candidate)) {
      return candidate;
    }
  }
  return candidates[0];
}

function resolveAntigravityZhPatchDir() {
  const candidates = [
    process.env.ANTIGRAVITY_ZH_PATCH_DIR,
    path.resolve(REPO_ROOT, '..', 'antigravity-zh-patch'),
    path.resolve(REPO_ROOT, '..', '..', 'antigravity-zh-patch', path.basename(REPO_ROOT)),
  ].filter((p) => typeof p === 'string' && p.trim());
  for (const candidate of candidates) {
    if (
      fs.existsSync(path.join(candidate, 'apply-antigravity-zh.mjs')) &&
      fs.existsSync(path.join(candidate, 'verify-patch.mjs'))
    ) {
      return candidate;
    }
  }
  return '';
}

function sha256File(filePath) {
  return crypto.createHash('sha256').update(fs.readFileSync(filePath)).digest('hex');
}

function runNodeScript(scriptPath, args = [], extraEnv = {}) {
  const res = spawnSync(process.execPath, [scriptPath, ...args], {
    encoding: 'utf8',
    stdio: 'pipe',
    env: { ...process.env, ...extraEnv },
  });
  return res;
}

function assertNodeOk(scriptPath, args = [], label = '', extraEnv = {}) {
  const res = runNodeScript(scriptPath, args, extraEnv);
  assert.equal(
    res.status,
    0,
    `${label || path.basename(scriptPath)} failed (exit=${res.status}):\nSTDOUT:\n${res.stdout}\nSTDERR:\n${res.stderr}`,
  );
  return res;
}

function createMockAsarInstall(rootDir, label) {
  const srcDir = path.join(rootDir, `${label}-src`);
  const appDir = path.join(rootDir, `${label}-app`);
  const resDir = path.join(appDir, 'resources');
  fs.mkdirSync(path.join(srcDir, 'dist', 'ideInstall'), { recursive: true });
  fs.mkdirSync(resDir, { recursive: true });

  fs.writeFileSync(path.join(srcDir, 'package.json'), '{"name":"mock-antigravity","version":"1.0.0"}\n', 'utf8');
  fs.writeFileSync(path.join(srcDir, 'dist', 'preload.js'), 'console.log("mock preload");\n', 'utf8');
  fs.writeFileSync(
    path.join(srcDir, 'dist', 'utils.js'),
    [
      'async function loadHubWindowUrl(win) {',
      '  const hubContents = getHubWebContents(win);',
      '  return hubContents;',
      '}',
      'function createWindow(win) {',
      '  const hubContents = getHubWebContents(win);',
      '  if (!hubContents) {',
      "    throw new Error('Failed to initialize Hub WebContents');",
      '  }',
      '  return hubContents;',
      '}',
      '',
    ].join('\n'),
    'utf8',
  );
  fs.writeFileSync(path.join(srcDir, 'dist', 'menu.js'), 'function m() { return { label: "Docs" }; }\n', 'utf8');
  fs.writeFileSync(path.join(srcDir, 'dist', 'tray.js'), 'const x = { label: "No agents running" };\n', 'utf8');
  fs.writeFileSync(path.join(srcDir, 'dist', 'main.js'), 'const y = { label: "Quit" };\n', 'utf8');
  fs.writeFileSync(
    path.join(srcDir, 'dist', 'provisionSplash.js'),
    'const h = "<div>Setting up WSL: ${escapeHtml(distro)}</div>";\n',
    'utf8',
  );
  fs.writeFileSync(
    path.join(srcDir, 'dist', 'ideInstall', 'wizardHtml.js'),
    '<title>Welcome to Antigravity</title>\n',
    'utf8',
  );
  fs.writeFileSync(
    path.join(srcDir, 'dist', 'ipcHandlers.js'),
    'function buildContextMenuTemplate(items, onSelect) {\n  return items.map((item) => ({ label: item.label ?? \'\' }));\n}\n',
    'utf8',
  );

  const asarPath = path.join(resDir, 'app.asar');
  const origPath = path.join(resDir, 'app.asar.orig');
  execSync(`${ASAR_CMD} pack "${srcDir}" "${asarPath}"`, { stdio: 'pipe' });
  return { appDir, asarPath, origPath, stockSha: sha256File(asarPath) };
}

function createMockDom() {
  const winListeners = new Map();
  const docListeners = new Map();
  const elementsById = new Map();
  const dispatchedMessages = [];
  let mutationObservers = [];

  class MockClassList {
    constructor(el) {
      this.el = el;
    }
    contains(cls) {
      const c = String(this.el.attributes['class'] || '').split(/\s+/).filter(Boolean);
      return c.includes(cls);
    }
  }

  class MockElement {
    constructor(tagName = 'DIV', ownerDoc = null) {
      this.nodeType = 1;
      this.tagName = tagName.toUpperCase();
      this.ownerDocument = ownerDoc;
      this.parentElement = null;
      this.parentNode = null;
      this.children = [];
      this.childNodes = [];
      this.attributes = {};
      this.style = {};
      this.textContent = '';
      this.src = '';
      this.hidden = false;
      this.classList = new MockClassList(this);
      this._listeners = new Map();
      this._rect = { left: 600, top: 40, width: 500, height: 700, right: 1100, bottom: 740 };
      this.isConnected = false;
      this.contentWindow = {
        postMessage: (msg, origin) => {
          dispatchedMessages.push({ target: this, msg, origin });
        },
      };
    }
    set id(val) {
      if (this.attributes.id && elementsById.get(this.attributes.id) === this) {
        elementsById.delete(this.attributes.id);
      }
      this.attributes.id = String(val);
      if (this.isConnected) elementsById.set(this.attributes.id, this);
    }
    get id() {
      return this.attributes.id || '';
    }
    set className(val) {
      this.attributes['class'] = String(val);
    }
    get className() {
      return this.attributes['class'] || '';
    }
    get firstElementChild() {
      return this.children[0] || null;
    }
    get childElementCount() {
      return this.children.length;
    }
    setAttribute(k, v) {
      this.attributes[k] = String(v);
      if (k === 'id' && this.isConnected) elementsById.set(String(v), this);
    }
    getAttribute(k) {
      return Object.prototype.hasOwnProperty.call(this.attributes, k) ? this.attributes[k] : null;
    }
    hasAttribute(k) {
      return Object.prototype.hasOwnProperty.call(this.attributes, k);
    }
    removeAttribute(k) {
      delete this.attributes[k];
    }
    appendChild(child) {
      child.parentElement = this;
      child.parentNode = this;
      this.children.push(child);
      this.childNodes.push(child);
      const connectTree = (n, state) => {
        n.isConnected = state;
        if (n.attributes?.id) {
          if (state) elementsById.set(n.attributes.id, n);
          else elementsById.delete(n.attributes.id);
        }
        for (const c of n.children || []) connectTree(c, state);
      };
      connectTree(child, this.isConnected);
      return child;
    }
    remove() {
      if (this.parentElement) {
        this.parentElement.children = this.parentElement.children.filter((x) => x !== this);
        this.parentElement.childNodes = this.parentElement.childNodes.filter((x) => x !== this);
        this.parentElement = null;
        this.parentNode = null;
      }
      this.isConnected = false;
      if (this.attributes?.id && elementsById.get(this.attributes.id) === this) {
        elementsById.delete(this.attributes.id);
      }
    }
    addEventListener(type, fn) {
      if (!this._listeners.has(type)) this._listeners.set(type, []);
      this._listeners.get(type).push(fn);
    }
    click() {
      const fns = this._listeners.get('click') || [];
      for (const fn of fns) fn({ preventDefault() {}, stopPropagation() {}, button: 0, target: this });
    }
    getBoundingClientRect() {
      return { ...this._rect };
    }
    matches(selector) {
      return selector.split(',').some((rawPart) => {
        const part = rawPart.trim();
        if (!part) return false;
        const segments = part.split(/\s+/);
        const leaf = segments[segments.length - 1];
        if (!matchSimple(this, leaf)) return false;
        if (segments.length === 1) return true;
        let cur = this.parentElement;
        while (cur) {
          if (matchSimple(cur, segments[0])) return true;
          cur = cur.parentElement;
        }
        return false;
      });
    }
    closest(selector) {
      let cur = this;
      while (cur) {
        if (cur.matches(selector)) return cur;
        cur = cur.parentElement;
      }
      return null;
    }
    querySelectorAll(selector) {
      const out = [];
      const walk = (node) => {
        for (const ch of node.children) {
          if (ch.matches(selector)) out.push(ch);
          walk(ch);
        }
      };
      walk(this);
      return out;
    }
    querySelector(selector) {
      return this.querySelectorAll(selector)[0] || null;
    }
  }

  function matchSimple(el, sel) {
    let rem = sel.trim();
    if (!rem) return false;
    const tagMatch = rem.match(/^[A-Za-z][A-Za-z0-9-]*/);
    if (tagMatch) {
      if (el.tagName !== tagMatch[0].toUpperCase()) return false;
      rem = rem.slice(tagMatch[0].length);
    }
    while (rem.length > 0) {
      if (rem[0] === '.') {
        const m = rem.match(/^\.([A-Za-z0-9_-]+)/);
        if (!m || !el.classList.contains(m[1])) return false;
        rem = rem.slice(m[0].length);
      } else if (rem[0] === '#') {
        const m = rem.match(/^#([A-Za-z0-9_-]+)/);
        if (!m || el.id !== m[1]) return false;
        rem = rem.slice(m[0].length);
      } else if (rem[0] === '[') {
        const m = rem.match(/^\[([A-Za-z0-9_-]+)(\^=|\*=|=)?(?:"([^"]*)"|'([^']*)')?\]/);
        if (!m) return false;
        const attr = m[1];
        const op = m[2];
        const val = m[3] ?? m[4] ?? '';
        const actual = el.getAttribute(attr);
        if (actual === null) return false;
        if (op === '=' && actual !== val) return false;
        if (op === '^=' && !actual.startsWith(val)) return false;
        if (op === '*=' && !actual.includes(val)) return false;
        rem = rem.slice(m[0].length);
      } else {
        return false;
      }
    }
    return true;
  }

  const doc = {
    readyState: 'complete',
    documentElement: null,
    head: null,
    body: null,
    createElement: (tag) => new MockElement(tag, doc),
    getElementById: (id) => elementsById.get(id) || null,
    querySelectorAll: (sel) => doc.documentElement.querySelectorAll(sel),
    querySelector: (sel) => doc.documentElement.querySelector(sel),
    addEventListener: (type, fn, capture = false) => {
      const k = `${type}:${Boolean(capture)}`;
      if (!docListeners.has(k)) docListeners.set(k, []);
      docListeners.get(k).push(fn);
    },
    removeEventListener: (type, fn, capture = false) => {
      const k = `${type}:${Boolean(capture)}`;
      docListeners.set(k, (docListeners.get(k) || []).filter((x) => x !== fn));
    },
  };

  doc.documentElement = new MockElement('HTML', doc);
  doc.documentElement.isConnected = true;
  doc.documentElement.setAttribute('data-theme', 'dark');
  doc.head = new MockElement('HEAD', doc);
  doc.body = new MockElement('BODY', doc);
  doc.documentElement.appendChild(doc.head);
  doc.documentElement.appendChild(doc.body);

  class MockMutationObserver {
    constructor(cb) {
      this.cb = cb;
      mutationObservers.push(this);
    }
    observe() {}
    disconnect() {
      mutationObservers = mutationObservers.filter((x) => x !== this);
    }
    trigger(records) {
      this.cb(records);
    }
  }

  const win = {
    innerWidth: 1440,
    location: { href: 'app://antigravity/workspace', search: '', pathname: '/', hostname: 'antigravity' },
    document: doc,
    MutationObserver: MockMutationObserver,
    addEventListener: (type, fn, capture = false) => {
      const k = `${type}:${Boolean(capture)}`;
      if (!winListeners.has(k)) winListeners.set(k, []);
      winListeners.get(k).push(fn);
    },
    removeEventListener: (type, fn, capture = false) => {
      const k = `${type}:${Boolean(capture)}`;
      winListeners.set(k, (winListeners.get(k) || []).filter((x) => x !== fn));
    },
    getSelection: () => ({ toString: () => '' }),
    matchMedia: () => ({ matches: true }),
    dispatchClick(targetEl, extra = {}) {
      const ev = {
        type: 'click',
        button: 0,
        altKey: false,
        shiftKey: false,
        ctrlKey: false,
        metaKey: false,
        defaultPrevented: false,
        propagationStopped: false,
        immediateStopped: false,
        target: targetEl,
        preventDefault() { this.defaultPrevented = true; },
        stopPropagation() { this.propagationStopped = true; },
        stopImmediatePropagation() { this.propagationStopped = true; this.immediateStopped = true; },
        ...extra,
      };
      for (const fn of winListeners.get('click:true') || []) {
        fn(ev);
        if (ev.immediateStopped) break;
      }
      if (!ev.propagationStopped) {
        for (const fn of docListeners.get('click:true') || []) {
          fn(ev);
          if (ev.immediateStopped) break;
        }
      }
      return ev;
    },
    dispatchMessage(source, data) {
      for (const fn of winListeners.get('message:false') || []) {
        fn({ source, data });
      }
    },
  };

  return { doc, win, dispatchedMessages, getObservers: () => mutationObservers };
}

async function runTests() {
  console.log('=== Doc Viewer 独立路由补丁与双补丁共存测试套件 ===');

  // [1/6] router-patch 全部脚本语法检查
  for (const rel of [
    'locate-antigravity.mjs',
    'doc-viewer-bridge-main.raw.cjs',
    'doc-viewer-router.raw.cjs',
    'apply-doc-viewer-router.mjs',
    'revert-doc-viewer-router.mjs',
    'verify-doc-viewer-router.mjs',
    'setup-autostart.mjs',
  ]) {
    execSync(`node --check "${path.join(ROUTER_PATCH_DIR, rel)}"`, { stdio: 'pipe' });
  }
  console.log('✓ [1/6] router-patch 全部 7 个脚本语法检查通过');

  const tmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), 'dv-router-suite-'));
  const bridgeMain = require('../router-patch/doc-viewer-bridge-main.raw.cjs');
  try {
    // [2/5] 主进程 IPC 通道命名、路径解析、UNC 防护与真实 server.cjs 生命周期测试
    assert.equal(bridgeMain.IPC_CHANNEL_GET_RUNTIME, 'agy-doc-viewer:get-runtime');
    assert.equal(bridgeMain.IPC_CHANNEL_RESOLVE_PATH, 'agy-doc-viewer:resolve-path');
    assert.equal(bridgeMain.IPC_CHANNEL_OPEN_IN_VIEWER, 'agy-doc-viewer:open-in-viewer');

    const sampleDocx = path.join(tmpRoot, 'sample report.docx');
    fs.writeFileSync(sampleDocx, 'PK\x03\x04dummy', 'utf8');

    const resFileUrl = bridgeMain.resolveDocViewerPath({ rawPath: `file:///${sampleDocx.replace(/\\/g, '/')}#L3-L5` });
    assert.equal(resFileUrl.ok, true);
    assert.equal(resFileUrl.exists, true);
    assert.equal(resFileUrl.absPath, path.normalize(sampleDocx));
    assert.equal(resFileUrl.lineStart, 3);
    assert.equal(resFileUrl.lineEnd, 5);

    const resIdeUrl = bridgeMain.resolveDocViewerPath({ rawPath: `antigravity-ide://file/${sampleDocx.replace(/\\/g, '/')}` });
    assert.equal(resIdeUrl.ok, true);

    const resAgyScheme = bridgeMain.resolveDocViewerPath({ rawPath: `antigravity://file/${sampleDocx.replace(/\\/g, '/')}` });
    assert.equal(resAgyScheme.ok, true);
    assert.equal(resAgyScheme.absPath, path.normalize(sampleDocx));

    const resVscodeScheme = bridgeMain.resolveDocViewerPath({ rawPath: `vscode://file/${sampleDocx.replace(/\\/g, '/')}` });
    assert.equal(resVscodeScheme.ok, true);
    assert.equal(resVscodeScheme.absPath, path.normalize(sampleDocx));

    const resLeadingSlash = bridgeMain.resolveDocViewerPath({ rawPath: `/${sampleDocx.replace(/\\/g, '/')}` });
    assert.equal(resLeadingSlash.ok, true);
    assert.equal(resLeadingSlash.absPath, path.normalize(sampleDocx));

    const winDriveMatch = /^([A-Za-z]):\/(.*)$/.exec(sampleDocx.replace(/\\/g, '/'));
    if (winDriveMatch) {
      const resEncodedColon = bridgeMain.resolveDocViewerPath({
        rawPath: `file:///${winDriveMatch[1]}%3A/${encodeURI(winDriveMatch[2])}`,
      });
      assert.equal(resEncodedColon.ok, true);
      assert.equal(resEncodedColon.exists, true);
      assert.equal(resEncodedColon.absPath, path.normalize(sampleDocx));
    }

    assert.equal(bridgeMain.IPC_CHANNEL_LOG_DIAG, 'agy-doc-viewer:log-diag');
    const diagDataDir = path.join(tmpRoot, 'diag-data');
    for (let i = 0; i < 35; i++) {
      const wr = bridgeMain.appendDiagEntry(
        {
          event: 'click_miss',
          idx: i,
          token: 'secret-token-should-strip',
          rawRef: `http://127.0.0.1:9999/viewer?dv_token=secret123&idx=${i}`,
        },
        { dataDir: diagDataDir },
      );
      assert.equal(wr.ok, true);
    }
    const diagFile = path.join(diagDataDir, 'router-diag.json');
    assert.equal(fs.existsSync(diagFile), true);
    const diagEntries = JSON.parse(fs.readFileSync(diagFile, 'utf8'));
    assert.equal(diagEntries.length, 30, 'router-diag.json must cap at 30 entries');
    assert.equal(diagEntries[0].idx, 5);
    assert.equal(diagEntries[29].idx, 34);
    assert.equal('token' in diagEntries[0], false, 'Token keys must be stripped from diagnostics');
    assert.equal(diagEntries[0].rawRef.includes('secret123'), false, 'dv_token query value must be redacted');

    const resRel = bridgeMain.resolveDocViewerPath({ rawPath: 'sample report.docx', workspaceHint: tmpRoot });
    assert.equal(resRel.ok, true);
    assert.equal(resRel.absPath, path.normalize(sampleDocx));

    const altWsDir = path.join(tmpRoot, 'ws-secondary');
    fs.mkdirSync(altWsDir, { recursive: true });
    const secondaryDocx = path.join(altWsDir, 'multi-ws.docx');
    fs.writeFileSync(secondaryDocx, 'PK\x03\x04ws2', 'utf8');
    const resMultiWs = bridgeMain.resolveDocViewerPath({
      rawPath: 'multi-ws.docx',
      workspaceHint: tmpRoot,
      workspaceHints: [tmpRoot, altWsDir],
    });
    assert.equal(resMultiWs.ok, true);
    assert.equal(resMultiWs.absPath, path.normalize(secondaryDocx));

    const resQueryUrl = bridgeMain.resolveDocViewerPath({
      rawPath: `file:///${sampleDocx.replace(/\\/g, '/')}?cacheBust=123#L4-L8`,
    });
    assert.equal(resQueryUrl.ok, true);
    assert.equal(resQueryUrl.absPath, path.normalize(sampleDocx));
    assert.equal(resQueryUrl.lineStart, 4);
    assert.equal(resQueryUrl.lineEnd, 8);

    const resMissing = bridgeMain.resolveDocViewerPath({ rawPath: path.join(tmpRoot, 'not-here.docx') });
    assert.equal(resMissing.exists, false);

    const resUnc = bridgeMain.resolveDocViewerPath({ rawPath: '\\\\evil-server\\share\\secret.docx' });
    assert.equal(resUnc.ok, false);
    assert.equal(resUnc.blocked, true);

    const serverCjs = resolveDocViewerServerCjs();
    assert.equal(fs.existsSync(serverCjs), true, `Missing built Doc Viewer server: ${serverCjs}`);
    const testDataDir = path.join(tmpRoot, 'plugin-data');
    const rt1 = await bridgeMain.getDocViewerRuntime({
      dataDir: testDataDir,
      serverCjsPath: serverCjs,
    });
    assert.equal(rt1.ok, true, `Expected bridge start ok: ${JSON.stringify(rt1)}`);
    assert.match(rt1.origin, /^http:\/\/127\.0\.0\.1:\d+$/);
    assert.ok(rt1.token.length >= 32);

    const rt2 = await bridgeMain.getDocViewerRuntime({
      dataDir: testDataDir,
      serverCjsPath: serverCjs,
    });
    assert.equal(rt2.ok, true);
    assert.equal(rt2.reused, true);
    assert.equal(rt2.origin, rt1.origin);

    const noClientPush = await bridgeMain.openInDocViewerBridge({
      path: sampleDocx,
      scope: 'c:router-empty',
      origin: rt1.origin,
      token: rt1.token,
    });
    assert.equal(noClientPush.ok, true);
    assert.equal(noClientPush.delivered, false);
    assert.equal(noClientPush.clients, 0);

    await new Promise((resolve, reject) => {
      let buf = '';
      const timer = setTimeout(() => {
        try { sseReq.destroy(); } catch {}
        reject(new Error('Timed out waiting for openInDocViewerBridge SSE event'));
      }, 5000);
      const sseReq = http.get(
        `${rt1.origin}/api/events?dv_token=${encodeURIComponent(rt1.token)}&dv_scope=${encodeURIComponent('c:router-test')}`,
        (sseRes) => {
          sseRes.setEncoding('utf8');
          sseRes.on('data', (chunk) => {
            buf += chunk;
            if (buf.includes('event: dv-open') && buf.includes('sample report.docx')) {
              clearTimeout(timer);
              try { sseReq.destroy(); } catch {}
              try { sseRes.destroy(); } catch {}
              resolve();
            }
          });
          sseRes.once('error', (err) => {
            clearTimeout(timer);
            reject(err);
          });
          setImmediate(async () => {
            try {
              const livePush = await bridgeMain.openInDocViewerBridge({
                path: sampleDocx,
                page: 3,
                scope: 'c:router-test',
                origin: rt1.origin,
                token: rt1.token,
              });
              assert.equal(livePush.ok, true);
              assert.equal(livePush.delivered, true);
              assert.ok(livePush.clients >= 1);
            } catch (err) {
              clearTimeout(timer);
              try { sseReq.destroy(); } catch {}
              reject(err);
            }
          });
        },
      );
      sseReq.on('error', (err) => {
        if (!buf.includes('event: dv-open')) {
          clearTimeout(timer);
          reject(err);
        }
      });
    });

    // 2b. Stale Viewer URL self-healing, anti-loop protection, clean mode & revive tracking
    const staleSampleUrl = 'http://127.0.0.1:59999/viewer?dv_token=olddeadtok&dv_path=D%3A%5Cdocs%5Ca.pdf&dv_scope=c%3Arecover1&dv_theme=dark';
    assert.ok(bridgeMain.parseStaleViewerUrl(staleSampleUrl), 'Valid Doc Viewer URL must parse');
    assert.equal(bridgeMain.parseStaleViewerUrl('http://127.0.0.1:3000/other?x=1'), null);
    assert.equal(bridgeMain.parseStaleViewerUrl('http://127.0.0.1:59999/viewer?dv_token=onlytoken'), null);

    const recoveredSample = bridgeMain.buildRecoveredViewerUrl(staleSampleUrl, rt1);
    const recoveredUrlObj = new URL(recoveredSample);
    assert.equal(recoveredUrlObj.origin, rt1.origin);
    assert.equal(recoveredUrlObj.searchParams.get('dv_token'), rt1.token);
    assert.equal(recoveredUrlObj.searchParams.get('dv_path'), 'D:\\docs\\a.pdf');
    assert.equal(recoveredUrlObj.searchParams.get('dv_scope'), 'c:recover1');
    assert.equal(recoveredUrlObj.searchParams.get('dv_restored'), '1');

    assert.equal(bridgeMain.readRestartBehavior(testDataDir), 'restore');
    fs.writeFileSync(
      path.join(testDataDir, 'state.json'),
      JSON.stringify({ settings: { restartBehavior: 'clean' } }),
      'utf8',
    );
    assert.equal(bridgeMain.readRestartBehavior(testDataDir), 'clean');
    const cleanPolicy = bridgeMain.getStartupPolicy({ dataDir: testDataDir });
    assert.equal(cleanPolicy.ok, true);
    assert.equal(cleanPolicy.restartBehavior, 'clean');
    assert.equal(cleanPolicy.runtime.origin, rt1.origin);

    const makeMockWc = (initialUrl = '') => {
      const listeners = new Map();
      let curUrl = initialUrl;
      return {
        stopCalls: 0,
        loadedUrls: [],
        getURL: () => curUrl,
        isDestroyed: () => false,
        stop() {
          this.stopCalls += 1;
        },
        loadURL(u) {
          this.loadedUrls.push(u);
          curUrl = u;
        },
        on(evt, fn) {
          if (!listeners.has(evt)) listeners.set(evt, []);
          listeners.get(evt).push(fn);
        },
        emit(evt, ...args) {
          for (const fn of listeners.get(evt) || []) fn(...args);
        },
      };
    };

    // Restore mode: did-start-navigation, did-fail-load (-102), did-navigate (403), ignore -3 & non-viewer, anti-loop cap
    {
      let fakeRuntime = { ok: true, origin: rt1.origin, token: rt1.token, reused: true };
      let getRuntimeCalls = 0;
      const diagRecords = [];
      const wcNav = makeMockWc();
      bridgeMain.attachViewerRecoveryToWebContents(wcNav, {
        dataDir: testDataDir,
        readBehavior: () => 'restore',
        readRuntime: () => null,
        getRuntime: async () => {
          getRuntimeCalls += 1;
          return fakeRuntime;
        },
        logDiag: (entry) => diagRecords.push(entry),
      });

      // Non-viewer localhost URL passes untouched
      wcNav.emit('did-start-navigation', { url: 'http://127.0.0.1:8080/dashboard', isInPlace: false, isMainFrame: true });
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(getRuntimeCalls, 0);
      assert.equal(wcNav.loadedUrls.length, 0);

      // Stale Doc Viewer navigation recovers automatically
      wcNav.emit('did-start-navigation', { url: staleSampleUrl, isInPlace: false, isMainFrame: true });
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(getRuntimeCalls, 1);
      assert.equal(wcNav.stopCalls, 1);
      assert.equal(wcNav.loadedUrls.length, 1);
      assert.ok(wcNav.loadedUrls[0].startsWith(rt1.origin + '/viewer?'));
      assert.ok(wcNav.loadedUrls[0].includes('dv_restored=1'));

      // did-fail-load ERR_ABORTED (-3) ignored; -102 triggers recovery
      wcNav.emit('did-fail-load', {}, -3, 'ERR_ABORTED', staleSampleUrl, true);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(getRuntimeCalls, 1);

      wcNav.emit('did-fail-load', {}, -102, 'ERR_CONNECTION_REFUSED', staleSampleUrl, true);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(getRuntimeCalls, 2);
      assert.equal(wcNav.loadedUrls.length, 2);

      // Third attempt within 10s hits MAX_RECOVERY_ATTEMPTS (2)
      wcNav.emit('did-fail-load', {}, -102, 'ERR_CONNECTION_REFUSED', staleSampleUrl, true);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(getRuntimeCalls, 2);
      assert.ok(diagRecords.some((d) => d.event === 'viewer_recover_failed' && d.reason === 'max_attempts_exceeded'));

      // did-navigate with HTTP 403 also triggers recovery
      const wc403 = makeMockWc();
      let calls403 = 0;
      bridgeMain.attachViewerRecoveryToWebContents(wc403, {
        dataDir: testDataDir,
        readBehavior: () => 'restore',
        readRuntime: () => ({ origin: rt1.origin, token: rt1.token }),
        getRuntime: async () => {
          calls403 += 1;
          return { ok: true, origin: rt1.origin, token: rt1.token };
        },
        logDiag: () => {},
      });
      wc403.emit('did-navigate', {}, staleSampleUrl, 403);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(calls403, 1);
      assert.equal(wc403.loadedUrls.length, 1);
    }

    // Clean mode: never calls getRuntime, loads notice URL, notifies Hub webContents
    {
      let cleanGetRuntimeCalls = 0;
      const cleanNotices = [];
      const wcClean = makeMockWc();
      bridgeMain.attachViewerRecoveryToWebContents(wcClean, {
        dataDir: testDataDir,
        readBehavior: () => 'clean',
        readRuntime: () => null,
        getRuntime: async () => {
          cleanGetRuntimeCalls += 1;
          return { ok: true, origin: rt1.origin, token: rt1.token };
        },
        notifyClean: (payload) => cleanNotices.push(payload),
        logDiag: () => {},
      });
      wcClean.emit('did-start-navigation', {
        url: 'http://127.0.0.1:59998/viewer?dv_token=deadtok&dv_path=D%3A%5Cdocs%5Ca.pdf&dv_scope=c%3Aclean-scope&dv_theme=dark',
        isInPlace: false,
        isMainFrame: true,
      });
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(cleanGetRuntimeCalls, 0, 'Clean mode must not spawn/fetch bridge runtime');
      assert.equal(wcClean.loadedUrls.length, 1);
      assert.ok(wcClean.loadedUrls[0].startsWith('data:text/html;charset=utf-8,'));
      assert.equal(cleanNotices.length, 1);
      assert.equal(cleanNotices[0].scope, 'c:clean-scope');
    }

    // openInDocViewerBridge revives tracked stale WebContents when SSE delivered === false
    {
      const reviveWc = makeMockWc('http://127.0.0.1:59997/viewer?dv_token=oldtok&dv_path=D%3A%5Cdead.pdf&dv_scope=c%3Arevive-scope');
      bridgeMain.attachViewerRecoveryToWebContents(reviveWc, {
        dataDir: testDataDir,
        readBehavior: () => 'restore',
        readRuntime: () => null,
        getRuntime: async () => ({ ok: true, origin: rt1.origin, token: rt1.token }),
        logDiag: () => {},
      });
      // Register reviveWc as stale in trackedViewerWcs via did-navigate 403 then consume revive with clean openInDocViewerBridge
      reviveWc.emit('did-navigate', {}, reviveWc.getURL(), 200);
      const reviveRes = await bridgeMain.openInDocViewerBridge({
        path: sampleDocx,
        scope: 'c:revive-scope',
        origin: rt1.origin,
        token: rt1.token,
      });
      assert.equal(reviveRes.ok, true);
      assert.equal(reviveRes.delivered, true);
      assert.equal(reviveRes.revived, true);
      assert.equal(reviveWc.loadedUrls.length, 1);
      const revivedParsed = new URL(reviveWc.loadedUrls[0]);
      assert.equal(revivedParsed.origin, rt1.origin);
      assert.equal(revivedParsed.searchParams.get('dv_token'), rt1.token);
      assert.equal(revivedParsed.searchParams.get('dv_path'), sampleDocx);
      assert.equal(revivedParsed.searchParams.get('dv_restored'), null);
      reviveWc.emit('destroyed');
    }

    bridgeMain.stopOwnedBridgeChild();
    console.log('✓ [2/6] 独立 IPC 桥接通道、路径解析、实时 SSE 推送、UNC 阻断、断线/重启自愈与真实 server.cjs 生命周期通过');

    // [3/5] 渲染层路由逻辑与 Mock DOM 拦截测试（仅点击对话内文档打开右侧栏，绝不自动接管或覆盖对话）
    const routerMod = require('../router-patch/doc-viewer-router.raw.cjs');
    const all24Exts = [
      'docx', 'doc', 'wps', 'dot', 'rtf', 'odt',
      'xlsx', 'xls', 'et', 'xlsm', 'xlsb', 'ods', 'csv', 'tsv',
      'pptx', 'ppt', 'dps', 'pdf', 'md', 'markdown', 'mdx', 'html', 'htm', 'xhtml',
    ];
    for (const ext of all24Exts) {
      assert.equal(routerMod.isSupportedDocViewerPath(`D:\\docs\\file.${ext}`), true, `ext ${ext} should be supported`);
    }
    assert.equal(routerMod.isSupportedDocViewerPath('C:\\Users\\demo\\.gemini\\antigravity\\brain\\abc\\walkthrough.md'), false);
    assert.equal(routerMod.isSupportedDocViewerPath('D:\\src\\app.ts'), false);
    assert.equal(routerMod.isSupportedDocViewerPath('https://example.com/a.pdf'), false);

    // 3a. 无自动接管回归：挂载和 DOM 变更时绝不自动请求 runtime、绝不覆盖对话或自动打开侧栏
    {
      const { doc, win, getObservers } = createMockDom();
      let getRuntimeCalls = 0;
      const openedCalls = [];
      const mockBridge = {
        getRuntime: async () => {
          getRuntimeCalls += 1;
          return { ok: true, origin: 'http://127.0.0.1:43210', token: 'tok123456' };
        },
        resolvePath: async ({ rawPath }) => ({
          ok: true,
          exists: true,
          absPath: routerMod.parseFileUriToPath(rawPath).filePath,
          lineStart: routerMod.parseFileUriToPath(rawPath).lineStart,
        }),
      };

      const auxSplit = doc.createElement('div');
      auxSplit.setAttribute('data-testid', 'aux-pane-split');
      const convoView = doc.createElement('div');
      convoView.setAttribute('data-testid', 'conversation-view');
      const shell = doc.createElement('div');
      shell.className = 'relative h-full w-full';
      shell.setAttribute('data-active-file-uri', 'file:///D:/reports/spec.docx');
      const binErr = doc.createElement('div');
      binErr.setAttribute('data-testid', 'binary-file-no-preview');
      binErr.textContent = 'Preview is not available for this file type';
      shell.appendChild(binErr);
      const chipInDom = doc.createElement('div');
      chipInDom.setAttribute('data-testid', 'user-message-document-chip');
      chipInDom.setAttribute('data-uri', 'file:///D:/reports/existing.pdf');
      convoView.appendChild(shell);
      convoView.appendChild(chipInDom);
      auxSplit.appendChild(convoView);
      doc.body.appendChild(auxSplit);

      const router = routerMod.createDocViewerRouter({
        window: win,
        document: doc,
        bridge: mockBridge,
        onOpenViewer: (info) => openedCalls.push(info),
      });
      router.mount();

      const dynamicMsgLink = doc.createElement('a');
      dynamicMsgLink.setAttribute('href', 'file:///D:/reports/new-in-chat.docx');
      convoView.appendChild(dynamicMsgLink);
      for (const obs of getObservers()) {
        obs.trigger([{ type: 'childList', target: convoView }]);
      }
      await new Promise((r) => setTimeout(r, 80));

      assert.equal(getRuntimeCalls, 0, 'Mounting or DOM mutations with docs must NEVER auto-fetch runtime');
      assert.equal(openedCalls.length, 0, 'Presence of documents in conversation must NEVER auto-open Doc Viewer');
      assert.equal(doc.querySelector('.ag-doc-viewer-aux-layer'), null, 'Legacy auto-overlay must not exist');
      assert.equal(doc.querySelector('.ag-doc-viewer-dock'), null, 'Dock must not open without click');
      assert.equal(doc.documentElement.getAttribute('data-ag-dv-dock-open'), null);
      router.destroy();
    }

    // 3b. 仅拦截对话区域内的文档点击，忽略侧栏/文件树/输入区/Diff/导航及无关纤维属性
    {
      const { doc, win } = createMockDom();
      const openedCalls = [];
      const mockBridge = {
        getRuntime: async () => ({ ok: true, origin: 'http://127.0.0.1:43210', token: 'tok123456' }),
        resolvePath: async ({ rawPath }) => ({
          ok: true,
          exists: true,
          absPath: routerMod.parseFileUriToPath(rawPath).filePath,
          lineStart: routerMod.parseFileUriToPath(rawPath).lineStart,
        }),
      };

      const router = routerMod.createDocViewerRouter({
        window: win,
        document: doc,
        bridge: mockBridge,
        onOpenViewer: (info) => openedCalls.push(info),
      });
      router.mount();

      let documentCaptureHits = 0;
      doc.addEventListener('click', () => {
        documentCaptureHits += 1;
      }, true);

      const convoView = doc.createElement('div');
      convoView.setAttribute('data-testid', 'conversation-view');
      doc.body.appendChild(convoView);

      const fileLink = doc.createElement('a');
      fileLink.setAttribute('href', 'file:///D:/reports/demo.docx');
      convoView.appendChild(fileLink);

      win.dispatchClick(fileLink);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(documentCaptureHits, 0, 'Conversation doc link click must be intercepted');
      assert.equal(openedCalls.length, 1);
      assert.ok(openedCalls[0].url.includes('dv_token=tok123456'));
      assert.ok(openedCalls[0].url.includes('demo.docx'));

      const docChip = doc.createElement('div');
      docChip.setAttribute('data-testid', 'user-message-document-chip');
      docChip.setAttribute('data-uri', 'file:///D:/reports/chip.pdf');
      convoView.appendChild(docChip);
      win.dispatchClick(docChip);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(documentCaptureHits, 0);
      assert.equal(openedCalls.length, 2);
      assert.ok(openedCalls[1].url.includes('chip.pdf'));

      win.dispatchClick(fileLink, { altKey: true });
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(documentCaptureHits, 1, 'Alt+Click must fall through to native listener');
      assert.equal(openedCalls.length, 2);

      const diffBox = doc.createElement('div');
      diffBox.className = 'monaco-diff-editor';
      const diffLink = doc.createElement('a');
      diffLink.setAttribute('href', 'file:///D:/reports/diff.md');
      diffBox.appendChild(diffLink);
      convoView.appendChild(diffBox);
      win.dispatchClick(diffLink);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(documentCaptureHits, 2, 'Diff view link must fall through');
      assert.equal(openedCalls.length, 2);

      const editableBox = doc.createElement('div');
      editableBox.setAttribute('contenteditable', 'true');
      const editLink = doc.createElement('a');
      editLink.setAttribute('href', 'file:///D:/reports/edit.docx');
      editableBox.appendChild(editLink);
      convoView.appendChild(editableBox);
      win.dispatchClick(editLink);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(documentCaptureHits, 3, 'Editable area must fall through');
      assert.equal(openedCalls.length, 2);

      const inputBox = doc.createElement('div');
      inputBox.setAttribute('data-testid', 'agent-input-box');
      const inputLink = doc.createElement('a');
      inputLink.setAttribute('href', 'file:///D:/reports/input.docx');
      inputBox.appendChild(inputLink);
      convoView.appendChild(inputBox);
      win.dispatchClick(inputLink);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(documentCaptureHits, 4, 'Agent input box must fall through');
      assert.equal(openedCalls.length, 2);

      const fileTree = doc.createElement('div');
      fileTree.setAttribute('data-testid', 'file-tree');
      const treeItem = doc.createElement('div');
      treeItem.setAttribute('role', 'treeitem');
      treeItem.setAttribute('data-uri', 'file:///D:/reports/tree.docx');
      fileTree.appendChild(treeItem);
      doc.body.appendChild(fileTree);
      win.dispatchClick(treeItem);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(documentCaptureHits, 5, 'File tree treeitem must fall through');
      assert.equal(openedCalls.length, 2);

      const sidePanel = doc.createElement('div');
      sidePanel.setAttribute('data-testid', 'side-panel');
      const sideLink = doc.createElement('a');
      sideLink.setAttribute('href', 'file:///D:/reports/side.docx');
      sidePanel.appendChild(sideLink);
      doc.body.appendChild(sidePanel);
      win.dispatchClick(sideLink);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(documentCaptureHits, 6, 'Side panel link must fall through');
      assert.equal(openedCalls.length, 2);

      const navEl = doc.createElement('nav');
      const convoList = doc.createElement('div');
      convoList.setAttribute('data-testid', 'conversation-list');
      const navLink = doc.createElement('a');
      navLink.setAttribute('href', 'file:///D:/reports/nav.docx');
      convoList.appendChild(navLink);
      navEl.appendChild(convoList);
      doc.body.appendChild(navEl);
      win.dispatchClick(navLink);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(documentCaptureHits, 7, 'Navigation/conversation-list link must fall through');
      assert.equal(openedCalls.length, 2);

      const outsideLink = doc.createElement('a');
      outsideLink.setAttribute('href', 'file:///D:/reports/outside.docx');
      doc.body.appendChild(outsideLink);
      win.dispatchClick(outsideLink);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(documentCaptureHits, 8, 'Link outside conversation-view must fall through');
      assert.equal(openedCalls.length, 2);

      const listItem = doc.createElement('div');
      listItem.setAttribute('role', 'listitem');
      listItem.textContent = 'Plain message list item';
      listItem.__reactFiber$test = {
        memoizedProps: {},
        return: {
          memoizedProps: { fileUri: 'file:///D:/reports/leaked-ancestor.docx', document: { uri: 'file:///D:/reports/leaked.docx' } },
          return: null,
        },
      };
      convoView.appendChild(listItem);
      win.dispatchClick(listItem);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(documentCaptureHits, 9, 'Plain role=listitem with ancestor fiber fileUri must NOT hijack click');
      assert.equal(openedCalls.length, 2);

      router.destroy();
    }

    // 3c. 无 conversation-view 时回退判定 .markdown-body 与独立链接作用域
    {
      const { doc, win } = createMockDom();
      const openedCalls = [];
      const mockBridge = {
        getRuntime: async () => ({ ok: true, origin: 'http://127.0.0.1:43210', token: 'tok123456' }),
        resolvePath: async ({ rawPath }) => ({
          ok: true,
          exists: true,
          absPath: routerMod.parseFileUriToPath(rawPath).filePath,
          lineStart: routerMod.parseFileUriToPath(rawPath).lineStart,
        }),
      };
      const router = routerMod.createDocViewerRouter({
        window: win,
        document: doc,
        bridge: mockBridge,
        onOpenViewer: (info) => openedCalls.push(info),
      });
      router.mount();

      let documentCaptureHits = 0;
      doc.addEventListener('click', () => {
        documentCaptureHits += 1;
      }, true);

      const mdBody = doc.createElement('div');
      mdBody.className = 'markdown-body';
      const mdLink = doc.createElement('a');
      mdLink.setAttribute('href', 'file:///D:/reports/md.docx');
      mdBody.appendChild(mdLink);
      doc.body.appendChild(mdBody);

      const bareOutside = doc.createElement('a');
      bareOutside.setAttribute('href', 'file:///D:/reports/bare-outside.docx');
      doc.body.appendChild(bareOutside);

      win.dispatchClick(bareOutside);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(documentCaptureHits, 1, 'Bare link outside conversation containers must fall through');
      assert.equal(openedCalls.length, 0);

      win.dispatchClick(mdLink);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(documentCaptureHits, 1);
      assert.equal(openedCalls.length, 1);
      assert.ok(openedCalls[0].url.includes('md.docx'));

      // React <button> 与 <span role="button"> 仅在 Fiber 属性中携带 URI 时应能识别打开
      const reactBtn = doc.createElement('button');
      reactBtn.textContent = '点击查看实验报告';
      reactBtn.__reactFiber$btn = {
        memoizedProps: { uri: 'file:///D:/reports/fiber-btn.docx' },
        return: null,
      };
      mdBody.appendChild(reactBtn);
      win.dispatchClick(reactBtn);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(openedCalls.length, 2);
      assert.ok(openedCalls[1].url.includes('fiber-btn.docx'));

      const roleBtn = doc.createElement('span');
      roleBtn.setAttribute('role', 'button');
      roleBtn.textContent = '报告附件';
      roleBtn.__reactFiber$span = {
        memoizedProps: { node: { properties: { href: 'file:///D:/reports/fiber-node.pdf' } } },
        return: null,
      };
      mdBody.appendChild(roleBtn);
      win.dispatchClick(roleBtn);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(openedCalls.length, 3);
      assert.ok(openedCalls[2].url.includes('fiber-node.pdf'));

      // 无 conversation-view / markdown-body / data-cascade-id 时：<main> 与 aux-pane-split 内链接可打开，而 aside / [data-active-file-uri] 仍拦截忽略
      const mainContainer = doc.createElement('main');
      const mainLink = doc.createElement('a');
      mainLink.setAttribute('href', 'file:///D:/reports/in-main.docx');
      mainContainer.appendChild(mainLink);
      doc.body.appendChild(mainContainer);

      const auxSplitNoView = doc.createElement('div');
      auxSplitNoView.setAttribute('data-testid', 'aux-pane-split');
      const auxLink = doc.createElement('a');
      auxLink.setAttribute('href', 'file:///D:/reports/in-aux-chat.pdf');
      auxSplitNoView.appendChild(auxLink);
      const auxActiveShell = doc.createElement('div');
      auxActiveShell.setAttribute('data-active-file-uri', 'file:///D:/reports/shell.docx');
      const shellInnerLink = doc.createElement('a');
      shellInnerLink.setAttribute('href', 'file:///D:/reports/shell-inner.docx');
      auxActiveShell.appendChild(shellInnerLink);
      auxSplitNoView.appendChild(auxActiveShell);
      doc.body.appendChild(auxSplitNoView);

      const asideEl = doc.createElement('aside');
      const asideLink = doc.createElement('a');
      asideLink.setAttribute('href', 'file:///D:/reports/in-aside.docx');
      asideEl.appendChild(asideLink);
      doc.body.appendChild(asideEl);

      win.dispatchClick(mainLink);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(openedCalls.length, 4);
      assert.ok(openedCalls[3].url.includes('in-main.docx'));

      win.dispatchClick(auxLink);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(openedCalls.length, 5);
      assert.ok(openedCalls[4].url.includes('in-aux-chat.pdf'));

      const hitsBeforeRejected = documentCaptureHits;
      win.dispatchClick(shellInnerLink);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(documentCaptureHits, hitsBeforeRejected + 1, 'Link inside [data-active-file-uri] aux shell must fall through');
      assert.equal(openedCalls.length, 5);

      win.dispatchClick(asideLink);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(documentCaptureHits, hitsBeforeRejected + 2, 'Link inside aside must fall through');
      assert.equal(openedCalls.length, 5);

      router.destroy();
    }

    // 3d. 原生 Redux 右侧栏打开与 slice 校验
    {
      const { doc, win } = createMockDom();
      const dispatched = [];
      const browserCtxCalls = [];
      const mockBridge = {
        getRuntime: async () => ({ ok: true, origin: 'http://127.0.0.1:43210', token: 'tok123456' }),
        resolvePath: async ({ rawPath }) => ({
          ok: true,
          exists: true,
          absPath: routerMod.parseFileUriToPath(rawPath).filePath,
          lineStart: routerMod.parseFileUriToPath(rawPath).lineStart,
        }),
      };

      const convoView = doc.createElement('div');
      convoView.setAttribute('data-testid', 'conversation-view');
      const link = doc.createElement('a');
      link.setAttribute('href', 'file:///D:/reports/redux-doc.docx');
      convoView.appendChild(link);
      doc.body.appendChild(convoView);

      const routerWithSlice = routerMod.createDocViewerRouter({
        window: win,
        document: doc,
        bridge: mockBridge,
        discoverHostBridge: () => ({
          reduxStore: {
            getState: () => ({
              sidePanelV2: { conversationPanes: {} },
              multiConvoLayout: {
                focusedPaneId: 'p1',
                rootNode: { type: 'pane', id: 'p1', cascadeId: '11111111-2222-3333-4444-555555555555' },
              },
            }),
            dispatch: (action) => dispatched.push(action),
          },
          browserCtx: {
            isBrowserPaneAvailable: true,
            openUrlInBrowserPane: (url, opts) => browserCtxCalls.push({ url, opts }),
          },
        }),
      });
      routerWithSlice.mount();
      win.dispatchClick(link);
      await new Promise((r) => setTimeout(r, 20));

      assert.equal(routerWithSlice.getState().lastOpenMode, 'redux');
      assert.equal(routerWithSlice.getState().hasDock, false);
      assert.ok(dispatched.some((a) => a.type === 'sidePanel/setSidePanelOpen' && a.payload?.isOpen === true));
      assert.ok(dispatched.some((a) => a.type === 'sidePanelV2/setContent' && a.payload?.tabId === 'agy-doc-viewer__main'));
      assert.ok(dispatched.some((a) => a.type === 'sidePanelV2/setActiveTab' && a.payload?.tabId === 'agy-doc-viewer__main'));
      assert.equal(browserCtxCalls.length, 1);
      assert.ok(browserCtxCalls[0].url.includes('redux-doc.docx'));
      assert.ok(browserCtxCalls[0].url.includes('dv_scope='));
      routerWithSlice.destroy();

      // 已存在 Doc Viewer 标签页时，点击第 2 篇文档应直接通过 openInViewer live 推送，不再重载 setContent
      const doc2Link = doc.createElement('a');
      doc2Link.setAttribute('href', 'file:///D:/reports/redux-doc-2.pdf');
      convoView.appendChild(doc2Link);

      const livePushCalls = [];
      const liveDispatched = [];
      const liveBrowserCtxCalls = [];
      const existingTabState = {
        sidePanelV2: {
          conversationPanes: {
            '11111111-2222-3333-4444-555555555555': {
              tabs: [
                {
                  id: 'agy-doc-viewer__main',
                  content: { customView: { customPaneKey: 'browser', serializedInputs: '{}' } },
                },
              ],
            },
          },
        },
        multiConvoLayout: {
          focusedPaneId: 'p1',
          rootNode: { type: 'pane', id: 'p1', cascadeId: '11111111-2222-3333-4444-555555555555' },
        },
      };
      const routerExistingLive = routerMod.createDocViewerRouter({
        window: win,
        document: doc,
        bridge: {
          ...mockBridge,
          openInViewer: async (params) => {
            livePushCalls.push(params);
            return { ok: true, delivered: true, clients: 1 };
          },
        },
        discoverHostBridge: () => ({
          reduxStore: {
            getState: () => existingTabState,
            dispatch: (action) => liveDispatched.push(action),
          },
          browserCtx: {
            isBrowserPaneAvailable: true,
            openUrlInBrowserPane: (url, opts) => liveBrowserCtxCalls.push({ url, opts }),
          },
        }),
      });
      routerExistingLive.mount();
      win.dispatchClick(doc2Link);
      await new Promise((r) => setTimeout(r, 25));
      assert.equal(routerExistingLive.getState().lastOpenMode, 'redux');
      assert.equal(livePushCalls.length, 1, 'Should push 2nd doc directly via openInViewer when tab already exists');
      assert.ok(livePushCalls[0].path.includes('redux-doc-2.pdf'));
      assert.equal(livePushCalls[0].scope, 'c:11111111-2222-3333-4444-555555555555');
      assert.ok(
        liveDispatched.some((a) => a.type === 'sidePanelV2/setActiveTab' && a.payload?.tabId === 'agy-doc-viewer__main'),
        'Should still ensure Doc Viewer tab is active',
      );
      assert.equal(
        liveDispatched.some((a) => a.type === 'sidePanelV2/setContent'),
        false,
        'Must NOT overwrite/reload sidePanelV2/setContent when live push succeeds',
      );
      assert.equal(liveBrowserCtxCalls.length, 0);
      routerExistingLive.destroy();

      // 当 existing tab 的实时推送返回 delivered: false（SSE 未连上）时，必须回退到 setContent + openUrlInBrowserPane(含 dv_scope)
      const fallbackPushCalls = [];
      const fallbackDispatched = [];
      const fallbackBrowserCtxCalls = [];
      const routerExistingFallback = routerMod.createDocViewerRouter({
        window: win,
        document: doc,
        bridge: {
          ...mockBridge,
          openInViewer: async (params) => {
            fallbackPushCalls.push(params);
            return { ok: true, delivered: false, clients: 0 };
          },
        },
        discoverHostBridge: () => ({
          reduxStore: {
            getState: () => existingTabState,
            dispatch: (action) => fallbackDispatched.push(action),
          },
          browserCtx: {
            isBrowserPaneAvailable: true,
            openUrlInBrowserPane: (url, opts) => fallbackBrowserCtxCalls.push({ url, opts }),
          },
        }),
      });
      routerExistingFallback.mount();
      win.dispatchClick(doc2Link);
      await new Promise((r) => setTimeout(r, 25));
      assert.equal(routerExistingFallback.getState().lastOpenMode, 'redux');
      assert.equal(fallbackPushCalls.length, 1);
      assert.ok(fallbackDispatched.some((a) => a.type === 'sidePanelV2/setContent'));
      assert.equal(fallbackBrowserCtxCalls.length, 1);
      assert.ok(fallbackBrowserCtxCalls[0].url.includes('redux-doc-2.pdf'));
      assert.ok(fallbackBrowserCtxCalls[0].url.includes('dv_scope='));
      routerExistingFallback.destroy();

      // Redux 缺失 sidePanel / sidePanelV2 时不得误报 redux，应回退到不覆盖对话的右侧栏 dock
      const routerNoSlice = routerMod.createDocViewerRouter({
        window: win,
        document: doc,
        bridge: mockBridge,
        discoverHostBridge: () => ({
          reduxStore: {
            getState: () => ({ unrelatedSlice: {} }),
            dispatch: () => {},
          },
          browserCtx: null,
        }),
      });
      routerNoSlice.mount();
      win.dispatchClick(link);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(routerNoSlice.getState().lastOpenMode, 'dock', 'Missing sidePanel slice must fall back to docked sidebar');
      assert.equal(routerNoSlice.getState().hasDock, true);
      routerNoSlice.destroy();

      // Redux sidePanelV2 reducer 无效（slice 未变更且未添加 tab、browserCtx=null）时必须降级到不覆盖对话的 dock，而非静默吞掉点击
      const fixedSidePanelV2 = { conversationPanes: {} };
      const routerNoopRedux = routerMod.createDocViewerRouter({
        window: win,
        document: doc,
        bridge: mockBridge,
        discoverHostBridge: () => ({
          reduxStore: {
            getState: () => ({ sidePanelV2: fixedSidePanelV2 }),
            dispatch: () => {},
          },
          browserCtx: null,
        }),
      });
      routerNoopRedux.mount();
      win.dispatchClick(link);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(routerNoopRedux.getState().lastOpenMode, 'dock', 'No-op Redux reducer must fall back to docked sidebar');
      assert.equal(routerNoopRedux.getState().hasDock, true);
      routerNoopRedux.destroy();

      // Redux sidePanelV2 mutation（仅 open，未实际添加 tab 且 browserCtx=null）时也必须降级到 dock
      let mutatedState = { sidePanelV2: { conversationPanes: {} } };
      const routerOpenOnlyRedux = routerMod.createDocViewerRouter({
        window: win,
        document: doc,
        bridge: mockBridge,
        discoverHostBridge: () => ({
          reduxStore: {
            getState: () => mutatedState,
            dispatch: (action) => {
              if (action.type === 'sidePanelV2/setSidePanelOpen') {
                mutatedState = { ...mutatedState, sidePanelV2: { ...mutatedState.sidePanelV2, homePane: { isOpen: true } } };
              }
            },
          },
          browserCtx: null,
        }),
      });
      routerOpenOnlyRedux.mount();
      win.dispatchClick(link);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(routerOpenOnlyRedux.getState().lastOpenMode, 'dock', 'sidePanelOpen-only mutation without tab must fall back to docked sidebar');
      assert.equal(routerOpenOnlyRedux.getState().hasDock, true);
      routerOpenOnlyRedux.destroy();
    }

    // 3g-extra. 点击路由回归：侧栏 data-cascade-id 污染、外层 side-panel 布局容器、clickable span / deep Fiber、javascript: href、antigravity://、/D:/、Shadow DOM 与诊断日志
    {
      const { doc, win } = createMockDom();
      const openedCalls = [];
      const diagEvents = [];
      const diagBridge = {
        getRuntime: async () => ({ ok: true, origin: 'http://127.0.0.1:43210', token: 'tok123456' }),
        resolvePath: async ({ rawPath }) => ({
          ok: true,
          exists: true,
          absPath: routerMod.parseFileUriToPath(rawPath).filePath,
          lineStart: routerMod.parseFileUriToPath(rawPath).lineStart,
        }),
        logDiag: async (entry) => {
          diagEvents.push(entry);
          return { ok: true };
        },
      };

      const routerExtra = routerMod.createDocViewerRouter({
        window: win,
        document: doc,
        bridge: diagBridge,
        onOpenViewer: (info) => openedCalls.push(info),
      });
      routerExtra.mount();
      assert.ok(diagEvents.some((e) => e.event === 'mount' && e.hasBridge === true), 'mount should emit diagnostic event');

      let fallthroughHits = 0;
      doc.addEventListener('click', () => {
        fallthroughHits += 1;
      }, true);

      // 1) 侧栏存在 [data-cascade-id] 且无 conversation-view 时，<main> 内链接仍必须拦截
      const sidebarNav = doc.createElement('nav');
      const sidebarCid = doc.createElement('div');
      sidebarCid.setAttribute('data-cascade-id', '11111111-2222-3333-4444-555555555555');
      sidebarNav.appendChild(sidebarCid);
      doc.body.appendChild(sidebarNav);

      // 2) 外层布局容器包含 side-panel 字样 + agent-input-box 时不得误杀主对话区，同时真实 side-panel 内链接仍放行
      const outerLayout = doc.createElement('div');
      outerLayout.setAttribute('data-testid', 'workspace-side-panel-layout');
      const composer = doc.createElement('div');
      composer.setAttribute('data-testid', 'agent-input-box');
      outerLayout.appendChild(composer);

      const mainEl = doc.createElement('main');
      outerLayout.appendChild(mainEl);

      const realSidePanel = doc.createElement('div');
      realSidePanel.setAttribute('data-testid', 'side-panel');
      const realSideLink = doc.createElement('a');
      realSideLink.setAttribute('href', 'file:///D:/reports/in-real-sidepanel.pdf');
      realSideLink.textContent = 'in-real-sidepanel.pdf';
      realSidePanel.appendChild(realSideLink);
      outerLayout.appendChild(realSidePanel);
      doc.body.appendChild(outerLayout);

      const mainLink = doc.createElement('a');
      mainLink.setAttribute('href', 'file:///D:/reports/in-main-with-sidebar-cid.pdf');
      mainLink.textContent = 'in-main-with-sidebar-cid.pdf';
      mainEl.appendChild(mainLink);

      win.dispatchClick(mainLink);
      await new Promise((r) => setTimeout(r, 25));
      assert.equal(fallthroughHits, 0, '<main> link inside workspace-side-panel-layout with sidebar cascade-id must be intercepted');
      assert.equal(openedCalls.length, 1);
      assert.ok(openedCalls[0].url.includes('in-main-with-sidebar-cid.pdf'));

      win.dispatchClick(realSideLink);
      await new Promise((r) => setTimeout(r, 25));
      assert.equal(fallthroughHits, 1, 'Real side-panel link must still fall through');
      assert.equal(openedCalls.length, 1);
      assert.ok(diagEvents.some((e) => e.event === 'click_miss' && e.reason === 'region_excluded'), 'Missed real side-panel doc link must record click_miss');

      // 3) Clickable <span class="text-blue-500"> + __reactProps$ onClick + depth 15 custom prop markdownFileHref
      const blueSpan = doc.createElement('span');
      blueSpan.className = 'text-blue-500';
      blueSpan.textContent = '实验3报告.pdf';
      let fiberChain = {
        memoizedProps: { markdownFileHref: 'file:///D:/reports/实验3报告.pdf' },
        return: null,
      };
      for (let d = 0; d < 15; d++) {
        fiberChain = { memoizedProps: { dummyLevel: d }, return: fiberChain };
      }
      blueSpan.__reactProps$test = { onClick: () => {} };
      blueSpan.__reactFiber$test = fiberChain;
      mainEl.appendChild(blueSpan);

      win.dispatchClick(blueSpan);
      await new Promise((r) => setTimeout(r, 25));
      assert.equal(fallthroughHits, 1, 'Clickable span with depth-15 Fiber URI must be intercepted');
      assert.equal(openedCalls.length, 2);
      assert.ok(decodeURIComponent(openedCalls[1].url).includes('实验3报告.pdf'));

      // 4) <a href="javascript:void(0)"> + Fiber node.properties.href
      const jsHrefLink = doc.createElement('a');
      jsHrefLink.setAttribute('href', 'javascript:void(0)');
      jsHrefLink.textContent = '实验3报告.pdf';
      jsHrefLink.__reactFiber$js = {
        memoizedProps: { node: { properties: { href: 'file:///D:/reports/js-link.pdf' } } },
        return: null,
      };
      mainEl.appendChild(jsHrefLink);

      win.dispatchClick(jsHrefLink);
      await new Promise((r) => setTimeout(r, 25));
      assert.equal(fallthroughHits, 1, 'javascript:void(0) link with Fiber URI must be intercepted');
      assert.equal(openedCalls.length, 3);
      assert.ok(openedCalls[2].url.includes('js-link.pdf'));

      // 5) antigravity://file/... 与 /D:/... 路径格式及中文裸路径识别
      const agyLink = doc.createElement('a');
      agyLink.setAttribute('href', 'antigravity://file/D:/reports/custom-scheme.pdf');
      mainEl.appendChild(agyLink);
      win.dispatchClick(agyLink);
      await new Promise((r) => setTimeout(r, 25));
      assert.equal(openedCalls.length, 4);
      assert.ok(openedCalls[3].url.includes('custom-scheme.pdf'));

      const slashWinLink = doc.createElement('a');
      slashWinLink.setAttribute('href', '/D:/reports/slash-win.pdf');
      mainEl.appendChild(slashWinLink);
      win.dispatchClick(slashWinLink);
      await new Promise((r) => setTimeout(r, 25));
      assert.equal(openedCalls.length, 5);
      assert.ok(openedCalls[4].url.includes('slash-win.pdf'));

      const bareCjk = routerMod.tokenizeBareFileTokens('请打开 docs/实验3报告.pdf#L2 查看');
      assert.equal(bareCjk.length, 1);
      assert.equal(bareCjk[0].filePath, 'docs/实验3报告.pdf');
      assert.equal(bareCjk[0].lineStart, 2);

      // 6) Shadow DOM composedPath 穿透
      const shadowHost = doc.createElement('div');
      mainEl.appendChild(shadowHost);
      const mockShadowRoot = { nodeType: 11, host: shadowHost };
      const shadowSpan = doc.createElement('span');
      shadowSpan.textContent = 'shadow-report.pdf';
      shadowSpan.setAttribute('data-uri', 'file:///D:/reports/shadow-report.pdf');
      shadowSpan.setAttribute('tabindex', '0');
      shadowSpan.parentNode = mockShadowRoot;
      win.dispatchClick(shadowHost, {
        composedPath: () => [shadowSpan, mockShadowRoot, shadowHost, mainEl, outerLayout, doc.body],
      });
      await new Promise((r) => setTimeout(r, 25));
      assert.equal(fallthroughHits, 1, 'Shadow DOM doc click via composedPath must be intercepted');
      assert.equal(openedCalls.length, 6);
      assert.ok(openedCalls[5].url.includes('shadow-report.pdf'));

      assert.ok(diagEvents.some((e) => e.event === 'click_hit'));
      assert.ok(diagEvents.some((e) => e.event === 'open_result' && e.mode === 'callback'));
      routerExtra.destroy();
    }

    // 3g-live. 真实 Antigravity DOM 回归：overview-panel-host 包裹 conversation-view 与 .inline-pill button，且 title 含 Copy；artifact-view 内嵌 .markdown-body 仍放行
    {
      const { doc, win } = createMockDom();
      const openedCalls = [];
      const diagEvents = [];
      const liveBridge = {
        getRuntime: async () => ({ ok: true, origin: 'http://127.0.0.1:43210', token: 'tok123456' }),
        resolvePath: async ({ rawPath }) => ({
          ok: true,
          exists: true,
          absPath: routerMod.parseFileUriToPath(rawPath).filePath,
          lineStart: routerMod.parseFileUriToPath(rawPath).lineStart,
        }),
        logDiag: async (entry) => {
          diagEvents.push(entry);
          return { ok: true };
        },
      };

      const routerLive = routerMod.createDocViewerRouter({
        window: win,
        document: doc,
        bridge: liveBridge,
        onOpenViewer: (info) => openedCalls.push(info),
      });
      routerLive.mount();

      let fallthroughHits = 0;
      doc.addEventListener('click', () => {
        fallthroughHits += 1;
      }, true);

      const overviewHost = doc.createElement('div');
      overviewHost.setAttribute('data-testid', 'overview-panel-host');
      const auxSplit = doc.createElement('div');
      auxSplit.setAttribute('data-testid', 'aux-pane-split');
      const convView = doc.createElement('div');
      convView.setAttribute('data-testid', 'conversation-view');
      const agentResp = doc.createElement('div');
      agentResp.setAttribute('data-testid', 'agent-response');
      const ul = doc.createElement('ul');
      const li = doc.createElement('li');
      const bdi = doc.createElement('bdi');
      bdi.className = 'context-scope-mention';
      const pillBtn = doc.createElement('button');
      pillBtn.className = 'select-none inline-flex inline-pill';
      pillBtn.setAttribute('title', 'd:\\日常任务\\实验3报告 - Copy.pdf');
      pillBtn.setAttribute(
        'data-uri',
        'file:///d%3A/%E6%97%A5%E5%B8%B8%E4%BB%BB%E5%8A%A1/202405566406-%E6%9B%BE%E5%87%AF%E9%94%8B-%E5%AE%9E%E9%AA%8C3%E6%8A%A5%E5%91%8A.pdf',
      );
      const pillSpan = doc.createElement('span');
      pillSpan.textContent = '202405566406-曾凯锋-实验3报告.pdf';
      pillBtn.appendChild(pillSpan);
      bdi.appendChild(pillBtn);
      li.appendChild(bdi);
      ul.appendChild(li);
      agentResp.appendChild(ul);
      convView.appendChild(agentResp);

      const artifactView = doc.createElement('div');
      artifactView.setAttribute('data-testid', 'artifact-view');
      const artifactMd = doc.createElement('div');
      artifactMd.className = 'markdown-body';
      const artifactLink = doc.createElement('a');
      artifactLink.setAttribute('href', 'file:///D:/reports/in-artifact-view.pdf');
      artifactLink.textContent = 'artifact.pdf';
      artifactMd.appendChild(artifactLink);
      artifactView.appendChild(artifactMd);

      auxSplit.appendChild(convView);
      auxSplit.appendChild(artifactView);
      overviewHost.appendChild(auxSplit);
      doc.body.appendChild(overviewHost);

      // 1) 点击内层 span（外层 button 含 inline-pill 与带 Copy 的 title，更外层是 overview-panel-host）必须被拦截打开
      win.dispatchClick(pillSpan);
      await new Promise((r) => setTimeout(r, 25));
      assert.equal(fallthroughHits, 0, 'Inner span click inside .inline-pill wrapped by overview-panel-host must be intercepted');
      assert.equal(openedCalls.length, 1);
      assert.ok(decodeURIComponent(openedCalls[0].url).includes('实验3报告.pdf'));

      // 2) 直接点击 button.inline-pill 也必须被拦截打开
      win.dispatchClick(pillBtn);
      await new Promise((r) => setTimeout(r, 25));
      assert.equal(fallthroughHits, 0, 'Direct button.inline-pill click must be intercepted');
      assert.equal(openedCalls.length, 2);

      // 2b) 直接点击 <bdi class="context-scope-mention"> 边缘包裹元素也必须被拦截打开
      win.dispatchClick(bdi);
      await new Promise((r) => setTimeout(r, 25));
      assert.equal(fallthroughHits, 0, 'Clicking bdi.context-scope-mention wrapper must be intercepted');
      assert.equal(openedCalls.length, 3);

      // 3) 点击 artifact-view（内部含 .markdown-body）中的链接必须继续放行并记录 artifact-view matchedRule
      win.dispatchClick(artifactLink);
      await new Promise((r) => setTimeout(r, 25));
      assert.equal(fallthroughHits, 1, 'Link inside artifact-view with .markdown-body must remain hard_excluded');
      assert.equal(openedCalls.length, 3);
      assert.ok(
        diagEvents.some(
          (e) => e.event === 'click_miss' && e.reason === 'hard_excluded' && String(e.matchedRule).includes('artifact-view'),
        ),
        'artifact-view click_miss must record artifact-view in matchedRule',
      );

      routerLive.destroy();
    }

    // 3e. resolvePath 返回不存在文件时不得打开且弹出明确提示（且严格居中定位在对话区内，不被右侧 WebContentsView 遮挡）
    {
      const { doc, win } = createMockDom();
      const missingBridge = {
        getRuntime: async () => ({ ok: true, origin: 'http://127.0.0.1:43210', token: 'tok123456' }),
        resolvePath: async () => ({ ok: false, exists: false }),
      };
      const convoView = doc.createElement('div');
      convoView.setAttribute('data-testid', 'conversation-view');
      convoView._rect = { left: 260, top: 40, width: 520, height: 860, right: 780, bottom: 900 };
      const link = doc.createElement('a');
      link.setAttribute('href', 'file:///D:/reports/missing.docx');
      convoView.appendChild(link);
      doc.body.appendChild(convoView);

      const routerMissing = routerMod.createDocViewerRouter({
        window: win,
        document: doc,
        bridge: missingBridge,
        discoverHostBridge: () => ({ browserCtx: null, reduxStore: null }),
      });
      routerMissing.mount();
      win.dispatchClick(link);
      await new Promise((r) => setTimeout(r, 20));
      assert.equal(routerMissing.getState().lastOpenMode, 'failed');
      assert.equal(routerMissing.getState().lastOpenError, 'file_not_found');
      assert.equal(routerMissing.getState().hasDock, false);
      assert.ok(
        routerMissing.getState().lastNotice.includes('对应文件已被删除或者移动至其他目录'),
        'lastNotice must describe deleted/moved file',
      );
      const toastPortal = doc.getElementById('ag-doc-viewer-toast-portal');
      const auxPortal = doc.getElementById('ag-doc-viewer-aux-portal');
      assert.ok(toastPortal, 'Toast must render inside dedicated #ag-doc-viewer-toast-portal');
      assert.ok(
        String(toastPortal.style?.cssText || '').includes('z-index:2147483647'),
        'Toast portal must have z-index:2147483647',
      );
      const toastEl = doc.querySelector('[data-testid="ag-doc-viewer-toast"]');
      assert.ok(toastEl, 'Missing file must render router toast');
      assert.equal(toastEl.parentElement, toastPortal, 'Toast must be mounted directly under #ag-doc-viewer-toast-portal');
      assert.ok(!auxPortal || !auxPortal.querySelector('[data-testid="ag-doc-viewer-toast"]'), 'Toast must not be trapped inside #ag-doc-viewer-aux-portal');
      assert.equal(toastEl.getAttribute('data-toast-region'), 'conversation');
      assert.equal(toastEl.style.left, '520px');
      assert.equal(toastEl.style.right, 'auto');
      assert.equal(toastEl.style.transform, 'translateX(-50%)');
      assert.ok(parseInt(toastEl.style.top, 10) >= 48, 'Toast top must stay below window titlebar');
      const maxWidthSplit = parseInt(toastEl.style.maxWidth, 10);
      assert.ok(
        520 + maxWidthSplit / 2 <= 780 && 520 - maxWidthSplit / 2 >= 260,
        `Split-pane toast [${520 - maxWidthSplit / 2}, ${520 + maxWidthSplit / 2}] must stay inside conversation column [260, 780]`,
      );
      const toastTitle = toastEl.querySelector('.ag-doc-viewer-toast-title');
      const toastPath = toastEl.querySelector('.ag-doc-viewer-toast-path');
      assert.ok(toastTitle && toastTitle.textContent.includes('对应文件已被删除或者移动至其他目录'));
      assert.ok(toastPath && toastPath.textContent.includes('missing.docx'));

      // 窄对话列：toast 最大宽度和居中位置仍须完全落在对话区 [260, 560] 内
      convoView._rect = { left: 260, top: 40, width: 300, height: 860, right: 560, bottom: 900 };
      win.dispatchClick(link);
      await new Promise((r) => setTimeout(r, 20));
      const narrowToastEl = doc.querySelector('[data-testid="ag-doc-viewer-toast"]');
      assert.ok(narrowToastEl);
      assert.equal(narrowToastEl.getAttribute('data-toast-region'), 'conversation');
      assert.equal(narrowToastEl.style.left, '410px');
      const narrowMaxWidth = parseInt(narrowToastEl.style.maxWidth, 10);
      assert.ok(narrowMaxWidth <= 268, `Narrow conversation column toast maxWidth (${narrowMaxWidth}) must <= 268`);
      assert.ok(
        410 + narrowMaxWidth / 2 <= 560 && 410 - narrowMaxWidth / 2 >= 260,
        'Narrow toast must remain strictly inside conversation column [260, 560]',
      );

      // 不对称宽容器防护：当外层 conversation-view 跨全屏 [260, 1440] 而输入栏 agent-input-box 仅占 [300, 740] 时，右边界不得侵入右侧 WebContentsView 区域
      convoView._rect = { left: 260, top: 40, width: 1180, height: 860, right: 1440, bottom: 900 };
      const composerBox = doc.createElement('div');
      composerBox.setAttribute('data-testid', 'agent-input-box');
      composerBox._rect = { left: 300, top: 760, width: 440, height: 80, right: 740, bottom: 840 };
      convoView.appendChild(composerBox);
      win.dispatchClick(link);
      await new Promise((r) => setTimeout(r, 20));
      const asymToastEl = doc.querySelector('[data-testid="ag-doc-viewer-toast"]');
      assert.ok(asymToastEl);
      assert.equal(asymToastEl.getAttribute('data-toast-region'), 'conversation');
      const asymCenterX = parseInt(asymToastEl.style.left, 10);
      const asymMaxWidth = parseInt(asymToastEl.style.maxWidth, 10);
      assert.ok(
        asymCenterX + asymMaxWidth / 2 <= 820,
        `Asymmetry guard must keep toast right edge (${asymCenterX + asymMaxWidth / 2}) safely left of right-pane WebContentsView (<= 820)`,
      );

      asymToastEl.querySelector('[data-testid="ag-doc-viewer-toast-close"]').click();
      assert.equal(doc.querySelector('[data-testid="ag-doc-viewer-toast"]'), null, 'Toast close button should dismiss toast');
      routerMissing.destroy();
      assert.equal(doc.getElementById('ag-doc-viewer-toast-portal'), null, 'destroy() must remove #ag-doc-viewer-toast-portal');
    }

    // 3f. 不覆盖对话的右侧栏兜底模式（分栏留白 CSS、iframe 复用、主题同步与关闭清理）
    {
      const { doc, win, dispatchedMessages, getObservers } = createMockDom();
      const mockBridge = {
        getRuntime: async () => ({ ok: true, origin: 'http://127.0.0.1:43210', token: 'tok123456' }),
        resolvePath: async ({ rawPath }) => ({
          ok: true,
          exists: true,
          absPath: routerMod.parseFileUriToPath(rawPath).filePath,
          lineStart: routerMod.parseFileUriToPath(rawPath).lineStart,
        }),
      };

      const dockRouter = routerMod.createDocViewerRouter({
        window: win,
        document: doc,
        bridge: mockBridge,
        discoverHostBridge: () => ({ browserCtx: null, reduxStore: null }),
      });
      dockRouter.mount();

      const styleEl = doc.getElementById('ag-doc-viewer-router-css');
      assert.ok(styleEl && styleEl.textContent.includes('padding-right:var(--ag-dv-dock-width'));
      assert.ok(styleEl.textContent.includes('max-width:calc(100vw - var(--ag-dv-dock-width'));

      const convoView = doc.createElement('div');
      convoView.setAttribute('data-testid', 'conversation-view');
      const dockLink1 = doc.createElement('a');
      dockLink1.setAttribute('href', 'file:///D:/reports/dock1.docx');
      const dockLink2 = doc.createElement('a');
      dockLink2.setAttribute('href', 'file:///D:/reports/dock2.pdf');
      convoView.appendChild(dockLink1);
      convoView.appendChild(dockLink2);
      doc.body.appendChild(convoView);

      win.dispatchClick(dockLink1);
      await new Promise((r) => setTimeout(r, 20));

      const st1 = dockRouter.getState();
      assert.equal(st1.lastOpenMode, 'dock');
      assert.equal(st1.hasDock, true);
      assert.ok(st1.dockWidth > 0 && st1.dockWidth < win.innerWidth, 'Dock width must leave space for conversation');
      assert.equal(doc.documentElement.getAttribute('data-ag-dv-dock-open'), '1');
      assert.equal(doc.documentElement.style['--ag-dv-dock-width'], `${st1.dockWidth}px`);

      const dockEl = doc.querySelector('.ag-doc-viewer-dock');
      assert.ok(dockEl, 'Docked right sidebar element should mount');
      const dockFrame = dockEl.querySelector('[data-testid="ag-doc-viewer-dock-iframe"]');
      assert.ok(dockFrame && dockFrame.src.includes('/viewer?') && dockFrame.src.includes('dock1.docx'));

      win.dispatchMessage(dockFrame.contentWindow, { type: 'ag-doc-viewer-ready' });
      win.dispatchClick(dockLink2);
      await new Promise((r) => setTimeout(r, 20));
      assert.ok(
        dispatchedMessages.some((m) => m.msg.type === 'ag-doc-viewer-open' && m.msg.path.includes('dock2.pdf')),
        'Clicking second document should reuse docked iframe via ag-doc-viewer-open',
      );

      doc.documentElement.setAttribute('data-theme', 'light');
      for (const obs of getObservers()) {
        obs.trigger([{ type: 'attributes', target: doc.documentElement, attributeName: 'data-theme' }]);
      }
      assert.ok(
        dispatchedMessages.some((m) => m.msg.type === 'ag-doc-viewer-theme' && m.msg.theme === 'light'),
        'Theme change should broadcast ag-doc-viewer-theme to docked iframe',
      );

      dockEl.querySelector('[data-testid="ag-doc-viewer-dock-close"]').click();
      assert.equal(doc.querySelector('.ag-doc-viewer-dock'), null, 'Close button should unmount docked sidebar');
      assert.equal(dockRouter.getState().hasDock, false);
      assert.equal(dockRouter.getState().dockWidth, 0);
      assert.equal(doc.documentElement.getAttribute('data-ag-dv-dock-open'), null);
      assert.equal(doc.documentElement.style['--ag-dv-dock-width'], undefined);
      dockRouter.destroy();
    }

    // 3h. Regression: auto-mount on https://127.0.0.1 Hub origin while skipping self /viewer?dv_token=...
    const routerSource = fs.readFileSync(path.join(ROUTER_PATCH_DIR, 'doc-viewer-router.raw.cjs'), 'utf8');
    const hubDom = createMockDom();
    hubDom.win.window = hubDom.win;
    hubDom.win.top = hubDom.win;
    hubDom.win.globalThis = hubDom.win;
    hubDom.win.location = new URL('https://127.0.0.1:54321/c/11111111-2222-3333-4444-555555555555');
    hubDom.win.URL = URL;
    hubDom.win.URLSearchParams = URLSearchParams;
    hubDom.win.setTimeout = setTimeout;
    hubDom.win.clearTimeout = clearTimeout;
    hubDom.win.console = console;
    vm.runInNewContext(routerSource, hubDom.win);
    assert.equal(hubDom.win.__agyDocViewerRouterInstalled, true, 'Router must auto-mount on https://127.0.0.1 Hub window');
    assert.equal(hubDom.win.__agyDocViewerRouter.getState().mounted, true);
    hubDom.win.__agyDocViewerRouter.destroy();

    const selfViewerDom = createMockDom();
    selfViewerDom.win.window = selfViewerDom.win;
    selfViewerDom.win.top = selfViewerDom.win;
    selfViewerDom.win.globalThis = selfViewerDom.win;
    selfViewerDom.win.location = new URL('http://127.0.0.1:51401/viewer?dv_token=secret123');
    selfViewerDom.win.URL = URL;
    selfViewerDom.win.URLSearchParams = URLSearchParams;
    selfViewerDom.win.setTimeout = setTimeout;
    selfViewerDom.win.clearTimeout = clearTimeout;
    selfViewerDom.win.console = console;
    vm.runInNewContext(routerSource, selfViewerDom.win);
    assert.notEqual(selfViewerDom.win.__agyDocViewerRouterInstalled, true, 'Router must skip mounting inside its own /viewer?dv_token= frame');

    // 3i. Hub clean-mode startup policy & onCleanStaleTab removes stale agy-doc-viewer__main tab, while restore keeps it
    {
      const cid = '22222222-3333-4444-5555-666666666666';
      const staleSerializedInputs = JSON.stringify({
        tabId: 'agy-doc-viewer__main',
        initialUrl: 'http://127.0.0.1:58888/viewer?dv_token=oldtok123&dv_path=D%3A%5Ca.pdf&dv_scope=c%3A' + cid,
      });
      const makePaneState = () => ({
        sidePanelV2: {
          conversationPanes: {
            [cid]: {
              isOpen: true,
              activeTabId: 'agy-doc-viewer__main',
              tabs: [
                {
                  id: 'agy-doc-viewer__main',
                  content: { type: 'customView', customView: { customPaneKey: 'browser', serializedInputs: staleSerializedInputs } },
                },
              ],
            },
          },
        },
      });

      // Restore mode leaves stale tab untouched and never calls getRuntime on mount
      const restoreDom = createMockDom();
      let restoreRuntimeCalls = 0;
      const restoreDispatched = [];
      const restoreRouter = routerMod.createDocViewerRouter({
        window: restoreDom.win,
        document: restoreDom.doc,
        bridge: {
          getRuntime: async () => {
            restoreRuntimeCalls += 1;
            return { ok: true, origin: 'http://127.0.0.1:43210', token: 'tok' };
          },
          resolvePath: async () => ({ ok: true, exists: true }),
          getStartupPolicy: async () => ({ ok: true, restartBehavior: 'restore', runtime: null }),
          onCleanStaleTab: () => () => {},
        },
        discoverHostBridge: () => ({
          reduxStore: {
            getState: () => makePaneState(),
            dispatch: (a) => restoreDispatched.push(a),
          },
          browserCtx: { closeTab: () => {} },
        }),
      });
      restoreRouter.mount();
      await new Promise((r) => setTimeout(r, 560));
      assert.equal(restoreRuntimeCalls, 0, 'Restore startup policy must not trigger getRuntime on mount');
      assert.equal(
        restoreDispatched.some((a) => a.type === 'sidePanelV2/closeTab' || a.type === 'sidePanelV2/removeTab'),
        false,
        'Restore mode must not close stale Doc Viewer tab',
      );
      restoreRouter.destroy();

      // Clean mode (via onCleanStaleTab and via getStartupPolicy) removes stale tab & closes empty panel
      const cleanDom = createMockDom();
      const cleanDispatched = [];
      const closeBrowserCalls = [];
      let emitCleanStale = null;
      const cleanRouter = routerMod.createDocViewerRouter({
        window: cleanDom.win,
        document: cleanDom.doc,
        bridge: {
          getRuntime: async () => ({ ok: true, origin: 'http://127.0.0.1:43210', token: 'tok' }),
          resolvePath: async () => ({ ok: true, exists: true }),
          getStartupPolicy: async () => ({ ok: true, restartBehavior: 'clean', runtime: null }),
          onCleanStaleTab: (cb) => {
            emitCleanStale = cb;
            return () => {};
          },
        },
        discoverHostBridge: () => ({
          reduxStore: {
            getState: () => makePaneState(),
            dispatch: (a) => cleanDispatched.push(a),
          },
          browserCtx: {
            openUrlInBrowserPane: () => true,
            closeTab: (tabId, treeId) => closeBrowserCalls.push({ tabId, treeId }),
          },
        }),
      });
      cleanRouter.mount();
      assert.ok(typeof emitCleanStale === 'function', 'Router must subscribe to onCleanStaleTab');
      emitCleanStale({ scope: `c:${cid}`, reason: 'stale_navigation' });
      assert.ok(closeBrowserCalls.some((c) => c.tabId === 'agy-doc-viewer__main'));
      assert.ok(cleanDispatched.some((a) => a.type === 'sidePanelV2/closeTab' && a.payload?.tabId === 'agy-doc-viewer__main'));
      assert.ok(cleanDispatched.some((a) => a.type === 'sidePanelV2/removeTab' && a.payload?.tabId === 'agy-doc-viewer__main'));
      assert.ok(cleanDispatched.some((a) => a.type === 'sidePanelV2/setSidePanelOpen' && a.payload?.isOpen === false));

      cleanDispatched.length = 0;
      closeBrowserCalls.length = 0;
      await new Promise((r) => setTimeout(r, 560));
      assert.ok(cleanDispatched.some((a) => a.type === 'sidePanelV2/closeTab'), 'Clean startup policy must sweep stale tabs');
      cleanRouter.destroy();
    }

    console.log('✓ [3/6] 渲染层 24 种扩展名拦截、无自动接管、仅点击对话打开不覆盖右侧栏与 Hub 挂载通过');

    // [4/5] 独立 mock app.asar 两次幂等安装、--check-only、校验与精确卸载
    const applyDvPath = path.join(ROUTER_PATCH_DIR, 'apply-doc-viewer-router.mjs');
    const revertDvPath = path.join(ROUTER_PATCH_DIR, 'revert-doc-viewer-router.mjs');
    const verifyDvPath = path.join(ROUTER_PATCH_DIR, 'verify-doc-viewer-router.mjs');

    const solo = createMockAsarInstall(tmpRoot, 'solo');
    assertNodeOk(applyDvPath, ['--dir', solo.appDir, '--quiet'], 'apply-doc-viewer-router #1');
    assertNodeOk(applyDvPath, ['--dir', solo.appDir, '--quiet'], 'apply-doc-viewer-router #2');
    assertNodeOk(applyDvPath, ['--dir', solo.appDir, '--check-only'], 'apply-doc-viewer-router --check-only');
    assertNodeOk(verifyDvPath, ['--dir', solo.appDir], 'verify-doc-viewer-router');

    const soloInspectDir = path.join(tmpRoot, 'solo-inspect');
    execSync(`${ASAR_CMD} extract "${solo.asarPath}" "${soloInspectDir}"`, { stdio: 'pipe' });
    const patchedUtils = fs.readFileSync(path.join(soloInspectDir, 'dist', 'utils.js'), 'utf8');
    const createWindowAnchorIdx = patchedUtils.indexOf('Failed to initialize Hub WebContents');
    const injectedRouterIdx = patchedUtils.indexOf('__runAgyDocViewerRouter');
    assert.ok(createWindowAnchorIdx !== -1 && injectedRouterIdx > createWindowAnchorIdx, 'utils.js injection must target createWindow instead of loadHubWindowUrl');
    fs.rmSync(soloInspectDir, { recursive: true, force: true });

    assert.equal(sha256File(solo.origPath), solo.stockSha, 'app.asar.orig must match stock mock asar');

    assertNodeOk(revertDvPath, ['--dir', solo.appDir, '--quiet'], 'revert-doc-viewer-router');
    assert.equal(inspectAsarEntry(solo.asarPath, ['dist', 'docViewerRouter.js']), null);
    assert.equal(inspectAsarEntry(solo.asarPath, ['dist', 'docViewerBridgeMain.js']), null);
    const checkAfterRevert = runNodeScript(applyDvPath, ['--dir', solo.appDir, '--check-only']);
    assert.equal(checkAfterRevert.status, 2, 'check-only should return 2 after revert');
    console.log('✓ [4/6] mock app.asar 独立两次幂等安装、校验与精确卸载通过');

    // [5/5] 与 antigravity-zh-patch 双向安装顺序共存及独立卸载测试
    const zhPatchDir = resolveAntigravityZhPatchDir();
    if (!zhPatchDir) {
      console.log('- [5/5] 未检测到同级 antigravity-zh-patch 仓库，跳过双补丁共存联调（独立检查已全部通过）');
    } else {
      const applyZhPath = path.join(zhPatchDir, 'apply-antigravity-zh.mjs');
      const verifyZhPath = path.join(zhPatchDir, 'verify-patch.mjs');

      // 顺序 A: 先汉化 -> 再 Doc Viewer -> 重跑汉化不破坏 Doc Viewer -> 精确卸载 Doc Viewer 不破坏汉化
      const orderA = createMockAsarInstall(tmpRoot, 'coexist-a');
      assertNodeOk(applyZhPath, ['--dir', orderA.appDir, '--quiet'], 'Order A: apply-zh #1');
      assertNodeOk(applyDvPath, ['--dir', orderA.appDir, '--quiet'], 'Order A: apply-dv #1');
      assertNodeOk(verifyZhPath, ['--dir', orderA.appDir], 'Order A: verify-zh after dv');
      assertNodeOk(verifyDvPath, ['--dir', orderA.appDir], 'Order A: verify-dv after dv');
      assert.equal(sha256File(orderA.origPath), orderA.stockSha, 'Order A: app.asar.orig preserved');

      assertNodeOk(applyZhPath, ['--dir', orderA.appDir, '--quiet', '--force'], 'Order A: re-apply zh (--force)');
      assertNodeOk(verifyZhPath, ['--dir', orderA.appDir], 'Order A: verify-zh after zh re-apply');
      assertNodeOk(verifyDvPath, ['--dir', orderA.appDir], 'Order A: verify-dv preserved after zh re-apply');

      assertNodeOk(revertDvPath, ['--dir', orderA.appDir, '--quiet'], 'Order A: surgical revert dv');
      assertNodeOk(verifyZhPath, ['--dir', orderA.appDir], 'Order A: verify-zh preserved after dv revert');
      assert.equal(inspectAsarEntry(orderA.asarPath, ['dist', 'docViewerRouter.js']), null);
      assert.equal(inspectAsarEntry(orderA.asarPath, ['dist', 'docViewerBridgeMain.js']), null);
      assert.equal(
        runNodeScript(applyDvPath, ['--dir', orderA.appDir, '--check-only']).status,
        2,
        'Order A: check-only must be 2 after dv revert',
      );

      // 顺序 B: 先 Doc Viewer -> 再汉化（不得覆盖 orig）-> 重跑 Doc Viewer 不破坏汉化
      const orderB = createMockAsarInstall(tmpRoot, 'coexist-b');
      assertNodeOk(applyDvPath, ['--dir', orderB.appDir, '--quiet'], 'Order B: apply-dv #1');
      assertNodeOk(applyZhPath, ['--dir', orderB.appDir, '--quiet'], 'Order B: apply-zh #1');
      assert.equal(sha256File(orderB.origPath), orderB.stockSha, 'Order B: app.asar.orig must match stock asar');
      assertNodeOk(verifyZhPath, ['--dir', orderB.appDir], 'Order B: verify-zh after dv+zh');
      assertNodeOk(verifyDvPath, ['--dir', orderB.appDir], 'Order B: verify-dv after dv+zh');

      assertNodeOk(applyDvPath, ['--dir', orderB.appDir, '--quiet', '--force'], 'Order B: re-apply dv (--force)');
      assertNodeOk(verifyZhPath, ['--dir', orderB.appDir], 'Order B: verify-zh preserved after dv re-apply');
      assertNodeOk(verifyDvPath, ['--dir', orderB.appDir], 'Order B: verify-dv after dv re-apply');

      console.log('✓ [5/6] antigravity-zh-patch 双方向顺序共存、重打互不覆盖与精确卸载联调全部通过');
    }

    // [6/6] 隔离沙箱下的 Windows 自动运行配置与双补丁共享启动器测试
    if (process.platform !== 'win32') {
      console.log('- [6/6] 非 Windows 平台跳过 Windows 自动运行测试');
    } else {
      const setupDvPath = path.join(ROUTER_PATCH_DIR, 'setup-autostart.mjs');
      const autoTestRoot = path.join(tmpRoot, 'autostart-sandbox');
      const autoAppDir = path.join(autoTestRoot, 'mock-antigravity');
      const autoResDir = path.join(autoAppDir, 'resources');
      fs.mkdirSync(autoResDir, { recursive: true });
      const autoExe = path.join(autoAppDir, 'Antigravity.exe');
      fs.writeFileSync(autoExe, 'MZ', 'utf8');
      fs.writeFileSync(path.join(autoResDir, 'app.asar'), 'stub', 'utf8');

      const mockZhDir = path.join(autoTestRoot, 'zh-patch');
      fs.mkdirSync(mockZhDir, { recursive: true });
      const mockZhApply = path.join(mockZhDir, 'apply-antigravity-zh.mjs');
      fs.writeFileSync(mockZhApply, '// mock zh apply\n', 'utf8');
      const legacyZhVbs = path.join(mockZhDir, 'launch-antigravity.vbs');
      const legacyVbsBody = [
        'Set shell = CreateObject("WScript.Shell")',
        `nodeExe = "${process.execPath}"`,
        `applyJs = "${mockZhApply}"`,
        `appExe = "${autoExe}"`,
        'baseArgs = " --remote-debugging-port=0"',
        `checkCmd = """" & nodeExe & """ """ & applyJs & """ --check-only"`,
      ].join('\r\n');
      fs.writeFileSync(
        legacyZhVbs,
        Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(legacyVbsBody, 'utf16le')]),
      );

      const desktopDir = path.join(autoTestRoot, 'desktop');
      const taskBarDir = path.join(autoTestRoot, 'taskBar');
      fs.mkdirSync(desktopDir, { recursive: true });
      fs.mkdirSync(taskBarDir, { recursive: true });
      const desktopLnk = path.join(desktopDir, 'Antigravity.lnk');
      const desktopBak = path.join(desktopDir, 'Antigravity.orig.bak.lnk');
      const taskBarLnk = path.join(taskBarDir, 'Antigravity.lnk');
      fs.writeFileSync(
        desktopLnk,
        JSON.stringify({ targetPath: 'C:\\Windows\\System32\\wscript.exe', args: `"${legacyZhVbs}"` }),
        'utf8',
      );
      fs.writeFileSync(
        desktopBak,
        JSON.stringify({ targetPath: autoExe, args: '--remote-debugging-port=0' }),
        'utf8',
      );
      fs.writeFileSync(
        taskBarLnk,
        JSON.stringify({ targetPath: 'C:\\Windows\\System32\\wscript.exe', args: `"${legacyZhVbs}"` }),
        'utf8',
      );

      const autoEnv = { AGY_AUTOSTART_TEST_ROOT: autoTestRoot };
      assertNodeOk(setupDvPath, ['enable', '--dir', autoAppDir], 'doc-viewer autostart enable', autoEnv);

      const sharedDir = path.join(autoTestRoot, 'shared');
      const regPath = path.join(sharedDir, 'patch-autostart.json');
      const sharedVbsPath = path.join(sharedDir, 'launch-antigravity.vbs');
      assert.equal(fs.existsSync(regPath), true, 'patch-autostart.json must be created');
      assert.equal(fs.existsSync(sharedVbsPath), true, 'shared launch-antigravity.vbs must be created');

      const reg1 = JSON.parse(fs.readFileSync(regPath, 'utf8'));
      assert.ok(reg1.patches['zh-patch'], 'Legacy zh-patch must be auto-imported into shared registry');
      assert.ok(reg1.patches['doc-viewer'], 'doc-viewer must be registered in shared registry');
      assert.equal(reg1.baseArgs, '--remote-debugging-port=0', 'Original baseArgs must be preserved');

      const sharedVbsBuf = fs.readFileSync(sharedVbsPath);
      assert.equal(sharedVbsBuf[0], 0xff);
      assert.equal(sharedVbsBuf[1], 0xfe);
      const sharedVbsText = sharedVbsBuf.subarray(2).toString('utf16le');
      assert.ok(sharedVbsText.includes('apply-antigravity-zh.mjs'), 'Unified launcher must include zh-patch');
      assert.ok(sharedVbsText.includes('apply-doc-viewer-router.mjs'), 'Unified launcher must include doc-viewer');
      assert.ok(sharedVbsText.includes('baseArgs = " --remote-debugging-port=0"'), 'Unified launcher must preserve baseArgs');
      assert.ok(fs.readFileSync(legacyZhVbs).subarray(2).toString('utf16le').includes('apply-doc-viewer-router.mjs'));

      const mockOs1 = JSON.parse(fs.readFileSync(path.join(autoTestRoot, 'mock-os.json'), 'utf8'));
      assert.ok(mockOs1.tasks.AntigravityDocViewerAutoPatch, 'Doc Viewer Task Scheduler entry must exist');

      // 禁用 doc-viewer：不得破坏 zh-patch 与 .orig.bak.lnk
      assertNodeOk(setupDvPath, ['disable'], 'doc-viewer autostart disable', autoEnv);
      const regAfterDvDisable = JSON.parse(fs.readFileSync(regPath, 'utf8'));
      assert.equal(Boolean(regAfterDvDisable.patches['doc-viewer']), false);
      assert.ok(regAfterDvDisable.patches['zh-patch'], 'zh-patch must remain registered after doc-viewer disable');
      assert.equal(fs.existsSync(desktopBak), true, 'Backup shortcut must NOT be deleted while zh-patch remains');
      const vbsAfterDvDisable = fs.readFileSync(sharedVbsPath).subarray(2).toString('utf16le');
      assert.equal(vbsAfterDvDisable.includes('apply-doc-viewer-router.mjs'), false);
      assert.ok(vbsAfterDvDisable.includes('apply-antigravity-zh.mjs'));

      // 双向验证：重新启用 doc-viewer，再通过 antigravity-zh-patch 禁用 zh-patch -> doc-viewer 仍保留
      assertNodeOk(setupDvPath, ['enable', '--dir', autoAppDir], 'doc-viewer autostart re-enable', autoEnv);
      if (zhPatchDir) {
        const setupZhPath = path.join(zhPatchDir, 'setup-autostart.mjs');
        assertNodeOk(setupZhPath, ['disable'], 'zh-patch autostart disable while dv active', autoEnv);
        const regAfterZhDisable = JSON.parse(fs.readFileSync(regPath, 'utf8'));
        assert.equal(Boolean(regAfterZhDisable.patches['zh-patch']), false);
        assert.ok(regAfterZhDisable.patches['doc-viewer'], 'doc-viewer must survive zh-patch disable');
        assert.equal(fs.existsSync(desktopBak), true, 'Backup shortcut must stay while doc-viewer remains');
        const vbsAfterZhDisable = fs.readFileSync(sharedVbsPath).subarray(2).toString('utf16le');
        assert.ok(vbsAfterZhDisable.includes('apply-doc-viewer-router.mjs'));
        assert.equal(vbsAfterZhDisable.includes('apply-antigravity-zh.mjs'), false);
      }

      // 禁用最后一个补丁：清理共享启动器并恢复原版快捷方式
      assertNodeOk(setupDvPath, ['disable'], 'doc-viewer final autostart disable', autoEnv);
      assert.equal(fs.existsSync(regPath), false, 'patch-autostart.json should be removed when no patches remain');
      assert.equal(fs.existsSync(sharedVbsPath), false, 'shared launcher should be removed when no patches remain');
      assert.equal(fs.existsSync(desktopBak), false, 'backup shortcut should be restored & removed');
      const restoredDesktop = JSON.parse(fs.readFileSync(desktopLnk, 'utf8'));
      assert.equal(restoredDesktop.targetPath, autoExe);
      assert.equal(restoredDesktop.args, '--remote-debugging-port=0');

      console.log('✓ [6/6] 隔离沙箱下的 Windows 自动运行、双补丁共享启动器与双向安全禁用测试全部通过');
    }
  } finally {
    bridgeMain.stopOwnedBridgeChild();
    fs.rmSync(tmpRoot, { recursive: true, force: true });
  }
}

runTests().catch((err) => {
  console.error('✗ 测试失败:', err);
  process.exit(1);
});
