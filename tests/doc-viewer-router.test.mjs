#!/usr/bin/env node
/**
 * Doc Viewer 独立文档点击路由、主进程 IPC 桥接、精确卸载与与汉化补丁（antigravity-zh-patch）共存测试套件
 */

import assert from 'node:assert/strict';
import { execSync, spawnSync } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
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
    path.resolve(REPO_ROOT, '..', '..', 'antigravity-zh-patch', 'optimize_docx_rendering_fidelity'),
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

function runNodeScript(scriptPath, args = []) {
  const res = spawnSync(process.execPath, [scriptPath, ...args], {
    encoding: 'utf8',
    stdio: 'pipe',
  });
  return res;
}

function assertNodeOk(scriptPath, args = [], label = '') {
  const res = runNodeScript(scriptPath, args);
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

  // [1/5] router-patch 全部脚本语法检查
  for (const rel of [
    'locate-antigravity.mjs',
    'doc-viewer-bridge-main.raw.cjs',
    'doc-viewer-router.raw.cjs',
    'apply-doc-viewer-router.mjs',
    'revert-doc-viewer-router.mjs',
    'verify-doc-viewer-router.mjs',
  ]) {
    execSync(`node --check "${path.join(ROUTER_PATCH_DIR, rel)}"`, { stdio: 'pipe' });
  }
  console.log('✓ [1/5] router-patch 全部 6 个脚本语法检查通过');

  const tmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), 'dv-router-suite-'));
  const bridgeMain = require('../router-patch/doc-viewer-bridge-main.raw.cjs');
  try {
    // [2/5] 主进程 IPC 通道命名、路径解析、UNC 防护与真实 server.cjs 生命周期测试
    assert.equal(bridgeMain.IPC_CHANNEL_GET_RUNTIME, 'agy-doc-viewer:get-runtime');
    assert.equal(bridgeMain.IPC_CHANNEL_RESOLVE_PATH, 'agy-doc-viewer:resolve-path');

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

    const resRel = bridgeMain.resolveDocViewerPath({ rawPath: 'sample report.docx', workspaceHint: tmpRoot });
    assert.equal(resRel.ok, true);
    assert.equal(resRel.absPath, path.normalize(sampleDocx));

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
    bridgeMain.stopOwnedBridgeChild();
    console.log('✓ [2/5] 独立 IPC 桥接通道、路径解析、UNC 阻断与真实 server.cjs 生命周期通过');

    // [3/5] 渲染层路由逻辑与 Mock DOM 拦截测试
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

    const { doc, win, dispatchedMessages, getObservers } = createMockDom();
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
      onAuxOverlayInit: () => {},
      onOpenViewer: (info) => openedCalls.push(info),
    });
    router.mount();

    let documentCaptureHits = 0;
    doc.addEventListener('click', () => {
      documentCaptureHits += 1;
    }, true);

    const fileLink = doc.createElement('a');
    fileLink.setAttribute('href', 'file:///D:/reports/demo.docx');
    doc.body.appendChild(fileLink);

    win.dispatchClick(fileLink);
    await new Promise((r) => setTimeout(r, 20));
    assert.equal(documentCaptureHits, 0, 'window capture must block document capture handlers');
    assert.equal(openedCalls.length, 1);
    assert.ok(openedCalls[0].url.includes('dv_token=tok123456'));
    assert.ok(openedCalls[0].url.includes('demo.docx'));

    win.dispatchClick(fileLink, { altKey: true });
    await new Promise((r) => setTimeout(r, 20));
    assert.equal(documentCaptureHits, 1, 'Alt+Click must fall through to native listener');
    assert.equal(openedCalls.length, 1);

    const diffBox = doc.createElement('div');
    diffBox.className = 'monaco-diff-editor';
    const diffLink = doc.createElement('a');
    diffLink.setAttribute('href', 'file:///D:/reports/diff.md');
    diffBox.appendChild(diffLink);
    doc.body.appendChild(diffBox);
    win.dispatchClick(diffLink);
    await new Promise((r) => setTimeout(r, 20));
    assert.equal(documentCaptureHits, 2, 'Diff view link must fall through');
    assert.equal(openedCalls.length, 1);

    const inputBox = doc.createElement('div');
    inputBox.setAttribute('contenteditable', 'true');
    const editLink = doc.createElement('a');
    editLink.setAttribute('href', 'file:///D:/reports/edit.docx');
    inputBox.appendChild(editLink);
    doc.body.appendChild(inputBox);
    win.dispatchClick(editLink);
    await new Promise((r) => setTimeout(r, 20));
    assert.equal(documentCaptureHits, 3, 'Editable area must fall through');

    const strayShell = doc.createElement('div');
    strayShell.className = 'relative h-full w-full';
    strayShell.setAttribute('data-active-file-uri', 'file:///D:/reports/outside.docx');
    doc.body.appendChild(strayShell);
    router.scanAuxViews();
    await new Promise((r) => setTimeout(r, 20));
    assert.equal(doc.querySelector('.ag-doc-viewer-aux-layer'), null, 'Shell outside aux-pane-split must not mount overlay');
    strayShell.remove();

    const omniLayer = doc.createElement('div');
    omniLayer.className = 'ag-omni-aux-layer';
    doc.body.appendChild(omniLayer);

    const auxSplit = doc.createElement('div');
    auxSplit.setAttribute('data-testid', 'aux-pane-split');
    const shell = doc.createElement('div');
    shell.className = 'relative h-full w-full';
    shell.setAttribute('data-active-file-uri', 'file:///D:/reports/spec.docx');
    const binErr = doc.createElement('div');
    binErr.setAttribute('data-testid', 'binary-file-no-preview');
    binErr.textContent = 'Preview is not available for this file type';
    shell.appendChild(binErr);
    auxSplit.appendChild(shell);
    doc.body.appendChild(auxSplit);

    router.scanAuxViews();
    await new Promise((r) => setTimeout(r, 20));

    const overlay = doc.querySelector('.ag-doc-viewer-aux-layer');
    assert.ok(overlay, 'Aux overlay should mount');
    assert.equal(omniLayer.getAttribute('data-ag-dv-suppressed'), '1', 'Overlapping omni layer must be suppressed');

    const iframe = overlay.querySelector('.ag-doc-viewer-aux-frame');
    assert.ok(iframe && iframe.src.includes('/viewer?'), 'Iframe src should point to loopback bridge');
    win.dispatchMessage(iframe.contentWindow, { type: 'ag-doc-viewer-ready' });

    const prevOpenedCount = openedCalls.length;
    const chatDocLink = doc.createElement('a');
    chatDocLink.setAttribute('href', 'file:///D:/reports/another.pdf');
    doc.body.appendChild(chatDocLink);
    win.dispatchClick(chatDocLink);
    await new Promise((r) => setTimeout(r, 20));
    assert.equal(openedCalls.length, prevOpenedCount + 1, 'Chat link click must open ROUTER_TAB_ID instead of hijacking aux overlay');
    assert.ok(openedCalls[openedCalls.length - 1].url.includes('another.pdf'));
    chatDocLink.remove();

    shell.setAttribute('data-active-file-uri', 'file:///D:/reports/next.pdf');
    router.scanAuxViews();
    await new Promise((r) => setTimeout(r, 20));
    assert.ok(
      dispatchedMessages.some((m) => m.msg.type === 'ag-doc-viewer-open' && m.msg.path.includes('next.pdf')),
      'Switching document should reuse iframe via ag-doc-viewer-open',
    );

    doc.documentElement.setAttribute('data-theme', 'light');
    for (const obs of getObservers()) {
      obs.trigger([{ type: 'attributes', target: doc.documentElement, attributeName: 'data-theme' }]);
    }
    assert.ok(
      dispatchedMessages.some((m) => m.msg.type === 'ag-doc-viewer-theme' && m.msg.theme === 'light'),
      'Theme change should broadcast ag-doc-viewer-theme',
    );

    const btns = overlay.querySelectorAll('.ag-doc-viewer-btn');
    const rawBtn = btns.find((b) => b.textContent === '原生视图');
    assert.ok(rawBtn);
    rawBtn.click();
    assert.equal(iframe.hidden, true);
    assert.equal(omniLayer.getAttribute('data-ag-dv-suppressed'), null, 'Switching to raw view must restore omni layer');

    btns.find((b) => b.textContent === 'Doc Viewer').click();
    await new Promise((r) => setTimeout(r, 20));
    shell.setAttribute('data-active-file-uri', 'file:///D:/src/index.ts');
    router.scanAuxViews();
    assert.equal(doc.querySelector('.ag-doc-viewer-aux-layer'), null, 'Overlay should unmount on non-doc file');
    assert.equal(omniLayer.getAttribute('data-ag-dv-suppressed'), null);

    router.destroy();

    // 3g. Fallback drawer open + close when host Redux/BrowserCtx & onOpenViewer are unavailable
    const drawerRouter = routerMod.createDocViewerRouter({
      window: win,
      document: doc,
      bridge: mockBridge,
      discoverHostBridge: () => ({ browserCtx: null, reduxStore: null }),
    });
    drawerRouter.mount();
    const drawerLink = doc.createElement('a');
    drawerLink.setAttribute('href', 'file:///D:/reports/drawer.docx');
    doc.body.appendChild(drawerLink);
    win.dispatchClick(drawerLink);
    await new Promise((r) => setTimeout(r, 20));
    assert.equal(drawerRouter.getState().lastOpenMode, 'drawer', 'Should fall back to built-in drawer when host pane bridge is absent');
    assert.equal(drawerRouter.getState().hasDrawer, true);
    const drawerEl = doc.querySelector('.ag-doc-viewer-drawer');
    assert.ok(drawerEl, 'Fallback drawer element should mount');
    const drawerFrame = drawerEl.querySelector('[data-testid="ag-doc-viewer-drawer-iframe"]');
    assert.ok(drawerFrame && drawerFrame.src.includes('/viewer?') && drawerFrame.src.includes('drawer.docx'));
    drawerEl.querySelector('[data-testid="ag-doc-viewer-drawer-close"]').click();
    assert.equal(doc.querySelector('.ag-doc-viewer-drawer'), null, 'Close button should unmount fallback drawer');
    assert.equal(drawerRouter.getState().hasDrawer, false);
    drawerLink.remove();
    drawerRouter.destroy();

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

    console.log('✓ [3/5] 渲染层 24 种扩展名拦截、Hub 127.0.0.1 自动挂载、兜底抽屉与侧栏接管通过');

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
    console.log('✓ [4/5] mock app.asar 独立两次幂等安装、校验与精确卸载通过');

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

      console.log('✓ [5/5] antigravity-zh-patch 双方向顺序共存、重打互不覆盖与精确卸载联调全部通过');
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
