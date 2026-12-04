(function() {
  'use strict';

  const IS_BROWSER = typeof window !== 'undefined' && typeof document !== 'undefined';

  const DOC_VIEWER_EXTS = new Set([
    'docx', 'doc', 'wps', 'dot', 'rtf', 'odt',
    'xlsx', 'xls', 'et', 'xlsm', 'xlsb', 'ods', 'csv', 'tsv',
    'pptx', 'ppt', 'dps',
    'pdf',
    'md', 'markdown', 'mdx',
    'html', 'htm', 'xhtml',
  ]);

  const BRAIN_ARTIFACT_RE = /[\\/]\.gemini[\\/]antigravity[\\/]brain[\\/]/i;
  const REMOTE_AUTH_RE = /^(?:ssh-remote|wsl|dev-container|attached-container|tunnel|codespaces|remote)(?:\+|$|:)/i;
  const REMOTE_URL_RE = /(?:^|[?&#])(?:remoteAuthority|vscodeRemoteAuthority)=([^&#]+)|(?:vscode-remote:|ssh-remote\+|dev-container\+)/i;
  const REMOTE_TITLE_RE = /\[(?:SSH|WSL|Dev Container|Tunnel|Codespaces)(?::|\]|\s)/i;
  const GUID_RE = /[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/i;

  const SCAN_CONTAINER_SELECTOR = [
    '[data-testid="planner-response-text"]',
    '[data-testid="agent-response"]',
    '[data-testid="artifact-view"]',
    '[data-testid="background-task-command"]',
    '[data-testid="terminal-output"]',
    '.markdown-body',
    '[data-omni-scan="true"]',
  ].join(', ');

  const CLICK_EXCLUDED_SELECTOR = [
    '[data-ag-doc-viewer-owned="1"]',
    '[data-testid="agent-input-box"]',
    '[contenteditable="true"]',
    'input',
    'textarea',
    'select',
    '[role="textbox"]',
    '.monaco-editor',
    '.monaco-diff-editor',
    '.cm-editor',
    '[data-testid*="diff"]',
    '[data-testid="file-diff"]',
    '[role="menu"]',
    '[role="dialog"]',
    '[role="tab"]',
    '[role="tablist"]',
    '[role="toolbar"]',
    '[role="menubar"]',
    '.ag-omni-menu',
  ].join(', ');

  const FILE_PILL_SELECTOR = [
    '.ag-omni-autolink[data-omni-path]',
    '[data-testid="entity-pill"]',
    '.inline-pill',
    '.ag-prism-thought-file-pill',
    '[data-testid="attached-context-pill"]',
    '[data-testid="user-message-document-chip"]',
    '[data-testid="artifact-card"]',
    '[data-testid="bubble-artifact-card"]',
    '[data-testid="artifact-row"]',
    '[data-testid*="file-tree"] [role="treeitem"]',
    '[data-testid*="tree-item"]',
    '[role="treeitem"]',
  ].join(', ');

  const AUX_ERROR_SELECTOR = [
    '[data-testid="binary-file-no-preview"]',
    '[data-testid="artifact-pdf-no-preview"]',
    '[data-omni-aux-error]',
    '[data-omni-aux-file]',
  ].join(', ');

  const HOST_AUX_ERROR_RE =
    /exceeds the \d+\s*MB display limit|Failed to read file content|Preview is not available for this file type|Unable to display/i;

  const BARE_FILE_TOKEN_RE = new RegExp(
    [
      '\\b([A-Za-z]:[\\\\/](?:[^\\\\/\\s<>"\'|?*:\\r\\n]+[\\\\/])*[^\\\\/\\s<>"\'|?*:\\r\\n]+\\.[A-Za-z0-9]{1,8}(?:#L\\d+(?:-L?\\d+)?|:\\d+(?::\\d+)?)?)',
      '(?<![A-Za-z0-9_@:/.-])((?:\\.{1,2}\\/|~\\/|\\/(?![\\/\\s])|[A-Za-z0-9_.-]+\\/)(?:[A-Za-z0-9_.-]+\\/)*[A-Za-z0-9_.-]+\\.[A-Za-z0-9]{1,8}(?:#L\\d+(?:-L?\\d+)?|:\\d+(?::\\d+)?)?)',
    ].join('|'),
    'g',
  );

  const TRAILING_PUNCT_RE = /[.,;:!?。，；：！？、）】》"'`]+$/;

  const NO_TR_ATTRS = [
    ['translate', 'no'],
    ['data-no-translate', 'true'],
    ['data-ag-localization-skip', 'true'],
    ['data-agy-no-translate', 'true'],
    ['data-antigravity-zh-skip', '1'],
    ['data-ag-no-i18n', '1'],
    ['data-ag-owned', '1'],
    ['data-ag-doc-viewer-owned', '1'],
  ];

  const STYLE_EL_ID = 'ag-doc-viewer-router-css';
  const AUX_PORTAL_ID = 'ag-doc-viewer-aux-portal';
  const ROUTER_TAB_ID = 'agy-doc-viewer__main';

  const ROUTER_CSS = [
    '.ag-doc-viewer-aux-layer{position:fixed;display:flex;flex-direction:column;pointer-events:none;overflow:hidden;z-index:26}',
    '.ag-doc-viewer-aux-layer[data-active-mode="viewer"]{background:var(--ag-cs-tonal-0,var(--background,#0b0b0e))}',
    '.ag-doc-viewer-aux-bar{display:flex;align-items:center;gap:6px;height:26px;min-height:26px;padding:0 8px;border-bottom:1px solid var(--ag-cs-border-1,var(--border,rgba(148,163,184,.18)));background:var(--ag-cs-tonal-2,var(--card,rgba(20,23,30,.94)));color:var(--foreground,#e2e8f0);font-family:system-ui,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;font-size:11.5px;flex-shrink:0;pointer-events:auto}',
    '.ag-doc-viewer-btn{display:inline-flex;align-items:center;justify-content:center;height:20px;padding:0 8px;border:1px solid transparent;border-radius:4px;background:transparent;color:inherit;font-size:11px;line-height:1;cursor:pointer;opacity:.82}',
    '.ag-doc-viewer-btn:hover{opacity:1;background:rgba(148,163,184,.16)}',
    '.ag-doc-viewer-btn[data-active="1"]{opacity:1;background:rgba(59,130,246,.2);border-color:rgba(59,130,246,.42);color:var(--foreground,#f8fafc)}',
    '.ag-doc-viewer-fname{margin-left:auto;max-width:52%;font-size:11px;color:var(--muted-foreground,#94a3b8);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;user-select:none}',
    '.ag-doc-viewer-aux-frame{width:100%;flex:1 1 0%;min-height:0;border:0;display:block;pointer-events:auto;background:var(--ag-cs-tonal-0,var(--background,#0b0b0e))}',
    '.ag-doc-viewer-aux-frame[hidden]{display:none!important;pointer-events:none!important}',
    '.ag-doc-viewer-drawer{position:fixed;top:38px;right:0;bottom:0;width:min(52vw,760px);min-width:340px;max-width:100vw;display:flex;flex-direction:column;z-index:26;pointer-events:auto;border-left:1px solid var(--ag-cs-border-1,var(--border,rgba(148,163,184,.22)));background:var(--ag-cs-tonal-0,var(--background,#0b0b0e));box-shadow:-8px 0 28px rgba(0,0,0,.35)}',
    'html .ag-omni-aux-layer[data-ag-dv-suppressed="1"]{visibility:hidden!important;pointer-events:none!important}',
  ].join('');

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

  function parseFileUriToPath(rawUriOrPath) {
    const input = String(rawUriOrPath || '').trim();
    if (!input) return { filePath: '', lineStart: null, lineEnd: null };
    let cleaned = input;
    if (/^antigravity-ide:\/\/file/i.test(cleaned)) {
      cleaned = 'file://' + cleaned.replace(/^antigravity-ide:\/\/file/i, '');
    } else if (/^vscode-file:\/\/vscode-app/i.test(cleaned)) {
      cleaned = 'file://' + cleaned.replace(/^vscode-file:\/\/vscode-app/i, '');
    }
    const pre = splitPathAndLineRange(cleaned);
    let pathStr = pre.pathPart;
    if (/^file:\/\//i.test(pathStr)) {
      let rest = pathStr.replace(/^file:\/\//i, '');
      if (/^localhost\//i.test(rest)) rest = rest.slice('localhost'.length);
      try { rest = decodeURIComponent(rest); } catch {}
      if (/^\/[A-Za-z]:[\\/]/.test(rest)) {
        rest = rest.slice(1).replace(/\//g, '\\');
      } else if (/^[A-Za-z]:[\\/]/.test(rest)) {
        rest = rest.replace(/\//g, '\\');
      }
      pathStr = rest;
    } else {
      try {
        if (/%[0-9A-Fa-f]{2}/.test(pathStr)) pathStr = decodeURIComponent(pathStr);
      } catch {}
    }
    const post = splitPathAndLineRange(pathStr);
    return {
      filePath: post.pathPart || pathStr,
      lineStart: pre.lineStart || post.lineStart || null,
      lineEnd: pre.lineEnd || post.lineEnd || null,
    };
  }

  function getFileExt(filePath) {
    const { pathPart } = splitPathAndLineRange(filePath);
    const clean = String(pathPart || '').split(/[?#]/)[0];
    const base = clean.split(/[\\/]/).pop() || '';
    const dot = base.lastIndexOf('.');
    if (dot <= 0 || dot === base.length - 1) return '';
    return base.slice(dot + 1).toLowerCase();
  }

  function getBaseName(filePath) {
    const { pathPart } = splitPathAndLineRange(filePath);
    const clean = String(pathPart || '').replace(/[\\/]+$/, '');
    const parts = clean.split(/[\\/]/);
    return parts[parts.length - 1] || clean;
  }

  function isBrainArtifactPath(rawPath) {
    return Boolean(rawPath && BRAIN_ARTIFACT_RE.test(String(rawPath)));
  }

  function isSupportedDocViewerPath(rawPath) {
    if (!rawPath || typeof rawPath !== 'string') return false;
    const trimmed = rawPath.trim();
    if (!trimmed || /^https?:\/\//i.test(trimmed)) return false;
    const parsed = parseFileUriToPath(trimmed);
    const clean = parsed.filePath;
    if (!clean || isBrainArtifactPath(clean)) return false;
    const ext = getFileExt(clean);
    return Boolean(ext && DOC_VIEWER_EXTS.has(ext));
  }

  function detectRemoteAuthority(win, doc) {
    const w = win || (typeof window !== 'undefined' ? window : null);
    const d = doc || w?.document || null;
    const direct = String(w?.__agPrismRemoteAuthority || '').trim();
    if (direct) return direct;
    const scopeAttr = String(d?.documentElement?.getAttribute?.('data-ag-prism-scope') || '').trim();
    if (/^(?:ssh|remote|wsl|dev-container):/i.test(scopeAttr)) return scopeAttr;
    try {
      const loc = w?.location;
      const href = decodeURIComponent(String((loc?.href || '') + (loc?.search || '')));
      const m = href.match(REMOTE_URL_RE);
      if (m) return m[1] || m[0];
      if (REMOTE_AUTH_RE.test(String(loc?.host || loc?.hostname || ''))) return loc.host || loc.hostname;
    } catch {
      const m = String((w?.location?.href || '') + (w?.location?.search || '')).match(REMOTE_URL_RE);
      if (m) return m[1] || m[0];
    }
    const tm = String(d?.title || '').match(REMOTE_TITLE_RE);
    return tm ? tm[0].replace(/^\[|[\]:\s]+$/g, '') : '';
  }

  function isRemoteWindow(win, doc) {
    return Boolean(detectRemoteAuthority(win, doc));
  }

  function findClosest(el, selector) {
    let cur = el && el.nodeType === 1 ? el : el && el.parentElement ? el.parentElement : null;
    while (cur && cur.nodeType === 1) {
      if (typeof cur.matches === 'function' && cur.matches(selector)) return cur;
      cur = cur.parentElement;
    }
    return null;
  }

  function isPathLike(s) {
    return typeof s === 'string' && (s.startsWith('file://') || /^[A-Za-z]:[\\/]/.test(s) || s.startsWith('/'));
  }

  function firstAttr(el, names) {
    if (!el || typeof el.getAttribute !== 'function') return '';
    for (let i = 0; i < names.length; i++) {
      const v = el.getAttribute(names[i]);
      if (v) return v;
    }
    return '';
  }

  function readFiberFileHint(el, maxDepth = 20) {
    if (!el || typeof el !== 'object') return '';
    try {
      const fk = Object.keys(el).find((k) => k.startsWith('__reactFiber') || k.startsWith('__reactProps'));
      let cur = fk ? el[fk] : null;
      for (let depth = 0; depth < maxDepth && cur; depth++, cur = cur.return) {
        if (isPathLike(cur.key)) return cur.key;
        const p = cur.memoizedProps || (depth === 0 ? cur : null);
        if (!p || typeof p !== 'object') continue;
        const direct =
          p.fileUri || p.uri || p.filePath || p.absoluteUri || p.href ||
          p['data-uri'] || p['data-active-file-uri'] || p['data-file-uri'];
        if (typeof direct === 'string' && (direct.startsWith('file://') || /[\\/]/.test(direct))) return direct;
        const parsedObj = p.parsedUri || p.resource;
        const objPath = parsedObj && typeof parsedObj === 'object' ? (parsedObj.fsPath || parsedObj.path || '') : '';
        if (typeof objPath === 'string' && (objPath.startsWith('file://') || /[\\/]/.test(objPath))) return objPath;
        for (const nestedKey of ['file', 'node', 'item', 'entry', 'document']) {
          const nested = p[nestedKey];
          if (nested && typeof nested === 'object') {
            const nestedRef = nested.uri || nested.fileUri || nested.fsPath || nested.path || nested.absoluteUri || '';
            if (typeof nestedRef === 'string' && (nestedRef.startsWith('file://') || /[\\/]/.test(nestedRef))) {
              return nestedRef;
            }
          }
        }
        if (Array.isArray(p.artifactUris) && typeof p.artifactUris[0] === 'string') return p.artifactUris[0];
        if (isPathLike(p.title)) return p.title;
      }
    } catch {}
    return '';
  }

  function tokenizeBareFileTokens(text) {
    const raw = String(text || '');
    if (!raw || raw.length < 4 || raw.length > 32000) return [];
    if (!raw.includes('.') || (!raw.includes('/') && !raw.includes('\\'))) return [];
    BARE_FILE_TOKEN_RE.lastIndex = 0;
    const spans = [];
    let match;
    while ((match = BARE_FILE_TOKEN_RE.exec(raw)) !== null) {
      let candidate = match[0];
      while (candidate.length > 0) {
        const punct = TRAILING_PUNCT_RE.exec(candidate);
        if (punct) {
          candidate = candidate.slice(0, -punct[0].length);
          continue;
        }
        if (candidate.endsWith(')')) {
          const opens = (candidate.match(/\(/g) || []).length;
          const closes = (candidate.match(/\)/g) || []).length;
          if (closes > opens) {
            candidate = candidate.slice(0, -1);
            continue;
          }
        }
        break;
      }
      if (!isSupportedDocViewerPath(candidate)) continue;
      const parsed = splitPathAndLineRange(candidate);
      spans.push({
        raw: candidate,
        filePath: parsed.pathPart,
        lineStart: parsed.lineStart,
        lineEnd: parsed.lineEnd,
        start: match.index,
        end: match.index + candidate.length,
      });
    }
    return spans;
  }

  function detectHostTheme(D, W) {
    const de = D && D.documentElement;
    const agCs = de && de.getAttribute && de.getAttribute('data-ag-cs-theme');
    if (agCs === 'light' || agCs === 'dark') return agCs;
    const dt = de && de.getAttribute && de.getAttribute('data-theme');
    if (dt === 'light' || dt === 'dark') return dt;
    if (de && de.classList) {
      if (de.classList.contains('dark')) return 'dark';
      if (de.classList.contains('light')) return 'light';
    }
    try {
      if (W && typeof W.matchMedia === 'function' && W.matchMedia('(prefers-color-scheme: light)').matches) {
        return 'light';
      }
    } catch {}
    return 'dark';
  }

  function markOwned(el) {
    if (!el || typeof el.setAttribute !== 'function') return el;
    for (let i = 0; i < NO_TR_ATTRS.length; i++) {
      el.setAttribute(NO_TR_ATTRS[i][0], NO_TR_ATTRS[i][1]);
    }
    return el;
  }

  function buildViewerUrl(rt, opts) {
    const u = new URL('/viewer', rt.origin);
    u.searchParams.set('dv_token', rt.token);
    if (opts.filePath) u.searchParams.set('dv_path', opts.filePath);
    if (opts.lineStart && opts.lineStart >= 1) u.searchParams.set('dv_page', String(opts.lineStart));
    if (opts.theme === 'light' || opts.theme === 'dark') u.searchParams.set('dv_theme', opts.theme);
    return u.toString();
  }

  function createDocViewerRouter(env = {}) {
    const W = env.window || (typeof window !== 'undefined' ? window : globalThis);
    const D = env.document || W?.document || null;

    let mounted = false;
    let destroyed = false;
    let runtimeCache = null;
    let runtimePending = null;
    let cachedWorkspaceRoot = '';
    let scanTimer = null;

    let domObserver = null;
    let themeObserver = null;
    let auxResizeObserver = null;
    let auxLayoutRaf = null;

    const mountedOverlays = new Set();
    const overlayByHost = new WeakMap();
    const overlayByView = new WeakMap();
    const suppressedLayers = new Map();
    let fallbackDrawer = null;
    let lastClickHit = null;
    let lastOpenMode = '';

    function getBridgeApi() {
      if (env.bridge && typeof env.bridge.getRuntime === 'function') return env.bridge;
      const b = W?.__agyDocViewerBridge;
      return b && typeof b.getRuntime === 'function' ? b : null;
    }

    function ensureStyleInjected() {
      if (!D) return;
      let styleEl = D.getElementById?.(STYLE_EL_ID);
      if (!styleEl && D.createElement) {
        styleEl = D.createElement('style');
        styleEl.id = STYLE_EL_ID;
        styleEl.textContent = ROUTER_CSS;
        (D.head || D.documentElement)?.appendChild?.(styleEl);
      }
    }

    function getAuxPortal() {
      const b = D?.body || D?.documentElement;
      if (!b) return null;
      let p = D.getElementById?.(AUX_PORTAL_ID) || b.querySelector?.(`#${AUX_PORTAL_ID}`);
      if (!p && D.body && typeof D.createElement === 'function') {
        p = markOwned(D.createElement('div'));
        p.id = AUX_PORTAL_ID;
        if (p.style) p.style.cssText = 'position:fixed;inset:0;pointer-events:none;z-index:26;contain:layout style';
        D.body.appendChild(p);
      }
      return p || b;
    }

    function discoverHostBridge() {
      if (typeof env.discoverHostBridge === 'function') return env.discoverHostBridge();
      let browserCtx = null;
      let reduxStore = null;
      if (!D) return { browserCtx, reduxStore };
      try {
        const queue = [];
        for (const hostNode of [D.getElementById?.('root'), D.body].filter(Boolean)) {
          for (const k of Object.keys(hostNode)) {
            if ((k.startsWith('__reactContainer') || k.startsWith('__reactFiber')) && hostNode[k]) queue.push(hostNode[k]);
          }
        }
        const seen = new Set();
        let steps = 0;
        while (queue.length && steps++ < 15000 && (!browserCtx || !reduxStore)) {
          const n = queue.shift();
          if (!n || seen.has(n)) continue;
          seen.add(n);
          const mp = n.memoizedProps;
          if (mp && typeof mp === 'object') {
            if (!reduxStore && typeof mp.store?.getState === 'function' && typeof mp.store?.dispatch === 'function') {
              reduxStore = mp.store;
            }
            const ctxVal = typeof mp.openUrlInBrowserPane === 'function'
              ? mp
              : typeof mp.value?.openUrlInBrowserPane === 'function' ? mp.value : null;
            if (!browserCtx && ctxVal && ctxVal.isBrowserPaneAvailable !== false) browserCtx = ctxVal;
          }
          if (n.child) queue.push(n.child);
          if (n.sibling) queue.push(n.sibling);
        }
      } catch {}
      return { browserCtx, reduxStore };
    }

    function findFocusedCascadeIdFromLayout(layoutState) {
      if (!layoutState?.rootNode) return '';
      const panes = [];
      const walk = (node) => {
        if (!node) return;
        if (node.type === 'pane') panes.push(node);
        else if (Array.isArray(node.children)) node.children.forEach(walk);
      };
      walk(layoutState.rootNode);
      const hit = panes.find((p) => p.id === layoutState.focusedPaneId || p.cascadeId === layoutState.focusedPaneId) || panes[0];
      return typeof hit?.cascadeId === 'string' ? hit.cascadeId : '';
    }

    function resolveHostTreeId(reduxStore, browserCtx) {
      if (typeof browserCtx?.getTargetTreeId === 'function') {
        try {
          const tid = browserCtx.getTargetTreeId();
          if (tid && typeof tid === 'object' && typeof tid.kind === 'string') return tid;
        } catch {}
      }
      const pathname = String(W?.location?.pathname || '');
      const search = String(W?.location?.search || '');
      const cMatch = pathname.match(/\/c\/([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})/i);
      if (cMatch?.[1]) return { kind: 'cascadeId', cascadeId: cMatch[1] };
      try {
        const layoutCid = findFocusedCascadeIdFromLayout(reduxStore?.getState?.()?.multiConvoLayout);
        if (layoutCid && GUID_RE.test(layoutCid)) return { kind: 'cascadeId', cascadeId: layoutCid };
      } catch {}
      if (search) {
        try {
          const projId = new URLSearchParams(search).get('project');
          if (projId) return { kind: 'newConversation', projectId: projId };
        } catch {}
      }
      const domCid = D?.querySelector?.('[data-cascade-id]')?.getAttribute?.('data-cascade-id') || '';
      if (domCid && GUID_RE.test(domCid)) return { kind: 'cascadeId', cascadeId: domCid };
      return { kind: 'home' };
    }

    function getSidePanelPaneSlice(sliceObj, treeId) {
      if (!sliceObj || !treeId) return null;
      if (treeId.kind === 'cascadeId') return sliceObj.conversationPanes?.[treeId.cascadeId] || null;
      if (treeId.kind === 'newConversation') return sliceObj.newConversationPanes?.[treeId.projectId] || null;
      if (treeId.kind === 'customView') return sliceObj.customViewPanes?.[treeId.viewId] || null;
      return sliceObj.homePane || null;
    }

    function openHostSidePanel(reduxStore, hasV2, st, treeId) {
      reduxStore.dispatch({ type: 'sidePanel/setSidePanelOpen', payload: { treeId, isOpen: true } });
      if (hasV2 && treeId?.kind === 'cascadeId' && st.sidePanelV2?.overviewPanelOpen?.[treeId.cascadeId]) {
        reduxStore.dispatch({ type: 'sidePanelV2/setOverviewPanelOpen', payload: { cascadeId: treeId.cascadeId, open: false } });
      }
    }

    function dispatchBrowserContent(reduxStore, hasV2, treeId, tabId, serializedInputs) {
      reduxStore.dispatch({
        type: hasV2 ? 'sidePanelV2/setContent' : 'sidePanel/setContent',
        payload: {
          ...(hasV2 ? { panelScope: treeId } : {}),
          treeId,
          tabId,
          keepOpen: true,
          background: false,
          content: { type: 'customView', customView: { customPaneKey: 'browser', serializedInputs } },
        },
      });
    }

    function discoverWorkspaceRoot() {
      if (cachedWorkspaceRoot || !D) return cachedWorkspaceRoot;
      try {
        const composer = D.querySelector?.('[data-testid="agent-input-box"]');
        if (composer) {
          const fk = Object.keys(composer).find((k) => k.startsWith('__reactFiber'));
          for (let i = 0, cur = fk ? composer[fk] : null; i < 6 && cur; i++, cur = cur.return) {
            const wsScripts = cur.memoizedProps?.agentScripts?.workspaceScriptsDir;
            if (typeof wsScripts === 'string' && wsScripts.startsWith('file://')) {
              const decoded = parseFileUriToPath(wsScripts).filePath;
              const trimmed = decoded.replace(/[\\/]\.(?:agents|gemini)(?:[\\/]agents)?$/i, '');
              if (trimmed && trimmed !== decoded) return (cachedWorkspaceRoot = trimmed);
            }
          }
        }
        const st = discoverHostBridge().reduxStore?.getState?.();
        const firstUri = st?.vcsWorkspaceState?.byWorkspaceUri && Object.keys(st.vcsWorkspaceState.byWorkspaceUri)[0];
        if (firstUri && (cachedWorkspaceRoot = parseFileUriToPath(firstUri).filePath)) return cachedWorkspaceRoot;
        const selUri = st?.settingsScreen?.selectedWorkspaceUri;
        if (typeof selUri === 'string' && selUri && (cachedWorkspaceRoot = parseFileUriToPath(selUri).filePath)) return cachedWorkspaceRoot;
      } catch {}
      return cachedWorkspaceRoot;
    }

    async function getRuntime(forceRefresh = false) {
      const bridge = getBridgeApi();
      if (!bridge) return null;
      if (!forceRefresh && runtimeCache?.origin && runtimeCache?.token && Date.now() - runtimeCache.fetchedAt < 30000) {
        return runtimeCache;
      }
      if (runtimePending) return runtimePending;
      runtimePending = Promise.resolve(bridge.getRuntime()).then((res) => {
        if (res && res.ok && /^http:\/\/127\.0\.0\.1:\d{1,5}$/.test(res.origin || '') && res.token) {
          runtimeCache = { ...res, fetchedAt: Date.now() };
          return runtimeCache;
        }
        runtimeCache = null;
        return null;
      }).catch(() => {
        runtimeCache = null;
        return null;
      }).finally(() => {
        runtimePending = null;
      });
      return runtimePending;
    }

    async function resolveTargetFile(rawRef, lineStart) {
      const bridge = getBridgeApi();
      const parsed = parseFileUriToPath(rawRef);
      const cleanPath = parsed.filePath;
      const effectiveLine = lineStart ?? parsed.lineStart ?? null;
      if (!cleanPath || isBrainArtifactPath(cleanPath)) return null;

      if (bridge && typeof bridge.resolvePath === 'function') {
        try {
          const res = await bridge.resolvePath({
            rawPath: rawRef,
            workspaceHint: discoverWorkspaceRoot(),
          });
          if (res?.blocked) return null;
          if (res?.ok && res.absPath) {
            return { filePath: res.absPath, lineStart: res.lineStart ?? effectiveLine };
          }
        } catch {}
      }
      return { filePath: cleanPath, lineStart: effectiveLine };
    }

    function postOpenToIframe(iframe, origin, opts) {
      if (!iframe || !iframe.contentWindow || !origin) return false;
      try {
        iframe.contentWindow.postMessage(
          {
            type: 'ag-doc-viewer-open',
            path: opts.filePath,
            ...(opts.lineStart ? { page: opts.lineStart } : {}),
            ...(opts.theme ? { theme: opts.theme } : {}),
          },
          origin,
        );
        return true;
      } catch {
        return false;
      }
    }

    function closeFallbackDrawer() {
      if (!fallbackDrawer) return;
      try { fallbackDrawer.layer?.remove?.(); } catch {}
      fallbackDrawer = null;
    }

    function openInFallbackDrawer(rt, resolved, viewerUrl, title, theme) {
      const portal = getAuxPortal();
      if (!portal || !D || typeof D.createElement !== 'function') return false;
      if (!fallbackDrawer || !fallbackDrawer.layer?.isConnected) {
        const layer = markOwned(D.createElement('div'));
        layer.className = 'ag-doc-viewer-drawer';
        layer.setAttribute('data-testid', 'ag-doc-viewer-drawer');

        const bar = markOwned(D.createElement('div'));
        bar.className = 'ag-doc-viewer-aux-bar';
        bar.setAttribute('data-testid', 'ag-doc-viewer-drawer-bar');

        const titleEl = markOwned(D.createElement('span'));
        titleEl.className = 'ag-doc-viewer-fname';
        if (titleEl.style) {
          titleEl.style.marginLeft = '0';
          titleEl.style.marginRight = 'auto';
          titleEl.style.maxWidth = '78%';
        }

        const closeBtn = markOwned(D.createElement('button'));
        closeBtn.type = 'button';
        closeBtn.className = 'ag-doc-viewer-btn';
        closeBtn.textContent = '关闭';
        closeBtn.setAttribute('data-testid', 'ag-doc-viewer-drawer-close');
        closeBtn.addEventListener('click', closeFallbackDrawer);

        const iframe = markOwned(D.createElement('iframe'));
        iframe.className = 'ag-doc-viewer-aux-frame';
        iframe.setAttribute('data-testid', 'ag-doc-viewer-drawer-iframe');
        iframe.setAttribute('referrerpolicy', 'no-referrer');
        iframe.setAttribute('sandbox', 'allow-scripts allow-same-origin allow-forms allow-downloads allow-modals');

        bar.appendChild(titleEl);
        bar.appendChild(closeBtn);
        layer.appendChild(bar);
        layer.appendChild(iframe);
        portal.appendChild(layer);

        fallbackDrawer = {
          layer,
          bar,
          titleEl,
          closeBtn,
          iframe,
          filePath: resolved.filePath,
          runtime: rt,
          ready: false,
          pendingOpen: null,
        };
      }

      fallbackDrawer.runtime = rt;
      fallbackDrawer.filePath = resolved.filePath;
      fallbackDrawer.titleEl.textContent = title;
      fallbackDrawer.titleEl.title = resolved.filePath;
      fallbackDrawer.pendingOpen = {
        filePath: resolved.filePath,
        lineStart: resolved.lineStart,
        theme,
      };
      if (!fallbackDrawer.iframe.src) {
        fallbackDrawer.ready = false;
        fallbackDrawer.iframe.src = viewerUrl;
      } else if (fallbackDrawer.ready) {
        postOpenToIframe(fallbackDrawer.iframe, rt.origin, fallbackDrawer.pendingOpen);
      } else if (fallbackDrawer.iframe.src !== viewerUrl) {
        fallbackDrawer.iframe.src = viewerUrl;
      }
      return true;
    }

    async function openTargetInSidePane(rawRef, opts = {}) {
      lastClickHit = { rawRef, lineStart: opts.lineStart ?? null, at: Date.now() };
      if (isRemoteWindow(W, D)) {
        lastOpenMode = 'failed';
        return false;
      }
      const rt = await getRuntime(false);
      if (!rt) {
        lastOpenMode = 'failed';
        try { console.warn('[doc-viewer-router] Bridge runtime unavailable for:', rawRef); } catch {}
        return false;
      }
      const resolved = await resolveTargetFile(rawRef, opts.lineStart);
      if (!resolved || !isSupportedDocViewerPath(resolved.filePath)) {
        lastOpenMode = 'failed';
        try { console.warn('[doc-viewer-router] Unsupported or unresolved target:', rawRef); } catch {}
        return false;
      }

      const theme = detectHostTheme(D, W);
      const viewerUrl = buildViewerUrl(rt, {
        filePath: resolved.filePath,
        lineStart: resolved.lineStart,
        theme,
      });
      const baseName = getBaseName(resolved.filePath);
      const title = `Doc Viewer · ${baseName}`;

      const { browserCtx, reduxStore } = discoverHostBridge();
      const treeId = resolveHostTreeId(reduxStore, browserCtx);

      if (reduxStore && typeof reduxStore.dispatch === 'function') {
        try {
          const st = reduxStore.getState?.() || {};
          const hasV2 = Boolean(st.sidePanelV2);
          const pane = getSidePanelPaneSlice(hasV2 ? st.sidePanelV2 : st.sidePanel, treeId);
          const existing = pane?.tabs?.find((t) => t.id === ROUTER_TAB_ID);
          let curInp = {};
          if (existing?.content?.customView?.serializedInputs) {
            try { curInp = JSON.parse(existing.content.customView.serializedInputs); } catch {}
          }
          const serializedInputs = JSON.stringify({
            ...curInp,
            tabId: ROUTER_TAB_ID,
            initialUrl: viewerUrl,
            entryUrl: viewerUrl,
            pageTitle: title,
          });
          openHostSidePanel(reduxStore, hasV2, st, treeId);
          dispatchBrowserContent(reduxStore, hasV2, treeId, ROUTER_TAB_ID, serializedInputs);
          reduxStore.dispatch({
            type: hasV2 ? 'sidePanelV2/setActiveTab' : 'sidePanel/setActiveTab',
            payload: hasV2 ? { panelScope: treeId, treeId, tabId: ROUTER_TAB_ID } : { treeId, tabId: ROUTER_TAB_ID },
          });
          if (typeof browserCtx?.openUrlInBrowserPane === 'function') {
            try {
              browserCtx.openUrlInBrowserPane(viewerUrl, { preferredTabId: ROUTER_TAB_ID, targetTreeId: treeId });
            } catch {}
          }
          lastOpenMode = 'redux';
          if (typeof env.onOpenViewer === 'function') {
            env.onOpenViewer({ url: viewerUrl, filePath: resolved.filePath, title, tabId: ROUTER_TAB_ID, rt });
          }
          return true;
        } catch {}
      }

      if (browserCtx && typeof browserCtx.openUrlInBrowserPane === 'function') {
        try {
          const res = browserCtx.openUrlInBrowserPane(viewerUrl, { preferredTabId: ROUTER_TAB_ID, targetTreeId: treeId });
          if (res !== false) {
            lastOpenMode = 'browserCtx';
            if (typeof env.onOpenViewer === 'function') {
              env.onOpenViewer({ url: viewerUrl, filePath: resolved.filePath, title, tabId: ROUTER_TAB_ID, rt });
            }
            return true;
          }
        } catch {}
      }

      if (typeof env.onOpenViewer === 'function') {
        lastOpenMode = 'callback';
        env.onOpenViewer({ url: viewerUrl, filePath: resolved.filePath, title, tabId: ROUTER_TAB_ID, rt });
        return true;
      }

      if (openInFallbackDrawer(rt, resolved, viewerUrl, title, theme)) {
        lastOpenMode = 'drawer';
        return true;
      }

      lastOpenMode = 'failed';
      try { console.warn('[doc-viewer-router] Failed to open Doc Viewer for:', resolved.filePath); } catch {}
      return false;
    }

    function resolveCaretPoint(clientX, clientY) {
      if (!D || !Number.isFinite(clientX) || !Number.isFinite(clientY)) return null;
      try {
        if (typeof D.caretRangeFromPoint === 'function') {
          const r = D.caretRangeFromPoint(clientX, clientY);
          if (r && r.startContainer) return { node: r.startContainer, offset: r.startOffset };
        }
        if (typeof D.caretPositionFromPoint === 'function') {
          const p = D.caretPositionFromPoint(clientX, clientY);
          if (p && p.offsetNode) return { node: p.offsetNode, offset: p.offset };
        }
      } catch {}
      return null;
    }

    function extractClickedDocTarget(ev) {
      const rawTarget = ev?.target || null;
      const el = rawTarget && rawTarget.nodeType === 1 ? rawTarget : rawTarget?.parentElement;
      if (!el || findClosest(el, CLICK_EXCLUDED_SELECTOR)) return null;
      if (findClosest(el, 'button[aria-label*="Close"], button[aria-label*="Remove"], button[aria-label*="Delete"], button[title*="Close"], button[title*="Remove"], button[aria-label*="关闭"], button[aria-label*="移除"], button[aria-label*="删除"], button[title*="关闭"], button[title*="移除"]')) {
        return null;
      }

      const autoSpan = findClosest(el, '.ag-omni-autolink[data-omni-path]');
      if (autoSpan) {
        const p = autoSpan.getAttribute('data-omni-path') || '';
        if (isSupportedDocViewerPath(p)) {
          const ls = parseInt(autoSpan.getAttribute('data-omni-line-start') || '', 10);
          return { rawRef: p, lineStart: Number.isFinite(ls) ? ls : null };
        }
        return null;
      }

      const anchor = findClosest(el, 'a[href]');
      if (anchor) {
        if (anchor.hasAttribute('download')) return null;
        const href = String(anchor.getAttribute('href') || '').trim();
        if (/^(?:https?|mailto|tel|javascript|data|blob):/i.test(href)) return null;
        if (isSupportedDocViewerPath(href)) {
          return { rawRef: href, lineStart: parseFileUriToPath(href).lineStart };
        }
      }

      const pill = findClosest(el, FILE_PILL_SELECTOR);
      if (pill) {
        let rawRef = firstAttr(pill, ['data-uri', 'data-active-file-uri', 'data-file-uri', 'data-file-path', 'data-path', 'href']);
        if (!rawRef || rawRef === '#') {
          const t = pill.getAttribute?.('title') || '';
          if (isPathLike(t) || /[\\/]/.test(t) || isSupportedDocViewerPath(t)) rawRef = t;
        }
        if (!rawRef) {
          const nested = pill.querySelector?.('[data-uri], a[href^="file:"], [data-file-path], [title]');
          rawRef = firstAttr(nested, ['data-uri', 'href', 'data-file-path', 'title']);
        }
        if (!rawRef) rawRef = readFiberFileHint(pill, 20);
        if (!rawRef && pill.matches?.('[role="treeitem"], [data-testid*="tree-item"]')) {
          const textCandidate = (pill.textContent || '').trim();
          if (textCandidate && !/\s{2,}/.test(textCandidate) && isSupportedDocViewerPath(textCandidate)) {
            rawRef = textCandidate;
          }
        }
        if (rawRef && isSupportedDocViewerPath(rawRef)) {
          return { rawRef, lineStart: parseFileUriToPath(rawRef).lineStart };
        }
        return null;
      }

      const thoughtCode = findClosest(el, 'code.ag-prism-thought-code, [data-testid*="code-block-header"], [data-code-file]');
      if (thoughtCode && el.tagName !== 'BUTTON') {
        const rawCode = firstAttr(thoughtCode, ['data-code-file', 'data-file-path']) || (thoughtCode.textContent || '').trim().replace(/^@/, '');
        if (rawCode && !/\s/.test(rawCode) && isSupportedDocViewerPath(rawCode)) {
          return { rawRef: rawCode, lineStart: parseFileUriToPath(rawCode).lineStart };
        }
      }

      const fileRow = findClosest(el, '[data-uri], [data-file-uri], [data-file-path], [data-path], [role="listitem"], [role="row"], [data-testid*="file"]');
      if (fileRow) {
        const rowRef =
          firstAttr(fileRow, ['data-uri', 'data-active-file-uri', 'data-file-uri', 'data-file-path', 'data-path']) ||
          readFiberFileHint(fileRow, 20);
        if (rowRef && isSupportedDocViewerPath(rowRef)) {
          return { rawRef: rowRef, lineStart: parseFileUriToPath(rowRef).lineStart };
        }
      }

      if (findClosest(el, SCAN_CONTAINER_SELECTOR)) {
        const sel = String(W?.getSelection?.()?.toString?.() || '').trim();
        if (!sel) {
          const pt = resolveCaretPoint(ev.clientX, ev.clientY);
          if (pt && pt.node?.nodeType === 3) {
            const spans = tokenizeBareFileTokens(pt.node.nodeValue || '');
            for (let i = 0; i < spans.length; i++) {
              const sp = spans[i];
              if (pt.offset >= sp.start && pt.offset <= sp.end) {
                return { rawRef: sp.raw, lineStart: sp.lineStart };
              }
            }
          }
        }
      }

      return null;
    }

    function onWinClickCapture(ev) {
      if (destroyed || ev.button !== 0 || ev.defaultPrevented || ev.altKey || ev.shiftKey) return;
      if (isRemoteWindow(W, D)) return;
      if (!getBridgeApi()) return;

      const hit = extractClickedDocTarget(ev);
      if (!hit) return;

      ev.preventDefault();
      ev.stopPropagation();
      if (typeof ev.stopImmediatePropagation === 'function') {
        ev.stopImmediatePropagation();
      }
      void openTargetInSidePane(hit.rawRef, { lineStart: hit.lineStart });
    }

    function matchesShallowHostError(root) {
      if (!root || root.nodeType !== 1) return false;
      const tid = String(root.getAttribute?.('data-testid') || '');
      if (tid === 'commentable-content' || root.classList?.contains?.('monaco-editor') || root.hasAttribute?.('data-ag-doc-viewer-owned')) {
        return false;
      }
      if ((root.childElementCount ?? root.children?.length ?? 0) > 12) return false;
      const txt = String(root.textContent || '');
      return txt.length > 0 && txt.length <= 4096 && HOST_AUX_ERROR_RE.test(txt);
    }

    function extractAuxFileRef(viewEl) {
      if (!viewEl) return '';
      const directAttr = firstAttr(viewEl, ['data-active-file-uri', 'data-file-uri', 'data-uri', 'data-file-path', 'data-omni-aux-file']);
      if (directAttr) return directAttr;
      const subNode = viewEl.querySelector?.('[data-active-file-uri], [data-file-uri], [data-uri], [data-file-path]');
      const subAttr = firstAttr(subNode, ['data-active-file-uri', 'data-file-uri', 'data-uri', 'data-file-path']);
      if (subAttr) return subAttr;
      const fromSelf = readFiberFileHint(viewEl, 20);
      if (fromSelf) return fromSelf;
      if (viewEl.firstElementChild) {
        const fromChild = readFiberFileHint(viewEl.firstElementChild, 10);
        if (fromChild) return fromChild;
      }
      if (viewEl.parentElement && viewEl.parentElement !== D?.body && viewEl.parentElement !== D?.documentElement) {
        return readFiberFileHint(viewEl.parentElement, 20);
      }
      return '';
    }

    function isValidAuxShell(shell) {
      if (!shell || shell === D?.body || shell === D?.documentElement) return false;
      const tid = String(shell.getAttribute?.('data-testid') || '');
      if (tid.includes('split') || tid === 'overview-panel-host' || tid === 'conversation-view') return false;
      if (shell.hasAttribute?.('data-ag-doc-viewer-owned') || shell.hasAttribute?.('data-ag-owned')) return false;
      if (shell.classList?.contains?.('monaco-diff-editor') || shell.querySelector?.('.monaco-diff-editor')) return false;
      return !findClosest(shell, '[data-testid="conversation-view"], aside, [role="dialog"], [data-testid*="diff"], .monaco-diff-editor, [data-ag-doc-viewer-owned="1"]');
    }

    function resolveAuxMountHost(viewEl) {
      const tid = String(viewEl.getAttribute?.('data-testid') || '');
      if (viewEl.classList?.contains?.('relative') && viewEl.classList?.contains?.('h-full') && isValidAuxShell(viewEl)) {
        return viewEl;
      }
      const isChildLeaf =
        tid === 'binary-file-no-preview' ||
        tid === 'artifact-pdf-no-preview' ||
        viewEl.hasAttribute?.('data-omni-aux-error') ||
        viewEl.hasAttribute?.('data-omni-aux-file') ||
        matchesShallowHostError(viewEl);
      if (isChildLeaf && viewEl.parentElement) {
        const shell = findClosest(viewEl.parentElement, '.relative.h-full.w-full');
        if (isValidAuxShell(shell)) return shell;
        const parent = viewEl.parentElement;
        const ptid = String(parent.getAttribute?.('data-testid') || '');
        if (parent !== D.body && parent !== D.documentElement && !ptid.includes('split') && ptid !== 'conversation-view' && parent.children?.length === 1) {
          return parent;
        }
      }
      return viewEl;
    }

    function isNodeAncestorOf(ancestor, node) {
      let cur = node?.parentElement;
      while (cur) {
        if (cur === ancestor) return true;
        cur = cur.parentElement;
      }
      return false;
    }

    function hasMountedOverlayAncestor(el) {
      let cur = el;
      while (cur && cur.nodeType === 1) {
        if (overlayByHost.has(cur) || overlayByView.has(cur)) return true;
        cur = cur.parentElement;
      }
      return false;
    }

    function rectsOverlap(a, b) {
      if (!a || !b || !(a.width > 0) || !(a.height > 0) || !(b.width > 0) || !(b.height > 0)) return false;
      const xOverlap = Math.min(a.right, b.right) - Math.max(a.left, b.left);
      const yOverlap = Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top);
      return xOverlap > 24 && yOverlap > 24;
    }

    function releaseSuppressedOmniLayersForRec(rec) {
      const set = suppressedLayers.get(rec);
      if (!set) return;
      for (const layerEl of set) {
        let stillNeeded = false;
        for (const [otherRec, otherSet] of suppressedLayers.entries()) {
          if (otherRec !== rec && otherSet.has(layerEl)) {
            stillNeeded = true;
            break;
          }
        }
        if (!stillNeeded) {
          try { layerEl.removeAttribute?.('data-ag-dv-suppressed'); } catch {}
        }
      }
      suppressedLayers.delete(rec);
    }

    function syncSuppressedOmniLayers(rec, hostRect) {
      if (!D || typeof D.querySelectorAll !== 'function') return;
      if (rec.activeMode !== 'viewer' || !hostRect || !(hostRect.width > 0) || !(hostRect.height > 0)) {
        releaseSuppressedOmniLayersForRec(rec);
        return;
      }
      const nextSet = new Set();
      for (const layerEl of D.querySelectorAll('.ag-omni-aux-layer')) {
        if (!layerEl || layerEl.hasAttribute?.('data-ag-doc-viewer-owned')) continue;
        const lr = typeof layerEl.getBoundingClientRect === 'function' ? layerEl.getBoundingClientRect() : null;
        if (rectsOverlap(hostRect, lr)) {
          nextSet.add(layerEl);
          if (layerEl.getAttribute?.('data-ag-dv-suppressed') !== '1') {
            layerEl.setAttribute?.('data-ag-dv-suppressed', '1');
          }
        }
      }
      const prevSet = suppressedLayers.get(rec);
      if (prevSet) {
        for (const oldEl of prevSet) {
          if (!nextSet.has(oldEl)) {
            let stillNeeded = false;
            for (const [otherRec, otherSet] of suppressedLayers.entries()) {
              if (otherRec !== rec && otherSet.has(oldEl)) {
                stillNeeded = true;
                break;
              }
            }
            if (!stillNeeded) {
              try { oldEl.removeAttribute?.('data-ag-dv-suppressed'); } catch {}
            }
          }
        }
      }
      if (nextSet.size > 0) suppressedLayers.set(rec, nextSet);
      else suppressedLayers.delete(rec);
    }

    function syncAllOverlayRects() {
      auxLayoutRaf = null;
      if (!mountedOverlays.size) return;
      for (const rec of mountedOverlays) {
        const h = rec.hostEl;
        const r = h && h.isConnected && typeof h.getBoundingClientRect === 'function' ? h.getBoundingClientRect() : null;
        if (!rec.layer?.style) continue;
        if (!r || !(r.width > 0) || !(r.height > 0)) {
          rec.layer.style.display = 'none';
          syncSuppressedOmniLayers(rec, null);
        } else {
          rec.layer.style.display = 'flex';
          rec.layer.style.left = `${Math.round(r.left)}px`;
          rec.layer.style.top = `${Math.round(r.top)}px`;
          rec.layer.style.width = `${Math.round(r.width)}px`;
          rec.layer.style.height = `${Math.round(r.height)}px`;
          syncSuppressedOmniLayers(rec, r);
        }
      }
    }

    function scheduleAuxLayoutSync() {
      if (!mountedOverlays.size || auxLayoutRaf !== null) return;
      if (typeof W?.requestAnimationFrame === 'function') {
        auxLayoutRaf = W.requestAnimationFrame(syncAllOverlayRects);
      } else {
        syncAllOverlayRects();
      }
    }

    function ensureAuxResizeObserver() {
      if (!auxResizeObserver && typeof W?.ResizeObserver === 'function') {
        try {
          auxResizeObserver = new W.ResizeObserver(() => scheduleAuxLayoutSync());
        } catch {}
      }
      return auxResizeObserver;
    }

    function unmountAuxOverlay(rec) {
      if (!rec) return;
      rec.gen += 1;
      releaseSuppressedOmniLayersForRec(rec);
      try { auxResizeObserver?.unobserve?.(rec.hostEl); } catch {}
      try { rec.layer?.remove?.(); } catch {}
      overlayByHost.delete(rec.hostEl);
      overlayByView.delete(rec.viewEl);
      mountedOverlays.delete(rec);
      if (!mountedOverlays.size && auxLayoutRaf !== null) {
        try { W?.cancelAnimationFrame?.(auxLayoutRaf); } catch {}
        auxLayoutRaf = null;
      }
    }

    async function activateViewerInOverlay(rec) {
      const opGen = rec.gen;
      rec.activeMode = 'viewer';
      rec.btnViewer?.setAttribute?.('data-active', '1');
      rec.btnRaw?.removeAttribute?.('data-active');
      rec.layer?.setAttribute?.('data-active-mode', 'viewer');

      const rt = await getRuntime(false);
      if (destroyed || !mountedOverlays.has(rec) || rec.gen !== opGen || rec.activeMode !== 'viewer') return;
      if (!rt) {
        // Bridge unavailable: gracefully yield back to native view
        switchOverlayMode(rec, false, { auto: true });
        return;
      }
      rec.runtime = rt;

      const theme = detectHostTheme(D, W);
      const nextSrc = buildViewerUrl(rt, { filePath: rec.filePath, theme });
      if (!rec.iframe && D) {
        const ifr = markOwned(D.createElement('iframe'));
        ifr.className = 'ag-doc-viewer-aux-frame';
        ifr.setAttribute('data-testid', 'ag-doc-viewer-aux-iframe');
        ifr.setAttribute('referrerpolicy', 'no-referrer');
        ifr.setAttribute('sandbox', 'allow-scripts allow-same-origin allow-forms allow-downloads allow-modals');
        rec.iframe = ifr;
        rec.layer.appendChild(ifr);
      }

      if (rec.iframe) {
        rec.iframe.hidden = false;
        rec.pendingOpen = { filePath: rec.filePath, theme };
        if (!rec.iframe.src) {
          rec.ready = false;
          rec.iframe.src = nextSrc;
        } else if (rec.ready) {
          postOpenToIframe(rec.iframe, rt.origin, rec.pendingOpen);
        } else if (rec.iframe.src !== nextSrc) {
          rec.iframe.src = nextSrc;
        }
      }
      syncAllOverlayRects();
    }

    function switchOverlayMode(rec, toViewer, opts = {}) {
      if (!opts.auto) rec.userToggled = true;
      if (toViewer) {
        void activateViewerInOverlay(rec);
      } else {
        rec.activeMode = 'raw';
        rec.btnRaw?.setAttribute?.('data-active', '1');
        rec.btnViewer?.removeAttribute?.('data-active');
        rec.layer?.removeAttribute?.('data-active-mode');
        if (rec.iframe) rec.iframe.hidden = true;
        syncAllOverlayRects();
      }
    }

    function reconcileMountedOverlays() {
      if (!mountedOverlays.size) return;
      for (const rec of Array.from(mountedOverlays)) {
        if (!rec.hostEl || !rec.hostEl.isConnected || findClosest(rec.hostEl, '.monaco-diff-editor, [data-testid*="diff"]')) {
          unmountAuxOverlay(rec);
          continue;
        }
        const curRaw = extractAuxFileRef(rec.hostEl) || extractAuxFileRef(rec.viewEl);
        if (!curRaw) continue;
        const curPath = parseFileUriToPath(curRaw).filePath;
        if (curPath && curPath !== rec.filePath) {
          if (isSupportedDocViewerPath(curPath)) {
            rec.filePath = curPath;
            rec.userToggled = false;
            rec.gen += 1;
            const bn = getBaseName(curPath);
            if (rec.fnameEl) {
              rec.fnameEl.textContent = bn;
              rec.fnameEl.title = curPath;
            }
            if (!rec.userToggled) {
              void activateViewerInOverlay(rec);
            }
          } else {
            unmountAuxOverlay(rec);
          }
        }
      }
      if (mountedOverlays.size) syncAllOverlayRects();
    }

    function collectAuxCandidates(scopeEl) {
      const seen = new Set();
      const candidates = [];
      const pushUnique = (el) => {
        if (el && el.nodeType === 1 && !seen.has(el)) {
          seen.add(el);
          candidates.push(el);
        }
      };

      const auxSplit = findClosest(scopeEl, '[data-testid="aux-pane-split"]') || scopeEl.querySelector?.('[data-testid="aux-pane-split"]');
      if (!auxSplit || typeof auxSplit.querySelectorAll !== 'function') return candidates;

      if (typeof auxSplit.matches === 'function' && auxSplit.matches(AUX_ERROR_SELECTOR)) pushUnique(auxSplit);
      for (const el of auxSplit.querySelectorAll(AUX_ERROR_SELECTOR)) pushUnique(el);

      const shells = [];
      if (typeof auxSplit.matches === 'function' && auxSplit.matches('.relative.h-full.w-full') && isValidAuxShell(auxSplit)) {
        shells.push(auxSplit);
      }
      for (const sh of auxSplit.querySelectorAll('.relative.h-full.w-full')) {
        if (isValidAuxShell(sh)) shells.push(sh);
      }
      for (const sh of shells) {
        if (sh.querySelector?.(AUX_ERROR_SELECTOR)) continue;
        if (matchesShallowHostError(sh)) {
          pushUnique(sh);
          continue;
        }
        const rawRef = extractAuxFileRef(sh);
        if (rawRef && isSupportedDocViewerPath(rawRef)) {
          if (!shells.some((other) => other !== sh && isNodeAncestorOf(other, sh))) {
            pushUnique(sh);
          }
        }
      }
      return candidates;
    }

    function scanAuxViews(scopeEl) {
      if (!D || !scopeEl || isRemoteWindow(W, D)) return;
      if (!getBridgeApi()) return;
      reconcileMountedOverlays();

      const candidates = collectAuxCandidates(scopeEl);
      for (const viewEl of candidates) {
        if (hasMountedOverlayAncestor(viewEl)) continue;
        const hostEl = resolveAuxMountHost(viewEl);
        if (!isValidAuxShell(hostEl) || overlayByHost.has(hostEl) || hasMountedOverlayAncestor(hostEl)) continue;
        const rawRef = extractAuxFileRef(viewEl) || (hostEl !== viewEl ? extractAuxFileRef(hostEl) : '');
        if (!rawRef || !isSupportedDocViewerPath(rawRef)) continue;
        const { filePath } = parseFileUriToPath(rawRef);

        const portal = getAuxPortal();
        if (!portal) continue;
        const layer = markOwned(D.createElement('div'));
        layer.className = 'ag-doc-viewer-aux-layer';
        layer.setAttribute('data-testid', 'ag-doc-viewer-aux-layer');
        const bar = markOwned(D.createElement('div'));
        bar.className = 'ag-doc-viewer-aux-bar';
        bar.setAttribute('data-testid', 'ag-doc-viewer-aux-bar');

        const btnViewer = markOwned(D.createElement('button'));
        btnViewer.type = 'button';
        btnViewer.className = 'ag-doc-viewer-btn';
        btnViewer.textContent = 'Doc Viewer';
        btnViewer.setAttribute('data-active', '1');

        const btnRaw = markOwned(D.createElement('button'));
        btnRaw.type = 'button';
        btnRaw.className = 'ag-doc-viewer-btn';
        btnRaw.textContent = '原生视图';

        const fnameEl = markOwned(D.createElement('span'));
        fnameEl.className = 'ag-doc-viewer-fname';
        fnameEl.textContent = getBaseName(filePath);
        fnameEl.title = filePath;

        bar.appendChild(btnViewer);
        bar.appendChild(btnRaw);
        bar.appendChild(fnameEl);
        layer.appendChild(bar);
        portal.appendChild(layer);

        const rec = {
          viewEl,
          hostEl,
          layer,
          bar,
          btnViewer,
          btnRaw,
          fnameEl,
          iframe: null,
          filePath,
          activeMode: 'viewer',
          userToggled: false,
          ready: false,
          pendingOpen: null,
          runtime: null,
          gen: 1,
        };

        btnViewer.addEventListener('click', () => switchOverlayMode(rec, true));
        btnRaw.addEventListener('click', () => switchOverlayMode(rec, false));

        overlayByHost.set(hostEl, rec);
        overlayByView.set(viewEl, rec);
        mountedOverlays.add(rec);
        try { ensureAuxResizeObserver()?.observe?.(hostEl); } catch {}
        void activateViewerInOverlay(rec);
      }
    }

    function scheduleAuxScan() {
      if (destroyed || scanTimer || !D) return;
      scanTimer = setTimeout(() => {
        scanTimer = null;
        if (!destroyed && mounted) {
          scanAuxViews(D.body || D.documentElement);
        }
      }, 60);
    }

    function onWindowMessage(ev) {
      if (destroyed || !ev || !ev.data || typeof ev.data !== 'object') return;
      if (ev.data.type !== 'ag-doc-viewer-ready') return;
      if (fallbackDrawer?.iframe && ev.source === fallbackDrawer.iframe.contentWindow) {
        fallbackDrawer.ready = true;
        const theme = detectHostTheme(D, W);
        const origin = fallbackDrawer.runtime?.origin || runtimeCache?.origin;
        if (origin) {
          try {
            fallbackDrawer.iframe.contentWindow.postMessage({ type: 'ag-doc-viewer-theme', theme }, origin);
          } catch {}
          if (fallbackDrawer.pendingOpen && fallbackDrawer.pendingOpen.filePath) {
            postOpenToIframe(fallbackDrawer.iframe, origin, fallbackDrawer.pendingOpen);
          }
        }
        return;
      }
      for (const rec of mountedOverlays) {
        if (rec.iframe && ev.source === rec.iframe.contentWindow) {
          rec.ready = true;
          const theme = detectHostTheme(D, W);
          const origin = rec.runtime?.origin || runtimeCache?.origin;
          if (origin) {
            try {
              rec.iframe.contentWindow.postMessage({ type: 'ag-doc-viewer-theme', theme }, origin);
            } catch {}
            if (rec.pendingOpen && rec.pendingOpen.filePath) {
              postOpenToIframe(rec.iframe, origin, rec.pendingOpen);
            }
          }
          break;
        }
      }
    }

    function broadcastThemeToOverlays() {
      const theme = detectHostTheme(D, W);
      if (fallbackDrawer?.iframe?.contentWindow) {
        const drawerOrigin = fallbackDrawer.runtime?.origin || runtimeCache?.origin;
        if (drawerOrigin) {
          try {
            fallbackDrawer.iframe.contentWindow.postMessage({ type: 'ag-doc-viewer-theme', theme }, drawerOrigin);
          } catch {}
        }
      }
      for (const rec of mountedOverlays) {
        const origin = rec.runtime?.origin || runtimeCache?.origin;
        if (rec.iframe?.contentWindow && origin) {
          try {
            rec.iframe.contentWindow.postMessage({ type: 'ag-doc-viewer-theme', theme }, origin);
          } catch {}
        }
      }
    }

    function mount() {
      if (mounted || destroyed || !D || !W) return;
      mounted = true;
      ensureStyleInjected();

      W.addEventListener('click', onWinClickCapture, true);
      W.addEventListener('message', onWindowMessage);
      W.addEventListener('resize', scheduleAuxLayoutSync);
      D.addEventListener('scroll', scheduleAuxLayoutSync, true);

      if (typeof W.MutationObserver === 'function') {
        const rootNode = D.body || D.documentElement;
        if (rootNode) {
          domObserver = new W.MutationObserver((mutations) => {
            for (let i = 0; i < mutations.length; i++) {
              const t = mutations[i].target;
              if (t && findClosest(t, '[data-ag-doc-viewer-owned="1"]')) continue;
              scheduleAuxScan();
              break;
            }
          });
          domObserver.observe(rootNode, {
            childList: true,
            subtree: true,
            attributes: true,
            attributeFilter: ['data-active-file-uri', 'data-file-uri', 'data-uri', 'data-file-path'],
          });
        }

        if (D.documentElement) {
          themeObserver = new W.MutationObserver(broadcastThemeToOverlays);
          themeObserver.observe(D.documentElement, {
            attributes: true,
            attributeFilter: ['data-theme', 'data-ag-cs-theme', 'class'],
          });
        }
      }

      if (typeof env.onAuxOverlayInit !== 'function') {
        scanAuxViews(D.body || D.documentElement);
      }
    }

    function destroy() {
      destroyed = true;
      mounted = false;
      if (scanTimer) { clearTimeout(scanTimer); scanTimer = null; }
      if (auxLayoutRaf !== null) { try { W?.cancelAnimationFrame?.(auxLayoutRaf); } catch {} auxLayoutRaf = null; }
      if (domObserver) { try { domObserver.disconnect(); } catch {} domObserver = null; }
      if (themeObserver) { try { themeObserver.disconnect(); } catch {} themeObserver = null; }
      if (auxResizeObserver) { try { auxResizeObserver.disconnect(); } catch {} auxResizeObserver = null; }

      for (const rec of Array.from(mountedOverlays)) unmountAuxOverlay(rec);
      closeFallbackDrawer();

      W?.removeEventListener?.('click', onWinClickCapture, true);
      W?.removeEventListener?.('message', onWindowMessage);
      W?.removeEventListener?.('resize', scheduleAuxLayoutSync);
      D?.removeEventListener?.('scroll', scheduleAuxLayoutSync, true);

      try { D?.getElementById?.(STYLE_EL_ID)?.remove?.(); } catch {}
      try { D?.getElementById?.(AUX_PORTAL_ID)?.remove?.(); } catch {}
    }

    return {
      mount,
      destroy,
      scanAuxViews: () => scanAuxViews(D?.body || D?.documentElement),
      openTargetInSidePane,
      getState: () => ({
        mounted,
        destroyed,
        overlayCount: mountedOverlays.size,
        hasDrawer: Boolean(fallbackDrawer && fallbackDrawer.layer && fallbackDrawer.layer.isConnected),
        hasBridge: Boolean(getBridgeApi()),
        lastClickHit,
        lastOpenMode,
        locationOrigin: String(W?.location?.origin || ''),
      }),
    };
  }

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = {
      DOC_VIEWER_EXTS,
      isSupportedDocViewerPath,
      isBrainArtifactPath,
      parseFileUriToPath,
      tokenizeBareFileTokens,
      createDocViewerRouter,
    };
  }
  if (!IS_BROWSER) return;

  try {
    if (window !== window.top) return;
    const pathname = String(window.location?.pathname || '');
    const search = String(window.location?.search || '');
    if (pathname === '/viewer' && search.includes('dv_token=')) return;
    if (window.__agyDocViewerRouterInstalled) return;
    window.__agyDocViewerRouterInstalled = true;

    const router = createDocViewerRouter({ window, document });
    window.__agyDocViewerRouter = router;
    if (document.readyState === 'loading') {
      document.addEventListener('DOMContentLoaded', () => router.mount(), { once: true });
    } else {
      router.mount();
    }
  } catch {}
})();
