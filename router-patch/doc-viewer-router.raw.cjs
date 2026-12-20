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

  const CONVERSATION_ROOT_SELECTOR = [
    '[data-testid="conversation-view"]',
    '[data-testid="conversation-messages"]',
    '[data-testid="chat-messages"]',
    '[data-testid="trajectory-view"]',
  ].join(', ');

  const CONVERSATION_CONTENT_SELECTOR = [
    '[data-testid="planner-response-text"]',
    '[data-testid="agent-response"]',
    '[data-testid="user-message"]',
    '[data-testid="user-message-document-chip"]',
    '[data-testid="attached-context-pill"]',
    '[data-testid="bubble-artifact-card"]',
    '[data-testid="artifact-card"]',
    '[data-testid="artifact-row"]',
    '[data-testid="entity-pill"]',
    '.inline-pill',
    '.ag-prism-thought-file-pill',
    '.ag-omni-autolink[data-omni-path]',
    '.markdown-body',
    '[data-omni-scan="true"]',
    '[role="log"]',
  ].join(', ');

  const SCAN_CONTAINER_SELECTOR = [
    '[data-testid="planner-response-text"]',
    '[data-testid="agent-response"]',
    '[data-testid="user-message"]',
    '.markdown-body',
    '[data-omni-scan="true"]',
  ].join(', ');

  const HARD_EXCLUDED_SELECTOR = [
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
    '[data-testid="file-diff"]',
    '[data-testid*="diff-editor"]',
    '[data-testid*="diff-view"]',
    '[role="menu"]',
    '[role="dialog"]',
    '[role="tab"]',
    '[role="tablist"]',
    '[role="toolbar"]',
    '[role="menubar"]',
    '.ag-omni-menu',
    '[role="tree"]',
    '[role="treeitem"]',
    '[data-testid*="file-tree"]',
    '[data-testid*="tree-item"]',
    '[data-testid="artifact-view"]',
    '[data-testid="background-task-command"]',
    '[data-testid="terminal-output"]',
  ].join(', ');

  const REGION_EXCLUDED_SELECTOR = [
    '[data-testid*="side-panel"]',
    '[data-testid*="sidepanel"]',
    '[data-testid*="conversation-list"]',
    '[data-testid*="left-sidebar"]',
    '[data-testid*="nav-sidebar"]',
    'nav',
    '[role="navigation"]',
    '[role="banner"]',
  ].join(', ');

  const LAYOUT_WRAPPER_DESCENDANT_SELECTOR = [
    '[data-testid="conversation-view"]',
    '[data-testid="agent-input-box"]',
    '[data-testid="planner-response-text"]',
    '[data-testid="agent-response"]',
    '[data-testid="user-message"]',
  ].join(', ');

  const ACTION_BUTTON_SELECTOR = [
    'button[aria-label*="Close"]',
    'button[aria-label*="Remove"]',
    'button[aria-label*="Delete"]',
    'button[aria-label*="Copy"]',
    'button[title*="Close"]',
    'button[title*="Remove"]',
    'button[title*="Delete"]',
    'button[title*="Copy"]',
    'button[aria-label*="关闭"]',
    'button[aria-label*="移除"]',
    'button[aria-label*="删除"]',
    'button[aria-label*="复制"]',
    'button[title*="关闭"]',
    'button[title*="移除"]',
    'button[title*="删除"]',
    'button[title*="复制"]',
  ].join(', ');

  const INTERACTIVE_DOC_TARGET_SELECTOR = [
    'a',
    'button',
    '[role="button"]',
    '[role="link"]',
    '[data-testid*="file"]',
    '[data-testid*="doc"]',
    '[data-testid*="chip"]',
    '[data-testid*="pill"]',
    '[data-testid*="artifact"]',
    '[data-testid*="attachment"]',
  ].join(', ');

  const CONVERSATION_DOC_PILL_SELECTOR = [
    '.ag-omni-autolink[data-omni-path]',
    '[data-testid="entity-pill"]',
    '.inline-pill',
    'bdi.context-scope-mention',
    '.ag-prism-thought-file-pill',
    '[data-testid="attached-context-pill"]',
    '[data-testid="user-message-document-chip"]',
    '[data-testid="artifact-card"]',
    '[data-testid="bubble-artifact-card"]',
    '[data-testid="artifact-row"]',
  ].join(', ');

  const BARE_FILE_TOKEN_RE = new RegExp(
    [
      '\\b([A-Za-z]:[\\\\/](?:[^\\\\/\\s<>"\'|?*:\\r\\n]+[\\\\/])*[^\\\\/\\s<>"\'|?*:\\r\\n]+\\.[A-Za-z0-9]{1,8}(?:#L\\d+(?:-L?\\d+)?|:\\d+(?::\\d+)?)?)',
      '(?<![A-Za-z0-9_@:/.-])((?:\\.{1,2}\\/|~\\/|\\/(?![\\/\\s])|[A-Za-z0-9_.\\u0080-\\uFFFF-]+\\/)(?:[^\\\\/\\s<>"\'|?*:\\r\\n]+\\/)*[^\\\\/\\s<>"\'|?*:\\r\\n]+\\.[A-Za-z0-9]{1,8}(?:#L\\d+(?:-L?\\d+)?|:\\d+(?::\\d+)?)?)',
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
  const TOAST_PORTAL_ID = 'ag-doc-viewer-toast-portal';
  const ROUTER_TAB_ID = 'agy-doc-viewer__main';

  const ROUTER_CSS = [
    '.ag-doc-viewer-aux-bar{display:flex;align-items:center;gap:6px;height:28px;min-height:28px;padding:0 10px;border-bottom:1px solid var(--ag-cs-border-1,var(--border,rgba(148,163,184,.18)));background:var(--ag-cs-tonal-2,var(--card,rgba(20,23,30,.94)));color:var(--foreground,#e2e8f0);font-family:system-ui,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;font-size:11.5px;flex-shrink:0;pointer-events:auto}',
    '.ag-doc-viewer-btn{display:inline-flex;align-items:center;justify-content:center;height:20px;padding:0 8px;border:1px solid transparent;border-radius:4px;background:transparent;color:inherit;font-size:11px;line-height:1;cursor:pointer;opacity:.82}',
    '.ag-doc-viewer-btn:hover{opacity:1;background:rgba(148,163,184,.16)}',
    '.ag-doc-viewer-fname{margin-left:0;margin-right:auto;max-width:78%;font-size:11px;color:var(--muted-foreground,#94a3b8);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;user-select:none}',
    '.ag-doc-viewer-aux-frame{width:100%;flex:1 1 0%;min-height:0;border:0;display:block;pointer-events:auto;background:var(--ag-cs-tonal-0,var(--background,#0b0b0e))}',
    '.ag-doc-viewer-dock{position:fixed;top:38px;right:0;bottom:0;width:var(--ag-dv-dock-width,480px);max-width:100vw;display:flex;flex-direction:column;z-index:26;pointer-events:auto;border-left:1px solid var(--ag-cs-border-1,var(--border,rgba(148,163,184,.22)));background:var(--ag-cs-tonal-0,var(--background,#0b0b0e));box-shadow:-4px 0 18px rgba(0,0,0,.22)}',
    '.ag-doc-viewer-dock-resizer{position:absolute;top:0;left:-3px;bottom:0;width:6px;cursor:ew-resize;z-index:2;background:transparent}',
    '.ag-doc-viewer-dock-resizer:hover{background:rgba(59,130,246,.38)}',
    'html[data-ag-dv-dock-open="1"] body{box-sizing:border-box!important;padding-right:var(--ag-dv-dock-width,480px)!important;overflow-x:hidden!important}',
    'html[data-ag-dv-dock-open="1"] body>:not(#ag-doc-viewer-aux-portal):not(#ag-doc-viewer-toast-portal){max-width:calc(100vw - var(--ag-dv-dock-width,480px))!important}',
    'html[data-ag-dv-dock-open="1"] [data-testid="aux-pane-split"]{max-width:calc(100vw - var(--ag-dv-dock-width,480px))!important}',
    '.ag-doc-viewer-toast{position:fixed;top:52px;left:50%;right:auto;transform:translateX(-50%);z-index:2147483647;box-sizing:border-box;max-width:min(420px,calc(100vw - 36px));display:flex;align-items:flex-start;gap:10px;padding:10px 12px;border-radius:8px;border:1px solid var(--ag-cs-border-1,var(--border,rgba(148,163,184,.28)));border-left:3px solid #f59e0b;background:var(--ag-cs-tonal-2,var(--card,rgba(20,23,30,.96)));color:var(--foreground,#e2e8f0);box-shadow:0 8px 28px rgba(0,0,0,.32);font-family:system-ui,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;pointer-events:auto}',
    'html[data-ag-dv-dock-open="1"] .ag-doc-viewer-toast{left:calc((100vw - var(--ag-dv-dock-width,480px)) / 2);max-width:min(420px,calc(100vw - var(--ag-dv-dock-width,480px) - 36px))}',
    '.ag-doc-viewer-toast-body{min-width:0;flex:1 1 auto}',
    '.ag-doc-viewer-toast-title{font-size:12.5px;font-weight:600;line-height:1.4;color:var(--foreground,#f8fafc)}',
    '.ag-doc-viewer-toast-path{margin-top:3px;font-size:11px;line-height:1.35;color:var(--muted-foreground,#94a3b8);word-break:break-all;overflow:hidden;text-overflow:ellipsis;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical}',
    '.ag-doc-viewer-toast-close{flex-shrink:0;display:inline-flex;align-items:center;justify-content:center;width:20px;height:20px;border:0;border-radius:4px;background:transparent;color:var(--muted-foreground,#94a3b8);font-size:14px;line-height:1;cursor:pointer}',
    '.ag-doc-viewer-toast-close:hover{background:rgba(148,163,184,.18);color:var(--foreground,#f8fafc)}',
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
    if (/^(?:antigravity|antigravity-ide|vscode|vscode-insiders):\/\/file/i.test(cleaned)) {
      cleaned = 'file://' + cleaned.replace(/^(?:antigravity|antigravity-ide|vscode|vscode-insiders):\/\/file/i, '');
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
      if (/^\/[A-Za-z]:[\\/]/.test(pathStr)) {
        pathStr = pathStr.slice(1).replace(/\//g, '\\');
      } else if (/^[A-Za-z]:[\\/]/.test(pathStr)) {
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

  function stepParent(cur) {
    if (!cur) return null;
    if (cur.parentElement) return cur.parentElement;
    if (cur.parentNode) {
      if (cur.parentNode.nodeType === 11) return cur.parentNode.host || null;
      if (cur.parentNode.nodeType === 1) return cur.parentNode;
    }
    return null;
  }

  function findClosest(el, selector) {
    let cur = el && el.nodeType === 1 ? el : stepParent(el);
    while (cur && cur.nodeType === 1) {
      if (typeof cur.matches === 'function' && cur.matches(selector)) return cur;
      cur = stepParent(cur);
    }
    return null;
  }

  function isLayoutWrapper(node) {
    if (!node || node.nodeType !== 1) return false;
    return Boolean(node.querySelector?.(LAYOUT_WRAPPER_DESCENDANT_SELECTOR));
  }

  function findExcludedRegion(el) {
    let cur = el && el.nodeType === 1 ? el : stepParent(el);
    while (cur && cur.nodeType === 1) {
      if (typeof cur.matches === 'function' && cur.matches(REGION_EXCLUDED_SELECTOR)) {
        if (!isLayoutWrapper(cur)) return cur;
      }
      cur = stepParent(cur);
    }
    return null;
  }

  function findExcludedHard(el) {
    let cur = el && el.nodeType === 1 ? el : stepParent(el);
    while (cur && cur.nodeType === 1) {
      if (typeof cur.matches === 'function' && cur.matches(HARD_EXCLUDED_SELECTOR)) {
        if (!isLayoutWrapper(cur)) return cur;
      }
      cur = stepParent(cur);
    }
    return null;
  }

  function findActionButton(el) {
    const btn = findClosest(el, ACTION_BUTTON_SELECTOR);
    if (!btn) return null;
    if (
      btn.hasAttribute?.('data-uri') ||
      btn.hasAttribute?.('data-file-uri') ||
      btn.hasAttribute?.('data-file-path') ||
      btn.hasAttribute?.('data-active-file-uri') ||
      btn.matches?.(CONVERSATION_DOC_PILL_SELECTOR)
    ) {
      return null;
    }
    return btn;
  }

  function describeMatchedEl(node) {
    if (!node || node.nodeType !== 1) return '';
    const tag = String(node.tagName || '').toLowerCase();
    const tid = node.getAttribute?.('data-testid');
    if (tid) return `${tag}[data-testid="${tid}"]`.slice(0, 80);
    const role = node.getAttribute?.('role');
    if (role) return `${tag}[role="${role}"]`.slice(0, 80);
    const cls = String(node.className || '').trim().split(/\s+/).filter(Boolean)[0];
    return (cls ? `${tag}.${cls}` : tag).slice(0, 80);
  }

  function isPathLike(s) {
    return typeof s === 'string' && (
      /^(?:file|antigravity|antigravity-ide|vscode|vscode-insiders|vscode-file):\/\//i.test(s) ||
      /^[A-Za-z]:[\\/]/.test(s) ||
      s.startsWith('/')
    );
  }

  function firstAttr(el, names) {
    if (!el || typeof el.getAttribute !== 'function') return '';
    for (let i = 0; i < names.length; i++) {
      const v = el.getAttribute(names[i]);
      if (v) return v;
    }
    return '';
  }

  const FILE_SCHEME_URI_RE = /^(?:file|antigravity|antigravity-ide|vscode|vscode-insiders|vscode-file):\/\//i;

  function isTrulyExternalHref(rawRef) {
    return /^(?:https?|mailto|tel|data|blob|sidecar|conversation):/i.test(String(rawRef || '').trim());
  }

  function isExternalUri(rawRef) {
    return /^(?:https?|mailto|tel|javascript|data|blob|sidecar|conversation):/i.test(String(rawRef || '').trim());
  }

  function isCandidateDocRef(s) {
    if (typeof s !== 'string') return false;
    const trimmed = s.trim();
    if (!trimmed || isExternalUri(trimmed)) return false;
    return FILE_SCHEME_URI_RE.test(trimmed) || /[\\/]/.test(trimmed) || isSupportedDocViewerPath(trimmed);
  }

  function hasDocExtHint(text) {
    const s = String(text || '').trim();
    if (!s || s.length > 220) return false;
    const m = s.match(/\.([A-Za-z0-9]{1,8})(?:(?=$)|[\s)\]}>.,;:!?'"#`，。；：！？）】》])/g);
    if (!m) return false;
    for (let i = 0; i < m.length; i++) {
      const ext = m[i].slice(1).replace(/[\s)\]}>.,;:!?'"#`，。；：！？）】》]+$/, '').toLowerCase();
      if (DOC_VIEWER_EXTS.has(ext)) return true;
    }
    return false;
  }

  function hasReactClickProp(node) {
    if (!node || typeof node !== 'object') return false;
    try {
      const keys = Object.keys(node);
      for (let i = 0; i < keys.length; i++) {
        const k = keys[i];
        if (!k.startsWith('__reactProps') && !k.startsWith('__reactFiber')) continue;
        const val = node[k];
        const p = val && typeof val === 'object' ? (val.memoizedProps || val) : null;
        if (
          p &&
          (typeof p.onClick === 'function' ||
            typeof p.onMouseDown === 'function' ||
            typeof p.onPointerDown === 'function')
        ) {
          return true;
        }
      }
    } catch {}
    return false;
  }

  function readFiberFileHint(el, maxDepth = 24, bodyEl = null) {
    if (!el || typeof el !== 'object') return '';
    try {
      const fk =
        Object.keys(el).find((k) => k.startsWith('__reactFiber')) ||
        Object.keys(el).find((k) => k.startsWith('__reactProps'));
      let cur = fk ? el[fk] : null;
      const nestedKeys = [
        'file', 'node', 'item', 'entry', 'document', 'artifact',
        'citation', 'link', 'mention', 'contextItem', 'attachment',
        'location', 'fileLocation', 'parsedUri', 'resource', 'properties',
        'data', 'metadata',
      ];
      for (let depth = 0; depth < maxDepth && cur; depth++, cur = cur.return) {
        if (depth > 0 && cur.stateNode && cur.stateNode.nodeType === 1) {
          const sn = cur.stateNode;
          if (
            sn === bodyEl ||
            sn.matches?.(CONVERSATION_ROOT_SELECTOR) ||
            sn.matches?.(SCAN_CONTAINER_SELECTOR) ||
            sn.matches?.('[data-cascade-id]') ||
            sn.matches?.('[role="listitem"]') ||
            sn.matches?.('[role="log"]')
          ) {
            break;
          }
        }
        if (isPathLike(cur.key) && isCandidateDocRef(cur.key)) return cur.key;
        const p = cur.memoizedProps || (depth === 0 ? cur : null);
        if (p && typeof p === 'object') {
          const directKeys = [
            p.fileUri, p.uri, p.filePath, p.absoluteUri, p.absolutePath, p.fullPath,
            p.docUri, p.docPath, p.documentPath, p.targetUri, p.targetPath, p.resourceUri, p.rawHref,
            p['data-uri'], p['data-active-file-uri'], p['data-file-uri'], p['data-file-path'], p['data-path'], p['data-href'],
            p.href, p.url, p.path, p.link, p.target, p.src, p.to,
            p.node?.properties?.href, p.node?.properties?.title, p.node?.url, p.properties?.href,
          ];
          for (let i = 0; i < directKeys.length; i++) {
            if (isCandidateDocRef(directKeys[i])) return directKeys[i];
          }
          const parsedObj = p.parsedUri || p.resource;
          const objPath = parsedObj && typeof parsedObj === 'object' ? (parsedObj.fsPath || parsedObj.path || '') : '';
          if (isCandidateDocRef(objPath)) return objPath;
          for (let i = 0; i < nestedKeys.length; i++) {
            const nested = p[nestedKeys[i]];
            if (nested && typeof nested === 'object') {
              const nestedUriObj = nested.uri && typeof nested.uri === 'object' ? (nested.uri.fsPath || nested.uri.path || '') : '';
              const nestedRef =
                nestedUriObj ||
                nested.uri || nested.fileUri || nested.fsPath || nested.path ||
                nested.filePath || nested.absoluteUri || nested.absolutePath || nested.fullPath ||
                nested.href || nested.url || nested.target || nested.properties?.href || '';
              if (isCandidateDocRef(nestedRef)) {
                return nestedRef;
              }
            }
          }
          if (Array.isArray(p.artifactUris) && isCandidateDocRef(p.artifactUris[0])) return p.artifactUris[0];
          if (isPathLike(p.title) && isCandidateDocRef(p.title)) return p.title;
          const pKeys = Object.keys(p);
          for (let i = 0; i < pKeys.length; i++) {
            const k = pKeys[i];
            if (k === 'children' || k === 'key' || k === 'ref') continue;
            const v = p[k];
            if (typeof v === 'string') {
              const t = v.trim();
              if (
                t &&
                !isExternalUri(t) &&
                (FILE_SCHEME_URI_RE.test(t) || /^[A-Za-z]:[\\/]/.test(t)) &&
                isSupportedDocViewerPath(t)
              ) {
                return t;
              }
            }
          }
        }
        if (depth <= 12 && cur.memoizedState && typeof cur.memoizedState === 'object') {
          let hook = cur.memoizedState;
          for (let h = 0; h < 8 && hook && typeof hook === 'object'; h++) {
            const ms = hook.memoizedState;
            if (typeof ms === 'string') {
              const t = ms.trim();
              if (t && !isExternalUri(t) && FILE_SCHEME_URI_RE.test(t) && isSupportedDocViewerPath(t)) {
                return t;
              }
            } else if (ms && typeof ms === 'object') {
              const cand = ms.uri || ms.fileUri || ms.fsPath || ms.path || ms.filePath || ms.href || '';
              if (typeof cand === 'string') {
                const t = cand.trim();
                if (t && !isExternalUri(t) && FILE_SCHEME_URI_RE.test(t) && isSupportedDocViewerPath(t)) {
                  return t;
                }
              }
            }
            hook = hook.next;
          }
        }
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

  function serializeTreeScope(treeId) {
    if (!treeId || typeof treeId !== 'object') return 'home';
    if (treeId.kind === 'cascadeId' && treeId.cascadeId) return `c:${treeId.cascadeId}`;
    if (treeId.kind === 'newConversation' && treeId.projectId) return `p:${treeId.projectId}`;
    if (treeId.kind === 'customView' && treeId.viewId) return `v:${treeId.viewId}`;
    return 'home';
  }

  function buildViewerUrl(rt, opts) {
    const u = new URL('/viewer', rt.origin);
    u.searchParams.set('dv_token', rt.token);
    if (opts.filePath) u.searchParams.set('dv_path', opts.filePath);
    if (opts.lineStart && opts.lineStart >= 1) u.searchParams.set('dv_page', String(opts.lineStart));
    if (opts.theme === 'light' || opts.theme === 'dark') u.searchParams.set('dv_theme', opts.theme);
    if (opts.scope) u.searchParams.set('dv_scope', opts.scope);
    return u.toString();
  }

  function createDocViewerRouter(env = {}) {
    const W = env.window || (typeof window !== 'undefined' ? window : globalThis);
    const D = env.document || W?.document || null;

    let mounted = false;
    let destroyed = false;
    let runtimeCache = null;
    let runtimePending = null;
    let hostBridgeCache = null;
    let cachedWorkspaceRoots = [];

    let themeObserver = null;

    let dockedSidebar = null;
    let dockWidth = 0;
    let preferredDockWidth = 0;
    let dockResizeCleanup = null;
    let lastClickHit = null;
    let lastOpenMode = '';
    let lastOpenError = '';
    let activeToastEl = null;
    let activeToastAnchorEl = null;
    let toastTimer = null;
    let lastNotice = '';
    let cleanEventUnsub = null;
    const startupPolicyTimers = [];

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

    function getToastPortal() {
      const b = D?.body || D?.documentElement;
      if (!b) return null;
      let p = D.getElementById?.(TOAST_PORTAL_ID) || b.querySelector?.(`#${TOAST_PORTAL_ID}`);
      if (!p && D.body && typeof D.createElement === 'function') {
        p = markOwned(D.createElement('div'));
        p.id = TOAST_PORTAL_ID;
        if (p.style) p.style.cssText = 'position:fixed;inset:0;pointer-events:none;z-index:2147483647';
        D.body.appendChild(p);
      }
      return p || b;
    }

    function setRootCssVar(name, value) {
      const de = D?.documentElement;
      if (!de || !de.style) return;
      if (typeof de.style.setProperty === 'function') {
        de.style.setProperty(name, value);
      } else {
        de.style[name] = value;
      }
    }

    function removeRootCssVar(name) {
      const de = D?.documentElement;
      if (!de || !de.style) return;
      if (typeof de.style.removeProperty === 'function') {
        de.style.removeProperty(name);
      } else {
        delete de.style[name];
      }
    }

    function computeDockedWidth(preferred) {
      const vw = Number(W?.innerWidth) > 0 ? Number(W.innerWidth) : 1280;
      const maxAllowed = vw >= 700
        ? Math.max(320, vw - 360)
        : Math.max(200, Math.floor(vw * 0.5));
      const minAllowed = Math.min(320, maxAllowed);
      const baseWidth = Number.isFinite(preferred) && preferred > 0
        ? Math.round(preferred)
        : Math.round(Math.min(vw * 0.46, 760));
      return Math.max(minAllowed, Math.min(maxAllowed, baseWidth));
    }

    function applyDockedLayout(widthPx) {
      const w = computeDockedWidth(widthPx);
      dockWidth = w;
      const de = D?.documentElement;
      if (de) {
        de.setAttribute?.('data-ag-dv-dock-open', '1');
        setRootCssVar('--ag-dv-dock-width', `${w}px`);
      }
      return w;
    }

    function discoverHostBridge() {
      if (typeof env.discoverHostBridge === 'function') return env.discoverHostBridge();
      if (
        hostBridgeCache &&
        Date.now() - hostBridgeCache.at < 5000 &&
        typeof hostBridgeCache.reduxStore?.getState === 'function' &&
        typeof hostBridgeCache.reduxStore?.dispatch === 'function' &&
        typeof hostBridgeCache.browserCtx?.openUrlInBrowserPane === 'function'
      ) {
        return { browserCtx: hostBridgeCache.browserCtx, reduxStore: hostBridgeCache.reduxStore };
      }
      let browserCtx = null;
      let reduxStore = null;
      if (!D) return { browserCtx, reduxStore };
      try {
        const hostCandidates = [
          D.getElementById?.('root'),
          D.getElementById?.('app'),
          ...(D.body?.children ? Array.from(D.body.children) : []),
          D.body,
        ].filter(Boolean);
        const seenHosts = new Set();
        const queue = [];
        for (const hostNode of hostCandidates) {
          if (seenHosts.has(hostNode)) continue;
          seenHosts.add(hostNode);
          for (const k of Object.keys(hostNode)) {
            if ((k.startsWith('__reactContainer') || k.startsWith('__reactFiber')) && hostNode[k]) {
              const fiber = hostNode[k];
              queue.push(fiber?.stateNode?.current || fiber);
            }
          }
        }
        const seen = new Set();
        let head = 0;
        let steps = 0;
        while (head < queue.length && steps++ < 30000 && (!browserCtx || !reduxStore)) {
          const n = queue[head++];
          if (!n || seen.has(n)) continue;
          seen.add(n);
          const mp = n.memoizedProps;
          if (mp && typeof mp === 'object') {
            if (!reduxStore) {
              const storeCandidate =
                typeof mp.store?.getState === 'function' && typeof mp.store?.dispatch === 'function'
                  ? mp.store
                  : typeof mp.value?.store?.getState === 'function' && typeof mp.value?.store?.dispatch === 'function'
                    ? mp.value.store
                    : null;
              if (storeCandidate) reduxStore = storeCandidate;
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
      if (browserCtx && reduxStore) {
        hostBridgeCache = { browserCtx, reduxStore, at: Date.now() };
      }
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

    function resolveHostTreeId(reduxStore, browserCtx, clickedEl) {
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
      if (clickedEl) {
        const closestCid = findClosest(clickedEl, '[data-cascade-id]')?.getAttribute?.('data-cascade-id') || '';
        if (closestCid && GUID_RE.test(closestCid)) return { kind: 'cascadeId', cascadeId: closestCid };
      }
      const domNodes = typeof D?.querySelectorAll === 'function'
        ? D.querySelectorAll('[data-cascade-id]')
        : (D?.querySelector?.('[data-cascade-id]') ? [D.querySelector('[data-cascade-id]')] : []);
      for (let i = 0; i < domNodes.length; i++) {
        const node = domNodes[i];
        if (!node || findExcludedRegion(node) || findClosest(node, 'aside')) continue;
        const domCid = node.getAttribute?.('data-cascade-id') || '';
        if (domCid && GUID_RE.test(domCid)) return { kind: 'cascadeId', cascadeId: domCid };
      }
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
      try {
        reduxStore.dispatch({ type: 'sidePanel/setSidePanelOpen', payload: { treeId, isOpen: true } });
      } catch {}
      if (hasV2) {
        try {
          reduxStore.dispatch({
            type: 'sidePanelV2/setSidePanelOpen',
            payload: { panelScope: treeId, treeId, isOpen: true },
          });
        } catch {}
        if (treeId?.kind === 'cascadeId' && st.sidePanelV2?.overviewPanelOpen?.[treeId.cascadeId]) {
          try {
            reduxStore.dispatch({
              type: 'sidePanelV2/setOverviewPanelOpen',
              payload: { cascadeId: treeId.cascadeId, open: false },
            });
          } catch {}
        }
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

    function iterSidePanelPanes(sliceObj) {
      const out = [];
      if (!sliceObj || typeof sliceObj !== 'object') return out;
      if (sliceObj.conversationPanes && typeof sliceObj.conversationPanes === 'object') {
        for (const [cid, pane] of Object.entries(sliceObj.conversationPanes)) {
          const treeId = { kind: 'cascadeId', cascadeId: cid };
          out.push({ treeId, scope: serializeTreeScope(treeId), pane });
        }
      }
      if (sliceObj.newConversationPanes && typeof sliceObj.newConversationPanes === 'object') {
        for (const [pid, pane] of Object.entries(sliceObj.newConversationPanes)) {
          const treeId = { kind: 'newConversation', projectId: pid };
          out.push({ treeId, scope: serializeTreeScope(treeId), pane });
        }
      }
      if (sliceObj.customViewPanes && typeof sliceObj.customViewPanes === 'object') {
        for (const [vid, pane] of Object.entries(sliceObj.customViewPanes)) {
          const treeId = { kind: 'customView', viewId: vid };
          out.push({ treeId, scope: serializeTreeScope(treeId), pane });
        }
      }
      if (sliceObj.homePane && typeof sliceObj.homePane === 'object') {
        const treeId = { kind: 'home' };
        out.push({ treeId, scope: serializeTreeScope(treeId), pane: sliceObj.homePane });
      }
      return out;
    }

    function isDocViewerSideTab(tab) {
      if (!tab || typeof tab !== 'object') return false;
      if (tab.id === ROUTER_TAB_ID) return true;
      const rawInputs = tab?.content?.customView?.serializedInputs;
      if (typeof rawInputs === 'string' && rawInputs.trim()) {
        try {
          const parsed = JSON.parse(rawInputs);
          const urlStr = String(parsed?.initialUrl || parsed?.entryUrl || '');
          if (urlStr) {
            const u = new URL(urlStr, 'http://127.0.0.1');
            return u.pathname === '/viewer' && u.searchParams.has('dv_token');
          }
        } catch {}
      }
      return false;
    }

    function isStaleDocViewerTab(tab, currentRuntime) {
      if (!tab || typeof tab !== 'object') return false;
      let urlStr = '';
      const rawInputs = tab?.content?.customView?.serializedInputs;
      if (typeof rawInputs === 'string' && rawInputs.trim()) {
        try {
          const parsed = JSON.parse(rawInputs);
          urlStr = String(parsed?.initialUrl || parsed?.entryUrl || '');
        } catch {}
      }
      let urlObj = null;
      if (urlStr) {
        try { urlObj = new URL(urlStr, 'http://127.0.0.1'); } catch {}
      }
      const hasDvUrl = Boolean(urlObj && urlObj.pathname === '/viewer' && urlObj.searchParams.has('dv_token'));
      const isDvTab = tab.id === ROUTER_TAB_ID || hasDvUrl;
      if (!isDvTab) return false;
      if (!currentRuntime || !currentRuntime.origin || !currentRuntime.token) return true;
      if (!hasDvUrl) return false;
      const origin = `${urlObj.protocol}//${urlObj.host}`;
      const token = (urlObj.searchParams.get('dv_token') || '').trim();
      return origin !== currentRuntime.origin || token !== currentRuntime.token;
    }

    function cleanStaleDocViewerTabsInRedux(currentRuntime = null, targetScope = '') {
      const { browserCtx, reduxStore } = discoverHostBridge();
      if (!reduxStore || typeof reduxStore.dispatch !== 'function') return 0;
      let st = {};
      try {
        st = reduxStore.getState?.() || {};
      } catch {
        return 0;
      }
      const hasV2 = Boolean(st.sidePanelV2);
      const hasV1 = Boolean(st.sidePanel);
      if (!hasV2 && !hasV1) return 0;

      const sliceObj = hasV2 ? st.sidePanelV2 : st.sidePanel;
      const panes = iterSidePanelPanes(sliceObj);
      let cleanedCount = 0;

      for (let i = 0; i < panes.length; i++) {
        const entry = panes[i];
        if (targetScope && entry.scope !== targetScope) continue;
        const pane = entry.pane;
        const tabs = Array.isArray(pane?.tabs) ? pane.tabs : [];
        const staleTabs = tabs.filter((t) => isStaleDocViewerTab(t, currentRuntime));
        if (staleTabs.length === 0) continue;

        const staleIds = new Set(staleTabs.map((t) => t.id));
        const remainingTabs = tabs.filter((t) => t && !staleIds.has(t.id));

        for (let j = 0; j < staleTabs.length; j++) {
          const stTab = staleTabs[j];
          try { browserCtx?.closeTab?.(stTab.id, entry.treeId); } catch {}
          try { browserCtx?.closeBrowserTab?.(stTab.id, entry.treeId); } catch {}
          try {
            reduxStore.dispatch({
              type: hasV2 ? 'sidePanelV2/closeTab' : 'sidePanel/closeTab',
              payload: hasV2
                ? { panelScope: entry.treeId, treeId: entry.treeId, tabId: stTab.id }
                : { treeId: entry.treeId, tabId: stTab.id },
            });
          } catch {}
          try {
            reduxStore.dispatch({
              type: hasV2 ? 'sidePanelV2/removeTab' : 'sidePanel/removeTab',
              payload: hasV2
                ? { panelScope: entry.treeId, treeId: entry.treeId, tabId: stTab.id }
                : { treeId: entry.treeId, tabId: stTab.id },
            });
          } catch {}
          cleanedCount += 1;
        }

        if (remainingTabs.length === 0 || (pane?.activeTabId && staleIds.has(pane.activeTabId))) {
          try {
            reduxStore.dispatch({
              type: 'sidePanel/setSidePanelOpen',
              payload: { treeId: entry.treeId, isOpen: false },
            });
          } catch {}
          if (hasV2) {
            try {
              reduxStore.dispatch({
                type: 'sidePanelV2/setSidePanelOpen',
                payload: { panelScope: entry.treeId, treeId: entry.treeId, isOpen: false },
              });
            } catch {}
          }
        }
      }

      if (cleanedCount > 0) {
        emitDiag({
          event: 'stale_tabs_cleaned',
          count: cleanedCount,
          targetScope: String(targetScope || ''),
        });
      }
      return cleanedCount;
    }

    function discoverWorkspaceRoots() {
      if (cachedWorkspaceRoots.length || !D) return cachedWorkspaceRoots;
      const roots = [];
      const seen = new Set();
      const pushRoot = (raw) => {
        if (typeof raw !== 'string' || !raw.trim()) return;
        const decoded = parseFileUriToPath(raw).filePath.trim();
        if (!decoded) return;
        const key = decoded.toLowerCase();
        if (seen.has(key)) return;
        seen.add(key);
        roots.push(decoded);
      };
      try {
        const composer = D.querySelector?.('[data-testid="agent-input-box"]');
        if (composer) {
          const fk = Object.keys(composer).find((k) => k.startsWith('__reactFiber'));
          for (let i = 0, cur = fk ? composer[fk] : null; i < 6 && cur; i++, cur = cur.return) {
            const wsScripts = cur.memoizedProps?.agentScripts?.workspaceScriptsDir;
            if (typeof wsScripts === 'string' && FILE_SCHEME_URI_RE.test(wsScripts)) {
              const decoded = parseFileUriToPath(wsScripts).filePath;
              const trimmed = decoded.replace(/[\\/]\.(?:agents|gemini)(?:[\\/]agents)?$/i, '');
              if (trimmed && trimmed !== decoded) pushRoot(trimmed);
            }
          }
        }
        const st = discoverHostBridge().reduxStore?.getState?.();
        const wsMap = st?.vcsWorkspaceState?.byWorkspaceUri;
        if (wsMap && typeof wsMap === 'object') {
          for (const uri of Object.keys(wsMap)) {
            pushRoot(uri);
          }
        }
        const selUri = st?.settingsScreen?.selectedWorkspaceUri;
        if (typeof selUri === 'string' && selUri) pushRoot(selUri);
      } catch {}
      if (roots.length > 0) cachedWorkspaceRoots = roots;
      return roots;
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
      if (!cleanPath) {
        return { ok: false, reason: 'invalid', filePath: '', lineStart: effectiveLine };
      }
      if (isBrainArtifactPath(cleanPath)) {
        return { ok: false, reason: 'brain_artifact', filePath: cleanPath, lineStart: effectiveLine };
      }

      if (bridge && typeof bridge.resolvePath === 'function') {
        try {
          const roots = discoverWorkspaceRoots();
          const res = await bridge.resolvePath({
            rawPath: rawRef,
            workspaceHint: roots[0] || '',
            workspaceHints: roots,
          });
          if (res?.blocked) {
            return { ok: false, reason: 'blocked', filePath: res.absPath || cleanPath, lineStart: effectiveLine };
          }
          if (res && (res.ok === false || res.exists === false)) {
            return { ok: false, reason: 'not_found', filePath: res.absPath || cleanPath, lineStart: res.lineStart ?? effectiveLine };
          }
          if (res?.ok && res.absPath) {
            return { ok: true, filePath: res.absPath, lineStart: res.lineStart ?? effectiveLine };
          }
        } catch {}
      }
      return { ok: true, filePath: cleanPath, lineStart: effectiveLine };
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

    function cleanupDockResizeListeners() {
      if (dockResizeCleanup) {
        try { dockResizeCleanup(); } catch {}
        dockResizeCleanup = null;
      }
    }

    function hideRouterToast() {
      if (toastTimer) {
        try { (W?.clearTimeout || clearTimeout)(toastTimer); } catch {}
        toastTimer = null;
      }
      activeToastAnchorEl = null;
      if (activeToastEl) {
        try { activeToastEl.remove?.(); } catch {}
        activeToastEl = null;
      }
    }

    function readValidRect(node, minW = 120, minH = 40) {
      if (!node || typeof node.getBoundingClientRect !== 'function') return null;
      try {
        const r = node.getBoundingClientRect();
        if (!r) return null;
        const left = Number(r.left);
        const top = Number(r.top);
        const width = Number(r.width ?? (Number(r.right) - left));
        const height = Number(r.height ?? (Number(r.bottom) - top));
        const right = Number(r.right ?? (left + width));
        const bottom = Number(r.bottom ?? (top + height));
        if (
          !Number.isFinite(left) ||
          !Number.isFinite(top) ||
          !Number.isFinite(width) ||
          !Number.isFinite(height) ||
          !Number.isFinite(right) ||
          !Number.isFinite(bottom)
        ) {
          return null;
        }
        if (width < minW || height < minH) return null;
        return { left, top, right, bottom, width, height };
      } catch {
        return null;
      }
    }

    function resolveConversationToastBounds(anchorEl) {
      if (!D) return null;
      let container = null;
      let rect = null;
      let isComposer = false;

      const tryCandidate = (node, minW, minH, composerFlag = false) => {
        if (!node || rect) return;
        const r = readValidRect(node, minW, minH);
        if (r) {
          container = node;
          rect = r;
          isComposer = composerFlag;
        }
      };

      if (anchorEl) {
        tryCandidate(findClosest(anchorEl, '[data-testid="conversation-view"]'), 120, 80);
        tryCandidate(findClosest(anchorEl, CONVERSATION_ROOT_SELECTOR), 120, 80);
      }
      tryCandidate(D.querySelector?.('[data-testid="conversation-view"]'), 120, 80);
      tryCandidate(D.querySelector?.(CONVERSATION_ROOT_SELECTOR), 120, 80);
      tryCandidate(D.querySelector?.('[data-testid="agent-input-box"]'), 120, 24, true);

      if (!rect && anchorEl) {
        const mainCand = findClosest(anchorEl, '[data-cascade-id], main, [role="main"]');
        if (
          mainCand &&
          !mainCand.matches?.('[data-testid="aux-pane-split"]') &&
          !findExcludedRegion(mainCand) &&
          !findClosest(mainCand, 'aside')
        ) {
          tryCandidate(mainCand, 120, 80);
        }
      }

      if (!container || !rect) return null;

      const vw = Number(W?.innerWidth || D?.documentElement?.clientWidth || 0);
      const vh = Number(W?.innerHeight || D?.documentElement?.clientHeight || 0);
      let left = rect.left;
      let right = rect.right;
      if (vw > 0) {
        left = Math.max(0, left);
        right = Math.min(vw, right);
        if (dockWidth > 0) {
          right = Math.min(right, vw - dockWidth);
        }
      }

      if (!isComposer) {
        const composer =
          container.querySelector?.('[data-testid="agent-input-box"]') ||
          D.querySelector?.('[data-testid="agent-input-box"]');
        const cRect = readValidRect(composer, 120, 24);
        if (cRect && cRect.left >= left - 4 && cRect.right <= right + 4) {
          const leftGap = Math.max(0, cRect.left - left);
          const rightGap = Math.max(0, right - cRect.right);
          if (rightGap > Math.max(220, leftGap + 180)) {
            right = Math.min(right, cRect.right + Math.max(16, Math.min(leftGap, 80)));
          }
        }
      }

      const width = right - left;
      if (!Number.isFinite(width) || width < 160) return null;

      const padX = width >= 260 ? 16 : 8;
      const maxWidth = Math.max(160, Math.min(420, Math.floor(width - padX * 2)));
      const centerX = Math.round(left + width / 2);
      const rawTop = isComposer ? 52 : Math.max(rect.top, 0) + 12;
      const top = Math.round(vh > 0 ? Math.min(Math.max(rawTop, 48), Math.max(48, vh - 120)) : Math.max(rawTop, 48));
      return { centerX, top, maxWidth, left, right };
    }

    function positionRouterToast(toastEl, anchorEl) {
      if (!toastEl) return;
      const bounds = resolveConversationToastBounds(anchorEl);
      if (bounds && toastEl.style) {
        toastEl.style.left = `${bounds.centerX}px`;
        toastEl.style.right = 'auto';
        toastEl.style.top = `${bounds.top}px`;
        toastEl.style.transform = 'translateX(-50%)';
        toastEl.style.maxWidth = `${bounds.maxWidth}px`;
        toastEl.setAttribute('data-toast-region', 'conversation');
      } else {
        if (toastEl.style) {
          toastEl.style.left = '';
          toastEl.style.right = '';
          toastEl.style.top = '';
          toastEl.style.transform = '';
          toastEl.style.maxWidth = '';
        }
        toastEl.setAttribute('data-toast-region', 'viewport-fallback');
      }
    }

    function showRouterToast(titleText, detailPath, anchorEl = null) {
      lastNotice = detailPath ? `${titleText}：${detailPath}` : String(titleText || '');
      hideRouterToast();
      ensureStyleInjected();
      const portal = getToastPortal();
      if (!portal || !D || typeof D.createElement !== 'function') return;
      activeToastAnchorEl = anchorEl || null;

      const toast = markOwned(D.createElement('div'));
      toast.className = 'ag-doc-viewer-toast';
      toast.setAttribute('data-testid', 'ag-doc-viewer-toast');
      toast.setAttribute('role', 'alert');

      const body = markOwned(D.createElement('div'));
      body.className = 'ag-doc-viewer-toast-body';

      const titleEl = markOwned(D.createElement('div'));
      titleEl.className = 'ag-doc-viewer-toast-title';
      titleEl.textContent = String(titleText || '');
      body.appendChild(titleEl);

      if (detailPath) {
        const pathEl = markOwned(D.createElement('div'));
        pathEl.className = 'ag-doc-viewer-toast-path';
        pathEl.textContent = String(detailPath);
        pathEl.title = String(detailPath);
        body.appendChild(pathEl);
      }

      const closeBtn = markOwned(D.createElement('button'));
      closeBtn.type = 'button';
      closeBtn.className = 'ag-doc-viewer-toast-close';
      closeBtn.textContent = '×';
      closeBtn.setAttribute('aria-label', '关闭提示');
      closeBtn.setAttribute('data-testid', 'ag-doc-viewer-toast-close');
      closeBtn.addEventListener('click', hideRouterToast);

      toast.appendChild(body);
      toast.appendChild(closeBtn);
      portal.appendChild(toast);
      positionRouterToast(toast, activeToastAnchorEl);
      activeToastEl = toast;

      try {
        toastTimer = (W?.setTimeout || setTimeout)(hideRouterToast, 4500);
      } catch {}
    }

    function closeDockedSidebar() {
      cleanupDockResizeListeners();
      if (dockedSidebar) {
        try { dockedSidebar.layer?.remove?.(); } catch {}
        dockedSidebar = null;
      }
      dockWidth = 0;
      const de = D?.documentElement;
      if (de) {
        try { de.removeAttribute?.('data-ag-dv-dock-open'); } catch {}
        removeRootCssVar('--ag-dv-dock-width');
      }
    }

    function openInDockedSidebar(rt, resolved, viewerUrl, title, theme) {
      const portal = getAuxPortal();
      if (!portal || !D || typeof D.createElement !== 'function') return false;
      applyDockedLayout(preferredDockWidth || dockWidth);

      if (!dockedSidebar || !dockedSidebar.layer?.isConnected) {
        const layer = markOwned(D.createElement('div'));
        layer.className = 'ag-doc-viewer-dock';
        layer.setAttribute('data-testid', 'ag-doc-viewer-dock');

        const resizer = markOwned(D.createElement('div'));
        resizer.className = 'ag-doc-viewer-dock-resizer';
        resizer.setAttribute('data-testid', 'ag-doc-viewer-dock-resizer');

        const bar = markOwned(D.createElement('div'));
        bar.className = 'ag-doc-viewer-aux-bar';
        bar.setAttribute('data-testid', 'ag-doc-viewer-dock-bar');

        const titleEl = markOwned(D.createElement('span'));
        titleEl.className = 'ag-doc-viewer-fname';

        const closeBtn = markOwned(D.createElement('button'));
        closeBtn.type = 'button';
        closeBtn.className = 'ag-doc-viewer-btn';
        closeBtn.textContent = '关闭';
        closeBtn.setAttribute('data-testid', 'ag-doc-viewer-dock-close');
        closeBtn.addEventListener('click', closeDockedSidebar);

        const iframe = markOwned(D.createElement('iframe'));
        iframe.className = 'ag-doc-viewer-aux-frame';
        iframe.setAttribute('data-testid', 'ag-doc-viewer-dock-iframe');
        iframe.setAttribute('referrerpolicy', 'no-referrer');
        iframe.setAttribute('sandbox', 'allow-scripts allow-same-origin allow-forms allow-downloads allow-modals');

        resizer.addEventListener('pointerdown', (downEv) => {
          if (downEv && typeof downEv.button === 'number' && downEv.button !== 0) return;
          downEv?.preventDefault?.();
          cleanupDockResizeListeners();
          if (iframe.style) iframe.style.pointerEvents = 'none';

          const onPointerMove = (moveEv) => {
            if (!moveEv || !Number.isFinite(moveEv.clientX)) return;
            const vw = Number(W?.innerWidth) > 0 ? Number(W.innerWidth) : 1280;
            preferredDockWidth = applyDockedLayout(vw - moveEv.clientX);
          };

          const endDrag = () => {
            cleanupDockResizeListeners();
          };

          W?.addEventListener?.('pointermove', onPointerMove);
          W?.addEventListener?.('pointerup', endDrag);
          W?.addEventListener?.('pointercancel', endDrag);
          dockResizeCleanup = () => {
            W?.removeEventListener?.('pointermove', onPointerMove);
            W?.removeEventListener?.('pointerup', endDrag);
            W?.removeEventListener?.('pointercancel', endDrag);
            if (iframe.style) iframe.style.pointerEvents = '';
          };
        });

        bar.appendChild(titleEl);
        bar.appendChild(closeBtn);
        layer.appendChild(resizer);
        layer.appendChild(bar);
        layer.appendChild(iframe);
        portal.appendChild(layer);

        dockedSidebar = {
          layer,
          resizer,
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

      dockedSidebar.runtime = rt;
      dockedSidebar.filePath = resolved.filePath;
      dockedSidebar.titleEl.textContent = title;
      dockedSidebar.titleEl.title = resolved.filePath;
      dockedSidebar.pendingOpen = {
        filePath: resolved.filePath,
        lineStart: resolved.lineStart,
        theme,
      };
      if (!dockedSidebar.iframe.src) {
        dockedSidebar.ready = false;
        dockedSidebar.iframe.src = viewerUrl;
      } else if (dockedSidebar.ready) {
        postOpenToIframe(dockedSidebar.iframe, rt.origin, dockedSidebar.pendingOpen);
      } else if (dockedSidebar.iframe.src !== viewerUrl) {
        dockedSidebar.iframe.src = viewerUrl;
      }
      return true;
    }

    function emitDiag(payload) {
      try {
        const bridge = getBridgeApi();
        if (!bridge || typeof bridge.logDiag !== 'function') return;
        Promise.resolve(bridge.logDiag(payload)).catch(() => {});
      } catch {}
    }

    function summarizeEl(targetEl) {
      if (!targetEl || targetEl.nodeType !== 1) return null;
      const attrs = {};
      const names = [
        'role', 'href', 'title', 'aria-label', 'data-testid',
        'data-uri', 'data-file-uri', 'data-file-path', 'data-path',
        'data-active-file-uri', 'data-omni-path', 'tabindex',
      ];
      for (let i = 0; i < names.length; i++) {
        const v = targetEl.getAttribute?.(names[i]);
        if (v) attrs[names[i]] = String(v).slice(0, 160);
      }
      return {
        tag: String(targetEl.tagName || ''),
        id: String(targetEl.id || ''),
        cls: String(targetEl.className || '').slice(0, 100),
        text: String(targetEl.textContent || '').trim().slice(0, 120),
        attrs,
      };
    }

    function summarizeAncestors(targetEl, limit = 10) {
      const out = [];
      let cur = targetEl && targetEl.nodeType === 1 ? targetEl : stepParent(targetEl);
      for (let i = 0; i < limit && cur && cur.nodeType === 1; i++, cur = stepParent(cur)) {
        out.push({
          tag: String(cur.tagName || ''),
          cls: String(cur.className || '').slice(0, 80),
          testid: String(cur.getAttribute?.('data-testid') || ''),
          role: String(cur.getAttribute?.('role') || ''),
          hasHref: Boolean(cur.hasAttribute?.('href')),
          hasUriAttr: Boolean(
            cur.hasAttribute?.('data-uri') ||
            cur.hasAttribute?.('data-file-uri') ||
            cur.hasAttribute?.('data-file-path') ||
            cur.hasAttribute?.('data-path') ||
            cur.hasAttribute?.('data-active-file-uri'),
          ),
        });
      }
      return out;
    }

    function summarizeFiberKeys(targetEl, maxDepth = 12) {
      const out = [];
      if (!targetEl || typeof targetEl !== 'object') return out;
      try {
        const fk =
          Object.keys(targetEl).find((k) => k.startsWith('__reactFiber')) ||
          Object.keys(targetEl).find((k) => k.startsWith('__reactProps'));
        let cur = fk ? targetEl[fk] : null;
        const clueRe = /uri|path|file|href|url|doc|artifact|link|item|node|title|click|src|target|resource|mention|citation|command/i;
        for (let d = 0; d < maxDepth && cur; d++, cur = cur.return) {
          if (d > 0 && cur.stateNode && cur.stateNode.nodeType === 1) {
            const sn = cur.stateNode;
            if (sn === D?.body || sn.matches?.(CONVERSATION_ROOT_SELECTOR)) break;
          }
          const p = cur.memoizedProps || (d === 0 ? cur : null);
          if (!p || typeof p !== 'object') continue;
          const matchedKeys = [];
          const samples = {};
          for (const k of Object.keys(p)) {
            if (!clueRe.test(k) || /token/i.test(k)) continue;
            matchedKeys.push(k);
            if (Object.keys(samples).length < 6) {
              const v = p[k];
              if (typeof v === 'string') samples[k] = v.slice(0, 160);
              else if (v && typeof v === 'object') samples[k] = '[object]';
            }
          }
          if (matchedKeys.length) {
            const typeName =
              typeof cur.elementType === 'function'
                ? cur.elementType.name || ''
                : typeof cur.type === 'function'
                  ? cur.type.name || ''
                  : typeof cur.type === 'string'
                    ? cur.type
                    : '';
            out.push({ depth: d, type: typeName, keys: matchedKeys.slice(0, 12), samples });
          }
          if (out.length >= 6) break;
        }
      } catch {}
      return out;
    }

    function looksDocRelatedClick(targetEl) {
      let cur = targetEl && targetEl.nodeType === 1 ? targetEl : stepParent(targetEl);
      for (let i = 0; i < 4 && cur && cur.nodeType === 1; i++, cur = stepParent(cur)) {
        if (cur.tagName === 'A') return true;
        if (
          cur.hasAttribute?.('data-uri') ||
          cur.hasAttribute?.('data-active-file-uri') ||
          cur.hasAttribute?.('data-file-uri') ||
          cur.hasAttribute?.('data-file-path') ||
          cur.hasAttribute?.('data-path') ||
          cur.hasAttribute?.('href')
        ) {
          return true;
        }
        if (
          hasDocExtHint(cur.textContent) ||
          hasDocExtHint(cur.getAttribute?.('title')) ||
          hasDocExtHint(cur.getAttribute?.('aria-label'))
        ) {
          return true;
        }
      }
      return false;
    }

    async function openTargetInSidePane(rawRef, opts = {}) {
      lastClickHit = { rawRef, lineStart: opts.lineStart ?? null, at: Date.now() };
      lastOpenError = '';
      let diagHasRedux = false;
      let diagHasBrowserCtx = false;
      let diagHasV2 = false;
      let diagHasV1 = false;
      let diagTabPresent = false;
      let diagBrowserOpened = false;
      let diagLiveDelivered = false;
      let diagHadExisting = false;
      let diagPushClients = -1;
      let diagTreeId = null;
      const emitOpenResult = () => {
        emitDiag({
          event: 'open_result',
          rawRef: String(rawRef || '').slice(0, 260),
          mode: lastOpenMode,
          error: lastOpenError,
          hasRedux: diagHasRedux,
          hasBrowserCtx: diagHasBrowserCtx,
          hasV2: diagHasV2,
          hasV1: diagHasV1,
          tabPresent: diagTabPresent,
          browserOpened: diagBrowserOpened,
          liveDelivered: diagLiveDelivered,
          hadExisting: diagHadExisting,
          pushClients: diagPushClients,
          treeId: diagTreeId,
          hasDock: Boolean(dockedSidebar?.layer?.isConnected),
          dockWidth,
        });
      };

      if (isRemoteWindow(W, D)) {
        lastOpenMode = 'failed';
        lastOpenError = 'remote_window';
        emitOpenResult();
        return false;
      }
      const resolved = await resolveTargetFile(rawRef, opts.lineStart);
      if (!resolved || !resolved.ok) {
        if (resolved?.reason === 'not_found' && isSupportedDocViewerPath(resolved.filePath || rawRef)) {
          const displayPath = resolved.filePath || parseFileUriToPath(rawRef).filePath || String(rawRef || '');
          lastOpenMode = 'failed';
          lastOpenError = 'file_not_found';
          showRouterToast('对应文件已被删除或者移动至其他目录', displayPath, opts.clickedEl);
          emitOpenResult();
          return false;
        }
        lastOpenMode = 'failed';
        lastOpenError = resolved?.reason === 'blocked' ? 'blocked' : 'unresolved_or_unsupported';
        try { console.warn('[doc-viewer-router] Unsupported or unresolved target:', rawRef); } catch {}
        emitOpenResult();
        return false;
      }
      if (!isSupportedDocViewerPath(resolved.filePath)) {
        lastOpenMode = 'failed';
        lastOpenError = 'unresolved_or_unsupported';
        try { console.warn('[doc-viewer-router] Unsupported or unresolved target:', rawRef); } catch {}
        emitOpenResult();
        return false;
      }
      let rt = await getRuntime(false);
      if (!rt) rt = await getRuntime(true);
      if (!rt) {
        lastOpenMode = 'failed';
        lastOpenError = 'runtime_unavailable';
        try { console.warn('[doc-viewer-router] Bridge runtime unavailable for:', rawRef); } catch {}
        emitOpenResult();
        return false;
      }

      const theme = detectHostTheme(D, W);
      const { browserCtx, reduxStore } = discoverHostBridge();
      diagHasRedux = Boolean(reduxStore && typeof reduxStore.dispatch === 'function');
      diagHasBrowserCtx = Boolean(browserCtx && typeof browserCtx.openUrlInBrowserPane === 'function');
      const treeId = resolveHostTreeId(reduxStore, browserCtx, opts.clickedEl);
      diagTreeId = treeId;
      const scope = serializeTreeScope(treeId);
      const viewerUrl = buildViewerUrl(rt, {
        filePath: resolved.filePath,
        lineStart: resolved.lineStart,
        theme,
        scope,
      });
      const baseName = getBaseName(resolved.filePath);
      const title = `Doc Viewer · ${baseName}`;

      if (reduxStore && typeof reduxStore.dispatch === 'function') {
        try {
          const st = reduxStore.getState?.() || {};
          const hasV2 = Boolean(st.sidePanelV2);
          const hasV1 = Boolean(st.sidePanel);
          diagHasV2 = hasV2;
          diagHasV1 = hasV1;
          if (hasV2 || hasV1) {
            const beforeSlice = hasV2 ? st.sidePanelV2 : st.sidePanel;
            const pane = getSidePanelPaneSlice(beforeSlice, treeId);
            const existing = pane?.tabs?.find((t) => isDocViewerSideTab(t));
            const existingTabId = existing?.id || ROUTER_TAB_ID;
            diagHadExisting = Boolean(existing);
            const bridge = getBridgeApi();
            if (existing) {
              openHostSidePanel(reduxStore, hasV2, st, treeId);
              reduxStore.dispatch({
                type: hasV2 ? 'sidePanelV2/setActiveTab' : 'sidePanel/setActiveTab',
                payload: hasV2 ? { panelScope: treeId, treeId, tabId: existingTabId } : { treeId, tabId: existingTabId },
              });
              let pushRes = null;
              if (bridge && typeof bridge.openInViewer === 'function') {
                try {
                  pushRes = await bridge.openInViewer({
                    path: resolved.filePath,
                    ...(resolved.lineStart ? { page: resolved.lineStart } : {}),
                    theme,
                    scope,
                    origin: rt.origin,
                    token: rt.token,
                  });
                } catch {
                  pushRes = null;
                }
              }
              diagPushClients = Number.isFinite(pushRes?.clients) ? pushRes.clients : -1;
              if (pushRes?.delivered) {
                diagTabPresent = true;
                diagLiveDelivered = true;
                hideRouterToast();
                closeDockedSidebar();
                lastOpenMode = 'redux';
                lastOpenError = '';
                if (typeof env.onOpenViewer === 'function') {
                  env.onOpenViewer({ url: viewerUrl, filePath: resolved.filePath, title, tabId: existingTabId, rt });
                }
                emitOpenResult();
                return true;
              }
            }
            let curInp = {};
            if (existing?.content?.customView?.serializedInputs) {
              try { curInp = JSON.parse(existing.content.customView.serializedInputs); } catch {}
            }
            const serializedInputs = JSON.stringify({
              ...curInp,
              tabId: existingTabId,
              initialUrl: viewerUrl,
              entryUrl: viewerUrl,
              pageTitle: title,
            });
            openHostSidePanel(reduxStore, hasV2, st, treeId);
            dispatchBrowserContent(reduxStore, hasV2, treeId, existingTabId, serializedInputs);
            reduxStore.dispatch({
              type: hasV2 ? 'sidePanelV2/setActiveTab' : 'sidePanel/setActiveTab',
              payload: hasV2 ? { panelScope: treeId, treeId, tabId: existingTabId } : { treeId, tabId: existingTabId },
            });
            let browserRes;
            const hasBrowserOpener = typeof browserCtx?.openUrlInBrowserPane === 'function';
            if (hasBrowserOpener) {
              try {
                browserRes = browserCtx.openUrlInBrowserPane(viewerUrl, { preferredTabId: existingTabId, targetTreeId: treeId });
                if (browserRes && typeof browserRes.then === 'function') {
                  browserRes = await browserRes;
                }
              } catch {
                browserRes = false;
              }
            }
            const afterSt = reduxStore.getState?.() || {};
            const afterSlice = hasV2 ? afterSt.sidePanelV2 : afterSt.sidePanel;
            const afterPane = getSidePanelPaneSlice(afterSlice, treeId);
            const tabPresent = Boolean(afterPane?.tabs?.some?.((t) => t.id === existingTabId || isDocViewerSideTab(t)));
            const browserOpened = hasBrowserOpener && browserRes !== false;
            diagTabPresent = tabPresent;
            diagBrowserOpened = browserOpened;

            if (tabPresent || browserOpened) {
              hideRouterToast();
              closeDockedSidebar();
              lastOpenMode = 'redux';
              lastOpenError = '';
              if (typeof env.onOpenViewer === 'function') {
                env.onOpenViewer({ url: viewerUrl, filePath: resolved.filePath, title, tabId: ROUTER_TAB_ID, rt });
              }
              emitOpenResult();
              return true;
            }
          }
        } catch {}
      }

      if (browserCtx && typeof browserCtx.openUrlInBrowserPane === 'function') {
        try {
          let res = browserCtx.openUrlInBrowserPane(viewerUrl, { preferredTabId: ROUTER_TAB_ID, targetTreeId: treeId });
          if (res && typeof res.then === 'function') {
            res = await res;
          }
          if (res !== false) {
            hideRouterToast();
            closeDockedSidebar();
            lastOpenMode = 'browserCtx';
            lastOpenError = '';
            if (typeof env.onOpenViewer === 'function') {
              env.onOpenViewer({ url: viewerUrl, filePath: resolved.filePath, title, tabId: ROUTER_TAB_ID, rt });
            }
            emitOpenResult();
            return true;
          }
        } catch {}
      }

      if (typeof env.onOpenViewer === 'function') {
        hideRouterToast();
        lastOpenMode = 'callback';
        lastOpenError = '';
        env.onOpenViewer({ url: viewerUrl, filePath: resolved.filePath, title, tabId: ROUTER_TAB_ID, rt });
        emitOpenResult();
        return true;
      }

      if (openInDockedSidebar(rt, resolved, viewerUrl, title, theme)) {
        hideRouterToast();
        lastOpenMode = 'dock';
        lastOpenError = '';
        emitOpenResult();
        return true;
      }

      lastOpenMode = 'failed';
      lastOpenError = 'all_tiers_failed';
      try { console.warn('[doc-viewer-router] Failed to open Doc Viewer for:', resolved.filePath); } catch {}
      emitOpenResult();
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

    function isInsideConversation(el) {
      if (!el || !D) return false;
      const activeShell = findClosest(el, '[data-active-file-uri]');
      if (
        activeShell &&
        !findClosest(activeShell, CONVERSATION_ROOT_SELECTOR) &&
        !findClosest(activeShell, CONVERSATION_CONTENT_SELECTOR) &&
        !isLayoutWrapper(activeShell)
      ) {
        return false;
      }
      const asideEl = findClosest(el, 'aside');
      if (asideEl && !findClosest(asideEl, CONVERSATION_ROOT_SELECTOR) && !isLayoutWrapper(asideEl)) {
        return false;
      }

      if (findClosest(el, CONVERSATION_ROOT_SELECTOR) || findClosest(el, CONVERSATION_CONTENT_SELECTOR)) {
        return true;
      }

      if (D.querySelector?.(CONVERSATION_ROOT_SELECTOR)) {
        return false;
      }

      if (findClosest(el, 'main, [role="main"], [data-testid="aux-pane-split"], [data-cascade-id]')) {
        return true;
      }

      const composer = D.querySelector?.('[data-testid="agent-input-box"]');
      if (composer && D.body) {
        const composerAncestors = new Set();
        let ca = stepParent(composer);
        while (ca && ca.nodeType === 1 && ca !== D.body && ca !== D.documentElement) {
          if (
            ca.id !== 'root' &&
            ca.id !== 'app' &&
            !ca.matches?.(REGION_EXCLUDED_SELECTOR) &&
            !ca.querySelector?.('aside, nav, [role="navigation"]')
          ) {
            composerAncestors.add(ca);
          }
          ca = stepParent(ca);
        }
        let cur = stepParent(el);
        while (cur && cur.nodeType === 1 && cur !== D.body && cur !== D.documentElement) {
          if (
            cur.id !== 'root' &&
            cur.id !== 'app' &&
            !cur.matches?.('aside') &&
            !findExcludedRegion(cur) &&
            composerAncestors.has(cur)
          ) {
            return true;
          }
          cur = stepParent(cur);
        }
      }

      return false;
    }

    function inspectClickedDocTarget(ev) {
      const path0 = typeof ev?.composedPath === 'function' ? ev.composedPath()?.[0] : null;
      const rawTarget = path0 || ev?.target || null;
      const el =
        rawTarget && rawTarget.nodeType === 1
          ? rawTarget
          : stepParent(rawTarget);
      if (!el) return { hit: null, reason: 'no_element', matchedRule: '', el: null };
      const hardEl = findExcludedHard(el);
      if (hardEl) return { hit: null, reason: 'hard_excluded', matchedRule: describeMatchedEl(hardEl), el };
      const regionEl = findExcludedRegion(el);
      if (regionEl) return { hit: null, reason: 'region_excluded', matchedRule: describeMatchedEl(regionEl), el };
      const actionEl = findActionButton(el);
      if (actionEl) return { hit: null, reason: 'action_button', matchedRule: describeMatchedEl(actionEl), el };
      if (!isInsideConversation(el)) return { hit: null, reason: 'outside_conversation', matchedRule: '', el };

      const autoSpan = findClosest(el, '.ag-omni-autolink[data-omni-path]');
      if (autoSpan) {
        const p = autoSpan.getAttribute('data-omni-path') || '';
        if (isSupportedDocViewerPath(p)) {
          const ls = parseInt(autoSpan.getAttribute('data-omni-line-start') || '', 10);
          return { hit: { rawRef: p, lineStart: Number.isFinite(ls) ? ls : null }, reason: '', matchedRule: 'omni_autolink', el };
        }
        return { hit: null, reason: 'omni_autolink_unsupported', matchedRule: 'omni_autolink', el };
      }

      const anchor = findClosest(el, 'a[href]');
      if (anchor) {
        if (anchor.hasAttribute('download')) {
          return { hit: null, reason: 'anchor_download', matchedRule: 'anchor_href', el };
        }
        const href = String(anchor.getAttribute('href') || '').trim();
        if (isTrulyExternalHref(href)) {
          return { hit: null, reason: 'anchor_external_href', matchedRule: 'anchor_href', el };
        }
        if (href && !isExternalUri(href) && isSupportedDocViewerPath(href)) {
          return { hit: { rawRef: href, lineStart: parseFileUriToPath(href).lineStart }, reason: '', matchedRule: 'anchor_href', el };
        }
      }

      const pill = findClosest(el, CONVERSATION_DOC_PILL_SELECTOR);
      if (pill) {
        let rawRef = '';
        const pillAttrs = ['data-uri', 'data-active-file-uri', 'data-file-uri', 'data-file-path', 'data-path', 'href'];
        for (let i = 0; i < pillAttrs.length; i++) {
          const v = pill.getAttribute?.(pillAttrs[i]) || '';
          if (v && v !== '#' && !isExternalUri(v) && isSupportedDocViewerPath(v)) {
            rawRef = v;
            break;
          }
        }
        if (!rawRef) {
          const t = pill.getAttribute?.('title') || '';
          if (t && !isExternalUri(t) && (isPathLike(t) || /[\\/]/.test(t) || isSupportedDocViewerPath(t))) {
            rawRef = t;
          }
        }
        if (!rawRef) {
          const nested = pill.querySelector?.('[data-uri], a[href], [data-file-uri], [data-file-path], [data-path], [title]');
          if (nested) {
            const nr = firstAttr(nested, ['data-uri', 'href', 'data-file-uri', 'data-file-path', 'data-path', 'title']);
            if (nr && !isExternalUri(nr) && isSupportedDocViewerPath(nr)) rawRef = nr;
          }
        }
        if (!rawRef) rawRef = readFiberFileHint(pill, 24, D?.body);
        if (!rawRef && el !== pill) rawRef = readFiberFileHint(el, 24, D?.body);
        if (rawRef && !isExternalUri(rawRef) && isSupportedDocViewerPath(rawRef)) {
          return { hit: { rawRef, lineStart: parseFileUriToPath(rawRef).lineStart }, reason: '', matchedRule: 'doc_pill', el };
        }
        return { hit: null, reason: 'pill_no_supported_ref', matchedRule: 'doc_pill', el };
      }

      const thoughtCode = findClosest(el, 'code.ag-prism-thought-code, [data-testid*="code-block-header"], [data-code-file]');
      if (thoughtCode && el.tagName !== 'BUTTON') {
        const rawCode = firstAttr(thoughtCode, ['data-code-file', 'data-file-path']) || (thoughtCode.textContent || '').trim().replace(/^@/, '');
        if (rawCode && !/\s/.test(rawCode) && !isExternalUri(rawCode) && isSupportedDocViewerPath(rawCode)) {
          return { hit: { rawRef: rawCode, lineStart: parseFileUriToPath(rawCode).lineStart }, reason: '', matchedRule: 'thought_code', el };
        }
      }

      const directAttrNames = ['href', 'data-uri', 'data-active-file-uri', 'data-file-uri', 'data-file-path', 'data-path', 'data-href', 'title', 'aria-label'];
      let cur = el;
      for (let depth = 0; depth < 6 && cur && cur.nodeType === 1; depth++, cur = stepParent(cur)) {
        if (
          cur === D.body ||
          cur === D.documentElement ||
          cur.matches?.(CONVERSATION_ROOT_SELECTOR) ||
          cur.matches?.(SCAN_CONTAINER_SELECTOR) ||
          cur.matches?.('[role="listitem"]') ||
          cur.matches?.('[role="row"]') ||
          cur.matches?.('[role="log"]') ||
          cur.hasAttribute?.('data-cascade-id') ||
          cur.querySelector?.('.markdown-body, [data-testid="planner-response-text"], [data-testid="agent-response"], [data-testid="user-message"]')
        ) {
          break;
        }
        const interactiveText = (cur.textContent || '').trim();
        if (interactiveText.length > 400) break;

        const isInlineExtTag =
          (cur.tagName === 'SPAN' || cur.tagName === 'CODE' || cur.tagName === 'STRONG' || cur.tagName === 'EM') &&
          interactiveText.length > 0 &&
          interactiveText.length <= 200 &&
          hasDocExtHint(interactiveText);
        const matchesSelector = Boolean(cur.matches?.(INTERACTIVE_DOC_TARGET_SELECTOR));
        const hasTabIndex = Boolean(cur.hasAttribute?.('tabindex'));
        const hasReactHandler = hasReactClickProp(cur);
        let isPointer = false;
        if (!matchesSelector && !hasTabIndex && !hasReactHandler && !isInlineExtTag) {
          try {
            isPointer = typeof W?.getComputedStyle === 'function' && W.getComputedStyle(cur)?.cursor === 'pointer';
          } catch {}
        }
        if (!matchesSelector && !hasTabIndex && !hasReactHandler && !isPointer && !isInlineExtTag) {
          continue;
        }

        for (let i = 0; i < directAttrNames.length; i++) {
          const val = cur.getAttribute?.(directAttrNames[i]) || '';
          if (val && !isExternalUri(val) && isSupportedDocViewerPath(val)) {
            return { hit: { rawRef: val, lineStart: parseFileUriToPath(val).lineStart }, reason: '', matchedRule: 'interactive_attr', el };
          }
        }
        const nested = cur.querySelector?.('[href], [data-uri], [data-file-uri], [data-file-path], [data-path], [title]');
        if (nested) {
          const nestedRef = firstAttr(nested, ['href', 'data-uri', 'data-file-uri', 'data-file-path', 'data-path', 'title']);
          if (nestedRef && !isExternalUri(nestedRef) && isSupportedDocViewerPath(nestedRef)) {
            return { hit: { rawRef: nestedRef, lineStart: parseFileUriToPath(nestedRef).lineStart }, reason: '', matchedRule: 'interactive_nested_attr', el };
          }
        }
        const fiberRef = readFiberFileHint(cur, 24, D?.body);
        if (fiberRef && !isExternalUri(fiberRef) && isSupportedDocViewerPath(fiberRef)) {
          return { hit: { rawRef: fiberRef, lineStart: parseFileUriToPath(fiberRef).lineStart }, reason: '', matchedRule: 'interactive_fiber', el };
        }
        if (
          interactiveText &&
          interactiveText.length <= 300 &&
          !/\s{2,}/.test(interactiveText) &&
          (/^(?:file:|antigravity:|antigravity-ide:|vscode:|vscode-insiders:|vscode-file:)/i.test(interactiveText) || /[\\/]/.test(interactiveText)) &&
          !isExternalUri(interactiveText) &&
          isSupportedDocViewerPath(interactiveText)
        ) {
          return { hit: { rawRef: interactiveText, lineStart: parseFileUriToPath(interactiveText).lineStart }, reason: '', matchedRule: 'interactive_text_path', el };
        }
      }

      const directRow = findClosest(el, '[data-uri], [data-file-uri], [data-file-path], [data-path]');
      if (
        directRow &&
        !directRow.matches?.(CONVERSATION_ROOT_SELECTOR) &&
        !directRow.matches?.(SCAN_CONTAINER_SELECTOR) &&
        !directRow.hasAttribute?.('data-cascade-id') &&
        !directRow.querySelector?.('.markdown-body, [data-testid="planner-response-text"], [data-testid="agent-response"], [data-testid="user-message"]')
      ) {
        const rowRef = firstAttr(directRow, ['data-uri', 'data-active-file-uri', 'data-file-uri', 'data-file-path', 'data-path']);
        if (rowRef && !isExternalUri(rowRef) && isSupportedDocViewerPath(rowRef)) {
          return { hit: { rawRef: rowRef, lineStart: parseFileUriToPath(rowRef).lineStart }, reason: '', matchedRule: 'direct_row_attr', el };
        }
      }

      if (
        findClosest(el, SCAN_CONTAINER_SELECTOR) ||
        findClosest(el, '[data-testid="conversation-view"], main, [role="main"], [data-testid="aux-pane-split"], [data-cascade-id]')
      ) {
        const sel = String(W?.getSelection?.()?.toString?.() || '').trim();
        if (!sel) {
          const pt = resolveCaretPoint(ev.clientX, ev.clientY);
          if (pt && pt.node?.nodeType === 3) {
            const spans = tokenizeBareFileTokens(pt.node.nodeValue || '');
            for (let i = 0; i < spans.length; i++) {
              const sp = spans[i];
              if (pt.offset >= sp.start && pt.offset <= sp.end) {
                return { hit: { rawRef: sp.raw, lineStart: sp.lineStart }, reason: '', matchedRule: 'caret_bare_token', el };
              }
            }
          }
        }
      }

      return { hit: null, reason: 'no_target_extracted', matchedRule: '', el };
    }

    function onWinClickCapture(ev) {
      if (destroyed || ev.button !== 0 || ev.defaultPrevented || ev.altKey || ev.shiftKey) return;
      if (isRemoteWindow(W, D)) return;
      if (!getBridgeApi()) return;

      const res = inspectClickedDocTarget(ev);
      if (!res.hit) {
        if (res.el && looksDocRelatedClick(res.el)) {
          emitDiag({
            event: 'click_miss',
            reason: res.reason,
            matchedRule: res.matchedRule,
            target: summarizeEl(res.el),
            ancestors: summarizeAncestors(res.el, 20),
            fiberKeys: summarizeFiberKeys(res.el, 12),
            roots: {
              hasConvView: Boolean(D?.querySelector?.('[data-testid="conversation-view"]')),
              hasAuxSplit: Boolean(D?.querySelector?.('[data-testid="aux-pane-split"]')),
              hasAgentInput: Boolean(D?.querySelector?.('[data-testid="agent-input-box"]')),
            },
          });
        }
        return;
      }

      emitDiag({
        event: 'click_hit',
        matchedRule: res.matchedRule,
        rawRef: String(res.hit.rawRef || '').slice(0, 260),
        lineStart: res.hit.lineStart ?? null,
        target: summarizeEl(res.el),
      });

      ev.preventDefault();
      ev.stopPropagation();
      if (typeof ev.stopImmediatePropagation === 'function') {
        ev.stopImmediatePropagation();
      }
      void openTargetInSidePane(res.hit.rawRef, { lineStart: res.hit.lineStart, clickedEl: res.el });
    }

    function onWindowMessage(ev) {
      if (destroyed || !ev || !ev.data || typeof ev.data !== 'object') return;
      if (ev.data.type !== 'ag-doc-viewer-ready') return;
      if (dockedSidebar?.iframe && ev.source === dockedSidebar.iframe.contentWindow) {
        dockedSidebar.ready = true;
        const theme = detectHostTheme(D, W);
        const origin = dockedSidebar.runtime?.origin || runtimeCache?.origin;
        if (origin) {
          try {
            dockedSidebar.iframe.contentWindow.postMessage({ type: 'ag-doc-viewer-theme', theme }, origin);
          } catch {}
          if (dockedSidebar.pendingOpen && dockedSidebar.pendingOpen.filePath) {
            postOpenToIframe(dockedSidebar.iframe, origin, dockedSidebar.pendingOpen);
          }
        }
      }
    }

    function broadcastThemeToDock() {
      if (!dockedSidebar?.iframe?.contentWindow) return;
      const theme = detectHostTheme(D, W);
      const dockOrigin = dockedSidebar.runtime?.origin || runtimeCache?.origin;
      if (dockOrigin) {
        try {
          dockedSidebar.iframe.contentWindow.postMessage({ type: 'ag-doc-viewer-theme', theme }, dockOrigin);
        } catch {}
      }
    }

    function onWindowResize() {
      if (destroyed) return;
      if (dockedSidebar && dockedSidebar.layer?.isConnected) {
        applyDockedLayout(preferredDockWidth || dockWidth);
      }
      if (activeToastEl && activeToastEl.isConnected) {
        positionRouterToast(activeToastEl, activeToastAnchorEl);
      }
    }

    function mount() {
      if (mounted || destroyed || !D || !W) return;
      mounted = true;
      ensureStyleInjected();

      W.addEventListener('click', onWinClickCapture, true);
      W.addEventListener('message', onWindowMessage);
      W.addEventListener('resize', onWindowResize);

      if (typeof W.MutationObserver === 'function' && D.documentElement) {
        themeObserver = new W.MutationObserver(broadcastThemeToDock);
        themeObserver.observe(D.documentElement, {
          attributes: true,
          attributeFilter: ['data-theme', 'data-ag-cs-theme', 'class'],
        });
      }

      const bridge = getBridgeApi();
      if (bridge && typeof bridge.onCleanStaleTab === 'function') {
        try {
          cleanEventUnsub = bridge.onCleanStaleTab((info) => {
            if (destroyed) return;
            cleanStaleDocViewerTabsInRedux(null, typeof info?.scope === 'string' ? info.scope : '');
          });
        } catch {}
      }
      if (bridge && typeof bridge.getStartupPolicy === 'function' && !isRemoteWindow(W, D)) {
        const runStartupPolicyCheck = () => {
          if (destroyed) return;
          Promise.resolve(bridge.getStartupPolicy())
            .then((policy) => {
              if (destroyed || policy?.restartBehavior !== 'clean') return;
              cleanStaleDocViewerTabsInRedux(policy.runtime || null, '');
            })
            .catch(() => {});
        };
        const sched = W?.setTimeout || setTimeout;
        try {
          startupPolicyTimers.push(sched(runStartupPolicyCheck, 500));
          startupPolicyTimers.push(sched(runStartupPolicyCheck, 2000));
        } catch {}
      }

      emitDiag({
        event: 'mount',
        origin: String(W?.location?.origin || ''),
        pathname: String(W?.location?.pathname || ''),
        readyState: String(D?.readyState || ''),
        hasBridge: Boolean(bridge),
        isRemote: isRemoteWindow(W, D),
      });
    }

    function destroy() {
      destroyed = true;
      mounted = false;
      hostBridgeCache = null;
      if (themeObserver) { try { themeObserver.disconnect(); } catch {} themeObserver = null; }
      if (cleanEventUnsub) { try { cleanEventUnsub(); } catch {} cleanEventUnsub = null; }
      while (startupPolicyTimers.length > 0) {
        const t = startupPolicyTimers.pop();
        try { (W?.clearTimeout || clearTimeout)(t); } catch {}
      }

      hideRouterToast();
      lastNotice = '';
      closeDockedSidebar();

      W?.removeEventListener?.('click', onWinClickCapture, true);
      W?.removeEventListener?.('message', onWindowMessage);
      W?.removeEventListener?.('resize', onWindowResize);

      try { D?.getElementById?.(STYLE_EL_ID)?.remove?.(); } catch {}
      try { D?.getElementById?.(AUX_PORTAL_ID)?.remove?.(); } catch {}
      try { D?.getElementById?.(TOAST_PORTAL_ID)?.remove?.(); } catch {}
    }

    return {
      mount,
      destroy,
      openTargetInSidePane,
      closeDockedSidebar,
      cleanStaleDocViewerTabs: cleanStaleDocViewerTabsInRedux,
      getState: () => ({
        mounted,
        destroyed,
        hasDock: Boolean(dockedSidebar && dockedSidebar.layer && dockedSidebar.layer.isConnected),
        dockWidth: dockedSidebar && dockedSidebar.layer && dockedSidebar.layer.isConnected ? dockWidth : 0,
        hasBridge: Boolean(getBridgeApi()),
        lastClickHit,
        lastOpenMode,
        lastOpenError,
        lastNotice,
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
