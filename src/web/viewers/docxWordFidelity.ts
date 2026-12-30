/**
 * Word-fidelity layer for docx-preview.
 *
 * docx-preview (kept untouched in node_modules) ignores many OOXML typography details that
 * Microsoft Word honours. Instead of patching the library we:
 *   1. normalise the .docx package in memory (styles / document / headers / footers) so that the
 *      library's own CSS generator produces Word-equivalent output, and
 *   2. return a small CSS block (theme variables, East-Asian space fonts, letter-spacing rules)
 *      that is injected right after the library rendered.
 *
 * Everything is offline: JSZip + DOMParser/XMLSerializer only.
 */
import JSZip from 'jszip';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';

export interface FloatingTableSpec {
  tblpXSpec?: string;
  tblpX?: number;
  tblpY?: number;
  horzAnchor: string;
  vertAnchor: string;
  leftFromTextDxa: number;
  rightFromTextDxa: number;
  topFromTextDxa: number;
  bottomFromTextDxa: number;
  pgMarTopDxa: number;
  pgMarLeftDxa: number;
  pgMarRightDxa: number;
  isAtSectionStart: boolean;
  pageParity: 'odd' | 'even';
}

export interface TableLayoutFix {
  fixedLayout: boolean;
  floating?: FloatingTableSpec;
}

export interface WordFidelityLayoutMeta {
  className: string;
  tables: TableLayoutFix[];
}

export interface WordFidelityResult {
  /** Preprocessed .docx zip bytes ready for docx-preview renderAsync */
  buffer: ArrayBuffer;
  /** CSS injected after docx-preview rendered (theme vars, EA space @font-face, letter-spacing...) */
  injectedCss: string;
  /** DOM layout metadata applied immediately after docx-preview renders */
  layoutMeta?: WordFidelityLayoutMeta;
}

/* ------------------------------------------------------------------ */
/* Small namespace-agnostic XML helpers                                */
/* ------------------------------------------------------------------ */

function kids(el: Element | null | undefined, name?: string): Element[] {
  const out: Element[] = [];
  if (!el) return out;
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) {
    if (!name || c.localName === name) out.push(c);
  }
  return out;
}

function kid(el: Element | null | undefined, name: string): Element | null {
  if (!el) return null;
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) {
    if (c.localName === name) return c;
  }
  return null;
}

function attr(el: Element | null | undefined, name: string): string | null {
  if (!el) return null;
  for (const a of Array.from(el.attributes)) {
    if (a.localName === name) return a.value;
  }
  return null;
}

function intAttr(el: Element | null | undefined, name: string): number | null {
  const v = attr(el, name);
  if (v == null || v === '') return null;
  const n = parseInt(v, 10);
  return Number.isFinite(n) ? n : null;
}

function isOn(el: Element | null | undefined, defaultVal = false): boolean {
  if (!el) return defaultVal;
  const v = attr(el, 'val');
  if (v == null) return true;
  return !(v === '0' || v === 'false' || v === 'off');
}

function removeAttrs(el: Element, names: string[]): void {
  for (const a of Array.from(el.attributes)) {
    if (names.includes(a.localName)) el.removeAttributeNode(a);
  }
}

function setW(el: Element, name: string, val: string | number): void {
  removeAttrs(el, [name]);
  el.setAttributeNS(W_NS, `w:${name}`, String(val));
}

function ensureW(doc: Document, parent: Element, name: string, prepend = false): Element {
  const existing = kid(parent, name);
  if (existing) return existing;
  const e = doc.createElementNS(W_NS, `w:${name}`);
  if (prepend && parent.firstChild) parent.insertBefore(e, parent.firstChild);
  else parent.appendChild(e);
  return e;
}

function hasAncestor(el: Element, name: string): boolean {
  for (let p = el.parentElement; p; p = p.parentElement) {
    if (p.localName === name && p.namespaceURI === W_NS) return true;
  }
  return false;
}

function ownerParagraph(el: Element): Element | null {
  for (let p = el.parentElement; p; p = p.parentElement) {
    if (p.localName === 'p' && p.namespaceURI === W_NS) return p;
  }
  return null;
}

function halfPoints(el: Element | null | undefined): number | undefined {
  const v = intAttr(el, 'val');
  return v == null ? undefined : v / 2;
}

function escapeClassName(name: string): string {
  return name.replace(/[ .]+/g, '-').replace(/[&]+/g, 'and').toLowerCase();
}

function cssIdent(s: string): string {
  return s.replace(/[^a-zA-Z0-9_\-\u0080-\uFFFF]/g, (m) => `\\${m}`);
}

function parseXml(text: string | null): Document | null {
  if (!text) return null;
  const clean = text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
  const doc = new DOMParser().parseFromString(clean, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length > 0) return null;
  return doc;
}

function dirOf(path: string): string {
  const i = path.lastIndexOf('/');
  return i < 0 ? '' : path.slice(0, i + 1);
}

function resolvePartPath(baseDir: string, target: string): string {
  const raw = target.startsWith('/') ? target.slice(1) : baseDir + target;
  const out: string[] = [];
  for (const seg of raw.split('/')) {
    if (seg === '..') out.pop();
    else if (seg !== '.' && seg !== '') out.push(seg);
  }
  return out.join('/');
}

function relTarget(relsDoc: Document | null, typeSuffix: string, baseDir: string): string | null {
  if (!relsDoc) return null;
  for (const r of kids(relsDoc.documentElement, 'Relationship')) {
    const type = attr(r, 'Type') || '';
    const target = attr(r, 'Target');
    if (target && type.endsWith(typeSuffix) && attr(r, 'TargetMode') !== 'External') {
      return resolvePartPath(baseDir, target);
    }
  }
  return null;
}

/* ------------------------------------------------------------------ */
/* Model types                                                         */
/* ------------------------------------------------------------------ */

interface FontSlots {
  ascii?: string;
  hAnsi?: string;
  eastAsia?: string;
  cs?: string;
  hint?: string;
}

interface ThemeFonts {
  latin?: string;
  ea?: string;
  cs?: string;
}

interface Theme {
  major: ThemeFonts;
  minor: ThemeFonts;
  colors: Record<string, string>;
}

interface BorderSpec {
  val: string;
  sz?: string;
  color?: string;
  themeColor?: string;
  space?: string;
}
type Side = 'top' | 'left' | 'bottom' | 'right' | 'insideH' | 'insideV';
type Borders = Partial<Record<Side, BorderSpec>>;

interface Spacing {
  before?: number;
  after?: number;
  beforeLines?: number;
  afterLines?: number;
  line?: number;
  lineRule?: string;
}

interface StyleProps {
  fonts: FontSlots;
  sizePt?: number;
  spacing: Spacing;
  snap?: boolean;
  letterSpacing?: number;
  borders: Borders;
}

interface RawStyle {
  id: string;
  type: string;
  basedOn?: string;
  isDefault: boolean;
  el: Element;
  own: StyleProps;
}

interface Settings {
  eaScript: string;
  balance: boolean;
  adjustLineHeightInTable: boolean;
  autoHyphenation: boolean;
  compressPunctuation: boolean;
  clrMap: Record<string, string>;
}

interface GridInfo {
  pitchDxa: number;
  pitchPt: number;
  snap: boolean;
}

/* ------------------------------------------------------------------ */
/* CJK font knowledge (offline, cross-platform stacks)                 */
/* ------------------------------------------------------------------ */

interface CjkEntry {
  names: string[];
  stack: string[];
  generic: string;
}

const CJK_ENTRIES: CjkEntry[] = [
  {
    names: ['宋体', 'simsun', '新宋体', 'nsimsun'],
    stack: ['SimSun', '宋体', 'NSimSun', '新宋体', 'Songti SC', 'STSong', 'Noto Serif CJK SC', 'Source Han Serif SC'],
    generic: 'serif',
  },
  {
    names: ['黑体', 'simhei'],
    stack: ['SimHei', '黑体', 'Heiti SC', 'STHeiti', 'Noto Sans CJK SC', 'Source Han Sans SC'],
    generic: 'sans-serif',
  },
  {
    names: ['楷体', '楷体_gb2312', 'kaiti', 'kaiti_gb2312'],
    stack: ['KaiTi', '楷体', 'KaiTi_GB2312', '楷体_GB2312', 'Kaiti SC', 'STKaiti'],
    generic: 'serif',
  },
  {
    names: ['仿宋', '仿宋_gb2312', 'fangsong', 'fangsong_gb2312'],
    stack: ['FangSong', '仿宋', 'FangSong_GB2312', '仿宋_GB2312', 'STFangsong'],
    generic: 'serif',
  },
  {
    names: ['等线', 'dengxian', '等线 light', 'dengxian light'],
    stack: ['DengXian', '等线', 'Microsoft YaHei', '微软雅黑', 'PingFang SC', 'Noto Sans CJK SC'],
    generic: 'sans-serif',
  },
  {
    names: ['微软雅黑', 'microsoft yahei', '微软雅黑 light', 'microsoft yahei ui'],
    stack: ['Microsoft YaHei', '微软雅黑', 'PingFang SC', 'Noto Sans CJK SC'],
    generic: 'sans-serif',
  },
  {
    names: ['华文中宋', 'stzhongsong'],
    stack: ['STZhongsong', '华文中宋', 'SimSun', '宋体', 'Songti SC', 'Noto Serif CJK SC'],
    generic: 'serif',
  },
  {
    names: ['华文宋体', 'stsong'],
    stack: ['STSong', '华文宋体', 'SimSun', '宋体', 'Songti SC', 'Noto Serif CJK SC'],
    generic: 'serif',
  },
  {
    names: ['华文仿宋', 'stfangsong'],
    stack: ['STFangsong', '华文仿宋', 'FangSong', '仿宋'],
    generic: 'serif',
  },
  {
    names: ['华文楷体', 'stkaiti'],
    stack: ['STKaiti', '华文楷体', 'KaiTi', '楷体', 'Kaiti SC'],
    generic: 'serif',
  },
  {
    names: ['华文黑体', 'stheiti'],
    stack: ['STHeiti', '华文黑体', 'SimHei', '黑体', 'Heiti SC', 'Noto Sans CJK SC'],
    generic: 'sans-serif',
  },
  {
    names: ['方正小标宋简体', '方正小标宋_gbk', 'fzxiaobiaosong-b05s'],
    stack: ['FZXiaoBiaoSong-B05S', '方正小标宋简体', 'SimSun', '宋体', 'Songti SC', 'Noto Serif CJK SC'],
    generic: 'serif',
  },
  {
    names: ['隶书', 'lisu'],
    stack: ['LiSu', '隶书', 'STLiti', 'Noto Serif CJK SC'],
    generic: 'serif',
  },
  {
    names: ['幼圆', 'youyuan'],
    stack: ['YouYuan', '幼圆', 'Microsoft YaHei', 'PingFang SC', 'Noto Sans CJK SC'],
    generic: 'sans-serif',
  },
];

const CJK_BY_NAME = new Map<string, CjkEntry>();
for (const e of CJK_ENTRIES) for (const n of e.names) CJK_BY_NAME.set(n.toLowerCase(), e);

const DEFAULT_EA_ENTRY = CJK_BY_NAME.get('宋体')!;

function lookupCjk(name: string): CjkEntry | undefined {
  return CJK_BY_NAME.get(name.replace(/^['"]|['"]$/g, '').trim().toLowerCase());
}

function containsCjk(s: string): boolean {
  return /[\u3000-\u9fff\uf900-\ufaff]/.test(s);
}

function latinGeneric(name: string): string {
  if (/courier|consolas|mono|lucida console|menlo/i.test(name)) return 'monospace';
  if (/times|cambria|georgia|garamond|palatino|book antiqua|century|minion|constantia|didot|serif$/i.test(name)) {
    return 'serif';
  }
  return 'sans-serif';
}

const GENERICS = new Set(['serif', 'sans-serif', 'monospace', 'cursive', 'fantasy', 'system-ui']);

function quoteFamily(name: string): string {
  if (GENERICS.has(name)) return name;
  return `'${name.replace(/\\/g, '\\\\').replace(/'/g, "\\'")}'`;
}

function themeScriptFor(eaLang: string | null): string {
  const l = (eaLang || 'zh-CN').toLowerCase();
  if (l.startsWith('ja')) return 'Jpan';
  if (l.startsWith('ko')) return 'Hang';
  if (l === 'zh-tw' || l === 'zh-hk' || l === 'zh-mo' || l.startsWith('zh-hant')) return 'Hant';
  return 'Hans';
}

/* ------------------------------------------------------------------ */
/* Part parsers                                                        */
/* ------------------------------------------------------------------ */

function normalizeClrKey(v: string): string {
  switch (v) {
    case 'dark1': return 'dk1';
    case 'light1': return 'lt1';
    case 'dark2': return 'dk2';
    case 'light2': return 'lt2';
    case 'hyperlink': return 'hlink';
    case 'followedHyperlink': return 'folHlink';
    default: return v;
  }
}

function parseSettings(doc: Document | null): Settings {
  const s: Settings = {
    eaScript: 'Hans',
    balance: false,
    adjustLineHeightInTable: false,
    autoHyphenation: false,
    compressPunctuation: false,
    clrMap: {
      bg1: 'lt1', t1: 'dk1', bg2: 'lt2', t2: 'dk2',
      accent1: 'accent1', accent2: 'accent2', accent3: 'accent3',
      accent4: 'accent4', accent5: 'accent5', accent6: 'accent6',
      hyperlink: 'hlink', followedHyperlink: 'folHlink',
    },
  };
  const root = doc?.documentElement;
  if (!root) return s;
  s.eaScript = themeScriptFor(attr(kid(root, 'themeFontLang'), 'eastAsia'));
  const compat = kid(root, 'compat');
  s.balance = isOn(kid(compat, 'balanceSingleByteDoubleByteWidth'), false);
  s.adjustLineHeightInTable = isOn(kid(compat, 'adjustLineHeightInTable'), false);
  s.autoHyphenation = isOn(kid(root, 'autoHyphenation'), false);
  const csc = attr(kid(root, 'characterSpacingControl'), 'val');
  s.compressPunctuation = csc === 'compressPunctuation' || csc === 'compressPunctuationAndJapaneseKana';
  const map = kid(root, 'clrSchemeMapping');
  if (map) {
    for (const a of Array.from(map.attributes)) {
      if (a.localName in s.clrMap) s.clrMap[a.localName] = normalizeClrKey(a.value);
    }
  }
  return s;
}

function parseTheme(doc: Document | null, eaScript: string): Theme {
  const theme: Theme = { major: {}, minor: {}, colors: {} };
  const root = doc?.documentElement;
  if (!root) return theme;
  const elements = kid(root, 'themeElements');
  const fontScheme = kid(elements, 'fontScheme');
  const readFont = (el: Element | null): ThemeFonts => {
    const out: ThemeFonts = {};
    if (!el) return out;
    out.latin = attr(kid(el, 'latin'), 'typeface') || undefined;
    let ea = attr(kid(el, 'ea'), 'typeface') || undefined;
    if (!ea) {
      const scripts = [eaScript, 'Hans', 'Hant', 'Jpan', 'Hang'];
      const fonts = kids(el, 'font');
      for (const sc of scripts) {
        const f = fonts.find((x) => attr(x, 'script') === sc);
        const tf = attr(f, 'typeface');
        if (tf) {
          ea = tf;
          break;
        }
      }
    }
    out.ea = ea;
    out.cs = attr(kid(el, 'cs'), 'typeface') || undefined;
    return out;
  };
  theme.major = readFont(kid(fontScheme, 'majorFont'));
  theme.minor = readFont(kid(fontScheme, 'minorFont'));
  const clrScheme = kid(elements, 'clrScheme');
  for (const c of kids(clrScheme)) {
    const srgb = kid(c, 'srgbClr');
    const sys = kid(c, 'sysClr');
    const v = attr(srgb, 'val') || attr(sys, 'lastClr');
    if (v) theme.colors[c.localName] = v;
  }
  return theme;
}

function parseFontAlt(doc: Document | null): Map<string, string> {
  const m = new Map<string, string>();
  for (const f of kids(doc?.documentElement, 'font')) {
    const name = attr(f, 'name');
    const alt = attr(kid(f, 'altName'), 'val');
    if (name && alt) m.set(name, alt);
  }
  return m;
}

function parseGrid(sectPr: Element | null): GridInfo {
  const g = kid(sectPr, 'docGrid');
  const pitchDxa = intAttr(g, 'linePitch') ?? 0;
  const type = attr(g, 'type');
  return {
    pitchDxa,
    pitchPt: pitchDxa / 20,
    snap: pitchDxa > 0 && (type === 'lines' || type === 'linesAndChars'),
  };
}

/* ------------------------------------------------------------------ */
/* Main entry                                                          */
/* ------------------------------------------------------------------ */

export async function preprocessDocxForWordFidelity(
  rawBytes: Uint8Array,
  className = 'docx',
): Promise<WordFidelityResult> {
  try {
    return await runPreprocess(rawBytes, className);
  } catch (err) {
    console.warn('[docxWordFidelity] preprocessing failed, rendering original document', err);
    return {
      buffer: rawBytes.buffer.slice(rawBytes.byteOffset, rawBytes.byteOffset + rawBytes.byteLength) as ArrayBuffer,
      injectedCss: '',
    };
  }
}

interface SectionPageMetrics {
  topDxa: number;
  leftDxa: number;
  rightDxa: number;
}

function parsePageMargins(sectPr: Element | null): SectionPageMetrics {
  const pgMar = kid(sectPr, 'pgMar');
  return {
    topDxa: intAttr(pgMar, 'top') ?? 1440,
    leftDxa: intAttr(pgMar, 'left') ?? 1440,
    rightDxa: intAttr(pgMar, 'right') ?? 1440,
  };
}

function fixDefaultStyleSelectors(cssText: string, className: string): string {
  // docx-preview renders default-style sub-rules as `.docx p, p.docx_a span` instead of
  // `.docx p span, p.docx_a span`, leaking span font-size/min-height onto `.docx p` (which
  // collapses empty paragraphs below their exact line-height) and table td padding onto `<table>`.
  const escaped = className.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp(
    `((?:^|})\\s*)\\.${escaped}\\s+([a-zA-Z0-9_-]+),\\s*(\\2\\.[^\\s,{]+\\s+([^,{]+))(?=\\s*\\{)`,
    'g',
  );
  return cssText.replace(re, (_m, lead: string, target: string, fullSub: string, desc: string) => {
    return `${lead}.${className} ${target} ${desc.trim()}, ${fullSub}`;
  });
}

export function applyWordFidelityStyles(
  host: HTMLElement,
  injectedCss: string,
  layoutMeta?: WordFidelityLayoutMeta,
): void {
  const className = layoutMeta?.className || 'docx';
  host.querySelectorAll('style:not([data-docx-word-fidelity])').forEach((styleEl) => {
    const raw = styleEl.textContent || '';
    const fixed = fixDefaultStyleSelectors(raw, className);
    if (fixed !== raw) styleEl.textContent = fixed;
  });

  host.querySelectorAll('style[data-docx-word-fidelity]').forEach((n) => n.remove());
  if (injectedCss) {
    const style = document.createElement('style');
    style.setAttribute('data-docx-word-fidelity', '1');
    style.textContent = injectedCss;
    host.appendChild(style);
  }
  calibrateRenderedLayout(host, layoutMeta);
}

/**
 * Calibrates DOM layout details that cannot be represented in OOXML-to-CSS preprocessing:
 * - Applies OOXML tblpPr floating-table alignment/offsets and tblLayout="fixed" (docx-preview
 *   hardcodes `float: left` and reads `w:val` instead of `w:type` for `tblLayout`).
 * - Clears inherited exact `min-height` on paragraphs whose inline `line-height` is a unitless
 *   `auto` multiplier so compact cells/TOC lines are not inflated by Normal style's exact height.
 * - Syncs paragraph fontSize with its largest text run when exact pt line-height is set so
 *   the smaller paragraph strut does not shift baselines or inflate line boxes.
 * - Restores horizontal text space lost when CSS border-collapse subtracts half-border widths
 *   from table cell padding.
 */
function calibrateRenderedLayout(host: HTMLElement, layoutMeta?: WordFidelityLayoutMeta): void {
  if (layoutMeta?.tables.length) {
    const topTables = Array.from(host.querySelectorAll<HTMLTableElement>('section > article table')).filter(
      (t) => !t.parentElement?.closest('table'),
    );
    const count = Math.min(topTables.length, layoutMeta.tables.length);
    for (let i = 0; i < count; i++) {
      const table = topTables[i];
      const fix = layoutMeta.tables[i];
      if (fix.fixedLayout) {
        table.style.tableLayout = 'fixed';
      }
      const fl = fix.floating;
      if (!fl) continue;

      let spec = fl.tblpXSpec;
      if (spec === 'outside') spec = fl.pageParity === 'odd' ? 'right' : 'left';
      else if (spec === 'inside') spec = fl.pageParity === 'odd' ? 'left' : 'right';

      if (spec === 'right') {
        table.style.cssFloat = 'right';
        table.style.marginLeft = `${(fl.leftFromTextDxa / 20).toFixed(2)}pt`;
        table.style.marginRight = fl.horzAnchor === 'page' ? `${(-fl.pgMarRightDxa / 20).toFixed(2)}pt` : '0pt';
      } else if (spec === 'center') {
        table.style.cssFloat = 'none';
        table.style.marginLeft = 'auto';
        table.style.marginRight = 'auto';
      } else if (spec === 'left') {
        table.style.cssFloat = 'left';
        table.style.marginRight = `${(fl.rightFromTextDxa / 20).toFixed(2)}pt`;
        table.style.marginLeft = fl.horzAnchor === 'page' ? `${(-fl.pgMarLeftDxa / 20).toFixed(2)}pt` : '0pt';
      } else if (fl.tblpX != null) {
        table.style.cssFloat = 'left';
        const offsetDxa = fl.horzAnchor === 'page' ? fl.tblpX - fl.pgMarLeftDxa : fl.tblpX;
        table.style.marginLeft = `${(offsetDxa / 20).toFixed(2)}pt`;
        table.style.marginRight = `${(fl.rightFromTextDxa / 20).toFixed(2)}pt`;
      }

      if (fl.tblpY != null && fl.isAtSectionStart) {
        const yOffsetDxa = fl.vertAnchor === 'page' ? fl.tblpY - fl.pgMarTopDxa : fl.tblpY;
        if (yOffsetDxa >= 0) {
          table.style.marginTop = `${(yOffsetDxa / 20).toFixed(2)}pt`;
        }
      }
    }
  }

  const paraUpdates: Array<{ p: HTMLElement; max?: number; clearMinHeight?: boolean }> = [];
  host.querySelectorAll<HTMLElement>('p').forEach((p) => {
    const lh = p.style.lineHeight;
    if (lh && !lh.endsWith('pt') && !p.style.minHeight) {
      paraUpdates.push({ p, clearMinHeight: true });
      return;
    }
    if (!lh.endsWith('pt')) return;
    let max = 0;
    p.querySelectorAll<HTMLElement>('span').forEach((s) => {
      let hasText = false;
      for (const n of Array.from(s.childNodes)) {
        if (n.nodeType === Node.TEXT_NODE && (n.textContent || '').length > 0) {
          hasText = true;
          break;
        }
      }
      if (!hasText) return;
      const fs = parseFloat(getComputedStyle(s).fontSize);
      if (fs > max) max = fs;
    });
    if (max > 0) paraUpdates.push({ p, max });
  });
  for (const { p, max, clearMinHeight } of paraUpdates) {
    if (clearMinHeight) p.style.minHeight = '0';
    if (max !== undefined) p.style.fontSize = `${max}px`;
  }

  const cellUpdates: Array<{ td: HTMLElement; paddingLeft?: string; paddingRight?: string }> = [];
  host.querySelectorAll<HTMLElement>('td, th').forEach((td) => {
    const cs = getComputedStyle(td);
    const bl = parseFloat(cs.borderLeftWidth) || 0;
    const br = parseFloat(cs.borderRightWidth) || 0;
    if (bl > 0 || br > 0) {
      cellUpdates.push({
        td,
        ...(bl > 0 ? { paddingLeft: `${Math.max(0, (parseFloat(cs.paddingLeft) || 0) - Math.min(bl, 1.5))}px` } : {}),
        ...(br > 0 ? { paddingRight: `${Math.max(0, (parseFloat(cs.paddingRight) || 0) - Math.min(br, 1.5))}px` } : {}),
      });
    }
  });
  for (const u of cellUpdates) {
    if (u.paddingLeft !== undefined) u.td.style.paddingLeft = u.paddingLeft;
    if (u.paddingRight !== undefined) u.td.style.paddingRight = u.paddingRight;
  }
}

/**
 * Forces the browser to load the local() East-Asian space fonts and waits (bounded) until they are
 * usable, so pagination measures real glyph metrics.
 */
export async function waitForWordFidelityFonts(injectedCss: string, timeoutMs = 250): Promise<void> {
  const fonts = document.fonts;
  if (!fonts || !injectedCss) return;
  const ids = Array.from(new Set(Array.from(injectedCss.matchAll(/font-family: '(__docx-ea-sp-\d+)'/g)).map((m) => m[1])));
  const loads = ids.map((id) => fonts.load(`16px '${id}'`, ' ').catch(() => []));
  await Promise.race([
    Promise.all([...loads, fonts.ready]).then(() => undefined),
    new Promise<void>((resolve) => window.setTimeout(resolve, timeoutMs)),
  ]);
}

async function runPreprocess(rawBytes: Uint8Array, className: string): Promise<WordFidelityResult> {
  const zip = await JSZip.loadAsync(rawBytes);
  const readText = async (p: string | null): Promise<string | null> => {
    if (!p) return null;
    const f = zip.file(p);
    return f ? f.async('string') : null;
  };

  /* ---- locate parts ---- */
  const rootRels = parseXml(await readText('_rels/.rels'));
  const docPath = relTarget(rootRels, '/officeDocument', '') || 'word/document.xml';
  const docDir = dirOf(docPath);
  const docRelsPath = `${docDir}_rels/${docPath.slice(docDir.length)}.rels`;
  const docRels = parseXml(await readText(docRelsPath));

  const stylesPath = relTarget(docRels, '/styles', docDir) || `${docDir}styles.xml`;
  const settingsPath = relTarget(docRels, '/settings', docDir) || `${docDir}settings.xml`;
  const themePath = relTarget(docRels, '/theme', docDir) || `${docDir}theme/theme1.xml`;
  const fontTablePath = relTarget(docRels, '/fontTable', docDir) || `${docDir}fontTable.xml`;

  const documentDoc = parseXml(await readText(docPath));
  if (!documentDoc) throw new Error('document.xml missing or invalid');
  const stylesDoc = parseXml(await readText(stylesPath));
  const settings = parseSettings(parseXml(await readText(settingsPath)));
  const theme = parseTheme(parseXml(await readText(themePath)), settings.eaScript);
  const fontAlt = parseFontAlt(parseXml(await readText(fontTablePath)));

  const partDocs = new Map<string, Document>();
  partDocs.set(docPath, documentDoc);
  for (const name of Object.keys(zip.files)) {
    if (name === docPath) continue;
    if (
      new RegExp(`^${docDir.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(header|footer)\\d*\\.xml$`).test(name) ||
      name === `${docDir}footnotes.xml` ||
      name === `${docDir}endnotes.xml`
    ) {
      const d = parseXml(await readText(name));
      if (d) partDocs.set(name, d);
    }
  }

  /* ---- section grids & page margins ---- */
  const sectPrEls = Array.from(documentDoc.getElementsByTagNameNS(W_NS, 'sectPr'));
  const grids = sectPrEls.map((s) => parseGrid(s));
  if (grids.length === 0) grids.push({ pitchDxa: 0, pitchPt: 0, snap: false });
  const sectionMargins = sectPrEls.map((s) => parsePageMargins(s));
  if (sectionMargins.length === 0) sectionMargins.push({ topDxa: 1440, leftDxa: 1440, rightDxa: 1440 });

  /* ---- theme font resolution ---- */
  const themeFont = (slot: string | null): string | undefined => {
    switch (slot) {
      case 'majorHAnsi':
      case 'majorAscii':
        return theme.major.latin;
      case 'minorHAnsi':
      case 'minorAscii':
        return theme.minor.latin;
      case 'majorEastAsia':
        return theme.major.ea;
      case 'minorEastAsia':
        return theme.minor.ea;
      case 'majorBidi':
        return theme.major.cs;
      case 'minorBidi':
        return theme.minor.cs;
      default:
        return undefined;
    }
  };

  const readFonts = (rFonts: Element | null): FontSlots => {
    const out: FontSlots = {};
    if (!rFonts) return out;
    out.ascii = themeFont(attr(rFonts, 'asciiTheme')) ?? attr(rFonts, 'ascii') ?? undefined;
    out.hAnsi = themeFont(attr(rFonts, 'hAnsiTheme')) ?? attr(rFonts, 'hAnsi') ?? undefined;
    out.eastAsia = themeFont(attr(rFonts, 'eastAsiaTheme')) ?? attr(rFonts, 'eastAsia') ?? undefined;
    out.cs = themeFont(attr(rFonts, 'cstheme')) ?? attr(rFonts, 'cs') ?? undefined;
    out.hint = attr(rFonts, 'hint') ?? undefined;
    return out;
  };

  const mergeFonts = (base: FontSlots, over: FontSlots): FontSlots => ({
    ascii: over.ascii ?? base.ascii,
    hAnsi: over.hAnsi ?? base.hAnsi,
    eastAsia: over.eastAsia ?? base.eastAsia,
    cs: over.cs ?? base.cs,
    hint: over.hint ?? base.hint,
  });

  /* ---- font stack registry ---- */
  const eaSpaceFaces = new Map<string, number>();
  const eaSpaceCss: string[] = [];
  const stackVars = new Map<string, string>();
  const stackDecls: string[] = [];

  const registerEaSpace = (locals: string[], range: string): number => {
    const key = `${locals.join('|')}#${range}`;
    const existing = eaSpaceFaces.get(key);
    if (existing != null) return existing;
    const id = eaSpaceFaces.size;
    eaSpaceFaces.set(key, id);
    const src = locals.map((n) => `local(${quoteFamily(n)})`).join(', ');
    for (const style of ['normal', 'italic']) {
      eaSpaceCss.push(
        `@font-face { font-family: '__docx-ea-sp-${id}'; src: ${src}; unicode-range: ${range}; font-weight: 100 900; font-style: ${style}; }`,
      );
    }
    return id;
  };

  const expandName = (name: string): { names: string[]; generic?: string } => {
    const e = lookupCjk(name);
    if (e) return { names: e.stack, generic: e.generic };
    return { names: [name], generic: containsCjk(name) ? DEFAULT_EA_ENTRY.generic : undefined };
  };

  const registerFontStack = (slots: FontSlots): string => {
    const hintEa = slots.hint === 'eastAsia';
    const eaSpace = Boolean(slots.eastAsia) && (hintEa || settings.balance);
    const eaExp = slots.eastAsia
      ? lookupCjk(slots.eastAsia)
        ? expandName(slots.eastAsia)
        : { names: [slots.eastAsia, ...DEFAULT_EA_ENTRY.stack], generic: DEFAULT_EA_ENTRY.generic }
      : null;

    const names: string[] = [];
    const push = (n: string | undefined) => {
      if (n && !names.includes(n)) names.push(n);
    };

    if (eaSpace && eaExp) {
      const locals = eaExp.names.filter((n) => !GENERICS.has(n));
      const range = hintEa ? 'U+0020, U+00B7, U+2018-201F, U+2026' : 'U+0020';
      push(`__docx-ea-sp-${registerEaSpace(locals, range)}`);
    }

    let generic: string | undefined;
    const latinOrdered: string[] = [];
    for (const n of [slots.ascii, slots.hAnsi]) {
      if (!n || latinOrdered.includes(n)) continue;
      latinOrdered.push(n);
      const alt = fontAlt.get(n);
      if (alt && !latinOrdered.includes(alt)) latinOrdered.push(alt);
    }

    const pushLatin = () => {
      for (const n of latinOrdered) {
        const exp = expandName(n);
        exp.names.forEach(push);
        if (!generic) generic = exp.generic ?? latinGeneric(n);
      }
    };
    const pushEa = () => {
      if (!eaExp) return;
      eaExp.names.forEach(push);
      if (!generic) generic = eaExp.generic;
    };

    if (latinOrdered.length === 0) {
      pushEa();
    } else {
      pushLatin();
      pushEa();
    }
    if (!generic) generic = 'serif';

    const stack = [...names.map(quoteFamily), generic].join(', ');
    const existing = stackVars.get(stack);
    if (existing) return existing;
    const v = `--docx-ff-${stackVars.size}`;
    stackVars.set(stack, `var(${v})`);
    stackDecls.push(`${v}: ${stack};`);
    return `var(${v})`;
  };

  const rewriteRFonts = (rFonts: Element, slots: FontSlots): void => {
    if (!slots.ascii && !slots.hAnsi && !slots.eastAsia) return;
    removeAttrs(rFonts, ['ascii', 'hAnsi', 'eastAsia', 'cs', 'hint', 'asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme']);
    setW(rFonts, 'ascii', registerFontStack(slots));
  };

  /* ---- styles ---- */
  const emptyProps = (): StyleProps => ({ fonts: {}, spacing: {}, borders: {} });

  const readBorders = (tblBorders: Element | null): Borders => {
    const out: Borders = {};
    for (const c of kids(tblBorders)) {
      let side: Side | null = null;
      switch (c.localName) {
        case 'top': side = 'top'; break;
        case 'left': case 'start': side = 'left'; break;
        case 'bottom': side = 'bottom'; break;
        case 'right': case 'end': side = 'right'; break;
        case 'insideH': side = 'insideH'; break;
        case 'insideV': side = 'insideV'; break;
      }
      if (side) {
        out[side] = {
          val: attr(c, 'val') ?? 'single',
          sz: attr(c, 'sz') ?? undefined,
          color: attr(c, 'color') ?? undefined,
          themeColor: attr(c, 'themeColor') ?? undefined,
          space: attr(c, 'space') ?? undefined,
        };
      }
    }
    return out;
  };

  const readOwnProps = (rPr: Element | null, pPr: Element | null, tblPr: Element | null): StyleProps => {
    const p = emptyProps();
    if (rPr) {
      p.fonts = readFonts(kid(rPr, 'rFonts'));
      p.sizePt = halfPoints(kid(rPr, 'sz'));
      const ls = intAttr(kid(rPr, 'spacing'), 'val');
      if (ls != null) p.letterSpacing = ls;
    }
    if (pPr) {
      const sp = kid(pPr, 'spacing');
      if (sp) {
        p.spacing = {
          before: intAttr(sp, 'before') ?? undefined,
          after: intAttr(sp, 'after') ?? undefined,
          beforeLines: intAttr(sp, 'beforeLines') ?? undefined,
          afterLines: intAttr(sp, 'afterLines') ?? undefined,
          line: intAttr(sp, 'line') ?? undefined,
          lineRule: attr(sp, 'lineRule') ?? undefined,
        };
      }
      const snap = kid(pPr, 'snapToGrid');
      if (snap) p.snap = isOn(snap, true);
    }
    if (tblPr) p.borders = readBorders(kid(tblPr, 'tblBorders'));
    return p;
  };

  const mergeProps = (base: StyleProps, own: StyleProps): StyleProps => ({
    fonts: mergeFonts(base.fonts, own.fonts),
    sizePt: own.sizePt ?? base.sizePt,
    spacing: {
      before: own.spacing.before ?? base.spacing.before,
      after: own.spacing.after ?? base.spacing.after,
      beforeLines: own.spacing.beforeLines ?? base.spacing.beforeLines,
      afterLines: own.spacing.afterLines ?? base.spacing.afterLines,
      line: own.spacing.line ?? base.spacing.line,
      lineRule: own.spacing.lineRule ?? base.spacing.lineRule,
    },
    snap: own.snap ?? base.snap,
    letterSpacing: own.letterSpacing ?? base.letterSpacing,
    borders: { ...base.borders, ...own.borders },
  });

  const rawStyles = new Map<string, RawStyle>();
  let docDefaultsProps = emptyProps();
  let docDefaultsEl: Element | null = null;
  let defaultParaId: string | null = null;
  let defaultTableId: string | null = null;

  if (stylesDoc) {
    const root = stylesDoc.documentElement;
    docDefaultsEl = kid(root, 'docDefaults');
    if (docDefaultsEl) {
      docDefaultsProps = readOwnProps(
        kid(kid(docDefaultsEl, 'rPrDefault'), 'rPr'),
        kid(kid(docDefaultsEl, 'pPrDefault'), 'pPr'),
        null,
      );
    }
    for (const s of kids(root, 'style')) {
      const id = attr(s, 'styleId');
      if (!id) continue;
      const type = attr(s, 'type') || 'paragraph';
      const defAttr = attr(s, 'default');
      const isDefault = defAttr === '1' || defAttr === 'true' || defAttr === 'on';
      rawStyles.set(id, {
        id,
        type,
        basedOn: attr(kid(s, 'basedOn'), 'val') ?? undefined,
        isDefault,
        el: s,
        own: readOwnProps(kid(s, 'rPr'), kid(s, 'pPr'), kid(s, 'tblPr')),
      });
      if (isDefault && type === 'paragraph') defaultParaId = id;
      if (isDefault && type === 'table') defaultTableId = id;
    }
  }

  const resolvedStyles = new Map<string, StyleProps>();
  const resolveStyle = (id: string, visiting = new Set<string>()): StyleProps => {
    const cached = resolvedStyles.get(id);
    if (cached) return cached;
    const raw = rawStyles.get(id);
    if (!raw || visiting.has(id)) return emptyProps();
    visiting.add(id);
    let base: StyleProps;
    if (raw.basedOn && rawStyles.has(raw.basedOn)) base = resolveStyle(raw.basedOn, visiting);
    else base = raw.type === 'paragraph' ? docDefaultsProps : emptyProps();
    const out = mergeProps(base, raw.own);
    visiting.delete(id);
    resolvedStyles.set(id, out);
    return out;
  };

  const paraStyleProps = (id: string | null | undefined): StyleProps => {
    if (id && rawStyles.has(id)) return resolveStyle(id);
    if (defaultParaId) return resolveStyle(defaultParaId);
    return docDefaultsProps;
  };
  const charStyleProps = (id: string | null | undefined): StyleProps =>
    id && rawStyles.has(id) ? resolveStyle(id) : emptyProps();

  const defaultPara = paraStyleProps(null);
  const defaultSizePt = defaultPara.sizePt ?? 10;
  const docLinePitchDxa = grids.find((g) => g.pitchDxa > 0)?.pitchDxa ?? Math.round(defaultSizePt * 1.15 * 20);

  /* ---- shared output state ---- */
  const letterSpacingCss: string[] = [];
  const syntheticLs = new Map<string, string>();
  let syntheticSeq = 0;

  /* ---- spacing / indent normalisers (shared by styles and paragraphs) ---- */
  const convertLineUnits = (sp: Element, pitchDxa: number): void => {
    const bl = intAttr(sp, 'beforeLines');
    const al = intAttr(sp, 'afterLines');
    if (bl != null && (bl !== 0 || intAttr(sp, 'before') == null)) {
      setW(sp, 'before', Math.round((bl / 100) * pitchDxa));
    }
    if (al != null && (al !== 0 || intAttr(sp, 'after') == null)) {
      setW(sp, 'after', Math.round((al / 100) * pitchDxa));
    }
    removeAttrs(sp, ['beforeLines', 'afterLines']);
  };

  const normalizeInd = (ind: Element, firstPt: number, sidePt: number): void => {
    const conv = (charsName: string, twipName: string, pt: number) => {
      const chars = intAttr(ind, charsName);
      if (chars == null) return;
      const hasTwip = intAttr(ind, twipName) != null;
      if (chars !== 0 || !hasTwip) setW(ind, twipName, Math.round((chars / 100) * pt * 20));
    };
    conv('firstLineChars', 'firstLine', firstPt);
    conv('hangingChars', 'hanging', firstPt);
    conv('leftChars', 'left', sidePt);
    conv('rightChars', 'right', sidePt);
    removeAttrs(ind, ['firstLineChars', 'hangingChars', 'leftChars', 'rightChars', 'startChars', 'endChars']);
  };

  /* ---- rewrite styles.xml ---- */
  if (stylesDoc) {
    if (docDefaultsEl) {
      const rf = kid(kid(kid(docDefaultsEl, 'rPrDefault'), 'rPr'), 'rFonts');
      if (rf) rewriteRFonts(rf, defaultPara.fonts);
      const pPr = kid(kid(docDefaultsEl, 'pPrDefault'), 'pPr');
      if (pPr) {
        const sp = kid(pPr, 'spacing');
        if (sp) convertLineUnits(sp, docLinePitchDxa);
      }
    }
    for (const raw of rawStyles.values()) {
      const resolved = resolveStyle(raw.id);
      const styleSz = resolved.sizePt ?? defaultSizePt;
      const rPr = kid(raw.el, 'rPr');
      const rf = kid(rPr, 'rFonts');
      if (rf) {
        const slots = raw.type === 'character' ? mergeFonts(defaultPara.fonts, resolved.fonts) : resolved.fonts;
        rewriteRFonts(rf, slots);
      }
      if (resolved.letterSpacing) {
        const cls = `${className}_${cssIdent(escapeClassName(raw.id))}`;
        const val = `letter-spacing: ${(resolved.letterSpacing / 20).toFixed(2)}pt;`;
        if (raw.type === 'paragraph') letterSpacingCss.push(`p.${cls} { ${val} }`);
        else if (raw.type === 'character') letterSpacingCss.push(`span.${cls} { ${val} }`);
      }
      const pPr = kid(raw.el, 'pPr');
      if (pPr) {
        const sp = kid(pPr, 'spacing');
        if (sp) {
          convertLineUnits(sp, docLinePitchDxa);
          const line = intAttr(sp, 'line');
          if (line != null) {
            let rule = attr(sp, 'lineRule') ?? 'auto';
            let outLine = line;
            if (rule === 'atLeast') {
              outLine = Math.round(Math.max(line / 20, styleSz * 1.18) * 20);
              rule = 'exact';
            } else if (rule === 'auto') {
              outLine = Math.round(line * 1.15);
            }
            setW(sp, 'line', outLine);
            setW(sp, 'lineRule', rule);
          }
        }
        const ind = kid(pPr, 'ind');
        if (ind) normalizeInd(ind, styleSz, defaultSizePt);
      }
    }
  }

  /* ---- content processing ---- */
  const runHasContent = (r: Element): boolean => {
    for (const c of kids(r)) {
      switch (c.localName) {
        case 't':
          if ((c.textContent || '').length > 0) return true;
          break;
        case 'drawing': case 'pict': case 'object': case 'sym': case 'tab': case 'ptab':
        case 'br': case 'fldChar': case 'noBreakHyphen': case 'softHyphen':
          return true;
      }
    }
    return false;
  };

  const processParagraph = (doc: Document, p: Element, grid: GridInfo): void => {
    let pPr = kid(p, 'pPr');
    const styleId = attr(kid(pPr, 'pStyle'), 'val');
    const pStyle = paraStyleProps(styleId);
    const inTable = hasAncestor(p, 'tc');
    const snapEl = kid(pPr, 'snapToGrid');
    const snap = snapEl ? isOn(snapEl, true) : pStyle.snap ?? true;
    const markSz = halfPoints(kid(kid(pPr, 'rPr'), 'sz'));
    const markPt = markSz ?? pStyle.sizePt ?? defaultSizePt;

    const runs = Array.from(p.getElementsByTagNameNS(W_NS, 'r')).filter((r) => ownerParagraph(r) === p);
    let hasContent = p.getElementsByTagNameNS(M_NS, 'oMath').length > 0 || p.getElementsByTagNameNS(W_NS, 'fldSimple').length > 0;
    let maxRunPt = 0;

    for (const r of runs) {
      const rPr = kid(r, 'rPr');
      const rStyleId = attr(kid(rPr, 'rStyle'), 'val');
      const rStyle = charStyleProps(rStyleId);
      const direct = readFonts(kid(rPr, 'rFonts'));
      const rf = kid(rPr, 'rFonts');
      if (rf) {
        rewriteRFonts(rf, mergeFonts(mergeFonts(pStyle.fonts, rStyle.fonts), direct));
      }
      if (runHasContent(r)) {
        hasContent = true;
        const runPt = halfPoints(kid(rPr, 'sz')) ?? rStyle.sizePt ?? pStyle.sizePt ?? defaultSizePt;
        if (runPt > maxRunPt) maxRunPt = runPt;
      }
      const ls = intAttr(kid(rPr, 'spacing'), 'val');
      if (rPr && ls) {
        const key = `${rStyleId ?? ''}|${ls}`;
        let newId = syntheticLs.get(key);
        if (!newId) {
          newId = `df-ls-${++syntheticSeq}`;
          syntheticLs.set(key, newId);
          if (rStyleId && stylesDoc) {
            const st = stylesDoc.createElementNS(W_NS, 'w:style');
            setW(st, 'type', 'character');
            setW(st, 'styleId', newId);
            const bo = stylesDoc.createElementNS(W_NS, 'w:basedOn');
            setW(bo, 'val', rStyleId);
            st.appendChild(bo);
            stylesDoc.documentElement.appendChild(st);
          }
          letterSpacingCss.push(
            `.${className} span.${className}_${cssIdent(newId)} { letter-spacing: ${(ls / 20).toFixed(2)}pt; }`,
          );
        }
        setW(ensureW(doc, rPr, 'rStyle', true), 'val', newId);
      }
    }

    const isEmpty = !hasContent;
    const effPt = isEmpty || maxRunPt === 0 ? markPt : maxRunPt;

    const ensurePPr = (): Element => {
      if (!pPr) {
        pPr = doc.createElementNS(W_NS, 'w:pPr');
        p.insertBefore(pPr, p.firstChild);
      }
      return pPr;
    };

    /* indent (character units -> twips) */
    const ind = kid(pPr, 'ind');
    if (ind) normalizeInd(ind, effPt, defaultSizePt);

    /* spacing */
    const direct = kid(pPr, 'spacing');
    if (direct) convertLineUnits(direct, grid.pitchDxa || docLinePitchDxa);

    const dLine = intAttr(direct, 'line');
    let effLine = 240;
    let effRule = 'auto';
    if (dLine != null) {
      effLine = dLine;
      effRule = attr(direct, 'lineRule') ?? 'auto';
    } else if (pStyle.spacing.line != null) {
      effLine = pStyle.spacing.line;
      effRule = pStyle.spacing.lineRule ?? 'auto';
    }

    const gridActive = grid.snap && snap && !inTable;
    const writeExact = (pt: number): void => {
      const sp = ensureW(doc, ensurePPr(), 'spacing');
      setW(sp, 'line', Math.round(pt * 20));
      setW(sp, 'lineRule', 'exact');
    };

    if (effRule === 'exact') {
      // keep exact twips untouched
    } else if (effRule === 'atLeast') {
      let pt = Math.max(effLine / 20, effPt * 1.18);
      if (gridActive) pt = Math.ceil((pt - 0.05) / grid.pitchPt) * grid.pitchPt;
      writeExact(pt);
    } else {
      const mult = effLine / 240;
      if (gridActive) {
        const naturalPt = effPt * 1.15;
        const units = Math.max(1, Math.ceil((naturalPt - 0.05) / grid.pitchPt));
        const snapped = Math.max(effPt * Math.min(1, mult), units * grid.pitchPt * mult);
        writeExact(snapped);
      } else if (isEmpty) {
        writeExact(markPt * 1.15 * mult);
      } else if (dLine != null && direct) {
        setW(direct, 'line', Math.round(effLine * 1.15));
        setW(direct, 'lineRule', 'auto');
      }
    }
  };

  const processTable = (doc: Document, tbl: Element): void => {
    const tblPr = kid(tbl, 'tblPr');
    const styleId = attr(kid(tblPr, 'tblStyle'), 'val') ?? defaultTableId;
    const styleBorders = styleId ? resolveStyle(styleId).borders : {};
    const tableBorders: Borders = { ...styleBorders, ...readBorders(kid(tblPr, 'tblBorders')) };

    const trs = kids(tbl, 'tr');
    const rowEx: Borders[] = trs.map((tr) => readBorders(kid(kid(tr, 'tblPrEx'), 'tblBorders')));

    const hasAny = (b: Borders) => Object.values(b).some((s) => s && !isNoBorder(s));
    if (!hasAny(tableBorders) && !rowEx.some(hasAny)) return;

    interface Cell { tc: Element; rowStart: number; rowEnd: number; colStart: number; colEnd: number }
    const anchors = new Map<number, Cell>();
    const cells: Cell[] = [];
    let totalCols = kids(kid(tbl, 'tblGrid'), 'gridCol').length;

    trs.forEach((tr, ri) => {
      let col = intAttr(kid(kid(tr, 'trPr'), 'gridBefore'), 'val') ?? 0;
      for (const tc of kids(tr, 'tc')) {
        const tcPr = kid(tc, 'tcPr');
        const span = Math.max(1, intAttr(kid(tcPr, 'gridSpan'), 'val') ?? 1);
        const vm = kid(tcPr, 'vMerge');
        if (vm && (attr(vm, 'val') ?? 'continue') !== 'restart') {
          const a = anchors.get(col);
          if (a) a.rowEnd = ri;
          col += span;
          continue;
        }
        const cell: Cell = { tc, rowStart: ri, rowEnd: ri, colStart: col, colEnd: col + span - 1 };
        cells.push(cell);
        for (let c = col; c < col + span; c++) anchors.delete(c);
        if (vm) anchors.set(col, cell);
        col += span;
      }
      col += intAttr(kid(kid(tr, 'trPr'), 'gridAfter'), 'val') ?? 0;
      if (col > totalCols) totalCols = col;
    });

    const totalRows = trs.length;
    const sideNames: Array<{ side: 'top' | 'left' | 'bottom' | 'right'; aliases: string[] }> = [
      { side: 'top', aliases: ['top'] },
      { side: 'left', aliases: ['left', 'start'] },
      { side: 'bottom', aliases: ['bottom'] },
      { side: 'right', aliases: ['right', 'end'] },
    ];

    for (const cell of cells) {
      const eff: Borders = { ...tableBorders, ...rowEx[cell.rowStart] };
      let tcPr = kid(cell.tc, 'tcPr');
      if (!tcPr) {
        tcPr = doc.createElementNS(W_NS, 'w:tcPr');
        cell.tc.insertBefore(tcPr, cell.tc.firstChild);
      }
      const tcBorders = ensureW(doc, tcPr, 'tcBorders');
      const pick = (side: 'top' | 'left' | 'bottom' | 'right'): BorderSpec | undefined => {
        switch (side) {
          case 'top': return cell.rowStart === 0 ? eff.top : eff.insideH;
          case 'bottom': return cell.rowEnd === totalRows - 1 ? eff.bottom : eff.insideH;
          case 'left': return cell.colStart === 0 ? eff.left : eff.insideV;
          case 'right': return cell.colEnd === totalCols - 1 ? eff.right : eff.insideV;
        }
      };
      for (const { side, aliases } of sideNames) {
        if (aliases.some((a) => kid(tcBorders, a))) continue;
        const src = pick(side);
        const el = doc.createElementNS(W_NS, `w:${side}`);
        if (src && !isNoBorder(src)) {
          setW(el, 'val', src.val);
          if (src.sz) setW(el, 'sz', src.sz);
          if (src.color) setW(el, 'color', src.color);
          if (src.themeColor) setW(el, 'themeColor', src.themeColor);
          setW(el, 'space', src.space ?? '0');
        } else {
          setW(el, 'val', 'nil');
        }
        tcBorders.appendChild(el);
      }
    }
  };

  const nonMainGrid: GridInfo = { pitchDxa: grids[0].pitchDxa, pitchPt: grids[0].pitchPt, snap: false };
  const tableFixes: TableLayoutFix[] = [];

  for (const [path, doc] of partDocs) {
    const isMain = path === docPath;
    const paras = Array.from(doc.getElementsByTagNameNS(W_NS, 'p'));
    let sectIdx = 0;
    for (let pi = 0; pi < paras.length; pi++) {
      const p = paras[pi];
      const grid = isMain ? grids[Math.min(sectIdx, grids.length - 1)] : nonMainGrid;
      processParagraph(doc, p, grid);
      if (isMain) {
        const sectPr = kid(kid(p, 'pPr'), 'sectPr');
        if (sectPr && !hasAncestor(p, 'tc')) {
          sectIdx++;
          const sectType = attr(kid(sectPr, 'type'), 'val') ?? 'nextPage';
          const hasTrailingContent = pi < paras.length - 1;
          const hasExistingBreak = Array.from(p.getElementsByTagNameNS(W_NS, 'br')).some(
            (b) => attr(b, 'type') === 'page',
          );
          // docx-preview only splits sections when page dimensions/orientation change, ignoring
          // OOXML's default nextPage section break. Appending a page break renders nothing visually
          // (renderBreak returns null for non-textWrapping breaks) while starting a new page.
          if (sectType !== 'continuous' && hasTrailingContent && !hasExistingBreak) {
            const brRun = doc.createElementNS(W_NS, 'w:r');
            const br = doc.createElementNS(W_NS, 'w:br');
            setW(br, 'type', 'page');
            brRun.appendChild(br);
            p.appendChild(brRun);

            // Avoid double page breaks when Word also stamped a leading lastRenderedPageBreak
            // on the first paragraph of the new section (otherwise docx-preview emits a blank page).
            const nextP = paras[pi + 1];
            if (nextP) {
              const firstRun = Array.from(nextP.getElementsByTagNameNS(W_NS, 'r')).find(
                (r) => ownerParagraph(r) === nextP,
              );
              if (firstRun) {
                for (const c of kids(firstRun)) {
                  if (c.localName === 'rPr') continue;
                  if (c.localName === 'lastRenderedPageBreak') {
                    firstRun.removeChild(c);
                  }
                  break;
                }
              }
            }
          }
        }
      }
    }
    if (isMain) {
      const body = kid(doc.documentElement, 'body');
      if (body) {
        let curSect = 0;
        let seenContentInSect = false;
        const visitBodyNode = (node: Element): void => {
          if (node.namespaceURI !== W_NS) return;
          if (node.localName === 'sdt') {
            const sdtContent = kid(node, 'sdtContent');
            if (sdtContent) kids(sdtContent).forEach(visitBodyNode);
            return;
          }
          if (node.localName === 'tbl') {
            const tblPr = kid(node, 'tblPr');
            const tblLayoutEl = kid(tblPr, 'tblLayout');
            const fixedLayout = attr(tblLayoutEl, 'type') === 'fixed';
            const tblpPr = kid(tblPr, 'tblpPr');
            const fix: TableLayoutFix = { fixedLayout };
            if (tblpPr) {
              const mar = sectionMargins[Math.min(curSect, sectionMargins.length - 1)];
              fix.floating = {
                tblpXSpec: attr(tblpPr, 'tblpXSpec') ?? undefined,
                tblpX: intAttr(tblpPr, 'tblpX') ?? undefined,
                tblpY: intAttr(tblpPr, 'tblpY') ?? undefined,
                horzAnchor: attr(tblpPr, 'horzAnchor') ?? 'text',
                vertAnchor: attr(tblpPr, 'vertAnchor') ?? 'text',
                leftFromTextDxa: intAttr(tblpPr, 'leftFromText') ?? 0,
                rightFromTextDxa: intAttr(tblpPr, 'rightFromText') ?? 0,
                topFromTextDxa: intAttr(tblpPr, 'topFromText') ?? 0,
                bottomFromTextDxa: intAttr(tblpPr, 'bottomFromText') ?? 0,
                pgMarTopDxa: mar.topDxa,
                pgMarLeftDxa: mar.leftDxa,
                pgMarRightDxa: mar.rightDxa,
                isAtSectionStart: !seenContentInSect,
                pageParity: curSect % 2 === 0 ? 'odd' : 'even',
              };
            }
            tableFixes.push(fix);
            seenContentInSect = true;
          } else if (node.localName === 'p') {
            if (kid(kid(node, 'pPr'), 'sectPr')) {
              curSect++;
              seenContentInSect = false;
            } else {
              seenContentInSect = true;
            }
          }
        };
        kids(body).forEach(visitBodyNode);
      }
    }
    for (const tbl of Array.from(doc.getElementsByTagNameNS(W_NS, 'tbl'))) processTable(doc, tbl);
  }

  /* ---- write back ---- */
  const serializer = new XMLSerializer();
  for (const [path, doc] of partDocs) zip.file(path, serializer.serializeToString(doc));
  if (stylesDoc) zip.file(stylesPath, serializer.serializeToString(stylesDoc));
  const buffer = await zip.generateAsync({ type: 'arraybuffer', compression: 'STORE' });

  /* ---- injected CSS ---- */
  const vars: string[] = [];
  const stackOf = (f: ThemeFonts | undefined, kind: 'latin' | 'ea' | 'cs'): string | null => {
    const n = f?.[kind];
    if (!n) return null;
    if (kind === 'ea') return registerFontStack({ eastAsia: n });
    if (kind === 'latin') return registerFontStack({ ascii: n, hAnsi: n, eastAsia: theme.minor.ea });
    return registerFontStack({ ascii: n });
  };
  for (const [prefix, f] of [['major', theme.major], ['minor', theme.minor]] as const) {
    const latin = f.latin ? quoteFamily(f.latin) : null;
    if (latin) {
      vars.push(`--docx-${prefix}HAnsi-font: ${latin};`, `--docx-${prefix}Ascii-font: ${latin};`);
    }
    const ea = stackOf(f, 'ea');
    if (ea) vars.push(`--docx-${prefix}EastAsia-font: ${ea};`);
    const cs = stackOf(f, 'cs');
    if (cs) vars.push(`--docx-${prefix}Bidi-font: ${cs};`);
  }

  const colorAlias: Record<string, string> = {
    dark1: 'dk1', light1: 'lt1', dark2: 'dk2', light2: 'lt2', hyperlink: 'hlink', followedHyperlink: 'folHlink',
    text1: settings.clrMap.t1, background1: settings.clrMap.bg1, text2: settings.clrMap.t2, background2: settings.clrMap.bg2,
  };
  for (const [k, v] of Object.entries(theme.colors)) vars.push(`--docx-${k}-color: #${v};`);
  for (const [alias, key] of Object.entries(colorAlias)) {
    const v = theme.colors[key];
    if (v) vars.push(`--docx-${alias}-color: #${v};`);
  }

  const defaultStack = registerFontStack(defaultPara.fonts);
  vars.push(`--docx-doc-default-font: ${defaultStack};`, `--docx-doc-default-size: ${defaultSizePt}pt;`);

  const css: string[] = [...eaSpaceCss];
  css.push(`.${className} {\n  ${[...vars, ...stackDecls].join('\n  ')}\n  hyphens: ${settings.autoHyphenation ? 'auto' : 'none'};${
    settings.compressPunctuation ? '\n  text-spacing-trim: normal;' : ''
  }\n}`);
  css.push(...letterSpacingCss);
  // Reset inherited exact `min-height` on paragraph styles that explicitly override lineRule="auto"
  for (const raw of rawStyles.values()) {
    if (raw.type === 'paragraph' && raw.own.spacing.line != null && (raw.own.spacing.lineRule ?? 'auto') === 'auto') {
      const cls = `${className}_${cssIdent(escapeClassName(raw.id))}`;
      css.push(`.${className} p.${cls} { min-height: 0; }`);
    }
  }

  return {
    buffer,
    injectedCss: css.join('\n'),
    layoutMeta: { className, tables: tableFixes },
  };
}

function isNoBorder(b: BorderSpec | undefined): boolean {
  return !b || b.val === 'nil' || b.val === 'none';
}
