import path from 'node:path';
import type JSZipType from 'jszip';
import type { DOMParser as DOMParserType } from '@xmldom/xmldom';
import { MAX_CHUNK_BYTES } from './files.js';

let jszipPromise: Promise<typeof JSZipType> | null = null;
async function getJSZip(): Promise<typeof JSZipType> {
  if (!jszipPromise) {
    jszipPromise = import('jszip').then((mod) => {
      const m = mod as unknown as { default?: typeof JSZipType };
      return (typeof m.default === 'function' ? m.default : m) as typeof JSZipType;
    });
  }
  return jszipPromise;
}

let xmlDomPromise: Promise<{ DOMParser: typeof DOMParserType }> | null = null;
async function getXmlDom(): Promise<{ DOMParser: typeof DOMParserType }> {
  if (!xmlDomPromise) {
    xmlDomPromise = import('@xmldom/xmldom').then((mod) => {
      const m = mod as unknown as {
        DOMParser?: typeof DOMParserType;
        default?: { DOMParser: typeof DOMParserType };
      };
      return m.DOMParser ? { DOMParser: m.DOMParser } : m.default!;
    });
  }
  return xmlDomPromise;
}

type XmlDoc = ReturnType<DOMParserType['parseFromString']>;
type XmlEl = ReturnType<XmlDoc['createElementNS']>;

export interface PptxRunModel {
  text: string;
  isBreak?: boolean;
  fontSizePt?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  colorHex?: string;
  fontFamily?: string;
  baseline?: number;
}

export interface PptxParagraphModel {
  text: string;
  align?: 'left' | 'center' | 'right' | 'justify';
  fontSizePt?: number;
  bold?: boolean;
  colorHex?: string;
  runs?: PptxRunModel[];
  level?: number;
  bullet?: string;
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  lineHeight?: number;
  marginLeftPt?: number;
  indentPt?: number;
}

export interface PptxTableCellModel {
  text: string;
  paragraphs?: PptxParagraphModel[];
  colSpan?: number;
  rowSpan?: number;
  fillCss?: string;
  borderColor?: string;
  vAlign?: 'top' | 'middle' | 'bottom';
}

export interface PptxGradientStop {
  posPct: number;
  color: string;
}

export interface PptxGradientFill {
  angleDeg: number;
  stops: PptxGradientStop[];
}

export interface PptxShapeModel {
  id: string;
  kind: 'text' | 'image' | 'table' | 'shape' | 'connector';
  leftPct: number;
  topPct: number;
  widthPct: number;
  heightPct: number;
  fillHex?: string;
  paragraphs?: PptxParagraphModel[];
  imageDataUri?: string;
  tableRows?: string[][];
  rotationDeg?: number;
  flipH?: boolean;
  flipV?: boolean;
  fillCss?: string;
  fillGradient?: PptxGradientFill;
  fillOpacity?: number;
  strokeColor?: string;
  strokeWidthPt?: number;
  strokeDash?: 'solid' | 'dash' | 'dot' | 'dashDot';
  headEnd?: 'none' | 'triangle' | 'stealth' | 'arrow' | 'oval' | 'diamond';
  tailEnd?: 'none' | 'triangle' | 'stealth' | 'arrow' | 'oval' | 'diamond';
  prstGeom?: string;
  adjustValues?: Record<string, number>;
  svgPath?: string;
  svgViewBox?: string;
  vAlign?: 'top' | 'middle' | 'bottom';
  padPt?: [number, number, number, number];
  wrap?: 'square' | 'none';
  vert?: 'horz' | 'vert' | 'eaVert' | 'vert270';
  fontScale?: number;
  mediaPath?: string;
  cropPct?: [number, number, number, number];
  tableColWidthsPct?: number[];
  tableRowHeightsPt?: number[];
  tableCells?: PptxTableCellModel[][];
}

export interface PptxSlideModel {
  slideNumber: number;
  title: string;
  widthPt: number;
  heightPt: number;
  shapes: PptxShapeModel[];
  plainText: string;
  backgroundCss?: string;
  backgroundMediaPath?: string;
}

export interface PptxRenderResult {
  slideCount: number;
  widthPt: number;
  heightPt: number;
  slides: PptxSlideModel[];
  mediaMap?: Record<string, string>;
}

const PPTX_MEDIA_MIME: Record<string, string> = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.svg': 'image/svg+xml',
  '.bmp': 'image/bmp',
};

const PRESET_COLOR_HEX: Record<string, string> = {
  black: '#000000',
  white: '#ffffff',
  red: '#ff0000',
  green: '#008000',
  blue: '#0000ff',
  yellow: '#ffff00',
  cyan: '#00ffff',
  magenta: '#ff00ff',
  gray: '#808080',
  grey: '#808080',
  ltgray: '#d3d3d3',
  dkgray: '#a9a9a9',
  silver: '#c0c0c0',
  maroon: '#800000',
  navy: '#000080',
  purple: '#800080',
  teal: '#008080',
  olive: '#808000',
  orange: '#ffa500',
  pink: '#ffc0cb',
  brown: '#a52a2a',
  gold: '#ffd700',
  darkblue: '#00008b',
  darkred: '#8b0000',
  darkgreen: '#006400',
  lightblue: '#add8e6',
  lightgreen: '#90ee90',
};

const DEFAULT_CLR_MAP: Record<string, string> = {
  bg1: 'lt1',
  tx1: 'dk1',
  bg2: 'lt2',
  tx2: 'dk2',
  accent1: 'accent1',
  accent2: 'accent2',
  accent3: 'accent3',
  accent4: 'accent4',
  accent5: 'accent5',
  accent6: 'accent6',
  hlink: 'hlink',
  folHlink: 'folHlink',
};

const DEFAULT_COLORS: Record<string, string> = {
  dk1: '#000000',
  lt1: '#ffffff',
  dk2: '#1f2937',
  lt2: '#f3f4f6',
  accent1: '#4472c4',
  accent2: '#ed7d31',
  accent3: '#a5a5a5',
  accent4: '#ffc000',
  accent5: '#5b9bd5',
  accent6: '#70ad47',
  hlink: '#0563c1',
  folHlink: '#954f72',
};

const INLINE_MEDIA_BUDGET_BYTES = 520 * 1024;
const SINGLE_MEDIA_INLINE_MAX = 260 * 1024;

interface RelEntry {
  id: string;
  type: string;
  target: string;
  resolvedPath: string;
  external: boolean;
}

interface ThemeData {
  colors: Record<string, string>;
  majorEa: string;
  majorLatin: string;
  minorEa: string;
  minorLatin: string;
  fillStyles: XmlEl[];
  bgFillStyles: XmlEl[];
  lnStyles: XmlEl[];
}

interface PlaceholderDef {
  type: string;
  idx?: string;
  spEl: XmlEl;
  sourcePart: string;
}

interface GroupTransform {
  gx: number;
  gy: number;
  gcx: number;
  gcy: number;
  chx: number;
  chy: number;
  chcx: number;
  chcy: number;
  rotDeg: number;
  flipH: boolean;
  flipV: boolean;
}

interface RawXfrm {
  x?: number;
  y?: number;
  cx?: number;
  cy?: number;
  chx?: number;
  chy?: number;
  chcx?: number;
  chcy?: number;
  rotDeg: number;
  flipH: boolean;
  flipV: boolean;
}

interface ResolvedFill {
  kind: 'none' | 'solid' | 'gradient' | 'image';
  fillCss?: string;
  fillHex?: string;
  fillGradient?: PptxGradientFill;
  fillOpacity?: number;
  mediaPath?: string;
}

type LineEndKind = PptxShapeModel['headEnd'];

interface ResolvedStroke {
  kind: 'none' | 'solid';
  color?: string;
  widthPt?: number;
  dash?: PptxShapeModel['strokeDash'];
  headEnd?: LineEndKind;
  tailEnd?: LineEndKind;
}

interface LevelStyleProps {
  fontSizePt?: number;
  bold?: boolean;
  italic?: boolean;
  colorHex?: string;
  fontFamily?: string;
  align?: PptxParagraphModel['align'];
  bullet?: string;
  buAutoType?: string;
  buStartAt?: number;
  buNone?: boolean;
  marginLeftPt?: number;
  indentPt?: number;
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  lineHeight?: number;
}

function localNameOf(node: { localName?: string; nodeName?: string } | null | undefined): string {
  if (!node) return '';
  return node.localName || String(node.nodeName || '').split(':').pop() || '';
}

function childElements(node: { childNodes?: ArrayLike<unknown> } | null | undefined, localName?: string): XmlEl[] {
  if (!node?.childNodes) return [];
  const out: XmlEl[] = [];
  for (let i = 0; i < node.childNodes.length; i++) {
    const ch = node.childNodes[i] as { nodeType?: number; localName?: string; nodeName?: string };
    if (ch && ch.nodeType === 1) {
      if (!localName || localNameOf(ch) === localName) {
        out.push(ch as XmlEl);
      }
    }
  }
  return out;
}

function descendantsByLocalName(root: XmlEl | XmlDoc, localName: string): XmlEl[] {
  const out: XmlEl[] = [];
  const walk = (node: { childNodes?: ArrayLike<unknown> }) => {
    if (!node?.childNodes) return;
    for (let i = 0; i < node.childNodes.length; i++) {
      const ch = node.childNodes[i] as {
        nodeType?: number;
        localName?: string;
        nodeName?: string;
        childNodes?: ArrayLike<unknown>;
      };
      if (ch && ch.nodeType === 1) {
        if (localNameOf(ch) === localName) out.push(ch as XmlEl);
        walk(ch);
      }
    }
  };
  walk(root);
  return out;
}

function getAttrRaw(el: XmlEl | null | undefined, ...names: string[]): string | null {
  if (!el) return null;
  for (const name of names) {
    if (el.hasAttribute(name)) {
      return el.getAttribute(name);
    }
  }
  const attrs = el.attributes;
  if (attrs) {
    for (const name of names) {
      const hasPrefix = name.includes(':');
      const targetLocal = hasPrefix ? name.split(':').pop()! : name;
      for (let i = 0; i < attrs.length; i++) {
        const attr = attrs[i];
        if (hasPrefix && !attr.name.includes(':')) continue;
        const aLocal = attr.localName || String(attr.name || '').split(':').pop();
        if (aLocal === targetLocal && attr.name !== 'xmlns' && !attr.name.startsWith('xmlns:')) {
          return attr.value;
        }
      }
    }
  }
  return null;
}

function getNumAttr(el: XmlEl | null | undefined, ...names: string[]): number | undefined {
  const raw = getAttrRaw(el, ...names);
  if (raw === null || raw.trim() === '') return undefined;
  const n = Number(raw);
  return Number.isFinite(n) ? n : undefined;
}

function resolveZipTarget(basePartPath: string, target: string): string {
  const cleanTarget = target.replace(/\\/g, '/').trim();
  if (!cleanTarget) return '';
  if (cleanTarget.startsWith('/')) {
    return path.posix.normalize(cleanTarget.replace(/^\/+/, ''));
  }
  const dir = basePartPath ? path.posix.dirname(basePartPath) : '.';
  return path.posix.normalize(dir === '.' ? cleanTarget : path.posix.join(dir, cleanTarget));
}

function relsPathForPart(partPath: string): string {
  if (!partPath) return '_rels/.rels';
  const dir = path.posix.dirname(partPath);
  const base = path.posix.basename(partPath);
  return dir === '.' ? `_rels/${base}.rels` : `${dir}/_rels/${base}.rels`;
}

function clamp255(n: number): number {
  return Math.max(0, Math.min(255, Math.round(n)));
}

function hexToRgb(hex: string): [number, number, number] {
  const clean = hex.replace('#', '');
  const full = clean.length === 3 ? clean.split('').map((c) => c + c).join('') : clean;
  const r = parseInt(full.slice(0, 2), 16);
  const g = parseInt(full.slice(2, 4), 16);
  const b = parseInt(full.slice(4, 6), 16);
  return [Number.isFinite(r) ? r : 0, Number.isFinite(g) ? g : 0, Number.isFinite(b) ? b : 0];
}

function rgbToHex(r: number, g: number, b: number): string {
  const toHex = (v: number) => clamp255(v).toString(16).padStart(2, '0');
  return `#${toHex(r)}${toHex(g)}${toHex(b)}`;
}

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  const rn = r / 255;
  const gn = g / 255;
  const bn = b / 255;
  const max = Math.max(rn, gn, bn);
  const min = Math.min(rn, gn, bn);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h = 0;
  if (max === rn) h = (gn - bn) / d + (gn < bn ? 6 : 0);
  else if (max === gn) h = (bn - rn) / d + 2;
  else h = (rn - gn) / d + 4;
  return [h / 6, s, l];
}

function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) {
    const v = clamp255(l * 255);
    return [v, v, v];
  }
  const hue2rgb = (p: number, q: number, t: number) => {
    let tt = t;
    if (tt < 0) tt += 1;
    if (tt > 1) tt -= 1;
    if (tt < 1 / 6) return p + (q - p) * 6 * tt;
    if (tt < 1 / 2) return q;
    if (tt < 2 / 3) return p + (q - p) * (2 / 3 - tt) * 6;
    return p;
  };
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  return [
    clamp255(hue2rgb(p, q, h + 1 / 3) * 255),
    clamp255(hue2rgb(p, q, h) * 255),
    clamp255(hue2rgb(p, q, h - 1 / 3) * 255),
  ];
}

function isDarkColorHex(hex: string | undefined): boolean {
  if (!hex || !hex.startsWith('#')) return false;
  const [r, g, b] = hexToRgb(hex);
  const lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
  return lum < 0.45;
}

function resolveColorNode(
  container: XmlEl | undefined,
  theme: ThemeData,
  clrMap: Record<string, string>,
  phClr?: { css: string; hex: string; alpha: number },
): { css: string; hex: string; alpha: number } | undefined {
  if (!container) return undefined;
  let colorEl: XmlEl | undefined;
  for (const ch of childElements(container)) {
    const ln = localNameOf(ch);
    if (ln === 'srgbClr' || ln === 'schemeClr' || ln === 'sysClr' || ln === 'prstClr' || ln === 'scrgbClr') {
      colorEl = ch;
      break;
    }
  }
  if (!colorEl) return undefined;

  const ln = localNameOf(colorEl);
  let baseHex = '#000000';
  let alpha = 1;

  if (ln === 'srgbClr') {
    const val = (getAttrRaw(colorEl, 'val') || '').trim();
    if (/^[0-9a-fA-F]{6}$/.test(val)) {
      baseHex = `#${val.toLowerCase()}`;
    } else if (/^[0-9a-fA-F]{8}$/.test(val)) {
      baseHex = `#${val.slice(0, 6).toLowerCase()}`;
      alpha = parseInt(val.slice(6, 8), 16) / 255;
    }
  } else if (ln === 'schemeClr') {
    const rawScheme = (getAttrRaw(colorEl, 'val') || '').trim();
    if (rawScheme === 'phClr') {
      if (phClr) {
        baseHex = phClr.hex;
        alpha = phClr.alpha;
      } else {
        baseHex = theme.colors.accent1 || '#4472c4';
      }
    } else {
      const mapped = clrMap[rawScheme] || rawScheme;
      baseHex = theme.colors[mapped] || theme.colors[rawScheme] || DEFAULT_COLORS[mapped] || '#111827';
    }
  } else if (ln === 'sysClr') {
    const lastClr = (getAttrRaw(colorEl, 'lastClr') || '').trim();
    const val = (getAttrRaw(colorEl, 'val') || '').trim().toLowerCase();
    if (/^[0-9a-fA-F]{6}$/.test(lastClr)) {
      baseHex = `#${lastClr.toLowerCase()}`;
    } else if (val.includes('windowtext') || val.includes('captiontext')) {
      baseHex = '#111827';
    } else {
      baseHex = '#ffffff';
    }
  } else if (ln === 'prstClr') {
    const val = (getAttrRaw(colorEl, 'val') || '').trim().toLowerCase();
    baseHex = PRESET_COLOR_HEX[val] || '#111827';
  } else if (ln === 'scrgbClr') {
    const r = ((getNumAttr(colorEl, 'r') ?? 0) / 100000) * 255;
    const g = ((getNumAttr(colorEl, 'g') ?? 0) / 100000) * 255;
    const b = ((getNumAttr(colorEl, 'b') ?? 0) / 100000) * 255;
    baseHex = rgbToHex(r, g, b);
  }

  let [r, g, b] = hexToRgb(baseHex);
  for (const mod of childElements(colorEl)) {
    const modName = localNameOf(mod);
    const val = getNumAttr(mod, 'val');
    if (val === undefined) continue;
    const frac = val / 100000;
    if (modName === 'tint') {
      r = clamp255(r * frac + 255 * (1 - frac));
      g = clamp255(g * frac + 255 * (1 - frac));
      b = clamp255(b * frac + 255 * (1 - frac));
    } else if (modName === 'shade') {
      r = clamp255(r * frac);
      g = clamp255(g * frac);
      b = clamp255(b * frac);
    } else if (modName === 'lumMod' || modName === 'lumOff' || modName === 'satMod' || modName === 'satOff' || modName === 'hueMod' || modName === 'hueOff') {
      let [h, s, l] = rgbToHsl(r, g, b);
      if (modName === 'lumMod') l = Math.max(0, Math.min(1, l * frac));
      else if (modName === 'lumOff') l = Math.max(0, Math.min(1, l + frac));
      else if (modName === 'satMod') s = Math.max(0, Math.min(1, s * frac));
      else if (modName === 'satOff') s = Math.max(0, Math.min(1, s + frac));
      else if (modName === 'hueMod') h = ((h * frac) % 1 + 1) % 1;
      else if (modName === 'hueOff') h = ((h + val / (360 * 60000)) % 1 + 1) % 1;
      [r, g, b] = hslToRgb(h, s, l);
    } else if (modName === 'alpha') {
      alpha = Math.max(0, Math.min(1, alpha * frac));
    } else if (modName === 'alphaMod') {
      alpha = Math.max(0, Math.min(1, alpha * frac));
    } else if (modName === 'alphaOff') {
      alpha = Math.max(0, Math.min(1, alpha + frac));
    } else if (modName === 'inv') {
      r = 255 - r;
      g = 255 - g;
      b = 255 - b;
    } else if (modName === 'comp') {
      const [h, s, l] = rgbToHsl(r, g, b);
      [r, g, b] = hslToRgb((h + 0.5) % 1, s, l);
    }
  }

  const finalHex = rgbToHex(r, g, b);
  const css = alpha < 0.999 ? `rgba(${r}, ${g}, ${b}, ${Number(alpha.toFixed(3))})` : finalHex;
  return { css, hex: finalHex, alpha };
}

function parseThemeDoc(themeDoc: XmlDoc | null): ThemeData {
  const colors: Record<string, string> = { ...DEFAULT_COLORS };
  let majorEa = '';
  let majorLatin = '';
  let minorEa = '';
  let minorLatin = '';
  let fillStyles: XmlEl[] = [];
  let bgFillStyles: XmlEl[] = [];
  let lnStyles: XmlEl[] = [];

  if (!themeDoc) {
    return { colors, majorEa, majorLatin, minorEa, minorLatin, fillStyles, bgFillStyles, lnStyles };
  }

  const clrScheme = descendantsByLocalName(themeDoc, 'clrScheme')[0];
  if (clrScheme) {
    for (const ch of childElements(clrScheme)) {
      const key = localNameOf(ch);
      const srgb = childElements(ch, 'srgbClr')[0];
      const sys = childElements(ch, 'sysClr')[0];
      if (srgb) {
        const v = (getAttrRaw(srgb, 'val') || '').trim();
        if (/^[0-9a-fA-F]{6}$/.test(v)) colors[key] = `#${v.toLowerCase()}`;
      } else if (sys) {
        const v = (getAttrRaw(sys, 'lastClr') || '').trim();
        if (/^[0-9a-fA-F]{6}$/.test(v)) colors[key] = `#${v.toLowerCase()}`;
      }
    }
  }

  const fontScheme = descendantsByLocalName(themeDoc, 'fontScheme')[0];
  if (fontScheme) {
    const readGroup = (groupEl: XmlEl | undefined) => {
      if (!groupEl) return { latin: '', ea: '' };
      const latin = getAttrRaw(childElements(groupEl, 'latin')[0], 'typeface') || '';
      let ea = getAttrRaw(childElements(groupEl, 'ea')[0], 'typeface') || '';
      if (!ea) {
        for (const f of childElements(groupEl, 'font')) {
          const sc = getAttrRaw(f, 'script');
          if (sc === 'Hans' || sc === 'Hant') {
            ea = getAttrRaw(f, 'typeface') || '';
            if (ea) break;
          }
        }
      }
      return { latin, ea };
    };
    const maj = readGroup(childElements(fontScheme, 'majorFont')[0]);
    const min = readGroup(childElements(fontScheme, 'minorFont')[0]);
    majorLatin = maj.latin;
    majorEa = maj.ea;
    minorLatin = min.latin;
    minorEa = min.ea;
  }

  const fmtScheme = descendantsByLocalName(themeDoc, 'fmtScheme')[0];
  if (fmtScheme) {
    const fLst = childElements(fmtScheme, 'fillStyleLst')[0];
    const bLst = childElements(fmtScheme, 'bgFillStyleLst')[0];
    const lLst = childElements(fmtScheme, 'lnStyleLst')[0];
    if (fLst) fillStyles = childElements(fLst);
    if (bLst) bgFillStyles = childElements(bLst);
    if (lLst) lnStyles = childElements(lLst);
  }

  return { colors, majorEa, majorLatin, minorEa, minorLatin, fillStyles, bgFillStyles, lnStyles };
}

function applyClrMapOverrides(baseMap: Record<string, string>, doc: XmlDoc | null): Record<string, string> {
  if (!doc) return baseMap;
  const next = { ...baseMap };
  const clrMapEl =
    descendantsByLocalName(doc, 'clrMap')[0] || descendantsByLocalName(doc, 'overrideClrMapping')[0];
  if (clrMapEl) {
    for (const key of Object.keys(DEFAULT_CLR_MAP)) {
      const v = getAttrRaw(clrMapEl, key);
      if (v) next[key] = v;
    }
  }
  return next;
}

function mapFontFamily(rawFace: string | undefined, theme: ThemeData): string | undefined {
  if (!rawFace) return undefined;
  const trimmed = rawFace.trim();
  if (!trimmed) return undefined;
  if (trimmed === '+mj-ea') return theme.majorEa || theme.majorLatin || undefined;
  if (trimmed === '+mn-ea') return theme.minorEa || theme.minorLatin || undefined;
  if (trimmed === '+mj-lt') return theme.majorLatin || theme.majorEa || undefined;
  if (trimmed === '+mn-lt') return theme.minorLatin || theme.minorEa || undefined;
  return trimmed;
}

async function loadMediaDataUri(
  zip: JSZipType,
  mediaPath: string,
  includeMedia: boolean,
  mediaMap: Record<string, string>,
  remainingBudget: { value: number },
): Promise<{ inlineUri?: string; mediaPath?: string }> {
  if (!mediaPath || !zip.file(mediaPath)) return {};
  const ext = path.posix.extname(mediaPath).toLowerCase();
  const mime = PPTX_MEDIA_MIME[ext];
  if (!mime) return {};
  if (mediaMap[mediaPath]) {
    return { inlineUri: mediaMap[mediaPath], mediaPath };
  }
  if (!includeMedia) {
    return { mediaPath };
  }
  const imgBuf = await zip.file(mediaPath)!.async('nodebuffer');
  if (imgBuf.byteLength <= SINGLE_MEDIA_INLINE_MAX && imgBuf.byteLength <= remainingBudget.value) {
    remainingBudget.value -= imgBuf.byteLength;
    const uri = `data:${mime};base64,${imgBuf.toString('base64')}`;
    mediaMap[mediaPath] = uri;
    return { inlineUri: uri, mediaPath };
  }
  return { mediaPath };
}

async function resolveFillFromElement(
  container: XmlEl | undefined,
  styleEl: XmlEl | undefined,
  theme: ThemeData,
  clrMap: Record<string, string>,
  rels: Map<string, RelEntry>,
  zip: JSZipType,
  includeMedia: boolean,
  mediaMap: Record<string, string>,
  remainingBudget: { value: number },
  phClrOverride?: { css: string; hex: string; alpha: number },
): Promise<ResolvedFill | undefined> {
  const resolveFillChild = async (
    node: XmlEl,
    phClr?: { css: string; hex: string; alpha: number },
  ): Promise<ResolvedFill | undefined> => {
    const ln = localNameOf(node);
    if (ln === 'noFill') return { kind: 'none' };
    if (ln === 'solidFill') {
      const c = resolveColorNode(node, theme, clrMap, phClr);
      if (!c) return undefined;
      return { kind: 'solid', fillCss: c.css, fillHex: c.hex, fillOpacity: c.alpha };
    }
    if (ln === 'gradFill') {
      const gsLst = childElements(node, 'gsLst')[0];
      const stops: PptxGradientStop[] = [];
      if (gsLst) {
        for (const gs of childElements(gsLst, 'gs')) {
          const posRaw = getNumAttr(gs, 'pos') ?? 0;
          const c = resolveColorNode(gs, theme, clrMap, phClr);
          if (c) {
            stops.push({ posPct: Math.max(0, Math.min(100, posRaw / 1000)), color: c.css });
          }
        }
      }
      if (!stops.length) return undefined;
      stops.sort((a, b) => a.posPct - b.posPct);
      const lin = childElements(node, 'lin')[0];
      const angRaw = getNumAttr(lin, 'ang') ?? 5400000;
      const cssDeg = Math.round(((angRaw / 60000 + 90) % 360 + 360) % 360);
      const cssStops = stops.map((s) => `${s.color} ${Number(s.posPct.toFixed(1))}%`).join(', ');
      return {
        kind: 'gradient',
        fillGradient: { angleDeg: cssDeg, stops },
        fillCss: `linear-gradient(${cssDeg}deg, ${cssStops})`,
        fillHex: stops[0]?.color,
      };
    }
    if (ln === 'blipFill') {
      const blip = childElements(node, 'blip')[0];
      const rId = getAttrRaw(blip, 'r:embed', 'embed');
      const rel = rId ? rels.get(rId) : undefined;
      if (rel && !rel.external && rel.resolvedPath) {
        const loaded = await loadMediaDataUri(zip, rel.resolvedPath, includeMedia, mediaMap, remainingBudget);
        if (loaded.mediaPath) {
          return { kind: 'image', mediaPath: loaded.mediaPath, fillCss: loaded.inlineUri };
        }
      }
      return undefined;
    }
    if (ln === 'pattFill') {
      const fg = resolveColorNode(childElements(node, 'fgClr')[0], theme, clrMap, phClr);
      const bg = resolveColorNode(childElements(node, 'bgClr')[0], theme, clrMap, phClr);
      const picked = fg || bg;
      if (picked) {
        return { kind: 'solid', fillCss: picked.css, fillHex: picked.hex, fillOpacity: picked.alpha };
      }
    }
    return undefined;
  };

  if (container) {
    for (const ch of childElements(container)) {
      const ln = localNameOf(ch);
      if (ln === 'noFill' || ln === 'solidFill' || ln === 'gradFill' || ln === 'blipFill' || ln === 'pattFill') {
        const res = await resolveFillChild(ch, phClrOverride);
        if (res) return res;
      }
    }
  }

  if (styleEl) {
    const fillRef = childElements(styleEl, 'fillRef')[0];
    const idx = getNumAttr(fillRef, 'idx');
    if (fillRef && idx !== undefined && idx > 0) {
      const phClr = resolveColorNode(fillRef, theme, clrMap) || phClrOverride;
      const tpl =
        idx >= 1001
          ? theme.bgFillStyles[Math.min(theme.bgFillStyles.length - 1, idx - 1001)]
          : theme.fillStyles[Math.min(theme.fillStyles.length - 1, idx - 1)];
      if (tpl) {
        const res = await resolveFillChild(tpl, phClr);
        if (res) return res;
      }
      if (phClr) {
        return { kind: 'solid', fillCss: phClr.css, fillHex: phClr.hex, fillOpacity: phClr.alpha };
      }
    }
  }

  return undefined;
}

function mapLineDash(val: string | null): PptxShapeModel['strokeDash'] {
  if (!val || val === 'solid') return 'solid';
  if (val.includes('dashDot') || val.includes('DashDot')) return 'dashDot';
  if (val.includes('dot') || val.includes('Dot')) return 'dot';
  if (val.includes('dash') || val.includes('Dash')) return 'dash';
  return 'solid';
}

function mapLineEnd(el: XmlEl | undefined): LineEndKind {
  const t = getAttrRaw(el, 'type');
  if (!t || t === 'none') return 'none';
  if (t === 'triangle' || t === 'stealth' || t === 'arrow' || t === 'oval' || t === 'diamond') return t;
  return 'triangle';
}

function resolveStrokeFromElement(
  spPr: XmlEl | undefined,
  styleEl: XmlEl | undefined,
  theme: ThemeData,
  clrMap: Record<string, string>,
): ResolvedStroke | undefined {
  const ln = spPr ? childElements(spPr, 'ln')[0] : undefined;
  const lnW = getNumAttr(ln, 'w');
  const prstDash = ln ? getAttrRaw(childElements(ln, 'prstDash')[0], 'val') : null;
  const headEnd = ln ? mapLineEnd(childElements(ln, 'headEnd')[0]) : undefined;
  const tailEnd = ln ? mapLineEnd(childElements(ln, 'tailEnd')[0]) : undefined;

  if (ln) {
    if (childElements(ln, 'noFill').length > 0) {
      return { kind: 'none' };
    }
    const solid = childElements(ln, 'solidFill')[0];
    if (solid) {
      const c = resolveColorNode(solid, theme, clrMap);
      if (c) {
        return {
          kind: 'solid',
          color: c.css,
          widthPt: lnW !== undefined ? Math.max(0.5, lnW / 12700) : 1,
          dash: mapLineDash(prstDash),
          headEnd,
          tailEnd,
        };
      }
    }
    const grad = childElements(ln, 'gradFill')[0];
    if (grad) {
      const gs = descendantsByLocalName(grad, 'gs')[0];
      const c = resolveColorNode(gs, theme, clrMap);
      if (c) {
        return {
          kind: 'solid',
          color: c.css,
          widthPt: lnW !== undefined ? Math.max(0.5, lnW / 12700) : 1,
          dash: mapLineDash(prstDash),
          headEnd,
          tailEnd,
        };
      }
    }
  }

  if (styleEl) {
    const lnRef = childElements(styleEl, 'lnRef')[0];
    const idx = getNumAttr(lnRef, 'idx');
    if (lnRef && idx !== undefined && idx > 0) {
      const phClr = resolveColorNode(lnRef, theme, clrMap);
      const tpl = theme.lnStyles[Math.min(theme.lnStyles.length - 1, idx - 1)];
      const tplW = getNumAttr(tpl, 'w');
      const tplDash = tpl ? getAttrRaw(childElements(tpl, 'prstDash')[0], 'val') : null;
      const tplSolid = tpl ? childElements(tpl, 'solidFill')[0] : undefined;
      const tplGradGs = tpl ? descendantsByLocalName(childElements(tpl, 'gradFill')[0] || tpl, 'gs')[0] : undefined;
      const tplColor = tplSolid
        ? resolveColorNode(tplSolid, theme, clrMap, phClr)
        : tplGradGs
          ? resolveColorNode(tplGradGs, theme, clrMap, phClr)
          : undefined;
      const finalColor = tplColor?.css || phClr?.css;
      if (finalColor) {
        const effectiveW = lnW ?? tplW;
        return {
          kind: 'solid',
          color: finalColor,
          widthPt: effectiveW !== undefined ? Math.max(0.5, effectiveW / 12700) : 1,
          dash: mapLineDash(prstDash ?? tplDash),
          headEnd: headEnd ?? 'none',
          tailEnd: tailEnd ?? 'none',
        };
      }
    }
  }

  return undefined;
}

function extractDirectXfrm(prEl: XmlEl | undefined): RawXfrm | null {
  if (!prEl) return null;
  const xfrm = childElements(prEl, 'xfrm')[0];
  if (!xfrm) return null;
  const off = childElements(xfrm, 'off')[0];
  const ext = childElements(xfrm, 'ext')[0];
  const chOff = childElements(xfrm, 'chOff')[0];
  const chExt = childElements(xfrm, 'chExt')[0];
  const rotRaw = getNumAttr(xfrm, 'rot') ?? 0;
  return {
    x: getNumAttr(off, 'x'),
    y: getNumAttr(off, 'y'),
    cx: getNumAttr(ext, 'cx'),
    cy: getNumAttr(ext, 'cy'),
    chx: getNumAttr(chOff, 'x'),
    chy: getNumAttr(chOff, 'y'),
    chcx: getNumAttr(chExt, 'cx'),
    chcy: getNumAttr(chExt, 'cy'),
    rotDeg: rotRaw / 60000,
    flipH: getAttrRaw(xfrm, 'flipH') === '1',
    flipV: getAttrRaw(xfrm, 'flipV') === '1',
  };
}

function applyGroupStack(
  raw: RawXfrm,
  stack: GroupTransform[],
  slideWidthEmu: number,
  slideHeightEmu: number,
): {
  leftPct: number;
  topPct: number;
  widthPct: number;
  heightPct: number;
  rotationDeg: number;
  flipH: boolean;
  flipV: boolean;
} {
  let x = raw.x ?? 0;
  let y = raw.y ?? 0;
  let cx = raw.cx ?? 0;
  let cy = raw.cy ?? 0;
  let rotDeg = raw.rotDeg;
  let flipH = raw.flipH;
  let flipV = raw.flipV;

  for (let i = stack.length - 1; i >= 0; i--) {
    const g = stack[i];
    const sx = g.gcx / g.chcx;
    const sy = g.gcy / g.chcy;
    const ncx = cx * sx;
    const ncy = cy * sy;
    let rx = (x + cx / 2 - g.chx) * sx;
    let ry = (y + cy / 2 - g.chy) * sy;

    if (g.flipH) {
      rx = g.gcx - rx;
      flipH = !flipH;
      rotDeg = -rotDeg;
    }
    if (g.flipV) {
      ry = g.gcy - ry;
      flipV = !flipV;
      rotDeg = -rotDeg;
    }

    let dx = rx - g.gcx / 2;
    let dy = ry - g.gcy / 2;
    if (Math.abs(g.rotDeg) > 0.01) {
      const rad = (g.rotDeg * Math.PI) / 180;
      const cos = Math.cos(rad);
      const sin = Math.sin(rad);
      const rdx = dx * cos - dy * sin;
      const rdy = dx * sin + dy * cos;
      dx = rdx;
      dy = rdy;
      rotDeg += g.rotDeg;
    }

    const npx = g.gx + g.gcx / 2 + dx;
    const npy = g.gy + g.gcy / 2 + dy;
    x = npx - ncx / 2;
    y = npy - ncy / 2;
    cx = ncx;
    cy = ncy;
  }

  return {
    leftPct: Number(((x / slideWidthEmu) * 100).toFixed(4)),
    topPct: Number(((y / slideHeightEmu) * 100).toFixed(4)),
    widthPct: Number((Math.max(0, cx / slideWidthEmu) * 100).toFixed(4)),
    heightPct: Number((Math.max(0, cy / slideHeightEmu) * 100).toFixed(4)),
    rotationDeg: Number((((rotDeg % 360) + 360) % 360).toFixed(2)),
    flipH,
    flipV,
  };
}

function parseCustomGeom(spPr: XmlEl | undefined): { svgPath: string; svgViewBox: string } | undefined {
  if (!spPr) return undefined;
  const custGeom = childElements(spPr, 'custGeom')[0];
  if (!custGeom) return undefined;
  const pathLst = childElements(custGeom, 'pathLst')[0];
  if (!pathLst) return undefined;
  const paths = childElements(pathLst, 'path');
  if (!paths.length) return undefined;

  let refW = 0;
  let refH = 0;
  let maxSeenX = 1;
  let maxSeenY = 1;
  const dParts: string[] = [];

  for (const pEl of paths) {
    const pw = getNumAttr(pEl, 'w');
    const ph = getNumAttr(pEl, 'h');
    if (pw && pw > 0) refW = Math.max(refW, pw);
    if (ph && ph > 0) refH = Math.max(refH, ph);

    let curX = 0;
    let curY = 0;
    const recPt = (x: number, y: number) => {
      if (x > maxSeenX) maxSeenX = x;
      if (y > maxSeenY) maxSeenY = y;
    };

    for (const cmd of childElements(pEl)) {
      const cn = localNameOf(cmd);
      if (cn === 'moveTo') {
        const pt = childElements(cmd, 'pt')[0];
        const x = getNumAttr(pt, 'x') ?? 0;
        const y = getNumAttr(pt, 'y') ?? 0;
        curX = x;
        curY = y;
        recPt(x, y);
        dParts.push(`M ${x} ${y}`);
      } else if (cn === 'lnTo') {
        const pt = childElements(cmd, 'pt')[0];
        const x = getNumAttr(pt, 'x') ?? curX;
        const y = getNumAttr(pt, 'y') ?? curY;
        curX = x;
        curY = y;
        recPt(x, y);
        dParts.push(`L ${x} ${y}`);
      } else if (cn === 'cubicBezTo') {
        const pts = childElements(cmd, 'pt');
        if (pts.length >= 3) {
          const x1 = getNumAttr(pts[0], 'x') ?? curX;
          const y1 = getNumAttr(pts[0], 'y') ?? curY;
          const x2 = getNumAttr(pts[1], 'x') ?? curX;
          const y2 = getNumAttr(pts[1], 'y') ?? curY;
          const x = getNumAttr(pts[2], 'x') ?? curX;
          const y = getNumAttr(pts[2], 'y') ?? curY;
          curX = x;
          curY = y;
          recPt(x1, y1);
          recPt(x2, y2);
          recPt(x, y);
          dParts.push(`C ${x1} ${y1} ${x2} ${y2} ${x} ${y}`);
        }
      } else if (cn === 'quadBezTo') {
        const pts = childElements(cmd, 'pt');
        if (pts.length >= 2) {
          const x1 = getNumAttr(pts[0], 'x') ?? curX;
          const y1 = getNumAttr(pts[0], 'y') ?? curY;
          const x = getNumAttr(pts[1], 'x') ?? curX;
          const y = getNumAttr(pts[1], 'y') ?? curY;
          curX = x;
          curY = y;
          recPt(x1, y1);
          recPt(x, y);
          dParts.push(`Q ${x1} ${y1} ${x} ${y}`);
        }
      } else if (cn === 'arcTo') {
        const wR = getNumAttr(cmd, 'wR') ?? 0;
        const hR = getNumAttr(cmd, 'hR') ?? 0;
        const stAng = getNumAttr(cmd, 'stAng') ?? 0;
        const swAng = getNumAttr(cmd, 'swAng') ?? 0;
        if (wR > 0 && hR > 0) {
          const stRad = ((stAng / 60000) * Math.PI) / 180;
          const endRad = (((stAng + swAng) / 60000) * Math.PI) / 180;
          const cx = curX - wR * Math.cos(stRad);
          const cy = curY - hR * Math.sin(stRad);
          const ex = cx + wR * Math.cos(endRad);
          const ey = cy + hR * Math.sin(endRad);
          const largeArc = Math.abs(swAng) > 180 * 60000 ? 1 : 0;
          const sweep = swAng >= 0 ? 1 : 0;
          curX = ex;
          curY = ey;
          recPt(ex, ey);
          dParts.push(`A ${wR} ${hR} 0 ${largeArc} ${sweep} ${ex.toFixed(1)} ${ey.toFixed(1)}`);
        }
      } else if (cn === 'close') {
        dParts.push('Z');
      }
    }
  }

  if (!dParts.length) return undefined;
  const vbW = refW > 0 ? refW : maxSeenX;
  const vbH = refH > 0 ? refH : maxSeenY;
  return { svgPath: dParts.join(' '), svgViewBox: `0 0 ${vbW} ${vbH}` };
}

function parsePrstGeom(spPr: XmlEl | undefined): {
  prstGeom?: string;
  adjustValues?: Record<string, number>;
} {
  if (!spPr) return {};
  const pg = childElements(spPr, 'prstGeom')[0];
  if (!pg) return {};
  const prstGeom = getAttrRaw(pg, 'prst') || undefined;
  const avLst = childElements(pg, 'avLst')[0];
  let adjustValues: Record<string, number> | undefined;
  if (avLst) {
    for (const gd of childElements(avLst, 'gd')) {
      const name = getAttrRaw(gd, 'name');
      const fmla = getAttrRaw(gd, 'fmla') || '';
      const m = /^val\s+(-?\d+)/i.exec(fmla.trim());
      if (name && m) {
        if (!adjustValues) adjustValues = {};
        adjustValues[name] = Number(m[1]);
      }
    }
  }
  return { prstGeom, adjustValues };
}

function parseLevelStyle(
  pPrEl: XmlEl | undefined,
  theme: ThemeData,
  clrMap: Record<string, string>,
): LevelStyleProps {
  const out: LevelStyleProps = {};
  if (!pPrEl) return out;
  const algn = getAttrRaw(pPrEl, 'algn');
  if (algn === 'ctr') out.align = 'center';
  else if (algn === 'r') out.align = 'right';
  else if (algn === 'just' || algn === 'dist') out.align = 'justify';
  else if (algn === 'l') out.align = 'left';

  const marL = getNumAttr(pPrEl, 'marL');
  if (marL !== undefined) out.marginLeftPt = Number((marL / 12700).toFixed(2));
  const indent = getNumAttr(pPrEl, 'indent');
  if (indent !== undefined) out.indentPt = Number((indent / 12700).toFixed(2));

  const spcBef = childElements(pPrEl, 'spcBef')[0];
  const spcBefPts = getNumAttr(childElements(spcBef, 'spcPts')[0], 'val');
  if (spcBefPts !== undefined) out.spaceBeforePt = spcBefPts / 100;

  const spcAft = childElements(pPrEl, 'spcAft')[0];
  const spcAftPts = getNumAttr(childElements(spcAft, 'spcPts')[0], 'val');
  if (spcAftPts !== undefined) out.spaceAfterPt = spcAftPts / 100;

  const lnSpc = childElements(pPrEl, 'lnSpc')[0];
  const lnSpcPct = getNumAttr(childElements(lnSpc, 'spcPct')[0], 'val');
  if (lnSpcPct !== undefined && lnSpcPct > 0) out.lineHeight = Number((lnSpcPct / 100000).toFixed(2));

  if (childElements(pPrEl, 'buNone').length > 0) {
    out.buNone = true;
    out.bullet = '';
  } else {
    const buChar = childElements(pPrEl, 'buChar')[0];
    const chAttr = getAttrRaw(buChar, 'char');
    if (chAttr) out.bullet = chAttr;
    const buAuto = childElements(pPrEl, 'buAutoNum')[0];
    if (buAuto) {
      out.buAutoType = getAttrRaw(buAuto, 'type') || 'arabicPeriod';
      out.buStartAt = getNumAttr(buAuto, 'startAt') ?? 1;
    }
  }

  const defRPr = childElements(pPrEl, 'defRPr')[0];
  if (defRPr) {
    const sz = getNumAttr(defRPr, 'sz');
    if (sz !== undefined && sz > 0) out.fontSizePt = sz / 100;
    const bAttr = getAttrRaw(defRPr, 'b');
    if (bAttr === '1' || bAttr === 'true') out.bold = true;
    else if (bAttr === '0' || bAttr === 'false') out.bold = false;
    const iAttr = getAttrRaw(defRPr, 'i');
    if (iAttr === '1' || iAttr === 'true') out.italic = true;
    else if (iAttr === '0' || iAttr === 'false') out.italic = false;
    const solid = childElements(defRPr, 'solidFill')[0];
    const c = resolveColorNode(solid, theme, clrMap);
    if (c) out.colorHex = c.css;
    const ea = getAttrRaw(childElements(defRPr, 'ea')[0], 'typeface');
    const latin = getAttrRaw(childElements(defRPr, 'latin')[0], 'typeface');
    const mapped = mapFontFamily(ea || latin || undefined, theme);
    if (mapped) out.fontFamily = mapped;
  }

  return out;
}

function parseLstStyleMap(
  lstStyleEl: XmlEl | undefined,
  theme: ThemeData,
  clrMap: Record<string, string>,
): Map<number, LevelStyleProps> {
  const map = new Map<number, LevelStyleProps>();
  if (!lstStyleEl) return map;
  for (const ch of childElements(lstStyleEl)) {
    const ln = localNameOf(ch);
    if (ln === 'defPPr') {
      map.set(-1, parseLevelStyle(ch, theme, clrMap));
    } else {
      const m = /^lvl(\d+)pPr$/.exec(ln);
      if (m) {
        map.set(Number(m[1]) - 1, parseLevelStyle(ch, theme, clrMap));
      }
    }
  }
  return map;
}

function mergeLevelStyle(base: LevelStyleProps, over: LevelStyleProps | undefined): LevelStyleProps {
  if (!over) return base;
  const next: LevelStyleProps = { ...base };
  for (const k of Object.keys(over) as Array<keyof LevelStyleProps>) {
    if (over[k] !== undefined) {
      (next as Record<string, unknown>)[k] = over[k];
    }
  }
  return next;
}

function formatAutoBullet(type: string, index1: number): string {
  if (type.startsWith('alphaLc')) {
    return `${String.fromCharCode(97 + ((index1 - 1) % 26))}.`;
  }
  if (type.startsWith('alphaUc')) {
    return `${String.fromCharCode(65 + ((index1 - 1) % 26))}.`;
  }
  if (type.startsWith('roman')) {
    return `${index1}.`;
  }
  return `${index1}.`;
}

function extractBodyPr(txBody: XmlEl | undefined): {
  vAlign?: PptxShapeModel['vAlign'];
  padPt?: [number, number, number, number];
  wrap?: PptxShapeModel['wrap'];
  vert?: PptxShapeModel['vert'];
  fontScale?: number;
} {
  if (!txBody) return {};
  const bodyPr = childElements(txBody, 'bodyPr')[0];
  if (!bodyPr) return {};
  const anchor = getAttrRaw(bodyPr, 'anchor');
  const vAlign: PptxShapeModel['vAlign'] =
    anchor === 'ctr' ? 'middle' : anchor === 'b' ? 'bottom' : anchor === 't' ? 'top' : undefined;

  const emuToPt = (v: number | undefined, defPt: number) => (v !== undefined ? Number((v / 12700).toFixed(2)) : defPt);
  const padPt: [number, number, number, number] = [
    emuToPt(getNumAttr(bodyPr, 'tIns'), 3.6),
    emuToPt(getNumAttr(bodyPr, 'rIns'), 7.2),
    emuToPt(getNumAttr(bodyPr, 'bIns'), 3.6),
    emuToPt(getNumAttr(bodyPr, 'lIns'), 7.2),
  ];

  const wrapAttr = getAttrRaw(bodyPr, 'wrap');
  const wrap: PptxShapeModel['wrap'] = wrapAttr === 'none' ? 'none' : 'square';

  const vertAttr = getAttrRaw(bodyPr, 'vert');
  const vert: PptxShapeModel['vert'] =
    vertAttr === 'eaVert' || vertAttr === 'vert' || vertAttr === 'vert270' ? vertAttr : 'horz';

  const normAutofit = childElements(bodyPr, 'normAutofit')[0];
  const fsRaw = getNumAttr(normAutofit, 'fontScale');
  const fontScale = fsRaw !== undefined && fsRaw > 0 ? Number((fsRaw / 100000).toFixed(3)) : undefined;

  return { vAlign, padPt, wrap, vert, fontScale };
}

function parseRichParagraphs(
  txBody: XmlEl,
  styleMaps: Array<Map<number, LevelStyleProps>>,
  theme: ThemeData,
  clrMap: Record<string, string>,
  fallbackTextColor: string,
  slideNumber: number,
  defaultTitleLike: boolean,
): PptxParagraphModel[] {
  const pEls = childElements(txBody, 'p');
  const parsed: PptxParagraphModel[] = [];
  const autoCounters = new Map<number, number>();

  for (const pEl of pEls) {
    const pPr = childElements(pEl, 'pPr')[0];
    const level = getNumAttr(pPr, 'lvl') ?? 0;

    let levelDefaults: LevelStyleProps = {};
    for (const m of styleMaps) {
      levelDefaults = mergeLevelStyle(levelDefaults, m.get(-1));
      levelDefaults = mergeLevelStyle(levelDefaults, m.get(level));
    }
    const pPrStyle = parseLevelStyle(pPr, theme, clrMap);
    const mergedP = mergeLevelStyle(levelDefaults, pPrStyle);

    let bullet: string | undefined;
    if (!mergedP.buNone) {
      if (mergedP.bullet) {
        bullet = mergedP.bullet;
      } else if (mergedP.buAutoType) {
        const nextNum = (autoCounters.get(level) ?? ((mergedP.buStartAt ?? 1) - 1)) + 1;
        autoCounters.set(level, nextNum);
        bullet = formatAutoBullet(mergedP.buAutoType, nextNum);
      }
    }

    const endParaRPr = childElements(pEl, 'endParaRPr')[0];
    const endSz = getNumAttr(endParaRPr, 'sz');
    const runs: PptxRunModel[] = [];
    const plainParts: string[] = [];

    for (const ch of childElements(pEl)) {
      const cn = localNameOf(ch);
      if (cn === 'br') {
        runs.push({ text: '\n', isBreak: true });
        plainParts.push('\n');
        continue;
      }
      if (cn !== 'r' && cn !== 'fld') continue;
      let txt = childElements(ch, 't')
        .map((t) => t.textContent || '')
        .join('');
      if (cn === 'fld' && getAttrRaw(ch, 'type') === 'slidenum') {
        txt = txt || String(slideNumber);
      }
      if (!txt) continue;

      const rPr = childElements(ch, 'rPr')[0];
      const szRaw = getNumAttr(rPr, 'sz');
      const fontSizePt =
        szRaw !== undefined && szRaw > 0
          ? szRaw / 100
          : mergedP.fontSizePt ?? (endSz && endSz > 0 ? endSz / 100 : defaultTitleLike ? 32 : 18);

      const bAttr = getAttrRaw(rPr, 'b');
      const bold =
        bAttr === '1' || bAttr === 'true'
          ? true
          : bAttr === '0' || bAttr === 'false'
            ? false
            : mergedP.bold ?? defaultTitleLike;

      const iAttr = getAttrRaw(rPr, 'i');
      const italic =
        iAttr === '1' || iAttr === 'true'
          ? true
          : iAttr === '0' || iAttr === 'false'
            ? false
            : mergedP.italic ?? false;

      const uAttr = getAttrRaw(rPr, 'u');
      const underline = Boolean(uAttr && uAttr !== 'none');

      const strikeAttr = getAttrRaw(rPr, 'strike');
      const strike = Boolean(strikeAttr && strikeAttr !== 'noStrike');

      const baseline = getNumAttr(rPr, 'baseline');

      const rSolid = childElements(rPr, 'solidFill')[0];
      const rColor = resolveColorNode(rSolid, theme, clrMap);
      const colorHex = rColor?.css || mergedP.colorHex || fallbackTextColor;

      const ea = getAttrRaw(childElements(rPr, 'ea')[0], 'typeface');
      const latin = getAttrRaw(childElements(rPr, 'latin')[0], 'typeface');
      const fontFamily = mapFontFamily(ea || latin || undefined, theme) || mergedP.fontFamily;

      runs.push({
        text: txt,
        fontSizePt,
        bold,
        italic,
        underline,
        strike,
        colorHex,
        fontFamily,
        baseline,
      });
      plainParts.push(txt);
    }

    const fullText = plainParts.join('');
    const firstNonBreak = runs.find((r) => !r.isBreak);
    const paraFontSizePt =
      firstNonBreak?.fontSizePt ??
      mergedP.fontSizePt ??
      (endSz && endSz > 0 ? endSz / 100 : defaultTitleLike ? 32 : 18);

    parsed.push({
      text: fullText,
      align: mergedP.align ?? 'left',
      fontSizePt: paraFontSizePt,
      bold: firstNonBreak?.bold ?? mergedP.bold ?? defaultTitleLike,
      colorHex: firstNonBreak?.colorHex ?? mergedP.colorHex ?? fallbackTextColor,
      runs,
      level,
      bullet: fullText.trim() ? bullet : undefined,
      spaceBeforePt: mergedP.spaceBeforePt,
      spaceAfterPt: mergedP.spaceAfterPt,
      lineHeight: mergedP.lineHeight,
      marginLeftPt: mergedP.marginLeftPt,
      indentPt: mergedP.indentPt,
    });
  }

  // Trim trailing empty paragraphs, keep internal spacer paragraphs when followed by non-empty content
  while (parsed.length > 0 && !parsed[parsed.length - 1].text.trim()) {
    parsed.pop();
  }
  return parsed;
}

function collectPlaceholderMap(doc: XmlDoc | null, sourcePart: string): {
  byIdx: Map<string, PlaceholderDef>;
  byType: Map<string, PlaceholderDef>;
} {
  const byIdx = new Map<string, PlaceholderDef>();
  const byType = new Map<string, PlaceholderDef>();
  if (!doc) return { byIdx, byType };
  for (const sp of descendantsByLocalName(doc, 'sp')) {
    const ph = descendantsByLocalName(sp, 'ph')[0];
    if (!ph) continue;
    const type = getAttrRaw(ph, 'type') || '';
    const idx = getAttrRaw(ph, 'idx') ?? undefined;
    const def: PlaceholderDef = { type, idx, spEl: sp, sourcePart };
    if (idx !== undefined && !byIdx.has(idx)) byIdx.set(idx, def);
    if (type && !byType.has(type)) byType.set(type, def);
  }
  return { byIdx, byType };
}

function findMatchingPlaceholder(
  phType: string,
  phIdx: string | undefined,
  map: { byIdx: Map<string, PlaceholderDef>; byType: Map<string, PlaceholderDef> },
): PlaceholderDef | undefined {
  if (phIdx !== undefined && map.byIdx.has(phIdx)) {
    return map.byIdx.get(phIdx);
  }
  if (phType && map.byType.has(phType)) {
    return map.byType.get(phType);
  }
  if (phType === 'ctrTitle' && map.byType.has('title')) return map.byType.get('title');
  if (phType === 'subTitle' && map.byType.has('body')) return map.byType.get('body');
  if (!phType && phIdx !== undefined && map.byType.has('body')) return map.byType.get('body');
  return undefined;
}

function pickAlternateContentBranch(altEl: XmlEl): XmlEl | null {
  const choice = childElements(altEl, 'Choice')[0];
  const fallback = childElements(altEl, 'Fallback')[0];
  const hasUnsupportedMathOrChart = (el: XmlEl | undefined): boolean => {
    if (!el) return false;
    return (
      descendantsByLocalName(el, 'm').length > 0 ||
      descendantsByLocalName(el, 'oMath').length > 0 ||
      descendantsByLocalName(el, 'chart').length > 0
    );
  };
  const hasRenderable = (el: XmlEl | undefined): boolean => {
    if (!el) return false;
    for (const ch of childElements(el)) {
      const ln = localNameOf(ch);
      if (ln === 'sp' || ln === 'pic' || ln === 'cxnSp' || ln === 'grpSp' || ln === 'graphicFrame') return true;
    }
    return false;
  };
  if (choice && hasUnsupportedMathOrChart(choice) && fallback && hasRenderable(fallback)) {
    return fallback;
  }
  if (choice && hasRenderable(choice)) return choice;
  if (fallback && hasRenderable(fallback)) return fallback;
  return choice || fallback || null;
}

function isSlidePlaceholderSkipCandidate(phType: string): boolean {
  return phType === 'sldNum' || phType === 'dt' || phType === 'ftr' || phType === 'hdr';
}

export async function renderPptxBuffer(
  buf: Buffer,
  options: { includeMedia?: boolean } = {},
): Promise<PptxRenderResult> {
  const includeMedia = options.includeMedia !== false;
  const [JSZip, { DOMParser }] = await Promise.all([getJSZip(), getXmlDom()]);
  const zip = await JSZip.loadAsync(buf);
  const parser = new DOMParser();

  const xmlCache = new Map<string, XmlDoc | null>();
  const relsCache = new Map<string, Map<string, RelEntry>>();

  const getXml = async (partPath: string): Promise<XmlDoc | null> => {
    const key = path.posix.normalize(partPath.replace(/^\/+/, ''));
    if (xmlCache.has(key)) return xmlCache.get(key)!;
    const f = zip.file(key);
    if (!f) {
      xmlCache.set(key, null);
      return null;
    }
    const doc = parser.parseFromString(await f.async('string'), 'text/xml');
    xmlCache.set(key, doc);
    return doc;
  };

  const getRels = async (partPath: string): Promise<Map<string, RelEntry>> => {
    const relKey = relsPathForPart(partPath);
    if (relsCache.has(relKey)) return relsCache.get(relKey)!;
    const map = new Map<string, RelEntry>();
    const doc = await getXml(relKey);
    if (doc) {
      for (const rel of descendantsByLocalName(doc, 'Relationship')) {
        const id = getAttrRaw(rel, 'Id');
        const target = getAttrRaw(rel, 'Target');
        const type = getAttrRaw(rel, 'Type') || '';
        const mode = (getAttrRaw(rel, 'TargetMode') || '').toLowerCase();
        if (id && target) {
          const external = mode === 'external' || /^(?:https?:|mailto:)/i.test(target);
          map.set(id, {
            id,
            type,
            target,
            resolvedPath: external ? target : resolveZipTarget(partPath, target),
            external,
          });
        }
      }
    }
    relsCache.set(relKey, map);
    return map;
  };

  let slideWidthEmu = 12192000;
  let slideHeightEmu = 6858000;
  const presPath = 'ppt/presentation.xml';
  const presDoc = await getXml(presPath);
  const presRels = await getRels(presPath);
  const orderedSlidePaths: string[] = [];

  if (presDoc) {
    const sldSz = descendantsByLocalName(presDoc, 'sldSz')[0];
    if (sldSz) {
      slideWidthEmu = getNumAttr(sldSz, 'cx') || slideWidthEmu;
      slideHeightEmu = getNumAttr(sldSz, 'cy') || slideHeightEmu;
    }
    const sldIdLst = descendantsByLocalName(presDoc, 'sldIdLst')[0];
    if (sldIdLst) {
      for (const sldId of childElements(sldIdLst, 'sldId')) {
        const rId = getAttrRaw(sldId, 'r:id');
        const rel = rId ? presRels.get(rId) : undefined;
        if (rel && !rel.external && zip.file(rel.resolvedPath)) {
          orderedSlidePaths.push(rel.resolvedPath);
        }
      }
    }
  }

  if (orderedSlidePaths.length === 0) {
    const fallbackPaths = Object.keys(zip.files)
      .filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
      .sort((a, b) => {
        const na = Number(/slide(\d+)\.xml/i.exec(a)?.[1] || 0);
        const nb = Number(/slide(\d+)\.xml/i.exec(b)?.[1] || 0);
        return na - nb;
      });
    orderedSlidePaths.push(...fallbackPaths);
  }

  const widthPt = Math.round(slideWidthEmu / 12700);
  const heightPt = Math.round(slideHeightEmu / 12700);
  const mediaMap: Record<string, string> = {};
  const remainingMediaBudget = { value: INLINE_MEDIA_BUDGET_BYTES };
  const slides: PptxSlideModel[] = [];

  for (let i = 0; i < orderedSlidePaths.length; i++) {
    const slideNumber = i + 1;
    const slidePath = orderedSlidePaths[i];
    const slideDoc = await getXml(slidePath);
    if (!slideDoc) continue;
    const slideRels = await getRels(slidePath);

    let layoutPath = '';
    for (const rel of slideRels.values()) {
      if (rel.type.endsWith('/slideLayout') && !rel.external) {
        layoutPath = rel.resolvedPath;
        break;
      }
    }
    const layoutDoc = layoutPath ? await getXml(layoutPath) : null;
    const layoutRels = layoutPath ? await getRels(layoutPath) : new Map<string, RelEntry>();

    let masterPath = '';
    for (const rel of layoutRels.values()) {
      if (rel.type.endsWith('/slideMaster') && !rel.external) {
        masterPath = rel.resolvedPath;
        break;
      }
    }
    const masterDoc = masterPath ? await getXml(masterPath) : null;
    const masterRels = masterPath ? await getRels(masterPath) : new Map<string, RelEntry>();

    let themePath = 'ppt/theme/theme1.xml';
    for (const rel of masterRels.values()) {
      if (rel.type.endsWith('/theme') && !rel.external) {
        themePath = rel.resolvedPath;
        break;
      }
    }
    const theme = parseThemeDoc(await getXml(themePath));

    let clrMap = { ...DEFAULT_CLR_MAP };
    clrMap = applyClrMapOverrides(clrMap, masterDoc);
    clrMap = applyClrMapOverrides(clrMap, layoutDoc);
    clrMap = applyClrMapOverrides(clrMap, slideDoc);

    const masterPh = collectPlaceholderMap(masterDoc, masterPath);
    const layoutPh = collectPlaceholderMap(layoutDoc, layoutPath);

    const txStylesEl = masterDoc ? descendantsByLocalName(masterDoc, 'txStyles')[0] : undefined;
    const masterTxStyles = {
      title: parseLstStyleMap(childElements(txStylesEl, 'titleStyle')[0], theme, clrMap),
      body: parseLstStyleMap(childElements(txStylesEl, 'bodyStyle')[0], theme, clrMap),
      other: parseLstStyleMap(childElements(txStylesEl, 'otherStyle')[0], theme, clrMap),
    };

    // Resolve background (slide -> layout -> master)
    let backgroundCss: string | undefined;
    let backgroundMediaPath: string | undefined;
    let bgIsDark = false;
    const bgSources: Array<{ doc: XmlDoc | null; rels: Map<string, RelEntry> }> = [
      { doc: slideDoc, rels: slideRels },
      { doc: layoutDoc, rels: layoutRels },
      { doc: masterDoc, rels: masterRels },
    ];
    for (const src of bgSources) {
      if (!src.doc) continue;
      const cSld = childElements(src.doc.documentElement, 'cSld')[0];
      const bgEl = cSld ? childElements(cSld, 'bg')[0] : undefined;
      if (!bgEl) continue;
      const bgPr = childElements(bgEl, 'bgPr')[0];
      const bgRef = childElements(bgEl, 'bgRef')[0];
      if (bgPr) {
        const bgFill = await resolveFillFromElement(
          bgPr,
          undefined,
          theme,
          clrMap,
          src.rels,
          zip,
          includeMedia,
          mediaMap,
          remainingMediaBudget,
        );
        if (bgFill && bgFill.kind !== 'none') {
          backgroundCss = bgFill.fillCss;
          backgroundMediaPath = bgFill.mediaPath;
          bgIsDark = isDarkColorHex(bgFill.fillHex);
          break;
        }
      } else if (bgRef) {
        const idx = getNumAttr(bgRef, 'idx') ?? 1001;
        const phClr = resolveColorNode(bgRef, theme, clrMap);
        const tpl =
          idx >= 1001
            ? theme.bgFillStyles[Math.min(theme.bgFillStyles.length - 1, idx - 1001)]
            : theme.fillStyles[Math.min(theme.fillStyles.length - 1, idx - 1)];
        if (tpl && localNameOf(tpl) === 'solidFill' && phClr) {
          backgroundCss = phClr.css;
          bgIsDark = isDarkColorHex(phClr.hex);
          break;
        }
        if (phClr) {
          backgroundCss = phClr.css;
          bgIsDark = isDarkColorHex(phClr.hex);
          break;
        }
      }
    }

    const shapes: PptxShapeModel[] = [];
    const plainLines: string[] = [];
    let title = '';
    let shapeSeq = 0;

    const processShape = async (
      sp: XmlEl,
      groupStack: GroupTransform[],
      partRels: Map<string, RelEntry>,
      isMasterOrLayout: boolean,
    ) => {
      const nvSpPr = childElements(sp, 'nvSpPr')[0];
      const nvPr = nvSpPr ? childElements(nvSpPr, 'nvPr')[0] : undefined;
      const ph = nvPr ? childElements(nvPr, 'ph')[0] : undefined;
      if (isMasterOrLayout && ph) return; // Placeholder templates belong to slides, not background chrome

      const phType = ph ? getAttrRaw(ph, 'type') || '' : '';
      const phIdx = ph ? getAttrRaw(ph, 'idx') ?? undefined : undefined;
      const layDef = ph ? findMatchingPlaceholder(phType, phIdx, layoutPh) : undefined;
      const masDef = ph ? findMatchingPlaceholder(phType, phIdx, masterPh) : undefined;

      const spPr = childElements(sp, 'spPr')[0];
      const styleEl = childElements(sp, 'style')[0];
      const laySpPr = layDef ? childElements(layDef.spEl, 'spPr')[0] : undefined;
      const layStyle = layDef ? childElements(layDef.spEl, 'style')[0] : undefined;
      const masSpPr = masDef ? childElements(masDef.spEl, 'spPr')[0] : undefined;
      const masStyle = masDef ? childElements(masDef.spEl, 'style')[0] : undefined;

      const rawXfrm = extractDirectXfrm(spPr) || extractDirectXfrm(laySpPr) || extractDirectXfrm(masSpPr);
      if (!rawXfrm || rawXfrm.cx === undefined || rawXfrm.cy === undefined) return;
      const box = applyGroupStack(rawXfrm, groupStack, slideWidthEmu, slideHeightEmu);

      let fill = await resolveFillFromElement(
        spPr,
        styleEl,
        theme,
        clrMap,
        partRels,
        zip,
        includeMedia,
        mediaMap,
        remainingMediaBudget,
      );
      if (!fill && layDef) {
        const layRels = await getRels(layDef.sourcePart);
        fill = await resolveFillFromElement(
          laySpPr,
          layStyle,
          theme,
          clrMap,
          layRels,
          zip,
          includeMedia,
          mediaMap,
          remainingMediaBudget,
        );
      }
      if (!fill && masDef) {
        const masRels = await getRels(masDef.sourcePart);
        fill = await resolveFillFromElement(
          masSpPr,
          masStyle,
          theme,
          clrMap,
          masRels,
          zip,
          includeMedia,
          mediaMap,
          remainingMediaBudget,
        );
      }

      const stroke =
        resolveStrokeFromElement(spPr, styleEl, theme, clrMap) ||
        resolveStrokeFromElement(laySpPr, layStyle, theme, clrMap) ||
        resolveStrokeFromElement(masSpPr, masStyle, theme, clrMap);

      const cust = parseCustomGeom(spPr) || parseCustomGeom(laySpPr) || parseCustomGeom(masSpPr);
      const prst = parsePrstGeom(spPr);
      const fallbackPrst = !prst.prstGeom ? parsePrstGeom(laySpPr) : prst;
      const prstGeom = prst.prstGeom || fallbackPrst.prstGeom || (ph ? 'rect' : undefined);
      const adjustValues = prst.adjustValues || fallbackPrst.adjustValues;

      const txBody = childElements(sp, 'txBody')[0];
      const effectiveType = phType || layDef?.type || masDef?.type || '';
      const isTitleLike = effectiveType === 'title' || effectiveType === 'ctrTitle';
      const isBodyLike =
        effectiveType === 'body' || effectiveType === 'subTitle' || effectiveType === 'obj';

      let paragraphs: PptxParagraphModel[] = [];
      let bodyProps: ReturnType<typeof extractBodyPr> = {};

      if (txBody) {
        bodyProps = {
          ...extractBodyPr(masDef ? childElements(masDef.spEl, 'txBody')[0] : undefined),
          ...extractBodyPr(layDef ? childElements(layDef.spEl, 'txBody')[0] : undefined),
          ...extractBodyPr(txBody),
        };
        const styleMaps: Array<Map<number, LevelStyleProps>> = [];
        if (isTitleLike) styleMaps.push(masterTxStyles.title);
        else if (isBodyLike) styleMaps.push(masterTxStyles.body);
        else styleMaps.push(masterTxStyles.other);

        if (masDef) {
          styleMaps.push(
            parseLstStyleMap(
              childElements(childElements(masDef.spEl, 'txBody')[0], 'lstStyle')[0],
              theme,
              clrMap,
            ),
          );
        }
        if (layDef) {
          styleMaps.push(
            parseLstStyleMap(
              childElements(childElements(layDef.spEl, 'txBody')[0], 'lstStyle')[0],
              theme,
              clrMap,
            ),
          );
        }
        styleMaps.push(parseLstStyleMap(childElements(txBody, 'lstStyle')[0], theme, clrMap));

        // FontRef color fallback from <p:style>
        const fontRefEl = styleEl
          ? childElements(styleEl, 'fontRef')[0]
          : layStyle
            ? childElements(layStyle, 'fontRef')[0]
            : undefined;
        const fontRefColor = resolveColorNode(fontRefEl, theme, clrMap);
        const shapeHasDarkFill =
          fill && fill.kind !== 'none' && (fill.fillOpacity ?? 1) >= 0.35
            ? isDarkColorHex(fill.fillHex)
            : bgIsDark;
        const fallbackTextColor =
          fontRefColor?.css || (shapeHasDarkFill ? '#ffffff' : '#111827');

        paragraphs = parseRichParagraphs(
          txBody,
          styleMaps,
          theme,
          clrMap,
          fallbackTextColor,
          slideNumber,
          isTitleLike,
        );
      }

      const hasVisibleFill = Boolean(fill && fill.kind !== 'none' && (fill.fillCss || fill.mediaPath));
      const hasVisibleStroke = Boolean(stroke && stroke.kind !== 'none' && stroke.color);
      const hasText = paragraphs.some((p) => p.text.trim().length > 0);

      if (isSlidePlaceholderSkipCandidate(effectiveType) && !hasText && !hasVisibleFill && !hasVisibleStroke) {
        return;
      }
      if (!hasText && !hasVisibleFill && !hasVisibleStroke && !cust) {
        return;
      }
      if (isMasterOrLayout && !hasText && !hasVisibleFill && !hasVisibleStroke && !cust) {
        return;
      }

      if (hasText && !isMasterOrLayout) {
        for (const p of paragraphs) {
          if (p.text.trim()) {
            plainLines.push(p.text.trim());
            if (!title && (isTitleLike || plainLines.length === 1)) {
              title = p.text.trim();
            }
          }
        }
      }

      shapeSeq += 1;
      const isLinePrst = prstGeom === 'line' || prstGeom === 'straightConnector1' || prstGeom?.includes('Connector');
      shapes.push({
        id: `${isMasterOrLayout ? 'bg-' : ''}sp-${shapeSeq}`,
        kind: isLinePrst ? 'connector' : hasText ? 'text' : 'shape',
        ...box,
        ...(hasVisibleFill
          ? {
              fillCss: fill!.fillCss,
              fillHex: fill!.fillHex,
              fillGradient: fill!.fillGradient,
              fillOpacity: fill!.fillOpacity,
              ...(fill!.mediaPath ? { mediaPath: fill!.mediaPath } : {}),
            }
          : {}),
        ...(hasVisibleStroke
          ? {
              strokeColor: stroke!.color,
              strokeWidthPt: stroke!.widthPt,
              strokeDash: stroke!.dash,
              headEnd: stroke!.headEnd,
              tailEnd: stroke!.tailEnd,
            }
          : {}),
        ...(prstGeom ? { prstGeom } : {}),
        ...(adjustValues ? { adjustValues } : {}),
        ...(cust ? { svgPath: cust.svgPath, svgViewBox: cust.svgViewBox } : {}),
        ...(hasText ? { paragraphs, ...bodyProps } : {}),
      });
    };

    const processConnector = (cxn: XmlEl, groupStack: GroupTransform[], isMasterOrLayout: boolean) => {
      const spPr = childElements(cxn, 'spPr')[0];
      const styleEl = childElements(cxn, 'style')[0];
      const rawXfrm = extractDirectXfrm(spPr);
      if (!rawXfrm || rawXfrm.cx === undefined || rawXfrm.cy === undefined) return;
      const box = applyGroupStack(rawXfrm, groupStack, slideWidthEmu, slideHeightEmu);
      const stroke = resolveStrokeFromElement(spPr, styleEl, theme, clrMap);
      const cust = parseCustomGeom(spPr);
      const prst = parsePrstGeom(spPr);
      const finalStroke =
        stroke && stroke.kind !== 'none'
          ? stroke
          : !stroke
            ? { kind: 'solid' as const, color: bgIsDark ? '#e2e8f0' : '#334155', widthPt: 1 }
            : undefined;
      if (!finalStroke) return;

      shapeSeq += 1;
      shapes.push({
        id: `${isMasterOrLayout ? 'bg-' : ''}cxn-${shapeSeq}`,
        kind: 'connector',
        ...box,
        strokeColor: finalStroke.color,
        strokeWidthPt: finalStroke.widthPt,
        strokeDash: finalStroke.dash,
        headEnd: finalStroke.headEnd ?? 'none',
        tailEnd: finalStroke.tailEnd ?? 'none',
        prstGeom: prst.prstGeom || 'straightConnector1',
        ...(prst.adjustValues ? { adjustValues: prst.adjustValues } : {}),
        ...(cust ? { svgPath: cust.svgPath, svgViewBox: cust.svgViewBox } : {}),
      });
    };

    const processPic = async (
      pic: XmlEl,
      groupStack: GroupTransform[],
      partRels: Map<string, RelEntry>,
      isMasterOrLayout: boolean,
    ) => {
      const blipFill = childElements(pic, 'blipFill')[0];
      const blip = blipFill ? childElements(blipFill, 'blip')[0] : descendantsByLocalName(pic, 'blip')[0];
      const embedId = getAttrRaw(blip, 'r:embed', 'embed');
      const rel = embedId ? partRels.get(embedId) : undefined;
      if (!rel || rel.external || !rel.resolvedPath) return;

      const spPr = childElements(pic, 'spPr')[0];
      const styleEl = childElements(pic, 'style')[0];
      const rawXfrm = extractDirectXfrm(spPr);
      if (!rawXfrm || rawXfrm.cx === undefined || rawXfrm.cy === undefined) return;
      const box = applyGroupStack(rawXfrm, groupStack, slideWidthEmu, slideHeightEmu);

      const loaded = await loadMediaDataUri(zip, rel.resolvedPath, includeMedia, mediaMap, remainingMediaBudget);
      if (!loaded.mediaPath) return;

      const srcRect = blipFill ? childElements(blipFill, 'srcRect')[0] : undefined;
      let cropPct: [number, number, number, number] | undefined;
      if (srcRect) {
        const l = (getNumAttr(srcRect, 'l') ?? 0) / 1000;
        const t = (getNumAttr(srcRect, 't') ?? 0) / 1000;
        const r = (getNumAttr(srcRect, 'r') ?? 0) / 1000;
        const b = (getNumAttr(srcRect, 'b') ?? 0) / 1000;
        if (l || t || r || b) {
          cropPct = [t, r, b, l];
        }
      }

      const stroke = resolveStrokeFromElement(spPr, styleEl, theme, clrMap);
      shapeSeq += 1;
      shapes.push({
        id: `${isMasterOrLayout ? 'bg-' : ''}pic-${shapeSeq}`,
        kind: 'image',
        ...box,
        mediaPath: loaded.mediaPath,
        ...(loaded.inlineUri ? { imageDataUri: loaded.inlineUri } : {}),
        ...(cropPct ? { cropPct } : {}),
        ...(stroke && stroke.kind === 'solid'
          ? { strokeColor: stroke.color, strokeWidthPt: stroke.widthPt, strokeDash: stroke.dash }
          : {}),
      });
    };

    const diagramDrawingQueue = [...slideRels.values()]
      .filter((r) => r.type.endsWith('/diagramDrawing') && !r.external)
      .map((r) => r.resolvedPath);
    let diagramIdx = 0;

    const processGraphicFrame = async (
      gf: XmlEl,
      groupStack: GroupTransform[],
      partRels: Map<string, RelEntry>,
      isMasterOrLayout: boolean,
    ) => {
      const rawXfrm = extractDirectXfrm(gf);
      if (!rawXfrm || rawXfrm.cx === undefined || rawXfrm.cy === undefined) return;
      const graphicData = descendantsByLocalName(gf, 'graphicData')[0];
      const uri = getAttrRaw(graphicData, 'uri') || '';

      // 1) Table
      const tbl = descendantsByLocalName(gf, 'tbl')[0];
      if (tbl) {
        const box = applyGroupStack(rawXfrm, groupStack, slideWidthEmu, slideHeightEmu);
        const tblGrid = childElements(tbl, 'tblGrid')[0];
        const colWidthsRaw = tblGrid ? childElements(tblGrid, 'gridCol').map((c) => getNumAttr(c, 'w') ?? 0) : [];
        const totalColW = colWidthsRaw.reduce((a, b) => a + b, 0);
        const tableColWidthsPct =
          totalColW > 0 ? colWidthsRaw.map((w) => Number(((w / totalColW) * 100).toFixed(2))) : undefined;

        const tableRows: string[][] = [];
        const tableCells: PptxTableCellModel[][] = [];
        const tableRowHeightsPt: number[] = [];

        for (const tr of childElements(tbl, 'tr')) {
          const hEmu = getNumAttr(tr, 'h');
          tableRowHeightsPt.push(hEmu !== undefined ? Number((hEmu / 12700).toFixed(1)) : 24);
          const rowStrings: string[] = [];
          const rowCells: PptxTableCellModel[] = [];

          for (const tc of childElements(tr, 'tc')) {
            const txBody = childElements(tc, 'txBody')[0];
            const tcPr = childElements(tc, 'tcPr')[0];
            const fill = await resolveFillFromElement(
              tcPr,
              undefined,
              theme,
              clrMap,
              partRels,
              zip,
              false,
              mediaMap,
              remainingMediaBudget,
            );
            const anchor = tcPr ? getAttrRaw(tcPr, 'anchor') : null;
            const vAlign: PptxTableCellModel['vAlign'] =
              anchor === 'ctr' ? 'middle' : anchor === 'b' ? 'bottom' : 'top';

            const cellDark = fill && fill.kind === 'solid' ? isDarkColorHex(fill.fillHex) : false;
            const paragraphs = txBody
              ? parseRichParagraphs(
                  txBody,
                  [masterTxStyles.other],
                  theme,
                  clrMap,
                  cellDark ? '#ffffff' : '#111827',
                  slideNumber,
                  false,
                )
              : [];
            const txt = paragraphs.map((p) => p.text).join('\n').trim();
            rowStrings.push(txt);
            if (txt) plainLines.push(txt);

            const colSpan = getNumAttr(tc, 'gridSpan');
            const rowSpan = getNumAttr(tc, 'rowSpan');
            const hMerge = getAttrRaw(tc, 'hMerge') === '1';
            const vMerge = getAttrRaw(tc, 'vMerge') === '1';
            if (hMerge || vMerge) continue;

            rowCells.push({
              text: txt,
              paragraphs: paragraphs.length ? paragraphs : undefined,
              ...(colSpan && colSpan > 1 ? { colSpan } : {}),
              ...(rowSpan && rowSpan > 1 ? { rowSpan } : {}),
              ...(fill && fill.kind !== 'none' && fill.fillCss ? { fillCss: fill.fillCss } : {}),
              vAlign,
            });
          }
          tableRows.push(rowStrings);
          tableCells.push(rowCells);
        }

        if (tableRows.length) {
          shapeSeq += 1;
          shapes.push({
            id: `${isMasterOrLayout ? 'bg-' : ''}tbl-${shapeSeq}`,
            kind: 'table',
            ...box,
            tableRows,
            tableColWidthsPct,
            tableRowHeightsPt,
            tableCells,
          });
        }
        return;
      }

      // 2) SmartArt Diagram
      if (uri.includes('diagram')) {
        let drawingPath = '';
        const relIdsEl = descendantsByLocalName(gf, 'relIds')[0];
        const dmId = relIdsEl ? getAttrRaw(relIdsEl, 'r:dm', 'dm') : null;
        const dmRel = dmId ? partRels.get(dmId) : undefined;
        let dataDoc: XmlDoc | null = null;

        if (dmRel && !dmRel.external && dmRel.resolvedPath) {
          dataDoc = await getXml(dmRel.resolvedPath);
          if (dataDoc) {
            const extEl = descendantsByLocalName(dataDoc, 'dataModelExt')[0];
            const drawRid = getAttrRaw(extEl, 'relId');
            const drawRel = drawRid ? partRels.get(drawRid) : undefined;
            if (drawRel && !drawRel.external && zip.file(drawRel.resolvedPath)) {
              drawingPath = drawRel.resolvedPath;
            }
          }
        }
        if (!drawingPath && diagramIdx < diagramDrawingQueue.length) {
          drawingPath = diagramDrawingQueue[diagramIdx++];
        }

        if (drawingPath) {
          const drawingDoc = await getXml(drawingPath);
          const drawingRels = await getRels(drawingPath);
          const spTree = drawingDoc ? descendantsByLocalName(drawingDoc, 'spTree')[0] : undefined;
          if (spTree && rawXfrm.cx > 0 && rawXfrm.cy > 0) {
            const dgmGrp: GroupTransform = {
              gx: rawXfrm.x ?? 0,
              gy: rawXfrm.y ?? 0,
              gcx: rawXfrm.cx,
              gcy: rawXfrm.cy,
              chx: 0,
              chy: 0,
              chcx: rawXfrm.cx,
              chcy: rawXfrm.cy,
              rotDeg: rawXfrm.rotDeg,
              flipH: rawXfrm.flipH,
              flipV: rawXfrm.flipV,
            };
            const dgmStack = [...groupStack, dgmGrp];
            const spTreeGrp = extractDirectXfrm(childElements(spTree, 'grpSpPr')[0]);
            if (
              spTreeGrp &&
              spTreeGrp.cx &&
              spTreeGrp.cy &&
              spTreeGrp.chcx &&
              spTreeGrp.chcy &&
              spTreeGrp.cx > 0 &&
              spTreeGrp.cy > 0 &&
              spTreeGrp.chcx > 0 &&
              spTreeGrp.chcy > 0
            ) {
              dgmStack.push({
                gx: spTreeGrp.x ?? 0,
                gy: spTreeGrp.y ?? 0,
                gcx: spTreeGrp.cx,
                gcy: spTreeGrp.cy,
                chx: spTreeGrp.chx ?? 0,
                chy: spTreeGrp.chy ?? 0,
                chcx: spTreeGrp.chcx,
                chcy: spTreeGrp.chcy,
                rotDeg: spTreeGrp.rotDeg,
                flipH: spTreeGrp.flipH,
                flipV: spTreeGrp.flipV,
              });
            }
            await walkTree(spTree, dgmStack, drawingRels, isMasterOrLayout);
            return;
          }
        }

        // Fallback: extract text items from SmartArt data*.xml
        if (dataDoc) {
          const texts: string[] = [];
          for (const ptEl of descendantsByLocalName(dataDoc, 'pt')) {
            const t = descendantsByLocalName(ptEl, 't')
              .map((n) => n.textContent || '')
              .join('')
              .trim();
            if (t && !texts.includes(t)) texts.push(t);
          }
          if (texts.length) {
            const box = applyGroupStack(rawXfrm, groupStack, slideWidthEmu, slideHeightEmu);
            shapeSeq += 1;
            for (const t of texts) plainLines.push(t);
            shapes.push({
              id: `dgm-${shapeSeq}`,
              kind: 'text',
              ...box,
              fillCss: 'rgba(241, 245, 249, 0.85)',
              strokeColor: '#cbd5e1',
              strokeWidthPt: 1,
              prstGeom: 'roundRect',
              paragraphs: texts.map((text) => ({
                text,
                align: 'left',
                fontSizePt: 14,
                colorHex: '#1e293b',
                runs: [{ text, fontSizePt: 14, colorHex: '#1e293b' }],
              })),
            });
          }
        }
      }
    };

    const walkTree = async (
      containerEl: XmlEl,
      groupStack: GroupTransform[],
      partRels: Map<string, RelEntry>,
      isMasterOrLayout: boolean,
    ): Promise<void> => {
      for (const ch of childElements(containerEl)) {
        const tag = localNameOf(ch);
        if (tag === 'AlternateContent') {
          const picked = pickAlternateContentBranch(ch);
          if (picked) {
            await walkTree(picked, groupStack, partRels, isMasterOrLayout);
          }
        } else if (tag === 'grpSp') {
          const grpSpPr = childElements(ch, 'grpSpPr')[0];
          const gx = extractDirectXfrm(grpSpPr);
          const nextStack =
            gx && gx.cx && gx.cy && gx.chcx && gx.chcy && gx.cx > 0 && gx.cy > 0 && gx.chcx > 0 && gx.chcy > 0
              ? [
                  ...groupStack,
                  {
                    gx: gx.x ?? 0,
                    gy: gx.y ?? 0,
                    gcx: gx.cx,
                    gcy: gx.cy,
                    chx: gx.chx ?? 0,
                    chy: gx.chy ?? 0,
                    chcx: gx.chcx,
                    chcy: gx.chcy,
                    rotDeg: gx.rotDeg,
                    flipH: gx.flipH,
                    flipV: gx.flipV,
                  },
                ]
              : groupStack;
          await walkTree(ch, nextStack, partRels, isMasterOrLayout);
        } else if (tag === 'sp') {
          await processShape(ch, groupStack, partRels, isMasterOrLayout);
        } else if (tag === 'cxnSp') {
          processConnector(ch, groupStack, isMasterOrLayout);
        } else if (tag === 'pic') {
          await processPic(ch, groupStack, partRels, isMasterOrLayout);
        } else if (tag === 'graphicFrame') {
          await processGraphicFrame(ch, groupStack, partRels, isMasterOrLayout);
        }
      }
    };

    // Walk master & layout non-placeholder shapes when showMasterSp !== "0"
    const slideShowMaster = getAttrRaw(slideDoc.documentElement, 'showMasterSp') !== '0';
    const layoutShowMaster = layoutDoc ? getAttrRaw(layoutDoc.documentElement, 'showMasterSp') !== '0' : true;
    if (slideShowMaster) {
      if (masterDoc && layoutShowMaster) {
        const mTree = descendantsByLocalName(masterDoc, 'spTree')[0];
        if (mTree) await walkTree(mTree, [], masterRels, true);
      }
      if (layoutDoc) {
        const lTree = descendantsByLocalName(layoutDoc, 'spTree')[0];
        if (lTree) await walkTree(lTree, [], layoutRels, true);
      }
    }

    const slideTree = descendantsByLocalName(slideDoc, 'spTree')[0];
    if (slideTree) {
      await walkTree(slideTree, [], slideRels, false);
    }

    slides.push({
      slideNumber,
      title: title || `Slide ${slideNumber}`,
      widthPt,
      heightPt,
      shapes,
      plainText: plainLines.join('\n'),
      ...(backgroundCss ? { backgroundCss } : {}),
      ...(backgroundMediaPath ? { backgroundMediaPath } : {}),
    });
  }

  return {
    slideCount: slides.length,
    widthPt,
    heightPt,
    slides,
    ...(Object.keys(mediaMap).length > 0 ? { mediaMap } : {}),
  };
}

export async function readPptxMediaAsset(
  buf: Buffer,
  mediaPath: string,
  offset = 0,
  length = MAX_CHUNK_BYTES,
): Promise<{
  base64: string;
  mime: string;
  offset: number;
  bytesRead: number;
  totalSize: number;
  eof: boolean;
}> {
  const normalized = path.posix.normalize(String(mediaPath || '').replace(/\\/g, '/').replace(/^\/+/, ''));
  if (!normalized || normalized.startsWith('..') || !/^ppt\/media\/.+/i.test(normalized)) {
    throw new Error(`Invalid PPTX media path: ${mediaPath}`);
  }
  const JSZip = await getJSZip();
  const zip = await JSZip.loadAsync(buf);
  const file = zip.file(normalized);
  if (!file) {
    throw new Error(`PPTX media not found: ${normalized}`);
  }
  const ext = path.posix.extname(normalized).toLowerCase();
  const mime = PPTX_MEDIA_MIME[ext] || 'application/octet-stream';
  const rawBuf = await file.async('nodebuffer');
  const totalSize = rawBuf.byteLength;
  const safeOffset = Math.max(0, Math.floor(offset));
  const safeLength = Math.min(Math.max(1, Math.floor(length)), MAX_CHUNK_BYTES);
  if (safeOffset >= totalSize) {
    return { base64: '', mime, offset: safeOffset, bytesRead: 0, totalSize, eof: true };
  }
  const end = Math.min(totalSize, safeOffset + safeLength);
  const slice = rawBuf.subarray(safeOffset, end);
  return {
    base64: slice.toString('base64'),
    mime,
    offset: safeOffset,
    bytesRead: slice.byteLength,
    totalSize,
    eof: end >= totalSize,
  };
}
