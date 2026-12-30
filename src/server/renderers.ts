import fs from 'node:fs/promises';
import path from 'node:path';
import type { Marked, Renderer } from 'marked';
import type { HLJSApi, LanguageFn } from 'highlight.js';
import type * as XLSXTypes from 'xlsx';
import { resolveInputPath } from './files.js';

let hljsPromise: Promise<HLJSApi> | null = null;
async function getHljs(): Promise<HLJSApi> {
  if (!hljsPromise) {
    hljsPromise = (async () => {
      const coreMod = (await import('highlight.js/lib/core')) as unknown as {
        default?: HLJSApi;
        registerLanguage?: HLJSApi['registerLanguage'];
      };
      const hljs = (coreMod.registerLanguage ? coreMod : coreMod.default!) as HLJSApi;
      const unwrap = (m: unknown): LanguageFn => {
        const obj = m as { default?: LanguageFn };
        return (typeof obj === 'function' ? obj : obj.default!) as LanguageFn;
      };
      const langLoaders: Array<[string, () => Promise<unknown>]> = [
        ['typescript', () => import('highlight.js/lib/languages/typescript')],
        ['javascript', () => import('highlight.js/lib/languages/javascript')],
        ['python', () => import('highlight.js/lib/languages/python')],
        ['rust', () => import('highlight.js/lib/languages/rust')],
        ['go', () => import('highlight.js/lib/languages/go')],
        ['java', () => import('highlight.js/lib/languages/java')],
        ['kotlin', () => import('highlight.js/lib/languages/kotlin')],
        ['c', () => import('highlight.js/lib/languages/c')],
        ['cpp', () => import('highlight.js/lib/languages/cpp')],
        ['csharp', () => import('highlight.js/lib/languages/csharp')],
        ['ruby', () => import('highlight.js/lib/languages/ruby')],
        ['php', () => import('highlight.js/lib/languages/php')],
        ['bash', () => import('highlight.js/lib/languages/bash')],
        ['powershell', () => import('highlight.js/lib/languages/powershell')],
        ['dos', () => import('highlight.js/lib/languages/dos')],
        ['sql', () => import('highlight.js/lib/languages/sql')],
        ['css', () => import('highlight.js/lib/languages/css')],
        ['scss', () => import('highlight.js/lib/languages/scss')],
        ['less', () => import('highlight.js/lib/languages/less')],
        ['xml', () => import('highlight.js/lib/languages/xml')],
        ['json', () => import('highlight.js/lib/languages/json')],
        ['yaml', () => import('highlight.js/lib/languages/yaml')],
        ['ini', () => import('highlight.js/lib/languages/ini')],
        ['markdown', () => import('highlight.js/lib/languages/markdown')],
        ['diff', () => import('highlight.js/lib/languages/diff')],
        ['plaintext', () => import('highlight.js/lib/languages/plaintext')],
        ['dockerfile', () => import('highlight.js/lib/languages/dockerfile')],
        ['makefile', () => import('highlight.js/lib/languages/makefile')],
        ['shell', () => import('highlight.js/lib/languages/shell')],
      ];
      const loaded = await Promise.all(
        langLoaders.map(async ([name, loader]) => [name, unwrap(await loader())] as const),
      );
      for (const [name, fn] of loaded) {
        hljs.registerLanguage(name, fn);
      }
      return hljs;
    })();
  }
  return hljsPromise;
}

const MAX_HLJS_BLOCK_CHARS = 16_384;
const MAX_FULL_MD_HLJS_CHARS = 120_000;
const MD_CHUNK_THRESHOLD_BYTES = 48 * 1024;
const MD_CHUNK_TARGET_BYTES = 24 * 1024;
const MD_CHUNK_HARD_BYTES = 64 * 1024;
const MD_REF_DEFS_MAX_BYTES = 32 * 1024;
const MAX_MD_CACHE = 8;

type MarkedModule = { Marked: typeof Marked; Renderer: typeof Renderer };
let markedModulePromise: Promise<MarkedModule> | null = null;
async function getMarkedDeps(): Promise<{ markedMod: MarkedModule; hljs: HLJSApi }> {
  if (!markedModulePromise) {
    markedModulePromise = import('marked').then((m) => ({
      Marked: m.Marked as typeof Marked,
      Renderer: m.Renderer as typeof Renderer,
    }));
  }
  const [markedMod, hljs] = await Promise.all([markedModulePromise, getHljs()]);
  return { markedMod, hljs };
}

function createMarkdownInstance(
  markedMod: MarkedModule,
  hljs: HLJSApi,
  maxTotalHighlightChars: number,
): Marked {
  let remainingHighlightChars = maxTotalHighlightChars;
  const renderer = new (markedMod.Renderer as typeof Renderer)();
  renderer.code = ({ text, lang }) => {
    const cleanLang = (lang || '').trim().split(/\s+/)[0].toLowerCase();
    let highlighted: string;
    if (
      cleanLang &&
      text.length <= MAX_HLJS_BLOCK_CHARS &&
      text.length <= remainingHighlightChars &&
      hljs.getLanguage(cleanLang)
    ) {
      remainingHighlightChars -= text.length;
      highlighted = hljs.highlight(text, { language: cleanLang, ignoreIllegals: true }).value;
    } else {
      highlighted = escapeHtml(text);
    }
    const langLabel = cleanLang ? `<span class="code-lang">${escapeHtml(cleanLang)}</span>` : '';
    return `<pre class="hljs-block">${langLabel}<code class="hljs language-${escapeHtml(cleanLang || 'plaintext')}">${highlighted}</code></pre>`;
  };
  return new (markedMod.Marked as typeof Marked)({ gfm: true, breaks: false, renderer });
}

let xlsxPromise: Promise<typeof XLSXTypes> | null = null;
async function getXlsx(): Promise<typeof XLSXTypes> {
  if (!xlsxPromise) {
    xlsxPromise = import('xlsx').then((mod) => {
      const m = mod as unknown as typeof XLSXTypes & { default?: typeof XLSXTypes };
      return typeof m.read === 'function' ? m : (m.default ?? m);
    });
  }
  return xlsxPromise;
}

export interface TocItem {
  id: string;
  level: number;
  text: string;
  chunkIndex?: number;
}

const IMAGE_MIME_MAP: Record<string, string> = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.svg': 'image/svg+xml',
  '.bmp': 'image/bmp',
  '.ico': 'image/x-icon',
};

const FONT_MIME_MAP: Record<string, string> = {
  '.woff2': 'font/woff2',
  '.woff': 'font/woff',
  '.ttf': 'font/ttf',
  '.otf': 'font/otf',
};

const CSS_ASSET_MIME_MAP: Record<string, string> = {
  ...IMAGE_MIME_MAP,
  ...FONT_MIME_MAP,
};

const EXT_LANG_MAP: Record<string, string> = {
  '.ts': 'typescript',
  '.tsx': 'typescript',
  '.js': 'javascript',
  '.jsx': 'javascript',
  '.mjs': 'javascript',
  '.cjs': 'javascript',
  '.py': 'python',
  '.rs': 'rust',
  '.go': 'go',
  '.java': 'java',
  '.kt': 'kotlin',
  '.c': 'c',
  '.cpp': 'cpp',
  '.h': 'c',
  '.hpp': 'cpp',
  '.cs': 'csharp',
  '.rb': 'ruby',
  '.php': 'php',
  '.sh': 'bash',
  '.bash': 'bash',
  '.ps1': 'powershell',
  '.bat': 'dos',
  '.cmd': 'dos',
  '.sql': 'sql',
  '.css': 'css',
  '.scss': 'scss',
  '.less': 'less',
  '.xml': 'xml',
  '.html': 'xml',
  '.htm': 'xml',
  '.json': 'json',
  '.jsonc': 'json',
  '.yaml': 'yaml',
  '.yml': 'yaml',
  '.toml': 'ini',
  '.ini': 'ini',
  '.md': 'markdown',
};

export function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

export function sanitizeHtml(html: string): string {
  return html
    .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, '')
    .replace(/<noscript\b[^>]*>[\s\S]*?<\/noscript>/gi, '')
    .replace(/<(iframe|object|embed|applet|base)\b[^>]*>[\s\S]*?<\/\1>/gi, '')
    .replace(/<(iframe|object|embed|applet|base)\b[^>]*\/?>/gi, '')
    .replace(/\s+on[a-z]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, '')
    .replace(/(href|src)\s*=\s*(["'])\s*(?:javascript|vbscript):[\s\S]*?\2/gi, '$1=$2#$2');
}

function stripTags(html: string): string {
  return html
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;/gi, "'")
    .replace(/\s+/g, ' ')
    .trim();
}

export function extractTocAndAddIds(
  html: string,
  idPrefix = 'sec-',
): { html: string; toc: TocItem[] } {
  const toc: TocItem[] = [];
  let counter = 0;

  const updated = html.replace(/<h([1-4])\b([^>]*)>([\s\S]*?)<\/h\1>/gi, (_full, levelStr, attrs, inner) => {
    const level = Number(levelStr);
    const text = stripTags(inner);
    if (!text) return `<h${level}${attrs}>${inner}</h${level}>`;
    counter += 1;
    const id = `${idPrefix}${counter}`;
    const cleanedAttrs = String(attrs).replace(/\s+id\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/i, '');
    toc.push({ id, level, text });
    return `<h${level} id="${id}"${cleanedAttrs}>${inner}</h${level}>`;
  });

  return { html: updated, toc };
}

function isRemoteOrSpecialUri(url: string): boolean {
  return /^(?:https?:|data:|blob:|mailto:|tel:|#|\/\/)/i.test(url.trim());
}

async function inlineLocalImages(
  html: string,
  baseDir: string,
  maxPerImageBytes = 220 * 1024,
  maxTotalBytes = 450 * 1024,
): Promise<string> {
  let remaining = maxTotalBytes;
  const imgRegex = /<img\b([^>]*?)\bsrc\s*=\s*(?:"([^"]*)"|'([^']*)')([^>]*)>/gi;
  const matches = [...html.matchAll(imgRegex)];
  if (matches.length === 0) return html;

  let out = '';
  let lastIndex = 0;

  for (const m of matches) {
    const full = m[0];
    const start = m.index ?? 0;
    out += html.slice(lastIndex, start);
    lastIndex = start + full.length;

    const before = m[1] || '';
    const src = (m[2] ?? m[3] ?? '').trim();
    const after = m[4] || '';

    if (!src || isRemoteOrSpecialUri(src)) {
      out += full;
      continue;
    }

    const cleanRel = decodeURIComponent(src.split(/[?#]/)[0]);
    const resolved = path.resolve(baseDir, cleanRel);
    const ext = path.extname(resolved).toLowerCase();
    const mime = IMAGE_MIME_MAP[ext];
    if (!mime) {
      out += full;
      continue;
    }

    try {
      const stat = await fs.stat(resolved);
      if (stat.isFile() && stat.size <= maxPerImageBytes && stat.size <= remaining) {
        const buf = await fs.readFile(resolved);
        remaining -= buf.byteLength;
        const dataUri = `data:${mime};base64,${buf.toString('base64')}`;
        out += `<img${before} src="${dataUri}"${after}>`;
        continue;
      }
    } catch {
      // Leave unresolved image tag with alt text fallback
    }
    out += `<span class="omitted-badge">[Image unavailable offline: ${escapeHtml(path.basename(cleanRel))}]</span>`;
  }

  out += html.slice(lastIndex);
  return out;
}

interface CachedMarkdownDoc {
  mtimeMs: number;
  size: number;
  truncated: boolean;
  chunks: string[];
  refDefsFooter: string;
  toc: TocItem[];
  chunkEstimates: number[];
  plainTextPreview: string;
  renderedChunks: Map<number, string>;
}

const mdDocCache = new Map<string, CachedMarkdownDoc>();

function stripInlineMarkdown(raw: string): string {
  return stripTags(raw)
    .replace(/!\[([^\]]*)\]\([^)]*\)/g, '$1')
    .replace(/\[([^\]]+)\]\([^)]*\)/g, '$1')
    .replace(/`([^`]+)`/g, '$1')
    .replace(/(\*\*|__)(.*?)\1/g, '$2')
    .replace(/(\*|_)(.*?)\1/g, '$2')
    .replace(/\s+/g, ' ')
    .trim();
}

function splitMarkdownIntoChunks(content: string): {
  chunks: string[];
  refDefsFooter: string;
  chunkEstimates: number[];
  toc: TocItem[];
} {
  const totalBytes = Buffer.byteLength(content, 'utf-8');
  const lines = content.split(/\r?\n/);

  const shouldSplit = totalBytes > MD_CHUNK_THRESHOLD_BYTES;
  const chunks: string[] = [];
  const refDefs: string[] = [];
  let refDefBytes = 0;

  let curLines: string[] = [];
  let curBytes = 0;
  let fenceChar = '';
  let fenceLen = 0;

  const findNextNonEmpty = (fromIdx: number): string | null => {
    for (let j = fromIdx; j < lines.length; j++) {
      if (lines[j].trim().length > 0) return lines[j];
    }
    return null;
  };

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const lineBytes = Buffer.byteLength(line, 'utf-8') + 1;

    if (fenceChar) {
      curLines.push(line);
      curBytes += lineBytes;
      const closeMatch = /^ {0,3}(`{3,}|~{3,})[ \t]*$/.exec(line);
      if (closeMatch && closeMatch[1][0] === fenceChar && closeMatch[1].length >= fenceLen) {
        fenceChar = '';
        fenceLen = 0;
      }
      continue;
    }

    const openMatch = /^ {0,3}(`{3,}|~{3,})/.exec(line);
    if (openMatch) {
      if (shouldSplit && curBytes >= MD_CHUNK_TARGET_BYTES && curLines.length > 0) {
        chunks.push(curLines.join('\n'));
        curLines = [];
        curBytes = 0;
      }
      fenceChar = openMatch[1][0];
      fenceLen = openMatch[1].length;
      curLines.push(line);
      curBytes += lineBytes;
      continue;
    }

    if (/^ {0,3}\[[^\]]+\]:\s+\S/.test(line) && refDefBytes < MD_REF_DEFS_MAX_BYTES) {
      refDefs.push(line);
      refDefBytes += lineBytes;
      const next = lines[i + 1];
      if (next && /^\s+(?:"[^"]*"|'[^']*'|\([^)]*\))\s*$/.test(next) && refDefBytes < MD_REF_DEFS_MAX_BYTES) {
        refDefs.push(next);
        refDefBytes += Buffer.byteLength(next, 'utf-8') + 1;
      }
    }

    if (shouldSplit && curLines.length > 0) {
      if (curBytes >= MD_CHUNK_TARGET_BYTES && /^ {0,3}#{1,4}[ \t]+/.test(line)) {
        chunks.push(curLines.join('\n'));
        curLines = [];
        curBytes = 0;
      } else if (curBytes >= MD_CHUNK_TARGET_BYTES && line.trim() === '') {
        const nextLine = findNextNonEmpty(i + 1);
        const isTableOrIndented =
          nextLine !== null && (/^ {0,3}\|/.test(nextLine) || /^(?: {2,}|\t)/.test(nextLine));
        if (!isTableOrIndented || curBytes >= MD_CHUNK_HARD_BYTES) {
          curLines.push(line);
          chunks.push(curLines.join('\n'));
          curLines = [];
          curBytes = 0;
          continue;
        }
      } else if (curBytes >= MD_CHUNK_HARD_BYTES && line.trim() === '') {
        curLines.push(line);
        chunks.push(curLines.join('\n'));
        curLines = [];
        curBytes = 0;
        continue;
      }
    }

    curLines.push(line);
    curBytes += lineBytes;
  }

  if (curLines.length > 0 || chunks.length === 0) {
    chunks.push(curLines.join('\n'));
  }

  const refDefsFooter = chunks.length > 1 ? refDefs.join('\n') : '';
  const toc: TocItem[] = [];
  const chunkEstimates: number[] = [];

  for (let cIdx = 0; cIdx < chunks.length; cIdx++) {
    const chunkLines = chunks[cIdx].split('\n');
    chunkEstimates.push(Math.max(240, Math.min(3600, Math.round(chunkLines.length * 24))));

    let inFence = '';
    let inFenceLen = 0;
    let localIdx = 0;
    for (let li = 0; li < chunkLines.length; li++) {
      const ln = chunkLines[li];
      if (inFence) {
        const cm = /^ {0,3}(`{3,}|~{3,})[ \t]*$/.exec(ln);
        if (cm && cm[1][0] === inFence && cm[1].length >= inFenceLen) {
          inFence = '';
          inFenceLen = 0;
        }
        continue;
      }
      const om = /^ {0,3}(`{3,}|~{3,})/.exec(ln);
      if (om) {
        inFence = om[1][0];
        inFenceLen = om[1].length;
        continue;
      }
      if (/^ {0,3}>/.test(ln) || /^(?: {4}|\t)/.test(ln)) continue;

      const atx = /^ {0,3}(#{1,4})[ \t]+(.+?)(?:[ \t]+#+[ \t]*)?$/.exec(ln);
      if (atx) {
        const text = stripInlineMarkdown(atx[2]);
        if (text) {
          localIdx += 1;
          toc.push({ id: `md-c${cIdx}-h${localIdx}`, level: atx[1].length, text, chunkIndex: cIdx });
        }
        continue;
      }

      const rawH = /<h([1-4])\b[^>]*>([\s\S]*?)<\/h\1>/i.exec(ln);
      if (rawH) {
        const text = stripTags(rawH[2]);
        if (text) {
          localIdx += 1;
          toc.push({ id: `md-c${cIdx}-h${localIdx}`, level: Number(rawH[1]), text, chunkIndex: cIdx });
        }
        continue;
      }

      if (li + 1 < chunkLines.length && ln.trim().length > 0 && !/^[|#\-*+>]/.test(ln.trim())) {
        const setext = /^ {0,3}(={2,}|-{2,})[ \t]*$/.exec(chunkLines[li + 1]);
        if (setext && !/^\d+\.\s/.test(ln.trim())) {
          const text = stripInlineMarkdown(ln);
          if (text) {
            localIdx += 1;
            toc.push({
              id: `md-c${cIdx}-h${localIdx}`,
              level: setext[1][0] === '=' ? 1 : 2,
              text,
              chunkIndex: cIdx,
            });
          }
          li += 1;
        }
      }
    }
  }

  return { chunks, refDefsFooter, chunkEstimates, toc };
}

export async function renderMarkdown(
  rawPath: string,
  options: { chunked?: boolean; chunkIndex?: number } = {},
): Promise<{
  html: string;
  toc: TocItem[];
  truncated: boolean;
  totalBytes: number;
  chunked?: boolean;
  chunkIndex?: number;
  totalChunks?: number;
  chunkEstimates?: number[];
  plainTextPreview?: string;
}> {
  const { markedMod, hljs } = await getMarkedDeps();
  const filePath = resolveInputPath(rawPath);
  const stat = await fs.stat(filePath);
  const maxBytes = 5 * 1024 * 1024;

  if (!options.chunked) {
    let truncated = false;
    let content: string;
    if (stat.size > maxBytes) {
      truncated = true;
      const handle = await fs.open(filePath, 'r');
      try {
        const buf = Buffer.allocUnsafe(maxBytes);
        const { bytesRead } = await handle.read(buf, 0, maxBytes, 0);
        content = buf.subarray(0, bytesRead).toString('utf-8');
      } finally {
        await handle.close();
      }
    } else {
      content = await fs.readFile(filePath, 'utf-8');
    }

    const markedInstance = createMarkdownInstance(markedMod, hljs, MAX_FULL_MD_HLJS_CHARS);
    const rawHtml = await markedInstance.parse(content);
    const inlined = await inlineLocalImages(rawHtml, path.dirname(filePath));
    const clean = sanitizeHtml(inlined);
    const { html, toc } = extractTocAndAddIds(clean, 'sec-');
    return { html, toc, truncated, totalBytes: stat.size };
  }

  let cached = mdDocCache.get(filePath);
  if (cached && (cached.mtimeMs !== stat.mtimeMs || cached.size !== stat.size)) {
    mdDocCache.delete(filePath);
    cached = undefined;
  }

  if (!cached) {
    let truncated = false;
    let content: string;
    if (stat.size > maxBytes) {
      truncated = true;
      const handle = await fs.open(filePath, 'r');
      try {
        const buf = Buffer.allocUnsafe(maxBytes);
        const { bytesRead } = await handle.read(buf, 0, maxBytes, 0);
        content = buf.subarray(0, bytesRead).toString('utf-8');
      } finally {
        await handle.close();
      }
    } else {
      content = await fs.readFile(filePath, 'utf-8');
    }
    const split = splitMarkdownIntoChunks(content);
    cached = {
      mtimeMs: stat.mtimeMs,
      size: stat.size,
      truncated,
      chunks: split.chunks,
      refDefsFooter: split.refDefsFooter,
      toc: split.toc,
      chunkEstimates: split.chunkEstimates,
      plainTextPreview: content.slice(0, 6000),
      renderedChunks: new Map(),
    };
    mdDocCache.set(filePath, cached);
    if (mdDocCache.size > MAX_MD_CACHE) {
      const oldestKey = mdDocCache.keys().next().value;
      if (oldestKey) mdDocCache.delete(oldestKey);
    }
  } else {
    mdDocCache.delete(filePath);
    mdDocCache.set(filePath, cached);
  }

  const totalChunks = cached.chunks.length;
  const safeIndex = Math.max(0, Math.min(Math.floor(options.chunkIndex ?? 0), totalChunks - 1));
  let chunkHtml = cached.renderedChunks.get(safeIndex);
  if (chunkHtml === undefined) {
    const chunkSrc =
      totalChunks > 1 && cached.refDefsFooter
        ? `${cached.chunks[safeIndex]}\n\n${cached.refDefsFooter}`
        : cached.chunks[safeIndex];
    const markedInstance = createMarkdownInstance(markedMod, hljs, Number.POSITIVE_INFINITY);
    const rawHtml = await markedInstance.parse(chunkSrc);
    const inlined = await inlineLocalImages(rawHtml, path.dirname(filePath));
    const clean = sanitizeHtml(inlined);
    const { html } = extractTocAndAddIds(clean, `md-c${safeIndex}-h`);
    chunkHtml = html;
    cached.renderedChunks.set(safeIndex, chunkHtml);
  }

  if (safeIndex === 0) {
    return {
      html: chunkHtml,
      toc: cached.toc,
      truncated: cached.truncated,
      totalBytes: stat.size,
      chunked: true,
      chunkIndex: 0,
      totalChunks,
      chunkEstimates: cached.chunkEstimates,
      plainTextPreview: cached.plainTextPreview,
    };
  }

  return {
    html: chunkHtml,
    toc: [],
    truncated: cached.truncated,
    totalBytes: stat.size,
    chunked: true,
    chunkIndex: safeIndex,
    totalChunks,
  };
}

function indexToColName(idx: number): string {
  let n = idx;
  let s = '';
  while (n >= 0) {
    s = String.fromCharCode((n % 26) + 65) + s;
    n = Math.floor(n / 26) - 1;
  }
  return s;
}

export async function renderSpreadsheet(
  rawPath: string,
  options: {
    sheetName?: string;
    page?: number;
    pageSize?: number;
    search?: string;
    bufferOverride?: Buffer;
  } = {},
): Promise<{
  sheetNames: string[];
  activeSheet: string;
  columns: string[];
  rows: Array<{ rowNumber: number; cells: string[] }>;
  formulas: Record<string, string>;
  totalRows: number;
  filteredRows: number;
  totalCols: number;
  page: number;
  pageSize: number;
  totalPages: number;
}> {
  const XLSX = await getXlsx();
  const filePath = resolveInputPath(rawPath);
  const ext = path.extname(filePath).toLowerCase();

  let workbook: XLSXTypes.WorkBook;
  if (ext === '.csv' || ext === '.tsv') {
    let text = options.bufferOverride
      ? options.bufferOverride.toString('utf-8')
      : await fs.readFile(filePath, 'utf-8');
    if (text.charCodeAt(0) === 0xfeff) {
      text = text.slice(1);
    }
    workbook = XLSX.read(text, {
      type: 'string',
      FS: ext === '.tsv' ? '\t' : undefined,
      raw: false,
    });
  } else if (options.bufferOverride) {
    workbook = XLSX.read(options.bufferOverride, {
      type: 'buffer',
      codepage: 65001,
      cellDates: true,
    });
  } else {
    workbook = XLSX.readFile(filePath, {
      codepage: 65001,
      cellDates: true,
    });
  }

  const sheetNames = workbook.SheetNames;
  if (sheetNames.length === 0) {
    return {
      sheetNames: [],
      activeSheet: '',
      columns: [],
      rows: [],
      formulas: {},
      totalRows: 0,
      filteredRows: 0,
      totalCols: 0,
      page: 1,
      pageSize: options.pageSize ?? 150,
      totalPages: 1,
    };
  }

  const activeSheet =
    options.sheetName && sheetNames.includes(options.sheetName) ? options.sheetName : sheetNames[0];
  const sheet = workbook.Sheets[activeSheet];
  const rawMatrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    defval: '',
    raw: false,
  });

  let maxCol = 0;
  for (const row of rawMatrix) {
    if (Array.isArray(row)) {
      let lastNonEmpty = row.length - 1;
      while (lastNonEmpty >= 0 && (row[lastNonEmpty] === '' || row[lastNonEmpty] === null || row[lastNonEmpty] === undefined)) {
        lastNonEmpty -= 1;
      }
      if (lastNonEmpty + 1 > maxCol) maxCol = lastNonEmpty + 1;
    }
  }
  const totalCols = Math.min(Math.max(maxCol, 1), 100);
  const columns = Array.from({ length: totalCols }, (_, i) => indexToColName(i));

  const searchLower = (options.search || '').trim().toLowerCase();
  const indexedRows: Array<{ rowNumber: number; cells: string[] }> = [];

  for (let r = 0; r < rawMatrix.length; r++) {
    const rawRow = Array.isArray(rawMatrix[r]) ? rawMatrix[r] : [];
    const cells = new Array<string>(totalCols);
    let matches = !searchLower;
    for (let c = 0; c < totalCols; c++) {
      const val = rawRow[c] === null || rawRow[c] === undefined ? '' : String(rawRow[c]);
      const clipped = val.length > 600 ? `${val.slice(0, 600)}…` : val;
      cells[c] = clipped;
      if (!matches && clipped.toLowerCase().includes(searchLower)) {
        matches = true;
      }
    }
    if (matches) {
      indexedRows.push({ rowNumber: r + 1, cells });
    }
  }

  const pageSize = Math.min(Math.max(options.pageSize ?? 150, 20), 500);
  const totalPages = Math.max(1, Math.ceil(indexedRows.length / pageSize));
  const page = Math.min(Math.max(options.page ?? 1, 1), totalPages);
  const start = (page - 1) * pageSize;
  const rows = indexedRows.slice(start, start + pageSize);

  const formulas: Record<string, string> = {};
  for (const row of rows) {
    for (let c = 0; c < totalCols; c++) {
      const addr = XLSX.utils.encode_cell({ r: row.rowNumber - 1, c });
      const cellObj = sheet[addr] as XLSXTypes.CellObject | undefined;
      if (cellObj?.f) {
        formulas[addr] = `=${cellObj.f}`;
      }
    }
  }

  return {
    sheetNames,
    activeSheet,
    columns,
    rows,
    formulas,
    totalRows: rawMatrix.length,
    filteredRows: indexedRows.length,
    totalCols,
    page,
    pageSize,
    totalPages,
  };
}

async function replaceAsync(
  input: string,
  regex: RegExp,
  replacer: (match: RegExpMatchArray) => Promise<string>,
): Promise<string> {
  const matches = [...input.matchAll(regex)];
  if (matches.length === 0) return input;
  let out = '';
  let lastIndex = 0;
  for (const m of matches) {
    const start = m.index ?? 0;
    out += input.slice(lastIndex, start);
    lastIndex = start + m[0].length;
    out += await replacer(m);
  }
  out += input.slice(lastIndex);
  return out;
}

async function inlineCssLocalAssets(
  css: string,
  cssDir: string,
  budget: { cssBytes: number; assetBytes: number },
  visited: Set<string>,
  depth = 0,
): Promise<string> {
  let processed = css;

  // 1) Recursively inline local @import stylesheets (depth limit < 3)
  if (depth < 3) {
    const importRe =
      /@import\s+(?:url\(\s*(?:"([^"]*)"|'([^']*)'|([^)\s"']+))\s*\)|"([^"]*)"|'([^']*)')([^;]*);/gi;
    processed = await replaceAsync(processed, importRe, async (m) => {
      const href = (m[1] ?? m[2] ?? m[3] ?? m[4] ?? m[5] ?? '').trim();
      const mediaOrLayer = (m[6] || '').trim();
      if (!href || isRemoteOrSpecialUri(href)) {
        return '';
      }

      let cleanRel = href.split(/[?#]/)[0];
      try {
        cleanRel = decodeURIComponent(cleanRel);
      } catch {
        // Keep raw relative path if decodeURIComponent fails
      }

      const resolved = path.resolve(cssDir, cleanRel);
      const visitKey = process.platform === 'win32' ? resolved.toLowerCase() : resolved;
      if (visited.has(visitKey)) {
        return '';
      }

      try {
        const stat = await fs.stat(resolved);
        if (stat.isFile() && stat.size <= budget.cssBytes) {
          visited.add(visitKey);
          const childCss = await fs.readFile(resolved, 'utf-8');
          budget.cssBytes -= Buffer.byteLength(childCss, 'utf-8');
          const inlinedChild = await inlineCssLocalAssets(
            childCss,
            path.dirname(resolved),
            budget,
            visited,
            depth + 1,
          );
          if (mediaOrLayer && !/^(?:layer|supports)\b/i.test(mediaOrLayer)) {
            return `@media ${mediaOrLayer} {\n${inlinedChild}\n}`;
          }
          return inlinedChild;
        }
      } catch {
        // Ignore missing imported CSS
      }
      return '';
    });
  }

  // 2) Inline local url(...) images and fonts up to 150 KiB each
  const urlRe = /url\(\s*(?:"([^"]*)"|'([^']*)'|([^)"'\s]+))\s*\)/gi;
  processed = await replaceAsync(processed, urlRe, async (m) => {
    const rawUrl = (m[1] ?? m[2] ?? m[3] ?? '').trim();
    if (!rawUrl || isRemoteOrSpecialUri(rawUrl)) {
      return m[0];
    }

    let cleanRel = rawUrl.split(/[?#]/)[0];
    try {
      cleanRel = decodeURIComponent(cleanRel);
    } catch {
      // Keep raw relative path if decodeURIComponent fails
    }

    const resolved = path.resolve(cssDir, cleanRel);
    const ext = path.extname(resolved).toLowerCase();
    const mime = CSS_ASSET_MIME_MAP[ext];
    if (!mime) {
      return m[0];
    }

    try {
      const stat = await fs.stat(resolved);
      if (stat.isFile() && stat.size <= 150 * 1024 && stat.size <= budget.assetBytes) {
        const buf = await fs.readFile(resolved);
        budget.assetBytes -= buf.byteLength;
        return `url("data:${mime};base64,${buf.toString('base64')}")`;
      }
    } catch {
      // Ignore missing CSS asset
    }
    return m[0];
  });

  return processed;
}

async function inlineLocalStyles(html: string, baseDir: string, maxTotalCssBytes = 500 * 1024): Promise<string> {
  const budget = { cssBytes: maxTotalCssBytes, assetBytes: 350 * 1024 };
  const visited = new Set<string>();

  const linkRegex = /<link\b([^>]*?)>/gi;
  let result = await replaceAsync(html, linkRegex, async (m) => {
    const full = m[0];
    const attrs = m[1] || '';
    const isStylesheet = /\brel\s*=\s*(?:"[^"]*\bstylesheet\b[^"]*"|'[^']*\bstylesheet\b[^']*')/i.test(attrs);
    const hrefMatch = /\bhref\s*=\s*(?:"([^"]*)"|'([^']*)')/i.exec(attrs);
    const href = (hrefMatch?.[1] ?? hrefMatch?.[2] ?? '').trim();

    if (!isStylesheet || !href) {
      return full;
    }
    if (/^(?:https?:|\/\/)/i.test(href)) {
      return '';
    }
    if (isRemoteOrSpecialUri(href)) {
      return full;
    }

    let cleanRel = href.split(/[?#]/)[0];
    try {
      cleanRel = decodeURIComponent(cleanRel);
    } catch {
      // Keep raw relative path
    }

    const resolved = path.resolve(baseDir, cleanRel);
    const visitKey = process.platform === 'win32' ? resolved.toLowerCase() : resolved;
    if (visited.has(visitKey)) {
      return '';
    }

    try {
      const stat = await fs.stat(resolved);
      if (stat.isFile() && stat.size <= budget.cssBytes) {
        visited.add(visitKey);
        const rawCss = await fs.readFile(resolved, 'utf-8');
        budget.cssBytes -= Buffer.byteLength(rawCss, 'utf-8');
        const css = await inlineCssLocalAssets(rawCss, path.dirname(resolved), budget, visited, 0);
        return `<style>\n${css.replace(/<\/style>/gi, '<\\/style>')}\n</style>`;
      }
    } catch {
      // Ignore missing stylesheet
    }
    return '';
  });

  const styleRegex = /<style\b([^>]*)>([\s\S]*?)<\/style>/gi;
  result = await replaceAsync(result, styleRegex, async (m) => {
    const attrs = m[1] || '';
    const inner = m[2] || '';
    const processed = await inlineCssLocalAssets(inner, baseDir, budget, visited, 0);
    return `<style${attrs}>${processed.replace(/<\/style>/gi, '<\\/style>')}</style>`;
  });

  return result;
}

export async function renderHtmlFile(rawPath: string): Promise<{
  previewHtml: string;
  sourceHtml: string;
  sourceTruncated: boolean;
  totalBytes: number;
  plainText: string;
}> {
  const filePath = resolveInputPath(rawPath);
  const stat = await fs.stat(filePath);
  const maxRead = 1024 * 1024;
  let raw: string;

  if (stat.size > maxRead) {
    const handle = await fs.open(filePath, 'r');
    try {
      const buf = Buffer.allocUnsafe(maxRead);
      const { bytesRead } = await handle.read(buf, 0, maxRead, 0);
      raw = buf.subarray(0, bytesRead).toString('utf-8');
    } finally {
      await handle.close();
    }
  } else {
    raw = await fs.readFile(filePath, 'utf-8');
  }

  const baseDir = path.dirname(filePath);
  const withCss = await inlineLocalStyles(raw, baseDir, 500 * 1024);
  const withAssets = await inlineLocalImages(withCss, baseDir, 180 * 1024, 350 * 1024);
  const cleaned = sanitizeHtml(withAssets);

  const cspMeta =
    '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; style-src \'unsafe-inline\'; img-src data: blob:; font-src data:;">';

  let previewHtml: string;
  if (/<head\b[^>]*>/i.test(cleaned)) {
    previewHtml = cleaned.replace(/<head\b[^>]*>/i, (tag) => `${tag}\n${cspMeta}`);
  } else if (/<html\b[^>]*>/i.test(cleaned)) {
    previewHtml = cleaned.replace(/<html\b[^>]*>/i, (tag) => `${tag}\n<head>${cspMeta}</head>`);
  } else {
    previewHtml = `<!DOCTYPE html><html><head><meta charset="utf-8">${cspMeta}</head><body>${cleaned}</body></html>`;
  }

  const sourceLimit = 100 * 1024;
  const sourceTruncated = raw.length > sourceLimit;
  const sourceSlice = sourceTruncated ? raw.slice(0, sourceLimit) : raw;
  const sourceHtml = (await getHljs()).highlight(sourceSlice, { language: 'xml', ignoreIllegals: true }).value;

  const plainText = stripTags(cleaned.replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, ' ')).slice(0, 8000);

  return { previewHtml, sourceHtml, sourceTruncated, totalBytes: stat.size, plainText };
}

export async function renderTextFile(
  rawPath: string,
  options: { startLine?: number; lineCount?: number } = {},
): Promise<{
  linesHtml: string[];
  rawText: string;
  language: string;
  totalLines: number;
  startLine: number;
  endLine: number;
  hasMore: boolean;
  truncatedFile: boolean;
}> {
  const filePath = resolveInputPath(rawPath);
  const stat = await fs.stat(filePath);
  const maxBytes = 4 * 1024 * 1024;
  let truncatedFile = false;
  let content: string;

  if (stat.size > maxBytes) {
    truncatedFile = true;
    const handle = await fs.open(filePath, 'r');
    try {
      const buf = Buffer.allocUnsafe(maxBytes);
      const { bytesRead } = await handle.read(buf, 0, maxBytes, 0);
      content = buf.subarray(0, bytesRead).toString('utf-8');
    } finally {
      await handle.close();
    }
  } else {
    content = await fs.readFile(filePath, 'utf-8');
  }

  const allLines = content.split(/\r?\n/);
  const totalLines = allLines.length;
  const startLine = Math.max(1, Math.min(options.startLine ?? 1, Math.max(1, totalLines)));
  const lineCount = Math.min(Math.max(options.lineCount ?? 400, 50), 1000);
  const slice = allLines.slice(startLine - 1, startLine - 1 + lineCount);
  const endLine = startLine + slice.length - 1;
  const hasMore = endLine < totalLines;

  const ext = path.extname(filePath).toLowerCase();
  const mappedLang = EXT_LANG_MAP[ext];
  const rawSlice = slice.join('\n');

  const hljs = await getHljs();
  let language = mappedLang || 'plaintext';
  let highlightedText: string;
  if (mappedLang && hljs.getLanguage(mappedLang)) {
    highlightedText = hljs.highlight(rawSlice, { language: mappedLang, ignoreIllegals: true }).value;
  } else if (slice.length <= 400 && rawSlice.length < 100_000) {
    const auto = hljs.highlightAuto(rawSlice);
    language = auto.language || 'plaintext';
    highlightedText = auto.value;
  } else {
    highlightedText = escapeHtml(rawSlice);
  }

  return {
    linesHtml: highlightedText.split('\n'),
    rawText: rawSlice,
    language,
    totalLines,
    startLine,
    endLine,
    hasMore,
    truncatedFile,
  };
}
