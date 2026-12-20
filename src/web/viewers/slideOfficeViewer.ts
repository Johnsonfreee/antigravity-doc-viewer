import type { ViewerMcpClient } from '../mcpClient';
import type { OfficeViewMode } from './docxOfficeViewer';
import { base64ToUint8Array, type OutlineNode } from './pdfViewer';
import { renderVectorShapeSvg } from './slideShapesSvg';

interface PptxRunModel {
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

interface PptxParagraphModel {
  text: string;
  align?: string;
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

interface PptxTableCellModel {
  text: string;
  paragraphs?: PptxParagraphModel[];
  colSpan?: number;
  rowSpan?: number;
  fillCss?: string;
  borderColor?: string;
  vAlign?: 'top' | 'middle' | 'bottom';
}

interface PptxGradientFill {
  angleDeg: number;
  stops: Array<{ posPct: number; color: string }>;
}

interface PptxShapeModel {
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

interface PptxSlideModel {
  slideNumber: number;
  title: string;
  widthPt: number;
  heightPt: number;
  shapes: PptxShapeModel[];
  plainText: string;
  backgroundCss?: string;
  backgroundMediaPath?: string;
}

interface PptxDeckData {
  slideCount: number;
  widthPt: number;
  heightPt: number;
  slides: PptxSlideModel[];
  mediaMap?: Record<string, string>;
  hasDraft?: boolean;
  delegateKind?: 'pptx';
}

export interface SlideController {
  setMode: (mode: OfficeViewMode) => Promise<void>;
  setZoom?: (zoom: 'fit' | number) => void;
  getZoom?: () => 'fit' | number;
  goToSlide: (slideNumber: number) => void;
  getSlideInfo: () => { current: number; total: number };
  getContextSummary: () => string;
  destroy: () => void;
}

const PT_TO_PX = 96 / 72;
const FALLBACK_FONT_STACK = '"Microsoft YaHei", "PingFang SC", "Hiragino Sans GB", "Segoe UI", system-ui, sans-serif';

function escapeHtml(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function ptToPx(pt: number): number {
  return Number((pt * PT_TO_PX).toFixed(2));
}

function renderParagraphsHtml(
  paragraphs: PptxParagraphModel[],
  options: { fontScale?: number; wrap?: 'square' | 'none'; defaultFontPt?: number } = {},
): string {
  const fontScale = options.fontScale ?? 1;
  const wrap = options.wrap ?? 'square';
  const defaultFontPt = options.defaultFontPt ?? 18;

  return paragraphs
    .map((p) => {
      const styleParts = [
        `text-align:${p.align || 'left'}`,
        `line-height:${p.lineHeight ?? 1.2}`,
        `white-space:${wrap === 'none' ? 'nowrap' : 'pre-wrap'}`,
      ];
      if (p.spaceBeforePt) styleParts.push(`margin-top:${ptToPx(p.spaceBeforePt)}px`);
      if (p.spaceAfterPt !== undefined) styleParts.push(`margin-bottom:${ptToPx(p.spaceAfterPt)}px`);
      else styleParts.push('margin-bottom:4px');
      if (p.marginLeftPt) styleParts.push(`padding-left:${ptToPx(p.marginLeftPt)}px`);
      if (p.indentPt) styleParts.push(`text-indent:${ptToPx(p.indentPt)}px`);

      const bulletHtml = p.bullet
        ? `<span class="slide-bullet">${escapeHtml(p.bullet)} </span>`
        : '';

      if (p.runs && p.runs.length > 0) {
        const runsHtml = p.runs
          .map((r) => {
            if (r.isBreak) return '<br />';
            const sizePt = (r.fontSizePt ?? p.fontSizePt ?? defaultFontPt) * fontScale;
            const sizePx = Math.max(6, ptToPx(sizePt));
            const spanStyles = [
              `font-size:${sizePx}px`,
              `font-weight:${r.bold ? 700 : 400}`,
              `color:${r.colorHex || p.colorHex || '#111827'}`,
            ];
            if (r.italic) spanStyles.push('font-style:italic');
            const deco: string[] = [];
            if (r.underline) deco.push('underline');
            if (r.strike) deco.push('line-through');
            if (deco.length) spanStyles.push(`text-decoration:${deco.join(' ')}`);
            const fontStack = r.fontFamily
              ? `"${escapeHtml(r.fontFamily)}", ${FALLBACK_FONT_STACK}`
              : FALLBACK_FONT_STACK;
            spanStyles.push(`font-family:${fontStack}`);
            if (r.baseline && r.baseline !== 0) {
              spanStyles.push(`vertical-align:${r.baseline > 0 ? 'super' : 'sub'}`);
              spanStyles.push(`font-size:${Math.max(5, Number((sizePx * 0.68).toFixed(1)))}px`);
            }
            return `<span style="${spanStyles.join(';')}">${escapeHtml(r.text)}</span>`;
          })
          .join('');
        return `<div class="slide-para" style="${styleParts.join(';')}">${bulletHtml}${runsHtml}</div>`;
      }

      const fallbackPx = Math.max(6, ptToPx((p.fontSizePt ?? defaultFontPt) * fontScale));
      styleParts.push(
        `font-size:${fallbackPx}px`,
        `font-weight:${p.bold ? 700 : 400}`,
        `color:${p.colorHex || '#111827'}`,
        `font-family:${FALLBACK_FONT_STACK}`,
      );
      const body = p.text ? escapeHtml(p.text) : '&nbsp;';
      return `<div class="slide-para" style="${styleParts.join(';')}">${bulletHtml}${body}</div>`;
    })
    .join('');
}

export async function mountSlideOfficeViewer(opts: {
  container: HTMLElement;
  mcp: ViewerMcpClient;
  filePath: string;
  initialSlide?: number;
  mode?: OfficeViewMode;
  zoomSetting?: 'fit' | number;
  legacy?: boolean;
  onOutline?: (items: OutlineNode[]) => void;
  onSlideChange?: (current: number, total: number) => void;
  onWorktreeChanged?: () => void;
  onToast?: (msg: string) => void;
}): Promise<SlideController> {
  const { container, mcp, filePath } = opts;
  let isLegacy = Boolean(opts.legacy);
  let currentMode: OfficeViewMode = isLegacy ? 'print' : (opts.mode ?? 'print');
  let currentZoom: 'fit' | number = opts.zoomSetting ?? 'fit';
  let activeSlideNum = opts.initialSlide ?? 1;
  let deck: PptxDeckData | null = null;
  let slides: PptxSlideModel[] = [];
  let logicalW = 1280;
  let logicalH = 720;
  let destroyed = false;

  const resolvedMediaCache = new Map<string, string>();
  const pendingMediaLoads = new Map<string, Promise<string | null>>();
  const createdBlobUrls: string[] = [];
  let resizeObs: ResizeObserver | null = null;
  let keyListenerBound = false;

  function revokeCreatedBlobUrls() {
    while (createdBlobUrls.length > 0) {
      const url = createdBlobUrls.pop();
      if (url) {
        try {
          URL.revokeObjectURL(url);
        } catch {
          // Ignore URL revoke error
        }
      }
    }
  }

  function resolveMediaUriSync(mediaPath?: string): string | undefined {
    if (!mediaPath) return undefined;
    return resolvedMediaCache.get(mediaPath) ?? deck?.mediaMap?.[mediaPath];
  }

  async function fetchMediaDataUri(mediaPath: string): Promise<string | null> {
    const existing = resolveMediaUriSync(mediaPath);
    if (existing) return existing;
    const inflight = pendingMediaLoads.get(mediaPath);
    if (inflight) return inflight;

    const task = (async () => {
      try {
        const parts: Uint8Array[] = [];
        let offset = 0;
        let mime = 'image/png';
        let firstBase64 = '';
        let singleChunk = false;

        while (true) {
          const chunk = await mcp.callTool<{
            base64: string;
            mime: string;
            bytesRead: number;
            eof: boolean;
          }>('app_read_pptx_media', { path: filePath, mediaPath, offset, useDraft: true });
          if (destroyed) return null;
          if (chunk.mime) mime = chunk.mime;
          if (offset === 0 && chunk.eof) {
            firstBase64 = chunk.base64;
            singleChunk = true;
            break;
          }
          if (chunk.bytesRead > 0) {
            parts.push(base64ToUint8Array(chunk.base64));
            offset += chunk.bytesRead;
          }
          if (chunk.eof || chunk.bytesRead === 0) break;
        }

        const uri = singleChunk
          ? `data:${mime};base64,${firstBase64}`
          : (() => {
              const total = parts.reduce((acc, p) => acc + p.byteLength, 0);
              const merged = new Uint8Array(total);
              let pos = 0;
              for (const p of parts) {
                merged.set(p, pos);
                pos += p.byteLength;
              }
              const blobUrl = URL.createObjectURL(new Blob([merged], { type: mime }));
              createdBlobUrls.push(blobUrl);
              return blobUrl;
            })();

        resolvedMediaCache.set(mediaPath, uri);
        return uri;
      } catch {
        return null;
      } finally {
        pendingMediaLoads.delete(mediaPath);
      }
    })();

    pendingMediaLoads.set(mediaPath, task);
    return task;
  }

  function hydrateLazyMediaInDom() {
    if (destroyed) return;
    const pathsToLoad = new Set<string>();
    container.querySelectorAll<HTMLImageElement>('img[data-media-path]').forEach((img) => {
      const mp = img.dataset.mediaPath;
      if (!mp) return;
      const cached = resolveMediaUriSync(mp);
      if (cached) {
        if (img.src !== cached) img.src = cached;
      } else {
        pathsToLoad.add(mp);
      }
    });
    container.querySelectorAll<HTMLElement>('[data-bg-media-path]').forEach((el) => {
      const mp = el.dataset.bgMediaPath;
      if (!mp) return;
      const cached = resolveMediaUriSync(mp);
      if (cached) {
        el.style.backgroundImage = `url("${cached}")`;
        el.style.backgroundSize = '100% 100%';
        el.style.backgroundRepeat = 'no-repeat';
      } else {
        pathsToLoad.add(mp);
      }
    });

    for (const mp of pathsToLoad) {
      void fetchMediaDataUri(mp).then((uri) => {
        if (!uri || destroyed) return;
        container.querySelectorAll<HTMLImageElement>('img[data-media-path]').forEach((img) => {
          if (img.dataset.mediaPath === mp) img.src = uri;
        });
        container.querySelectorAll<HTMLElement>('[data-bg-media-path]').forEach((el) => {
          if (el.dataset.bgMediaPath === mp) {
            el.style.backgroundImage = `url("${uri}")`;
            el.style.backgroundSize = '100% 100%';
            el.style.backgroundRepeat = 'no-repeat';
          }
        });
      });
    }
  }

  function renderSlideDom(s: PptxSlideModel, isThumb: boolean): string {
    const shapesHtml = s.shapes
      .map((sh, idx) => {
        const boxW = (sh.widthPct / 100) * logicalW;
        const boxH = (sh.heightPct / 100) * logicalH;
        const wrapStyleParts = [
          `left:${sh.leftPct}%`,
          `top:${sh.topPct}%`,
          `width:${sh.widthPct}%`,
          `height:${sh.heightPct}%`,
        ];
        if (sh.rotationDeg && Math.abs(sh.rotationDeg) > 0.05) {
          wrapStyleParts.push(`transform:rotate(${sh.rotationDeg}deg)`);
        }
        const wrapStyle = `${wrapStyleParts.join(';')};`;

        if (sh.kind === 'image') {
          const src = sh.imageDataUri || resolveMediaUriSync(sh.mediaPath);
          const flipCss =
            sh.flipH || sh.flipV
              ? `transform:scale(${sh.flipH ? -1 : 1},${sh.flipV ? -1 : 1});`
              : '';
          const borderCss = sh.strokeColor
            ? `border:${Math.max(1, ptToPx(sh.strokeWidthPt ?? 1))}px ${sh.strokeDash === 'dash' ? 'dashed' : sh.strokeDash === 'dot' ? 'dotted' : 'solid'} ${escapeHtml(sh.strokeColor)};`
            : '';
          const mediaAttr = sh.mediaPath ? ` data-media-path="${escapeHtml(sh.mediaPath)}"` : '';
          const srcAttr = src ? ` src="${escapeHtml(src)}"` : '';

          if (sh.cropPct) {
            const [ct, cr, cb, cl] = sh.cropPct;
            const visW = Math.max(0.05, 1 - (cl + cr) / 100);
            const visH = Math.max(0.05, 1 - (ct + cb) / 100);
            const wPct = (100 / visW).toFixed(2);
            const hPct = (100 / visH).toFixed(2);
            const mLeft = (-(cl / 100) * (100 / visW)).toFixed(2);
            const mTop = (-(ct / 100) * (100 / visH)).toFixed(2);
            return `<div class="slide-shape" style="${wrapStyle}overflow:hidden;${borderCss}"><img style="position:relative;display:block;width:${wPct}%;height:${hPct}%;left:${mLeft}%;top:${mTop}%;max-width:none;object-fit:fill;${flipCss}"${srcAttr}${mediaAttr} alt="" /></div>`;
          }
          return `<div class="slide-shape" style="${wrapStyle}${borderCss}"><img style="display:block;width:100%;height:100%;object-fit:fill;${flipCss}"${srcAttr}${mediaAttr} alt="" /></div>`;
        }

        if (sh.kind === 'table') {
          const colGroup =
            sh.tableColWidthsPct && sh.tableColWidthsPct.length > 0
              ? `<colgroup>${sh.tableColWidthsPct.map((w) => `<col style="width:${w}%">`).join('')}</colgroup>`
              : '';

          let tbodyHtml = '';
          if (sh.tableCells && sh.tableCells.length > 0) {
            tbodyHtml = sh.tableCells
              .map((row, rIdx) => {
                const rowH = sh.tableRowHeightsPt?.[rIdx];
                const trStyle = rowH ? ` style="height:${ptToPx(rowH)}px"` : '';
                const tds = row
                  .map((cell) => {
                    const tdStyles: string[] = [];
                    if (cell.fillCss) tdStyles.push(`background:${escapeHtml(cell.fillCss)}`);
                    if (cell.borderColor) tdStyles.push(`border-color:${escapeHtml(cell.borderColor)}`);
                    if (cell.vAlign) tdStyles.push(`vertical-align:${cell.vAlign}`);
                    const cs = cell.colSpan && cell.colSpan > 1 ? ` colspan="${cell.colSpan}"` : '';
                    const rs = cell.rowSpan && cell.rowSpan > 1 ? ` rowspan="${cell.rowSpan}"` : '';
                    const stAttr = tdStyles.length ? ` style="${tdStyles.join(';')}"` : '';
                    const inner =
                      cell.paragraphs && cell.paragraphs.length > 0
                        ? renderParagraphsHtml(cell.paragraphs, { defaultFontPt: 12 })
                        : escapeHtml(cell.text);
                    return `<td${cs}${rs}${stAttr}>${inner}</td>`;
                  })
                  .join('');
                return `<tr${trStyle}>${tds}</tr>`;
              })
              .join('');
          } else if (sh.tableRows) {
            tbodyHtml = sh.tableRows
              .map((r) => `<tr>${r.map((c) => `<td>${escapeHtml(c)}</td>`).join('')}</tr>`)
              .join('');
          }
          return `<div class="slide-shape slide-table-wrap" style="${wrapStyle}"><table>${colGroup}<tbody>${tbodyHtml}</tbody></table></div>`;
        }

        // Vector shape / connector / text box
        const isImageFilledShape = Boolean(sh.mediaPath && (sh.fillCss?.startsWith('data:') || !sh.fillGradient));
        let vectorBgHtml = '';
        if (isImageFilledShape && sh.mediaPath) {
          const fillSrc = sh.fillCss?.startsWith('data:') ? sh.fillCss : resolveMediaUriSync(sh.mediaPath);
          const radius = sh.prstGeom === 'ellipse' || sh.prstGeom === 'oval' ? 'border-radius:50%;' : '';
          vectorBgHtml = `<img class="slide-shape-fill-img" style="${radius}"${fillSrc ? ` src="${escapeHtml(fillSrc)}"` : ''} data-media-path="${escapeHtml(sh.mediaPath)}" alt="" />`;
          if (sh.strokeColor) {
            vectorBgHtml += renderVectorShapeSvg(
              { ...sh, fillCss: undefined, fillHex: undefined, fillGradient: undefined },
              boxW,
              boxH,
              `${isThumb ? 'th' : 'st'}-s${s.slideNumber}-${idx}`,
            );
          }
        } else {
          vectorBgHtml = renderVectorShapeSvg(
            sh,
            boxW,
            boxH,
            `${isThumb ? 'th' : 'st'}-s${s.slideNumber}-${idx}`,
          );
        }

        let textOverlayHtml = '';
        if (sh.paragraphs && sh.paragraphs.length > 0) {
          const pad = sh.padPt ?? [3.6, 7.2, 3.6, 7.2];
          const textStyles = [
            `justify-content:${sh.vAlign === 'middle' ? 'center' : sh.vAlign === 'bottom' ? 'flex-end' : 'flex-start'}`,
            `padding:${ptToPx(pad[0])}px ${ptToPx(pad[1])}px ${ptToPx(pad[2])}px ${ptToPx(pad[3])}px`,
          ];
          if (sh.vert === 'eaVert' || sh.vert === 'vert') {
            textStyles.push('writing-mode:vertical-rl');
          } else if (sh.vert === 'vert270') {
            textStyles.push('writing-mode:vertical-rl;transform:rotate(180deg)');
          }
          const parasHtml = renderParagraphsHtml(sh.paragraphs, {
            fontScale: sh.fontScale ?? 1,
            wrap: sh.wrap ?? 'square',
          });
          textOverlayHtml = `<div class="slide-shape-text" style="${textStyles.join(';')}">${parasHtml}</div>`;
        }

        return `<div class="slide-shape" style="${wrapStyle}">${vectorBgHtml}${textOverlayHtml}</div>`;
      })
      .join('');

    const bgAttrs: string[] = [];
    const bgStyles: string[] = [`width:${logicalW}px`, `height:${logicalH}px`];
    if (s.backgroundMediaPath) {
      const bgUri = s.backgroundCss?.startsWith('data:')
        ? s.backgroundCss
        : resolveMediaUriSync(s.backgroundMediaPath);
      bgAttrs.push(`data-bg-media-path="${escapeHtml(s.backgroundMediaPath)}"`);
      if (bgUri) {
        bgStyles.push(`background-image:url("${escapeHtml(bgUri)}")`, 'background-size:100% 100%', 'background-repeat:no-repeat');
      }
    } else if (s.backgroundCss) {
      if (s.backgroundCss.startsWith('data:')) {
        bgStyles.push(`background-image:url("${escapeHtml(s.backgroundCss)}")`, 'background-size:100% 100%', 'background-repeat:no-repeat');
      } else {
        bgStyles.push(`background:${escapeHtml(s.backgroundCss)}`);
      }
    }

    const bgAttrStr = bgAttrs.length ? ` ${bgAttrs.join(' ')}` : '';
    return `<div class="slide-canvas" style="${bgStyles.join(';')}"${bgAttrStr}><div class="slide-inner">${shapesHtml}</div></div>`;
  }

  function applyStageAndThumbScales() {
    if (destroyed) return;
    const scrollEl = container.querySelector<HTMLElement>('#slide-stage-scroll');
    const stageWrap = container.querySelector<HTMLElement>('#slide-stage-wrap');
    const stageCanvas = stageWrap?.querySelector<HTMLElement>('.slide-canvas');

    if (scrollEl && stageWrap && stageCanvas) {
      const availW = Math.max(200, scrollEl.clientWidth - 40);
      const availH = Math.max(160, scrollEl.clientHeight - 56);
      const fitScale =
        scrollEl.clientHeight > 120
          ? Math.min(1.35, availW / logicalW, availH / logicalH)
          : Math.min(1.35, availW / logicalW);
      const scale = Math.max(0.12, currentZoom === 'fit' ? fitScale : currentZoom);
      stageWrap.style.width = `${Math.round(logicalW * scale)}px`;
      stageWrap.style.height = `${Math.round(logicalH * scale)}px`;
      stageCanvas.style.transform = `scale(${scale.toFixed(4)})`;
    }

    const firstThumbBox = container.querySelector<HTMLElement>('.slide-thumb-box');
    const thumbW = firstThumbBox?.clientWidth || 0;
    if (thumbW > 10) {
      const thumbScale = thumbW / logicalW;
      container.querySelectorAll<HTMLElement>('.slide-thumb-box .slide-canvas').forEach((c) => {
        c.style.transform = `scale(${thumbScale.toFixed(4)})`;
      });
    }
  }

  function bindEditHandlers() {
    const activeSlide = slides[activeSlideNum - 1];
    if (currentMode !== 'edit' || !activeSlide) return;

    const saveBtn = container.querySelector('#sl-save-draft');
    const addBtn = container.querySelector('#sl-add-slide');
    saveBtn?.addEventListener('click', async () => {
      const title = container.querySelector<HTMLInputElement>('#sl-title')!.value;
      const bodyLines = container.querySelector<HTMLTextAreaElement>('#sl-body')!.value.split(/\r?\n/);
      await mcp.callTool('app_save_pptx_edits', {
        path: filePath,
        mode: 'draft',
        summary: `编辑第 ${activeSlideNum} 页幻灯片`,
        updateSlides: [{ slideNumber: activeSlideNum, title, bodyLines }],
      });
      opts.onToast?.('幻灯片改动已暂存到 Worktree');
      opts.onWorktreeChanged?.();
      await loadAndRenderPresentation();
    });

    addBtn?.addEventListener('click', async () => {
      await mcp.callTool('app_save_pptx_edits', {
        path: filePath,
        mode: 'draft',
        summary: '新增幻灯片',
        appendSlides: [{ title: `第 ${slides.length + 1} 页`, bullets: ['点击编辑模式修改内容'] }],
      });
      activeSlideNum = slides.length + 1;
      opts.onWorktreeChanged?.();
      await loadAndRenderPresentation();
    });
  }

  function renderEditPanelHtml(activeSlide: PptxSlideModel | undefined): string {
    if (currentMode !== 'edit' || !activeSlide) return '';
    return `
      <div class="slide-edit-panel">
        <input id="sl-title" class="path-input" value="${escapeHtml(activeSlide.title)}" placeholder="幻灯片标题…" />
        <textarea id="sl-body" class="edit-textarea" rows="3" placeholder="每行一条要点…">${escapeHtml(
          activeSlide.plainText
            .split('\n')
            .slice(1)
            .join('\n'),
        )}</textarea>
        <div style="display:flex;gap:6px">
          <button id="sl-save-draft" class="btn-sm primary">保存本页到草稿</button>
          <button id="sl-add-slide" class="btn-sm">+ 新建下一页</button>
        </div>
      </div>`;
  }

  function updateActiveSlideStage() {
    if (destroyed || !deck) return;
    activeSlideNum = Math.max(1, Math.min(slides.length || 1, activeSlideNum));
    opts.onSlideChange?.(activeSlideNum, slides.length || 1);

    const activeSlide = slides[activeSlideNum - 1];
    const stageWrap = container.querySelector<HTMLElement>('#slide-stage-wrap');
    const editHost = container.querySelector<HTMLElement>('#slide-edit-host');

    if (editHost) {
      editHost.innerHTML = renderEditPanelHtml(activeSlide);
      bindEditHandlers();
    }

    if (stageWrap) {
      stageWrap.innerHTML = activeSlide
        ? renderSlideDom(activeSlide, false)
        : '<div class="empty-hint">空演示文稿</div>';
    }

    container.querySelectorAll<HTMLButtonElement>('.slide-thumb').forEach((btn) => {
      const num = Number(btn.dataset.slide);
      const isActive = num === activeSlideNum;
      btn.classList.toggle('active', isActive);
      if (isActive) {
        btn.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      }
    });

    applyStageAndThumbScales();
    hydrateLazyMediaInDom();
  }

  function renderFullWorkbench() {
    if (destroyed || !deck) return;
    resizeObs?.disconnect();
    resizeObs = null;

    logicalW = Math.max(320, Math.round((deck.widthPt || 960) * PT_TO_PX));
    logicalH = Math.max(180, Math.round((deck.heightPt || 540) * PT_TO_PX));
    const ratio = deck.heightPt > 0 ? (deck.heightPt / deck.widthPt) * 100 : 56.25;

    activeSlideNum = Math.max(1, Math.min(slides.length || 1, activeSlideNum));
    opts.onSlideChange?.(activeSlideNum, slides.length || 1);

    const activeSlide = slides[activeSlideNum - 1];
    const thumbsHtml = slides
      .map(
        (s) => `
        <button class="slide-thumb ${s.slideNumber === activeSlideNum ? 'active' : ''}" data-slide="${s.slideNumber}">
          <span class="slide-thumb-num">${s.slideNumber}</span>
          <div class="slide-thumb-box" style="padding-bottom:${ratio.toFixed(3)}%">${renderSlideDom(s, true)}</div>
        </button>`,
      )
      .join('');

    container.innerHTML = `
      <div class="slide-workbench">
        <div class="slide-strip">${thumbsHtml}</div>
        <div class="slide-main">
          <div id="slide-edit-host">${renderEditPanelHtml(activeSlide)}</div>
          <div id="slide-stage-scroll" class="office-scroll slide-stage-scroll">
            <div id="slide-stage-wrap" class="slide-stage-wrap">
              ${activeSlide ? renderSlideDom(activeSlide, false) : '<div class="empty-hint">空演示文稿</div>'}
            </div>
          </div>
        </div>
      </div>
    `;

    container.querySelectorAll<HTMLButtonElement>('.slide-thumb').forEach((btn) => {
      btn.addEventListener('click', () => {
        const nextNum = Number(btn.dataset.slide) || 1;
        if (nextNum === activeSlideNum) return;
        activeSlideNum = nextNum;
        updateActiveSlideStage();
      });
    });

    bindEditHandlers();
    applyStageAndThumbScales();
    hydrateLazyMediaInDom();

    const scrollEl = container.querySelector<HTMLElement>('#slide-stage-scroll');
    const stripEl = container.querySelector<HTMLElement>('.slide-strip');
    if (typeof ResizeObserver === 'function') {
      resizeObs = new ResizeObserver(() => {
        applyStageAndThumbScales();
      });
      if (scrollEl) resizeObs.observe(scrollEl);
      if (stripEl) resizeObs.observe(stripEl);
    }
  }

  async function loadAndRenderPresentation() {
    container.innerHTML = `<div class="office-scroll"><div class="office-loading">正在解析 PowerPoint 幻灯片…</div></div>`;
    let res: PptxDeckData;
    if (isLegacy) {
      res = await mcp.callTool<PptxDeckData>('app_render_legacy_ppt', { path: filePath });
      if (res.delegateKind === 'pptx') {
        isLegacy = false;
        res = await mcp.callTool<PptxDeckData>('app_render_pptx', { path: filePath, useDraft: true });
      }
    } else {
      res = await mcp.callTool<PptxDeckData>('app_render_pptx', { path: filePath, useDraft: true });
    }
    if (destroyed) return;

    deck = res;
    slides = res.slides || [];
    if (res.mediaMap) {
      for (const [k, v] of Object.entries(res.mediaMap)) {
        resolvedMediaCache.set(k, v);
      }
    }

    opts.onOutline?.(
      slides.map((s) => ({
        title: `${s.slideNumber}. ${s.title}`,
        level: 1,
        page: s.slideNumber,
      })),
    );

    renderFullWorkbench();
  }

  async function renderCompareView() {
    resizeObs?.disconnect();
    resizeObs = null;
    container.innerHTML = `<div class="office-scroll"><div class="office-loading">正在计算幻灯片差异…</div></div>`;
    const diff = await mcp.callTool<{
      hasDraft: boolean;
      changedCount?: number;
      changedSlides?: Array<{ slideNumber: number; before: string; after: string }>;
    }>('app_worktree_action', { action: 'diff', path: filePath });
    if (destroyed) return;
    if (!diff.hasDraft) {
      container.innerHTML = `<div class="empty-hint" style="padding:36px">当前演示文稿没有待审核的 Worktree 更改。</div>`;
      return;
    }
    const items = (diff.changedSlides || [])
      .map(
        (s) => `
        <div class="diff-card">
          <div class="diff-meta">第 ${s.slideNumber} 页</div>
          <div class="diff-before">- ${escapeHtml(s.before || '(空)')}</div>
          <div class="diff-after">+ ${escapeHtml(s.after || '(空)')}</div>
        </div>`,
      )
      .join('');
    container.innerHTML = `
      <div class="subtoolbar">
        <span>PPT Worktree 变更对比（${diff.changedCount ?? 0} 页变化）</span>
        <span class="spacer"></span>
        <button id="sl-back" class="btn-sm primary">返回幻灯片</button>
      </div>
      <div class="editor-canvas"><div class="editor-sheet">${items}</div></div>
    `;
    container.querySelector('#sl-back')!.addEventListener('click', () => void setMode('print'));
  }

  function onKeyDown(ev: KeyboardEvent) {
    if (destroyed || currentMode === 'compare' || !container.isConnected || slides.length === 0) return;
    const target = ev.target as HTMLElement | null;
    if (
      target &&
      (target.tagName === 'INPUT' ||
        target.tagName === 'TEXTAREA' ||
        target.tagName === 'SELECT' ||
        target.isContentEditable)
    ) {
      return;
    }
    if (ev.key === 'ArrowLeft' || ev.key === 'PageUp') {
      if (activeSlideNum > 1) {
        ev.preventDefault();
        activeSlideNum -= 1;
        updateActiveSlideStage();
      }
    } else if (ev.key === 'ArrowRight' || ev.key === 'PageDown') {
      if (activeSlideNum < slides.length) {
        ev.preventDefault();
        activeSlideNum += 1;
        updateActiveSlideStage();
      }
    }
  }

  if (!keyListenerBound) {
    keyListenerBound = true;
    document.addEventListener('keydown', onKeyDown);
  }

  async function setMode(mode: OfficeViewMode) {
    if (isLegacy && mode !== 'print') {
      currentMode = 'print';
      opts.onToast?.('旧版 .ppt 暂为只读预览，可通过右上角「打开方式」用 PowerPoint / WPS 编辑');
      return;
    }
    const prevMode = currentMode;
    currentMode = mode;
    if (mode === 'compare') {
      await renderCompareView();
    } else if (!deck || prevMode === 'compare') {
      await loadAndRenderPresentation();
    } else {
      updateActiveSlideStage();
    }
  }

  await loadAndRenderPresentation();

  return {
    setMode,
    setZoom(zoom) {
      currentZoom = zoom;
      applyStageAndThumbScales();
    },
    getZoom: () => currentZoom,
    goToSlide(num) {
      const clamped = Math.max(1, Math.min(slides.length || 1, num));
      if (clamped === activeSlideNum && container.querySelector('#slide-stage-wrap')) {
        return;
      }
      activeSlideNum = clamped;
      if (deck && currentMode !== 'compare' && container.querySelector('#slide-stage-wrap')) {
        updateActiveSlideStage();
      } else if (currentMode !== 'compare') {
        void loadAndRenderPresentation();
      }
    },
    getSlideInfo: () => ({ current: activeSlideNum, total: slides.length || 1 }),
    getContextSummary() {
      return slides.map((s) => `[Slide ${s.slideNumber}] ${s.plainText}`).join('\n\n').slice(0, 6000);
    },
    destroy() {
      destroyed = true;
      resizeObs?.disconnect();
      resizeObs = null;
      if (keyListenerBound) {
        keyListenerBound = false;
        document.removeEventListener('keydown', onKeyDown);
      }
      revokeCreatedBlobUrls();
    },
  };
}
