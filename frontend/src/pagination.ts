import { Extension } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet, EditorView } from '@tiptap/pm/view';

// ---------------------------------------------------------------------------
// Types & Constants
// ---------------------------------------------------------------------------

export interface PageSetupLike {
  page_size: string;
  orientation: 'portrait' | 'landscape';
  margin: string;
  header_text: string;
  footer_text: string;
  show_page_numbers: boolean;
  columns?: number;
  different_first_page?: boolean;
  margin_left_in?: number | null;
  margin_right_in?: number | null;
  margin_top_in?: number | null;
  margin_bottom_in?: number | null;
}

export interface PaginationInfo {
  pageCount: number;
  currentPage: number;
  viewMode: 'print' | 'continuous';
}

export interface PaginationOptions {
  getPageSetup: () => PageSetupLike;
  onPaginationChanged?: (info: PaginationInfo) => void;
}

interface PageRange {
  page: number;
  from: number;
  to: number;
}

interface AutoBreakSpec {
  blockIndex: number;
  pos: number;
  endingPage: number;
  startingPage: number;
  fillerPx: number;
  headerText: string;
  footerText: string;
  showPageNumbers: boolean;
}

interface PaginationPluginState {
  decorations: DecorationSet;
  breaks: AutoBreakSpec[];
  pageRanges: PageRange[];
  pageCount: number;
}

const PAGE_DIMENSIONS: Record<string, { width: number; height: number }> = {
  letter: { width: 816, height: 1056 },
  a4: { width: 794, height: 1122 },
  legal: { width: 816, height: 1344 },
  executive: { width: 696, height: 1008 },
  narrow: { width: 672, height: 1056 },
  wide: { width: 960, height: 1056 },
};

const MARGIN_PAD_Y: Record<string, number> = {
  normal: 96,
  narrow: 48,
  wide: 144,
};

export const paginationPluginKey = new PluginKey<PaginationPluginState>('pagination');

// ---------------------------------------------------------------------------
// Module-level State & Accessors
// ---------------------------------------------------------------------------

let currentViewMode: 'print' | 'continuous' = 'print';
let currentPageCount = 1;
let currentPageRanges: PageRange[] = [{ page: 1, from: 0, to: 0 }];
let activeEditorView: EditorView | null = null;
let activeOptions: PaginationOptions | null = null;
let pendingRafId: number | null = null;
let typingDebounceId: number | null = null;
let resizeDebounceId: number | null = null;
let isDispatchingPagination = false;
let suppressResizeUntil = 0;
let lastSignature = '';
let lastBlockHeights: number[] = [];
let lastBlockChildCount = 0;
let lastSetupKey = '';
let dirtyBlockIndices: Set<number> | null = null;

function resetPaginationCache(): void {
  dirtyBlockIndices = null;
  lastSetupKey = '';
  lastSignature = '';
}

export function setViewMode(mode: 'print' | 'continuous'): void {
  currentViewMode = mode === 'continuous' ? 'continuous' : 'print';
}

export function getViewMode(): 'print' | 'continuous' {
  return currentViewMode;
}

export function getPageCount(): number {
  return currentPageCount;
}

export function getCurrentPage(selectionPos: number): number {
  if (!currentPageRanges.length) return 1;
  const pos = Math.max(0, Number(selectionPos) || 0);
  let low = 0;
  let high = currentPageRanges.length;
  while (low + 1 < high) {
    const mid = (low + high) >>> 1;
    if (currentPageRanges[mid].from <= pos) low = mid;
    else high = mid;
  }
  return currentPageRanges[low].page;
}

export function refreshPagination(view?: EditorView): void {
  const target = view || activeEditorView;
  if (!target || (target as unknown as { isDestroyed?: boolean }).isDestroyed) return;
  resetPaginationCache();
  scheduleMeasure(target);
}

// ---------------------------------------------------------------------------
// Height & DOM Helpers
// ---------------------------------------------------------------------------

function computeBodyHeight(
  pageSize: string,
  orientation: 'portrait' | 'landscape',
  margin: string,
  setup: PageSetupLike
): number {
  const dims = PAGE_DIMENSIONS[String(pageSize || 'letter').toLowerCase()] || PAGE_DIMENSIONS.letter;
  const pageHeight = orientation === 'landscape' ? dims.width : dims.height;
  const padY = MARGIN_PAD_Y[String(margin || 'normal').toLowerCase()] ?? 72;
  const top = setup.margin_top_in ? setup.margin_top_in * 96 : padY;
  const bottom = setup.margin_bottom_in ? setup.margin_bottom_in * 96 : padY;
  return Math.max(96, pageHeight - top - bottom);
}

function createAutoBreakDOM(spec: AutoBreakSpec): HTMLElement {
  const wrap = document.createElement('div');
  wrap.className = 'auto-page-break-gap sheet-break-gap';
  wrap.contentEditable = 'false';
  wrap.setAttribute('data-pagination-widget', 'true');

  const filler = document.createElement('div');
  filler.className = 'auto-page-filler';
  filler.style.height = `${Math.round(spec.fillerPx)}px`;

  const footer = document.createElement('div');
  footer.className = 'sheet-break-footer';
  const footerText = document.createElement('span');
  footerText.className = 'sheet-break-footer-text';
  footerText.textContent = spec.footerText;
  const pageNum = document.createElement('span');
  pageNum.className = 'sheet-break-page-num';
  pageNum.textContent = spec.showPageNumbers ? `Page ${spec.endingPage}` : '';
  footer.appendChild(footerText);
  footer.appendChild(pageNum);

  const band = document.createElement('div');
  band.className = 'sheet-break-band';

  const header = document.createElement('div');
  header.className = 'sheet-break-header';
  const headerText = document.createElement('span');
  headerText.className = 'sheet-break-header-text';
  headerText.textContent = spec.headerText;
  header.appendChild(headerText);

  wrap.appendChild(filler);
  wrap.appendChild(footer);
  wrap.appendChild(band);
  wrap.appendChild(header);
  return wrap;
}

function updateExplicitBreakDOM(
  domNode: Node | null,
  headerText: string,
  footerText: string,
  pageNum: number,
  showPageNumbers: boolean
): void {
  if (!(domNode instanceof HTMLElement)) return;
  const footerEl = domNode.querySelector<HTMLElement>('.sheet-break-footer-text');
  if (footerEl && footerEl.textContent !== footerText) {
    footerEl.textContent = footerText;
  }
  const headerEl = domNode.querySelector<HTMLElement>('.sheet-break-header-text');
  if (headerEl && headerEl.textContent !== headerText) {
    headerEl.textContent = headerText;
  }
  const pageNumEl = domNode.querySelector<HTMLElement>('.sheet-break-page-num');
  const expectedPageLabel = showPageNumbers ? `Page ${pageNum}` : '';
  if (pageNumEl && pageNumEl.textContent !== expectedPageLabel) {
    pageNumEl.textContent = expectedPageLabel;
  }
}

// ---------------------------------------------------------------------------
// Measurement & Decoration Update
// ---------------------------------------------------------------------------

function measureBlockHeight(
  domNode: HTMLElement,
  marginsCache: Map<string, { mt: number; mb: number }>
): number {
  const styleAttr = domNode.getAttribute('style') || '';
  const key = `${domNode.tagName}|${domNode.className}|${styleAttr}`;
  let cached = marginsCache.get(key);
  if (!cached) {
    const style = window.getComputedStyle(domNode);
    cached = {
      mt: parseFloat(style.marginTop) || 0,
      mb: parseFloat(style.marginBottom) || 0,
    };
    marginsCache.set(key, cached);
  }
  return domNode.offsetHeight + cached.mt + cached.mb;
}

function measureAndUpdate(view: EditorView): void {
  if (!view || (view as unknown as { isDestroyed?: boolean }).isDestroyed) return;
  const opts = activeOptions;
  if (!opts) return;

  const setup = opts.getPageSetup();
  const pageSize = String(setup.page_size || 'Letter');
  const baseOrientation: 'portrait' | 'landscape' =
    setup.orientation === 'landscape' ? 'landscape' : 'portrait';
  const margin = String(setup.margin || 'Normal');
  const headerText = String(setup.header_text ?? '');
  const footerText = String(setup.footer_text ?? '');
  const showPageNumbers = setup.show_page_numbers !== false;

  const baseColumns: 1 | 2 | 3 = setup.columns === 2 || setup.columns === 3 ? setup.columns : 1;
  const diffFirstPage = Boolean(setup.different_first_page);
  const marginLeftKey = setup.margin_left_in ?? '';
  const marginRightKey = setup.margin_right_in ?? '';

  const setupKey = [
    currentViewMode,
    pageSize,
    baseOrientation,
    String(baseColumns),
    margin,
    String(setup.margin_top_in),
    String(setup.margin_bottom_in),
    String(marginLeftKey),
    String(marginRightKey),
    diffFirstPage ? '1' : '0',
    headerText,
    footerText,
    showPageNumbers ? '1' : '0',
  ].join('|');

  const { doc } = view.state;
  const defaultMarginsCache = new Map<string, { mt: number; mb: number }>();

  // O(1) same-height fast path: if child count matches, setup is unchanged,
  // and every touched top-level block kept its exact pixel height, pagination
  // breaks and break signatures cannot change.
  if (
    dirtyBlockIndices !== null &&
    dirtyBlockIndices.size > 0 &&
    setupKey === lastSetupKey &&
    doc.childCount === lastBlockChildCount &&
    lastBlockHeights.length === doc.childCount &&
    lastSignature !== ''
  ) {
    let canFastSkip = true;
    for (const idx of dirtyBlockIndices) {
      if (idx < 0 || idx >= doc.childCount) {
        canFastSkip = false;
        break;
      }
      const childNode = doc.child(idx);
      if (childNode.type.name === 'pageBreak' || childNode.type.name === 'sectionBreak') {
        canFastSkip = false;
        break;
      }
      let offset = 0;
      for (let i = 0; i < idx; i += 1) {
        offset += doc.child(i).nodeSize;
      }
      const domNode = view.nodeDOM(offset);
      if (!(domNode instanceof HTMLElement)) {
        canFastSkip = false;
        break;
      }
      const h = measureBlockHeight(domNode, defaultMarginsCache);
      if (h !== lastBlockHeights[idx]) {
        canFastSkip = false;
        break;
      }
    }
    if (canFastSkip) {
      dirtyBlockIndices.clear();
      return;
    }
  }

  let activeOrientation: 'portrait' | 'landscape' = baseOrientation;
  let activeColumns: 1 | 2 | 3 = baseColumns;
  let bodyHeight = computeBodyHeight(pageSize, activeOrientation, margin, setup);

  const breaks: AutoBreakSpec[] = [];
  const pageRanges: PageRange[] = [];
  const secSlices: Array<{ blockIndex: number; from: number; to: number; cols: 1 | 2 | 3; orient: 'portrait' | 'landscape' }> = [];

  let pageNum = 1;
  let acc = 0;
  let currentPageStart = 0;

  // Phase 1 (DOM reads only): gather top-level block nodes, DOM heights, and break offsets.
  interface MeasuredBlock {
    blockIndex: number;
    node: any;
    offset: number;
    domNode: Node | null;
    blockH: number;
  }
  const measuredBlocks: MeasuredBlock[] = [];
  const nextBlockHeights: number[] = [];
  doc.forEach((node, offset, blockIndex) => {
    const typeName = node.type.name;
    const domNode = view.nodeDOM(offset);
    let blockH = 0;
    if (typeName !== 'pageBreak' && typeName !== 'sectionBreak' && domNode instanceof HTMLElement) {
      blockH = measureBlockHeight(domNode, defaultMarginsCache);
    }
    nextBlockHeights.push(blockH);
    measuredBlocks.push({ blockIndex, node, offset, domNode, blockH });
  });

  lastBlockHeights = nextBlockHeights;
  lastBlockChildCount = doc.childCount;
  lastSetupKey = setupKey;
  dirtyBlockIndices = new Set<number>();

  const explicitUpdates: Array<{
    domNode: Node | null;
    headerText: string;
    effectiveFooter: string;
    fillerPx: number;
    pageNum: number;
    showBreakPageNum: boolean;
  }> = [];

  for (const item of measuredBlocks) {
    const { blockIndex, node, offset, domNode, blockH } = item;
    const typeName = node.type.name;

    if (typeName === 'pageBreak' || typeName === 'sectionBreak') {
      const effectiveFooter = diffFirstPage && pageNum === 1 ? '' : footerText;
      const showBreakPageNum = showPageNumbers && !(diffFirstPage && pageNum === 1);
      explicitUpdates.push({
        domNode,
        headerText,
        effectiveFooter,
        fillerPx: currentViewMode === "print" && activeColumns === 1 ? Math.max(0, bodyHeight - acc) : 0,
        pageNum,
        showBreakPageNum,
      });

      const nodeOri = node.attrs?.orientation;
      if (nodeOri === 'portrait' || nodeOri === 'landscape') {
        activeOrientation = nodeOri;
        bodyHeight = computeBodyHeight(pageSize, activeOrientation, margin, setup);
      }

      if (typeName === 'sectionBreak') {
        const rawCols = Number(node.attrs?.columns);
        if (rawCols === 1 || rawCols === 2 || rawCols === 3) {
          activeColumns = rawCols;
        }
      }

      const nextPos = offset + node.nodeSize;
      pageRanges.push({ page: pageNum, from: currentPageStart, to: nextPos });
      pageNum += 1;
      currentPageStart = nextPos;
      acc = 0;
      continue;
    }

    if (activeColumns !== baseColumns || activeOrientation !== baseOrientation) {
      secSlices.push({
        blockIndex,
        from: offset,
        to: offset + node.nodeSize,
        cols: activeColumns,
        orient: activeOrientation,
      });
    }

    if (currentViewMode === 'print') {
      const effectiveBodyHeight = bodyHeight * Math.max(1, activeColumns);
      if (acc > 0 && acc + blockH > effectiveBodyHeight) {
        if (activeColumns === 1) {
          const fillerPx = Math.max(0, effectiveBodyHeight - acc);
          const showBreakPageNum = showPageNumbers && !(diffFirstPage && pageNum === 1);
          breaks.push({
            blockIndex,
            pos: offset,
            endingPage: pageNum,
            startingPage: pageNum + 1,
            fillerPx,
            headerText,
            footerText: diffFirstPage && pageNum === 1 ? '' : footerText,
            showPageNumbers: showBreakPageNum,
          });
        }
        pageRanges.push({ page: pageNum, from: currentPageStart, to: offset });
        pageNum += 1;
        currentPageStart = offset;
        if (blockH > effectiveBodyHeight) {
          const extra = Math.ceil(blockH / effectiveBodyHeight) - 1;
          for (let e = 0; e < extra; e += 1) {
            const fracStart = Math.max(
              currentPageStart,
              offset + Math.min(node.nodeSize, Math.round((node.nodeSize * (e + 1)) / (extra + 1)))
            );
            pageRanges.push({ page: pageNum, from: currentPageStart, to: fracStart });
            pageNum += 1;
            currentPageStart = fracStart;
          }
          acc = blockH - extra * effectiveBodyHeight;
        } else {
          acc = blockH;
        }
      } else {
        acc += blockH;
        if (acc > effectiveBodyHeight) {
          const extra = Math.ceil(acc / effectiveBodyHeight) - 1;
          for (let e = 0; e < extra; e += 1) {
            const fracStart = Math.max(
              currentPageStart,
              offset + Math.min(node.nodeSize, Math.round((node.nodeSize * (e + 1)) / (extra + 1)))
            );
            pageRanges.push({ page: pageNum, from: currentPageStart, to: fracStart });
            pageNum += 1;
            currentPageStart = fracStart;
          }
          acc -= extra * effectiveBodyHeight;
        }
      }
    }
  }

  // Phase 2 (DOM writes after all reads): update explicit break labels.
  for (const upd of explicitUpdates) {
    if (upd.domNode instanceof HTMLElement) {
      const space = Math.round(upd.fillerPx) + "px";
      if (upd.domNode.style.paddingTop !== space) upd.domNode.style.paddingTop = space;
    }
    updateExplicitBreakDOM(
      upd.domNode,
      upd.headerText,
      upd.effectiveFooter,
      upd.pageNum,
      upd.showBreakPageNum
    );
  }

  pageRanges.push({ page: pageNum, from: currentPageStart, to: doc.content.size });
  const pageCount = Math.max(1, pageNum);

  currentPageCount = pageCount;
  currentPageRanges = pageRanges;

  const breaksSig = breaks
    .map((b) => `${b.blockIndex}:${b.endingPage}:${Math.round(b.fillerPx)}`)
    .join(',');
  const secSig = secSlices.map((s) => `${s.blockIndex}:${s.cols}:${s.orient}`).join(',');
  const signature = [
    setupKey,
    String(pageCount),
    breaksSig,
    secSig,
  ].join('|');

  const curDecos = paginationPluginKey.getState(view.state)?.decorations;
  const missingWidgets = breaks.length > 0 && (!curDecos || curDecos === DecorationSet.empty);
  if (signature === lastSignature && !missingWidgets) {
    return;
  }
  lastSignature = signature;

  const widgetDecos = breaks.map((b) =>
    Decoration.widget(b.pos, () => createAutoBreakDOM(b), {
      side: -1,
      ignoreSelection: true,
      key: `auto-break-${b.endingPage}-${b.blockIndex}-${Math.round(b.fillerPx)}-${b.showPageNumbers ? 1 : 0}-${b.headerText}|${b.footerText}`,
    })
  );
  const nodeDecos = secSlices.map((s) =>
    Decoration.node(s.from, s.to, {
      ...(s.cols !== baseColumns ? { 'data-sec-cols': String(s.cols) } : {}),
      'data-sec-orient': s.orient,
    })
  );
  const decorations = DecorationSet.create(doc, [...widgetDecos, ...nodeDecos]);

  const tr = view.state.tr
    .setMeta(paginationPluginKey, {
      decorations,
      breaks,
      pageRanges,
      pageCount,
    })
    .setMeta('addToHistory', false);
  isDispatchingPagination = true;
  suppressResizeUntil = performance.now() + 250;
  try {
    view.dispatch(tr);
  } finally {
    isDispatchingPagination = false;
  }

  opts.onPaginationChanged?.({
    pageCount,
    currentPage: getCurrentPage(view.state.selection.from),
    viewMode: currentViewMode,
  });
}

function scheduleMeasure(view: EditorView): void {
  if (typingDebounceId !== null) {
    window.clearTimeout(typingDebounceId);
    typingDebounceId = null;
  }
  if (pendingRafId !== null) return;
  pendingRafId = window.requestAnimationFrame(() => {
    pendingRafId = null;
    measureAndUpdate(view);
  });
}

function scheduleMeasureDebounced(view: EditorView, delayMs = 350): void {
  if (typingDebounceId !== null) {
    window.clearTimeout(typingDebounceId);
  }
  typingDebounceId = window.setTimeout(() => {
    typingDebounceId = null;
    scheduleMeasure(view);
  }, delayMs);
}

// ---------------------------------------------------------------------------
// TipTap PaginationExtension
// ---------------------------------------------------------------------------

export const PaginationExtension = Extension.create<PaginationOptions>({
  name: 'pagination',

  addOptions() {
    return {
      getPageSetup: () => ({
        page_size: 'Letter',
        orientation: 'portrait',
        margin: 'Normal',
        header_text: '',
        footer_text: '',
        show_page_numbers: true,
      }),
      onPaginationChanged: undefined,
    };
  },

  addProseMirrorPlugins() {
    activeOptions = this.options;

    return [
      new Plugin<PaginationPluginState>({
        key: paginationPluginKey,

        state: {
          init() {
            return {
              decorations: DecorationSet.empty,
              breaks: [],
              pageRanges: [{ page: 1, from: 0, to: 0 }],
              pageCount: 1,
            };
          },
          apply(tr, prev, oldState, newState) {
            const meta = tr.getMeta(paginationPluginKey) as PaginationPluginState | undefined;
            if (meta) {
              return meta;
            }
            if (tr.docChanged) {
              const mappedRanges = prev.pageRanges.map((r) => ({
                page: r.page,
                from: r.from > 0 ? tr.mapping.map(r.from, 1) : 0,
                to: tr.mapping.map(r.to, 1),
              }));
              currentPageRanges = mappedRanges;

              if (tr.doc.childCount !== oldState.doc.childCount) {
                dirtyBlockIndices = null;
              } else if (dirtyBlockIndices !== null) {
                for (let i = 0; i < tr.steps.length; i += 1) {
                  const stepAny = tr.steps[i] as unknown as { from?: unknown; to?: unknown; pos?: unknown };
                  const rest = tr.mapping.slice(i);
                  let rawFrom = -1;
                  let rawTo = -1;
                  if (typeof stepAny.from === 'number' && typeof stepAny.to === 'number') {
                    rawFrom = stepAny.from;
                    rawTo = stepAny.to;
                  } else if (typeof stepAny.pos === 'number') {
                    rawFrom = stepAny.pos;
                    rawTo = stepAny.pos;
                  } else {
                    dirtyBlockIndices = null;
                    break;
                  }
                  const mFrom = Math.max(0, Math.min(newState.doc.content.size, rest.map(rawFrom, -1)));
                  const mTo = Math.max(0, Math.min(newState.doc.content.size, rest.map(rawTo, 1)));
                  const $a = newState.doc.resolve(Math.min(mFrom, mTo));
                  const $b = newState.doc.resolve(Math.max(mFrom, mTo));
                  if ($a.depth < 1 || $b.depth < 1) {
                    dirtyBlockIndices = null;
                    break;
                  }
                  const lo = Math.min($a.index(0), $b.index(0));
                  const hi = Math.max($a.index(0), $b.index(0));
                  for (let k = lo; k <= hi; k += 1) {
                    dirtyBlockIndices.add(k);
                  }
                  if (dirtyBlockIndices.size > 4) {
                    dirtyBlockIndices = null;
                    break;
                  }
                }
              }

              return {
                ...prev,
                decorations: prev.decorations.map(tr.mapping, tr.doc),
                pageRanges: mappedRanges,
              };
            }
            return prev;
          },
        },

        props: {
          decorations(state) {
            return paginationPluginKey.getState(state)?.decorations ?? DecorationSet.empty;
          },
        },

        view(editorView) {
          activeEditorView = editorView;
          resetPaginationCache();

          let resizeObserver: ResizeObserver | null = null;
          if (typeof ResizeObserver !== 'undefined') {
            resizeObserver = new ResizeObserver((entries) => {
              if (isDispatchingPagination || performance.now() < suppressResizeUntil) return;
              for (const entry of entries) {
                const target = entry.target as HTMLElement | null;
                if (target && target.closest?.('[data-pagination-widget="true"]')) {
                  continue;
                }
                resetPaginationCache();
                if (resizeDebounceId !== null) {
                  window.clearTimeout(resizeDebounceId);
                }
                resizeDebounceId = window.setTimeout(() => {
                  resizeDebounceId = null;
                  scheduleMeasure(editorView);
                }, 120);
                break;
              }
            });
            resizeObserver.observe(editorView.dom);
          }

          scheduleMeasure(editorView);

          return {
            update(view, prevState) {
              if (!view.state.doc.eq(prevState.doc)) {
                scheduleMeasureDebounced(view, 350);
              }
            },
            destroy() {
              if (pendingRafId !== null) {
                window.cancelAnimationFrame(pendingRafId);
                pendingRafId = null;
              }
              if (typingDebounceId !== null) {
                window.clearTimeout(typingDebounceId);
                typingDebounceId = null;
              }
              if (resizeDebounceId !== null) {
                window.clearTimeout(resizeDebounceId);
                resizeDebounceId = null;
              }
              resizeObserver?.disconnect();
              if (activeEditorView === editorView) {
                activeEditorView = null;
              }
            },
          };
        },
      }),
    ];
  },
});
