import { Editor } from '@tiptap/core';
import Color from '@tiptap/extension-color';
import FontFamily from '@tiptap/extension-font-family';
import Highlight from '@tiptap/extension-highlight';
import Link from '@tiptap/extension-link';
import Placeholder from '@tiptap/extension-placeholder';
import Subscript from '@tiptap/extension-subscript';
import Superscript from '@tiptap/extension-superscript';
import TableRow from '@tiptap/extension-table-row';
import TaskItem from '@tiptap/extension-task-item';
import TaskList from '@tiptap/extension-task-list';
import TextAlign from '@tiptap/extension-text-align';
import TextStyle from '@tiptap/extension-text-style';
import Underline from '@tiptap/extension-underline';
import { closeHistory, undoDepth, redoDepth } from '@tiptap/pm/history';
import { NodeSelection, TextSelection } from '@tiptap/pm/state';
import StarterKit from '@tiptap/starter-kit';

import {
  initQtBridge,
  notifyAddDictionaryWord,
  notifyCommentClicked,
  notifyContentChanged,
  notifyEditLinkRequested,
  notifyHeaderFooterChanged,
  notifyOpenLink,
  notifyOutline,
  notifyRulerMarginsChanged,
  notifySelectionState,
  notifySpellSuggestionsRequest,
  notifySpellcheckRequest,
  notifyStats,
  notifyTrackChanges,
} from './bridge';
import {
  Caption,
  CaptionNumberingExtension,
  CommentMark,
  CrossRef,
  CustomParagraph,
  CustomTable,
  CustomTableCell,
  CustomTableHeader,
  FontSize,
  Footnote,
  FootnoteNumberingExtension,
  MathBlock,
  MathInline,
  PageBreak,
  ParagraphLayout,
  ResizableImage,
  SectionBreak,
  ShapeBlock,
  TocBlock,
  TocSyncExtension,
  getNonDeletedText,
  normalizeShapeAttrs,
  setCaptionNumberingLocked,
  setResolvedComments,
  syncFootnotesPanel,
  syncResolvedCommentDOM,
} from './extensions';
import {
  PaginationExtension,
  getCurrentPage,
  getPageCount,
  getViewMode,
  refreshPagination,
  setViewMode as setPaginationViewMode,
} from './pagination';
import { initRuler, setRulerVisible as setRulerDisplay, syncRuler } from './ruler';
import {
  SpellcheckExtension,
  acceptDictionaryWord as acceptDictionaryWordInView,
  applySpellSuggestions as applySpellSuggestionsToView,
  applySpellcheckResults as applySpellcheckResultsToView,
  closeSpellcheckPopover,
  getSpellcheckAtPos,
  ignoreSpellcheckWord,
  isSpellcheckPopoverOpen,
  resetSpellcheckDocumentState,
  setSpellcheckEnabled as setSpellcheckViewEnabled,
} from './spellcheck';
import './styles.css';
import {
  DeletionMark,
  InsertionMark,
  SuggestionHunk,
  TrackChangesExtension,
  acceptAllChanges,
  acceptChange,
  applyStructuredTrackChanges as applyStructuredTrackChangesToEditor,
  applySuggestionHunks,
  applyTrackedTextReplacement,
  listTrackChanges,
  rejectAllChanges,
  rejectChange,
} from './trackChanges';

// ---------------------------------------------------------------------------
// State & Page Setup
// ---------------------------------------------------------------------------

interface PageSetup {
  page_size: string;
  orientation: 'portrait' | 'landscape';
  margin: string;
  header_text: string;
  footer_text: string;
  show_page_numbers: boolean;
  columns?: number;
  different_first_page?: boolean;
  first_page_header?: string;
  first_page_footer?: string;
  margin_left_in?: number | null;
  margin_right_in?: number | null;
  margin_top_in?: number | null;
  margin_bottom_in?: number | null;
  [key: string]: unknown;
}

const DEFAULT_PAGE_SETUP: PageSetup = {
  page_size: 'Letter',
  orientation: 'portrait',
  margin: 'Normal',
  header_text: '',
  footer_text: '',
  show_page_numbers: true,
  columns: 1,
  different_first_page: false,
  first_page_header: '',
  first_page_footer: '',
  margin_left_in: null,
  margin_right_in: null,
  margin_top_in: null,
  margin_bottom_in: null,
};

let currentPageSetup: PageSetup = { ...DEFAULT_PAGE_SETUP };
let currentComments: Array<Record<string, unknown>> = [];
let currentZoom = 1;
let isDirty = false;
let suppressDirty = false;
let lastCanUndo = false;
let lastCanRedo = false;
let lastSelectionStateJson = '';
let lastOutlineJson = '';
let lastStatsJson = '';
let lastTrackChangesJson = '';
let derivedScanTimer: number | null = null;
let scrollRafPending = false;

const VALID_PAGE_SIZES = new Set(['Letter', 'A4', 'Legal', 'Executive', 'Narrow', 'Wide']);
const VALID_MARGINS = new Set(['Normal', 'Narrow', 'Wide']);

const pageSheetEl = document.getElementById('page-sheet') as HTMLDivElement;
const pageHeaderEl = document.getElementById('page-header') as HTMLDivElement;
const pageFooterEl = document.getElementById('page-footer') as HTMLDivElement;
const pageMetricsBadgeEl = document.getElementById('page-metrics-badge') as HTMLSpanElement;
const pageNumberIndicatorEl = document.getElementById('page-number-indicator') as HTMLSpanElement;

const imageBarEl = document.getElementById('floating-image-bar') as HTMLDivElement;
const imageCaptionRowEl = document.getElementById('image-caption-row') as HTMLDivElement;
const imageCaptionInputEl = document.getElementById('image-caption-input') as HTMLInputElement;
const imageCaptionApplyBtn = document.getElementById('image-caption-apply') as HTMLButtonElement;
const imageCaptionClearBtn = document.getElementById('image-caption-clear') as HTMLButtonElement;
let imageCaptionEditorOpen = false;

const shapeBarEl = document.getElementById('floating-shape-bar') as HTMLDivElement;
const shapeStrokeInputEl = document.getElementById('shape-stroke-color') as HTMLInputElement;
const shapeFillInputEl = document.getElementById('shape-fill-color') as HTMLInputElement;
const shapeLabelRowEl = document.getElementById('shape-label-row') as HTMLDivElement;
const shapeLabelInputEl = document.getElementById('shape-label-input') as HTMLInputElement;
const shapeLabelApplyBtn = document.getElementById('shape-label-apply') as HTMLButtonElement;
const shapeLabelClearBtn = document.getElementById('shape-label-clear') as HTMLButtonElement;
let shapeLabelEditorOpen = false;

const linkBarEl = document.getElementById('floating-link-bar') as HTMLDivElement | null;
const linkBarUrlEl = document.getElementById('link-bar-url') as HTMLSpanElement | null;
const linkOpenBtn = document.getElementById('link-btn-open') as HTMLButtonElement | null;
const linkEditBtn = document.getElementById('link-btn-edit') as HTMLButtonElement | null;
const linkCopyBtn = document.getElementById('link-btn-copy') as HTMLButtonElement | null;
const linkRemoveBtn = document.getElementById('link-btn-remove') as HTMLButtonElement | null;
let activeLinkAnchorEl: HTMLElement | null = null;
let activeLinkHref = '';
let activeLinkText = '';

// ---------------------------------------------------------------------------
// Document Sanitization (aligns Python AST output with TipTap leaf atoms)
// ---------------------------------------------------------------------------

function sanitizeProseMirrorNode(node: any): any {
  if (!node || typeof node !== 'object') return null;
  const copy: any = { ...node };

  if (copy.type === 'text') {
    if (typeof copy.text !== 'string' || copy.text.length === 0) {
      return null;
    }
    return copy;
  }

  if (copy.type === 'mathBlock' || copy.type === 'mathInline') {
    const fallbackText = Array.isArray(copy.content)
      ? copy.content.map((c: any) => (c && typeof c.text === 'string' ? c.text : '')).join('')
      : '';
    const latex = (copy.attrs && typeof copy.attrs.latex === 'string' ? copy.attrs.latex : '') || fallbackText;
    copy.attrs = { ...(copy.attrs || {}), latex };
    delete copy.content;
    return copy;
  }

  if (copy.type === 'sectionBreak') {
    const ori = copy.attrs?.orientation === 'landscape' ? 'landscape' : 'portrait';
    const rawCols = Number(copy.attrs?.columns);
    const cols = rawCols === 2 || rawCols === 3 ? rawCols : 1;
    const breakType =
      typeof copy.attrs?.breakType === 'string' && copy.attrs.breakType.trim()
        ? copy.attrs.breakType.trim()
        : 'nextPage';
    copy.attrs = { ...(copy.attrs || {}), orientation: ori, columns: cols, breakType };
    delete copy.content;
    return copy;
  }

  if (copy.type === 'crossRef') {
    copy.attrs = {
      targetId: String(copy.attrs?.targetId || ''),
      label: String(copy.attrs?.label || 'Figure'),
      display: String(copy.attrs?.display || '[Ref]'),
    };
    delete copy.content;
    return copy;
  }

  if (copy.type === 'pageBreak') {
    const ori =
      copy.attrs?.orientation === 'portrait' || copy.attrs?.orientation === 'landscape'
        ? copy.attrs.orientation
        : null;
    copy.attrs = { ...(copy.attrs || {}), orientation: ori };
    delete copy.content;
    return copy;
  }

  if (copy.type === 'shapeBlock') {
    copy.attrs = normalizeShapeAttrs(copy.attrs as Record<string, unknown>);
    delete copy.content;
    return copy;
  }

  if (copy.type === 'footnote') {
    const kind = String(copy.attrs?.kind || '').toLowerCase() === 'endnote' ? 'endnote' : 'footnote';
    const rawNum = Number(copy.attrs?.number);
    copy.attrs = {
      id: String(copy.attrs?.id || ''),
      number: Number.isFinite(rawNum) && rawNum > 0 ? Math.floor(rawNum) : 1,
      text: String(copy.attrs?.text || ''),
      kind,
    };
    delete copy.content;
    return copy;
  }

  if (copy.type === 'tocBlock') {
    const rawMax = Number(copy.attrs?.maxLevel);
    copy.attrs = {
      title: String(copy.attrs?.title || 'Table of Contents'),
      maxLevel: Number.isFinite(rawMax) && rawMax >= 1 && rawMax <= 6 ? Math.floor(rawMax) : 3,
      entries: Array.isArray(copy.attrs?.entries) ? copy.attrs.entries : [],
    };
    delete copy.content;
    return copy;
  }

  if (copy.type === 'table') {
    const tableStyle =
      typeof copy.attrs?.tableStyle === 'string' && copy.attrs.tableStyle.trim()
        ? copy.attrs.tableStyle.trim()
        : 'modern';
    copy.attrs = { ...(copy.attrs || {}), tableStyle };
  }

  if (Array.isArray(copy.content)) {
    const cleaned = copy.content.map(sanitizeProseMirrorNode).filter(Boolean);
    if (copy.type === 'doc' && cleaned.length === 0) {
      copy.content = [{ type: 'paragraph' }];
    } else if (cleaned.length > 0) {
      copy.content = cleaned;
    } else {
      delete copy.content;
    }
  } else if (copy.type === 'doc') {
    copy.content = [{ type: 'paragraph' }];
  }

  return copy;
}

// ---------------------------------------------------------------------------
// Editor Initialization
// ---------------------------------------------------------------------------

let selectionFrame = 0;
const editor = new Editor({
  element: document.getElementById('editor') as HTMLElement,
  extensions: [
    StarterKit.configure({
      paragraph: false,
      history: {
        depth: 200,
      },
    }),
    CustomParagraph,
    Underline,
    TextAlign.configure({
      types: ['heading', 'paragraph'],
    }),
    TextStyle,
    FontFamily,
    FontSize,
    Color,
    Highlight.configure({
      multicolor: true,
    }),
    Link.configure({
      openOnClick: false,
      autolink: true,
      linkOnPaste: true,
    }),
    ResizableImage.configure({
      inline: false,
      allowBase64: true,
    }),
    CustomTable.configure({
      resizable: true,
    }),
    TableRow,
    CustomTableHeader,
    CustomTableCell,
    TaskList,
    TaskItem.configure({
      nested: true,
    }),
    Subscript,
    Superscript,
    Placeholder.configure({
      placeholder: 'Start writing your document...',
    }),
    ParagraphLayout,
    PageBreak,
    SectionBreak,
    ShapeBlock,
    Caption,
    CrossRef,
    CaptionNumberingExtension,
    Footnote,
    FootnoteNumberingExtension,
    TocBlock,
    TocSyncExtension,
    MathInline,
    MathBlock,
    CommentMark,
    InsertionMark,
    DeletionMark,
    TrackChangesExtension,
    SpellcheckExtension.configure({
      onRequestSpellcheck: (words) => {
        notifySpellcheckRequest(JSON.stringify(words));
      },
      onRequestSuggestions: (word) => {
        notifySpellSuggestionsRequest(word);
      },
      onAddDictionaryWord: (word) => {
        notifyAddDictionaryWord(word);
      },
      onReplaceWord: (from, to, replacement) => replaceRangeText(from, to, replacement),
    }),
    PaginationExtension.configure({
      getPageSetup: () => currentPageSetup,
      onPaginationChanged: () => {
        if (typeof editor !== 'undefined' && editor) {
          updatePageCountEstimate();
          notifyStats(extractStats());
          emitSelectionState();
        }
      },
    }),
  ],
  content: {
    type: 'doc',
    content: [{ type: 'paragraph' }],
  },
  onUpdate: () => {
    if (!suppressDirty) {
      isDirty = true;
      notifyContentChanged();
    }
    emitDocumentDerivedUpdates(false);
  },
  onSelectionUpdate: () => {
    scheduleSelectionUiSync();
  },
});

function findCurrentParaAttrs(): Record<string, unknown> | null {
  const { $from } = editor.state.selection;
  for (let d = $from.depth; d >= 1; d -= 1) {
    const anc = $from.node(d);
    if (anc.type.name === 'heading' || anc.type.name === 'paragraph') {
      return (anc.attrs || {}) as Record<string, unknown>;
    }
  }
  return null;
}

function syncRulerFromEditor(): void {
  if (typeof editor === 'undefined' || !editor) return;
  const paraAttrs = findCurrentParaAttrs();
  const leftIndent = Number(paraAttrs?.leftIndent) || 0;
  const firstLineIndent = Number(paraAttrs?.firstLineIndent) || 0;
  const tabStops = Array.isArray(paraAttrs?.tabStops) ? paraAttrs.tabStops : [];
  syncRuler(currentPageSetup, leftIndent, firstLineIndent, tabStops);
}

function replaceRangeText(from: number, to: number, replacement: string): boolean {
  const { state, view } = editor;
  const docSize = state.doc.content.size;
  const sFrom = Math.max(0, Math.min(Number(from) || 0, docSize));
  const sTo = Math.max(sFrom, Math.min(Number(to) || 0, docSize));
  const text = String(replacement ?? '');

  if (editor.storage.trackChanges?.enabled) {
    const insType = state.schema.marks.insertion;
    const delType = state.schema.marks.deletion;
    if (insType && delType) {
      const author = String(editor.storage.trackChanges.author || 'User');
      const date = new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');
      const cidBase = `sc-${Date.now().toString(36)}`;
      const tr = state.tr;

      let insertPos = sFrom;
      if (sFrom < sTo) {
        const ops: Array<{ from: number; to: number; kind: 'delete-node' | 'mark-del' }> = [];
        state.doc.nodesBetween(sFrom, sTo, (node, pos) => {
          if (!node.isText) return;
          const a = Math.max(sFrom, pos);
          const b = Math.min(sTo, pos + node.nodeSize);
          if (a >= b) return;
          if (node.marks.some((m) => m.type === insType)) {
            ops.push({ from: a, to: b, kind: 'delete-node' });
          } else if (!node.marks.some((m) => m.type === delType)) {
            ops.push({ from: a, to: b, kind: 'mark-del' });
          }
        });
        const delMark = delType.create({ changeId: `${cidBase}-del`, author, date });
        for (let i = ops.length - 1; i >= 0; i -= 1) {
          const op = ops[i];
          if (op.kind === 'delete-node') {
            tr.delete(op.from, op.to);
          } else {
            tr.addMark(op.from, op.to, delMark);
          }
        }
        insertPos = tr.mapping.map(sTo);
      }

      if (text) {
        const targetParent = tr.doc.resolve(insertPos).parent;
        const baseMarks = state.doc
          .resolve(sFrom)
          .marks()
          .filter((m) => m.type !== insType && m.type !== delType && targetParent.type.allowsMarkType(m.type));
        const insMark = insType.create({ changeId: `${cidBase}-ins`, author, date });
        const finalMarks = targetParent.type.allowsMarkType(insType) ? [...baseMarks, insMark] : baseMarks;
        tr.insert(insertPos, state.schema.text(text, finalMarks));
        tr.setSelection(TextSelection.near(tr.doc.resolve(Math.min(tr.doc.content.size, insertPos + text.length))));
      } else {
        tr.setSelection(TextSelection.near(tr.doc.resolve(Math.min(tr.doc.content.size, insertPos))));
      }

      view.dispatch(tr);
      emitDocumentDerivedUpdates();
      return true;
    }
  }

  const tr = state.tr.insertText(text, sFrom, sTo);
  view.dispatch(tr);
  emitDocumentDerivedUpdates();
  return true;
}

initRuler(document.getElementById('horizontal-ruler'), {
  onMarginsChanged: (leftIn, rightIn) => {
    applyPageSetupToDOM({ margin_left_in: leftIn, margin_right_in: rightIn });
    notifyRulerMarginsChanged(leftIn, rightIn);
    if (!suppressDirty) {
      isDirty = true;
      notifyContentChanged();
    }
  },
  onIndentsChanged: (leftIndentPx, firstLineIndentPx) => {
    editor.chain().focus().setParagraphIndents({ leftIndent: leftIndentPx, firstLineIndent: firstLineIndentPx }).run();
  },
  onTabStopsChanged: (stops) => {
    editor.chain().focus().setParagraphIndents({ tabStops: stops }).run();
  },
});
syncRulerFromEditor();

if (pageSheetEl && !pageSheetEl.hasAttribute('data-view-mode')) {
  pageSheetEl.setAttribute('data-view-mode', getViewMode());
}

// ---------------------------------------------------------------------------
// Page Setup, Header/Footer, Zoom, and Theme Helpers
// ---------------------------------------------------------------------------

function normalizePageSize(val: unknown): string {
  const s = String(val || 'Letter').trim().toLowerCase();
  for (const cand of VALID_PAGE_SIZES) {
    if (cand.toLowerCase() === s) return cand;
  }
  return 'Letter';
}

function normalizeMargin(val: unknown): string {
  const s = String(val || 'Normal').trim().toLowerCase();
  for (const cand of VALID_MARGINS) {
    if (cand.toLowerCase() === s) return cand;
  }
  return 'Normal';
}

function applyPageSetupToDOM(setup: Partial<PageSetup>): void {
  const patch = setup || {};
  const merged: PageSetup = {
    ...currentPageSetup,
    ...patch,
  };
  if ('margin' in patch && !('margin_left_in' in patch)) {
    merged.margin_left_in = null;
  }
  if ('margin' in patch && !('margin_right_in' in patch)) {
    merged.margin_right_in = null;
  }
  merged.page_size = normalizePageSize(merged.page_size);
  merged.orientation = String(merged.orientation || '').toLowerCase() === 'landscape' ? 'landscape' : 'portrait';
  for (const side of ['top', 'bottom'] as const) {
    const key = ('margin_' + side + '_in') as 'margin_top_in' | 'margin_bottom_in';
    const value = 'margin' in patch && !(key in patch) ? null : merged[key];
    merged[key] = typeof value === 'number' && Number.isFinite(value) && value > 0
      ? Math.max(0.25, Math.min(4, value)) : null;
    if (merged[key] === null) pageSheetEl?.style.removeProperty('--page-pad-' + side);
    else pageSheetEl?.style.setProperty('--page-pad-' + side, String(merged[key] * 96) + 'px');
  }
  merged.margin = normalizeMargin(merged.margin);
  merged.header_text = String(merged.header_text ?? '');
  merged.footer_text = String(merged.footer_text ?? '');
  merged.show_page_numbers = merged.show_page_numbers !== false;
  const rawCols = Number(merged.columns);
  merged.columns = rawCols === 2 || rawCols === 3 ? rawCols : 1;
  merged.different_first_page = Boolean(merged.different_first_page);
  merged.first_page_header = String(merged.first_page_header ?? '');
  merged.first_page_footer = String(merged.first_page_footer ?? '');
  merged.margin_left_in =
    typeof merged.margin_left_in === 'number' && Number.isFinite(merged.margin_left_in) && merged.margin_left_in > 0
      ? merged.margin_left_in
      : null;
  merged.margin_right_in =
    typeof merged.margin_right_in === 'number' && Number.isFinite(merged.margin_right_in) && merged.margin_right_in > 0
      ? merged.margin_right_in
      : null;

  currentPageSetup = merged;

  if (pageSheetEl) {
    pageSheetEl.setAttribute('data-size', merged.page_size);
    pageSheetEl.setAttribute('data-orientation', merged.orientation);
    pageSheetEl.setAttribute('data-margin', merged.margin);
    pageSheetEl.setAttribute('data-columns', String(merged.columns || 1));
    pageSheetEl.setAttribute('data-different-first-page', merged.different_first_page ? 'true' : 'false');
    if (merged.margin_left_in !== null && merged.margin_left_in !== undefined) {
      pageSheetEl.style.setProperty('--page-pad-left', `${Math.round(merged.margin_left_in * 96)}px`);
    } else {
      pageSheetEl.style.removeProperty('--page-pad-left');
    }
    if (merged.margin_right_in !== null && merged.margin_right_in !== undefined) {
      pageSheetEl.style.setProperty('--page-pad-right', `${Math.round(merged.margin_right_in * 96)}px`);
    } else {
      pageSheetEl.style.removeProperty('--page-pad-right');
    }
  }

  if (pageHeaderEl && pageHeaderEl.textContent !== merged.header_text) {
    pageHeaderEl.textContent = merged.header_text;
  }
  if (pageFooterEl && pageFooterEl.textContent !== merged.footer_text) {
    pageFooterEl.textContent = merged.footer_text;
  }
  if (pageMetricsBadgeEl) {
    const oriLabel = merged.orientation === 'landscape' ? 'Landscape' : 'Portrait';
    const colLabel = (merged.columns || 1) > 1 ? ` · ${merged.columns} Cols` : '';
    pageMetricsBadgeEl.textContent = `${merged.page_size} · ${oriLabel} · ${merged.margin}${colLabel}`;
  }
  updatePageCountEstimate();
  refreshPagination(editor.view);
  syncRulerFromEditor();
}

let lastSinglePageAttr = '';
let lastPageNumDisplay = '';
let lastPageNumText = '';

function updatePageCountEstimate(): void {
  const totalPages = Math.max(1, getPageCount());
  const singleAttr = totalPages === 1 ? 'true' : 'false';
  if (pageSheetEl && singleAttr !== lastSinglePageAttr) {
    pageSheetEl.setAttribute('data-single-page', singleAttr);
    lastSinglePageAttr = singleAttr;
  }
  if (!pageNumberIndicatorEl) return;
  if (!currentPageSetup.show_page_numbers || (currentPageSetup.different_first_page && totalPages === 1)) {
    if (lastPageNumDisplay !== 'none') {
      pageNumberIndicatorEl.style.display = 'none';
      lastPageNumDisplay = 'none';
    }
    return;
  }
  if (lastPageNumDisplay !== '') {
    pageNumberIndicatorEl.style.display = '';
    lastPageNumDisplay = '';
  }
  const expectedText = totalPages > 1 ? `Page ${totalPages} of ${totalPages}` : 'Page 1';
  if (expectedText !== lastPageNumText) {
    pageNumberIndicatorEl.textContent = expectedText;
    lastPageNumText = expectedText;
  }
}

function setZoom(pct: number): number {
  const raw = Number(pct);
  if (!Number.isFinite(raw) || raw <= 0) return Math.round(currentZoom * 100);
  const scale = raw >= 10 ? raw / 100 : raw;
  currentZoom = Math.min(3.0, Math.max(0.25, scale));
  document.documentElement.style.setProperty('--zoom', '1');
  return Math.round(currentZoom * 100);
}

const _THEME_CSS_VARS = [
  '--desk-bg',
  '--desk-border',
  '--page-bg',
  '--page-fg',
  '--page-muted',
  '--accent',
  '--accent-soft',
  '--border-subtle',
  '--table-header-bg',
  '--table-stripe-bg',
  '--table-border',
  '--table-selected-bg',
  '--selection-bg',
  '--blockquote-bg',
] as const;

function setTheme(themeObj: string | Record<string, unknown>): void {
  let mode: 'light' | 'dark' = 'light';
  const bodyStyle = document.body.style;
  const rootStyle = document.documentElement.style;

  for (const cssVar of _THEME_CSS_VARS) {
    rootStyle.removeProperty(cssVar);
    bodyStyle.removeProperty(cssVar);
  }
  rootStyle.removeProperty('--editor-font');
  rootStyle.removeProperty('--editor-font-size');
  bodyStyle.removeProperty('--editor-font');
  bodyStyle.removeProperty('--editor-font-size');

  if (typeof themeObj === 'string') {
    mode = themeObj.toLowerCase() === 'dark' ? 'dark' : 'light';
  } else if (themeObj && typeof themeObj === 'object') {
    const rawMode = String(themeObj.mode || themeObj.theme || themeObj.name || '').toLowerCase();
    if (rawMode === 'dark') mode = 'dark';

    const tokenMap: Record<string, string> = {
      deskBg: '--desk-bg',
      desk_bg: '--desk-bg',
      deskBorder: '--desk-border',
      desk_border: '--desk-border',
      pageBg: '--page-bg',
      page_bg: '--page-bg',
      bg: '--page-bg',
      pageFg: '--page-fg',
      page_fg: '--page-fg',
      fg: '--page-fg',
      muted: '--page-muted',
      accent: '--accent',
      accentSoft: '--accent-soft',
      accent_soft: '--accent-soft',
      border: '--border-subtle',
      tableHeaderBg: '--table-header-bg',
      table_header_bg: '--table-header-bg',
      tableStripeBg: '--table-stripe-bg',
      table_stripe_bg: '--table-stripe-bg',
      tableBorder: '--table-border',
      table_border: '--table-border',
      tableSelectedBg: '--table-selected-bg',
      table_selected_bg: '--table-selected-bg',
      selectionBg: '--selection-bg',
      selection_bg: '--selection-bg',
      blockquoteBg: '--blockquote-bg',
      blockquote_bg: '--blockquote-bg',
    };

    for (const [key, cssVar] of Object.entries(tokenMap)) {
      const val = themeObj[key];
      if (typeof val === 'string' && val.trim()) {
        rootStyle.setProperty(cssVar, val.trim());
        bodyStyle.setProperty(cssVar, val.trim());
      }
    }

    const rawFont = themeObj.visual_font ?? themeObj.visualFont;
    if (typeof rawFont === 'string' && rawFont.trim()) {
      const safeFont = rawFont.trim().replace(/["\\]/g, '');
      const fontVal = `"${safeFont}", "Calibri", "Segoe UI", sans-serif`;
      rootStyle.setProperty('--editor-font', fontVal);
      bodyStyle.setProperty('--editor-font', fontVal);
    }

    const rawFontSize = themeObj.visual_font_size ?? themeObj.visualFontSize;
    if (typeof rawFontSize === 'number' && Number.isFinite(rawFontSize) && rawFontSize > 0) {
      const sizeVal = `${rawFontSize}pt`;
      rootStyle.setProperty('--editor-font-size', sizeVal);
      bodyStyle.setProperty('--editor-font-size', sizeVal);
    } else if (typeof rawFontSize === 'string' && rawFontSize.trim()) {
      const s = rawFontSize.trim();
      const cssSize = /^\d+(?:\.\d+)?$/.test(s) ? `${s}pt` : s;
      rootStyle.setProperty('--editor-font-size', cssSize);
      bodyStyle.setProperty('--editor-font-size', cssSize);
    }
  }

  document.body.setAttribute('data-theme', mode);
  refreshPagination(editor.view);
}

let headerFooterSyncTimer: number | null = null;

function scheduleHeaderFooterSync(): void {
  if (headerFooterSyncTimer !== null) {
    window.clearTimeout(headerFooterSyncTimer);
  }
  headerFooterSyncTimer = window.setTimeout(() => {
    headerFooterSyncTimer = null;
    notifyHeaderFooterChanged(currentPageSetup.header_text, currentPageSetup.footer_text);
  }, 150);
}

function flushHeaderFooterSync(): void {
  if (headerFooterSyncTimer !== null) {
    window.clearTimeout(headerFooterSyncTimer);
    headerFooterSyncTimer = null;
  }
  notifyHeaderFooterChanged(currentPageSetup.header_text, currentPageSetup.footer_text);
}

pageHeaderEl?.addEventListener('input', () => {
  currentPageSetup.header_text = pageHeaderEl.textContent || '';
  if (!suppressDirty) {
    isDirty = true;
    notifyContentChanged();
  }
  scheduleHeaderFooterSync();
  refreshPagination(editor.view);
});

pageHeaderEl?.addEventListener('blur', () => {
  currentPageSetup.header_text = pageHeaderEl.textContent || '';
  flushHeaderFooterSync();
});

pageFooterEl?.addEventListener('input', () => {
  currentPageSetup.footer_text = pageFooterEl.textContent || '';
  if (!suppressDirty) {
    isDirty = true;
    notifyContentChanged();
  }
  scheduleHeaderFooterSync();
  refreshPagination(editor.view);
});

pageFooterEl?.addEventListener('blur', () => {
  currentPageSetup.footer_text = pageFooterEl.textContent || '';
  flushHeaderFooterSync();
});

// ---------------------------------------------------------------------------
// Outline, Stats, Selection State & Track Changes Emissions
// ---------------------------------------------------------------------------

function extractOutline(): Array<{ index: number; level: number; text: string; pos: number }> {
  const headings: Array<{ index: number; level: number; text: string; pos: number }> = [];
  let idx = 0;
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name === 'heading') {
      const rawText = node.textContent.trim();
      const cleanText = getNonDeletedText(node).trim();
      if (rawText && !cleanText) {
        return true;
      }
      headings.push({
        index: idx,
        level: Number(node.attrs.level || 1),
        text: cleanText || `(Heading ${node.attrs.level || 1})`,
        pos,
      });
      idx += 1;
    }
  });
  return headings;
}

function extractStats(): {
  words: number;
  chars: number;
  charsNoSpaces: number;
  paragraphs: number;
  pages: number;
  currentPage: number;
} {
  let words = 0;
  let chars = 0;
  let charsNoSpaces = 0;
  let paragraphs = 0;
  let hasBlock = false;
  let inWord = false;
  let lastCharWasNewline = false;

  editor.state.doc.descendants((node) => {
    if (node.type.name === 'paragraph' || node.type.name === 'heading') {
      paragraphs += 1;
    }
    if (node.isTextblock) {
      if (hasBlock && chars > 0 && !lastCharWasNewline) {
        chars += 1;
        lastCharWasNewline = true;
        inWord = false;
      }
      hasBlock = true;
      return true;
    }
    if (node.isText && node.text) {
      if (!node.marks.some((m) => m.type.name === 'deletion')) {
        const txt = node.text;
        const len = txt.length;
        chars += len;
        for (let i = 0; i < len; i += 1) {
          const code = txt.charCodeAt(i);
          const isWs =
            code === 32 ||
            code === 9 ||
            code === 10 ||
            code === 13 ||
            code === 160 ||
            (code > 127 && /\s/.test(txt[i]));
          if (isWs) {
            inWord = false;
          } else {
            charsNoSpaces += 1;
            if (!inWord) {
              words += 1;
              inWord = true;
            }
          }
        }
        if (len > 0) {
          lastCharWasNewline = txt.charCodeAt(len - 1) === 10;
        }
      }
      return true;
    }
    if (node.isInline && !node.isText) {
      chars += 1;
      lastCharWasNewline = false;
      inWord = false;
      return false;
    }
    return true;
  });

  const pages = Math.max(1, getPageCount());
  const currentPage = Math.min(pages, Math.max(1, getCurrentPage(editor.state.selection.from)));
  return {
    words,
    chars,
    charsNoSpaces,
    paragraphs,
    pages,
    currentPage,
  };
}

function hasLinkMarkNearCursor(): boolean {
  const { state } = editor;
  const linkType = state.schema.marks.link;
  if (!linkType) return false;
  const { selection } = state;
  const { $from } = selection;
  const marks = state.storedMarks ?? $from.marks();
  if (marks.some((m) => m.type === linkType)) return true;
  if ($from.nodeBefore?.marks.some((m) => m.type === linkType)) return true;
  if ($from.nodeAfter?.marks.some((m) => m.type === linkType)) return true;
  if (!selection.empty && state.doc.rangeHasMark(selection.from, selection.to, linkType)) {
    return true;
  }
  return false;
}

function inspectSelectionContext(): {
  bulletList: boolean;
  orderedList: boolean;
  taskList: boolean;
  blockquote: boolean;
  codeBlock: boolean;
  inTable: boolean;
  tableStyle: string;
  headingLevel: number;
  paraAttrs: Record<string, unknown> | null;
  blockTextAlign: string | null;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  code: boolean;
  superscript: boolean;
  subscript: boolean;
  color: string | null;
  fontFamily: string | null;
  fontSize: string | null;
  highlight: string | null;
} {
  const { state } = editor;
  const { selection } = state;
  const { $from, from, to } = selection;

  let bulletList = false;
  let orderedList = false;
  let taskList = false;
  let blockquote = false;
  let codeBlock = false;
  let inTable = false;
  let tableStyle = 'modern';
  let headingLevel = 0;
  let paraAttrs: Record<string, unknown> | null = null;
  let blockTextAlign: string | null = null;

  for (let d = $from.depth; d >= 1; d -= 1) {
    const anc = $from.node(d);
    const name = anc.type.name;
    if (name === 'bulletList') bulletList = true;
    else if (name === 'orderedList') orderedList = true;
    else if (name === 'taskList') taskList = true;
    else if (name === 'blockquote') blockquote = true;
    else if (name === 'codeBlock') codeBlock = true;
    else if (name === 'table' && !inTable) {
      inTable = true;
      tableStyle = String(anc.attrs?.tableStyle || 'modern');
    } else if (name === 'heading') {
      if (!headingLevel) headingLevel = Number(anc.attrs?.level || 0);
      if (!paraAttrs) paraAttrs = (anc.attrs || {}) as Record<string, unknown>;
    } else if (name === 'paragraph' && !paraAttrs) {
      paraAttrs = (anc.attrs || {}) as Record<string, unknown>;
    }
    if (blockTextAlign === null && typeof anc.attrs?.textAlign === 'string' && anc.attrs.textAlign) {
      blockTextAlign = anc.attrs.textAlign;
    }
  }

  let activeMarks = state.storedMarks;
  if (!activeMarks) {
    if (selection.empty) {
      activeMarks = $from.marks();
    } else if ($from.parentOffset < $from.parent.content.size && $from.nodeAfter?.isText) {
      activeMarks = $from.nodeAfter.marks;
    } else {
      activeMarks = $from.marks();
      if (from < to) {
        let firstMarks = activeMarks;
        let found = false;
        state.doc.nodesBetween(from, to, (node) => {
          if (found) return false;
          if (node.isText) {
            firstMarks = node.marks;
            found = true;
            return false;
          }
          return true;
        });
        activeMarks = firstMarks;
      }
    }
  }

  let bold = false;
  let italic = false;
  let underline = false;
  let strike = false;
  let code = false;
  let superscript = false;
  let subscript = false;
  let color: string | null = null;
  let fontFamily: string | null = null;
  let fontSize: string | null = null;
  let highlight: string | null = null;

  for (const m of activeMarks) {
    switch (m.type.name) {
      case 'bold':
        bold = true;
        break;
      case 'italic':
        italic = true;
        break;
      case 'underline':
        underline = true;
        break;
      case 'strike':
        strike = true;
        break;
      case 'code':
        code = true;
        break;
      case 'superscript':
        superscript = true;
        break;
      case 'subscript':
        subscript = true;
        break;
      case 'textStyle':
        color = (m.attrs?.color as string) || null;
        fontFamily = (m.attrs?.fontFamily as string) || null;
        fontSize = (m.attrs?.fontSize as string) || null;
        break;
      case 'highlight':
        highlight = (m.attrs?.color as string) || null;
        break;
      default:
        break;
    }
  }

  return {
    bulletList,
    orderedList,
    taskList,
    blockquote,
    codeBlock,
    inTable,
    tableStyle,
    headingLevel,
    paraAttrs,
    blockTextAlign,
    bold,
    italic,
    underline,
    strike,
    code,
    superscript,
    subscript,
    color,
    fontFamily,
    fontSize,
    highlight,
  };
}

function emitSelectionState(): void {
  const { from, to } = editor.state.selection;
  const marksInfo = inspectMarksAtCursor();
  const linkInfo = hasLinkMarkNearCursor() ? getActiveLinkInfo() : null;
  const ctx = inspectSelectionContext();

  const selectedImg = getSelectedImageInfo();
  const inImage = Boolean(selectedImg);
  const imageAlign = selectedImg ? String(selectedImg.attrs.align || 'center') : null;
  const imageWrap = selectedImg ? String(selectedImg.attrs.wrap || 'block') : null;

  const selectedShape = getSelectedShapeInfo();
  const inShape = Boolean(selectedShape);
  const shapeAlign = selectedShape ? String(selectedShape.attrs.align || 'center') : null;
  const shapeWrap = selectedShape ? String(selectedShape.attrs.wrap || 'block') : null;

  const textAlign =
    (inImage && imageAlign) ||
    (inShape && shapeAlign) ||
    ctx.blockTextAlign ||
    'left';
  const pageCount = Math.max(1, getPageCount());
  const currentPage = Math.min(pageCount, Math.max(1, getCurrentPage(from)));

  const statePayload: Record<string, unknown> = {
    bold: ctx.bold,
    italic: ctx.italic,
    underline: ctx.underline,
    strike: ctx.strike,
    code: ctx.code,
    superscript: ctx.superscript,
    subscript: ctx.subscript,
    link: Boolean(linkInfo),
    inLink: Boolean(linkInfo),
    linkHref: linkInfo ? linkInfo.href : null,
    bulletList: ctx.bulletList,
    orderedList: ctx.orderedList,
    taskList: ctx.taskList,
    blockquote: ctx.blockquote,
    codeBlock: ctx.codeBlock,
    inTable: ctx.inTable,
    tableStyle: ctx.tableStyle,
    inImage,
    imageAlign,
    imageWrap,
    inShape,
    shapeAlign,
    shapeWrap,
    headingLevel: ctx.headingLevel,
    textAlign,
    color: ctx.color,
    fontFamily: ctx.fontFamily,
    fontSize: ctx.fontSize,
    highlight: ctx.highlight,
    lineHeight: ctx.paraAttrs?.lineHeight ?? null,
    trackChangesEnabled: Boolean(editor.storage.trackChanges?.enabled),
    canUndo: lastCanUndo,
    canRedo: lastCanRedo,
    hasSelection: from !== to,
    activeChangeId: marksInfo.changeId,
    activeCommentId: marksInfo.commentId,
    viewMode: getViewMode(),
    currentPage,
    pageCount,
  };
  const serialized = JSON.stringify(statePayload);
  if (serialized === lastSelectionStateJson) {
    return;
  }
  lastSelectionStateJson = serialized;
  notifySelectionState(statePayload);
}

function flushHeavyDocumentScans(): void {
  if (derivedScanTimer !== null) {
    window.clearTimeout(derivedScanTimer);
    derivedScanTimer = null;
  }
  const outline = extractOutline();
  const outlineJson = JSON.stringify(outline);
  if (outlineJson !== lastOutlineJson) {
    lastOutlineJson = outlineJson;
    notifyOutline(outline);
  }
  const stats = extractStats();
  const statsJson = JSON.stringify(stats);
  if (statsJson !== lastStatsJson) {
    lastStatsJson = statsJson;
    notifyStats(stats);
  }
  const changes = listTrackChanges(editor) as unknown as Array<Record<string, unknown>>;
  const changesJson = JSON.stringify(changes);
  if (changesJson !== lastTrackChangesJson) {
    lastTrackChangesJson = changesJson;
    notifyTrackChanges(changes);
  }
}

function runSelectionUiSync(): void {
  if (editor.isDestroyed) return;
  lastCanUndo = undoDepth(editor.state) > 0;
  lastCanRedo = redoDepth(editor.state) > 0;
  updatePageCountEstimate();
  emitSelectionState();
  updateFloatingImageBar();
  updateFloatingShapeBar();
  updateFloatingLinkBar();
  syncRulerFromEditor();
}

function scheduleSelectionUiSync(): void {
  if (selectionFrame) return;
  selectionFrame = window.requestAnimationFrame(() => {
    selectionFrame = 0;
    runSelectionUiSync();
  });
}

function emitDocumentDerivedUpdates(immediate = true): void {
  if (immediate) {
    if (selectionFrame) {
      window.cancelAnimationFrame(selectionFrame);
      selectionFrame = 0;
    }
    runSelectionUiSync();
    flushHeavyDocumentScans();
    return;
  }
  scheduleSelectionUiSync();
  if (derivedScanTimer !== null) {
    window.clearTimeout(derivedScanTimer);
  }
  derivedScanTimer = window.setTimeout(() => {
    derivedScanTimer = null;
    if (!editor.isDestroyed) {
      flushHeavyDocumentScans();
    }
  }, 500);
}

// ---------------------------------------------------------------------------
// Selected Image Helpers & Floating Image Toolbar
// ---------------------------------------------------------------------------

function getSelectedImageInfo(): {
  pos: number;
  node: any;
  attrs: Record<string, unknown>;
} | null {
  const { selection } = editor.state;
  if (selection instanceof NodeSelection && selection.node.type.name === 'image') {
    return {
      pos: selection.from,
      node: selection.node,
      attrs: (selection.node.attrs || {}) as Record<string, unknown>,
    };
  }
  return null;
}

function updateSelectedImageAttrs(patch: Record<string, unknown>): boolean {
  const info = getSelectedImageInfo();
  if (!info) return false;
  const nextAttrs: Record<string, unknown> = {
    ...info.attrs,
    ...patch,
  };
  if (patch.align === 'center' && patch.wrap === undefined) {
    nextAttrs.wrap = 'block';
  }
  if (patch.wrap === 'left' || patch.wrap === 'right') {
    if (patch.align === undefined) {
      nextAttrs.align = patch.wrap;
    }
  }
  let tr = editor.state.tr.setNodeMarkup(info.pos, undefined, nextAttrs);
  try {
    tr = tr.setSelection(NodeSelection.create(tr.doc, info.pos));
  } catch {
    // Keep selection as-is if fallback needed.
  }
  editor.view.dispatch(tr);
  emitDocumentDerivedUpdates();
  return true;
}

function setSelectedImageSizePreset(preset: number | 'reset'): boolean {
  const info = getSelectedImageInfo();
  if (!info) return false;
  if (preset === 'reset') {
    return updateSelectedImageAttrs({ width: null, height: null });
  }
  const pct = Number(preset);
  if (!Number.isFinite(pct) || pct <= 0) return false;

  const pmDom = editor.view.dom as HTMLElement;
  const style = window.getComputedStyle(pmDom);
  const padL = parseFloat(style.paddingLeft || '0') || 0;
  const padR = parseFloat(style.paddingRight || '0') || 0;
  const contentW = Math.max(240, Math.round(pmDom.clientWidth - padL - padR) || 640);
  const targetW = Math.max(32, Math.round((contentW * pct) / 100));

  let targetH: number | null = null;
  const nodeDom = editor.view.nodeDOM(info.pos) as HTMLElement | null;
  const imgEl = nodeDom?.querySelector('img') || null;
  if (imgEl && imgEl.naturalWidth > 0 && imgEl.naturalHeight > 0) {
    targetH = Math.max(24, Math.round((targetW * imgEl.naturalHeight) / imgEl.naturalWidth));
  } else if (typeof info.attrs.width === 'number' && typeof info.attrs.height === 'number' && info.attrs.width > 0) {
    targetH = Math.max(24, Math.round((targetW * Number(info.attrs.height)) / Number(info.attrs.width)));
  }

  return updateSelectedImageAttrs({ width: targetW, height: targetH });
}

function moveSelectedBlockNode(
  info: { pos: number; node: any; attrs: Record<string, unknown> } | null,
  direction: 'up' | 'down'
): boolean {
  if (!info) return false;
  const { doc } = editor.state;
  const $pos = doc.resolve(info.pos);
  const parent = $pos.parent;
  const idx = $pos.index($pos.depth);

  if (direction === 'up') {
    if (idx <= 0) return false;
    const prevNode = parent.child(idx - 1);
    const prevPos = info.pos - prevNode.nodeSize;
    let tr = editor.state.tr.replaceWith(
      prevPos,
      info.pos + info.node.nodeSize,
      [info.node, prevNode]
    );
    tr = tr.setSelection(NodeSelection.create(tr.doc, prevPos)).scrollIntoView();
    editor.view.dispatch(tr);
    emitDocumentDerivedUpdates();
    return true;
  }

  if (idx >= parent.childCount - 1) return false;
  const nextNode = parent.child(idx + 1);
  const endPos = info.pos + info.node.nodeSize + nextNode.nodeSize;
  const newPos = info.pos + nextNode.nodeSize;
  let tr = editor.state.tr.replaceWith(
    info.pos,
    endPos,
    [nextNode, info.node]
  );
  tr = tr.setSelection(NodeSelection.create(tr.doc, newPos)).scrollIntoView();
  editor.view.dispatch(tr);
  emitDocumentDerivedUpdates();
  return true;
}

function rotateSelectedImage(deltaDeg: number): boolean {
  const info = getSelectedImageInfo();
  if (!info) return false;
  const cur = Number(info.attrs.rotation) || 0;
  const next = ((Math.round(cur + deltaDeg) % 360) + 360) % 360;
  return updateSelectedImageAttrs({ rotation: next });
}

function setSelectedImageRotation(deg: number): boolean {
  const next = ((Math.round(Number(deg) || 0) % 360) + 360) % 360;
  return updateSelectedImageAttrs({ rotation: next });
}

function moveSelectedImage(direction: 'up' | 'down'): boolean {
  return moveSelectedBlockNode(getSelectedImageInfo(), direction);
}

function deleteSelectedImage(): boolean {
  const info = getSelectedImageInfo();
  if (!info) return false;
  const ok = editor.chain().focus().deleteSelection().run();
  if (ok) emitDocumentDerivedUpdates();
  return ok;
}

function positionFloatingImageBar(targetEl: HTMLElement): void {
  if (!imageBarEl) return;
  const targetRect = targetEl.getBoundingClientRect();
  const barRect = imageBarEl.getBoundingClientRect();
  const topAbove = targetRect.top - barRect.height - 10;
  const top =
    topAbove >= 8
      ? topAbove
      : Math.min(window.innerHeight - barRect.height - 8, targetRect.bottom + 10);
  const idealLeft = targetRect.left + (targetRect.width - barRect.width) / 2;
  const left = Math.max(8, Math.min(window.innerWidth - barRect.width - 8, idealLeft));
  imageBarEl.style.top = `${Math.round(top)}px`;
  imageBarEl.style.left = `${Math.round(left)}px`;
}

function updateFloatingImageBar(): void {
  if (!imageBarEl) return;
  const info = getSelectedImageInfo();
  if (!info) {
    if (!imageBarEl.classList.contains('hidden')) {
      imageBarEl.classList.add('hidden');
      imageCaptionRowEl?.classList.add('hidden');
    }
    imageCaptionEditorOpen = false;
    return;
  }

  const align = String(info.attrs.align || 'center');
  const wrap = String(info.attrs.wrap || 'block');
  imageBarEl.querySelectorAll<HTMLButtonElement>('[data-img-align]').forEach((btn) => {
    btn.classList.toggle('active', btn.getAttribute('data-img-align') === align);
  });
  imageBarEl.querySelectorAll<HTMLButtonElement>('[data-img-wrap]').forEach((btn) => {
    btn.classList.toggle('active', btn.getAttribute('data-img-wrap') === wrap);
  });

  const $pos = editor.state.doc.resolve(info.pos);
  const idx = $pos.index($pos.depth);
  const count = $pos.parent.childCount;
  const upBtn = imageBarEl.querySelector<HTMLButtonElement>('[data-img-action="moveUp"]');
  const downBtn = imageBarEl.querySelector<HTMLButtonElement>('[data-img-action="moveDown"]');
  if (upBtn) upBtn.disabled = idx <= 0;
  if (downBtn) downBtn.disabled = idx >= count - 1;

  const capBtn = imageBarEl.querySelector<HTMLButtonElement>('[data-img-action="caption"]');
  if (capBtn) capBtn.classList.toggle('active', Boolean(info.attrs.caption) || imageCaptionEditorOpen);
  if (imageCaptionRowEl) {
    imageCaptionRowEl.classList.toggle('hidden', !imageCaptionEditorOpen);
    if (imageCaptionEditorOpen && imageCaptionInputEl && document.activeElement !== imageCaptionInputEl) {
      imageCaptionInputEl.value = String(info.attrs.caption || '');
    }
  }

  imageBarEl.classList.remove('hidden');
  const nodeDom =
    (editor.view.nodeDOM(info.pos) as HTMLElement | null) ||
    document.querySelector<HTMLElement>('.resizable-image-wrapper.ProseMirror-selectednode');
  if (nodeDom) {
    positionFloatingImageBar(nodeDom);
  }
}

imageBarEl?.addEventListener('click', (ev) => {
  const btn = (ev.target as HTMLElement | null)?.closest?.('button') as HTMLButtonElement | null;
  if (!btn) return;
  const alignVal = btn.getAttribute('data-img-align');
  const wrapVal = btn.getAttribute('data-img-wrap');
  const sizeVal = btn.getAttribute('data-img-size');
  const actionVal = btn.getAttribute('data-img-action');

  if (alignVal === 'left' || alignVal === 'center' || alignVal === 'right') {
    updateSelectedImageAttrs({ align: alignVal });
    editor.view.focus();
  } else if (wrapVal === 'block' || wrapVal === 'left' || wrapVal === 'right') {
    updateSelectedImageAttrs({ wrap: wrapVal });
    editor.view.focus();
  } else if (sizeVal) {
    setSelectedImageSizePreset(sizeVal === 'reset' ? 'reset' : Number(sizeVal));
    editor.view.focus();
  } else if (actionVal === 'moveUp') {
    moveSelectedImage('up');
    editor.view.focus();
  } else if (actionVal === 'moveDown') {
    moveSelectedImage('down');
    editor.view.focus();
  } else if (actionVal === 'rotateLeft') {
    rotateSelectedImage(-90);
    editor.view.focus();
  } else if (actionVal === 'rotateRight') {
    rotateSelectedImage(90);
    editor.view.focus();
  } else if (actionVal === 'caption') {
    imageCaptionEditorOpen = !imageCaptionEditorOpen;
    updateFloatingImageBar();
    if (imageCaptionEditorOpen) {
      imageCaptionInputEl?.focus();
      imageCaptionInputEl?.select();
    } else {
      editor.view.focus();
    }
  } else if (actionVal === 'delete') {
    deleteSelectedImage();
    editor.view.focus();
  }
});

imageCaptionApplyBtn?.addEventListener('click', () => {
  const val = (imageCaptionInputEl?.value || '').trim();
  updateSelectedImageAttrs({ caption: val || null });
  imageCaptionEditorOpen = false;
  updateFloatingImageBar();
  editor.view.focus();
});

imageCaptionClearBtn?.addEventListener('click', () => {
  if (imageCaptionInputEl) imageCaptionInputEl.value = '';
  updateSelectedImageAttrs({ caption: null });
  imageCaptionEditorOpen = false;
  updateFloatingImageBar();
  editor.view.focus();
});

imageCaptionInputEl?.addEventListener('keydown', (ev) => {
  if (ev.key === 'Enter') {
    ev.preventDefault();
    imageCaptionApplyBtn?.click();
  } else if (ev.key === 'Escape') {
    ev.preventDefault();
    imageCaptionEditorOpen = false;
    updateFloatingImageBar();
    editor.view.focus();
  }
});

window.addEventListener('editor:image-edit-caption', () => {
  if (!getSelectedImageInfo()) return;
  imageCaptionEditorOpen = true;
  updateFloatingImageBar();
  imageCaptionInputEl?.focus();
  imageCaptionInputEl?.select();
});

// ---------------------------------------------------------------------------
// Selected Shape Helpers & Floating Shape Toolbar
// ---------------------------------------------------------------------------

function getSelectedShapeInfo(): {
  pos: number;
  node: any;
  attrs: Record<string, unknown>;
} | null {
  const { selection } = editor.state;
  if (selection instanceof NodeSelection && selection.node.type.name === 'shapeBlock') {
    return {
      pos: selection.from,
      node: selection.node,
      attrs: normalizeShapeAttrs(selection.node.attrs as Record<string, unknown>) as unknown as Record<string, unknown>,
    };
  }
  return null;
}

function shapeCategory(st: string): 'horiz' | 'vert' | 'closed' {
  if (st === 'hline' || st === 'arrow') return 'horiz';
  if (st === 'vline') return 'vert';
  return 'closed';
}

function updateSelectedShapeAttrs(patch: Record<string, unknown>): boolean {
  const info = getSelectedShapeInfo();
  if (!info) return false;
  const merged: Record<string, unknown> = { ...info.attrs, ...patch };
  if (patch.shapeType && patch.shapeType !== info.attrs.shapeType) {
    const oldCat = shapeCategory(String(info.attrs.shapeType || 'hline'));
    const newType = String(patch.shapeType);
    const newCat = shapeCategory(newType);
    if (oldCat !== newCat) {
      if (patch.width === undefined) delete merged.width;
      if (patch.height === undefined) delete merged.height;
    }
  }
  if (patch.align === 'center' && patch.wrap === undefined) {
    merged.wrap = 'block';
  }
  if ((patch.wrap === 'left' || patch.wrap === 'right') && patch.align === undefined) {
    merged.align = patch.wrap;
  }
  const nextAttrs = normalizeShapeAttrs(merged);
  let tr = editor.state.tr.setNodeMarkup(info.pos, undefined, nextAttrs);
  try {
    tr = tr.setSelection(NodeSelection.create(tr.doc, info.pos));
  } catch {
    // Keep selection as-is if fallback needed.
  }
  editor.view.dispatch(tr);
  emitDocumentDerivedUpdates();
  return true;
}

function rotateSelectedShape(deltaDeg: number): boolean {
  const info = getSelectedShapeInfo();
  if (!info) return false;
  const cur = Number(info.attrs.rotation) || 0;
  const next = ((Math.round(cur + deltaDeg) % 360) + 360) % 360;
  return updateSelectedShapeAttrs({ rotation: next });
}

function setSelectedShapeRotation(deg: number): boolean {
  const next = ((Math.round(Number(deg) || 0) % 360) + 360) % 360;
  return updateSelectedShapeAttrs({ rotation: next });
}

function moveSelectedShape(direction: 'up' | 'down'): boolean {
  return moveSelectedBlockNode(getSelectedShapeInfo(), direction);
}

function deleteSelectedShape(): boolean {
  const info = getSelectedShapeInfo();
  if (!info) return false;
  const ok = editor.chain().focus().deleteSelection().run();
  if (ok) emitDocumentDerivedUpdates();
  return ok;
}

function positionFloatingBarNear(barEl: HTMLElement, targetEl: HTMLElement): void {
  const targetRect = targetEl.getBoundingClientRect();
  const barRect = barEl.getBoundingClientRect();
  const topAbove = targetRect.top - barRect.height - 10;
  const top =
    topAbove >= 8
      ? topAbove
      : Math.min(window.innerHeight - barRect.height - 8, targetRect.bottom + 10);
  const idealLeft = targetRect.left + (targetRect.width - barRect.width) / 2;
  const left = Math.max(8, Math.min(window.innerWidth - barRect.width - 8, idealLeft));
  barEl.style.top = `${Math.round(top)}px`;
  barEl.style.left = `${Math.round(left)}px`;
}

function updateFloatingShapeBar(): void {
  if (!shapeBarEl) return;
  const info = getSelectedShapeInfo();
  if (!info) {
    if (!shapeBarEl.classList.contains('hidden')) {
      shapeBarEl.classList.add('hidden');
      shapeLabelRowEl?.classList.add('hidden');
    }
    shapeLabelEditorOpen = false;
    return;
  }

  const shapeType = String(info.attrs.shapeType || 'hline');
  const strokeStyle = String(info.attrs.strokeStyle || 'solid');
  const strokeWidth = String(info.attrs.strokeWidth || 2);
  const align = String(info.attrs.align || 'center');
  const wrap = String(info.attrs.wrap || 'block');
  const isClosed = shapeCategory(shapeType) === 'closed';

  shapeBarEl.querySelectorAll<HTMLButtonElement>('[data-shape-type]').forEach((btn) => {
    btn.classList.toggle('active', btn.getAttribute('data-shape-type') === shapeType);
  });
  shapeBarEl.querySelectorAll<HTMLButtonElement>('[data-shape-style]').forEach((btn) => {
    btn.classList.toggle('active', btn.getAttribute('data-shape-style') === strokeStyle);
  });
  shapeBarEl.querySelectorAll<HTMLButtonElement>('[data-shape-width]').forEach((btn) => {
    btn.classList.toggle('active', btn.getAttribute('data-shape-width') === strokeWidth);
  });
  shapeBarEl.querySelectorAll<HTMLButtonElement>('[data-shape-align]').forEach((btn) => {
    btn.classList.toggle('active', btn.getAttribute('data-shape-align') === align);
  });
  shapeBarEl.querySelectorAll<HTMLButtonElement>('[data-shape-wrap]').forEach((btn) => {
    btn.classList.toggle('active', btn.getAttribute('data-shape-wrap') === wrap);
  });

  if (shapeStrokeInputEl && typeof info.attrs.strokeColor === 'string' && /^#[0-9a-f]{6}$/i.test(info.attrs.strokeColor)) {
    shapeStrokeInputEl.value = info.attrs.strokeColor;
  }
  if (shapeFillInputEl) {
    shapeFillInputEl.disabled = !isClosed;
    if (typeof info.attrs.fillColor === 'string' && /^#[0-9a-f]{6}$/i.test(info.attrs.fillColor)) {
      shapeFillInputEl.value = info.attrs.fillColor;
    }
  }
  const noFillBtn = shapeBarEl.querySelector<HTMLButtonElement>('[data-shape-action="noFill"]');
  if (noFillBtn) {
    noFillBtn.disabled = !isClosed;
    noFillBtn.classList.toggle('active', isClosed && (!info.attrs.fillColor || info.attrs.fillColor === 'none'));
  }

  const $pos = editor.state.doc.resolve(info.pos);
  const idx = $pos.index($pos.depth);
  const count = $pos.parent.childCount;
  const upBtn = shapeBarEl.querySelector<HTMLButtonElement>('[data-shape-action="moveUp"]');
  const downBtn = shapeBarEl.querySelector<HTMLButtonElement>('[data-shape-action="moveDown"]');
  if (upBtn) upBtn.disabled = idx <= 0;
  if (downBtn) downBtn.disabled = idx >= count - 1;

  const lblBtn = shapeBarEl.querySelector<HTMLButtonElement>('[data-shape-action="label"]');
  if (lblBtn) lblBtn.classList.toggle('active', Boolean(info.attrs.label) || shapeLabelEditorOpen);
  if (shapeLabelRowEl) {
    shapeLabelRowEl.classList.toggle('hidden', !shapeLabelEditorOpen);
    if (shapeLabelEditorOpen && shapeLabelInputEl && document.activeElement !== shapeLabelInputEl) {
      shapeLabelInputEl.value = String(info.attrs.label || '');
    }
  }

  shapeBarEl.classList.remove('hidden');
  const nodeDom =
    (editor.view.nodeDOM(info.pos) as HTMLElement | null) ||
    document.querySelector<HTMLElement>('.shape-block-wrapper.ProseMirror-selectednode');
  if (nodeDom) {
    positionFloatingBarNear(shapeBarEl, nodeDom);
  }
}

shapeBarEl?.addEventListener('click', (ev) => {
  const btn = (ev.target as HTMLElement | null)?.closest?.('button') as HTMLButtonElement | null;
  if (!btn) return;
  const typeVal = btn.getAttribute('data-shape-type');
  const styleVal = btn.getAttribute('data-shape-style');
  const widthVal = btn.getAttribute('data-shape-width');
  const alignVal = btn.getAttribute('data-shape-align');
  const wrapVal = btn.getAttribute('data-shape-wrap');
  const actionVal = btn.getAttribute('data-shape-action');

  if (typeVal) {
    updateSelectedShapeAttrs({ shapeType: typeVal });
    editor.view.focus();
  } else if (styleVal) {
    updateSelectedShapeAttrs({ strokeStyle: styleVal });
    editor.view.focus();
  } else if (widthVal) {
    updateSelectedShapeAttrs({ strokeWidth: Number(widthVal) });
    editor.view.focus();
  } else if (alignVal) {
    updateSelectedShapeAttrs({ align: alignVal });
    editor.view.focus();
  } else if (wrapVal) {
    updateSelectedShapeAttrs({ wrap: wrapVal });
    editor.view.focus();
  } else if (actionVal === 'autoStroke') {
    updateSelectedShapeAttrs({ strokeColor: 'currentColor' });
    editor.view.focus();
  } else if (actionVal === 'noFill') {
    updateSelectedShapeAttrs({ fillColor: 'none' });
    editor.view.focus();
  } else if (actionVal === 'moveUp') {
    moveSelectedShape('up');
    editor.view.focus();
  } else if (actionVal === 'moveDown') {
    moveSelectedShape('down');
    editor.view.focus();
  } else if (actionVal === 'rotateLeft') {
    rotateSelectedShape(-90);
    editor.view.focus();
  } else if (actionVal === 'rotateRight') {
    rotateSelectedShape(90);
    editor.view.focus();
  } else if (actionVal === 'rotate45') {
    rotateSelectedShape(45);
    editor.view.focus();
  } else if (actionVal === 'label') {
    shapeLabelEditorOpen = !shapeLabelEditorOpen;
    updateFloatingShapeBar();
    if (shapeLabelEditorOpen) {
      shapeLabelInputEl?.focus();
      shapeLabelInputEl?.select();
    } else {
      editor.view.focus();
    }
  } else if (actionVal === 'delete') {
    deleteSelectedShape();
    editor.view.focus();
  }
});

shapeStrokeInputEl?.addEventListener('input', () => {
  updateSelectedShapeAttrs({ strokeColor: shapeStrokeInputEl.value });
});

shapeFillInputEl?.addEventListener('input', () => {
  updateSelectedShapeAttrs({ fillColor: shapeFillInputEl.value });
});

shapeLabelApplyBtn?.addEventListener('click', () => {
  const val = (shapeLabelInputEl?.value || '').trim();
  updateSelectedShapeAttrs({ label: val });
  shapeLabelEditorOpen = false;
  updateFloatingShapeBar();
  editor.view.focus();
});

shapeLabelClearBtn?.addEventListener('click', () => {
  if (shapeLabelInputEl) shapeLabelInputEl.value = '';
  updateSelectedShapeAttrs({ label: '' });
  shapeLabelEditorOpen = false;
  updateFloatingShapeBar();
  editor.view.focus();
});

shapeLabelInputEl?.addEventListener('keydown', (ev) => {
  if (ev.key === 'Enter') {
    ev.preventDefault();
    shapeLabelApplyBtn?.click();
  } else if (ev.key === 'Escape') {
    ev.preventDefault();
    shapeLabelEditorOpen = false;
    updateFloatingShapeBar();
    editor.view.focus();
  }
});

window.addEventListener('editor:shape-edit-label', () => {
  if (!getSelectedShapeInfo()) return;
  shapeLabelEditorOpen = true;
  updateFloatingShapeBar();
  shapeLabelInputEl?.focus();
  shapeLabelInputEl?.select();
});

const scheduleFloatingBarsReposition = () => {
  if (scrollRafPending) return;
  scrollRafPending = true;
  window.requestAnimationFrame(() => {
    scrollRafPending = false;
    if (getSelectedImageInfo()) updateFloatingImageBar();
    if (getSelectedShapeInfo()) updateFloatingShapeBar();
    if (linkBarEl && !linkBarEl.classList.contains('hidden')) updateFloatingLinkBar();
  });
};

document.getElementById('desk')?.addEventListener(
  'scroll',
  () => {
    if (isSpellcheckPopoverOpen()) closeSpellcheckPopover();
    scheduleFloatingBarsReposition();
  },
  { passive: true }
);
window.addEventListener('resize', scheduleFloatingBarsReposition);

const editorRootEl = document.getElementById('editor');
editorRootEl?.addEventListener('keydown', (ev: KeyboardEvent) => {
  if (!ev.altKey || ev.ctrlKey || ev.metaKey) return;
  if (getSelectedImageInfo()) {
    if (ev.key === 'ArrowUp') {
      ev.preventDefault();
      moveSelectedImage('up');
    } else if (ev.key === 'ArrowDown') {
      ev.preventDefault();
      moveSelectedImage('down');
    }
    return;
  }
  if (getSelectedShapeInfo()) {
    if (ev.key === 'ArrowUp') {
      ev.preventDefault();
      moveSelectedShape('up');
    } else if (ev.key === 'ArrowDown') {
      ev.preventDefault();
      moveSelectedShape('down');
    }
  }
});

interface PendingContextClick {
  pos: number | null;
  changeId: string | null;
  changeKind: 'insertion' | 'deletion' | null;
  changeAuthor: string;
  commentId: string | null;
  linkHref: string | null;
  linkText: string;
  timestamp: number;
}
let pendingContextClick: PendingContextClick | null = null;

document.addEventListener('keydown', () => {
  pendingContextClick = null;
});
document.addEventListener('mousedown', (ev) => {
  if (ev.button !== 2) {
    pendingContextClick = null;
  }
});

editorRootEl?.addEventListener('contextmenu', (ev: MouseEvent) => {
  const targetEl =
    ev.target instanceof Element
      ? ev.target
      : (ev.target as Node | null)?.parentElement ?? null;
  const coordsPos = editor.view.posAtCoords({ left: ev.clientX, top: ev.clientY })?.pos ?? null;
  const tcEl = targetEl?.closest?.('ins.tc-ins, del.tc-del, [data-change-id]') as HTMLElement | null;
  const changeId = tcEl?.getAttribute('data-change-id') || null;
  const changeKind: 'insertion' | 'deletion' | null = tcEl
    ? tcEl.tagName.toLowerCase() === 'del' || tcEl.classList.contains('tc-del')
      ? 'deletion'
      : 'insertion'
    : null;
  const changeAuthor = tcEl?.getAttribute('data-author') || '';
  const commentEl = targetEl?.closest?.('.comment-anchor[data-comment-id]') as HTMLElement | null;
  const commentId = commentEl?.getAttribute('data-comment-id') || null;
  const linkEl = targetEl?.closest?.('a[href]') as HTMLAnchorElement | null;
  const linkHref = linkEl?.getAttribute('href') || null;
  const linkText = linkEl?.textContent || '';
  pendingContextClick = {
    pos: coordsPos,
    changeId,
    changeKind,
    changeAuthor,
    commentId,
    linkHref,
    linkText,
    timestamp: Date.now(),
  };

  if (linkEl && coordsPos !== null) {
    const activeLink = getActiveLinkInfo();
    const sel = editor.state.selection;
    const alreadyInLink =
      activeLink !== null && sel.from >= activeLink.from && sel.to <= activeLink.to &&
      coordsPos >= activeLink.from && coordsPos <= activeLink.to;
    if (!alreadyInLink) {
      try {
        editor.view.dispatch(
          editor.state.tr.setSelection(TextSelection.near(editor.state.doc.resolve(coordsPos)))
        );
      } catch {
        // Ignore if link coords cannot resolve.
      }
    }
  }

  const fig = targetEl?.closest?.('figure.resizable-image-wrapper, figure.shape-block-wrapper') as HTMLElement | null;
  if (!fig) return;
  const wantType = fig.classList.contains('shape-block-wrapper') ? 'shapeBlock' : 'image';
  try {
    const rawPos = editor.view.posAtDOM(fig, 0);
    const $p = editor.state.doc.resolve(rawPos);
    for (let d = $p.depth; d >= 0; d -= 1) {
      const n = $p.node(d);
      if (n.type.name === wantType) {
        const pos = $p.before(d);
        editor.view.dispatch(
          editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos))
        );
        return;
      }
    }
    const candidateBefore = rawPos > 0 ? editor.state.doc.nodeAt(rawPos - 1) : null;
    if (candidateBefore && candidateBefore.type.name === wantType) {
      editor.view.dispatch(
        editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, rawPos - 1))
      );
      return;
    }
    const candidateAt = editor.state.doc.nodeAt(rawPos);
    if (candidateAt && candidateAt.type.name === wantType) {
      editor.view.dispatch(
        editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, rawPos))
      );
    }
  } catch {
    // Ignore if node lookup fails.
  }
}, true);

// ---------------------------------------------------------------------------
// Track Changes & Comments Inspection Helpers
// ---------------------------------------------------------------------------

function inspectMarksAtCursor(pos?: number): {
  changeId: string | null;
  changeKind: 'insertion' | 'deletion' | null;
  changeAuthor: string;
  commentId: string | null;
} {
  const { state } = editor;
  const hasExplicitPos =
    typeof pos === 'number' && Number.isFinite(pos) && pos >= 0 && pos <= state.doc.content.size;
  const $pos = hasExplicitPos ? state.doc.resolve(pos) : state.selection.$from;
  const candidates = [
    ...$pos.marks(),
    ...($pos.nodeBefore?.marks || []),
    ...($pos.nodeAfter?.marks || []),
  ];

  let changeId: string | null = null;
  let changeKind: 'insertion' | 'deletion' | null = null;
  let changeAuthor = '';
  let commentId: string | null = null;

  for (const m of candidates) {
    if (!changeId && (m.type.name === 'insertion' || m.type.name === 'deletion')) {
      changeId = String(m.attrs.changeId || '');
      changeKind = m.type.name as 'insertion' | 'deletion';
      changeAuthor = String(m.attrs.author || '');
    }
    if (!commentId && m.type.name === 'comment') {
      commentId = String(m.attrs.commentId || '');
    }
  }

  if (!changeId && !hasExplicitPos && !state.selection.empty) {
    state.doc.nodesBetween(state.selection.from, state.selection.to, (node) => {
      if (changeId || !node.isText) return;
      for (const m of node.marks) {
        if (m.type.name === 'insertion' || m.type.name === 'deletion') {
          changeId = String(m.attrs.changeId || '') || null;
          changeKind = m.type.name as 'insertion' | 'deletion';
          changeAuthor = String(m.attrs.author || '');
          break;
        }
      }
    });
  }

  return { changeId: changeId || null, changeKind, changeAuthor, commentId: commentId || null };
}

// ---------------------------------------------------------------------------
// Hyperlink Helpers & Floating Link Popover
// ---------------------------------------------------------------------------

function normalizeLinkHref(raw: string): string {
  const trimmed = String(raw || '').trim();
  if (!trimmed) return '';
  if (trimmed.startsWith('#')) return trimmed;
  if (/^(javascript|vbscript|data|file):/i.test(trimmed)) return '';
  if (/^(https?|mailto|tel|ftp):/i.test(trimmed)) return trimmed;
  if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(trimmed)) return `mailto:${trimmed}`;
  if (/^[a-z][a-z0-9+.-]*:/i.test(trimmed)) return trimmed;
  return `https://${trimmed}`;
}

function slugifyHeading(text: string): string {
  return text
    .toLowerCase()
    .trim()
    .replace(/[^\w\s-]/g, '')
    .replace(/[\s_-]+/g, '-')
    .replace(/^-+|-+$/g, '');
}

function getActiveLinkInfo(): { href: string; text: string; from: number; to: number } | null {
  const { state } = editor;
  const linkType = state.schema.marks.link;
  if (!linkType) return null;

  const { $from } = state.selection;
  let linkMark =
    $from.marks().find((m) => m.type === linkType) ||
    $from.nodeBefore?.marks.find((m) => m.type === linkType) ||
    $from.nodeAfter?.marks.find((m) => m.type === linkType) ||
    null;

  if (!linkMark) {
    const attrs = editor.getAttributes('link');
    if (!attrs?.href) return null;
    linkMark = linkType.create({ href: String(attrs.href) });
  }

  const targetHref = String(linkMark.attrs?.href || '').trim();
  if (!targetHref) return null;

  const parent = $from.parent;
  const parentStart = $from.start();
  let curOffset = 0;
  let curIdx = -1;
  const spans: Array<{ from: number; to: number; text: string; href: string }> = [];

  for (let i = 0; i < parent.childCount; i += 1) {
    const child = parent.child(i);
    const childFrom = parentStart + curOffset;
    const childTo = childFrom + child.nodeSize;
    const lm = child.isText ? child.marks.find((m) => m.type === linkType) : undefined;
    const href = lm ? String(lm.attrs?.href || '') : '';
    spans.push({ from: childFrom, to: childTo, text: child.text || '', href });
    if ($from.pos >= childFrom && $from.pos <= childTo && href === targetHref) {
      curIdx = i;
    }
    curOffset += child.nodeSize;
  }

  if (curIdx === -1) {
    const fallbackText =
      state.selection.from < state.selection.to
        ? state.doc.textBetween(state.selection.from, state.selection.to, ' ', ' ')
        : '';
    return {
      href: targetHref,
      text: fallbackText,
      from: state.selection.from,
      to: state.selection.to,
    };
  }

  let startIdx = curIdx;
  while (startIdx > 0 && spans[startIdx - 1].href === targetHref) startIdx -= 1;
  let endIdx = curIdx;
  while (endIdx < spans.length - 1 && spans[endIdx + 1].href === targetHref) endIdx += 1;

  let text = '';
  for (let i = startIdx; i <= endIdx; i += 1) {
    text += spans[i].text;
  }
  return {
    href: targetHref,
    text,
    from: spans[startIdx].from,
    to: spans[endIdx].to,
  };
}

function hideFloatingLinkBar(): void {
  activeLinkAnchorEl = null;
  activeLinkHref = '';
  activeLinkText = '';
  linkBarEl?.classList.add('hidden');
}

function openHref(rawHref: string): boolean {
  const href = String(rawHref || '').trim();
  if (!href) return false;
  if (href.startsWith('#')) {
    const targetId = href.slice(1).trim();
    if (!targetId) return false;
    const lowerTarget = targetId.toLowerCase();
    const byId = document.getElementById(targetId);
    if (byId) {
      byId.scrollIntoView({ behavior: 'smooth', block: 'center' });
      return true;
    }
    const outline = extractOutline();
    for (const item of outline) {
      if (slugifyHeading(item.text) === lowerTarget || item.text.toLowerCase() === lowerTarget) {
        editorAPI.scrollToHeading(item.index);
        return true;
      }
    }
    const capEl = document.querySelector<HTMLElement>(`.doc-caption[data-caption-id="${CSS.escape(targetId)}"]`);
    if (capEl) {
      capEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
      return true;
    }
    return false;
  }
  if (/^(javascript|vbscript|data|file):/i.test(href)) {
    return false;
  }
  notifyOpenLink(normalizeLinkHref(href) || href);
  return true;
}

function showFloatingLinkBar(anchorEl: HTMLElement | null, href: string, text: string): void {
  if (!linkBarEl || !anchorEl || !href) {
    hideFloatingLinkBar();
    return;
  }
  activeLinkAnchorEl = anchorEl;
  activeLinkHref = href;
  activeLinkText = text;
  if (linkBarUrlEl) {
    linkBarUrlEl.textContent = href;
    linkBarUrlEl.title = `${href}\nCtrl+Click to open`;
  }
  linkBarEl.classList.remove('hidden');
  positionFloatingBarNear(linkBarEl, anchorEl);
}

function updateFloatingLinkBar(): void {
  if (!linkBarEl) return;
  if (linkBarEl.classList.contains('hidden') && !activeLinkAnchorEl) return;
  const info = hasLinkMarkNearCursor() ? getActiveLinkInfo() : null;
  if (!info) {
    hideFloatingLinkBar();
    return;
  }
  if (!linkBarEl.classList.contains('hidden') && activeLinkAnchorEl && document.body.contains(activeLinkAnchorEl)) {
    activeLinkHref = info.href;
    activeLinkText = info.text;
    if (linkBarUrlEl && linkBarUrlEl.textContent !== info.href) {
      linkBarUrlEl.textContent = info.href;
      linkBarUrlEl.title = `${info.href}\nCtrl+Click to open`;
    }
    positionFloatingBarNear(linkBarEl, activeLinkAnchorEl);
  } else if (!activeLinkAnchorEl || !document.body.contains(activeLinkAnchorEl)) {
    hideFloatingLinkBar();
  }
}

document.getElementById('editor')?.addEventListener('click', (ev) => {
  const target = ev.target as HTMLElement | null;
  const anchor = target?.closest?.('.comment-anchor[data-comment-id]') as HTMLElement | null;
  if (anchor) {
    const cid = anchor.getAttribute('data-comment-id') || '';
    if (cid) notifyCommentClicked(cid);
  }
  const linkEl = target?.closest?.('a[href]') as HTMLAnchorElement | null;
  if (linkEl) {
    ev.preventDefault();
    const rawHref = linkEl.getAttribute('href') || '';
    if (ev.ctrlKey || ev.metaKey) {
      hideFloatingLinkBar();
      openHref(rawHref);
    } else if (rawHref) {
      showFloatingLinkBar(linkEl, rawHref, linkEl.textContent || '');
    }
  } else if (linkBarEl && !linkBarEl.classList.contains('hidden')) {
    hideFloatingLinkBar();
  }
});

linkOpenBtn?.addEventListener('click', (ev) => {
  ev.preventDefault();
  ev.stopPropagation();
  const targetHref = activeLinkHref || getActiveLinkInfo()?.href || '';
  if (targetHref) {
    openHref(targetHref);
  }
});

linkEditBtn?.addEventListener('click', (ev) => {
  ev.preventDefault();
  ev.stopPropagation();
  const info = getActiveLinkInfo();
  const href = info?.href || activeLinkHref || '';
  const text = info?.text || activeLinkText || '';
  hideFloatingLinkBar();
  notifyEditLinkRequested(href, text);
});

linkCopyBtn?.addEventListener('click', (ev) => {
  ev.preventDefault();
  ev.stopPropagation();
  const targetHref = activeLinkHref || getActiveLinkInfo()?.href || '';
  if (targetHref && navigator.clipboard?.writeText) {
    navigator.clipboard.writeText(targetHref).catch(() => {});
  }
});

linkRemoveBtn?.addEventListener('click', (ev) => {
  ev.preventDefault();
  ev.stopPropagation();
  hideFloatingLinkBar();
  execCommand('unsetLink');
});

document.addEventListener('mousedown', (ev) => {
  if (!linkBarEl || linkBarEl.classList.contains('hidden')) return;
  const t = ev.target as HTMLElement | null;
  if (t && (linkBarEl.contains(t) || t.closest?.('#editor a[href]'))) return;
  hideFloatingLinkBar();
});

// ---------------------------------------------------------------------------
// Find & Replace Helpers
// ---------------------------------------------------------------------------

interface TextChunk {
  pos: number;
  text: string;
  startOffset: number;
  endOffset: number;
}

function buildSearchIndex(): { fullText: string; chunks: TextChunk[] } {
  const chunks: TextChunk[] = [];
  let fullText = '';

  editor.state.doc.descendants((node, pos) => {
    if (node.isTextblock) {
      if (chunks.length > 0 && fullText.length > 0 && !fullText.endsWith('\n')) {
        fullText += '\n';
      }
      return true;
    }
    if (node.isText && node.text) {
      if (node.marks.some((m) => m.type.name === 'deletion')) {
        return true;
      }
      const startOffset = fullText.length;
      fullText += node.text;
      const endOffset = fullText.length;
      chunks.push({ pos, text: node.text, startOffset, endOffset });
      return true;
    }
    if (node.isInline && !node.isText) {
      fullText += '\uFFFC';
      return false;
    }
    return true;
  });

  return { fullText, chunks };
}

function linearOffsetToDocPos(chunks: TextChunk[], offset: number, isEnd = false): number {
  for (const c of chunks) {
    if (isEnd ? offset > c.startOffset && offset <= c.endOffset : offset >= c.startOffset && offset < c.endOffset) {
      return c.pos + (offset - c.startOffset);
    }
  }
  for (const c of chunks) {
    if (offset >= c.startOffset && offset <= c.endOffset) {
      return c.pos + (offset - c.startOffset);
    }
  }
  return 1;
}

function docPosToLinearOffset(chunks: TextChunk[], docPos: number, totalLength?: number): number {
  for (const c of chunks) {
    const chunkEnd = c.pos + c.text.length;
    if (docPos >= c.pos && docPos <= chunkEnd) {
      return c.startOffset + (docPos - c.pos);
    }
    if (c.pos >= docPos) {
      return c.startOffset;
    }
  }
  if (typeof totalLength === 'number') return totalLength;
  return chunks.length > 0 ? chunks[chunks.length - 1].endOffset : 0;
}

function buildFindRegExp(
  query: string,
  caseSensitive: boolean,
  wholeWord: boolean,
  useRegex: boolean,
  global = true
): RegExp | null {
  if (!query) return null;
  try {
    const escaped = query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    let pattern = useRegex ? query : escaped;
    if (wholeWord) {
      pattern = `\\b(?:${pattern})\\b`;
    }
    const flags = `${global ? 'g' : ''}${caseSensitive ? '' : 'i'}`;
    return new RegExp(pattern, flags);
  } catch {
    return null;
  }
}

function findMatches(
  query: string,
  caseSensitive: boolean,
  wholeWord = false,
  useRegex = false
): Array<{ from: number; to: number; startOffset: number }> {
  const regex = buildFindRegExp(query, caseSensitive, wholeWord, useRegex, true);
  if (!regex) return [];
  const { fullText, chunks } = buildSearchIndex();
  const results: Array<{ from: number; to: number; startOffset: number }> = [];

  let match: RegExpExecArray | null;
  while ((match = regex.exec(fullText)) !== null) {
    if (match[0].length === 0) {
      regex.lastIndex += 1;
      continue;
    }
    const from = linearOffsetToDocPos(chunks, match.index, false);
    const to = linearOffsetToDocPos(chunks, match.index + match[0].length, true);
    results.push({ from, to, startOffset: match.index });
  }
  return results;
}

function scrollSelectionIntoView(from: number, to: number): void {
  const tr = editor.state.tr.setSelection(TextSelection.create(editor.state.doc, from, to));
  editor.view.dispatch(tr.scrollIntoView());
  editor.commands.focus();
}

function findNext(
  query: string,
  caseSensitive = false,
  forward = true,
  wholeWord = false,
  useRegex = false
): { found: boolean; index: number; total: number } {
  const regex = buildFindRegExp(query, caseSensitive, wholeWord, useRegex, true);
  if (!regex) return { found: false, index: -1, total: 0 };
  const { fullText, chunks } = buildSearchIndex();
  const matches: Array<{ from: number; to: number; startOffset: number }> = [];

  let match: RegExpExecArray | null;
  while ((match = regex.exec(fullText)) !== null) {
    if (match[0].length === 0) {
      regex.lastIndex += 1;
      continue;
    }
    const from = linearOffsetToDocPos(chunks, match.index, false);
    const to = linearOffsetToDocPos(chunks, match.index + match[0].length, true);
    matches.push({ from, to, startOffset: match.index });
  }
  if (matches.length === 0) return { found: false, index: -1, total: 0 };

  const curFromOffset = docPosToLinearOffset(chunks, editor.state.selection.from, fullText.length);
  const curToOffset = docPosToLinearOffset(chunks, editor.state.selection.to, fullText.length);

  let chosenIdx = 0;
  if (forward) {
    const nextIdx = matches.findIndex((m) => m.startOffset >= curToOffset);
    chosenIdx = nextIdx >= 0 ? nextIdx : 0;
  } else {
    let prevIdx = -1;
    for (let i = matches.length - 1; i >= 0; i -= 1) {
      if (matches[i].startOffset < curFromOffset) {
        prevIdx = i;
        break;
      }
    }
    chosenIdx = prevIdx >= 0 ? prevIdx : matches.length - 1;
  }

  const target = matches[chosenIdx];
  scrollSelectionIntoView(target.from, target.to);
  return { found: true, index: chosenIdx, total: matches.length };
}

function replaceCurrent(
  query: string,
  replacement: string,
  caseSensitive = false,
  wholeWord = false,
  useRegex = false
): { replaced: boolean; total: number } {
  if (!query) return { replaced: false, total: 0 };
  const { from, to } = editor.state.selection;
  const matches = findMatches(query, caseSensitive, wholeWord, useRegex);
  const matchesCur = from < to && matches.some((m) => m.from === from && m.to === to);

  if (matchesCur) {
    let nextText = replacement;
    if (useRegex) {
      const singleRe = buildFindRegExp(query, caseSensitive, wholeWord, true, false);
      if (singleRe) {
        const selected = editor.state.doc.textBetween(from, to, '\n', '');
        nextText = selected.replace(singleRe, replacement);
      }
    }
    const tr = editor.state.tr;
    const tcEnabled = Boolean((editor.storage as unknown as Record<string, { enabled?: boolean }>).trackChanges?.enabled);
    if (tcEnabled) {
      applyTrackedTextReplacement(editor, tr, from, to, nextText);
    } else {
      tr.insertText(nextText, from, to);
    }
    editor.view.dispatch(tr);
    const after = findNext(query, caseSensitive, true, wholeWord, useRegex);
    return { replaced: true, total: after.total };
  }

  const next = findNext(query, caseSensitive, true, wholeWord, useRegex);
  return { replaced: false, total: next.total };
}

function replaceAll(
  query: string,
  replacement: string,
  caseSensitive = false,
  wholeWord = false,
  useRegex = false
): { count: number } {
  const matches = findMatches(query, caseSensitive, wholeWord, useRegex);
  if (matches.length === 0) return { count: 0 };

  const singleRe = useRegex ? buildFindRegExp(query, caseSensitive, wholeWord, true, false) : null;
  const tcEnabled = Boolean((editor.storage as unknown as Record<string, { enabled?: boolean }>).trackChanges?.enabled);
  const tr = editor.state.tr;
  for (let i = matches.length - 1; i >= 0; i -= 1) {
    const m = matches[i];
    let nextText = replacement;
    if (singleRe) {
      const selected = editor.state.doc.textBetween(m.from, m.to, '\n', '');
      nextText = selected.replace(singleRe, replacement);
    }
    if (tcEnabled) {
      applyTrackedTextReplacement(editor, tr, m.from, m.to, nextText);
    } else {
      tr.insertText(nextText, m.from, m.to);
    }
  }
  editor.view.dispatch(tr);
  return { count: matches.length };
}

// ---------------------------------------------------------------------------
// Command Dispatcher
// ---------------------------------------------------------------------------

function extractArg<T = any>(args: any, key?: string): T {
  if (args && typeof args === 'object' && !Array.isArray(args) && key && key in args) {
    return args[key] as T;
  }
  return args as T;
}

function execCommand(cmd: string, args?: any): boolean {
  const c = editor.chain().focus();

  switch (cmd) {
    case 'undo':
      return editor.commands.undo();
    case 'redo':
      return editor.commands.redo();
    case 'toggleBold':
      return c.toggleBold().run();
    case 'toggleItalic':
      return c.toggleItalic().run();
    case 'toggleUnderline':
      return c.toggleUnderline().run();
    case 'toggleStrike':
      return c.toggleStrike().run();
    case 'toggleCode':
      return c.toggleCode().run();
    case 'toggleSuperscript':
      return c.toggleSuperscript().run();
    case 'toggleSubscript':
      return c.toggleSubscript().run();
    case 'setColor': {
      const color = String(extractArg(args, 'color') || '');
      return color ? c.setColor(color).run() : c.unsetColor().run();
    }
    case 'unsetColor':
      return c.unsetColor().run();
    case 'setHighlight': {
      const color = extractArg<string>(args, 'color');
      return color ? c.setHighlight({ color }).run() : c.toggleHighlight().run();
    }
    case 'unsetHighlight':
      return c.unsetHighlight().run();
    case 'setFontFamily': {
      const fam = String(extractArg(args, 'fontFamily') || '');
      return fam ? c.setFontFamily(fam).run() : c.unsetFontFamily().run();
    }
    case 'setFontSize': {
      const size = String(extractArg(args, 'fontSize') || '');
      return size ? c.setFontSize(size).run() : c.unsetFontSize().run();
    }
    case 'setTextAlign': {
      const align = String(extractArg(args, 'align') || 'left');
      if (getSelectedImageInfo() && (align === 'left' || align === 'center' || align === 'right')) {
        return updateSelectedImageAttrs({ align });
      }
      if (getSelectedShapeInfo() && (align === 'left' || align === 'center' || align === 'right')) {
        return updateSelectedShapeAttrs({ align });
      }
      return c.setTextAlign(align).run();
    }
    case 'insertShape': {
      const shapeAttrs =
        args && typeof args === 'object' && !Array.isArray(args)
          ? (args as Record<string, unknown>)
          : {};
      return editorAPI.insertShape(shapeAttrs);
    }
    case 'updateShapeAttrs': {
      const patch =
        args && typeof args === 'object' && !Array.isArray(args)
          ? (args as Record<string, unknown>)
          : {};
      return updateSelectedShapeAttrs(patch);
    }
    case 'setShapeAlign': {
      const align = String(extractArg(args, 'align') || 'center');
      if (align === 'left' || align === 'center' || align === 'right') {
        return updateSelectedShapeAttrs({ align });
      }
      return false;
    }
    case 'setShapeWrap': {
      const wrap = String(extractArg(args, 'wrap') || 'block');
      if (wrap === 'block' || wrap === 'left' || wrap === 'right') {
        return updateSelectedShapeAttrs({ wrap });
      }
      return false;
    }
    case 'moveShapeUp':
      return moveSelectedShape('up');
    case 'moveShapeDown':
      return moveSelectedShape('down');
    case 'rotateShape':
      return rotateSelectedShape(Number(extractArg(args, 'delta') ?? extractArg(args, 'deg') ?? 90));
    case 'setShapeRotation':
      return setSelectedShapeRotation(Number(extractArg(args, 'rotation') ?? extractArg(args, 'deg') ?? 0));
    case 'deleteSelectedShape':
      return deleteSelectedShape();
    case 'updateImageAttrs': {
      const patch =
        args && typeof args === 'object' && !Array.isArray(args)
          ? (args as Record<string, unknown>)
          : {};
      return updateSelectedImageAttrs(patch);
    }
    case 'setImageAlign': {
      const align = String(extractArg(args, 'align') || 'center');
      if (align === 'left' || align === 'center' || align === 'right') {
        return updateSelectedImageAttrs({ align });
      }
      return false;
    }
    case 'setImageWrap': {
      const wrap = String(extractArg(args, 'wrap') || 'block');
      if (wrap === 'block' || wrap === 'left' || wrap === 'right') {
        return updateSelectedImageAttrs({ wrap });
      }
      return false;
    }
    case 'setImageSizePreset': {
      const rawPreset = extractArg(args, 'preset');
      return setSelectedImageSizePreset(rawPreset === 'reset' ? 'reset' : Number(rawPreset));
    }
    case 'resetImageSize':
      return setSelectedImageSizePreset('reset');
    case 'moveImageUp':
      return moveSelectedImage('up');
    case 'moveImageDown':
      return moveSelectedImage('down');
    case 'rotateImage':
      return rotateSelectedImage(Number(extractArg(args, 'delta') ?? extractArg(args, 'deg') ?? 90));
    case 'setImageRotation':
      return setSelectedImageRotation(Number(extractArg(args, 'rotation') ?? extractArg(args, 'deg') ?? 0));
    case 'deleteSelectedImage':
      return deleteSelectedImage();
    case 'setHeading': {
      const level = Number(extractArg(args, 'level') || 1) as 1 | 2 | 3 | 4 | 5 | 6;
      return c.toggleHeading({ level }).run();
    }
    case 'setParagraph':
      return c.setParagraph().run();
    case 'setLineHeight': {
      const lh = extractArg(args, 'lineHeight');
      return c.setLineHeight(lh).run();
    }
    case 'toggleBulletList':
      return c.toggleBulletList().run();
    case 'toggleOrderedList':
      return c.toggleOrderedList().run();
    case 'toggleTaskList':
      return c.toggleTaskList().run();
    case 'toggleBlockquote':
      return c.toggleBlockquote().run();
    case 'toggleCodeBlock':
      return c.toggleCodeBlock().run();
    case 'setHorizontalRule':
      return c.setHorizontalRule().run();
    case 'setLink': {
      const rawHref = typeof args === 'string' ? args : String(extractArg(args, 'href') || '');
      const href = normalizeLinkHref(rawHref);
      if (!href) return c.extendMarkRange('link').unsetLink().run();

      const hasCustomText =
        typeof args === 'object' && args !== null && typeof args.text === 'string';
      const customText = hasCustomText ? String(args.text).trim() : '';
      const { from, to } = editor.state.selection;
      const existingLink = getActiveLinkInfo();

      if (from === to && !existingLink) {
        const displayText = customText || rawHref.trim() || href;
        const linkMarkType = editor.state.schema.marks.link;
        if (!linkMarkType) return false;
        const baseMarks = (editor.state.storedMarks ?? editor.state.selection.$from.marks()).filter(
          (m) => m.type !== linkMarkType
        );
        const node = editor.state.schema.text(displayText, [
          ...baseMarks,
          linkMarkType.create({ href }),
        ]);
        const tr = editor.state.tr.insert(from, node);
        const endPos = from + displayText.length;
        tr.setSelection(TextSelection.create(tr.doc, endPos));
        tr.setStoredMarks(baseMarks);
        editor.view.dispatch(tr);
        editor.view.focus();
        emitDocumentDerivedUpdates();
        return true;
      }

      if (existingLink && from >= existingLink.from && to <= existingLink.to) {
        const linkMarkType = editor.state.schema.marks.link;
        if (!linkMarkType) return false;
        const samplePos = Math.min(existingLink.from + 1, existingLink.to);
        const baseMarks = editor.state.doc
          .resolve(samplePos)
          .marks()
          .filter((m) => m.type !== linkMarkType);
        if (customText && customText !== existingLink.text) {
          const node = editor.state.schema.text(customText, [
            ...baseMarks,
            linkMarkType.create({ href }),
          ]);
          const tr = editor.state.tr.replaceWith(existingLink.from, existingLink.to, node);
          tr.setSelection(TextSelection.create(tr.doc, existingLink.from + customText.length));
          tr.setStoredMarks(baseMarks);
          editor.view.dispatch(tr);
        } else {
          const tr = editor.state.tr
            .removeMark(existingLink.from, existingLink.to, linkMarkType)
            .addMark(existingLink.from, existingLink.to, linkMarkType.create({ href }));
          editor.view.dispatch(tr);
        }
        editor.view.focus();
        emitDocumentDerivedUpdates();
        return true;
      }

      if (from < to && customText) {
        const currentSelected = editor.state.doc.textBetween(from, to, ' ', ' ');
        if (customText !== currentSelected) {
          const linkMarkType = editor.state.schema.marks.link;
          if (!linkMarkType) return false;
          const baseMarks = editor.state.doc
            .resolve(from)
            .marks()
            .filter((m) => m.type !== linkMarkType);
          const node = editor.state.schema.text(customText, [
            ...baseMarks,
            linkMarkType.create({ href }),
          ]);
          const tr = editor.state.tr.replaceWith(from, to, node);
          tr.setSelection(TextSelection.create(tr.doc, from + customText.length));
          tr.setStoredMarks(baseMarks);
          editor.view.dispatch(tr);
          editor.view.focus();
          emitDocumentDerivedUpdates();
          return true;
        }
      }

      return c.extendMarkRange('link').setLink({ href }).run();
    }
    case 'unsetLink':
      hideFloatingLinkBar();
      return c.extendMarkRange('link').unsetLink().run();
    case 'clearFormatting': {
      let chain = c;
      for (const markName of [
        'bold',
        'italic',
        'underline',
        'strike',
        'code',
        'superscript',
        'subscript',
        'textStyle',
        'highlight',
        'link',
      ]) {
        chain = chain.unsetMark(markName);
      }
      return chain.clearNodes().run();
    }
    case 'tableAddRowAfter':
      return c.addRowAfter().run();
    case 'tableAddRowBefore':
      return c.addRowBefore().run();
    case 'tableDeleteRow':
      return c.deleteRow().run();
    case 'tableAddColAfter':
      return c.addColumnAfter().run();
    case 'tableAddColBefore':
      return c.addColumnBefore().run();
    case 'tableDeleteCol':
      return c.deleteColumn().run();
    case 'tableMergeCells':
      return c.mergeCells().run();
    case 'tableSplitCell':
      return c.splitCell().run();
    case 'tableToggleHeaderRow':
      return c.toggleHeaderRow().run();
    case 'tableSetCellBg': {
      const bg = extractArg<string | null>(args, 'color') ?? extractArg<string | null>(args, 'backgroundColor');
      return c.setCellAttribute('backgroundColor', bg || null).run();
    }
    case 'deleteTable':
      return c.deleteTable().run();
    case 'insertFootnote': {
      const text = typeof args === 'string' ? args : extractArg<string | undefined>(args, 'text');
      const kind = extractArg<'footnote' | 'endnote' | undefined>(args, 'kind');
      const id = extractArg<string | undefined>(args, 'id');
      return c.insertFootnote({
        ...(typeof text === 'string' ? { text } : {}),
        ...(kind ? { kind } : {}),
        ...(id ? { id } : {}),
      }).run();
    }
    case 'insertEndnote': {
      const text = typeof args === 'string' ? args : extractArg<string | undefined>(args, 'text');
      const id = extractArg<string | undefined>(args, 'id');
      return c.insertEndnote({
        ...(typeof text === 'string' ? { text } : {}),
        ...(id ? { id } : {}),
      }).run();
    }
    case 'deleteFootnote': {
      const id = typeof args === 'string' ? args : extractArg<string | undefined>(args, 'id');
      return c.deleteFootnote(id).run();
    }
    case 'insertToc': {
      const title = extractArg<string | undefined>(args, 'title');
      const maxLevel = extractArg<number | undefined>(args, 'maxLevel');
      return c.insertToc({
        ...(typeof title === 'string' ? { title } : {}),
        ...(maxLevel !== undefined ? { maxLevel: Number(maxLevel) } : {}),
      }).run();
    }
    case 'updateToc':
      return c.updateToc().run();
    case 'setPageBreak':
      return c.setPageBreak().run();
    case 'setSectionBreak': {
      const rawOri = String(extractArg(args, 'orientation') || 'landscape').toLowerCase();
      const ori: 'portrait' | 'landscape' = rawOri === 'portrait' ? 'portrait' : 'landscape';
      const rawCols = Number(extractArg(args, 'columns') || 1);
      const cols = rawCols === 2 || rawCols === 3 ? rawCols : 1;
      return c.setSectionBreak(ori, cols).run();
    }
    case 'setTableStyle': {
      const st = String(extractArg(args, 'tableStyle') || extractArg(args, 'style') || 'modern');
      return c.setTableStyle(st).run();
    }
    case 'insertCaption': {
      const label = (extractArg(args, 'label') || 'Figure') as 'Figure' | 'Table' | 'Equation';
      const text = String(extractArg(args, 'text') || '');
      return c.insertCaption(label, text).run();
    }
    case 'insertCrossRef': {
      const targetId = String(extractArg(args, 'targetId') || '');
      const label = String(extractArg(args, 'label') || 'Figure');
      const display = String(extractArg(args, 'display') || '');
      return c.insertCrossRef(targetId, label, display).run();
    }
    case 'setColumns': {
      const cols = Number(extractArg(args, 'columns') || extractArg(args, 'cols') || 1);
      editorAPI.setColumns(cols);
      return true;
    }
    default:
      console.warn(`[editorAPI] Unknown command: ${cmd}`);
      return false;
  }
}

// ---------------------------------------------------------------------------
// Public window.editorAPI
// ---------------------------------------------------------------------------

const editorAPI = {
  loadPayload(payload: any): boolean {
    const data = typeof payload === 'string' ? JSON.parse(payload) : payload || {};
    const rawDoc = data.doc && typeof data.doc === 'object' ? data.doc : { type: 'doc', content: [{ type: 'paragraph' }] };
    const cleanDoc = sanitizeProseMirrorNode(rawDoc) || { type: 'doc', content: [{ type: 'paragraph' }] };

    currentComments = Array.isArray(data.comments) ? data.comments : [];
    const resolvedIds = currentComments
      .filter((c) => c && c.resolved)
      .map((c) => String(c.id || '').trim())
      .filter(Boolean);

    suppressDirty = true;
    lastSelectionStateJson = '';
    lastOutlineJson = '';
    lastStatsJson = '';
    lastTrackChangesJson = '';
    try {
      currentPageSetup = { ...DEFAULT_PAGE_SETUP };
      applyPageSetupToDOM(data.page_setup || DEFAULT_PAGE_SETUP);
      setResolvedComments(resolvedIds);
      setCaptionNumberingLocked(Boolean(data && data.lockCaptionNumbering));
      editor.commands.setContent(cleanDoc, false);
      resetSpellcheckDocumentState(editor.view);
      syncFootnotesPanel(editor.view);
      syncResolvedCommentDOM();
      refreshPagination(editor.view);
      isDirty = false;
    } finally {
      suppressDirty = false;
    }

    emitDocumentDerivedUpdates();
    return true;
  },

  getPayload(): { doc: Record<string, unknown>; comments: Array<Record<string, unknown>>; page_setup: PageSetup } {
    currentPageSetup.header_text = pageHeaderEl?.textContent || '';
    currentPageSetup.footer_text = pageFooterEl?.textContent || '';
    return {
      doc: editor.getJSON() as Record<string, unknown>,
      comments: currentComments,
      page_setup: { ...currentPageSetup },
    };
  },

  isDirty(): boolean {
    return isDirty;
  },

  clearDirty(): void {
    isDirty = false;
  },

  execCommand,

  insertTable(rows = 3, cols = 3): boolean {
    return editor
      .chain()
      .focus()
      .insertTable({
        rows: Math.max(1, Number(rows) || 3),
        cols: Math.max(1, Number(cols) || 3),
        withHeaderRow: true,
      })
      .run();
  },

  insertImage(attrs: Record<string, unknown>): boolean {
    if (!attrs || !attrs.src) return false;
    const imageSpec = {
      type: 'image',
      attrs: {
        src: String(attrs.src),
        alt: attrs.alt ? String(attrs.alt) : '',
        width: attrs.width ?? null,
        height: attrs.height ?? null,
        align: attrs.align ? String(attrs.align) : 'center',
        wrap: attrs.wrap ? String(attrs.wrap) : 'block',
        caption: attrs.caption ? String(attrs.caption) : null,
        rotation: ((Math.round(Number(attrs.rotation) || 0) % 360) + 360) % 360,
      },
    };
    const sel = editor.state.selection;
    const chain = editor.chain().focus();
    const ok =
      sel instanceof NodeSelection
        ? chain.insertContentAt(sel.to, imageSpec).run()
        : chain.insertContent(imageSpec).run();
    if (ok) {
      const { selection, doc } = editor.state;
      const before = selection.$from.nodeBefore;
      if (before && before.type.name === 'image') {
        const imgPos = selection.from - before.nodeSize;
        if (imgPos >= 0) {
          editor.view.dispatch(
            editor.state.tr.setSelection(NodeSelection.create(doc, imgPos))
          );
        }
      } else {
        const atFrom = doc.nodeAt(selection.from);
        if (atFrom && atFrom.type.name === 'image') {
          editor.view.dispatch(
            editor.state.tr.setSelection(NodeSelection.create(doc, selection.from))
          );
        } else {
          // Search backward from cursor for the closest newly inserted image block.
          let foundPos = -1;
          doc.nodesBetween(0, Math.min(doc.content.size, selection.from + 2), (n, pos) => {
            if (n.type.name === 'image') foundPos = pos;
          });
          if (foundPos >= 0) {
            editor.view.dispatch(
              editor.state.tr.setSelection(NodeSelection.create(doc, foundPos))
            );
          }
        }
      }
      emitDocumentDerivedUpdates();
    }
    return ok;
  },

  insertShape(attrs: Record<string, unknown> = {}): boolean {
    const clean = normalizeShapeAttrs(attrs);
    const ok = editor.chain().focus().insertShape(clean).run();
    if (ok) {
      const { selection, doc } = editor.state;
      const before = selection.$from.nodeBefore;
      if (before && before.type.name === 'shapeBlock') {
        const sPos = selection.from - before.nodeSize;
        if (sPos >= 0) {
          editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(doc, sPos)));
        }
      } else {
        const atFrom = doc.nodeAt(selection.from);
        if (atFrom && atFrom.type.name === 'shapeBlock') {
          editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(doc, selection.from)));
        } else {
          let foundPos = -1;
          doc.nodesBetween(0, Math.min(doc.content.size, selection.from + 2), (n, pos) => {
            if (n.type.name === 'shapeBlock') foundPos = pos;
          });
          if (foundPos >= 0) {
            editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(doc, foundPos)));
          }
        }
      }
      emitDocumentDerivedUpdates();
    }
    return ok;
  },

  insertPageBreak(orientation: 'portrait' | 'landscape' | null = null): boolean {
    return editor.chain().focus().setPageBreak(orientation ?? null).run();
  },

  insertSectionBreak(orientation: 'portrait' | 'landscape' = 'landscape', columns = 1): boolean {
    const ori: 'portrait' | 'landscape' = orientation === 'portrait' ? 'portrait' : 'landscape';
    const cols = columns === 2 || columns === 3 ? columns : 1;
    return editor.chain().focus().setSectionBreak(ori, cols).run();
  },

  setTableStyle(tableStyle: string): boolean {
    return editor.chain().focus().setTableStyle(String(tableStyle || 'modern')).run();
  },

  setViewMode(mode: 'print' | 'continuous'): 'print' | 'continuous' {
    const normalized: 'print' | 'continuous' = mode === 'continuous' ? 'continuous' : 'print';
    if (pageSheetEl) {
      pageSheetEl.setAttribute('data-view-mode', normalized);
    }
    setPaginationViewMode(normalized);
    refreshPagination(editor.view);
    updatePageCountEstimate();
    notifyStats(extractStats());
    emitSelectionState();
    return normalized;
  },

  getContextSnapshot(): {
    selectedText: string;
    hasSelection: boolean;
    inLink: boolean;
    linkHref: string | null;
    linkText: string;
    inTable: boolean;
    tableStyle: string;
    inImage: boolean;
    imagePos: number | null;
    imageAttrs: Record<string, unknown> | null;
    inShape: boolean;
    shapePos: number | null;
    shapeAttrs: Record<string, unknown> | null;
    activeChangeId: string | null;
    activeChangeKind: 'insertion' | 'deletion' | null;
    activeChangeAuthor: string;
    activeCommentId: string | null;
    highlight: string | null;
    viewMode: 'print' | 'continuous';
    currentPage: number;
    pageCount: number;
    misspelledWord: string | null;
    spellSuggestions: string[];
    spellFrom: number | null;
    spellTo: number | null;
  } {
    const ctx =
      pendingContextClick && Date.now() - pendingContextClick.timestamp < 1500
        ? pendingContextClick
        : null;
    pendingContextClick = null;

    const { from, to } = editor.state.selection;
    const selectedText = from === to ? '' : editor.state.doc.textBetween(from, to, '\n', ' ');
    const cursorMarks = inspectMarksAtCursor();
    const clickMarks = ctx && ctx.pos !== null ? inspectMarksAtCursor(ctx.pos) : null;

    const activeChangeId = ctx?.changeId || clickMarks?.changeId || cursorMarks.changeId;
    const activeChangeKind = ctx?.changeId
      ? ctx.changeKind
      : clickMarks?.changeId
        ? clickMarks.changeKind
        : cursorMarks.changeKind;
    const activeChangeAuthor = ctx?.changeId
      ? ctx.changeAuthor
      : clickMarks?.changeId
        ? clickMarks.changeAuthor
        : cursorMarks.changeAuthor;
    const activeCommentId = ctx?.commentId || clickMarks?.commentId || cursorMarks.commentId;

    const linkInfo = getActiveLinkInfo();
    const linkHref = ctx?.linkHref || (linkInfo ? linkInfo.href : null);
    const linkText = ctx?.linkHref ? ctx.linkText : (linkInfo ? linkInfo.text : '');
    const inLink = Boolean(linkHref);

    const pageCount = Math.max(1, getPageCount());
    const currentPage = Math.min(pageCount, Math.max(1, getCurrentPage(from)));
    const spellHit =
      (ctx && ctx.pos !== null ? getSpellcheckAtPos(editor.state, ctx.pos) : null) ||
      getSpellcheckAtPos(editor.state, from);
    const imgInfo = getSelectedImageInfo();
    const shapeInfo = getSelectedShapeInfo();
    const highlight = (editor.getAttributes('highlight')?.color as string | undefined) || null;

    return {
      selectedText,
      hasSelection: from !== to,
      inLink,
      linkHref,
      linkText,
      inTable: editor.isActive('table'),
      tableStyle: String(editor.getAttributes('table')?.tableStyle || 'modern'),
      inImage: Boolean(imgInfo),
      imagePos: imgInfo ? imgInfo.pos : null,
      imageAttrs: imgInfo
        ? {
            src: imgInfo.attrs.src ?? '',
            alt: imgInfo.attrs.alt ?? '',
            width: imgInfo.attrs.width ?? null,
            height: imgInfo.attrs.height ?? null,
            align: imgInfo.attrs.align ?? 'center',
            wrap: imgInfo.attrs.wrap ?? 'block',
            caption: imgInfo.attrs.caption ?? null,
            rotation: ((Math.round(Number(imgInfo.attrs.rotation) || 0) % 360) + 360) % 360,
          }
        : null,
      inShape: Boolean(shapeInfo),
      shapePos: shapeInfo ? shapeInfo.pos : null,
      shapeAttrs: shapeInfo ? { ...shapeInfo.attrs } : null,
      activeChangeId,
      activeChangeKind,
      activeChangeAuthor,
      activeCommentId,
      highlight,
      viewMode: getViewMode(),
      currentPage,
      pageCount,
      misspelledWord: spellHit ? spellHit.word : null,
      spellSuggestions: spellHit?.suggestions ?? [],
      spellFrom: spellHit ? spellHit.from : null,
      spellTo: spellHit ? spellHit.to : null,
    };
  },

  insertMath(latex = '', block = false): boolean {
    if (block) {
      return editor.chain().focus().setMathBlock(String(latex || '')).run();
    }
    return editor.chain().focus().setMathInline(String(latex || '')).run();
  },

  insertTextAtCursor(text: string): boolean {
    const raw = String(text ?? '');
    editor.commands.focus();
    const { from, to } = editor.state.selection;
    const tr = editor.state.tr;
    const tcEnabled = Boolean((editor.storage as unknown as Record<string, { enabled?: boolean }>).trackChanges?.enabled);
    let endPos = from;
    if (tcEnabled) {
      endPos = applyTrackedTextReplacement(editor, tr, from, to, raw);
    } else {
      const stepStart = tr.steps.length;
      const normalized = raw.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
      const parent = tr.doc.resolve(from).parent;
      if (parent.type.name === 'codeBlock') {
        tr.insertText(normalized, from, to);
      } else {
        const lines = normalized.split('\n');
        const schema = editor.state.schema;
        const marks = (editor.state.storedMarks ?? tr.doc.resolve(from).marks()).filter((m) =>
          parent.type.allowsMarkType(m.type)
        );
        const nodes = [] as Array<ReturnType<typeof schema.text>>;
        const hardBreakType = schema.nodes.hardBreak;
        lines.forEach((ln, idx) => {
          if (ln) nodes.push(schema.text(ln, marks));
          if (idx < lines.length - 1 && hardBreakType) nodes.push(hardBreakType.create());
        });
        if (nodes.length > 0) {
          tr.replaceWith(from, to, nodes);
        } else if (from < to) {
          tr.delete(from, to);
        }
      }
      endPos = tr.mapping.slice(stepStart).map(to, 1);
    }
    tr.setSelection(TextSelection.near(tr.doc.resolve(Math.max(0, Math.min(tr.doc.content.size, endPos))), -1));
    editor.view.dispatch(tr);
    return true;
  },

  insertDictatedText(text: string, autoSpace = true): boolean {
    const raw = String(text ?? '').trim();
    if (!raw) return false;
    editor.commands.focus();
    const { from, to } = editor.state.selection;
    const tr = editor.state.tr;
    const $from = tr.doc.resolve(from);
    let toInsert = raw;
    if (autoSpace && $from.parent.isTextblock && $from.parentOffset > 0) {
      let prevChar = '';
      let cursor = 0;
      const delType = editor.state.schema.marks.deletion;
      const childInfos: Array<{ end: number; text: string; isDel: boolean }> = [];
      $from.parent.forEach((child, offset) => {
        if (child.isText) {
          const isDel = Boolean(delType && child.marks.some((m) => m.type === delType));
          childInfos.push({ end: offset + child.nodeSize, text: child.text || '', isDel });
        } else {
          childInfos.push({ end: offset + child.nodeSize, text: ' ', isDel: false });
        }
        cursor = offset + child.nodeSize;
      });
      void cursor;
      for (let i = childInfos.length - 1; i >= 0; i -= 1) {
        const ci = childInfos[i];
        const startOff = ci.end - ci.text.length;
        if (startOff >= $from.parentOffset || ci.isDel) continue;
        const limit = Math.min(ci.text.length, $from.parentOffset - startOff);
        if (limit > 0) {
          prevChar = ci.text[limit - 1];
          break;
        }
      }
      if (prevChar && !/\s/.test(prevChar) && !/^[.,!?;:)\]}]/.test(raw)) {
        toInsert = ` ${raw}`;
      }
    }
    const tcEnabled = Boolean((editor.storage as unknown as Record<string, { enabled?: boolean }>).trackChanges?.enabled);
    let endPos = from;
    if (tcEnabled) {
      endPos = applyTrackedTextReplacement(editor, tr, from, to, toInsert);
    } else {
      const stepStart = tr.steps.length;
      const normalized = toInsert.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
      const parent = $from.parent;
      if (parent.type.name === 'codeBlock') {
        tr.insertText(normalized, from, to);
      } else {
        const lines = normalized.split('\n');
        const schema = editor.state.schema;
        const marks = (editor.state.storedMarks ?? $from.marks()).filter((m) =>
          parent.type.allowsMarkType(m.type)
        );
        const nodes = [] as Array<ReturnType<typeof schema.text>>;
        const hardBreakType = schema.nodes.hardBreak;
        lines.forEach((ln, idx) => {
          if (ln) nodes.push(schema.text(ln, marks));
          if (idx < lines.length - 1 && hardBreakType) nodes.push(hardBreakType.create());
        });
        if (nodes.length > 0) {
          tr.replaceWith(from, to, nodes);
        } else if (from < to) {
          tr.delete(from, to);
        }
      }
      endPos = tr.mapping.slice(stepStart).map(to, 1);
    }
    tr.setSelection(TextSelection.near(tr.doc.resolve(Math.max(0, Math.min(tr.doc.content.size, endPos))), -1));
    closeHistory(tr);
    tr.scrollIntoView();
    editor.view.dispatch(tr);
    editor.view.dispatch(closeHistory(editor.state.tr));
    return true;
  },

  getSelectedText(): string {
    const { from, to } = editor.state.selection;
    if (from === to) return '';
    return editor.state.doc.textBetween(from, to, '\n', ' ');
  },

  setZoom,
  setTheme,

  setPageSetup(setup: Partial<PageSetup>, markDirty = true): PageSetup {
    applyPageSetupToDOM(setup);
    if (markDirty !== false) {
      isDirty = true;
      notifyContentChanged();
    }
    return { ...currentPageSetup };
  },

  setTrackChanges(enabled: boolean): boolean {
    editor.storage.trackChanges.enabled = Boolean(enabled);
    emitSelectionState();
    return editor.storage.trackChanges.enabled;
  },

  setAuthor(author: string): string {
    editor.storage.trackChanges.author = String(author || 'User');
    return editor.storage.trackChanges.author;
  },

  applyAISuggestion(hunks: SuggestionHunk[], replaceSelection = true): boolean {
    const ok = applySuggestionHunks(editor, hunks, replaceSelection);
    if (ok) emitDocumentDerivedUpdates();
    return ok;
  },

  applyStructuredTrackChanges(mergedDocJson: Record<string, unknown> | string): boolean {
    const raw = typeof mergedDocJson === 'string' ? JSON.parse(mergedDocJson) : mergedDocJson;
    const clean = sanitizeProseMirrorNode(raw);
    const ok = clean ? applyStructuredTrackChangesToEditor(editor, clean) : false;
    if (ok) emitDocumentDerivedUpdates();
    return ok;
  },

  setRulerVisible(visible: boolean): boolean {
    const flag = Boolean(visible);
    setRulerDisplay(flag);
    if (flag) syncRulerFromEditor();
    return flag;
  },

  setColumns(cols: number): number {
    const n = Number(cols);
    const normalized: 1 | 2 | 3 = n === 2 || n === 3 ? n : 1;
    applyPageSetupToDOM({ columns: normalized });
    if (!suppressDirty) {
      isDirty = true;
      notifyContentChanged();
    }
    return normalized;
  },

  setSpellcheckEnabled(enabled: boolean): boolean {
    return setSpellcheckViewEnabled(editor.view, Boolean(enabled));
  },

  applySpellcheckResults(resultsObj: Record<string, string[]> | string[] | string): boolean {
    const parsed =
      typeof resultsObj === 'string'
        ? (JSON.parse(resultsObj) as Record<string, string[]> | string[])
        : resultsObj || {};
    applySpellcheckResultsToView(editor.view, parsed);
    return true;
  },

  applySpellSuggestions(word: string, suggestions: string[]): boolean {
    applySpellSuggestionsToView(editor.view, word, suggestions || []);
    return true;
  },

  acceptDictionaryWord(word: string): boolean {
    acceptDictionaryWordInView(editor.view, word);
    return true;
  },

  ignoreSpellcheckWord(word: string): boolean {
    ignoreSpellcheckWord(editor.view, word);
    return true;
  },

  replaceRangeText(from: number, to: number, replacement: string): boolean {
    return replaceRangeText(from, to, replacement);
  },

  insertCaption(label: 'Figure' | 'Table' | 'Equation' = 'Figure', text = ''): boolean {
    return editor.chain().focus().insertCaption(label, text).run();
  },

  insertCrossRef(targetId: string): boolean {
    const tid = String(targetId || '').trim();
    if (!tid) return false;
    return editor.chain().focus().insertCrossRef(tid).run();
  },

  listCaptions(): Array<{
    captionId: string;
    label: string;
    number: number;
    text: string;
    pos: number;
  }> {
    const captions: Array<{
      captionId: string;
      label: string;
      number: number;
      text: string;
      pos: number;
    }> = [];
    editor.state.doc.descendants((node, pos) => {
      if (node.type.name === 'caption') {
        captions.push({
          captionId: String(node.attrs.captionId || ''),
          label: String(node.attrs.label || 'Figure'),
          number: Number(node.attrs.number) || 1,
          text: node.textContent,
          pos,
        });
      }
    });
    return captions;
  },

  getSectionSpecs(): Array<{
    index: number;
    orientation: 'portrait' | 'landscape';
    columns: number;
    from: number;
    to: number;
    blocks: Array<Record<string, unknown>>;
  }> {
    const sections: Array<{
      index: number;
      orientation: 'portrait' | 'landscape';
      columns: number;
      from: number;
      to: number;
      blocks: Array<Record<string, unknown>>;
    }> = [];

    let curOrientation: 'portrait' | 'landscape' =
      currentPageSetup.orientation === 'landscape' ? 'landscape' : 'portrait';
    let curColumns = currentPageSetup.columns === 2 || currentPageSetup.columns === 3 ? currentPageSetup.columns : 1;
    let curFrom = 0;
    let curBlocks: Array<Record<string, unknown>> = [];
    let idx = 0;

    editor.state.doc.forEach((node, offset) => {
      if (node.type.name === 'sectionBreak') {
        sections.push({
          index: idx,
          orientation: curOrientation,
          columns: curColumns,
          from: curFrom,
          to: offset,
          blocks: curBlocks,
        });
        idx += 1;
        curOrientation = node.attrs?.orientation === 'portrait' ? 'portrait' : 'landscape';
        const rawCols = Number(node.attrs?.columns);
        curColumns = rawCols === 2 || rawCols === 3 ? rawCols : 1;
        curFrom = offset + node.nodeSize;
        curBlocks = [];
      } else {
        curBlocks.push(node.toJSON() as Record<string, unknown>);
      }
    });

    sections.push({
      index: idx,
      orientation: curOrientation,
      columns: curColumns,
      from: curFrom,
      to: editor.state.doc.content.size,
      blocks: curBlocks,
    });

    return sections;
  },

  acceptChange(changeId: string): boolean {
    const ok = acceptChange(editor, changeId);
    if (ok) emitDocumentDerivedUpdates();
    return ok;
  },

  rejectChange(changeId: string): boolean {
    const ok = rejectChange(editor, changeId);
    if (ok) emitDocumentDerivedUpdates();
    return ok;
  },

  acceptAllChanges(): boolean {
    const ok = acceptAllChanges(editor);
    if (ok) emitDocumentDerivedUpdates();
    return ok;
  },

  rejectAllChanges(): boolean {
    const ok = rejectAllChanges(editor);
    if (ok) emitDocumentDerivedUpdates();
    return ok;
  },

  addCommentOnSelection(commentId: string): { ok: boolean; commentId: string; quote: string } {
    const cid = String(commentId || '').trim();
    if (!cid) return { ok: false, commentId: '', quote: '' };

    let { from, to } = editor.state.selection;
    if (from === to) {
      // Expand empty caret to surrounding word if possible
      const $pos = editor.state.selection.$from;
      const parentText = $pos.parent.textBetween(0, $pos.parent.content.size, '', '\uFFFC');
      const offset = $pos.parentOffset;
      let start = offset;
      let end = offset;
      while (start > 0 && /\w/.test(parentText[start - 1])) start -= 1;
      while (end < parentText.length && /\w/.test(parentText[end])) end += 1;
      if (end > start) {
        const blockStart = $pos.start();
        from = blockStart + start;
        to = blockStart + end;
        editor.commands.setTextSelection({ from, to });
      }
    }

    const quote = from < to ? editor.state.doc.textBetween(from, to, ' ', ' ') : '';
    const ok = from < to ? editor.chain().focus().setComment(cid).run() : false;
    if (ok) {
      syncResolvedCommentDOM();
    }
    return { ok, commentId: cid, quote };
  },

  addCommentOnQuote(commentId: string, quote: string): { ok: boolean; commentId: string; quote: string } {
    const cid = String(commentId || '').trim();
    const rawQuote = String(quote || '').trim();
    if (!cid || !rawQuote) return { ok: false, commentId: cid, quote: '' };

    const { fullText, chunks } = buildSearchIndex();
    let matchStart = -1;
    let matchLen = 0;

    const exactIdx = fullText.indexOf(rawQuote);
    if (exactIdx !== -1) {
      matchStart = exactIdx;
      matchLen = rawQuote.length;
    } else {
      const ciIdx = fullText.toLowerCase().indexOf(rawQuote.toLowerCase());
      if (ciIdx !== -1) {
        matchStart = ciIdx;
        matchLen = rawQuote.length;
      } else {
        const tokens = rawQuote.split(/\s+/).filter(Boolean);
        if (tokens.length > 0) {
          const escaped = tokens.map((t) => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'));
          const re = new RegExp(escaped.join('\\s+'), 'i');
          const m = re.exec(fullText);
          if (m && m[0].length > 0) {
            matchStart = m.index;
            matchLen = m[0].length;
          }
        }
      }
    }

    if (matchStart !== -1 && matchLen > 0) {
      const from = linearOffsetToDocPos(chunks, matchStart, false);
      const to = linearOffsetToDocPos(chunks, matchStart + matchLen, true);
      const markType = editor.state.schema.marks.comment;
      if (markType && from < to) {
        const matchedText = fullText.slice(matchStart, matchStart + matchLen);
        const tr = editor.state.tr.addMark(from, to, markType.create({ commentId: cid }));
        editor.view.dispatch(tr);
        syncResolvedCommentDOM();
        return { ok: true, commentId: cid, quote: matchedText };
      }
    }

    return { ok: false, commentId: cid, quote: rawQuote };
  },

  removeCommentMark(commentId: string): boolean {
    const ok = editor.commands.unsetComment(String(commentId || ''));
    if (ok) {
      syncResolvedCommentDOM();
    }
    return ok;
  },

  setCommentsMeta(comments: Array<Record<string, unknown>>): void {
    currentComments = Array.isArray(comments) ? comments : [];
    const resolvedIds = currentComments
      .filter((c) => c && c.resolved)
      .map((c) => String(c.id || '').trim())
      .filter(Boolean);
    setResolvedComments(resolvedIds);
  },

  scrollToComment(commentId: string): boolean {
    const cid = String(commentId || '').trim();
    if (!cid) return false;

    const markType = editor.state.schema.marks.comment;
    if (markType) {
      let targetFrom = -1;
      let targetTo = -1;
      editor.state.doc.descendants((node, pos) => {
        if (targetFrom !== -1 || !node.isText) return;
        const found = node.marks.find((m) => m.type === markType && m.attrs.commentId === cid);
        if (found) {
          targetFrom = pos;
          targetTo = pos + node.nodeSize;
        }
      });
      if (targetFrom !== -1) {
        scrollSelectionIntoView(targetFrom, targetTo);
      }
    }

    const el = document.querySelector<HTMLElement>(`.comment-anchor[data-comment-id="${CSS.escape(cid)}"]`);
    if (!el) return false;
    el.scrollIntoView({ behavior: 'smooth', block: 'center' });
    el.classList.add('comment-flash');
    window.setTimeout(() => el.classList.remove('comment-flash'), 1200);
    return true;
  },

  scrollToHeading(index: number): boolean {
    const outline = extractOutline();
    const item = outline[Number(index)];
    if (!item) return false;
    scrollSelectionIntoView(item.pos + 1, item.pos + 1);
    const targetEl = editor.view.nodeDOM(item.pos) as HTMLElement | null;
    targetEl?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    return true;
  },

  scrollToChange(changeId: string): boolean {
    const cid = String(changeId || '').trim();
    if (!cid) return false;
    const changes = listTrackChanges(editor);
    const hit = changes.find((c) => c.changeId === cid);
    if (!hit) return false;
    scrollSelectionIntoView(hit.from, hit.to);
    const el = document.querySelector<HTMLElement>(`[data-change-id="${CSS.escape(cid)}"]`);
    el?.scrollIntoView({ behavior: 'smooth', block: 'center' });
    return true;
  },

  findNext,
  replaceCurrent,
  replaceAll,
  openLink: openHref,
};

window.editorAPI = editorAPI;

// ---------------------------------------------------------------------------
// Connect QWebChannel & Emit Initial State
// ---------------------------------------------------------------------------

initQtBridge(() => {
  lastSelectionStateJson = '';
  lastOutlineJson = '';
  lastStatsJson = '';
  lastTrackChangesJson = '';
  emitDocumentDerivedUpdates();
});

// Emit initial outline/stats/selection even in standalone browser mode
emitDocumentDerivedUpdates();
