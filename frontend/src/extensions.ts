import { Extension, Mark, Node, mergeAttributes } from '@tiptap/core';
import Image from '@tiptap/extension-image';
import Paragraph from '@tiptap/extension-paragraph';
import Table, { TableView } from '@tiptap/extension-table';
import TableCell from '@tiptap/extension-table-cell';
import TableHeader from '@tiptap/extension-table-header';
import type { Fragment as PMFragment, Node as PMNode } from '@tiptap/pm/model';
import { NodeSelection, Plugin, PluginKey, TextSelection, Transaction } from '@tiptap/pm/state';
import type { EditorView } from '@tiptap/pm/view';
import katex from 'katex';

export const TABLE_STYLES = ['modern', 'word-grid', 'apa', 'striped', 'accent-header'] as const;

function sliceContainsNodeTypes(fragment: PMFragment, names: Set<string>): boolean {
  for (let i = 0; i < fragment.childCount; i += 1) {
    const child = fragment.child(i);
    if (names.has(child.type.name)) return true;
    if (child.childCount > 0 && sliceContainsNodeTypes(child.content, names)) return true;
  }
  return false;
}

function transactionsInsertNodeTypes(transactions: readonly Transaction[], names: Set<string>): boolean {
  for (const tr of transactions) {
    if (!tr.docChanged) continue;
    if (!tr.steps || tr.steps.length === 0) return true;
    for (const step of tr.steps) {
      const slice = (step as unknown as { slice?: { content?: PMFragment } }).slice;
      if (!slice || !slice.content) return true;
      if (sliceContainsNodeTypes(slice.content, names)) return true;
    }
  }
  return false;
}

function transactionsTouchNodeTypes(
  transactions: readonly Transaction[],
  names: Set<string>
): boolean {
  for (const tr of transactions) {
    if (!tr.docChanged) continue;
    if (!tr.steps || tr.steps.length === 0) return true;
    for (let i = 0; i < tr.steps.length; i += 1) {
      const step = tr.steps[i] as unknown as {
        from?: unknown;
        to?: unknown;
        pos?: unknown;
        slice?: { content?: PMFragment };
      };
      const stepDoc = tr.docs[i] || tr.before;
      const hasRange = typeof step.from === 'number' && typeof step.to === 'number';
      if (hasRange) {
        const from = Math.max(0, Math.min(stepDoc.content.size, step.from as number));
        const to = Math.max(from, Math.min(stepDoc.content.size, step.to as number));
        const $from = stepDoc.resolve(from);
        for (let d = $from.depth; d >= 1; d -= 1) {
          if (names.has($from.node(d).type.name)) return true;
        }
        if (to > from) {
          let hit = false;
          stepDoc.nodesBetween(from, to, (node) => {
            if (hit) return false;
            if (names.has(node.type.name)) {
              hit = true;
              return false;
            }
            return true;
          });
          if (hit) return true;
        }
        if (step.slice && step.slice.content && sliceContainsNodeTypes(step.slice.content, names)) {
          return true;
        }
      } else if (typeof step.pos === 'number') {
        const pos = Math.max(0, Math.min(stepDoc.content.size, step.pos));
        const nodeAtPos = stepDoc.nodeAt(pos);
        if (nodeAtPos && names.has(nodeAtPos.type.name)) return true;
        const $pos = stepDoc.resolve(pos);
        for (let d = $pos.depth; d >= 1; d -= 1) {
          if (names.has($pos.node(d).type.name)) return true;
        }
      } else {
        return true;
      }
    }
  }
  return false;
}

function docHasNodeTypes(doc: PMNode, names: Set<string>): boolean {
  let found = false;
  doc.descendants((node) => {
    if (found) return false;
    if (names.has(node.type.name)) {
      found = true;
      return false;
    }
    return true;
  });
  return found;
}

// ---------------------------------------------------------------------------
// Module augmentation for custom TipTap commands
// ---------------------------------------------------------------------------

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    fontSize: {
      setFontSize: (fontSize: string) => ReturnType;
      unsetFontSize: () => ReturnType;
    };
    paragraphLayout: {
      setLineHeight: (lineHeight: string | number | null) => ReturnType;
      setSpaceBefore: (spaceBefore: number | null) => ReturnType;
      setSpaceAfter: (spaceAfter: number | null) => ReturnType;
      setIndent: (indent: number | null) => ReturnType;
    };
    customParagraph: {
      setParagraphIndents: (attrs: {
        leftIndent?: number;
        firstLineIndent?: number;
        tabStops?: number[];
      }) => ReturnType;
    };
    customTable: {
      setTableStyle: (tableStyle: string) => ReturnType;
    };
    pageBreak: {
      setPageBreak: (orientation?: string | null) => ReturnType;
    };
    sectionBreak: {
      setSectionBreak: (orientation?: 'portrait' | 'landscape', columns?: number) => ReturnType;
    };
    caption: {
      insertCaption: (label?: 'Figure' | 'Table' | 'Equation', text?: string) => ReturnType;
    };
    crossRef: {
      insertCrossRef: (targetId: string, label?: string, display?: string) => ReturnType;
    };
    mathInline: {
      setMathInline: (latex: string) => ReturnType;
    };
    mathBlock: {
      setMathBlock: (latex: string) => ReturnType;
    };
    comment: {
      setComment: (commentId: string) => ReturnType;
      unsetComment: (commentId: string) => ReturnType;
    };
    shapeBlock: {
      insertShape: (attrs?: Partial<ShapeAttrs>) => ReturnType;
    };
    footnote: {
      insertFootnote: (attrs?: { text?: string; kind?: FootnoteKind; id?: string }) => ReturnType;
      insertEndnote: (attrs?: { text?: string; id?: string }) => ReturnType;
      deleteFootnote: (id?: string) => ReturnType;
    };
    tocBlock: {
      insertToc: (attrs?: { title?: string; maxLevel?: number }) => ReturnType;
      updateToc: () => ReturnType;
    };
  }
}

export type FootnoteKind = 'footnote' | 'endnote';

export interface TocEntry {
  level: number;
  text: string;
  pos: number;
}

export type ShapeKind = 'hline' | 'vline' | 'arrow' | 'rect' | 'roundRect' | 'ellipse';
export type ShapeStrokeStyle = 'solid' | 'dashed' | 'dotted' | 'double';

export interface ShapeAttrs {
  shapeType: ShapeKind;
  width: number;
  height: number;
  strokeColor: string;
  strokeWidth: number;
  strokeStyle: ShapeStrokeStyle;
  fillColor: string;
  align: 'left' | 'center' | 'right';
  wrap: 'block' | 'left' | 'right';
  rotation: number;
  label: string;
}

// ---------------------------------------------------------------------------
// 1. FontSize (extends textStyle)
// ---------------------------------------------------------------------------

export const FontSize = Extension.create({
  name: 'fontSize',

  addOptions() {
    return {
      types: ['textStyle'],
    };
  },

  addGlobalAttributes() {
    return [
      {
        types: this.options.types,
        attributes: {
          fontSize: {
            default: null,
            parseHTML: (element) => element.style.fontSize || null,
            renderHTML: (attributes) => {
              if (!attributes.fontSize) return {};
              return { style: `font-size: ${attributes.fontSize}` };
            },
          },
        },
      },
    ];
  },

  addCommands() {
    return {
      setFontSize:
        (fontSize: string) =>
        ({ chain }) => {
          return chain().setMark('textStyle', { fontSize }).run();
        },
      unsetFontSize:
        () =>
        ({ chain }) => {
          return chain().setMark('textStyle', { fontSize: null }).removeEmptyTextStyle().run();
        },
    };
  },
});

// ---------------------------------------------------------------------------
// 2. ParagraphLayout (lineHeight, spaceBefore, spaceAfter, indent)
// ---------------------------------------------------------------------------

function _formatPtOrCss(val: unknown): string | null {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number') {
    return Number.isFinite(val) ? `${val}pt` : null;
  }
  const s = String(val).trim();
  if (!s) return null;
  if (/^-?\d+(?:\.\d+)?$/.test(s)) return `${s}pt`;
  return s;
}

function _parsePxAttr(raw: string | null | undefined): number {
  if (!raw) return 0;
  const s = String(raw).trim();
  if (!s) return 0;
  const n = parseFloat(s);
  if (!Number.isFinite(n)) return 0;
  if (s.endsWith('pt')) return Math.round((n * 96) / 72);
  if (s.endsWith('in')) return Math.round(n * 96);
  return Math.round(n);
}

function _parseTabStopsAttr(el: HTMLElement): number[] {
  const raw = el.getAttribute('data-tab-stops');
  if (!raw) return [];
  try {
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed.map((n) => Math.round(Number(n))).filter((n) => Number.isFinite(n) && n >= 0);
  } catch {
    return [];
  }
}

export const CustomParagraph = Paragraph.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      leftIndent: {
        default: 0,
        parseHTML: (el) => Math.max(0, _parsePxAttr(el.style.marginLeft)),
        renderHTML: (attrs) => {
          const v = Number(attrs.leftIndent) || 0;
          return v > 0 ? { style: `margin-left: ${v}px` } : {};
        },
      },
      firstLineIndent: {
        default: 0,
        parseHTML: (el) => _parsePxAttr(el.style.textIndent),
        renderHTML: (attrs) => {
          const v = Number(attrs.firstLineIndent) || 0;
          return v !== 0 ? { style: `text-indent: ${v}px` } : {};
        },
      },
      tabStops: {
        default: [],
        parseHTML: (el) => _parseTabStopsAttr(el),
        renderHTML: (attrs) => {
          const stops = Array.isArray(attrs.tabStops) ? attrs.tabStops : [];
          return stops.length > 0 ? { 'data-tab-stops': JSON.stringify(stops) } : {};
        },
      },
    };
  },

  addCommands() {
    return {
      ...this.parent?.(),
      setParagraphIndents:
        (attrs: { leftIndent?: number; firstLineIndent?: number; tabStops?: number[] }) =>
        ({ commands }) => {
          const patch: Record<string, unknown> = {};
          if (attrs.leftIndent !== undefined) {
            patch.leftIndent = Math.max(0, Math.round(Number(attrs.leftIndent) || 0));
          }
          if (attrs.firstLineIndent !== undefined) {
            patch.firstLineIndent = Math.round(Number(attrs.firstLineIndent) || 0);
          }
          if (attrs.tabStops !== undefined) {
            patch.tabStops = Array.isArray(attrs.tabStops)
              ? attrs.tabStops
                  .map((n) => Math.round(Number(n)))
                  .filter((n) => Number.isFinite(n) && n >= 0)
                  .sort((a, b) => a - b)
              : [];
          }
          if (Object.keys(patch).length === 0) return false;
          let applied = false;
          for (const t of ['paragraph', 'heading']) {
            if (commands.updateAttributes(t, patch)) {
              applied = true;
            }
          }
          return applied;
        },
    };
  },
});

export const ParagraphLayout = Extension.create({
  name: 'paragraphLayout',

  addOptions() {
    return {
      types: ['paragraph', 'heading'],
    };
  },

  addGlobalAttributes() {
    return [
      {
        types: this.options.types,
        attributes: {
          lineHeight: {
            default: null,
            parseHTML: (element) => {
              const raw = element.style.lineHeight;
              if (!raw) return null;
              const num = parseFloat(raw);
              return Number.isFinite(num) ? num : raw;
            },
            renderHTML: (attributes) => {
              if (attributes.lineHeight === null || attributes.lineHeight === undefined || attributes.lineHeight === '') {
                return {};
              }
              return { style: `line-height: ${attributes.lineHeight}` };
            },
          },
          spaceBefore: {
            default: null,
            parseHTML: (element) => {
              const raw = element.style.marginTop;
              if (!raw) return null;
              const num = parseFloat(raw);
              return Number.isFinite(num) ? num : null;
            },
            renderHTML: (attributes) => {
              const css = _formatPtOrCss(attributes.spaceBefore);
              return css ? { style: `margin-top: ${css}` } : {};
            },
          },
          spaceAfter: {
            default: null,
            parseHTML: (element) => {
              const raw = element.style.marginBottom;
              if (!raw) return null;
              const num = parseFloat(raw);
              return Number.isFinite(num) ? num : null;
            },
            renderHTML: (attributes) => {
              const css = _formatPtOrCss(attributes.spaceAfter);
              return css ? { style: `margin-bottom: ${css}` } : {};
            },
          },
          indent: {
            default: null,
            parseHTML: () => null,
            renderHTML: () => ({}),
          },
        },
      },
      {
        types: ['heading'],
        attributes: {
          leftIndent: {
            default: 0,
            parseHTML: (el) => _parsePxAttr(el.style.marginLeft),
            renderHTML: (attrs) => {
              const v = Number(attrs.leftIndent) || 0;
              return v > 0 ? { style: `margin-left: ${v}px` } : {};
            },
          },
          firstLineIndent: {
            default: 0,
            parseHTML: (el) => _parsePxAttr(el.style.textIndent),
            renderHTML: (attrs) => {
              const v = Number(attrs.firstLineIndent) || 0;
              return v !== 0 ? { style: `text-indent: ${v}px` } : {};
            },
          },
          tabStops: {
            default: [],
            parseHTML: (el) => _parseTabStopsAttr(el),
            renderHTML: (attrs) => {
              const stops = Array.isArray(attrs.tabStops) ? attrs.tabStops : [];
              return stops.length > 0 ? { 'data-tab-stops': JSON.stringify(stops) } : {};
            },
          },
        },
      },
    ];
  },

  addCommands() {
    const updateForTypes =
      (attrPatch: Record<string, unknown>) =>
      ({ commands }: { commands: { updateAttributes: (type: string, attrs: Record<string, unknown>) => boolean } }) => {
        let applied = false;
        for (const t of this.options.types as string[]) {
          if (commands.updateAttributes(t, attrPatch)) {
            applied = true;
          }
        }
        return applied;
      };

    return {
      setLineHeight: (lineHeight: string | number | null) => {
        const val =
          lineHeight === null || lineHeight === ''
            ? null
            : typeof lineHeight === 'number'
              ? lineHeight
              : Number.isFinite(Number(lineHeight))
                ? Number(lineHeight)
                : lineHeight;
        return updateForTypes({ lineHeight: val });
      },
      setSpaceBefore: (spaceBefore: number | null) => updateForTypes({ spaceBefore }),
      setSpaceAfter: (spaceAfter: number | null) => updateForTypes({ spaceAfter }),
      setIndent: (indent: number | null) => updateForTypes({ indent }),
    };
  },
});

// ---------------------------------------------------------------------------
// 3. CustomTable, CustomTableCell & CustomTableHeader
// ---------------------------------------------------------------------------

class StyledTableView extends TableView {
  constructor(node: PMNode, cellMinWidth: number) {
    super(node, cellMinWidth);
    this.table.setAttribute('data-table-style', String(node.attrs?.tableStyle || 'modern'));
  }

  update(node: PMNode): boolean {
    const ok = super.update(node);
    if (ok) {
      const nextStyle = String(node.attrs?.tableStyle || 'modern');
      if (this.table.getAttribute('data-table-style') !== nextStyle) {
        this.table.setAttribute('data-table-style', nextStyle);
      }
    }
    return ok;
  }
}

export const CustomTable = Table.extend({
  addOptions() {
    return {
      ...this.parent?.(),
      View: StyledTableView,
    };
  },

  addAttributes() {
    return {
      ...this.parent?.(),
      tableStyle: {
        default: 'modern',
        parseHTML: (el) => el.getAttribute('data-table-style') || 'modern',
        renderHTML: (attrs) => ({ 'data-table-style': attrs.tableStyle || 'modern' }),
      },
    };
  },

  addNodeView() {
    return ({ node }) => new StyledTableView(node, this.options.cellMinWidth);
  },

  addCommands() {
    return {
      ...this.parent?.(),
      setTableStyle:
        (tableStyle: string) =>
        ({ commands }) => {
          return commands.updateAttributes('table', { tableStyle: tableStyle || 'modern' });
        },
    };
  },
});

function _isLightBackground(raw: unknown): boolean {
  const s = String(raw || '').trim().toLowerCase();
  if (!s) return false;
  let r = 0;
  let g = 0;
  let b = 0;
  if (s.startsWith('#')) {
    let hex = s.slice(1);
    if (hex.length === 3) hex = hex.split('').map((c) => c + c).join('');
    if (hex.length !== 6) return false;
    r = parseInt(hex.slice(0, 2), 16);
    g = parseInt(hex.slice(2, 4), 16);
    b = parseInt(hex.slice(4, 6), 16);
  } else {
    const m = s.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/);
    if (!m) return false;
    r = Number(m[1]);
    g = Number(m[2]);
    b = Number(m[3]);
  }
  return 0.299 * r + 0.587 * g + 0.114 * b > 150;
}

export const CustomTableCell = TableCell.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      cellBorders: {
        default: null,
        parseHTML: (element) => {
          const raw = element.getAttribute('data-cell-borders');
          if (!raw) return null;
          try {
            const parsed = JSON.parse(raw);
            return parsed && typeof parsed === 'object' ? parsed : null;
          } catch {
            return null;
          }
        },
        renderHTML: (attributes) => {
          if (!attributes.cellBorders || typeof attributes.cellBorders !== 'object') return {};
          return { 'data-cell-borders': JSON.stringify(attributes.cellBorders) };
        },
      },
      backgroundColor: {
        default: null,
        parseHTML: (element) => element.style.backgroundColor || element.getAttribute('data-background-color') || null,
        renderHTML: (attributes) => {
          if (!attributes.backgroundColor) return {};
          const attrs: Record<string, string> = { style: `background-color: ${attributes.backgroundColor}` };
          if (_isLightBackground(attributes.backgroundColor)) {
            attrs['data-bg-luma'] = 'light';
          }
          return attrs;
        },
      },
    };
  },
});

export const CustomTableHeader = TableHeader.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      cellBorders: {
        default: null,
        parseHTML: (element) => {
          const raw = element.getAttribute('data-cell-borders');
          if (!raw) return null;
          try {
            const parsed = JSON.parse(raw);
            return parsed && typeof parsed === 'object' ? parsed : null;
          } catch {
            return null;
          }
        },
        renderHTML: (attributes) => {
          if (!attributes.cellBorders || typeof attributes.cellBorders !== 'object') return {};
          return { 'data-cell-borders': JSON.stringify(attributes.cellBorders) };
        },
      },
      backgroundColor: {
        default: null,
        parseHTML: (element) => element.style.backgroundColor || element.getAttribute('data-background-color') || null,
        renderHTML: (attributes) => {
          if (!attributes.backgroundColor) return {};
          const attrs: Record<string, string> = { style: `background-color: ${attributes.backgroundColor}` };
          if (_isLightBackground(attributes.backgroundColor)) {
            attrs['data-bg-luma'] = 'light';
          }
          return attrs;
        },
      },
    };
  },
});

// ---------------------------------------------------------------------------
// 4. ResizableImage (block image with 6-handle zoom-safe resize, wrap, drag-move, paste/drop)
// ---------------------------------------------------------------------------

type ResizeHandleKind = 'nw' | 'ne' | 'sw' | 'se' | 'w' | 'e';

const RESIZE_HANDLES: ReadonlyArray<{ kind: ResizeHandleKind; title: string }> = [
  { kind: 'nw', title: 'Drag corner to resize (Shift for freeform)' },
  { kind: 'ne', title: 'Drag corner to resize (Shift for freeform)' },
  { kind: 'sw', title: 'Drag corner to resize (Shift for freeform)' },
  { kind: 'se', title: 'Drag corner to resize (Shift for freeform)' },
  { kind: 'w', title: 'Drag edge to resize (Shift for width only)' },
  { kind: 'e', title: 'Drag edge to resize (Shift for width only)' },
];

const imagePasteDropPluginKey = new PluginKey('resizableImagePasteDrop');

function extractImageFiles(list: FileList | DataTransferItemList | null | undefined): File[] {
  const out: File[] = [];
  if (!list) return out;
  for (let i = 0; i < list.length; i += 1) {
    const entry = list[i] as File | DataTransferItem;
    if ('kind' in entry) {
      if (entry.kind === 'file' && entry.type.startsWith('image/')) {
        const f = entry.getAsFile();
        if (f) out.push(f);
      }
    } else if (entry instanceof File && entry.type.startsWith('image/')) {
      out.push(entry);
    }
  }
  return out;
}

function insertImageFileIntoView(view: EditorView, file: File, dropPos?: number | null): void {
  const imageType = view.state.schema.nodes.image;
  if (!imageType) return;
  const reader = new FileReader();
  reader.onload = () => {
    const src = typeof reader.result === 'string' ? reader.result : '';
    if (!src || view.isDestroyed) return;
    const node = imageType.create({
      src,
      alt: file.name || 'Pasted image',
      align: 'center',
      wrap: 'block',
    });
    let tr = view.state.tr;
    let targetPos: number;
    if (typeof dropPos === 'number') {
      targetPos = Math.max(0, Math.min(tr.doc.content.size, dropPos));
      tr = tr.insert(targetPos, node);
    } else {
      targetPos = tr.selection.from;
      tr = tr.replaceSelectionWith(node, false);
    }
    try {
      const approxPos = Math.max(0, Math.min(tr.doc.content.size - 1, targetPos));
      const maybeNode = tr.doc.nodeAt(approxPos);
      if (maybeNode && maybeNode.type === imageType) {
        tr = tr.setSelection(NodeSelection.create(tr.doc, approxPos));
      } else if (approxPos > 0) {
        const beforeNode = tr.doc.nodeAt(approxPos - 1);
        if (beforeNode && beforeNode.type === imageType) {
          tr = tr.setSelection(NodeSelection.create(tr.doc, approxPos - 1));
        }
      }
    } catch {
      // Fall back to ProseMirror default selection if resolved node differs.
    }
    view.dispatch(tr);
    view.focus();
  };
  reader.readAsDataURL(file);
}

export const ResizableImage = Image.extend({
  inline: false,
  group: 'block',
  draggable: true,

  addOptions() {
    return {
      ...this.parent?.(),
      inline: false,
      allowBase64: true,
      HTMLAttributes: {},
    };
  },

  addAttributes() {
    return {
      ...this.parent?.(),
      width: {
        default: null,
        parseHTML: (el) => {
          const raw = el.getAttribute('width') || el.style.width;
          if (!raw) return null;
          const n = parseInt(raw, 10);
          return Number.isFinite(n) && n > 0 ? n : null;
        },
        renderHTML: (attrs) => (attrs.width ? { width: String(attrs.width) } : {}),
      },
      height: {
        default: null,
        parseHTML: (el) => {
          const raw = el.getAttribute('height') || el.style.height;
          if (!raw) return null;
          const n = parseInt(raw, 10);
          return Number.isFinite(n) && n > 0 ? n : null;
        },
        renderHTML: (attrs) => (attrs.height ? { height: String(attrs.height) } : {}),
      },
      align: {
        default: 'center',
        parseHTML: (el) => el.getAttribute('data-align') || 'center',
        renderHTML: (attrs) => (attrs.align ? { 'data-align': attrs.align } : {}),
      },
      wrap: {
        default: 'block',
        parseHTML: (el) => el.getAttribute('data-wrap') || 'block',
        renderHTML: (attrs) => (attrs.wrap ? { 'data-wrap': attrs.wrap } : {}),
      },
      caption: {
        default: null,
        parseHTML: (el) => el.getAttribute('data-caption') || null,
        renderHTML: (attrs) => (attrs.caption ? { 'data-caption': attrs.caption } : {}),
      },
      rotation: {
        default: 0,
        parseHTML: (el) => {
          const n = parseInt(el.getAttribute('data-rotation') || '0', 10);
          return Number.isFinite(n) ? ((n % 360) + 360) % 360 : 0;
        },
        renderHTML: (attrs) => {
          const r = ((Math.round(Number(attrs.rotation) || 0) % 360) + 360) % 360;
          return r ? { 'data-rotation': String(r) } : {};
        },
      },
    };
  },

  addProseMirrorPlugins() {
    return [
      ...(this.parent?.() ?? []),
      new Plugin({
        key: imagePasteDropPluginKey,
        props: {
          handlePaste(view, event) {
            const cb = event.clipboardData;
            if (!cb) return false;
            let imageFiles = extractImageFiles(cb.items);
            if (imageFiles.length === 0) {
              imageFiles = extractImageFiles(cb.files);
            }
            if (imageFiles.length === 0) return false;

            const plain = (cb.getData('text/plain') || '').trim();
            const html = cb.getData('text/html') || '';
            const htmlText = html
              .replace(/<img\b[^>]*>/gi, '')
              .replace(/<[^>]+>/g, '')
              .trim();
            if (plain || htmlText) {
              // Mixed text + image clipboard payload: allow normal rich paste.
              return false;
            }

            event.preventDefault();
            for (const file of imageFiles) {
              insertImageFileIntoView(view, file);
            }
            return true;
          },
          handleDrop(view, event, _slice, moved) {
            if (moved) return false;
            const dt = event.dataTransfer;
            if (!dt || !dt.files || dt.files.length === 0) return false;
            const imageFiles = extractImageFiles(dt.files);
            if (imageFiles.length === 0) return false;

            event.preventDefault();
            const coords = view.posAtCoords({ left: event.clientX, top: event.clientY });
            const dropPos = coords ? coords.pos : view.state.selection.to;
            for (const file of imageFiles) {
              insertImageFileIntoView(view, file, dropPos);
            }
            return true;
          },
        },
      }),
    ];
  },

  addNodeView() {
    return ({ node, editor, getPos }) => {
      let currentNode = node;

      const wrapper = document.createElement('figure');
      wrapper.className = 'resizable-image-wrapper';
      wrapper.draggable = true;

      const box = document.createElement('div');
      box.className = 'resizable-image-box';

      const img = document.createElement('img');
      img.draggable = false;

      const dragGrip = document.createElement('span');
      dragGrip.className = 'image-drag-grip';
      dragGrip.textContent = '⋮⋮ Move';
      dragGrip.title = 'Drag image to move anywhere in document';

      const sizeBadge = document.createElement('span');
      sizeBadge.className = 'image-size-badge';
      sizeBadge.hidden = true;

      box.appendChild(img);
      box.appendChild(dragGrip);
      box.appendChild(sizeBadge);

      const handleEls: HTMLDivElement[] = [];
      for (const spec of RESIZE_HANDLES) {
        const handle = document.createElement('div');
        handle.className = 'resize-handle';
        handle.setAttribute('data-handle', spec.kind);
        handle.title = spec.title;
        handle.draggable = false;
        box.appendChild(handle);
        handleEls.push(handle);
      }

      const captionEl = document.createElement('figcaption');
      captionEl.className = 'resizable-image-caption';
      captionEl.title = 'Double-click to edit caption';

      wrapper.appendChild(box);
      wrapper.appendChild(captionEl);

      const applyImageBoxRotation = (w: number, h: number, rotDeg: number) => {
        const rot = ((Math.round(rotDeg) % 360) + 360) % 360;
        wrapper.setAttribute('data-rotation', String(rot));
        if (rot === 0) {
          box.style.width = '';
          box.style.height = '';
          img.style.position = '';
          img.style.left = '';
          img.style.top = '';
          img.style.transform = '';
          return;
        }
        const rad = (rot * Math.PI) / 180;
        const rotW = Math.max(32, Math.ceil(Math.abs(w * Math.cos(rad)) + Math.abs(h * Math.sin(rad))));
        const rotH = Math.max(24, Math.ceil(Math.abs(w * Math.sin(rad)) + Math.abs(h * Math.cos(rad))));
        box.style.width = `${rotW}px`;
        box.style.height = `${rotH}px`;
        img.style.position = 'absolute';
        img.style.left = '50%';
        img.style.top = '50%';
        img.style.width = `${w}px`;
        img.style.height = `${h}px`;
        img.style.transform = `translate(-50%, -50%) rotate(${rot}deg)`;
      };

      const syncAttrs = (n: typeof node) => {
        const a = n.attrs;
        img.src = a.src || '';
        img.alt = a.alt || '';
        if (a.title) img.title = a.title;
        else img.removeAttribute('title');

        const rot = ((Math.round(Number(a.rotation) || 0) % 360) + 360) % 360;
        if (rot !== 0) {
          const effW = Math.max(
            32,
            Number(a.width) || (img.naturalWidth > 0 ? Math.min(640, img.naturalWidth) : 240)
          );
          const effH = Math.max(
            24,
            Number(a.height) ||
              (img.naturalWidth > 0 ? Math.round((effW * img.naturalHeight) / img.naturalWidth) : 160)
          );
          applyImageBoxRotation(effW, effH, rot);
        } else {
          applyImageBoxRotation(0, 0, 0);
          if (a.width && a.height) {
            img.style.width = `${a.width}px`;
            img.style.height = `${a.height}px`;
          } else if (a.width) {
            img.style.width = `${a.width}px`;
            img.style.height = 'auto';
          } else if (a.height) {
            img.style.width = 'auto';
            img.style.height = `${a.height}px`;
          } else {
            img.style.width = '';
            img.style.height = '';
          }
        }

        const align = a.align || 'center';
        const wrap = a.wrap || 'block';
        wrapper.setAttribute('data-align', align);
        wrapper.setAttribute('data-wrap', wrap);

        if (a.caption) {
          captionEl.textContent = a.caption;
          captionEl.style.display = '';
        } else {
          captionEl.textContent = '';
          captionEl.style.display = 'none';
        }
      };

      img.addEventListener('load', () => {
        const rot = ((Math.round(Number(currentNode.attrs.rotation) || 0) % 360) + 360) % 360;
        if (rot !== 0 && (!currentNode.attrs.width || !currentNode.attrs.height)) {
          syncAttrs(currentNode);
        }
      });

      syncAttrs(currentNode);

      // Select image cleanly on click without preventing HTML5 dragstart
      wrapper.addEventListener('mousedown', (ev: MouseEvent) => {
        const target = ev.target as HTMLElement | null;
        if (target?.closest?.('.resize-handle')) return;
        if (typeof getPos !== 'function') return;
        const pos = getPos();
        if (typeof pos !== 'number') return;
        const { selection, doc } = editor.view.state;
        const alreadySelected =
          selection instanceof NodeSelection && selection.from === pos;
        if (!alreadySelected) {
          const tr = editor.view.state.tr.setSelection(NodeSelection.create(doc, pos));
          editor.view.dispatch(tr);
        }
      });

      wrapper.addEventListener('dragstart', (ev: DragEvent) => {
        const target = ev.target as HTMLElement | null;
        if (target?.closest?.('.resize-handle')) {
          ev.preventDefault();
          return;
        }
        if (typeof getPos === 'function') {
          const pos = getPos();
          if (typeof pos === 'number') {
            const { selection, doc } = editor.view.state;
            if (!(selection instanceof NodeSelection && selection.from === pos)) {
              editor.view.dispatch(
                editor.view.state.tr.setSelection(NodeSelection.create(doc, pos))
              );
            }
          }
        }
      });

      captionEl.addEventListener('dblclick', (ev: MouseEvent) => {
        ev.preventDefault();
        ev.stopPropagation();
        window.dispatchEvent(new CustomEvent('editor:image-edit-caption'));
      });

      let dragging = false;
      let activeHandleKind: ResizeHandleKind = 'se';
      let activeHandleEl: HTMLElement | null = null;
      let activePointerId: number | null = null;
      let startX = 0;
      let startY = 0;
      let startW = 0;
      let startH = 0;
      let scaleFactor = 1;
      let maxContentW = 900;
      let aspectRatio = 1;
      let latestW = 0;
      let latestH = 0;

      const clamp = (val: number, minV: number, maxV: number) =>
        Math.max(minV, Math.min(maxV, val));

      const cleanupPointerListeners = () => {
        window.removeEventListener('pointermove', onPointerMove);
        window.removeEventListener('pointerup', onPointerEnd);
        window.removeEventListener('pointercancel', onPointerEnd);
      };

      const onPointerMove = (ev: PointerEvent) => {
        if (!dragging) return;
        const dx = (ev.clientX - startX) / (scaleFactor || 1);
        const dy = (ev.clientY - startY) / (scaleFactor || 1);
        const signX = activeHandleKind.includes('w') ? -1 : 1;
        const signY = activeHandleKind.includes('n') ? -1 : 1;
        const isSideOnly = activeHandleKind === 'w' || activeHandleKind === 'e';

        if (ev.shiftKey) {
          latestW = clamp(Math.round(startW + signX * dx), 32, maxContentW);
          latestH = isSideOnly
            ? startH
            : clamp(Math.round(startH + signY * dy), 24, 1400);
          sizeBadge.textContent = `${latestW} × ${latestH} px (Free)`;
        } else {
          latestW = clamp(Math.round(startW + signX * dx), 32, maxContentW);
          latestH = clamp(Math.round(latestW / Math.max(0.05, aspectRatio)), 24, 1400);
          sizeBadge.textContent = `${latestW} × ${latestH} px`;
        }

        img.style.width = `${latestW}px`;
        img.style.height = `${latestH}px`;
        const rot = Number(currentNode.attrs.rotation) || 0;
        if (rot !== 0) {
          applyImageBoxRotation(latestW, latestH, rot);
        }
      };

      const onPointerEnd = () => {
        if (!dragging) return;
        dragging = false;
        wrapper.classList.remove('resizing');
        sizeBadge.hidden = true;
        if (activeHandleEl && activePointerId !== null) {
          try {
            activeHandleEl.releasePointerCapture(activePointerId);
          } catch {
            // Ignore if pointer capture already ended.
          }
        }
        activeHandleEl = null;
        activePointerId = null;
        cleanupPointerListeners();

        if (typeof getPos === 'function') {
          const pos = getPos();
          if (typeof pos === 'number') {
            let tr = editor.view.state.tr.setNodeMarkup(pos, undefined, {
              ...currentNode.attrs,
              width: latestW,
              height: latestH,
            });
            try {
              tr = tr.setSelection(NodeSelection.create(tr.doc, pos));
            } catch {
              // Keep existing selection if node moved.
            }
            editor.view.dispatch(tr);
          }
        }
      };

      for (const hEl of handleEls) {
        hEl.addEventListener('pointerdown', (ev: PointerEvent) => {
          ev.preventDefault();
          ev.stopPropagation();

          const rect = img.getBoundingClientRect();
          const edRect = editor.view.dom.getBoundingClientRect();
          const edW = editor.view.dom.offsetWidth || edRect.width || 240;
          scaleFactor = edW > 0 && edRect.width > 0 ? edRect.width / edW : 1;

          const editorStyle = window.getComputedStyle(editor.view.dom);
          const padL = parseFloat(editorStyle.paddingLeft || '0') || 0;
          const padR = parseFloat(editorStyle.paddingRight || '0') || 0;
          const domInnerW = Math.round(editor.view.dom.clientWidth - padL - padR);
          maxContentW = Math.max(200, domInnerW > 120 ? domInnerW : 900);

          const measuredW = Math.round(img.offsetWidth || rect.width / scaleFactor || 240);
          const measuredH = Math.round(img.offsetHeight || rect.height / scaleFactor || 160);
          startW = clamp(currentNode.attrs.width || measuredW, 32, maxContentW);
          startH = Math.max(24, currentNode.attrs.height || measuredH);

          if (img.naturalWidth > 0 && img.naturalHeight > 0 && !ev.shiftKey && !currentNode.attrs.height) {
            aspectRatio = img.naturalWidth / img.naturalHeight;
          } else {
            aspectRatio = startW / Math.max(1, startH);
          }

          activeHandleKind = (hEl.getAttribute('data-handle') as ResizeHandleKind) || 'se';
          activeHandleEl = hEl;
          activePointerId = ev.pointerId;
          try {
            hEl.setPointerCapture(ev.pointerId);
          } catch {
            // Optional in synthetic test events.
          }

          startX = ev.clientX;
          startY = ev.clientY;
          latestW = startW;
          latestH = startH;
          dragging = true;
          wrapper.classList.add('resizing');
          sizeBadge.textContent = `${latestW} × ${latestH} px`;
          sizeBadge.hidden = false;

          window.addEventListener('pointermove', onPointerMove);
          window.addEventListener('pointerup', onPointerEnd);
          window.addEventListener('pointercancel', onPointerEnd);
        });
      }

      return {
        dom: wrapper,
        update(updatedNode) {
          if (updatedNode.type !== currentNode.type) return false;
          currentNode = updatedNode;
          syncAttrs(currentNode);
          return true;
        },
        selectNode() {
          wrapper.classList.add('ProseMirror-selectednode');
        },
        deselectNode() {
          wrapper.classList.remove('ProseMirror-selectednode');
        },
        ignoreMutation() {
          return true;
        },
        stopEvent(ev: Event) {
          const target = ev.target as HTMLElement | null;
          if (target?.closest?.('.resize-handle')) return true;
          return false;
        },
        destroy() {
          cleanupPointerListeners();
        },
      };
    };
  },
});

// ---------------------------------------------------------------------------
// 5. PageBreak & SectionBreak (sheet-break-gap NodeViews)
// ---------------------------------------------------------------------------

export const PageBreak = Node.create({
  name: 'pageBreak',
  group: 'block',
  atom: true,
  selectable: true,
  draggable: false,

  addAttributes() {
    return {
      orientation: {
        default: null,
        parseHTML: (el) => {
          const v = el.getAttribute('data-orientation');
          return v === 'portrait' || v === 'landscape' ? v : null;
        },
        renderHTML: (attrs) => (attrs.orientation ? { 'data-orientation': attrs.orientation } : {}),
      },
    };
  },

  parseHTML() {
    return [{ tag: 'div[data-type="page-break"]' }];
  },

  renderHTML({ HTMLAttributes }) {
    return [
      'div',
      mergeAttributes(HTMLAttributes, { 'data-type': 'page-break', class: 'page-break-node sheet-break-gap' }),
    ];
  },

  addCommands() {
    return {
      setPageBreak:
        (orientation?: string | null) =>
        ({ commands }) => {
          return commands.insertContent({
            type: this.name,
            attrs: { orientation: orientation ?? null },
          });
        },
    };
  },

  addNodeView() {
    return ({ node }) => {
      let currentNode = node;
      const dom = document.createElement('div');
      dom.className = 'page-break-node sheet-break-gap';
      dom.setAttribute('data-type', 'page-break');
      dom.contentEditable = 'false';

      const footer = document.createElement('div');
      footer.className = 'sheet-break-footer';
      const footerText = document.createElement('span');
      footerText.className = 'sheet-break-footer-text';
      footerText.textContent = document.getElementById('page-footer')?.textContent || '';
      const pageNumEl = document.createElement('span');
      pageNumEl.className = 'sheet-break-page-num';
      footer.appendChild(footerText);
      footer.appendChild(pageNumEl);

      const band = document.createElement('div');
      band.className = 'sheet-break-band';
      const badge = document.createElement('span');
      badge.className = 'page-break-badge';
      const label = document.createElement('span');
      label.className = 'page-break-label';
      label.textContent = 'Page Break';
      badge.appendChild(label);
      band.appendChild(badge);

      const header = document.createElement('div');
      header.className = 'sheet-break-header';
      const headerText = document.createElement('span');
      headerText.className = 'sheet-break-header-text';
      headerText.textContent = document.getElementById('page-header')?.textContent || '';
      header.appendChild(headerText);

      dom.appendChild(footer);
      dom.appendChild(band);
      dom.appendChild(header);

      const sync = (n: typeof node) => {
        const ori = n.attrs.orientation;
        if (ori === 'portrait' || ori === 'landscape') {
          dom.setAttribute('data-orientation', ori);
        } else {
          dom.removeAttribute('data-orientation');
        }
      };

      sync(currentNode);

      return {
        dom,
        update(updatedNode) {
          if (updatedNode.type !== currentNode.type) return false;
          currentNode = updatedNode;
          sync(currentNode);
          return true;
        },
        selectNode() {
          dom.classList.add('ProseMirror-selectednode');
        },
        deselectNode() {
          dom.classList.remove('ProseMirror-selectednode');
        },
        ignoreMutation() {
          return true;
        },
      };
    };
  },
});

export const SectionBreak = Node.create({
  name: 'sectionBreak',
  group: 'block',
  atom: true,
  selectable: true,
  draggable: false,

  addAttributes() {
    return {
      orientation: {
        default: 'landscape',
        parseHTML: (el) => (el.getAttribute('data-orientation') === 'portrait' ? 'portrait' : 'landscape'),
        renderHTML: (attrs) => ({ 'data-orientation': attrs.orientation === 'portrait' ? 'portrait' : 'landscape' }),
      },
      columns: {
        default: 1,
        parseHTML: (el) => {
          const n = parseInt(el.getAttribute('data-columns') || '1', 10);
          return n === 2 || n === 3 ? n : 1;
        },
        renderHTML: (attrs) => {
          const n = Number(attrs.columns);
          const cols = n === 2 || n === 3 ? n : 1;
          return { 'data-columns': String(cols) };
        },
      },
      breakType: {
        default: 'nextPage',
        parseHTML: (el) => el.getAttribute('data-break-type') || 'nextPage',
        renderHTML: (attrs) => ({ 'data-break-type': attrs.breakType || 'nextPage' }),
      },
    };
  },

  parseHTML() {
    return [{ tag: 'div[data-type="section-break"]' }];
  },

  renderHTML({ HTMLAttributes }) {
    return [
      'div',
      mergeAttributes(HTMLAttributes, { 'data-type': 'section-break', class: 'section-break-node sheet-break-gap' }),
    ];
  },

  addCommands() {
    return {
      setSectionBreak:
        (orientation: 'portrait' | 'landscape' = 'landscape', columns = 1) =>
        ({ commands }) => {
          const cols = columns === 2 || columns === 3 ? columns : 1;
          return commands.insertContent({
            type: this.name,
            attrs: {
              orientation: orientation === 'portrait' ? 'portrait' : 'landscape',
              columns: cols,
              breakType: 'nextPage',
            },
          });
        },
    };
  },

  addNodeView() {
    return ({ node, editor, getPos }) => {
      let currentNode = node;
      const dom = document.createElement('div');
      dom.className = 'section-break-node sheet-break-gap';
      dom.setAttribute('data-type', 'section-break');
      dom.contentEditable = 'false';

      const footer = document.createElement('div');
      footer.className = 'sheet-break-footer';
      const footerText = document.createElement('span');
      footerText.className = 'sheet-break-footer-text';
      footerText.textContent = document.getElementById('page-footer')?.textContent || '';
      const pageNumEl = document.createElement('span');
      pageNumEl.className = 'sheet-break-page-num';
      footer.appendChild(footerText);
      footer.appendChild(pageNumEl);

      const band = document.createElement('div');
      band.className = 'sheet-break-band';
      const badge = document.createElement('span');
      badge.className = 'section-break-badge';
      const label = document.createElement('span');
      label.className = 'page-break-label section-break-label';
      label.textContent = 'Section Break — Landscape';

      const pill = document.createElement('button');
      pill.type = 'button';
      pill.className = 'page-break-pill';
      pill.title = 'Click to toggle section orientation (Portrait / Landscape)';

      badge.appendChild(label);
      badge.appendChild(pill);
      band.appendChild(badge);

      const header = document.createElement('div');
      header.className = 'sheet-break-header';
      const headerText = document.createElement('span');
      headerText.className = 'sheet-break-header-text';
      headerText.textContent = document.getElementById('page-header')?.textContent || '';
      header.appendChild(headerText);

      dom.appendChild(footer);
      dom.appendChild(band);
      dom.appendChild(header);

      const sync = (n: typeof node) => {
        const ori = n.attrs.orientation === 'portrait' ? 'portrait' : 'landscape';
        const cols = n.attrs.columns === 2 || n.attrs.columns === 3 ? Number(n.attrs.columns) : 1;
        const breakType = String(n.attrs.breakType || 'nextPage');
        dom.setAttribute('data-orientation', ori);
        dom.setAttribute('data-columns', String(cols));
        dom.setAttribute('data-break-type', breakType);
        const oriTitle = ori === 'landscape' ? 'Landscape' : 'Portrait';
        const colSuffix = cols > 1 ? ` · ${cols} Columns` : '';
        label.textContent = `Section Break — ${oriTitle}${colSuffix}`;
        pill.textContent = oriTitle;
        pill.dataset.orientation = ori;
      };

      sync(currentNode);

      pill.addEventListener('click', (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        if (typeof getPos !== 'function') return;
        const pos = getPos();
        if (typeof pos !== 'number') return;
        const cur = currentNode.attrs.orientation === 'portrait' ? 'portrait' : 'landscape';
        const next: 'portrait' | 'landscape' = cur === 'landscape' ? 'portrait' : 'landscape';
        const tr = editor.view.state.tr.setNodeMarkup(pos, undefined, {
          ...currentNode.attrs,
          orientation: next,
        });
        editor.view.dispatch(tr);
      });

      return {
        dom,
        update(updatedNode) {
          if (updatedNode.type !== currentNode.type) return false;
          currentNode = updatedNode;
          sync(currentNode);
          return true;
        },
        selectNode() {
          dom.classList.add('ProseMirror-selectednode');
        },
        deselectNode() {
          dom.classList.remove('ProseMirror-selectednode');
        },
        ignoreMutation() {
          return true;
        },
      };
    };
  },
});

// ---------------------------------------------------------------------------
// 6. MathInline & MathBlock (KaTeX offline rendering + click-to-edit)
// ---------------------------------------------------------------------------

function renderKatexSafe(latex: string, displayMode: boolean): string {
  const expr = (latex || '').trim() || (displayMode ? 'E = mc^2' : 'x');
  try {
    return katex.renderToString(expr, {
      throwOnError: false,
      displayMode,
      strict: false,
    });
  } catch {
    return expr.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }
}

export const MathInline = Node.create({
  name: 'mathInline',
  inline: true,
  group: 'inline',
  atom: true,
  selectable: true,

  addAttributes() {
    return {
      latex: {
        default: '',
        parseHTML: (el) => el.getAttribute('data-latex') || el.textContent || '',
        renderHTML: (attrs) => ({ 'data-latex': attrs.latex || '' }),
      },
    };
  },

  parseHTML() {
    return [{ tag: 'span[data-type="math-inline"]' }];
  },

  renderHTML({ HTMLAttributes }) {
    return ['span', mergeAttributes(HTMLAttributes, { 'data-type': 'math-inline', class: 'math-inline' })];
  },

  addCommands() {
    return {
      setMathInline:
        (latex: string) =>
        ({ commands }) => {
          return commands.insertContent({ type: this.name, attrs: { latex } });
        },
    };
  },

  addNodeView() {
    return ({ node, editor, getPos }) => {
      let currentNode = node;
      const dom = document.createElement('span');
      dom.className = 'math-inline';
      dom.setAttribute('data-type', 'math-inline');
      dom.title = 'Click to edit LaTeX formula';
      dom.contentEditable = 'false';

      const sync = (n: typeof node) => {
        const latex = String(n.attrs.latex || '');
        dom.setAttribute('data-latex', latex);
        dom.innerHTML = renderKatexSafe(latex, false);
      };

      sync(currentNode);

      dom.addEventListener('click', (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        if (typeof getPos !== 'function') return;
        const pos = getPos();
        if (typeof pos !== 'number') return;
        const updated = window.prompt('Edit inline LaTeX:', String(currentNode.attrs.latex || ''));
        if (updated === null) return;
        const tr = editor.view.state.tr.setNodeMarkup(pos, undefined, { latex: updated });
        editor.view.dispatch(tr);
      });

      return {
        dom,
        update(updatedNode) {
          if (updatedNode.type !== currentNode.type) return false;
          currentNode = updatedNode;
          sync(currentNode);
          return true;
        },
        selectNode() {
          dom.classList.add('ProseMirror-selectednode');
        },
        deselectNode() {
          dom.classList.remove('ProseMirror-selectednode');
        },
        ignoreMutation() {
          return true;
        },
      };
    };
  },
});

export const MathBlock = Node.create({
  name: 'mathBlock',
  group: 'block',
  atom: true,
  selectable: true,

  addAttributes() {
    return {
      latex: {
        default: '',
        parseHTML: (el) => el.getAttribute('data-latex') || el.textContent || '',
        renderHTML: (attrs) => ({ 'data-latex': attrs.latex || '' }),
      },
    };
  },

  parseHTML() {
    return [{ tag: 'div[data-type="math-block"]' }];
  },

  renderHTML({ HTMLAttributes }) {
    return ['div', mergeAttributes(HTMLAttributes, { 'data-type': 'math-block', class: 'math-block' })];
  },

  addCommands() {
    return {
      setMathBlock:
        (latex: string) =>
        ({ commands }) => {
          return commands.insertContent({ type: this.name, attrs: { latex } });
        },
    };
  },

  addNodeView() {
    return ({ node, editor, getPos }) => {
      let currentNode = node;
      const dom = document.createElement('div');
      dom.className = 'math-block';
      dom.setAttribute('data-type', 'math-block');
      dom.title = 'Click to edit display LaTeX equation';
      dom.contentEditable = 'false';

      const sync = (n: typeof node) => {
        const latex = String(n.attrs.latex || '');
        dom.setAttribute('data-latex', latex);
        dom.innerHTML = renderKatexSafe(latex, true);
      };

      sync(currentNode);

      dom.addEventListener('click', (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        if (typeof getPos !== 'function') return;
        const pos = getPos();
        if (typeof pos !== 'number') return;
        const updated = window.prompt('Edit block LaTeX:', String(currentNode.attrs.latex || ''));
        if (updated === null) return;
        const tr = editor.view.state.tr.setNodeMarkup(pos, undefined, { latex: updated });
        editor.view.dispatch(tr);
      });

      return {
        dom,
        update(updatedNode) {
          if (updatedNode.type !== currentNode.type) return false;
          currentNode = updatedNode;
          sync(currentNode);
          return true;
        },
        selectNode() {
          dom.classList.add('ProseMirror-selectednode');
        },
        deselectNode() {
          dom.classList.remove('ProseMirror-selectednode');
        },
        ignoreMutation() {
          return true;
        },
      };
    };
  },
});

// ---------------------------------------------------------------------------
// 7. CommentMark + resolved state helper
// ---------------------------------------------------------------------------

let resolvedCommentIds = new Set<string>();
let _hasResolvedCommentDom = false;

export function syncResolvedCommentDOM(): void {
  if (resolvedCommentIds.size === 0 && !_hasResolvedCommentDom) {
    return;
  }
  const anchors = document.querySelectorAll<HTMLElement>('.comment-anchor[data-comment-id]');
  let anyResolved = false;
  anchors.forEach((el) => {
    const cid = el.getAttribute('data-comment-id') || '';
    const wantResolved = Boolean(cid && resolvedCommentIds.has(cid));
    if (wantResolved) {
      if (!el.classList.contains('resolved')) el.classList.add('resolved');
      anyResolved = true;
    } else if (el.classList.contains('resolved')) {
      el.classList.remove('resolved');
    }
  });
  _hasResolvedCommentDom = anyResolved;
}

export function setResolvedComments(ids: string[]): void {
  resolvedCommentIds = new Set((ids || []).map((id) => String(id).trim()).filter(Boolean));
  syncResolvedCommentDOM();
}

export const CommentMark = Mark.create({
  name: 'comment',
  excludes: '',
  inclusive: false,

  addAttributes() {
    return {
      commentId: {
        default: '',
        parseHTML: (el) => el.getAttribute('data-comment-id') || '',
        renderHTML: (attrs) => ({ 'data-comment-id': attrs.commentId || '' }),
      },
    };
  },

  parseHTML() {
    return [{ tag: 'span.comment-anchor[data-comment-id]' }, { tag: 'span[data-comment-id]' }];
  },

  renderHTML({ HTMLAttributes }) {
    const cid = String(HTMLAttributes['data-comment-id'] || '');
    const cls = cid && resolvedCommentIds.has(cid) ? 'comment-anchor resolved' : 'comment-anchor';
    return ['span', mergeAttributes(HTMLAttributes, { class: cls }), 0];
  },

  addCommands() {
    return {
      setComment:
        (commentId: string) =>
        ({ commands }) => {
          return commands.setMark(this.name, { commentId });
        },
      unsetComment:
        (commentId: string) =>
        ({ state, tr, dispatch }) => {
          const markType = state.schema.marks[this.name];
          if (!markType) return false;
          let changed = false;
          state.doc.descendants((node, pos) => {
            if (!node.isText) return;
            for (const m of node.marks) {
              if (m.type === markType && (!commentId || m.attrs.commentId === commentId)) {
                tr.removeMark(pos, pos + node.nodeSize, m);
                changed = true;
              }
            }
          });
          if (changed && dispatch) dispatch(tr);
          return changed;
        },
    };
  },
});

// ---------------------------------------------------------------------------
// 8. Caption, CrossRef & CaptionNumberingExtension
// ---------------------------------------------------------------------------

type CaptionLabel = 'Figure' | 'Table' | 'Equation';

function normalizeCaptionLabel(raw: unknown): CaptionLabel {
  const s = String(raw || '').trim().toLowerCase();
  if (s === 'table') return 'Table';
  if (s === 'equation') return 'Equation';
  return 'Figure';
}

let _captionSeq = 1;
function nextCaptionId(): string {
  const id = `cap-${Date.now().toString(36)}-${_captionSeq}`;
  _captionSeq += 1;
  return id;
}

export const Caption = Node.create({
  name: 'caption',
  group: 'block',
  content: 'inline*',

  addAttributes() {
    return {
      label: {
        default: 'Figure',
        parseHTML: (el) => normalizeCaptionLabel(el.getAttribute('data-caption-label')),
        renderHTML: () => ({}),
      },
      captionId: {
        default: '',
        parseHTML: (el) => el.getAttribute('data-caption-id') || '',
        renderHTML: () => ({}),
      },
      number: {
        default: 1,
        parseHTML: (el) => {
          const n = parseInt(el.getAttribute('data-caption-number') || '1', 10);
          return Number.isFinite(n) && n > 0 ? n : 1;
        },
        renderHTML: () => ({}),
      },
    };
  },

  parseHTML() {
    return [{ tag: 'p.doc-caption' }, { tag: 'p[data-caption-id]' }];
  },

  renderHTML({ node, HTMLAttributes }) {
    const label = normalizeCaptionLabel(node.attrs.label);
    const num = Number(node.attrs.number) || 1;
    const cid = String(node.attrs.captionId || '');
    return [
      'p',
      mergeAttributes(HTMLAttributes, {
        class: 'doc-caption',
        'data-caption-id': cid,
        'data-caption-label': label,
        'data-caption-number': String(num),
        'data-caption-prefix': `${label} ${num}: `,
      }),
      0,
    ];
  },

  addKeyboardShortcuts() {
    return {
      Enter: () => {
        if (!this.editor.isActive(this.name)) return false;
        return this.editor.chain().splitBlock().setNode('paragraph').run();
      },
    };
  },

  addCommands() {
    return {
      insertCaption:
        (label: CaptionLabel = 'Figure', text = '') =>
        ({ commands }) => {
          const normLabel = normalizeCaptionLabel(label);
          const cid = nextCaptionId();
          const cleanText = String(text || '');
          return commands.insertContent({
            type: this.name,
            attrs: {
              label: normLabel,
              captionId: cid,
              number: 1,
            },
            content: cleanText ? [{ type: 'text', text: cleanText }] : [],
          });
        },
    };
  },
});

export const CrossRef = Node.create({
  name: 'crossRef',
  inline: true,
  group: 'inline',
  atom: true,
  selectable: true,

  addAttributes() {
    return {
      targetId: {
        default: '',
        parseHTML: (el) => el.getAttribute('data-ref-target') || '',
        renderHTML: (attrs) => ({ 'data-ref-target': String(attrs.targetId || '') }),
      },
      label: {
        default: 'Figure',
        parseHTML: (el) => normalizeCaptionLabel(el.getAttribute('data-ref-label')),
        renderHTML: (attrs) => ({ 'data-ref-label': normalizeCaptionLabel(attrs.label) }),
      },
      display: {
        default: '[Ref]',
        parseHTML: (el) => el.textContent || '[Ref]',
        renderHTML: () => ({}),
      },
    };
  },

  parseHTML() {
    return [{ tag: 'span.doc-cross-ref' }, { tag: 'span[data-ref-target]' }];
  },

  renderHTML({ node, HTMLAttributes }) {
    return [
      'span',
      mergeAttributes(HTMLAttributes, {
        class: 'doc-cross-ref',
        'data-ref-target': String(node.attrs.targetId || ''),
        contenteditable: 'false',
      }),
      String(node.attrs.display || '[Ref]'),
    ];
  },

  addCommands() {
    return {
      insertCrossRef:
        (targetId: string, label = 'Figure', display = '') =>
        ({ state, commands }) => {
          const tid = String(targetId || '').trim();
          if (!tid) return false;
          let resolvedLabel = normalizeCaptionLabel(label);
          let resolvedDisplay = String(display || '').trim();
          if (!resolvedDisplay) {
            state.doc.descendants((node) => {
              if (node.type.name === 'caption' && String(node.attrs.captionId || '') === tid) {
                resolvedLabel = normalizeCaptionLabel(node.attrs.label);
                resolvedDisplay = `${resolvedLabel} ${Number(node.attrs.number) || 1}`;
                return false;
              }
              return true;
            });
          }
          return commands.insertContent({
            type: this.name,
            attrs: {
              targetId: tid,
              label: resolvedLabel,
              display: resolvedDisplay || '[Broken Ref]',
            },
          });
        },
    };
  },

  addNodeView() {
    return ({ node }) => {
      let currentNode = node;
      const dom = document.createElement('span');
      dom.className = 'doc-cross-ref';
      dom.contentEditable = 'false';

      const sync = (n: PMNode) => {
        const tid = String(n.attrs.targetId || '');
        const lbl = normalizeCaptionLabel(n.attrs.label);
        const disp = String(n.attrs.display || '[Ref]');
        dom.setAttribute('data-ref-target', tid);
        dom.setAttribute('data-ref-label', lbl);
        dom.textContent = disp;
        dom.title = `Jump to ${disp}`;
      };

      sync(currentNode);

      dom.addEventListener('click', (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        const tid = String(currentNode.attrs.targetId || '');
        if (!tid) return;
        const targetEl = document.querySelector<HTMLElement>(
          `.doc-caption[data-caption-id="${CSS.escape(tid)}"]`
        );
        if (targetEl) {
          targetEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
          targetEl.classList.add('caption-flash');
          window.setTimeout(() => targetEl.classList.remove('caption-flash'), 1200);
        }
      });

      return {
        dom,
        update(updatedNode) {
          if (updatedNode.type !== currentNode.type) return false;
          currentNode = updatedNode;
          sync(currentNode);
          return true;
        },
        selectNode() {
          dom.classList.add('ProseMirror-selectednode');
        },
        deselectNode() {
          dom.classList.remove('ProseMirror-selectednode');
        },
        ignoreMutation() {
          return true;
        },
      };
    };
  },
});

const captionNumberingPluginKey = new PluginKey<{ active: boolean }>('captionNumbering');
const CAPTION_NODE_NAMES = new Set(['caption', 'crossRef']);

let _captionNumberingLocked = false;
export function setCaptionNumberingLocked(locked: boolean): void {
  _captionNumberingLocked = Boolean(locked);
}

export const CaptionNumberingExtension = Extension.create({
  name: 'captionNumbering',

  addProseMirrorPlugins() {
    return [
      new Plugin<{ active: boolean }>({
        key: captionNumberingPluginKey,
        state: {
          init(_config, instance) {
            return { active: docHasNodeTypes(instance.doc, CAPTION_NODE_NAMES) };
          },
          apply(tr, prev, _oldState, newState) {
            if (!tr.docChanged) return prev;
            if (!transactionsTouchNodeTypes([tr], CAPTION_NODE_NAMES)) {
              return prev;
            }
            return { active: docHasNodeTypes(newState.doc, CAPTION_NODE_NAMES) };
          },
        },
        appendTransaction(transactions, _oldState, newState) {
          if (_captionNumberingLocked) return null;
          if (!captionNumberingPluginKey.getState(newState)?.active) return null;
          if (!transactions.some((tr) => tr.docChanged)) return null;
          if (!transactionsTouchNodeTypes(transactions, CAPTION_NODE_NAMES)) return null;

          const counts: Record<string, number> = {};
          const captionMap = new Map<string, { label: CaptionLabel; number: number }>();
          const updates: Array<{ pos: number; attrs: Record<string, unknown> }> = [];

          newState.doc.descendants((node, pos) => {
            if (node.type.name === 'caption') {
              const label = normalizeCaptionLabel(node.attrs.label);
              const nextNum = (counts[label] || 0) + 1;
              counts[label] = nextNum;
              let cid = String(node.attrs.captionId || '').trim() || `cap-${pos}`;
              if (captionMap.has(cid)) {
                cid = nextCaptionId();
              }
              captionMap.set(cid, { label, number: nextNum });

              if (
                node.attrs.number !== nextNum ||
                node.attrs.label !== label ||
                node.attrs.captionId !== cid
              ) {
                updates.push({
                  pos,
                  attrs: {
                    ...node.attrs,
                    label,
                    captionId: cid,
                    number: nextNum,
                  },
                });
              }
            }
          });

          newState.doc.descendants((node, pos) => {
            if (node.type.name === 'crossRef') {
              const tid = String(node.attrs.targetId || '');
              const target = tid ? captionMap.get(tid) : undefined;
              const expectedDisplay = target ? `${target.label} ${target.number}` : '[Broken Ref]';
              const expectedLabel = target ? target.label : normalizeCaptionLabel(node.attrs.label);

              if (node.attrs.display !== expectedDisplay || node.attrs.label !== expectedLabel) {
                updates.push({
                  pos,
                  attrs: {
                    ...node.attrs,
                    label: expectedLabel,
                    display: expectedDisplay,
                  },
                });
              }
            }
          });

          if (updates.length === 0) return null;

          const tr = newState.tr;
          for (const u of updates) {
            tr.setNodeMarkup(u.pos, undefined, u.attrs);
          }
          tr.setMeta('addToHistory', false);
          return tr;
        },
      }),
    ];
  },
});

// ---------------------------------------------------------------------------
// 9. ShapeBlock (Lightweight SVG Lines, Arrows, & Geometric Boxes)
// ---------------------------------------------------------------------------

const SHAPE_DEFAULT_SIZES: Record<ShapeKind, { width: number; height: number }> = {
  hline: { width: 480, height: 18 },
  vline: { width: 20, height: 140 },
  arrow: { width: 240, height: 24 },
  rect: { width: 260, height: 90 },
  roundRect: { width: 260, height: 90 },
  ellipse: { width: 140, height: 100 },
};

const VALID_SHAPE_TYPES = new Set<ShapeKind>(['hline', 'vline', 'arrow', 'rect', 'roundRect', 'ellipse']);
const VALID_STROKE_STYLES = new Set<ShapeStrokeStyle>(['solid', 'dashed', 'dotted', 'double']);

export function normalizeShapeAttrs(raw: Record<string, unknown> | undefined): ShapeAttrs {
  const src = raw || {};
  const rawType = String(src.shapeType || 'hline') as ShapeKind;
  const shapeType: ShapeKind = VALID_SHAPE_TYPES.has(rawType) ? rawType : 'hline';
  const defSize = SHAPE_DEFAULT_SIZES[shapeType];

  const rawW = Number(src.width);
  const rawH = Number(src.height);
  const width = Number.isFinite(rawW) && rawW > 0 ? Math.max(16, Math.min(1200, Math.round(rawW))) : defSize.width;
  const height = Number.isFinite(rawH) && rawH > 0 ? Math.max(12, Math.min(900, Math.round(rawH))) : defSize.height;

  const rawSw = Number(src.strokeWidth);
  const strokeWidth = Number.isFinite(rawSw) ? Math.max(1, Math.min(12, Math.round(rawSw))) : 2;

  const rawStyle = String(src.strokeStyle || 'solid') as ShapeStrokeStyle;
  const strokeStyle: ShapeStrokeStyle = VALID_STROKE_STYLES.has(rawStyle) ? rawStyle : 'solid';

  const strokeColor = typeof src.strokeColor === 'string' && src.strokeColor.trim() ? src.strokeColor.trim() : 'currentColor';
  const fillColor = typeof src.fillColor === 'string' && src.fillColor.trim() ? src.fillColor.trim() : 'none';

  const rawAlign = String(src.align || 'center');
  const align: 'left' | 'center' | 'right' =
    rawAlign === 'left' || rawAlign === 'right' ? rawAlign : 'center';

  const rawWrap = String(src.wrap || 'block');
  const wrap: 'block' | 'left' | 'right' =
    rawWrap === 'left' || rawWrap === 'right' ? rawWrap : 'block';

  const rawRot = Number(src.rotation);
  const rotation = Number.isFinite(rawRot) ? ((Math.round(rawRot) % 360) + 360) % 360 : 0;

  const label = typeof src.label === 'string' ? src.label : '';

  return {
    shapeType,
    width,
    height,
    strokeColor,
    strokeWidth,
    strokeStyle,
    fillColor,
    align,
    wrap,
    rotation,
    label,
  };
}

function rotatedBoxDims(w: number, h: number, rotDeg: number): { rotW: number; rotH: number } {
  const rot = ((Math.round(rotDeg) % 360) + 360) % 360;
  if (rot === 0) return { rotW: w, rotH: h };
  const rad = (rot * Math.PI) / 180;
  return {
    rotW: Math.max(16, Math.ceil(Math.abs(w * Math.cos(rad)) + Math.abs(h * Math.sin(rad)))),
    rotH: Math.max(12, Math.ceil(Math.abs(w * Math.sin(rad)) + Math.abs(h * Math.cos(rad)))),
  };
}

type ShapeResizeHandleKind = 'nw' | 'ne' | 'sw' | 'se' | 'n' | 's' | 'w' | 'e';

const SHAPE_RESIZE_HANDLES: ReadonlyArray<{ kind: ShapeResizeHandleKind; title: string }> = [
  { kind: 'nw', title: 'Drag corner to resize (Shift for 1:1 ratio)' },
  { kind: 'ne', title: 'Drag corner to resize (Shift for 1:1 ratio)' },
  { kind: 'sw', title: 'Drag corner to resize (Shift for 1:1 ratio)' },
  { kind: 'se', title: 'Drag corner to resize (Shift for 1:1 ratio)' },
  { kind: 'n', title: 'Drag top edge to resize' },
  { kind: 's', title: 'Drag bottom edge to resize' },
  { kind: 'w', title: 'Drag left edge to resize' },
  { kind: 'e', title: 'Drag right edge to resize' },
];

const SVG_NS = 'http://www.w3.org/2000/svg';

function renderShapeSvg(svgEl: SVGSVGElement, a: ShapeAttrs): void {
  const w = a.width;
  const h = a.height;
  const sw = a.strokeWidth;
  const stroke = a.strokeColor || 'currentColor';
  const fill = a.fillColor && a.fillColor !== 'none' ? a.fillColor : 'none';
  const rot = ((Math.round(a.rotation || 0) % 360) + 360) % 360;
  const { rotW, rotH } = rotatedBoxDims(w, h, rot);

  svgEl.setAttribute('viewBox', `0 0 ${rotW} ${rotH}`);
  svgEl.setAttribute('width', String(rotW));
  svgEl.setAttribute('height', String(rotH));
  svgEl.setAttribute('overflow', 'visible');
  while (svgEl.firstChild) svgEl.removeChild(svgEl.firstChild);

  const layer = document.createElementNS(SVG_NS, 'g');
  if (rot !== 0) {
    layer.setAttribute(
      'transform',
      `translate(${rotW / 2}, ${rotH / 2}) rotate(${rot}) translate(${-w / 2}, ${-h / 2})`
    );
  }
  svgEl.appendChild(layer);

  let dash = '';
  if (a.strokeStyle === 'dashed') {
    dash = `${Math.max(4, sw * 4)} ${Math.max(3, sw * 2.4)}`;
  } else if (a.strokeStyle === 'dotted') {
    dash = `${Math.max(1.5, sw)} ${Math.max(3, sw * 2.2)}`;
  }

  const mk = (tag: string, attrs: Record<string, string | number>) => {
    const el = document.createElementNS(SVG_NS, tag);
    for (const [k, v] of Object.entries(attrs)) {
      el.setAttribute(k, String(v));
    }
    return el;
  };

  const lineCommon = (extra: Record<string, string | number> = {}) => {
    const out: Record<string, string | number> = {
      stroke,
      'stroke-width': sw,
      'stroke-linecap': a.strokeStyle === 'dotted' ? 'round' : 'butt',
      ...extra,
    };
    if (dash) out['stroke-dasharray'] = dash;
    return out;
  };

  if (a.shapeType === 'hline') {
    const midY = h / 2;
    if (a.strokeStyle === 'double') {
      const sep = Math.max(2, sw + 1.5);
      layer.appendChild(mk('line', { x1: 0, y1: midY - sep / 2, x2: w, y2: midY - sep / 2, stroke, 'stroke-width': Math.max(1, sw * 0.75) }));
      layer.appendChild(mk('line', { x1: 0, y1: midY + sep / 2, x2: w, y2: midY + sep / 2, stroke, 'stroke-width': Math.max(1, sw * 0.75) }));
    } else {
      layer.appendChild(mk('line', lineCommon({ x1: 0, y1: midY, x2: w, y2: midY })));
    }
    return;
  }

  if (a.shapeType === 'vline') {
    const midX = w / 2;
    if (a.strokeStyle === 'double') {
      const sep = Math.max(2, sw + 1.5);
      layer.appendChild(mk('line', { x1: midX - sep / 2, y1: 0, x2: midX - sep / 2, y2: h, stroke, 'stroke-width': Math.max(1, sw * 0.75) }));
      layer.appendChild(mk('line', { x1: midX + sep / 2, y1: 0, x2: midX + sep / 2, y2: h, stroke, 'stroke-width': Math.max(1, sw * 0.75) }));
    } else {
      layer.appendChild(mk('line', lineCommon({ x1: midX, y1: 0, x2: midX, y2: h })));
    }
    return;
  }

  if (a.shapeType === 'arrow') {
    const midY = h / 2;
    const headLen = Math.min(w * 0.4, Math.max(9, sw * 4.5));
    const headHalfH = Math.min(h * 0.45, Math.max(5, sw * 2.5));
    const xEnd = Math.max(4, w - headLen);
    layer.appendChild(mk('line', lineCommon({ x1: 0, y1: midY, x2: xEnd, y2: midY })));
    layer.appendChild(
      mk('polygon', {
        points: `${w},${midY} ${xEnd},${midY - headHalfH} ${xEnd},${midY + headHalfH}`,
        fill: stroke,
      })
    );
    return;
  }

  const pad = Math.max(1, sw / 2 + 1);
  const innerW = Math.max(4, w - pad * 2);
  const innerH = Math.max(4, h - pad * 2);

  if (a.shapeType === 'rect' || a.shapeType === 'roundRect') {
    const rx = a.shapeType === 'roundRect' ? Math.round(Math.min(14, Math.min(innerW, innerH) * 0.22)) : 0;
    const rectAttrs: Record<string, string | number> = {
      x: pad,
      y: pad,
      width: innerW,
      height: innerH,
      fill,
      stroke,
      'stroke-width': a.strokeStyle === 'double' ? Math.max(1, sw * 0.75) : sw,
    };
    if (rx > 0) {
      rectAttrs.rx = rx;
      rectAttrs.ry = rx;
    }
    if (dash) rectAttrs['stroke-dasharray'] = dash;
    layer.appendChild(mk('rect', rectAttrs));
    if (a.strokeStyle === 'double' && innerW > 12 && innerH > 12) {
      const gap = Math.max(3, sw + 2);
      const innerRect: Record<string, string | number> = {
        x: pad + gap,
        y: pad + gap,
        width: innerW - gap * 2,
        height: innerH - gap * 2,
        fill: 'none',
        stroke,
        'stroke-width': Math.max(1, sw * 0.75),
      };
      if (rx > 0) {
        const innerRx = Math.max(0, rx - gap / 2);
        innerRect.rx = innerRx;
        innerRect.ry = innerRx;
      }
      layer.appendChild(mk('rect', innerRect));
    }
    return;
  }

  // ellipse
  const ellAttrs: Record<string, string | number> = {
    cx: w / 2,
    cy: h / 2,
    rx: innerW / 2,
    ry: innerH / 2,
    fill,
    stroke,
    'stroke-width': a.strokeStyle === 'double' ? Math.max(1, sw * 0.75) : sw,
  };
  if (dash) ellAttrs['stroke-dasharray'] = dash;
  layer.appendChild(mk('ellipse', ellAttrs));
  if (a.strokeStyle === 'double' && innerW > 14 && innerH > 14) {
    const gap = Math.max(3, sw + 2);
    layer.appendChild(
      mk('ellipse', {
        cx: w / 2,
        cy: h / 2,
        rx: Math.max(2, innerW / 2 - gap),
        ry: Math.max(2, innerH / 2 - gap),
        fill: 'none',
        stroke,
        'stroke-width': Math.max(1, sw * 0.75),
      })
    );
  }
}

export const ShapeBlock = Node.create({
  name: 'shapeBlock',
  group: 'block',
  atom: true,
  draggable: true,
  selectable: true,

  addAttributes() {
    return {
      shapeType: { default: 'hline' },
      width: { default: 480 },
      height: { default: 18 },
      strokeColor: { default: 'currentColor' },
      strokeWidth: { default: 2 },
      strokeStyle: { default: 'solid' },
      fillColor: { default: 'none' },
      align: { default: 'center' },
      wrap: { default: 'block' },
      rotation: { default: 0 },
      label: { default: '' },
    };
  },

  parseHTML() {
    return [
      {
        tag: 'figure[data-shape-type]',
        getAttrs: (el) => {
          const h = el as HTMLElement;
          return {
            shapeType: h.getAttribute('data-shape-type') || 'hline',
            width: Number(h.getAttribute('data-width')) || 480,
            height: Number(h.getAttribute('data-height')) || 18,
            strokeColor: h.getAttribute('data-stroke-color') || 'currentColor',
            strokeWidth: Number(h.getAttribute('data-stroke-width')) || 2,
            strokeStyle: h.getAttribute('data-stroke-style') || 'solid',
            fillColor: h.getAttribute('data-fill-color') || 'none',
            align: h.getAttribute('data-align') || 'center',
            wrap: h.getAttribute('data-wrap') || 'block',
            rotation: Number(h.getAttribute('data-rotation')) || 0,
            label: h.getAttribute('data-label') || '',
          };
        },
      },
    ];
  },

  renderHTML({ HTMLAttributes }) {
    const a = normalizeShapeAttrs(HTMLAttributes);
    return [
      'figure',
      mergeAttributes({
        class: 'shape-block-wrapper',
        'data-shape-type': a.shapeType,
        'data-width': String(a.width),
        'data-height': String(a.height),
        'data-stroke-color': a.strokeColor,
        'data-stroke-width': String(a.strokeWidth),
        'data-stroke-style': a.strokeStyle,
        'data-fill-color': a.fillColor,
        'data-align': a.align,
        'data-wrap': a.wrap,
        'data-rotation': String(a.rotation),
        'data-label': a.label,
      }),
    ];
  },

  addCommands() {
    return {
      insertShape:
        (rawAttrs?: Partial<ShapeAttrs>) =>
        ({ state, commands }) => {
          const attrs = normalizeShapeAttrs(rawAttrs as Record<string, unknown>);
          const sel = state.selection;
          if (sel instanceof NodeSelection) {
            return commands.insertContentAt(sel.to, { type: this.name, attrs });
          }
          return commands.insertContent({ type: this.name, attrs });
        },
    };
  },

  addNodeView() {
    return ({ node, editor, getPos }) => {
      let currentNode = node;

      const wrapper = document.createElement('figure');
      wrapper.className = 'shape-block-wrapper';
      wrapper.draggable = true;

      const box = document.createElement('div');
      box.className = 'shape-block-box';

      const svgEl = document.createElementNS(SVG_NS, 'svg');
      svgEl.classList.add('shape-block-svg');

      const innerLabelEl = document.createElement('div');
      innerLabelEl.className = 'shape-inner-label';

      const dragGrip = document.createElement('span');
      dragGrip.className = 'image-drag-grip';
      dragGrip.textContent = '⋮⋮ Move';
      dragGrip.title = 'Drag shape or line to move';

      const sizeBadge = document.createElement('span');
      sizeBadge.className = 'image-size-badge';
      sizeBadge.hidden = true;

      box.appendChild(svgEl);
      box.appendChild(innerLabelEl);
      box.appendChild(dragGrip);
      box.appendChild(sizeBadge);

      const handleEls: HTMLDivElement[] = [];
      for (const spec of SHAPE_RESIZE_HANDLES) {
        const handle = document.createElement('div');
        handle.className = 'resize-handle';
        handle.setAttribute('data-handle', spec.kind);
        handle.title = spec.title;
        handle.draggable = false;
        box.appendChild(handle);
        handleEls.push(handle);
      }

      const captionLabelEl = document.createElement('figcaption');
      captionLabelEl.className = 'shape-caption-label';
      captionLabelEl.title = 'Double-click to edit label';

      wrapper.appendChild(box);
      wrapper.appendChild(captionLabelEl);

      const syncAttrs = (n: typeof node) => {
        const a = normalizeShapeAttrs(n.attrs as Record<string, unknown>);
        const { rotW, rotH } = rotatedBoxDims(a.width, a.height, a.rotation);
        wrapper.setAttribute('data-shape-type', a.shapeType);
        wrapper.setAttribute('data-align', a.align);
        wrapper.setAttribute('data-wrap', a.wrap);
        wrapper.setAttribute('data-rotation', String(a.rotation));
        box.style.width = `${rotW}px`;
        box.style.height = `${rotH}px`;
        renderShapeSvg(svgEl, a);

        const isClosed = a.shapeType === 'rect' || a.shapeType === 'roundRect' || a.shapeType === 'ellipse';
        if (a.label && isClosed) {
          innerLabelEl.textContent = a.label;
          innerLabelEl.style.display = 'flex';
          captionLabelEl.textContent = '';
          captionLabelEl.style.display = 'none';
        } else if (a.label) {
          innerLabelEl.textContent = '';
          innerLabelEl.style.display = 'none';
          captionLabelEl.textContent = a.label;
          captionLabelEl.style.display = '';
        } else {
          innerLabelEl.textContent = '';
          innerLabelEl.style.display = 'none';
          captionLabelEl.textContent = '';
          captionLabelEl.style.display = 'none';
        }
      };

      syncAttrs(currentNode);

      wrapper.addEventListener('mousedown', (ev: MouseEvent) => {
        const target = ev.target as HTMLElement | null;
        if (target?.closest?.('.resize-handle')) return;
        if (typeof getPos !== 'function') return;
        const pos = getPos();
        if (typeof pos !== 'number') return;
        const { selection, doc } = editor.view.state;
        if (!(selection instanceof NodeSelection && selection.from === pos)) {
          editor.view.dispatch(
            editor.view.state.tr.setSelection(NodeSelection.create(doc, pos))
          );
        }
      });

      wrapper.addEventListener('dragstart', (ev: DragEvent) => {
        const target = ev.target as HTMLElement | null;
        if (target?.closest?.('.resize-handle')) {
          ev.preventDefault();
          return;
        }
        if (typeof getPos === 'function') {
          const pos = getPos();
          if (typeof pos === 'number') {
            const { selection, doc } = editor.view.state;
            if (!(selection instanceof NodeSelection && selection.from === pos)) {
              editor.view.dispatch(
                editor.view.state.tr.setSelection(NodeSelection.create(doc, pos))
              );
            }
          }
        }
      });

      const triggerLabelEdit = (ev: MouseEvent) => {
        ev.preventDefault();
        ev.stopPropagation();
        window.dispatchEvent(new CustomEvent('editor:shape-edit-label'));
      };
      box.addEventListener('dblclick', triggerLabelEdit);
      captionLabelEl.addEventListener('dblclick', triggerLabelEdit);

      let dragging = false;
      let activeHandleKind: ShapeResizeHandleKind = 'se';
      let activeHandleEl: HTMLElement | null = null;
      let activePointerId: number | null = null;
      let startX = 0;
      let startY = 0;
      let startW = 0;
      let startH = 0;
      let scaleFactor = 1;
      let maxContentW = 900;
      let latestW = 0;
      let latestH = 0;

      const clamp = (val: number, minV: number, maxV: number) =>
        Math.max(minV, Math.min(maxV, val));

      const cleanupPointerListeners = () => {
        window.removeEventListener('pointermove', onPointerMove);
        window.removeEventListener('pointerup', onPointerEnd);
        window.removeEventListener('pointercancel', onPointerEnd);
      };

      const onPointerMove = (ev: PointerEvent) => {
        if (!dragging) return;
        const a = normalizeShapeAttrs(currentNode.attrs as Record<string, unknown>);
        const dx = (ev.clientX - startX) / (scaleFactor || 1);
        const dy = (ev.clientY - startY) / (scaleFactor || 1);
        const signX = activeHandleKind.includes('w') ? -1 : 1;
        const signY = activeHandleKind.includes('n') ? -1 : 1;
        const isHorizOnly = activeHandleKind === 'w' || activeHandleKind === 'e';
        const isVertOnly = activeHandleKind === 'n' || activeHandleKind === 's';

        if (a.shapeType === 'hline' || a.shapeType === 'arrow') {
          latestW = clamp(Math.round(startW + signX * dx), 24, maxContentW);
          latestH = startH;
        } else if (a.shapeType === 'vline') {
          latestW = startW;
          latestH = clamp(Math.round(startH + signY * dy), 24, 900);
        } else if (isHorizOnly) {
          latestW = clamp(Math.round(startW + signX * dx), 24, maxContentW);
          latestH = startH;
        } else if (isVertOnly) {
          latestW = startW;
          latestH = clamp(Math.round(startH + signY * dy), 20, 900);
        } else if (ev.shiftKey) {
          const delta = Math.abs(dx) >= Math.abs(dy) ? signX * dx : signY * dy;
          const side = clamp(Math.round(startW + delta), 24, maxContentW);
          latestW = side;
          latestH = side;
        } else {
          latestW = clamp(Math.round(startW + signX * dx), 24, maxContentW);
          latestH = clamp(Math.round(startH + signY * dy), 20, 900);
        }

        const { rotW, rotH } = rotatedBoxDims(latestW, latestH, a.rotation);
        box.style.width = `${rotW}px`;
        box.style.height = `${rotH}px`;
        renderShapeSvg(svgEl, { ...a, width: latestW, height: latestH });
        sizeBadge.textContent = `${latestW} × ${latestH} px`;
      };

      const onPointerEnd = () => {
        if (!dragging) return;
        dragging = false;
        wrapper.classList.remove('resizing');
        sizeBadge.hidden = true;
        if (activeHandleEl && activePointerId !== null) {
          try {
            activeHandleEl.releasePointerCapture(activePointerId);
          } catch {
            // Ignore if already released.
          }
        }
        activeHandleEl = null;
        activePointerId = null;
        cleanupPointerListeners();

        if (typeof getPos === 'function') {
          const pos = getPos();
          if (typeof pos === 'number') {
            let tr = editor.view.state.tr.setNodeMarkup(pos, undefined, {
              ...currentNode.attrs,
              width: latestW,
              height: latestH,
            });
            try {
              tr = tr.setSelection(NodeSelection.create(tr.doc, pos));
            } catch {
              // Keep selection as-is.
            }
            editor.view.dispatch(tr);
          }
        }
      };

      for (const hEl of handleEls) {
        hEl.addEventListener('pointerdown', (ev: PointerEvent) => {
          ev.preventDefault();
          ev.stopPropagation();

          const rect = box.getBoundingClientRect();
          const layoutW = box.offsetWidth || rect.width || 200;
          scaleFactor = layoutW > 0 && rect.width > 0 ? rect.width / layoutW : 1;

          const editorStyle = window.getComputedStyle(editor.view.dom);
          const padL = parseFloat(editorStyle.paddingLeft || '0') || 0;
          const padR = parseFloat(editorStyle.paddingRight || '0') || 0;
          const domInnerW = Math.round(editor.view.dom.clientWidth - padL - padR);
          maxContentW = Math.max(200, domInnerW > 120 ? domInnerW : 900);

          const a = normalizeShapeAttrs(currentNode.attrs as Record<string, unknown>);
          startW = a.width;
          startH = a.height;
          latestW = startW;
          latestH = startH;

          activeHandleKind = (hEl.getAttribute('data-handle') as ShapeResizeHandleKind) || 'se';
          activeHandleEl = hEl;
          activePointerId = ev.pointerId;
          try {
            hEl.setPointerCapture(ev.pointerId);
          } catch {
            // Optional in synthetic pointer events.
          }

          startX = ev.clientX;
          startY = ev.clientY;
          dragging = true;
          wrapper.classList.add('resizing');
          sizeBadge.textContent = `${latestW} × ${latestH} px`;
          sizeBadge.hidden = false;

          window.addEventListener('pointermove', onPointerMove);
          window.addEventListener('pointerup', onPointerEnd);
          window.addEventListener('pointercancel', onPointerEnd);
        });
      }

      return {
        dom: wrapper,
        update(updatedNode) {
          if (updatedNode.type !== currentNode.type) return false;
          currentNode = updatedNode;
          syncAttrs(currentNode);
          return true;
        },
        selectNode() {
          wrapper.classList.add('ProseMirror-selectednode');
        },
        deselectNode() {
          wrapper.classList.remove('ProseMirror-selectednode');
        },
        ignoreMutation() {
          return true;
        },
        stopEvent(ev: Event) {
          const target = ev.target as HTMLElement | null;
          if (target?.closest?.('.resize-handle')) return true;
          return false;
        },
        destroy() {
          cleanupPointerListeners();
        },
      };
    };
  },
});

// ---------------------------------------------------------------------------
// 10. Non-Deleted Text Helper, Footnotes/Endnotes & Table of Contents
// ---------------------------------------------------------------------------

export function getNonDeletedText(node: PMNode): string {
  let out = '';
  node.descendants((child) => {
    if (child.isText && child.text) {
      if (!child.marks.some((m) => m.type.name === 'deletion')) {
        out += child.text;
      }
      return true;
    }
    return true;
  });
  return out;
}

export function toLowerRoman(num: number): string {
  let n = Math.max(1, Math.floor(Number(num) || 1));
  const table: ReadonlyArray<[number, string]> = [
    [1000, 'm'],
    [900, 'cm'],
    [500, 'd'],
    [400, 'cd'],
    [100, 'c'],
    [90, 'xc'],
    [50, 'l'],
    [40, 'xl'],
    [10, 'x'],
    [9, 'ix'],
    [5, 'v'],
    [4, 'iv'],
    [1, 'i'],
  ];
  let out = '';
  for (const [val, sym] of table) {
    while (n >= val) {
      out += sym;
      n -= val;
    }
  }
  return out || 'i';
}

let _footnoteSeq = 1;
function nextFootnoteId(kind: FootnoteKind): string {
  const prefix = kind === 'endnote' ? 'en' : 'fn';
  const id = `${prefix}-${Date.now().toString(36)}-${_footnoteSeq}`;
  _footnoteSeq += 1;
  return id;
}

function normalizeFootnoteKind(raw: unknown): FootnoteKind {
  return String(raw || '').trim().toLowerCase() === 'endnote' ? 'endnote' : 'footnote';
}

let _lastFootnotesPanelSig = '';

export function syncFootnotesPanel(view: EditorView, editFootnoteId?: string): void {
  if (typeof document === 'undefined' || !view || (view as unknown as { isDestroyed?: boolean }).isDestroyed) {
    return;
  }
  const pageSheet = document.getElementById('page-sheet');
  if (!pageSheet) return;

  const pluginState = footnoteNumberingPluginKey.getState(view.state);
  let panel = document.getElementById('footnotes-panel') as HTMLElement | null;
  if (pluginState && !pluginState.active) {
    _lastFootnotesPanelSig = 'empty';
    if (panel) {
      if (!panel.hidden || panel.childElementCount > 0) {
        panel.hidden = true;
        panel.innerHTML = '';
      }
    }
    return;
  }

  if (!panel) {
    panel = document.createElement('section');
    panel.id = 'footnotes-panel';
    panel.className = 'footnotes-panel';
    panel.setAttribute('aria-label', 'Footnotes and Endnotes');
    const footerStrip = document.getElementById('page-footer-strip');
    if (footerStrip && footerStrip.parentElement === pageSheet) {
      pageSheet.insertBefore(panel, footerStrip);
    } else {
      pageSheet.appendChild(panel);
    }
  }

  interface CollectedNote {
    id: string;
    number: number;
    text: string;
    kind: FootnoteKind;
    pos: number;
    nodeSize: number;
  }

  const footnotes: CollectedNote[] = [];
  const endnotes: CollectedNote[] = [];

  view.state.doc.descendants((node, pos) => {
    if (node.type.name === 'footnote') {
      const kind = normalizeFootnoteKind(node.attrs.kind);
      const item: CollectedNote = {
        id: String(node.attrs.id || ''),
        number: Math.max(1, Number(node.attrs.number) || 1),
        text: String(node.attrs.text || ''),
        kind,
        pos,
        nodeSize: node.nodeSize,
      };
      if (kind === 'endnote') endnotes.push(item);
      else footnotes.push(item);
    }
  });

  if (footnotes.length === 0 && endnotes.length === 0) {
    _lastFootnotesPanelSig = 'empty';
    if (!panel.hidden || panel.childElementCount > 0) {
      panel.hidden = true;
      panel.innerHTML = '';
    }
    return;
  }

function findFootnoteById(doc: PMNode, id: string): { pos: number; node: PMNode } | null {
  if (!id) return null;
  let found: { pos: number; node: PMNode } | null = null;
  doc.descendants((node, pos) => {
    if (found) return false;
    if (node.type.name === 'footnote' && String(node.attrs.id || '') === id) {
      found = { pos, node };
      return false;
    }
    return true;
  });
  return found;
}

  const sig =
    `${editFootnoteId || ''}|` +
    footnotes.map((n) => `${n.id}:f:${n.number}:${n.text}`).join(';') +
    '|' +
    endnotes.map((n) => `${n.id}:e:${n.number}:${n.text}`).join(';');
  if (sig === _lastFootnotesPanelSig && !panel.hidden && panel.childElementCount > 0) {
    return;
  }
  _lastFootnotesPanelSig = sig;

  panel.hidden = false;
  panel.innerHTML = '';

  const renderGroup = (title: string, items: CollectedNote[], kind: FootnoteKind) => {
    if (items.length === 0) return;
    const grp = document.createElement('div');
    grp.className = 'footnotes-group';
    grp.setAttribute('data-note-kind', kind);

    const hdr = document.createElement('div');
    hdr.className = 'footnotes-group-title';
    hdr.textContent = title;
    grp.appendChild(hdr);

    for (const item of items) {
      const row = document.createElement('div');
      row.className = 'footnote-entry';
      row.setAttribute('data-footnote-id', item.id);
      row.setAttribute('data-footnote-kind', item.kind);

      const displayLabel = item.kind === 'endnote' ? toLowerRoman(item.number) : String(item.number);

      const markerBtn = document.createElement('button');
      markerBtn.type = 'button';
      markerBtn.className = 'footnote-marker-btn';
      markerBtn.textContent = `${displayLabel}.`;
      markerBtn.title = 'Jump to reference in document';
      markerBtn.addEventListener('click', (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        if ((view as unknown as { isDestroyed?: boolean }).isDestroyed) return;
        const live = findFootnoteById(view.state.doc, item.id);
        if (live) {
          const tr = view.state.tr.setSelection(NodeSelection.create(view.state.doc, live.pos)).scrollIntoView();
          view.dispatch(tr);
          view.focus();
        }
        const refEl = document.querySelector<HTMLElement>(
          `.footnote-ref[data-footnote-id="${CSS.escape(item.id)}"]`
        );
        if (refEl) {
          refEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
          refEl.classList.add('footnote-flash');
          window.setTimeout(() => refEl.classList.remove('footnote-flash'), 1200);
        }
      });
      row.appendChild(markerBtn);

      if (editFootnoteId && editFootnoteId === item.id) {
        const input = document.createElement('input');
        input.type = 'text';
        input.className = 'footnote-inline-input';
        input.value = item.text;
        input.placeholder = item.kind === 'endnote' ? 'Enter endnote text...' : 'Enter footnote text...';

        let committed = false;
        const commit = () => {
          if (committed) return;
          committed = true;
          const nextText = input.value.trim();
          const live = findFootnoteById(view.state.doc, item.id);
          if (live) {
            if (nextText !== String(live.node.attrs.text || '')) {
              const tr = view.state.tr.setNodeMarkup(live.pos, undefined, {
                ...live.node.attrs,
                text: nextText,
              });
              view.dispatch(tr);
            }
          }
          syncFootnotesPanel(view);
          view.focus();
        };

        input.addEventListener('keydown', (ev) => {
          if (ev.key === 'Enter') {
            ev.preventDefault();
            commit();
          } else if (ev.key === 'Escape') {
            ev.preventDefault();
            committed = true;
            syncFootnotesPanel(view);
            view.focus();
          }
        });
        input.addEventListener('blur', () => {
          commit();
        });

        row.appendChild(input);
        window.requestAnimationFrame(() => {
          input.focus();
          input.select();
        });
      } else {
        const textSpan = document.createElement('span');
        textSpan.className = 'footnote-text';
        if (item.text) {
          textSpan.textContent = item.text;
        } else {
          textSpan.textContent = '(Click to edit note text)';
          textSpan.classList.add('empty');
        }
        textSpan.title = 'Click to edit note text';
        textSpan.addEventListener('click', (ev) => {
          ev.preventDefault();
          ev.stopPropagation();
          syncFootnotesPanel(view, item.id);
        });
        textSpan.addEventListener('dblclick', (ev) => {
          ev.preventDefault();
          ev.stopPropagation();
          syncFootnotesPanel(view, item.id);
        });
        row.appendChild(textSpan);
      }

      const delBtn = document.createElement('button');
      delBtn.type = 'button';
      delBtn.className = 'footnote-delete-btn';
      delBtn.textContent = '×';
      delBtn.title = 'Delete note';
      delBtn.addEventListener('click', (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        if ((view as unknown as { isDestroyed?: boolean }).isDestroyed) return;
        const live = findFootnoteById(view.state.doc, item.id);
        if (live) {
          const tr = view.state.tr.delete(live.pos, live.pos + live.node.nodeSize);
          view.dispatch(tr);
          view.focus();
        }
      });
      row.appendChild(delBtn);

      grp.appendChild(row);
    }

    panel.appendChild(grp);
  };

  renderGroup('Footnotes', footnotes, 'footnote');
  renderGroup('Endnotes', endnotes, 'endnote');
}

export const Footnote = Node.create({
  name: 'footnote',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: true,

  addAttributes() {
    return {
      id: {
        default: '',
        parseHTML: (el) => el.getAttribute('data-footnote-id') || '',
        renderHTML: () => ({}),
      },
      number: {
        default: 1,
        parseHTML: (el) => {
          const n = parseInt(el.getAttribute('data-footnote-number') || '1', 10);
          return Number.isFinite(n) && n > 0 ? n : 1;
        },
        renderHTML: () => ({}),
      },
      text: {
        default: '',
        parseHTML: (el) => el.getAttribute('data-footnote-text') || el.getAttribute('title') || '',
        renderHTML: () => ({}),
      },
      kind: {
        default: 'footnote',
        parseHTML: (el) => normalizeFootnoteKind(el.getAttribute('data-footnote-kind')),
        renderHTML: () => ({}),
      },
    };
  },

  parseHTML() {
    return [
      { tag: 'sup.footnote-ref[data-footnote-id]' },
      { tag: 'sup[data-footnote-id]' },
    ];
  },

  renderHTML({ node, HTMLAttributes }) {
    const kind = normalizeFootnoteKind(node.attrs.kind);
    const num = Math.max(1, Number(node.attrs.number) || 1);
    const id = String(node.attrs.id || '');
    const text = String(node.attrs.text || '');
    const label = kind === 'endnote' ? toLowerRoman(num) : String(num);
    return [
      'sup',
      mergeAttributes(HTMLAttributes, {
        class: 'footnote-ref',
        'data-footnote-id': id,
        'data-footnote-kind': kind,
        'data-footnote-number': String(num),
        'data-footnote-text': text,
        title: text || (kind === 'endnote' ? `Endnote ${label}` : `Footnote ${label}`),
      }),
      label,
    ];
  },

  addCommands() {
    return {
      insertFootnote:
        (attrs?: { text?: string; kind?: FootnoteKind; id?: string }) =>
        ({ commands, editor }) => {
          const kind = normalizeFootnoteKind(attrs?.kind);
          const id = String(attrs?.id || '').trim() || nextFootnoteId(kind);
          const hasExplicitText = attrs !== undefined && typeof attrs.text === 'string';
          const text = hasExplicitText ? String(attrs.text) : kind === 'endnote' ? 'Endnote text' : 'Footnote text';
          const ok = commands.insertContent({
            type: this.name,
            attrs: {
              id,
              number: 1,
              text,
              kind,
            },
          });
          if (ok && !hasExplicitText) {
            window.requestAnimationFrame(() => {
              syncFootnotesPanel(editor.view, id);
            });
          }
          return ok;
        },
      insertEndnote:
        (attrs?: { text?: string; id?: string }) =>
        ({ commands }) => {
          return commands.insertFootnote({
            ...attrs,
            kind: 'endnote',
          });
        },
      deleteFootnote:
        (id?: string) =>
        ({ state, tr, dispatch }) => {
          const targetId = String(id || '').trim();
          if (targetId) {
            let deleted = false;
            state.doc.descendants((node, pos) => {
              if (!deleted && node.type.name === this.name && String(node.attrs.id || '') === targetId) {
                tr.delete(pos, pos + node.nodeSize);
                deleted = true;
                return false;
              }
              return !deleted;
            });
            if (deleted && dispatch) dispatch(tr);
            return deleted;
          }
          const sel = state.selection;
          if (sel instanceof NodeSelection && sel.node.type.name === this.name) {
            tr.delete(sel.from, sel.to);
            if (dispatch) dispatch(tr);
            return true;
          }
          const { $from } = sel;
          if ($from.nodeBefore && $from.nodeBefore.type.name === this.name) {
            tr.delete($from.pos - $from.nodeBefore.nodeSize, $from.pos);
            if (dispatch) dispatch(tr);
            return true;
          }
          if ($from.nodeAfter && $from.nodeAfter.type.name === this.name) {
            tr.delete($from.pos, $from.pos + $from.nodeAfter.nodeSize);
            if (dispatch) dispatch(tr);
            return true;
          }
          return false;
        },
    };
  },

  addNodeView() {
    return ({ node, editor }) => {
      let currentNode = node;
      const dom = document.createElement('sup');
      dom.className = 'footnote-ref';
      dom.contentEditable = 'false';

      const sync = (n: PMNode) => {
        const kind = normalizeFootnoteKind(n.attrs.kind);
        const num = Math.max(1, Number(n.attrs.number) || 1);
        const id = String(n.attrs.id || '');
        const text = String(n.attrs.text || '');
        const label = kind === 'endnote' ? toLowerRoman(num) : String(num);
        dom.setAttribute('data-footnote-id', id);
        dom.setAttribute('data-footnote-kind', kind);
        dom.setAttribute('data-footnote-number', String(num));
        dom.textContent = label;
        dom.title = text || (kind === 'endnote' ? `Endnote ${label}` : `Footnote ${label}`);
      };

      sync(currentNode);

      dom.addEventListener('click', (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        const id = String(currentNode.attrs.id || '');
        if (!id) return;
        const entryEl = document.querySelector<HTMLElement>(
          `#footnotes-panel .footnote-entry[data-footnote-id="${CSS.escape(id)}"]`
        );
        if (entryEl) {
          entryEl.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
          entryEl.classList.add('footnote-flash');
          window.setTimeout(() => entryEl.classList.remove('footnote-flash'), 1200);
        }
      });

      dom.addEventListener('dblclick', (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        const id = String(currentNode.attrs.id || '');
        if (id) {
          syncFootnotesPanel(editor.view, id);
        }
      });

      return {
        dom,
        update(updatedNode) {
          if (updatedNode.type !== currentNode.type) return false;
          currentNode = updatedNode;
          sync(currentNode);
          return true;
        },
        selectNode() {
          dom.classList.add('ProseMirror-selectednode');
        },
        deselectNode() {
          dom.classList.remove('ProseMirror-selectednode');
        },
        ignoreMutation() {
          return true;
        },
      };
    };
  },
});

const footnoteNumberingPluginKey = new PluginKey<{ active: boolean; version: number }>('footnoteNumbering');
const FOOTNOTE_NODE_NAMES = new Set(['footnote']);

export const FootnoteNumberingExtension = Extension.create({
  name: 'footnoteNumbering',

  addProseMirrorPlugins() {
    return [
      new Plugin<{ active: boolean; version: number }>({
        key: footnoteNumberingPluginKey,
        state: {
          init(_config, instance) {
            return { active: docHasNodeTypes(instance.doc, FOOTNOTE_NODE_NAMES), version: 0 };
          },
          apply(tr, prev, _oldState, newState) {
            if (!tr.docChanged) return prev;
            if (!transactionsTouchNodeTypes([tr], FOOTNOTE_NODE_NAMES)) {
              return prev;
            }
            return {
              active: docHasNodeTypes(newState.doc, FOOTNOTE_NODE_NAMES),
              version: prev.version + 1,
            };
          },
        },
        appendTransaction(transactions, _oldState, newState) {
          if (_captionNumberingLocked) return null;
          if (!footnoteNumberingPluginKey.getState(newState)?.active) return null;
          if (!transactions.some((tr) => tr.docChanged)) return null;
          if (!transactionsTouchNodeTypes(transactions, FOOTNOTE_NODE_NAMES)) return null;

          let fnCount = 0;
          let enCount = 0;
          const seenIds = new Set<string>();
          const updates: Array<{ pos: number; attrs: Record<string, unknown> }> = [];

          newState.doc.descendants((node, pos) => {
            if (node.type.name === 'footnote') {
              const kind = normalizeFootnoteKind(node.attrs.kind);
              const nextNum = kind === 'endnote' ? ++enCount : ++fnCount;
              let fid = String(node.attrs.id || '').trim();
              if (!fid || seenIds.has(fid)) {
                fid = nextFootnoteId(kind);
              }
              seenIds.add(fid);

              if (
                node.attrs.number !== nextNum ||
                node.attrs.kind !== kind ||
                node.attrs.id !== fid
              ) {
                updates.push({
                  pos,
                  attrs: {
                    ...node.attrs,
                    id: fid,
                    number: nextNum,
                    kind,
                  },
                });
              }
            }
          });

          if (updates.length === 0) return null;

          const tr = newState.tr;
          for (const u of updates) {
            tr.setNodeMarkup(u.pos, undefined, u.attrs);
          }
          tr.setMeta('addToHistory', false);
          return tr;
        },
        view(editorView) {
          syncFootnotesPanel(editorView);
          return {
            update(view, prevState) {
              const prevVer = footnoteNumberingPluginKey.getState(prevState)?.version ?? -1;
              const nextVer = footnoteNumberingPluginKey.getState(view.state)?.version ?? -1;
              if (prevVer !== nextVer) {
                syncFootnotesPanel(view);
              }
            },
          };
        },
      }),
    ];
  },
});

// ---------------------------------------------------------------------------
// 11. TocBlock & TocSyncExtension (Table of Contents)
// ---------------------------------------------------------------------------

export function collectTocEntries(doc: PMNode, maxLevel = 3): TocEntry[] {
  const cap = Math.max(1, Math.min(6, Math.round(Number(maxLevel) || 3)));
  const entries: TocEntry[] = [];
  doc.descendants((node, pos) => {
    if (node.type.name === 'heading') {
      const level = Math.max(1, Math.min(6, Number(node.attrs.level || 1)));
      if (level <= cap) {
        const rawText = node.textContent.trim();
        const cleanText = getNonDeletedText(node).trim();
        if (rawText && !cleanText) {
          return true;
        }
        entries.push({
          level,
          text: cleanText || `(Heading ${level})`,
          pos,
        });
      }
    }
    return true;
  });
  return entries;
}

function tocEntriesEqual(a: unknown, b: TocEntry[]): boolean {
  if (!Array.isArray(a) || a.length !== b.length) return false;
  for (let i = 0; i < b.length; i += 1) {
    const left = a[i] as Record<string, unknown> | undefined;
    const right = b[i];
    if (
      !left ||
      Number(left.level) !== right.level ||
      String(left.text || '') !== right.text
    ) {
      return false;
    }
  }
  return true;
}

export const TocBlock = Node.create({
  name: 'tocBlock',
  group: 'block',
  atom: true,
  draggable: true,
  selectable: true,

  addAttributes() {
    return {
      title: {
        default: 'Table of Contents',
        parseHTML: (el) => el.getAttribute('data-toc-title') || 'Table of Contents',
        renderHTML: () => ({}),
      },
      maxLevel: {
        default: 3,
        parseHTML: (el) => {
          const n = parseInt(el.getAttribute('data-toc-max-level') || '3', 10);
          return Number.isFinite(n) && n >= 1 && n <= 6 ? n : 3;
        },
        renderHTML: () => ({}),
      },
      entries: {
        default: [],
        parseHTML: (el) => {
          const raw = el.getAttribute('data-toc-entries');
          if (!raw) return [];
          try {
            const parsed = JSON.parse(raw);
            return Array.isArray(parsed) ? parsed : [];
          } catch {
            return [];
          }
        },
        renderHTML: () => ({}),
      },
    };
  },

  parseHTML() {
    return [{ tag: 'div.doc-toc-block[data-toc-block]' }, { tag: 'div[data-toc-block]' }];
  },

  renderHTML({ node, HTMLAttributes }) {
    const title = String(node.attrs.title || 'Table of Contents');
    const maxLevel = Math.max(1, Math.min(6, Number(node.attrs.maxLevel) || 3));
    const entries = Array.isArray(node.attrs.entries) ? node.attrs.entries : [];
    return [
      'div',
      mergeAttributes(HTMLAttributes, {
        class: 'doc-toc-block',
        'data-toc-block': 'true',
        'data-toc-title': title,
        'data-toc-max-level': String(maxLevel),
        'data-toc-entries': JSON.stringify(entries),
        contenteditable: 'false',
      }),
    ];
  },

  addCommands() {
    return {
      insertToc:
        (attrs?: { title?: string; maxLevel?: number }) =>
        ({ state, commands }) => {
          const title = String(attrs?.title || 'Table of Contents').trim() || 'Table of Contents';
          const maxLevel = Math.max(1, Math.min(6, Number(attrs?.maxLevel) || 3));
          const entries = collectTocEntries(state.doc, maxLevel);
          return commands.insertContent({
            type: this.name,
            attrs: {
              title,
              maxLevel,
              entries,
            },
          });
        },
      updateToc:
        () =>
        ({ state, tr, dispatch }) => {
          let found = false;
          let changed = false;
          state.doc.descendants((node, pos) => {
            if (node.type.name === this.name) {
              found = true;
              const maxLevel = Math.max(1, Math.min(6, Number(node.attrs.maxLevel) || 3));
              const entries = collectTocEntries(state.doc, maxLevel);
              if (!tocEntriesEqual(node.attrs.entries, entries)) {
                tr.setNodeMarkup(pos, undefined, {
                  ...node.attrs,
                  maxLevel,
                  entries,
                });
                changed = true;
              }
            }
          });
          if (changed && dispatch) {
            dispatch(tr);
          }
          return found;
        },
    };
  },

  addNodeView() {
    return ({ node, editor }) => {
      let currentNode = node;

      const dom = document.createElement('div');
      dom.className = 'doc-toc-block';
      dom.contentEditable = 'false';
      dom.setAttribute('data-toc-block', 'true');

      const header = document.createElement('div');
      header.className = 'toc-header';

      const titleEl = document.createElement('span');
      titleEl.className = 'toc-title';

      const refreshBtn = document.createElement('button');
      refreshBtn.type = 'button';
      refreshBtn.className = 'toc-refresh-btn';
      refreshBtn.textContent = 'Refresh';
      refreshBtn.title = 'Refresh Table of Contents';
      refreshBtn.addEventListener('click', (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        editor.commands.updateToc();
      });

      header.appendChild(titleEl);
      header.appendChild(refreshBtn);

      const listEl = document.createElement('div');
      listEl.className = 'toc-entries';

      dom.appendChild(header);
      dom.appendChild(listEl);

      const sync = (n: PMNode) => {
        const title = String(n.attrs.title || 'Table of Contents');
        const maxLevel = Math.max(1, Math.min(6, Number(n.attrs.maxLevel) || 3));
        const entries: TocEntry[] = Array.isArray(n.attrs.entries) ? n.attrs.entries : [];

        dom.setAttribute('data-toc-title', title);
        dom.setAttribute('data-toc-max-level', String(maxLevel));
        titleEl.textContent = title;

        listEl.innerHTML = '';
        if (entries.length === 0) {
          const empty = document.createElement('div');
          empty.className = 'toc-empty';
          empty.textContent = `No headings (H1–H${maxLevel}) found in document.`;
          listEl.appendChild(empty);
          return;
        }

        for (let entryIdx = 0; entryIdx < entries.length; entryIdx += 1) {
          const entry = entries[entryIdx];
          const lvl = Math.max(1, Math.min(6, Number(entry.level) || 1));
          const row = document.createElement('button');
          row.type = 'button';
          row.className = 'toc-entry-row';
          row.setAttribute('data-toc-level', String(lvl));
          row.style.paddingLeft = `${(lvl - 1) * 16 + 8}px`;

          const lvlBadge = document.createElement('span');
          lvlBadge.className = 'toc-entry-level';
          lvlBadge.textContent = `H${lvl}`;

          const textSpan = document.createElement('span');
          textSpan.className = 'toc-entry-text';
          const entryLabel = String(entry.text || `(Heading ${lvl})`);
          textSpan.textContent = entryLabel;

          row.appendChild(lvlBadge);
          row.appendChild(textSpan);
          row.addEventListener('click', (ev) => {
            ev.preventDefault();
            ev.stopPropagation();
            const { doc } = editor.view.state;
            const liveEntries = collectTocEntries(doc, maxLevel);
            let matched = liveEntries[entryIdx];
            if (!matched || matched.level !== lvl || matched.text !== entryLabel) {
              matched =
                liveEntries.find((e) => e.level === lvl && e.text === entryLabel) ||
                liveEntries[entryIdx];
            }
            const livePos = matched ? matched.pos : Number(entry.pos);
            const targetPos = Math.max(0, Math.min(doc.content.size, livePos + 1));
            try {
              const $pos = doc.resolve(targetPos);
              const tr = editor.view.state.tr.setSelection(TextSelection.near($pos)).scrollIntoView();
              editor.view.dispatch(tr);
              editor.view.focus();
            } catch {
              // Ignore invalid pos
            }
            const domTarget = editor.view.nodeDOM(livePos) as HTMLElement | null;
            domTarget?.scrollIntoView({ behavior: 'smooth', block: 'start' });
          });

          listEl.appendChild(row);
        }
      };

      sync(currentNode);

      return {
        dom,
        update(updatedNode) {
          if (updatedNode.type !== currentNode.type) return false;
          const sameTitle = String(updatedNode.attrs.title || '') === String(currentNode.attrs.title || '');
          const sameMax = Number(updatedNode.attrs.maxLevel || 3) === Number(currentNode.attrs.maxLevel || 3);
          const sameEntries = tocEntriesEqual(
            currentNode.attrs.entries,
            Array.isArray(updatedNode.attrs.entries) ? (updatedNode.attrs.entries as TocEntry[]) : []
          );
          currentNode = updatedNode;
          if (!sameTitle || !sameMax || !sameEntries) {
            sync(currentNode);
          }
          return true;
        },
        selectNode() {
          dom.classList.add('ProseMirror-selectednode');
        },
        deselectNode() {
          dom.classList.remove('ProseMirror-selectednode');
        },
        ignoreMutation() {
          return true;
        },
        stopEvent(ev: Event) {
          const target = ev.target as HTMLElement | null;
          if (target?.closest?.('.toc-refresh-btn, .toc-entry-row')) return true;
          return false;
        },
      };
    };
  },
});

const tocSyncPluginKey = new PluginKey<{ active: boolean }>('tocSync');
const TOC_NODE_NAMES = new Set(['tocBlock']);
const TOC_WATCH_NAMES = new Set(['tocBlock', 'heading']);

export const TocSyncExtension = Extension.create({
  name: 'tocSync',

  addProseMirrorPlugins() {
    return [
      new Plugin<{ active: boolean }>({
        key: tocSyncPluginKey,
        state: {
          init(_config, instance) {
            return { active: docHasNodeTypes(instance.doc, TOC_NODE_NAMES) };
          },
          apply(tr, prev, _oldState, newState) {
            if (!tr.docChanged) return prev;
            if (!transactionsTouchNodeTypes([tr], TOC_NODE_NAMES)) {
              return prev;
            }
            return { active: docHasNodeTypes(newState.doc, TOC_NODE_NAMES) };
          },
        },
        appendTransaction(transactions, _oldState, newState) {
          if (_captionNumberingLocked) return null;
          if (!tocSyncPluginKey.getState(newState)?.active) return null;
          if (!transactions.some((tr) => tr.docChanged)) return null;
          if (!transactionsTouchNodeTypes(transactions, TOC_WATCH_NAMES)) return null;

          const updates: Array<{ pos: number; attrs: Record<string, unknown> }> = [];
          newState.doc.descendants((node, pos) => {
            if (node.type.name === 'tocBlock') {
              const maxLevel = Math.max(1, Math.min(6, Number(node.attrs.maxLevel) || 3));
              const entries = collectTocEntries(newState.doc, maxLevel);
              if (!tocEntriesEqual(node.attrs.entries, entries)) {
                updates.push({
                  pos,
                  attrs: {
                    ...node.attrs,
                    maxLevel,
                    entries,
                  },
                });
              }
            }
            return true;
          });

          if (updates.length === 0) return null;

          const tr = newState.tr;
          for (const u of updates) {
            tr.setNodeMarkup(u.pos, undefined, u.attrs);
          }
          tr.setMeta('addToHistory', false);
          return tr;
        },
      }),
    ];
  },
});
