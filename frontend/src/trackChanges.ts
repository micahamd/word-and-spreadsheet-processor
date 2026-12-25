import { Editor, Extension, Mark, mergeAttributes } from '@tiptap/core';
import { Mark as PMMark, Node as PMNode } from '@tiptap/pm/model';
import { NodeSelection, Plugin, PluginKey, TextSelection, type Transaction } from '@tiptap/pm/state';

// ---------------------------------------------------------------------------
// Types
// ---------------------------------------------------------------------------

export interface TrackChangeSummary {
  changeId: string;
  kind: 'insertion' | 'deletion';
  author: string;
  date: string;
  text: string;
  from: number;
  to: number;
}

export interface SuggestionHunk {
  op: 'equal' | 'delete' | 'insert';
  text: string;
  changeId?: string;
  author?: string;
  date?: string;
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

let _tcSeq = 1;

function nextChangeId(prefix = 'tc'): string {
  const id = `${prefix}-${Date.now().toString(36)}-${_tcSeq}`;
  _tcSeq += 1;
  return id;
}

function nowIsoUtc(): string {
  return new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');
}

// ---------------------------------------------------------------------------
// InsertionMark & DeletionMark
// ---------------------------------------------------------------------------

export const InsertionMark = Mark.create({
  name: 'insertion',
  excludes: 'deletion',
  inclusive: false,

  addAttributes() {
    return {
      changeId: {
        default: '',
        parseHTML: (el) => el.getAttribute('data-change-id') || '',
        renderHTML: (attrs) => ({ 'data-change-id': attrs.changeId || '' }),
      },
      author: {
        default: '',
        parseHTML: (el) => el.getAttribute('data-author') || '',
        renderHTML: (attrs) => (attrs.author ? { 'data-author': attrs.author } : {}),
      },
      date: {
        default: '',
        parseHTML: (el) => el.getAttribute('data-date') || '',
        renderHTML: (attrs) => (attrs.date ? { 'data-date': attrs.date } : {}),
      },
    };
  },

  parseHTML() {
    return [{ tag: 'ins.tc-ins' }, { tag: 'ins[data-change-id]' }];
  },

  renderHTML({ HTMLAttributes }) {
    return ['ins', mergeAttributes(HTMLAttributes, { class: 'tc-ins' }), 0];
  },
});

export const DeletionMark = Mark.create({
  name: 'deletion',
  excludes: 'insertion',
  inclusive: false,

  addAttributes() {
    return {
      changeId: {
        default: '',
        parseHTML: (el) => el.getAttribute('data-change-id') || '',
        renderHTML: (attrs) => ({ 'data-change-id': attrs.changeId || '' }),
      },
      author: {
        default: '',
        parseHTML: (el) => el.getAttribute('data-author') || '',
        renderHTML: (attrs) => (attrs.author ? { 'data-author': attrs.author } : {}),
      },
      date: {
        default: '',
        parseHTML: (el) => el.getAttribute('data-date') || '',
        renderHTML: (attrs) => (attrs.date ? { 'data-date': attrs.date } : {}),
      },
    };
  },

  parseHTML() {
    return [{ tag: 'del.tc-del' }, { tag: 'del[data-change-id]' }];
  },

  renderHTML({ HTMLAttributes }) {
    return ['del', mergeAttributes(HTMLAttributes, { class: 'tc-del' }), 0];
  },
});

// ---------------------------------------------------------------------------
// TrackChangesExtension
// ---------------------------------------------------------------------------

const trackChangesPluginKey = new PluginKey('trackChanges');

export interface TrackChangesStorage {
  enabled: boolean;
  author: string;
}

export const TrackChangesExtension = Extension.create<Record<string, never>, TrackChangesStorage>({
  name: 'trackChanges',

  addStorage(): TrackChangesStorage {
    return {
      enabled: false,
      author: 'User',
    };
  },

  addProseMirrorPlugins() {
    const storage = this.storage;

    /**
     * Mark non-insertion text inside [from, to] as deleted, and physically delete
     * any ranges that are already tracked insertions. Returns mapped `insertAt` pos.
     */
    const markRangeDeletedOrRemoveInsertions = (
      doc: PMNode,
      tr: Transaction,
      from: number,
      to: number,
      delMark: PMMark,
      insTypeName: string,
      delTypeName: string
    ): number => {
      if (from >= to) return from;
      const ops: Array<{ from: number; to: number; kind: 'delete-node' | 'mark-del' }> = [];
      doc.nodesBetween(from, to, (node, pos, parent) => {
        if (!node.isText) return;
        const s = Math.max(from, pos);
        const e = Math.min(to, pos + node.nodeSize);
        if (s >= e) return;
        const hasIns = node.marks.some((m) => m.type.name === insTypeName);
        if (hasIns || (parent && !parent.type.allowsMarkType(delMark.type))) {
          ops.push({ from: s, to: e, kind: 'delete-node' });
        } else {
          const hasDel = node.marks.some((m) => m.type.name === delTypeName);
          if (!hasDel) {
            ops.push({ from: s, to: e, kind: 'mark-del' });
          }
        }
      });

      // Apply in reverse document order so earlier positions stay exact
      for (let i = ops.length - 1; i >= 0; i -= 1) {
        const op = ops[i];
        if (op.kind === 'delete-node') {
          tr.delete(op.from, op.to);
        } else {
          tr.addMark(op.from, op.to, delMark);
        }
      }
      return tr.mapping.map(to);
    };

    const resolveAdjacentTrackMark = (
      doc: PMNode,
      pos: number,
      markName: 'insertion' | 'deletion',
      author: string,
      preferSide: 'before' | 'after' = 'before'
    ): { changeId: string; date: string } | null => {
      if (pos < 1 || pos > doc.content.size) return null;
      const $pos = doc.resolve(pos);
      const sides =
        preferSide === 'after'
          ? [$pos.nodeAfter, $pos.nodeBefore]
          : [$pos.nodeBefore, $pos.nodeAfter];
      for (const candidate of sides) {
        if (candidate && candidate.isText) {
          const mark = candidate.marks.find((m) => m.type.name === markName);
          if (mark && (mark.attrs.author || '') === author && mark.attrs.changeId) {
            return {
              changeId: String(mark.attrs.changeId),
              date: String(mark.attrs.date || ''),
            };
          }
        }
      }
      return null;
    };

    return [
      new Plugin({
        key: trackChangesPluginKey,
        props: {
          handleTextInput(view, from, to, text) {
            if (!storage.enabled) return false;
            const { state } = view;
            const insType = state.schema.marks.insertion;
            const delType = state.schema.marks.deletion;
            if (!insType || !delType) return false;

            const author = storage.author || 'User';
            const date = nowIsoUtc();
            const tr = state.tr;

            let insertPos = from;
            if (from < to) {
              const delMark = delType.create({
                changeId: nextChangeId('del'),
                author,
                date,
              });
              insertPos = markRangeDeletedOrRemoveInsertions(
                state.doc,
                tr,
                from,
                to,
                delMark,
                'insertion',
                'deletion'
              );
            }

            const reusedIns =
              from === to ? resolveAdjacentTrackMark(state.doc, from, 'insertion', author, 'before') : null;
            const insMark = insType.create({
              changeId: reusedIns ? reusedIns.changeId : nextChangeId('ins'),
              author,
              date: reusedIns ? reusedIns.date : date,
            });

            const targetParent = tr.doc.resolve(insertPos).parent;
            // Inherit storedMarks or inline formatting marks at cursor
            const sourceMarks = state.storedMarks ?? state.doc.resolve(from).marks();
            const baseMarks = sourceMarks.filter(
              (m) => m.type !== insType && m.type !== delType && targetParent.type.allowsMarkType(m.type)
            );

            const finalMarks = targetParent.type.allowsMarkType(insType) ? [...baseMarks, insMark] : baseMarks;
            const textNode = state.schema.text(text, finalMarks);
            tr.insert(insertPos, textNode);
            tr.setSelection(TextSelection.near(tr.doc.resolve(Math.min(tr.doc.content.size, insertPos + text.length))));
            view.dispatch(tr);
            return true;
          },

          handleKeyDown(view, event) {
            if (!storage.enabled) return false;
            if (event.key !== 'Backspace' && event.key !== 'Delete') return false;
            if (event.metaKey || event.altKey) return false;

            const { state } = view;
            if (state.selection instanceof NodeSelection) return false;
            const insType = state.schema.marks.insertion;
            const delType = state.schema.marks.deletion;
            if (!insType || !delType) return false;

            const { from, to, empty } = state.selection;
            const author = storage.author || 'User';
            const date = nowIsoUtc();

            if (event.ctrlKey && empty) {
              const $from = state.selection.$from;
              if (!$from.parent.isTextblock || !$from.parent.type.allowsMarkType(delType)) return false;
              const blockStart = $from.start();
              const blockText = $from.parent.textBetween(0, $from.parent.content.size, '\n', '\0');
              const off = $from.parentOffset;
              let delFrom = from;
              let delTo = from;
              if (event.key === 'Backspace') {
                if (off <= 0) return false;
                let idx = off;
                while (idx > 0 && /\s/.test(blockText[idx - 1])) idx -= 1;
                if (idx > 0 && /\w/.test(blockText[idx - 1])) {
                  while (idx > 0 && /\w/.test(blockText[idx - 1])) idx -= 1;
                } else {
                  while (idx > 0 && !/\s/.test(blockText[idx - 1]) && !/\w/.test(blockText[idx - 1])) idx -= 1;
                }
                delFrom = blockStart + idx;
              } else {
                if (off >= blockText.length) return false;
                let idx = off;
                while (idx < blockText.length && /\s/.test(blockText[idx])) idx += 1;
                if (idx < blockText.length && /\w/.test(blockText[idx])) {
                  while (idx < blockText.length && /\w/.test(blockText[idx])) idx += 1;
                } else {
                  while (idx < blockText.length && !/\s/.test(blockText[idx]) && !/\w/.test(blockText[idx])) idx += 1;
                }
                delTo = blockStart + idx;
              }
              if (delFrom >= delTo) return false;
              const tr = state.tr;
              const delMark = delType.create({
                changeId: nextChangeId('del'),
                author,
                date,
              });
              const mappedEnd = markRangeDeletedOrRemoveInsertions(
                state.doc,
                tr,
                delFrom,
                delTo,
                delMark,
                'insertion',
                'deletion'
              );
              const targetPos = event.key === 'Backspace' ? Math.min(delFrom, tr.doc.content.size) : mappedEnd;
              tr.setSelection(
                TextSelection.near(tr.doc.resolve(Math.max(0, Math.min(targetPos, tr.doc.content.size))))
              );
              view.dispatch(tr);
              return true;
            }
            if (event.ctrlKey) return false;

            if (!empty) {
              let hasText = false;
              state.doc.nodesBetween(from, to, (n) => {
                if (n.isText) hasText = true;
              });
              if (!hasText) return false;

              const tr = state.tr;
              const delMark = delType.create({
                changeId: nextChangeId('del'),
                author,
                date,
              });
              const mappedEnd = markRangeDeletedOrRemoveInsertions(
                state.doc,
                tr,
                from,
                to,
                delMark,
                'insertion',
                'deletion'
              );
              const targetPos = event.key === 'Backspace' ? Math.min(from, tr.doc.content.size) : mappedEnd;
              tr.setSelection(
                TextSelection.near(tr.doc.resolve(Math.max(0, Math.min(targetPos, tr.doc.content.size))))
              );
              view.dispatch(tr);
              return true;
            }

            const $from = state.selection.$from;
            if (!$from.parent.type.allowsMarkType(delType)) return false;
            if (event.key === 'Backspace') {
              if ($from.parentOffset <= 0) return false;
              const beforeNode = $from.nodeBefore;
              if (!beforeNode || !beforeNode.isText) return false;

              let step = 1;
              const nodeText = beforeNode.text || '';
              if (nodeText.length >= 2) {
                const lastCode = nodeText.charCodeAt(nodeText.length - 1);
                const prevCode = nodeText.charCodeAt(nodeText.length - 2);
                if (lastCode >= 0xdc00 && lastCode <= 0xdfff && prevCode >= 0xd800 && prevCode <= 0xdbff) {
                  step = 2;
                }
              }
              const delFrom = Math.max($from.start(), from - step);
              const delTo = from;

              let isIns = false;
              let isAlreadyDel = false;
              state.doc.nodesBetween(delFrom, delTo, (node) => {
                if (!node.isText) return;
                if (node.marks.some((m) => m.type === insType)) isIns = true;
                if (node.marks.some((m) => m.type === delType)) isAlreadyDel = true;
              });

              const tr = state.tr;
              if (isIns) {
                tr.delete(delFrom, delTo);
                tr.setSelection(TextSelection.near(tr.doc.resolve(Math.max(0, Math.min(delFrom, tr.doc.content.size)))));
              } else if (isAlreadyDel) {
                tr.setSelection(TextSelection.near(tr.doc.resolve(Math.max(0, Math.min(delFrom, tr.doc.content.size)))));
              } else {
                // Reuse adjacent deletion mark (changeId + date) if stepping backward across contiguous text
                const reusedDel =
                  resolveAdjacentTrackMark(state.doc, delTo, 'deletion', author, 'after') ||
                  resolveAdjacentTrackMark(state.doc, delFrom, 'deletion', author, 'before');
                const delMark = delType.create({
                  changeId: reusedDel ? reusedDel.changeId : nextChangeId('del'),
                  author,
                  date: reusedDel ? reusedDel.date : date,
                });
                tr.addMark(delFrom, delTo, delMark);
                tr.setSelection(TextSelection.near(tr.doc.resolve(Math.max(0, Math.min(delFrom, tr.doc.content.size)))));
              }
              view.dispatch(tr);
              return true;
            }

            // Delete key
            if ($from.parentOffset >= $from.parent.content.size) return false;
            const afterNode = $from.nodeAfter;
            if (!afterNode || !afterNode.isText) return false;

            let step = 1;
            const nodeText = afterNode.text || '';
            if (nodeText.length >= 2) {
              const firstCode = nodeText.charCodeAt(0);
              const secondCode = nodeText.charCodeAt(1);
              if (firstCode >= 0xd800 && firstCode <= 0xdbff && secondCode >= 0xdc00 && secondCode <= 0xdfff) {
                step = 2;
              }
            }
            const delFrom = from;
            const delTo = Math.min($from.end(), from + step);

            let isIns = false;
            let isAlreadyDel = false;
            state.doc.nodesBetween(delFrom, delTo, (node) => {
              if (!node.isText) return;
              if (node.marks.some((m) => m.type === insType)) isIns = true;
              if (node.marks.some((m) => m.type === delType)) isAlreadyDel = true;
            });

            const tr = state.tr;
            if (isIns) {
              tr.delete(delFrom, delTo);
              tr.setSelection(TextSelection.near(tr.doc.resolve(Math.max(0, Math.min(delFrom, tr.doc.content.size)))));
            } else if (isAlreadyDel) {
              tr.setSelection(TextSelection.near(tr.doc.resolve(Math.max(0, Math.min(delTo, tr.doc.content.size)))));
            } else {
              const reusedDel =
                resolveAdjacentTrackMark(state.doc, delFrom, 'deletion', author, 'before') ||
                resolveAdjacentTrackMark(state.doc, delTo, 'deletion', author, 'after');
              const delMark = delType.create({
                changeId: reusedDel ? reusedDel.changeId : nextChangeId('del'),
                author,
                date: reusedDel ? reusedDel.date : date,
              });
              tr.addMark(delFrom, delTo, delMark);
              tr.setSelection(TextSelection.near(tr.doc.resolve(Math.max(0, Math.min(delTo, tr.doc.content.size)))));
            }
            view.dispatch(tr);
            return true;
          },

          handlePaste(view, event) {
            if (!storage.enabled) return false;
            const plain = event.clipboardData?.getData('text/plain');
            if (!plain) return false;
            event.preventDefault();

            const { state } = view;
            const insType = state.schema.marks.insertion;
            const delType = state.schema.marks.deletion;
            if (!insType || !delType) return false;

            const author = storage.author || 'User';
            const date = nowIsoUtc();
            const tr = state.tr;
            const { from, to } = state.selection;

            let insertPos = from;
            if (from < to) {
              const delMark = delType.create({
                changeId: nextChangeId('del'),
                author,
                date,
              });
              insertPos = markRangeDeletedOrRemoveInsertions(
                state.doc,
                tr,
                from,
                to,
                delMark,
                'insertion',
                'deletion'
              );
            }

            const insMark = insType.create({
              changeId: nextChangeId('ins'),
              author,
              date,
            });
            const targetParent = tr.doc.resolve(insertPos).parent;
            const sourceMarks = state.storedMarks ?? state.doc.resolve(from).marks();
            const baseMarks = sourceMarks.filter(
              (m) => m.type !== insType && m.type !== delType && targetParent.type.allowsMarkType(m.type)
            );
            const pasteMarks = targetParent.type.allowsMarkType(insType) ? [...baseMarks, insMark] : baseMarks;

            const normalizedPlain = plain.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
            const inlineNodes: PMNode[] = [];
            if (targetParent.type.name === 'codeBlock') {
              if (normalizedPlain) {
                inlineNodes.push(state.schema.text(normalizedPlain, pasteMarks));
              }
            } else {
              const lines = normalizedPlain.split('\n');
              const hardBreakType = state.schema.nodes.hardBreak;
              lines.forEach((line, idx) => {
                if (line) {
                  inlineNodes.push(state.schema.text(line, pasteMarks));
                }
                if (idx < lines.length - 1 && hardBreakType) {
                  inlineNodes.push(hardBreakType.create());
                }
              });
            }

            let insertedSize = 0;
            if (inlineNodes.length > 0) {
              tr.insert(insertPos, inlineNodes);
              insertedSize = inlineNodes.reduce((sum, n) => sum + n.nodeSize, 0);
            }
            tr.setSelection(
              TextSelection.near(tr.doc.resolve(Math.min(tr.doc.content.size, insertPos + insertedSize)))
            );
            view.dispatch(tr);
            return true;
          },

          handleDOMEvents: {
            cut(view, event) {
              if (!storage.enabled) return false;
              const { state } = view;
              const { from, to, empty } = state.selection;
              if (empty) return false;

              const insType = state.schema.marks.insertion;
              const delType = state.schema.marks.deletion;
              if (!insType || !delType) return false;

              event.preventDefault();
              const slice = state.selection.content();
              const { dom, text } = view.serializeForClipboard(slice);
              if (event.clipboardData) {
                event.clipboardData.clearData();
                event.clipboardData.setData('text/html', dom.innerHTML);
                event.clipboardData.setData('text/plain', text);
              }

              const author = storage.author || 'User';
              const date = nowIsoUtc();
              const tr = state.tr;
              const delMark = delType.create({
                changeId: nextChangeId('del'),
                author,
                date,
              });
              markRangeDeletedOrRemoveInsertions(
                state.doc,
                tr,
                from,
                to,
                delMark,
                'insertion',
                'deletion'
              );
              tr.setSelection(
                TextSelection.near(tr.doc.resolve(Math.max(0, Math.min(from, tr.doc.content.size))))
              );
              view.dispatch(tr);
              return true;
            },
          },
        },
      }),
    ];
  },
});

// ---------------------------------------------------------------------------
// Public Track Change Commands & Helpers
// ---------------------------------------------------------------------------

function applyChangeDecision(editor: Editor, targetChangeId: string | null, mode: 'accept' | 'reject'): boolean {
  const { state, view } = editor;
  const insType = state.schema.marks.insertion;
  const delType = state.schema.marks.deletion;
  if (!insType || !delType) return false;

  const actions: Array<{ from: number; to: number; action: 'delete' | 'unmark-ins' | 'unmark-del'; mark: PMMark }> = [];

  state.doc.descendants((node, pos) => {
    if (!node.isText) return;
    for (const mark of node.marks) {
      if (mark.type !== insType && mark.type !== delType) continue;
      const kind: 'insertion' | 'deletion' = mark.type === insType ? 'insertion' : 'deletion';
      const cid = String(mark.attrs.changeId || `${kind}-${pos}`);
      if (targetChangeId !== null && cid !== targetChangeId) continue;

      if (mark.type === insType) {
        actions.push({
          from: pos,
          to: pos + node.nodeSize,
          action: mode === 'accept' ? 'unmark-ins' : 'delete',
          mark,
        });
      } else {
        actions.push({
          from: pos,
          to: pos + node.nodeSize,
          action: mode === 'accept' ? 'delete' : 'unmark-del',
          mark,
        });
      }
    }
  });

  if (actions.length === 0) return false;

  const tr = state.tr;
  for (let i = actions.length - 1; i >= 0; i -= 1) {
    const item = actions[i];
    if (item.action === 'delete') {
      tr.delete(item.from, item.to);
    } else {
      tr.removeMark(item.from, item.to, item.mark);
    }
  }

  if (tr.docChanged) {
    view.dispatch(tr);
    return true;
  }
  return false;
}

export function acceptChange(editor: Editor, changeId: string): boolean {
  if (!changeId) return false;
  return applyChangeDecision(editor, changeId, 'accept');
}

export function rejectChange(editor: Editor, changeId: string): boolean {
  if (!changeId) return false;
  return applyChangeDecision(editor, changeId, 'reject');
}

export function acceptAllChanges(editor: Editor): boolean {
  return applyChangeDecision(editor, null, 'accept');
}

export function rejectAllChanges(editor: Editor): boolean {
  return applyChangeDecision(editor, null, 'reject');
}

export function listTrackChanges(editor: Editor): TrackChangeSummary[] {
  const { doc, schema } = editor.state;
  const insType = schema.marks.insertion;
  const delType = schema.marks.deletion;
  if (!insType || !delType) return [];

  const byKey = new Map<string, TrackChangeSummary>();
  const ordered: TrackChangeSummary[] = [];

  doc.descendants((node, pos) => {
    if (!node.isText) return;
    for (const mark of node.marks) {
      if (mark.type !== insType && mark.type !== delType) continue;
      const kind: 'insertion' | 'deletion' = mark.type === insType ? 'insertion' : 'deletion';
      const cid = String(mark.attrs.changeId || `${kind}-${pos}`);
      const mapKey = `${kind}:${cid}`;
      const existing = byKey.get(mapKey);
      if (existing) {
        existing.text += node.text || '';
        existing.to = pos + node.nodeSize;
      } else {
        const entry: TrackChangeSummary = {
          changeId: cid,
          kind,
          author: String(mark.attrs.author || 'Reviewer'),
          date: String(mark.attrs.date || ''),
          text: node.text || '',
          from: pos,
          to: pos + node.nodeSize,
        };
        byKey.set(mapKey, entry);
        ordered.push(entry);
      }
    }
  });

  return ordered;
}

export function applySuggestionHunks(
  editor: Editor,
  hunks: SuggestionHunk[],
  replaceSelection = true
): boolean {
  if (!Array.isArray(hunks) || hunks.length === 0) return false;
  const { state, view } = editor;
  const { schema, selection } = state;
  const insType = schema.marks.insertion;
  const delType = schema.marks.deletion;
  const paraType = schema.nodes.paragraph;
  const hardBreakType = schema.nodes.hardBreak;
  if (!insType || !delType || !paraType) return false;

  if (replaceSelection && selection.empty) return false;
  const isSelectionReplace = replaceSelection && !selection.empty;
  const from = isSelectionReplace ? selection.from : 0;
  const to = isSelectionReplace ? selection.to : state.doc.content.size;

  const makeMarkForHunk = (hunk: SuggestionHunk): PMMark[] => {
    if (hunk.op === 'delete') {
      return [
        delType.create({
          changeId: hunk.changeId || nextChangeId('ai-del'),
          author: hunk.author || 'AI Assistant',
          date: hunk.date || nowIsoUtc(),
        }),
      ];
    }
    if (hunk.op === 'insert') {
      return [
        insType.create({
          changeId: hunk.changeId || nextChangeId('ai-ins'),
          author: hunk.author || 'AI Assistant',
          date: hunk.date || nowIsoUtc(),
        }),
      ];
    }
    return [];
  };

  const tr = state.tr;

  if (isSelectionReplace) {
    // Map each selected text block separately. Leave unchanged nodes and marks in place.
    const ranges: Array<{ start: number; end: number }> = [];
    let unsupported = false;
    state.doc.nodesBetween(from, to, (node, pos) => {
      if (node.isTextblock) {
        ranges.push({ start: Math.max(from, pos + 1), end: Math.min(to, pos + node.nodeSize - 1) });
        if (!node.type.allowsMarkType(insType) || !node.type.allowsMarkType(delType)) unsupported = true;
      }
      if ((node.isLeaf && !node.isText && node.type !== hardBreakType) || node.marks.some(m => m.type === insType || m.type === delType)) {
        unsupported = true;
      }
    });
    if (unsupported || !ranges.length) return false;
    let block = 0;
    let cursor = ranges[0].start;
    for (const h of hunks) {
      if (h.op === 'equal' && h.text === '\n') {
        const hbNode = hardBreakType ? state.doc.nodeAt(cursor) : null;
        if (cursor < ranges[block].end && hbNode?.type === hardBreakType) {
          cursor += hbNode.nodeSize;
          continue;
        }
        if (cursor !== ranges[block].end || ++block >= ranges.length) return false;
        cursor = ranges[block].start;
        continue;
      }
      if (!h.text || h.text.includes('\n')) return false;
      const start = tr.mapping.map(cursor);
      if (h.op === 'insert') {
        const original = state.doc.resolve(cursor);
        const inheritedMarks = (original.nodeBefore?.marks ?? original.nodeAfter?.marks ?? []).filter(
          (m) => m.type.name !== 'comment' && m.type.name !== 'link'
        );
        const mark = insType.create({ ...makeMarkForHunk(h)[0].attrs, changeId: h.changeId || nextChangeId('ai-ins') });
        tr.insert(start, schema.text(h.text, mark.addToSet(inheritedMarks)));
      } else {
        const end = cursor + h.text.length;
        if (end > ranges[block].end || state.doc.textBetween(cursor, end, '\n', ' ') !== h.text) return false;
        if (h.op === 'delete') {
          const mark = delType.create({ ...makeMarkForHunk(h)[0].attrs, changeId: h.changeId || nextChangeId('ai-del') });
          tr.addMark(start, tr.mapping.map(end), mark);
        }
        cursor = end;
      }
    }
    if (block !== ranges.length - 1 || cursor !== ranges[block].end) return false;
  } else {
    // Whole-document or multi-block replacement: split on \n into paragraphs
    const paragraphs: PMNode[] = [];
    let currentInline: PMNode[] = [];

    for (const h of hunks) {
      const txt = String(h.text || '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
      if (!txt) continue;
      const marks = makeMarkForHunk(h);
      const parts = txt.split('\n');
      parts.forEach((part, idx) => {
        if (part) {
          currentInline.push(schema.text(part, marks));
        }
        if (idx < parts.length - 1) {
          paragraphs.push(paraType.create(null, currentInline));
          currentInline = [];
        }
      });
    }
    if (currentInline.length > 0 || paragraphs.length === 0) {
      paragraphs.push(paraType.create(null, currentInline));
    }

    tr.replaceWith(from, to, paragraphs);
  }

  view.dispatch(tr);
  return true;
}

export function applyTrackedTextReplacement(
  editor: Editor,
  tr: Transaction,
  from: number,
  to: number,
  replacement: string
): number {
  const { schema } = editor.state;
  const insType = schema.marks.insertion;
  const delType = schema.marks.deletion;
  if (!insType || !delType) {
    if (replacement) {
      tr.insertText(replacement, from, to);
      return from + replacement.length;
    }
    tr.delete(from, to);
    return from;
  }

  const tcStorage = (editor.storage as unknown as Record<string, { author?: string }>).trackChanges;
  const author = tcStorage?.author || 'User';
  const date = nowIsoUtc();

  const mappedFrom = tr.mapping.map(from, 1);
  const mappedTo = Math.max(mappedFrom, tr.mapping.map(to, -1));
  let insertPos = mappedFrom;

  if (mappedFrom < mappedTo) {
    const stepStart = tr.steps.length;
    const ops: Array<{ from: number; to: number; delIns: boolean }> = [];
    tr.doc.nodesBetween(mappedFrom, mappedTo, (node, pos, parent) => {
      if (!node.isText) return;
      const s = Math.max(mappedFrom, pos);
      const e = Math.min(mappedTo, pos + node.nodeSize);
      if (s >= e) return;
      const hasIns = node.marks.some((m) => m.type === insType);
      const disallows = parent ? !parent.type.allowsMarkType(delType) : false;
      if (hasIns || disallows) {
        ops.push({ from: s, to: e, delIns: true });
      } else if (!node.marks.some((m) => m.type === delType)) {
        ops.push({ from: s, to: e, delIns: false });
      }
    });
    const delMark = delType.create({ changeId: nextChangeId('del'), author, date });
    for (let i = ops.length - 1; i >= 0; i -= 1) {
      const op = ops[i];
      if (op.delIns) {
        tr.delete(op.from, op.to);
      } else {
        tr.addMark(op.from, op.to, delMark);
      }
    }
    insertPos = tr.mapping.slice(stepStart).map(mappedTo, -1);
  }

  if (!replacement) return insertPos;

  const targetParent = tr.doc.resolve(Math.min(insertPos, tr.doc.content.size)).parent;
  const insMark = insType.create({ changeId: nextChangeId('ins'), author, date });
  const baseMarks = (editor.state.storedMarks ?? tr.doc.resolve(Math.min(mappedFrom, tr.doc.content.size)).marks()).filter(
    (m) => m.type !== insType && m.type !== delType && targetParent.type.allowsMarkType(m.type)
  );
  const marks = targetParent.type.allowsMarkType(insType) ? [...baseMarks, insMark] : baseMarks;

  if (targetParent.type.name === 'codeBlock') {
    tr.insert(insertPos, schema.text(replacement, marks));
    return insertPos + replacement.length;
  }

  const lines = replacement.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
  if (!targetParent.isTextblock && schema.nodes.paragraph) {
    const paraType = schema.nodes.paragraph;
    const pBaseMarks = (editor.state.storedMarks ?? []).filter(
      (m) => m.type !== insType && m.type !== delType && paraType.allowsMarkType(m.type)
    );
    const pMarks = paraType.allowsMarkType(insType) ? [...pBaseMarks, insMark] : pBaseMarks;
    const pNodes: PMNode[] = [];
    const hardBreakType = schema.nodes.hardBreak;
    lines.forEach((ln, idx) => {
      if (ln) pNodes.push(schema.text(ln, pMarks));
      if (idx < lines.length - 1 && hardBreakType) pNodes.push(hardBreakType.create());
    });
    const paraNode = paraType.create(null, pNodes);
    const inlineSize = pNodes.reduce((sum, n) => sum + n.nodeSize, 0);
    tr.insert(insertPos, paraNode);
    return insertPos + 1 + inlineSize;
  }

  const nodes: PMNode[] = [];
  const hardBreakType = schema.nodes.hardBreak;
  lines.forEach((ln, idx) => {
    if (ln) nodes.push(schema.text(ln, marks));
    if (idx < lines.length - 1 && hardBreakType) nodes.push(hardBreakType.create());
  });
  if (nodes.length > 0) {
    tr.insert(insertPos, nodes);
    return insertPos + nodes.reduce((sum, n) => sum + n.nodeSize, 0);
  }
  return insertPos;
}

export function applyStructuredTrackChanges(
  editor: Editor,
  mergedDocJson: Record<string, unknown>
): boolean {
  if (!mergedDocJson || typeof mergedDocJson !== 'object' || mergedDocJson.type !== 'doc') {
    return false;
  }
  const { state, view } = editor;
  try {
    const newDoc = PMNode.fromJSON(state.schema, mergedDocJson);
    if (!newDoc || newDoc.type.name !== 'doc') {
      return false;
    }
    const tr = state.tr.replaceWith(0, state.doc.content.size, newDoc.content);
    view.dispatch(tr);
    return true;
  } catch (err) {
    console.warn('[trackChanges] Failed to apply structured track changes:', err);
    return false;
  }
}
