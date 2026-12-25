import { Extension } from '@tiptap/core';
import type { Node as PMNode } from '@tiptap/pm/model';
import { EditorState, Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet, EditorView } from '@tiptap/pm/view';

// ---------------------------------------------------------------------------
// Types & Constants
// ---------------------------------------------------------------------------

export interface SpellcheckOptions {
  onRequestSpellcheck?: (words: string[]) => void;
  onRequestSuggestions?: (word: string) => void;
  onAddDictionaryWord?: (word: string) => void;
  onReplaceWord?: (from: number, to: number, replacement: string) => boolean;
}

export interface SpellcheckHit {
  word: string;
  suggestions: string[] | null;
  from: number;
  to: number;
}

type MisspelledEntry = string[] | null;

interface WordSpan {
  from: number;
  to: number;
}

interface WordOccurrence {
  word: string;
  from: number;
  to: number;
  spans: WordSpan[];
}

interface TextSegment {
  textStart: number;
  textEnd: number;
  docFrom: number;
  docTo: number;
}

interface SpellcheckPluginState {
  enabled: boolean;
  misspelledMap: Record<string, MisspelledEntry>;
  ignoredWords: Set<string>;
  decorations: DecorationSet;
}

const WORD_REGEX = /([\p{L}][\p{L}'\u2019-]*[\p{L}])/gu;
const SKIP_CONTAINERS = new Set(['codeBlock', 'mathBlock', 'mathInline', 'crossRef']);

export const spellcheckPluginKey = new PluginKey<SpellcheckPluginState>('spellcheck');

// ---------------------------------------------------------------------------
// Module-level State & Popover
// ---------------------------------------------------------------------------

let activeOptions: SpellcheckOptions = {};
let debounceTimer: number | null = null;
let popoverEl: HTMLDivElement | null = null;
let popoverSuggestionsEl: HTMLDivElement | null = null;
let activePopoverWord = '';
let activePopoverRange: { view: EditorView; from: number; to: number } | null = null;
let popoverOutsideBound = false;
// false = valid word; null = misspelled pending suggestions; string[] = loaded suggestions
const knownWordsCache = new Map<string, false | string[] | null>();
let lastSentDeltaBatch = new Set<string>();
let fullScanInFlight = false;
let groupSeq = 0;
let needsFullScan = true;
let dirtyRanges: Array<[number, number]> = [];
let pendingDeltaRanges: Array<[number, number]> | null = null;

function lookupMisspelled(
  map: Record<string, MisspelledEntry>,
  word: string
): MisspelledEntry | undefined {
  if (Object.prototype.hasOwnProperty.call(map, word)) {
    return map[word];
  }
  const lower = word.toLowerCase();
  if (Object.prototype.hasOwnProperty.call(map, lower)) {
    return map[lower];
  }
  return undefined;
}

function isWordIgnored(ignored: Set<string>, word: string): boolean {
  return ignored.has(word) || ignored.has(word.toLowerCase());
}

function extractTextblockWords(
  node: PMNode,
  blockPos: number,
  occurrences: WordOccurrence[]
): void {
  let logicalText = '';
  const segments: TextSegment[] = [];

  node.forEach((child, offset) => {
    const childPos = blockPos + 1 + offset;
    if (child.isText && child.text) {
      if (child.marks.some((m) => m.type.name === 'deletion')) {
        return;
      }
      if (child.marks.some((m) => m.type.name === 'code')) {
        logicalText += '\uFFFC';
        return;
      }
      const textStart = logicalText.length;
      logicalText += child.text;
      segments.push({
        textStart,
        textEnd: logicalText.length,
        docFrom: childPos,
        docTo: childPos + child.text.length,
      });
    } else {
      logicalText += '\uFFFC';
    }
  });

  if (segments.length === 0) {
    return;
  }

  WORD_REGEX.lastIndex = 0;
  let segIdx = 0;
  let match: RegExpExecArray | null;
  while ((match = WORD_REGEX.exec(logicalText)) !== null) {
    const word = match[1];
    const mStart = match.index;
    const mEnd = mStart + word.length;

    while (segIdx < segments.length && segments[segIdx].textEnd <= mStart) {
      segIdx += 1;
    }

    const spans: WordSpan[] = [];
    for (let j = segIdx; j < segments.length && segments[j].textStart < mEnd; j += 1) {
      const seg = segments[j];
      const ovStart = Math.max(mStart, seg.textStart);
      const ovEnd = Math.min(mEnd, seg.textEnd);
      if (ovStart < ovEnd) {
        const spanFrom = seg.docFrom + (ovStart - seg.textStart);
        const spanTo = seg.docFrom + (ovEnd - seg.textStart);
        const last = spans[spans.length - 1];
        if (last && last.to === spanFrom) {
          last.to = spanTo;
        } else {
          spans.push({ from: spanFrom, to: spanTo });
        }
      }
    }

    if (spans.length > 0) {
      occurrences.push({
        word,
        from: spans[0].from,
        to: spans[spans.length - 1].to,
        spans,
      });
    }
  }
}

function extractDocumentWords(doc: PMNode): WordOccurrence[] {
  const occurrences: WordOccurrence[] = [];

  doc.descendants((node, blockPos) => {
    if (SKIP_CONTAINERS.has(node.type.name)) {
      return false;
    }
    if (!node.isTextblock) {
      return !node.isAtom;
    }

    extractTextblockWords(node, blockPos, occurrences);
    return false;
  });

  return occurrences;
}

function collectTextblocksInRanges(
  doc: PMNode,
  ranges: Array<[number, number]>
): Array<{ node: PMNode; pos: number; end: number }> {
  const blocks: Array<{ node: PMNode; pos: number; end: number }> = [];
  const seenPos = new Set<number>();
  const docSize = doc.content.size;

  const isInsideSkipped = ($pos: ReturnType<PMNode['resolve']>, targetDepth: number): boolean => {
    for (let d = targetDepth; d >= 1; d -= 1) {
      if (SKIP_CONTAINERS.has($pos.node(d).type.name)) return true;
    }
    return false;
  };

  for (const [rawFrom, rawTo] of ranges) {
    const rFrom = Math.max(0, Math.min(docSize, Math.min(rawFrom, rawTo)));
    const rTo = Math.max(0, Math.min(docSize, Math.max(rawFrom, rawTo)));

    const $from = doc.resolve(rFrom);
    for (let d = $from.depth; d >= 1; d -= 1) {
      const anc = $from.node(d);
      if (anc.isTextblock) {
        if (!isInsideSkipped($from, d)) {
          const pos = $from.before(d);
          if (!seenPos.has(pos)) {
            seenPos.add(pos);
            blocks.push({ node: anc, pos, end: pos + anc.nodeSize });
          }
        }
        break;
      }
    }

    if (rTo > rFrom) {
      doc.nodesBetween(rFrom, rTo, (node, pos) => {
        if (SKIP_CONTAINERS.has(node.type.name)) {
          return false;
        }
        if (node.isTextblock) {
          if (!seenPos.has(pos)) {
            seenPos.add(pos);
            blocks.push({ node, pos, end: pos + node.nodeSize });
          }
          return false;
        }
        return !node.isAtom;
      });
    }
  }

  return blocks;
}

function buildDecorationsForOccurrences(
  occurrences: WordOccurrence[],
  misspelledMap: Record<string, MisspelledEntry>,
  ignoredWords: Set<string>
): Decoration[] {
  const decos: Decoration[] = [];

  for (let i = 0; i < occurrences.length; i += 1) {
    const occ = occurrences[i];
    if (isWordIgnored(ignoredWords, occ.word)) continue;
    const suggestions = lookupMisspelled(misspelledMap, occ.word);
    if (suggestions === undefined) continue;

    const groupId = occ.spans.length > 1 ? `sc-grp-${++groupSeq}` : '';
    for (const span of occ.spans) {
      decos.push(
        Decoration.inline(
          span.from,
          span.to,
          {
            class: 'spellcheck-error',
            'data-spell-word': occ.word,
          },
          {
            word: occ.word,
            suggestions,
            groupId,
          }
        )
      );
    }
  }

  return decos;
}

function buildDecorations(
  doc: PMNode,
  enabled: boolean,
  misspelledMap: Record<string, MisspelledEntry>,
  ignoredWords: Set<string>
): DecorationSet {
  if (!enabled) return DecorationSet.empty;
  if (Object.keys(misspelledMap).length === 0) return DecorationSet.empty;

  const occurrences = extractDocumentWords(doc);
  const decos = buildDecorationsForOccurrences(occurrences, misspelledMap, ignoredWords);
  return DecorationSet.create(doc, decos);
}

function patchBlockDecorations(
  doc: PMNode,
  prevDecorations: DecorationSet,
  blocks: Array<{ node: PMNode; pos: number; end: number }>,
  misspelledMap: Record<string, MisspelledEntry>,
  ignoredWords: Set<string>
): { decorations: DecorationSet; changed: boolean } {
  const toRemoveSet = new Set<Decoration>();
  const groupIds = new Set<string>();
  const occurrences: WordOccurrence[] = [];

  for (const b of blocks) {
    extractTextblockWords(b.node, b.pos, occurrences);
    if (prevDecorations !== DecorationSet.empty) {
      const hits = prevDecorations.find(b.pos, b.end);
      for (const hit of hits) {
        toRemoveSet.add(hit);
        const spec = (hit as unknown as { spec?: { groupId?: string } }).spec;
        if (spec?.groupId) {
          groupIds.add(spec.groupId);
        }
      }
    }
  }

  if (groupIds.size > 0 && prevDecorations !== DecorationSet.empty) {
    const siblings = prevDecorations.find(
      undefined,
      undefined,
      (spec: Record<string, unknown>) =>
        typeof spec?.groupId === 'string' && groupIds.has(spec.groupId)
    );
    for (const sib of siblings) {
      toRemoveSet.add(sib);
    }
  }

  const toAdd =
    Object.keys(misspelledMap).length > 0
      ? buildDecorationsForOccurrences(occurrences, misspelledMap, ignoredWords)
      : [];

  if (toRemoveSet.size === 0 && toAdd.length === 0) {
    return { decorations: prevDecorations, changed: false };
  }

  let next = toRemoveSet.size > 0 ? prevDecorations.remove(Array.from(toRemoveSet)) : prevDecorations;
  if (toAdd.length > 0) {
    next = next.add(doc, toAdd);
  }
  return { decorations: next, changed: true };
}

function scheduleSpellcheckRequest(view: EditorView): void {
  if (debounceTimer !== null) {
    window.clearTimeout(debounceTimer);
    debounceTimer = null;
  }

  const pluginState = spellcheckPluginKey.getState(view.state);
  if (!pluginState || !pluginState.enabled) return;

  debounceTimer = window.setTimeout(() => {
    debounceTimer = null;
    if ((view as unknown as { isDestroyed?: boolean }).isDestroyed) return;
    const curState = spellcheckPluginKey.getState(view.state);
    if (!curState || !curState.enabled) return;

    if (needsFullScan) {
      needsFullScan = false;
      dirtyRanges = [];
      pendingDeltaRanges = null;

      const seen = new Set<string>();
      const uncheckedWords: string[] = [];
      const knownMisspelled: Record<string, MisspelledEntry> = {};

      for (const occ of extractDocumentWords(view.state.doc)) {
        if (isWordIgnored(curState.ignoredWords, occ.word)) continue;
        if (seen.has(occ.word)) continue;
        seen.add(occ.word);
        const cached = knownWordsCache.get(occ.word);
        if (cached === undefined) {
          uncheckedWords.push(occ.word);
        } else if (cached !== false) {
          knownMisspelled[occ.word] = cached;
        }
      }

      if (uncheckedWords.length === 0) {
        if (
          Object.keys(knownMisspelled).length > 0 ||
          Object.keys(curState.misspelledMap).length > 0 ||
          curState.decorations !== DecorationSet.empty
        ) {
          const decorations = buildDecorations(
            view.state.doc,
            curState.enabled,
            knownMisspelled,
            curState.ignoredWords
          );
          const tr = view.state.tr
            .setMeta(spellcheckPluginKey, {
              ...curState,
              misspelledMap: knownMisspelled,
              decorations,
            })
            .setMeta('addToHistory', false);
          view.dispatch(tr);
        }
        return;
      }

      fullScanInFlight = true;
      lastSentDeltaBatch = new Set(uncheckedWords);
      activeOptions.onRequestSpellcheck?.(uncheckedWords);
      return;
    }

    if (fullScanInFlight) {
      needsFullScan = true;
      scheduleSpellcheckRequest(view);
      return;
    }

    const blocks = collectTextblocksInRanges(view.state.doc, dirtyRanges);
    dirtyRanges = [];
    if (blocks.length === 0) {
      return;
    }

    const blockOccurrences: WordOccurrence[] = [];
    for (const b of blocks) {
      extractTextblockWords(b.node, b.pos, blockOccurrences);
    }

    const seen = new Set<string>();
    const uncheckedWords: string[] = [];
    const mergedMap: Record<string, MisspelledEntry> = { ...curState.misspelledMap };

    for (const occ of blockOccurrences) {
      if (isWordIgnored(curState.ignoredWords, occ.word)) continue;
      if (seen.has(occ.word)) continue;
      seen.add(occ.word);
      const cached = knownWordsCache.get(occ.word);
      if (cached === undefined) {
        uncheckedWords.push(occ.word);
      } else if (cached !== false) {
        mergedMap[occ.word] = cached;
      } else {
        delete mergedMap[occ.word];
      }
    }

    const patched = patchBlockDecorations(
      view.state.doc,
      curState.decorations,
      blocks,
      mergedMap,
      curState.ignoredWords
    );
    if (patched.changed) {
      const tr = view.state.tr
        .setMeta(spellcheckPluginKey, {
          ...curState,
          misspelledMap: mergedMap,
          decorations: patched.decorations,
        })
        .setMeta('addToHistory', false);
      view.dispatch(tr);
    }

    if (uncheckedWords.length > 0) {
      if (!pendingDeltaRanges) {
        pendingDeltaRanges = [];
      }
      for (const b of blocks) {
        pendingDeltaRanges.push([b.pos, b.end]);
      }
      lastSentDeltaBatch = new Set(uncheckedWords);
      activeOptions.onRequestSpellcheck?.(uncheckedWords);
    }
  }, 600);
}

// ---------------------------------------------------------------------------
// Floating Click-to-Correct Popover (#spellcheck-popover)
// ---------------------------------------------------------------------------

function ensurePopoverEl(): HTMLDivElement {
  if (popoverEl && document.body.contains(popoverEl)) {
    return popoverEl;
  }
  const existing = document.getElementById('spellcheck-popover') as HTMLDivElement | null;
  if (existing) {
    popoverEl = existing;
    return existing;
  }

  const el = document.createElement('div');
  el.id = 'spellcheck-popover';
  el.className = 'spellcheck-popover hidden';
  el.setAttribute('role', 'dialog');
  el.setAttribute('aria-label', 'Spelling suggestions');
  document.body.appendChild(el);
  popoverEl = el;

  if (!popoverOutsideBound) {
    popoverOutsideBound = true;
    document.addEventListener('mousedown', (ev) => {
      if (!popoverEl || popoverEl.classList.contains('hidden')) return;
      const target = ev.target as HTMLElement | null;
      if (target && popoverEl.contains(target)) return;
      if (target?.closest?.('.spellcheck-error')) return;
      closeSpellcheckPopover();
    });
    document.addEventListener('keydown', (ev) => {
      if (ev.key === 'Escape') {
        closeSpellcheckPopover();
      }
    });
  }

  return el;
}

export function isSpellcheckPopoverOpen(): boolean {
  return Boolean(popoverEl && !popoverEl.classList.contains('hidden'));
}

export function closeSpellcheckPopover(): void {
  activePopoverWord = '';
  activePopoverRange = null;
  popoverSuggestionsEl = null;
  if (!popoverEl) return;
  popoverEl.classList.add('hidden');
  popoverEl.innerHTML = '';
}

function renderPopoverSuggestions(
  list: HTMLDivElement,
  view: EditorView,
  from: number,
  to: number,
  suggestions: string[] | null
): void {
  list.innerHTML = '';
  if (suggestions === null) {
    const loading = document.createElement('div');
    loading.className = 'spellcheck-no-suggestions';
    loading.textContent = 'Loading suggestions...';
    list.appendChild(loading);
    return;
  }
  if (suggestions.length > 0) {
    for (const sug of suggestions) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'spellcheck-suggestion-btn';
      btn.textContent = sug;
      btn.addEventListener('click', (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        if (activeOptions.onReplaceWord) {
          activeOptions.onReplaceWord(from, to, sug);
        } else {
          const tr = view.state.tr.insertText(sug, from, to);
          view.dispatch(tr);
        }
        closeSpellcheckPopover();
        view.focus();
      });
      list.appendChild(btn);
    }
  } else {
    const empty = document.createElement('div');
    empty.className = 'spellcheck-no-suggestions';
    empty.textContent = 'No suggestions';
    list.appendChild(empty);
  }
}

export function openSpellcheckAtWord(
  view: EditorView,
  word: string,
  from: number,
  to: number,
  suggestions: string[] | null,
  anchorRect?: DOMRect
): void {
  const el = ensurePopoverEl();
  el.innerHTML = '';
  activePopoverWord = word;
  activePopoverRange = { view, from, to };

  const header = document.createElement('div');
  header.className = 'spellcheck-popover-header';
  header.textContent = `Spelling: "${word}"`;
  el.appendChild(header);

  const list = document.createElement('div');
  list.className = 'spellcheck-suggestions';
  popoverSuggestionsEl = list;

  const prev = spellcheckPluginKey.getState(view.state);
  const resolvedSugs =
    suggestions !== null
      ? suggestions
      : lookupMisspelled(prev?.misspelledMap || {}, word) ??
        (() => {
          const cached = knownWordsCache.get(word);
          return Array.isArray(cached) ? cached : null;
        })();

  renderPopoverSuggestions(list, view, from, to, resolvedSugs);
  if (resolvedSugs === null) {
    activeOptions.onRequestSuggestions?.(word);
  }
  el.appendChild(list);

  const divider = document.createElement('div');
  divider.className = 'spellcheck-popover-divider';
  el.appendChild(divider);

  const actions = document.createElement('div');
  actions.className = 'spellcheck-actions';

  const addBtn = document.createElement('button');
  addBtn.type = 'button';
  addBtn.className = 'spellcheck-action-btn';
  addBtn.textContent = `Add "${word}" to Dictionary`;
  addBtn.addEventListener('click', (ev) => {
    ev.preventDefault();
    ev.stopPropagation();
    acceptDictionaryWord(view, word);
    activeOptions.onAddDictionaryWord?.(word);
    closeSpellcheckPopover();
  });

  const ignoreBtn = document.createElement('button');
  ignoreBtn.type = 'button';
  ignoreBtn.className = 'spellcheck-action-btn';
  ignoreBtn.textContent = 'Ignore in Document';
  ignoreBtn.addEventListener('click', (ev) => {
    ev.preventDefault();
    ev.stopPropagation();
    ignoreSpellcheckWord(view, word);
    closeSpellcheckPopover();
  });

  actions.appendChild(addBtn);
  actions.appendChild(ignoreBtn);
  el.appendChild(actions);

  el.classList.remove('hidden');

  // Position anchored right below the word
  let left = 16;
  let top = 16;
  try {
    const rect = anchorRect || (() => {
      const coords = view.coordsAtPos(from);
      return new DOMRect(coords.left, coords.top, 0, coords.bottom - coords.top);
    })();
    const popRect = el.getBoundingClientRect();
    const belowTop = rect.bottom + 6;
    const aboveTop = rect.top - popRect.height - 6;
    top =
      belowTop + popRect.height <= window.innerHeight - 8
        ? belowTop
        : Math.max(8, aboveTop);
    left = Math.max(8, Math.min(window.innerWidth - popRect.width - 8, rect.left));
  } catch {
    left = 16;
    top = 16;
  }

  el.style.left = `${Math.round(left)}px`;
  el.style.top = `${Math.round(top)}px`;
}

// ---------------------------------------------------------------------------
// Public Helper API
// ---------------------------------------------------------------------------

export function setSpellcheckEnabled(view: EditorView, enabled: boolean): boolean {
  const flag = Boolean(enabled);
  const prev = spellcheckPluginKey.getState(view.state);
  if (!prev) return flag;

  const decorations = flag
    ? buildDecorations(view.state.doc, true, prev.misspelledMap, prev.ignoredWords)
    : DecorationSet.empty;

  const tr = view.state.tr
    .setMeta(spellcheckPluginKey, {
      ...prev,
      enabled: flag,
      decorations,
    })
    .setMeta('addToHistory', false);
  view.dispatch(tr);

  if (flag) {
    knownWordsCache.clear();
    lastSentDeltaBatch.clear();
    fullScanInFlight = false;
    needsFullScan = true;
    dirtyRanges = [];
    pendingDeltaRanges = null;
    scheduleSpellcheckRequest(view);
  } else {
    closeSpellcheckPopover();
  }
  return flag;
}

export function applySpellcheckResults(
  view: EditorView,
  misspelledResults: Record<string, string[]> | string[]
): void {
  const prev = spellcheckPluginKey.getState(view.state);
  if (!prev) return;

  const incoming: Record<string, MisspelledEntry> = {};
  if (Array.isArray(misspelledResults)) {
    for (const item of misspelledResults) {
      const k = String(item || '');
      if (k) {
        const cached = knownWordsCache.get(k);
        const existing = prev.misspelledMap[k];
        incoming[k] = Array.isArray(cached)
          ? cached
          : Array.isArray(existing)
            ? existing
            : null;
      }
    }
  } else if (misspelledResults && typeof misspelledResults === 'object') {
    for (const [k, v] of Object.entries(misspelledResults)) {
      if (k) {
        incoming[k] = Array.isArray(v) ? v.map((s) => String(s)) : null;
      }
    }
  }

  const wasDeltaBatch = lastSentDeltaBatch.size > 0;
  fullScanInFlight = false;
  let nextMap: Record<string, MisspelledEntry>;
  if (wasDeltaBatch) {
    nextMap = { ...prev.misspelledMap };
    for (const sentWord of lastSentDeltaBatch) {
      if (Object.prototype.hasOwnProperty.call(incoming, sentWord)) {
        knownWordsCache.set(sentWord, incoming[sentWord]);
        nextMap[sentWord] = incoming[sentWord];
      } else {
        knownWordsCache.set(sentWord, false);
        delete nextMap[sentWord];
      }
    }
    for (const [k, v] of Object.entries(incoming)) {
      knownWordsCache.set(k, v);
      nextMap[k] = v;
    }
    for (const [k, v] of knownWordsCache.entries()) {
      if (v !== false) {
        nextMap[k] = v;
      }
    }
    lastSentDeltaBatch.clear();
  } else {
    nextMap = incoming;
    knownWordsCache.clear();
    for (const [k, v] of Object.entries(incoming)) {
      knownWordsCache.set(k, v);
    }
  }

  let decorations: DecorationSet;
  if (
    wasDeltaBatch &&
    pendingDeltaRanges !== null &&
    prev.enabled &&
    !(prev.decorations === DecorationSet.empty && Object.keys(nextMap).length > 0)
  ) {
    const targetRanges = pendingDeltaRanges;
    pendingDeltaRanges = null;
    const blocks = collectTextblocksInRanges(view.state.doc, targetRanges);
    decorations = patchBlockDecorations(
      view.state.doc,
      prev.decorations,
      blocks,
      nextMap,
      prev.ignoredWords
    ).decorations;
  } else {
    pendingDeltaRanges = null;
    decorations = buildDecorations(view.state.doc, prev.enabled, nextMap, prev.ignoredWords);
  }
  const tr = view.state.tr
    .setMeta(spellcheckPluginKey, {
      ...prev,
      misspelledMap: nextMap,
      decorations,
    })
    .setMeta('addToHistory', false);
  view.dispatch(tr);
}

export function applySpellSuggestions(
  view: EditorView,
  word: string,
  suggestions: string[]
): void {
  const clean = String(word || '').trim();
  if (!clean) return;
  const sugs = Array.isArray(suggestions) ? suggestions.map((s) => String(s)) : [];
  knownWordsCache.set(clean, sugs);

  const prev = spellcheckPluginKey.getState(view.state);
  if (prev) {
    const nextMap = { ...prev.misspelledMap };
    const lower = clean.toLowerCase();
    for (const key of Object.keys(nextMap)) {
      if (key === clean || key.toLowerCase() === lower) {
        nextMap[key] = sugs;
      }
    }
    const tr = view.state.tr
      .setMeta(spellcheckPluginKey, {
        ...prev,
        misspelledMap: nextMap,
      })
      .setMeta('addToHistory', false);
    view.dispatch(tr);
  }

  if (
    isSpellcheckPopoverOpen() &&
    popoverSuggestionsEl &&
    activePopoverRange &&
    activePopoverWord.toLowerCase() === clean.toLowerCase()
  ) {
    renderPopoverSuggestions(
      popoverSuggestionsEl,
      activePopoverRange.view,
      activePopoverRange.from,
      activePopoverRange.to,
      sugs
    );
  }
}

function removeWordDecorations(
  prev: SpellcheckPluginState,
  clean: string,
  lower: string
): DecorationSet {
  const toRemove = prev.decorations.find(undefined, undefined, (spec: Record<string, unknown>) => {
    const w = String(spec?.word || '');
    return w === clean || w.toLowerCase() === lower;
  });
  return toRemove.length > 0 ? prev.decorations.remove(toRemove) : prev.decorations;
}

export function acceptDictionaryWord(view: EditorView, word: string): void {
  const clean = String(word || '').trim();
  if (!clean) return;
  const lower = clean.toLowerCase();

  knownWordsCache.set(clean, false);
  knownWordsCache.set(lower, false);
  for (const cachedKey of Array.from(knownWordsCache.keys())) {
    if (cachedKey.toLowerCase() === lower) {
      knownWordsCache.set(cachedKey, false);
    }
  }
  lastSentDeltaBatch.delete(clean);
  lastSentDeltaBatch.delete(lower);

  const prev = spellcheckPluginKey.getState(view.state);
  if (!prev) return;

  const nextMap = { ...prev.misspelledMap };
  for (const key of Object.keys(nextMap)) {
    if (key === clean || key.toLowerCase() === lower) {
      delete nextMap[key];
    }
  }

  const nextIgnored = new Set(prev.ignoredWords);
  nextIgnored.add(clean);
  nextIgnored.add(lower);

  const decorations = removeWordDecorations(prev, clean, lower);
  const tr = view.state.tr
    .setMeta(spellcheckPluginKey, {
      ...prev,
      misspelledMap: nextMap,
      ignoredWords: nextIgnored,
      decorations,
    })
    .setMeta('addToHistory', false);
  view.dispatch(tr);
}

export function getSpellcheckAtPos(state: EditorState, pos: number): SpellcheckHit | null {
  const pluginState = spellcheckPluginKey.getState(state);
  if (!pluginState || !pluginState.enabled) return null;

  const found = pluginState.decorations.find(pos, pos);
  if (!found || found.length === 0) return null;

  const dec = found[0];
  const spec = (dec as unknown as {
    spec?: { word?: string; suggestions?: string[] | null; groupId?: string };
  }).spec;
  let fullFrom = dec.from;
  let fullTo = dec.to;
  if (spec?.groupId) {
    const searchFrom = Math.max(0, dec.from - 256);
    const searchTo = Math.min(state.doc.content.size, dec.to + 256);
    const siblings = pluginState.decorations.find(
      searchFrom,
      searchTo,
      (s: Record<string, unknown>) => s?.groupId === spec.groupId
    );
    for (const sib of siblings) {
      if (sib.from < fullFrom) fullFrom = sib.from;
      if (sib.to > fullTo) fullTo = sib.to;
    }
  }
  const word = spec?.word || state.doc.textBetween(fullFrom, fullTo, '', '');
  const mapVal = lookupMisspelled(pluginState.misspelledMap, word);
  const suggestions =
    Array.isArray(mapVal)
      ? mapVal
      : Array.isArray(spec?.suggestions)
        ? spec.suggestions
        : null;

  return {
    word,
    suggestions,
    from: fullFrom,
    to: fullTo,
  };
}

export function ignoreSpellcheckWord(view: EditorView, word: string): void {
  const clean = String(word || '').trim();
  if (!clean) return;
  const lower = clean.toLowerCase();
  const prev = spellcheckPluginKey.getState(view.state);
  if (!prev) return;

  const nextIgnored = new Set(prev.ignoredWords);
  nextIgnored.add(clean);
  nextIgnored.add(lower);

  const decorations = removeWordDecorations(prev, clean, lower);
  const tr = view.state.tr
    .setMeta(spellcheckPluginKey, {
      ...prev,
      ignoredWords: nextIgnored,
      decorations,
    })
    .setMeta('addToHistory', false);
  view.dispatch(tr);
}

export function resetSpellcheckDocumentState(view: EditorView): void {
  const prev = spellcheckPluginKey.getState(view.state);
  if (!prev) return;
  lastSentDeltaBatch.clear();
  fullScanInFlight = false;
  closeSpellcheckPopover();
  const tr = view.state.tr
    .setMeta('loadPayload', true)
    .setMeta('addToHistory', false);
  view.dispatch(tr);
  if (prev.enabled) {
    scheduleSpellcheckRequest(view);
  }
}

// ---------------------------------------------------------------------------
// TipTap SpellcheckExtension
// ---------------------------------------------------------------------------

export const SpellcheckExtension = Extension.create<SpellcheckOptions>({
  name: 'spellcheck',

  addOptions() {
    return {
      onRequestSpellcheck: undefined,
      onAddDictionaryWord: undefined,
      onReplaceWord: undefined,
    };
  },

  addProseMirrorPlugins() {
    activeOptions = this.options;

    return [
      new Plugin<SpellcheckPluginState>({
        key: spellcheckPluginKey,

        state: {
          init() {
            needsFullScan = true;
            dirtyRanges = [];
            pendingDeltaRanges = null;
            return {
              enabled: true,
              misspelledMap: {},
              ignoredWords: new Set<string>(),
              decorations: DecorationSet.empty,
            };
          },
          apply(tr, prev) {
            if (tr.getMeta('loadPayload')) {
              needsFullScan = true;
              dirtyRanges = [];
              pendingDeltaRanges = null;
              return {
                ...prev,
                misspelledMap: {},
                ignoredWords: new Set<string>(),
                decorations: DecorationSet.empty,
              };
            }
            const meta = tr.getMeta(spellcheckPluginKey) as SpellcheckPluginState | undefined;
            if (meta) {
              return meta;
            }
            if (tr.docChanged) {
              const docSize = tr.doc.content.size;
              if (dirtyRanges.length > 0) {
                dirtyRanges = dirtyRanges.map(([a, b]) => [
                  Math.max(0, Math.min(docSize, tr.mapping.map(a, -1))),
                  Math.max(0, Math.min(docSize, tr.mapping.map(b, 1))),
                ]);
              }
              if (pendingDeltaRanges && pendingDeltaRanges.length > 0) {
                pendingDeltaRanges = pendingDeltaRanges.map(([a, b]) => [
                  Math.max(0, Math.min(docSize, tr.mapping.map(a, -1))),
                  Math.max(0, Math.min(docSize, tr.mapping.map(b, 1))),
                ]);
              }

              const touched: Array<[number, number]> = [];
              for (let i = 0; i < tr.steps.length; i += 1) {
                const rest = tr.mapping.slice(i + 1);
                let hadMapRanges = false;
                tr.mapping.maps[i].forEach((_os, _oe, newStart, newEnd) => {
                  hadMapRanges = true;
                  const mappedStart = rest.map(newStart, -1);
                  const mappedEnd = rest.map(newEnd, 1);
                  touched.push([Math.min(mappedStart, mappedEnd), Math.max(mappedStart, mappedEnd)]);
                });
                if (!hadMapRanges) {
                  const stepAny = tr.steps[i] as { from?: unknown; to?: unknown };
                  if (typeof stepAny.from === 'number' && typeof stepAny.to === 'number') {
                    const fromHere = tr.mapping.slice(i);
                    const mappedStart = fromHere.map(stepAny.from, -1);
                    const mappedEnd = fromHere.map(stepAny.to, 1);
                    touched.push([Math.min(mappedStart, mappedEnd), Math.max(mappedStart, mappedEnd)]);
                  }
                }
              }

              if (!needsFullScan && touched.length > 0) {
                for (const r of touched) {
                  dirtyRanges.push(r);
                }
                if (dirtyRanges.length > 64) {
                  needsFullScan = true;
                  dirtyRanges = [];
                }
              }

              let decorations = prev.decorations.map(tr.mapping, tr.doc);
              if (decorations !== DecorationSet.empty && touched.length > 0) {
                const toRemoveSet = new Set<Decoration>();
                const groupIds = new Set<string>();
                for (const [rFrom, rTo] of touched) {
                  const s = Math.max(0, rFrom - 1);
                  const e = Math.min(docSize, rTo + 1);
                  const hits = decorations.find(s, e);
                  for (const hit of hits) {
                    toRemoveSet.add(hit);
                    const spec = (hit as unknown as { spec?: { groupId?: string } }).spec;
                    if (spec?.groupId) {
                      groupIds.add(spec.groupId);
                    }
                  }
                }
                if (groupIds.size > 0) {
                  const siblings = decorations.find(
                    undefined,
                    undefined,
                    (spec: Record<string, unknown>) =>
                      typeof spec?.groupId === 'string' && groupIds.has(spec.groupId)
                  );
                  for (const sib of siblings) {
                    toRemoveSet.add(sib);
                  }
                }
                if (toRemoveSet.size > 0) {
                  decorations = decorations.remove(Array.from(toRemoveSet));
                }
              }
              return {
                ...prev,
                decorations,
              };
            }
            return prev;
          },
        },

        props: {
          decorations(state) {
            return spellcheckPluginKey.getState(state)?.decorations ?? DecorationSet.empty;
          },

          handleDOMEvents: {
            click(view, event) {
              if (event.button !== 0) return false;
              const target = event.target as HTMLElement | null;
              const span = target?.closest?.('.spellcheck-error') as HTMLElement | null;
              if (!span) return false;

              const pluginState = spellcheckPluginKey.getState(view.state);
              if (!pluginState || !pluginState.enabled) return false;

              const posInfo = view.posAtDOM(span, 0);
              const hit =
                getSpellcheckAtPos(view.state, posInfo) ||
                getSpellcheckAtPos(view.state, posInfo + 1);

              if (hit) {
                openSpellcheckAtWord(
                  view,
                  hit.word,
                  hit.from,
                  hit.to,
                  hit.suggestions,
                  span.getBoundingClientRect()
                );
                return false;
              }

              const fallbackWord = span.getAttribute('data-spell-word') || span.textContent || '';
              const fallbackFrom = posInfo;
              const fallbackTo = Math.min(
                view.state.doc.content.size,
                posInfo + (span.textContent || '').length
              );
              if (fallbackWord && fallbackTo > fallbackFrom) {
                const rawMapVal = lookupMisspelled(pluginState.misspelledMap, fallbackWord);
                const suggestions = Array.isArray(rawMapVal) ? rawMapVal : null;
                openSpellcheckAtWord(
                  view,
                  fallbackWord,
                  fallbackFrom,
                  fallbackTo,
                  suggestions,
                  span.getBoundingClientRect()
                );
              }
              return false;
            },
          },
        },

        view(editorView) {
          ensurePopoverEl();
          scheduleSpellcheckRequest(editorView);

          return {
            update(view, prevState) {
              if (!view.state.doc.eq(prevState.doc)) {
                closeSpellcheckPopover();
                scheduleSpellcheckRequest(view);
              }
            },
            destroy() {
              if (debounceTimer !== null) {
                window.clearTimeout(debounceTimer);
                debounceTimer = null;
              }
              closeSpellcheckPopover();
            },
          };
        },
      }),
    ];
  },
});
