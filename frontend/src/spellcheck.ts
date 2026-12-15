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

function extractDocumentWords(doc: PMNode): Array<{ word: string; from: number; to: number }> {
  const occurrences: Array<{ word: string; from: number; to: number }> = [];

  doc.descendants((node, pos) => {
    if (SKIP_CONTAINERS.has(node.type.name)) {
      return false;
    }
    if (!node.isText && node.isAtom) {
      return false;
    }
    if (!node.isText || !node.text) {
      return true;
    }
    if (node.marks.some((m) => m.type.name === 'code' || m.type.name === 'deletion')) {
      return true;
    }

    WORD_REGEX.lastIndex = 0;
    let match: RegExpExecArray | null;
    while ((match = WORD_REGEX.exec(node.text)) !== null) {
      const word = match[1];
      const from = pos + match.index;
      const to = from + word.length;
      occurrences.push({ word, from, to });
    }
    return true;
  });

  return occurrences;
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
  const decos: Decoration[] = [];

  for (const occ of occurrences) {
    if (isWordIgnored(ignoredWords, occ.word)) continue;
    const suggestions = lookupMisspelled(misspelledMap, occ.word);
    if (suggestions === undefined) continue;

    decos.push(
      Decoration.inline(
        occ.from,
        occ.to,
        {
          class: 'spellcheck-error',
          'data-spell-word': occ.word,
          'data-spell-from': String(occ.from),
          'data-spell-to': String(occ.to),
        },
        {
          word: occ.word,
          suggestions,
        }
      )
    );
  }

  return DecorationSet.create(doc, decos);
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

    const seen = new Set<string>();
    const uncheckedWords: string[] = [];
    for (const occ of extractDocumentWords(view.state.doc)) {
      if (isWordIgnored(curState.ignoredWords, occ.word)) continue;
      if (seen.has(occ.word)) continue;
      seen.add(occ.word);
      if (!knownWordsCache.has(occ.word)) {
        uncheckedWords.push(occ.word);
      }
    }
    if (uncheckedWords.length === 0) {
      return;
    }
    lastSentDeltaBatch = new Set(uncheckedWords);
    activeOptions.onRequestSpellcheck?.(uncheckedWords);
  }, 450);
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

  let nextMap: Record<string, MisspelledEntry>;
  if (lastSentDeltaBatch.size > 0) {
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
    lastSentDeltaBatch.clear();
  } else {
    nextMap = incoming;
    knownWordsCache.clear();
    for (const [k, v] of Object.entries(incoming)) {
      knownWordsCache.set(k, v);
    }
  }

  const decorations = buildDecorations(view.state.doc, prev.enabled, nextMap, prev.ignoredWords);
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
  const spec = (dec as unknown as { spec?: { word?: string; suggestions?: string[] | null } }).spec;
  const word = spec?.word || state.doc.textBetween(dec.from, dec.to, '', '');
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
    from: dec.from,
    to: dec.to,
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
            return {
              enabled: true,
              misspelledMap: {},
              ignoredWords: new Set<string>(),
              decorations: DecorationSet.empty,
            };
          },
          apply(tr, prev) {
            if (tr.getMeta('loadPayload')) {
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
              return {
                ...prev,
                decorations: prev.decorations.map(tr.mapping, tr.doc),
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
              const fallbackFrom = Number(span.getAttribute('data-spell-from') || '0');
              const fallbackTo = Number(span.getAttribute('data-spell-to') || '0');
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
