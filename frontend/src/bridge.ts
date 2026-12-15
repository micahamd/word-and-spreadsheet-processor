// ---------------------------------------------------------------------------
// QWebChannel Bridge Wrapper & Debounced Event Emitter
// ---------------------------------------------------------------------------

export interface QtWebChannelBridge {
  notifyReady?: () => void;
  notifyContentChanged?: () => void;
  notifySelectionState?: (payloadJson: string) => void;
  notifyOutline?: (payloadJson: string) => void;
  notifyStats?: (payloadJson: string) => void;
  notifyTrackChanges?: (payloadJson: string) => void;
  notifyCommentClicked?: (commentId: string) => void;
  notifySpellcheckRequest?: (wordsJson: string) => void;
  notifyAddDictionaryWord?: (word: string) => void;
  notifyRulerMarginsChanged?: (leftIn: number, rightIn: number) => void;
  notifyHeaderFooterChanged?: (headerText: string, footerText: string) => void;
  notifyOpenLink?: (href: string) => void;
  notifyEditLinkRequested?: (payloadJson: string) => void;
  notifySpellSuggestionsRequest?: (word: string) => void;
  [key: string]: ((...args: any[]) => void) | undefined;
}

declare global {
  interface Window {
    qt?: {
      webChannelTransport?: unknown;
    };
    QWebChannel?: new (
      transport: unknown,
      initCallback: (channel: { objects: Record<string, QtWebChannelBridge> }) => void
    ) => void;
    __noQtWebChannel?: boolean;
    editorAPI?: Record<string, unknown>;
  }
}

let qtBridge: QtWebChannelBridge | null = null;
let readyNotified = false;
const pendingCalls: Array<{ method: string; args: unknown[] }> = [];

function invokeBridge(method: string, ...args: unknown[]): void {
  window.dispatchEvent(
    new CustomEvent(`editor:${method}`, {
      detail: args.length === 1 ? args[0] : args,
    })
  );

  if (!qtBridge) {
    if (pendingCalls.length < 40) {
      pendingCalls.push({ method, args });
    }
    return;
  }

  const fn = qtBridge[method];
  if (typeof fn === 'function') {
    try {
      fn.apply(qtBridge, args);
    } catch (err) {
      console.warn(`[bridge] Error invoking ${method}:`, err);
    }
  }
}

export function initQtBridge(onConnected?: () => void): void {
  const tryConnect = () => {
    const transport = window.qt?.webChannelTransport;
    const QWC = window.QWebChannel;
    if (!transport || typeof QWC !== 'function') {
      return false;
    }

    try {
      new QWC(transport, (channel) => {
        qtBridge = channel.objects.editorBridge || channel.objects.bridge || null;
        if (qtBridge) {
          const queued = pendingCalls.splice(0, pendingCalls.length);
          for (const item of queued) {
            const fn = qtBridge[item.method];
            if (typeof fn === 'function') {
              try {
                fn.apply(qtBridge, item.args);
              } catch (err) {
                console.warn(`[bridge] Flush error for ${item.method}:`, err);
              }
            }
          }
          if (!readyNotified) {
            readyNotified = true;
            invokeBridge('notifyReady');
          }
          onConnected?.();
        }
      });
      return true;
    } catch (err) {
      console.warn('[bridge] QWebChannel init failed:', err);
      return false;
    }
  };

  if (!tryConnect()) {
    // Previewing standalone in browser without Qt WebEngine
    if (!readyNotified) {
      readyNotified = true;
      window.dispatchEvent(new CustomEvent('editor:notifyReady'));
    }
  }
}

function debounce<T extends (...args: any[]) => void>(fn: T, delayMs: number): T {
  let timer: number | undefined;
  return ((...args: any[]) => {
    if (timer !== undefined) {
      window.clearTimeout(timer);
    }
    timer = window.setTimeout(() => {
      timer = undefined;
      fn(...args);
    }, delayMs);
  }) as T;
}

export function notifyReady(): void {
  readyNotified = true;
  invokeBridge('notifyReady');
}

export const notifyContentChanged = debounce((): void => {
  invokeBridge('notifyContentChanged');
}, 120);

export const notifySelectionState = debounce((state: Record<string, unknown>): void => {
  invokeBridge('notifySelectionState', JSON.stringify(state));
}, 60);

export const notifyOutline = debounce((outline: Array<Record<string, unknown>>): void => {
  invokeBridge('notifyOutline', JSON.stringify(outline));
}, 180);

export const notifyStats = debounce((stats: Record<string, unknown>): void => {
  invokeBridge('notifyStats', JSON.stringify(stats));
}, 180);

export const notifyTrackChanges = debounce((changes: Array<Record<string, unknown>>): void => {
  invokeBridge('notifyTrackChanges', JSON.stringify(changes));
}, 120);

export function notifyCommentClicked(commentId: string): void {
  if (!commentId) return;
  invokeBridge('notifyCommentClicked', String(commentId));
}

export function notifySpellcheckRequest(wordsJson: string): void {
  const payload = typeof wordsJson === 'string' ? wordsJson : JSON.stringify(wordsJson || []);
  invokeBridge('notifySpellcheckRequest', payload);
}

export function notifyAddDictionaryWord(word: string): void {
  const clean = String(word || '').trim();
  if (!clean) return;
  invokeBridge('notifyAddDictionaryWord', clean);
}

export function notifyRulerMarginsChanged(leftIn: number, rightIn: number): void {
  invokeBridge('notifyRulerMarginsChanged', Number(leftIn), Number(rightIn));
}

export function notifyHeaderFooterChanged(headerText: string, footerText: string): void {
  invokeBridge('notifyHeaderFooterChanged', String(headerText ?? ''), String(footerText ?? ''));
}

export function notifyOpenLink(href: string): void {
  const cleaned = String(href || '').trim();
  if (!cleaned) return;
  invokeBridge('notifyOpenLink', cleaned);
}

export function notifyEditLinkRequested(href: string, text: string): void {
  invokeBridge(
    'notifyEditLinkRequested',
    JSON.stringify({ href: String(href || ''), text: String(text || '') })
  );
}

export function notifySpellSuggestionsRequest(word: string): void {
  const cleaned = String(word || '').trim();
  if (!cleaned) return;
  invokeBridge('notifySpellSuggestionsRequest', cleaned);
}
