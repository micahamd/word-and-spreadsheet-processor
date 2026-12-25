import type { PageSetupLike } from './pagination';

// ---------------------------------------------------------------------------
// Types & Constants
// ---------------------------------------------------------------------------

export interface RulerCallbacks {
  onMarginsChanged: (leftIn: number, rightIn: number) => void;
  onIndentsChanged: (leftIndentPx: number, firstLineIndentPx: number) => void;
  onTabStopsChanged: (stops: number[]) => void;
}

const PX_PER_INCH = 96;

const PAGE_DIMENSIONS: Record<string, { width: number; height: number }> = {
  letter: { width: 816, height: 1056 },
  a4: { width: 794, height: 1122 },
  legal: { width: 816, height: 1344 },
  executive: { width: 696, height: 1008 },
  narrow: { width: 672, height: 1056 },
  wide: { width: 960, height: 1056 },
};

const MARGIN_PAD_X: Record<string, number> = {
  normal: 96,
  narrow: 48,
  wide: 144,
};

interface RulerState {
  container: HTMLElement | null;
  callbacks: RulerCallbacks | null;
  visible: boolean;
  pageWidthPx: number;
  leftMarginPx: number;
  rightMarginPx: number;
  leftIndentPx: number;
  firstLineIndentPx: number;
  tabStops: number[];
}

const state: RulerState = {
  container: null,
  callbacks: null,
  visible: false,
  pageWidthPx: 816,
  leftMarginPx: 96,
  rightMarginPx: 96,
  leftIndentPx: 0,
  firstLineIndentPx: 0,
  tabStops: [],
};

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

function clamp(val: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, val));
}

function roundInches(px: number): number {
  return Math.round((px / PX_PER_INCH) * 100) / 100;
}

function computePageMetrics(pageSetup: PageSetupLike): {
  pageWidthPx: number;
  leftMarginPx: number;
  rightMarginPx: number;
} {
  const sizeKey = String(pageSetup.page_size || 'Letter').toLowerCase();
  const dims = PAGE_DIMENSIONS[sizeKey] || PAGE_DIMENSIONS.letter;
  const pageWidthPx = pageSetup.orientation === 'landscape' ? dims.height : dims.width;

  const presetPad = MARGIN_PAD_X[String(pageSetup.margin || 'Normal').toLowerCase()] ?? 96;
  const leftMarginPx =
    typeof pageSetup.margin_left_in === 'number' && Number.isFinite(pageSetup.margin_left_in) && pageSetup.margin_left_in > 0
      ? Math.round(pageSetup.margin_left_in * PX_PER_INCH)
      : presetPad;
  const rightMarginPx =
    typeof pageSetup.margin_right_in === 'number' && Number.isFinite(pageSetup.margin_right_in) && pageSetup.margin_right_in > 0
      ? Math.round(pageSetup.margin_right_in * PX_PER_INCH)
      : presetPad;

  return {
    pageWidthPx,
    leftMarginPx: clamp(leftMarginPx, 24, pageWidthPx - 144),
    rightMarginPx: clamp(rightMarginPx, 24, pageWidthPx - leftMarginPx - 96),
  };
}

let lastRenderKey = '';
let activeDragCleanup: (() => void) | null = null;

function registerDrag(
  onMove: (ev: MouseEvent) => void,
  onUp: () => void
): void {
  if (activeDragCleanup) {
    activeDragCleanup();
    activeDragCleanup = null;
  }
  const cleanup = () => {
    window.removeEventListener('mousemove', onMove);
    window.removeEventListener('mouseup', handleUp);
    window.removeEventListener('blur', handleBlur);
    if (activeDragCleanup === cleanup) {
      activeDragCleanup = null;
    }
  };
  const handleUp = () => {
    cleanup();
    onUp();
  };
  const handleBlur = () => {
    cleanup();
    renderRuler();
  };
  activeDragCleanup = cleanup;
  window.addEventListener('mousemove', onMove);
  window.addEventListener('mouseup', handleUp);
  window.addEventListener('blur', handleBlur);
}

// ---------------------------------------------------------------------------
// Rendering
// ---------------------------------------------------------------------------

function renderRuler(): void {
  const container = state.container;
  if (!container) return;
  if (activeDragCleanup) {
    activeDragCleanup();
    activeDragCleanup = null;
  }

  if (!state.visible) {
    if (lastRenderKey === 'hidden') return;
    lastRenderKey = 'hidden';
    container.hidden = true;
    container.style.display = 'none';
    return;
  }

  const renderKey = [
    state.pageWidthPx,
    state.leftMarginPx,
    state.rightMarginPx,
    state.leftIndentPx,
    state.firstLineIndentPx,
    state.tabStops.join(','),
  ].join('|');
  if (renderKey === lastRenderKey && container.childElementCount > 0) {
    return;
  }
  lastRenderKey = renderKey;

  container.hidden = false;
  container.style.display = '';

  const { pageWidthPx, leftMarginPx, rightMarginPx, leftIndentPx, firstLineIndentPx, tabStops } = state;
  const rightEdgePx = pageWidthPx - rightMarginPx;
  const contentWidthPx = Math.max(48, rightEdgePx - leftMarginPx);

  container.style.width = `${pageWidthPx}px`;
  container.innerHTML = '';

  const track = document.createElement('div');
  track.className = 'ruler-track';
  track.style.width = `${pageWidthPx}px`;

  // Shaded margin regions
  const leftShade = document.createElement('div');
  leftShade.className = 'ruler-margin-shade left';
  leftShade.style.width = `${leftMarginPx}px`;

  const rightShade = document.createElement('div');
  rightShade.className = 'ruler-margin-shade right';
  rightShade.style.width = `${rightMarginPx}px`;

  track.appendChild(leftShade);
  track.appendChild(rightShade);

  // Calibrated inch ticks anchored at leftMarginPx (96px = 1in, 12px = 1/8in)
  const stepPx = PX_PER_INCH / 8; // 12px
  const startStep = -Math.floor(leftMarginPx / stepPx);
  const endStep = Math.floor((pageWidthPx - leftMarginPx) / stepPx);

  for (let s = startStep; s <= endStep; s += 1) {
    const x = Math.round(leftMarginPx + s * stepPx);
    if (x < 2 || x > pageWidthPx - 2) continue;

    const absStep = Math.abs(s);
    const isInch = absStep % 8 === 0;
    const isHalf = absStep % 4 === 0 && !isInch;
    const isQuarter = absStep % 2 === 0 && !isInch && !isHalf;

    const tick = document.createElement('div');
    tick.className = isInch
      ? 'ruler-tick major'
      : isHalf
        ? 'ruler-tick half'
        : isQuarter
          ? 'ruler-tick quarter'
          : 'ruler-tick minor';
    tick.style.left = `${x}px`;
    track.appendChild(tick);

    if (isInch && s !== 0) {
      const inchNum = Math.abs(s / 8);
      const label = document.createElement('span');
      label.className = 'ruler-number';
      label.textContent = String(inchNum);
      label.style.left = `${x}px`;
      track.appendChild(label);
    }
  }

  // Click track to add a tab stop
  track.addEventListener('mousedown', (ev: MouseEvent) => {
    const target = ev.target as HTMLElement | null;
    if (target?.closest('.ruler-handle, .ruler-tab-stop')) return;
    const rect = track.getBoundingClientRect();
    const clickX = ev.clientX - rect.left;
    if (clickX < leftMarginPx || clickX > rightEdgePx) return;
    const stopPx = Math.round(clickX - leftMarginPx);
    const nextStops = [...tabStops.filter((s) => Math.abs(s - stopPx) > 4), stopPx].sort((a, b) => a - b);
    state.tabStops = nextStops;
    renderRuler();
    state.callbacks?.onTabStopsChanged(nextStops);
  });

  // Tab stop markers
  for (let idx = 0; idx < tabStops.length; idx += 1) {
    const stopPx = tabStops[idx];
    const absX = clamp(leftMarginPx + stopPx, leftMarginPx, rightEdgePx);
    const tabEl = document.createElement('div');
    tabEl.className = 'ruler-tab-stop';
    tabEl.style.left = `${absX}px`;
    tabEl.title = `Tab stop (${roundInches(stopPx)} in) — drag to move or drag off to remove`;

    tabEl.addEventListener('mousedown', (ev: MouseEvent) => {
      ev.preventDefault();
      ev.stopPropagation();
      const rect = track.getBoundingClientRect();
      let currentStop = stopPx;
      let removed = false;

      const onMove = (moveEv: MouseEvent) => {
        const dy = Math.abs(moveEv.clientY - (rect.top + rect.height / 2));
        if (dy > 26) {
          removed = true;
          tabEl.classList.add('removing');
        } else {
          removed = false;
          tabEl.classList.remove('removing');
          const x = clamp(moveEv.clientX - rect.left, leftMarginPx, rightEdgePx);
          currentStop = Math.round(x - leftMarginPx);
          tabEl.style.left = `${Math.round(x)}px`;
        }
      };

      const onUp = () => {
        const remaining = tabStops.filter((_, i) => i !== idx);
        const nextStops = removed
          ? remaining
          : [...remaining.filter((s) => Math.abs(s - currentStop) > 4), currentStop].sort((a, b) => a - b);
        state.tabStops = nextStops;
        renderRuler();
        state.callbacks?.onTabStopsChanged(nextStops);
      };

      registerDrag(onMove, onUp);
    });

    track.appendChild(tabEl);
  }

  // Left Margin Handle
  const leftMarginHandle = document.createElement('div');
  leftMarginHandle.className = 'ruler-handle ruler-margin-handle left';
  leftMarginHandle.style.left = `${leftMarginPx}px`;
  leftMarginHandle.title = `Left Margin: ${roundInches(leftMarginPx)} in`;
  leftMarginHandle.addEventListener('mousedown', (ev: MouseEvent) => {
    ev.preventDefault();
    ev.stopPropagation();
    const rect = track.getBoundingClientRect();
    let newLeft = leftMarginPx;

    const onMove = (moveEv: MouseEvent) => {
      const rawX = moveEv.clientX - rect.left;
      newLeft = Math.round(clamp(rawX, 24, pageWidthPx - rightMarginPx - 96));
      leftMarginHandle.style.left = `${newLeft}px`;
      leftShade.style.width = `${newLeft}px`;
    };

    const onUp = () => {
      state.leftMarginPx = newLeft;
      renderRuler();
      state.callbacks?.onMarginsChanged(roundInches(newLeft), roundInches(state.rightMarginPx));
    };

    registerDrag(onMove, onUp);
  });
  track.appendChild(leftMarginHandle);

  // Right Margin Handle
  const rightMarginHandle = document.createElement('div');
  rightMarginHandle.className = 'ruler-handle ruler-margin-handle right';
  rightMarginHandle.style.left = `${rightEdgePx}px`;
  rightMarginHandle.title = `Right Margin: ${roundInches(rightMarginPx)} in`;
  rightMarginHandle.addEventListener('mousedown', (ev: MouseEvent) => {
    ev.preventDefault();
    ev.stopPropagation();
    const rect = track.getBoundingClientRect();
    let newRight = rightMarginPx;

    const onMove = (moveEv: MouseEvent) => {
      const rawX = clamp(moveEv.clientX - rect.left, leftMarginPx + 96, pageWidthPx - 24);
      newRight = Math.round(pageWidthPx - rawX);
      rightMarginHandle.style.left = `${Math.round(rawX)}px`;
      rightShade.style.width = `${newRight}px`;
    };

    const onUp = () => {
      state.rightMarginPx = newRight;
      renderRuler();
      state.callbacks?.onMarginsChanged(roundInches(state.leftMarginPx), roundInches(newRight));
    };

    registerDrag(onMove, onUp);
  });
  track.appendChild(rightMarginHandle);

  // First-Line Indent Triangle (top)
  const firstLineX = clamp(leftMarginPx + leftIndentPx + firstLineIndentPx, leftMarginPx, rightEdgePx - 24);
  const firstLineHandle = document.createElement('div');
  firstLineHandle.className = 'ruler-handle ruler-first-line-handle';
  firstLineHandle.style.left = `${firstLineX}px`;
  firstLineHandle.title = `First Line Indent: ${roundInches(firstLineIndentPx)} in`;
  firstLineHandle.addEventListener('mousedown', (ev: MouseEvent) => {
    ev.preventDefault();
    ev.stopPropagation();
    const rect = track.getBoundingClientRect();
    let newFirstLine = firstLineIndentPx;

    const onMove = (moveEv: MouseEvent) => {
      const x = clamp(moveEv.clientX - rect.left, leftMarginPx, rightEdgePx - 24);
      newFirstLine = Math.round(x - leftMarginPx - state.leftIndentPx);
      firstLineHandle.style.left = `${Math.round(x)}px`;
    };

    const onUp = () => {
      state.firstLineIndentPx = newFirstLine;
      renderRuler();
      state.callbacks?.onIndentsChanged(state.leftIndentPx, newFirstLine);
    };

    registerDrag(onMove, onUp);
  });
  track.appendChild(firstLineHandle);

  // Left Indent Triangle (bottom)
  const leftIndentX = clamp(leftMarginPx + leftIndentPx, leftMarginPx, rightEdgePx - 48);
  const leftIndentHandle = document.createElement('div');
  leftIndentHandle.className = 'ruler-handle ruler-left-indent-handle';
  leftIndentHandle.style.left = `${leftIndentX}px`;
  leftIndentHandle.title = `Left Indent: ${roundInches(leftIndentPx)} in`;
  leftIndentHandle.addEventListener('mousedown', (ev: MouseEvent) => {
    ev.preventDefault();
    ev.stopPropagation();
    const rect = track.getBoundingClientRect();
    let newLeftIndent = leftIndentPx;

    const onMove = (moveEv: MouseEvent) => {
      const x = clamp(moveEv.clientX - rect.left, leftMarginPx, leftMarginPx + contentWidthPx - 48);
      newLeftIndent = Math.round(x - leftMarginPx);
      leftIndentHandle.style.left = `${Math.round(x)}px`;
      const flX = clamp(leftMarginPx + newLeftIndent + state.firstLineIndentPx, leftMarginPx, rightEdgePx - 24);
      firstLineHandle.style.left = `${Math.round(flX)}px`;
    };

    const onUp = () => {
      state.leftIndentPx = newLeftIndent;
      state.firstLineIndentPx = clamp(state.firstLineIndentPx, -newLeftIndent, contentWidthPx - newLeftIndent - 24);
      renderRuler();
      state.callbacks?.onIndentsChanged(newLeftIndent, state.firstLineIndentPx);
    };

    registerDrag(onMove, onUp);
  });
  track.appendChild(leftIndentHandle);

  container.appendChild(track);
}

// ---------------------------------------------------------------------------
// Public API
// ---------------------------------------------------------------------------

export function initRuler(container: HTMLElement | null, callbacks: RulerCallbacks): void {
  state.container = container;
  state.callbacks = callbacks;
  renderRuler();
}

export function syncRuler(
  pageSetup: PageSetupLike,
  leftIndent = 0,
  firstLineIndent = 0,
  tabStops: number[] = []
): void {
  const metrics = computePageMetrics(pageSetup);
  state.pageWidthPx = metrics.pageWidthPx;
  state.leftMarginPx = metrics.leftMarginPx;
  state.rightMarginPx = metrics.rightMarginPx;
  state.leftIndentPx = Math.max(0, Math.round(Number(leftIndent) || 0));
  state.firstLineIndentPx = Math.round(Number(firstLineIndent) || 0);
  state.tabStops = Array.isArray(tabStops)
    ? tabStops.map((n) => Math.round(Number(n))).filter((n) => Number.isFinite(n) && n >= 0)
    : [];
  renderRuler();
}

export function setRulerVisible(visible: boolean): void {
  state.visible = Boolean(visible);
  renderRuler();
}
