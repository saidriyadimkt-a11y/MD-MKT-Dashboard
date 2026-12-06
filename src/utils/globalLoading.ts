// Global Radar Loading Manager — coordinates all app-wide loading, upload, export, sync, and calculation tasks.
// Enforces click-only foreground loading so passive/background data refreshes NEVER interrupt the user while viewing data.

export type GlobalLoaderMode = 'click-only' | 'background';

export interface GlobalLoadingStartOptions {
  /** Force task to run silently in the background without opening the full-screen modal */
  background?: boolean;
  /** Force foreground display (unless user globally chose 'background' mode) */
  forceForeground?: boolean;
}

export interface GlobalLoadingSnapshot {
  /** True ONLY when a user-triggered foreground task should display the full-screen Radar modal */
  open: boolean;
  /** True when a user-triggered task is running minimized / in background mode (shows subtle corner pill) */
  showBackgroundPill: boolean;
  title: string;
  percent: number;
  activeCount: number;
  mode: GlobalLoaderMode;
}

interface LoadingTask {
  id: number;
  title: string;
  percent: number;
  manualProgress: boolean;
  startedAt: number;
  /** Whether this task was triggered immediately after an explicit user click/key/input action */
  userTriggered: boolean;
  /** Whether this task is currently displayed as the blocking foreground modal */
  foreground: boolean;
}

type Listener = (snapshot: GlobalLoadingSnapshot) => void;

const LOADER_MODE_STORAGE_KEY = 'mdmkt_loader_mode_v1';
const USER_ACTION_WINDOW_MS = 2200;

function readPersistedLoaderMode(): GlobalLoaderMode {
  if (typeof window === 'undefined') return 'click-only';
  try {
    const raw = window.localStorage.getItem(LOADER_MODE_STORAGE_KEY);
    if (raw === 'background' || raw === 'click-only') return raw;
  } catch {
    // Ignore storage read errors
  }
  return 'click-only';
}

function writePersistedLoaderMode(mode: GlobalLoaderMode): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.setItem(LOADER_MODE_STORAGE_KEY, mode);
  } catch {
    // Ignore storage write errors
  }
}

let nextTaskId = 1;
const tasks = new Map<number, LoadingTask>();
const listeners = new Set<Listener>();

let loaderMode: GlobalLoaderMode = readPersistedLoaderMode();
let lastUserActionAt = 0;
let userActionListenersAttached = false;

let visible = false;
let pillVisible = false;
let currentTitle = 'Memproses Data...';
let currentPercent = 0;
let trickleTimer: ReturnType<typeof setInterval> | null = null;
let closeTimer: ReturnType<typeof setTimeout> | null = null;

function attachUserInteractionTrackers() {
  if (userActionListenersAttached || typeof document === 'undefined') return;
  userActionListenersAttached = true;

  const markUserAction = (ev: Event) => {
    // Only trust genuine user input events (not programmatic synthetic dispatches)
    if (ev.isTrusted === false) return;
    lastUserActionAt = Date.now();
  };

  document.addEventListener('pointerdown', markUserAction, { capture: true, passive: true });
  document.addEventListener('click', markUserAction, { capture: true, passive: true });
  document.addEventListener('keydown', markUserAction, { capture: true, passive: true });
  document.addEventListener('change', markUserAction, { capture: true, passive: true });
  document.addEventListener('submit', markUserAction, { capture: true, passive: true });
}

attachUserInteractionTrackers();

function isWithinRecentUserAction(): boolean {
  if (lastUserActionAt <= 0) return false;
  return Date.now() - lastUserActionAt <= USER_ACTION_WINDOW_MS;
}

function emit() {
  const snap: GlobalLoadingSnapshot = {
    open: visible,
    showBackgroundPill: !visible && pillVisible,
    title: currentTitle,
    percent: Math.min(100, Math.max(0, Math.round(currentPercent))),
    activeCount: tasks.size,
    mode: loaderMode,
  };
  listeners.forEach((fn) => fn(snap));
}

function stopTrickle() {
  if (trickleTimer !== null) {
    clearInterval(trickleTimer);
    trickleTimer = null;
  }
}

function clearCloseTimer() {
  if (closeTimer !== null) {
    clearTimeout(closeTimer);
    closeTimer = null;
  }
}

function computeAggregateState() {
  if (tasks.size === 0) return;

  let hasForeground = false;
  let hasUserBackground = false;
  let latestForeground: LoadingTask | null = null;
  let latestUserTask: LoadingTask | null = null;
  let latestAny: LoadingTask | null = null;

  let fgSum = 0;
  let fgCount = 0;
  let allSum = 0;

  tasks.forEach((t) => {
    allSum += t.percent;
    if (!latestAny || t.startedAt >= latestAny.startedAt) {
      latestAny = t;
    }
    if (t.userTriggered) {
      if (!latestUserTask || t.startedAt >= latestUserTask.startedAt) {
        latestUserTask = t;
      }
    }
    if (t.foreground && loaderMode !== 'background') {
      hasForeground = true;
      fgSum += t.percent;
      fgCount += 1;
      if (!latestForeground || t.startedAt >= latestForeground.startedAt) {
        latestForeground = t;
      }
    } else if (t.userTriggered) {
      hasUserBackground = true;
    }
  });

  visible = hasForeground;
  pillVisible = !hasForeground && hasUserBackground;

  const chosen = latestForeground ?? latestUserTask ?? latestAny;
  if (chosen) {
    currentTitle = (chosen as LoadingTask).title;
  }
  const avg = fgCount > 0 ? fgSum / fgCount : allSum / tasks.size;
  currentPercent = Math.max(currentPercent, Math.min(96, avg));
}

function ensureTrickle() {
  if (trickleTimer !== null) return;
  trickleTimer = setInterval(() => {
    if (tasks.size === 0) {
      stopTrickle();
      return;
    }
    let changed = false;
    tasks.forEach((t) => {
      if (!t.manualProgress && t.percent < 88) {
        const remaining = 90 - t.percent;
        const step = Math.max(1.2, remaining * 0.14);
        t.percent = Math.min(88, t.percent + step);
        changed = true;
      }
    });
    if (changed) {
      computeAggregateState();
      emit();
    }
  }, 160);
}

export const globalLoading = {
  getMode(): GlobalLoaderMode {
    return loaderMode;
  },

  setMode(nextMode: GlobalLoaderMode): void {
    loaderMode = nextMode;
    writePersistedLoaderMode(nextMode);
    if (nextMode === 'background') {
      tasks.forEach((t) => {
        t.foreground = false;
      });
    }
    if (tasks.size > 0) {
      computeAggregateState();
    } else {
      visible = false;
      pillVisible = false;
    }
    emit();
  },

  /** Immediately hide the full-screen modal while keeping active tasks running smoothly in the background */
  minimizeCurrent(): void {
    tasks.forEach((t) => {
      t.foreground = false;
    });
    visible = false;
    if (tasks.size > 0) {
      computeAggregateState();
    } else {
      pillVisible = false;
    }
    emit();
  },

  /** Explicitly mark a user click/action if triggered programmatically from a user handler */
  markUserAction(): void {
    lastUserActionAt = Date.now();
  },

  getSnapshot(): GlobalLoadingSnapshot {
    return {
      open: visible,
      showBackgroundPill: !visible && pillVisible,
      title: currentTitle,
      percent: Math.min(100, Math.max(0, Math.round(currentPercent))),
      activeCount: tasks.size,
      mode: loaderMode,
    };
  },

  subscribe(listener: Listener): () => void {
    listeners.add(listener);
    listener(this.getSnapshot());
    return () => {
      listeners.delete(listener);
    };
  },

  start(
    title = 'Memproses Data...',
    initialPercent = 10,
    options?: GlobalLoadingStartOptions
  ): number {
    attachUserInteractionTrackers();
    clearCloseTimer();

    const id = nextTaskId++;
    const safeTitle = title.trim() || 'Memproses Data...';
    const safePct = Math.min(92, Math.max(4, initialPercent));

    const explicitBg = Boolean(options?.background);
    const recentClick = isWithinRecentUserAction();
    const userTriggered = !explicitBg && (Boolean(options?.forceForeground) || recentClick);
    const foreground = userTriggered && loaderMode !== 'background';

    if (tasks.size === 0) {
      currentPercent = safePct;
    }

    tasks.set(id, {
      id,
      title: safeTitle,
      percent: safePct,
      manualProgress: false,
      startedAt: Date.now(),
      userTriggered,
      foreground,
    });

    computeAggregateState();
    if (visible || pillVisible) {
      ensureTrickle();
    }
    emit();
    return id;
  },

  setProgress(id: number, percent: number, title?: string): void {
    const task = tasks.get(id);
    if (!task) return;
    task.manualProgress = true;
    task.percent = Math.min(99, Math.max(task.percent, percent));
    if (title && title.trim()) {
      task.title = title.trim();
    }
    computeAggregateState();
    emit();
  },

  finish(id: number): void {
    if (!tasks.has(id)) return;
    const hadVisibleUi = visible || pillVisible;
    tasks.delete(id);

    if (tasks.size > 0) {
      computeAggregateState();
      emit();
      return;
    }

    stopTrickle();
    if (!hadVisibleUi) {
      visible = false;
      pillVisible = false;
      currentPercent = 0;
      emit();
      return;
    }

    currentPercent = 100;
    emit();

    clearCloseTimer();
    closeTimer = setTimeout(() => {
      if (tasks.size === 0) {
        visible = false;
        pillVisible = false;
        currentPercent = 0;
        emit();
      }
    }, 180);
  },

  async track<T>(
    title: string,
    fn: (setProgress: (pct: number) => void) => Promise<T>,
    options?: { delayMs?: number; background?: boolean; forceForeground?: boolean }
  ): Promise<T> {
    const delayMs = options?.delayMs ?? 0;
    const startOpts: GlobalLoadingStartOptions = {
      background: options?.background,
      forceForeground: options?.forceForeground,
    };
    let taskId: number | null = null;
    let delayTimer: ReturnType<typeof setTimeout> | null = null;

    if (delayMs > 0) {
      // Snapshot recent user action at call time so delayed starts still honor the originating click
      const clickedNow = !startOpts.background && (Boolean(startOpts.forceForeground) || isWithinRecentUserAction());
      delayTimer = setTimeout(() => {
        taskId = globalLoading.start(title, 10, {
          background: startOpts.background || !clickedNow,
          forceForeground: clickedNow && !startOpts.background,
        });
      }, delayMs);
    } else {
      taskId = globalLoading.start(title, 10, startOpts);
    }

    try {
      return await fn((pct) => {
        if (taskId !== null) {
          globalLoading.setProgress(taskId, pct);
        }
      });
    } finally {
      if (delayTimer !== null) clearTimeout(delayTimer);
      if (taskId !== null) globalLoading.finish(taskId);
    }
  },
};
