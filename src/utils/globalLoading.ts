// Global Radar Loading Manager — coordinates all app-wide loading, upload, export, sync, and calculation tasks.

export interface GlobalLoadingSnapshot {
  open: boolean;
  title: string;
  percent: number;
  activeCount: number;
}

interface LoadingTask {
  id: number;
  title: string;
  percent: number;
  manualProgress: boolean;
  startedAt: number;
}

type Listener = (snapshot: GlobalLoadingSnapshot) => void;

let nextTaskId = 1;
const tasks = new Map<number, LoadingTask>();
const listeners = new Set<Listener>();

let visible = false;
let currentTitle = 'Memproses Data...';
let currentPercent = 0;
let trickleTimer: ReturnType<typeof setInterval> | null = null;
let closeTimer: ReturnType<typeof setTimeout> | null = null;

function emit() {
  const snap: GlobalLoadingSnapshot = {
    open: visible,
    title: currentTitle,
    percent: Math.min(100, Math.max(0, Math.round(currentPercent))),
    activeCount: tasks.size,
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
  let latestTask: LoadingTask | null = null;
  let sumPct = 0;
  tasks.forEach((t) => {
    sumPct += t.percent;
    if (!latestTask || t.startedAt >= latestTask.startedAt) {
      latestTask = t;
    }
  });
  if (latestTask) {
    currentTitle = (latestTask as LoadingTask).title;
  }
  const avg = sumPct / tasks.size;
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
  getSnapshot(): GlobalLoadingSnapshot {
    return {
      open: visible,
      title: currentTitle,
      percent: Math.min(100, Math.max(0, Math.round(currentPercent))),
      activeCount: tasks.size,
    };
  },

  subscribe(listener: Listener): () => void {
    listeners.add(listener);
    listener(this.getSnapshot());
    return () => {
      listeners.delete(listener);
    };
  },

  start(title = 'Memproses Data...', initialPercent = 10): number {
    clearCloseTimer();
    const id = nextTaskId++;
    const safeTitle = title.trim() || 'Memproses Data...';
    const safePct = Math.min(92, Math.max(4, initialPercent));
    if (tasks.size === 0) {
      currentPercent = safePct;
    }
    tasks.set(id, {
      id,
      title: safeTitle,
      percent: safePct,
      manualProgress: false,
      startedAt: Date.now(),
    });
    visible = true;
    currentTitle = safeTitle;
    computeAggregateState();
    ensureTrickle();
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
    tasks.delete(id);

    if (tasks.size > 0) {
      computeAggregateState();
      emit();
      return;
    }

    stopTrickle();
    currentPercent = 100;
    emit();

    clearCloseTimer();
    closeTimer = setTimeout(() => {
      if (tasks.size === 0) {
        visible = false;
        currentPercent = 0;
        emit();
      }
    }, 200);
  },

  async track<T>(
    title: string,
    fn: (setProgress: (pct: number) => void) => Promise<T>,
    options?: { delayMs?: number }
  ): Promise<T> {
    const delayMs = options?.delayMs ?? 0;
    let taskId: number | null = null;
    let delayTimer: ReturnType<typeof setTimeout> | null = null;

    if (delayMs > 0) {
      delayTimer = setTimeout(() => {
        taskId = globalLoading.start(title);
      }, delayMs);
    } else {
      taskId = globalLoading.start(title);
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
