/**
 * Timers that keep their pace when the tab is hidden, minimised or the remote desktop session
 * is disconnected. Browsers slow page timers in background tabs to about once a minute; timers
 * in a worker are not slowed. Every wait is also scheduled with a normal timer, so if the worker
 * cannot start (blocked by the page's security policy) nothing ever waits forever.
 */

let worker: Worker | null | undefined;
let seq = 0;
const pending: { [id: number]: () => void } = {};

function getWorker(): Worker | null {
  if (worker !== undefined) {
    return worker;
  }
  worker = null;
  try {
    if (typeof Worker === 'undefined' || typeof Blob === 'undefined' || typeof URL === 'undefined' || !URL.createObjectURL) {
      return null;
    }
    const src = 'onmessage=function(e){var d=e.data;setTimeout(function(){postMessage(d.id)},d.ms)}';
    const w = new Worker(URL.createObjectURL(new Blob([src], { type: 'text/javascript' })));
    w.onmessage = (e: MessageEvent) => {
      const fn = pending[e.data as number];
      if (fn) {
        fn();
      }
    };
    w.onerror = () => {
      worker = null;
    };
    worker = w;
  } catch {
    worker = null;
  }
  return worker;
}

/** Runs `fn` after `ms` (once). Returns a cancel function. */
export function later(fn: () => void, ms: number): () => void {
  const id = ++seq;
  let done = false;
  const fire = (): void => {
    if (done) {
      return;
    }
    done = true;
    delete pending[id];
    clearTimeout(t);
    fn();
  };
  pending[id] = fire;
  const t = setTimeout(fire, ms);
  const w = getWorker();
  if (w) {
    try {
      w.postMessage({ id, ms });
    } catch {
      /* the normal timer still fires */
    }
  }
  return () => {
    done = true;
    delete pending[id];
    clearTimeout(t);
  };
}

export function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => {
    later(resolve, ms);
  });
}

/**
 * Holds a Web Lock while `work` runs: browsers do not freeze or put to sleep a tab that holds
 * one, so a long scan keeps going in the background. Without Web Locks it just runs.
 */
export function keepAwake<T>(name: string, work: () => Promise<T>): Promise<T> {
  const locks = typeof navigator !== 'undefined' ? (navigator as unknown as { locks?: { request: (n: string, cb: () => Promise<T>) => Promise<T> } }).locks : undefined;
  if (!locks || typeof locks.request !== 'function') {
    return work();
  }
  try {
    return locks.request(`spAdminCenter:${name}`, work);
  } catch {
    return work();
  }
}
