// Hands the heavy work to a Web Worker, so the page keeps responding. Files are read there and never leave the browser.

/** The user changed something or pressed Reset while the work was running. */
export class CancelledError extends Error {}

export function createClient() {
  let worker = null;
  let ready = false;
  let local = null; // used only when this browser can't start a worker
  let job = null;
  let used = false; // a worker that has done nothing holds no data and can stay
  let lastId = 0;

  const settle = (action, value) => {
    const { [action]: finish } = job;
    job = null;
    finish(value);
  };

  const runLocally = async (current) => {
    try {
      local ??= (await import('./engine.js')).createEngine();
      const result = await local[current.task](current.payload, current.onProgress);
      if (job === current) settle('resolve', result);
    } catch (error) {
      if (job === current) settle('reject', error);
    }
  };

  const stopWorker = () => {
    if (worker) worker.terminate();
    worker = null;
    ready = false;
  };

  const startWorker = () => {
    if (worker || local) return;
    try {
      worker = new Worker(new URL('./attendance.worker.js', import.meta.url), { type: 'module' });
    } catch {
      return;
    }
    worker.onmessage = ({ data }) => {
      if (data.ready) ready = true;
      else if (!job || data.id !== job.id) return;
      else if (data.progress) job.onProgress(data.progress);
      else if ('error' in data) settle('reject', new Error(data.error));
      else settle('resolve', data.result);
    };
    worker.onerror = (event) => {
      event.preventDefault();
      const neverStarted = !ready;
      stopWorker();
      if (!job) return;
      if (neverStarted) runLocally(job);
      else settle('reject', new Error('The browser stopped the work, usually because it ran out of memory. Close other tabs or use fewer files.'));
    };
  };

  const run = (task, payload, onProgress = () => {}) =>
    new Promise((resolve, reject) => {
      job = { id: (lastId += 1), task, payload, onProgress, resolve, reject };
      used = true;
      startWorker();
      if (worker) worker.postMessage({ id: job.id, task, payload });
      else runLocally(job);
    });

  return {
    /** Starts the worker ahead of time, so Extract doesn't have to wait for it. */
    warmUp: startWorker,
    extract: (payload, onProgress) => run('extract', payload, onProgress),
    exportFile: (onProgress) => run('exportFile', null, onProgress),
    /** Stops any running work and drops every name, ID and email held for the report. */
    clear() {
      if (!used) return;
      used = false;
      stopWorker();
      local = null;
      if (job) settle('reject', new CancelledError());
    },
  };
}
