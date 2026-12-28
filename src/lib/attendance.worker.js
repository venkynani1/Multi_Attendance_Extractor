import { createEngine } from './engine.js';

const engine = createEngine();

self.onmessage = async ({ data: { id, task, payload } }) => {
  try {
    const result = await engine[task](payload, (progress) => self.postMessage({ id, progress }));
    self.postMessage({ id, result });
  } catch (error) {
    self.postMessage({ id, error: error?.message || '' });
  }
};
self.postMessage({ ready: true });
