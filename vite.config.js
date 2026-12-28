import { defineConfig } from 'vite';
import vue from '@vitejs/plugin-vue';

export default defineConfig({
  plugins: [vue()],
  worker: { format: 'es' }, // lets the worker fetch the Excel library only when it's needed
  build: {
    modulePreload: { polyfill: false }, // Edge and Chrome don't need it
    chunkSizeWarningLimit: 1000, // the Excel library is one large file, loaded on demand
  },
});
