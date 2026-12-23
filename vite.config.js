import { defineConfig } from 'vite';

export default defineConfig({
  base: './',
  optimizeDeps: {
    include: ['jszip']
  },
  server: {
    host: '127.0.0.1',
    port: 5173,
    strictPort: true
  },
  build: {
    target: 'chrome130',
    outDir: 'dist',
    emptyOutDir: true,
    chunkSizeWarningLimit: 1600
  }
});
