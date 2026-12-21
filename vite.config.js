import { defineConfig } from 'vite';

// Vite serves the project to a real browser for the screenshot tests
// (test/visual/). It turns `import JSZip from 'jszip'` into something the
// browser can load.
export default defineConfig({
  optimizeDeps: {
    // Prepare JSZip up front, so the page never reloads in the middle of a test.
    include: ['jszip'],
  },
});
