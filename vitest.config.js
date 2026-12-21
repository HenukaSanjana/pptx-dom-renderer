import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    // The renderer needs a browser (DOMParser, document). jsdom is a pretend
    // browser that runs inside Node, so the tests can use those too.
    environment: 'jsdom',
    include: ['test/**/*.test.js'],
  },
});
