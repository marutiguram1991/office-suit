import { defineConfig } from 'vite';
import { readFileSync } from 'node:fs';
const pkg = JSON.parse(readFileSync(new URL('./package.json', import.meta.url), 'utf8'));
export default defineConfig({
  base: './',
  define: { __APP_VERSION__: JSON.stringify(pkg.version) },
  build: {
    target: 'es2020', chunkSizeWarningLimit: 3000, assetsInlineLimit: 0,
    // Libraries get their own chunks so their file names stay the same between releases:
    // an in-app update then only downloads the app code that changed.
    rollupOptions: { output: { manualChunks(id) {
      const m = id.match(/node_modules\/((?:@[^/]+\/)?[^/]+)/);
      if (!m) return;
      const name = m[1];
      if (name.startsWith('@capacitor')) return 'lib-capacitor';
      return 'lib-' + name.replace('@', '').replace('/', '-');
    } } },
  },
  optimizeDeps: { include: ['pdfjs-dist/legacy/build/pdf.mjs'] },
});
