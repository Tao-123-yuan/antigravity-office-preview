import { defineConfig } from 'vite';
import { viteSingleFile } from 'vite-plugin-singlefile';
import path from 'node:path';

const pluginOutDir =
  process.env.OFFICE_PREVIEW_OUT_DIR ||
  path.resolve(import.meta.dirname, '..', 'app');

export default defineConfig({
  plugins: [viteSingleFile()],
  build: {
    outDir: pluginOutDir,
    emptyOutDir: true,
    target: 'es2022',
    assetsInlineLimit: 100000000,
    cssCodeSplit: false,
    rollupOptions: {
      input: path.resolve(import.meta.dirname, 'index.html'),
    },
  },
});
