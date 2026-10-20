import { build } from 'esbuild';
import { cpSync, mkdirSync, rmSync, copyFileSync } from 'node:fs';

const pdf = 'node_modules/pdfjs-dist';

rmSync('dist', { recursive: true, force: true });
mkdirSync('dist/vendor', { recursive: true });

await build({
  entryPoints: ['src/main.js'],
  bundle: true,
  minify: true,
  format: 'iife',
  target: 'es2020',
  outfile: 'dist/app.js',
  loader: { '.css': 'text' },
  logLevel: 'info',
});

copyFileSync('index.html', 'dist/index.html');

// pdf.js は実行時に動的 import / Worker で読み込む（バンドルしない）
copyFileSync(`${pdf}/build/pdf.min.mjs`, 'dist/vendor/pdf.min.mjs');
copyFileSync(`${pdf}/build/pdf.worker.min.mjs`, 'dist/vendor/pdf.worker.min.mjs');
for (const d of ['cmaps', 'standard_fonts', 'wasm', 'iccs']) {
  cpSync(`${pdf}/${d}`, `dist/vendor/${d}`, { recursive: true });
}
console.log('built -> dist/');
