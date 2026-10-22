import * as XLSX from 'xlsx';
import mammoth from 'mammoth/mammoth.browser.js';
import { t } from './i18n.js';

export function detectKind(name) {
  const ext = name.toLowerCase().split('.').pop();
  if (['xlsx', 'xlsm', 'xls', 'csv'].includes(ext)) return 'excel';
  if (ext === 'docx') return 'word';
  if (ext === 'pdf') return 'pdf';
  return null;
}

const MAX_CELLS = 5_000_000;
const MAX_FILE_BYTES = 50 * 1048576;

// ---- Excel: { sheets: [{ name, rows: [[{v, f}]] }] } ----
export function extractExcel(buf) {
  const wb = XLSX.read(buf, { type: 'array', cellFormula: true, cellDates: true });
  const sheets = wb.SheetNames.map((name) => {
    const ws = wb.Sheets[name];
    let maxR = -1;
    let maxC = -1;
    for (const key of Object.keys(ws)) {
      if (key[0] === '!') continue;
      const { r, c } = XLSX.utils.decode_cell(key);
      if (r > maxR) maxR = r;
      if (c > maxC) maxC = c;
    }
    if ((maxR + 1) * (maxC + 1) > MAX_CELLS) {
      throw new Error(t('sheetTooBig', { name, rows: maxR + 1, cols: maxC + 1 }));
    }
    const rows = [];
    for (let r = 0; r <= maxR; r++) {
      const row = [];
      for (let c = 0; c <= maxC; c++) {
        const cell = ws[XLSX.utils.encode_cell({ r, c })];
        row.push(cell ? { v: cell.w ?? (cell.v == null ? '' : String(cell.v)), f: cell.f || '' } : { v: '', f: '' });
      }
      rows.push(row);
    }
    return { name, rows };
  });
  return { kind: 'excel', sheets };
}

// ---- Word: { lines: [{ text, tag }] } ----
export async function extractWord(buf) {
  const { value: html } = await mammoth.convertToHtml(
    { arrayBuffer: buf },
    { convertImage: mammoth.images.imgElement(() => Promise.resolve({ src: '' })) },
  );
  const doc = new DOMParser().parseFromString(html, 'text/html');
  const lines = [];
  const clean = (s) => s.replace(/\s+/g, ' ').trim();

  const walk = (parent, depth) => {
    for (const el of parent.children) {
      const tag = el.tagName.toLowerCase();
      if (tag === 'ul' || tag === 'ol') {
        walk(el, depth + 1);
      } else if (tag === 'li') {
        const own = el.cloneNode(true);
        own.querySelectorAll('ul,ol').forEach((n) => n.remove());
        const t = clean(own.textContent);
        if (t) lines.push({ text: `${'　'.repeat(Math.max(0, depth - 1))}・${t}`, tag: 'li' });
        walk(el, depth);
      } else if (tag === 'table') {
        for (const tr of el.querySelectorAll('tr')) {
          const cells = [...tr.children].map((td) => clean(td.textContent));
          if (cells.some(Boolean)) lines.push({ text: cells.join(' │ '), tag: 'tr' });
        }
      } else {
        const t = clean(el.textContent);
        if (t) lines.push({ text: t, tag: /^h[1-6]$/.test(tag) ? 'h' : 'p' });
      }
    }
  };
  walk(doc.body, 0);
  return { kind: 'word', lines };
}

// ---- PDF: { lines: [{ text, page }] } ----
const isCJK = (ch) => /[　-ヿ㐀-鿿＀-￯]/.test(ch || '');

export async function extractPdf(buf) {
  if (location.protocol === 'file:') {
    throw new Error(t('pdfNeedsHttp'));
  }
  const base = new URL('./vendor/', location.href).href;
  const pdfjs = await import(/* @vite-ignore */ base + 'pdf.min.mjs');
  pdfjs.GlobalWorkerOptions.workerSrc = base + 'pdf.worker.min.mjs';
  const task = pdfjs.getDocument({
    data: new Uint8Array(buf),
    cMapUrl: base + 'cmaps/',
    cMapPacked: true,
    standardFontDataUrl: base + 'standard_fonts/',
    wasmUrl: base + 'wasm/',
    iccUrl: base + 'iccs/',
    isEvalSupported: false,
  });
  const pdf = await task.promise;
  const lines = [];
  let chars = 0;
  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    const { items } = await page.getTextContent();
    let cur = null;
    const flush = () => {
      if (cur && cur.text.trim()) {
        lines.push({ text: cur.text.replace(/\s+/g, ' ').trim(), page: p });
        chars += cur.text.length;
      }
      cur = null;
    };
    for (const it of items) {
      if (!('str' in it)) continue;
      const x = it.transform[4];
      const y = it.transform[5];
      const h = it.height || Math.abs(it.transform[3]) || 10;
      if (cur && Math.abs(y - cur.y) > Math.max(2, h * 0.5)) flush();
      if (!cur) {
        cur = { y, text: '', endX: x };
      }
      const gap = x - cur.endX;
      const prev = cur.text.slice(-1);
      if (cur.text && gap > h * 0.25 && !/\s$/.test(cur.text) && !(isCJK(prev) || isCJK(it.str[0]))) cur.text += ' ';
      cur.text += it.str;
      cur.endX = x + (it.width || 0);
      cur.y = y;
      if (it.hasEOL) flush();
    }
    flush();
    page.cleanup();
  }
  const pages = pdf.numPages;
  await task.destroy();
  return { kind: 'pdf', lines, pages, scanned: chars === 0 };
}

export async function extract(file) {
  const kind = detectKind(file.name);
  if (!kind) throw new Error(t('unsupported'));
  if (file.size > MAX_FILE_BYTES) throw new Error(t('fileTooBig', { mb: MAX_FILE_BYTES / 1048576 }));
  const buf = await file.arrayBuffer();
  if (kind === 'excel') return extractExcel(buf);
  if (kind === 'word') return extractWord(buf);
  return extractPdf(buf);
}
