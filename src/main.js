import css from './style.css';
import { extract } from './extract.js';
import { t, lang } from './i18n.js';
import { diffLines, diffWorkbooks, inlineDiff, makeNorm } from './diff.js';

document.documentElement.lang = lang;
const style = document.createElement('style');
style.textContent = css;
document.head.append(style);

// ---- DOM helper（ユーザー文書の内容は必ず textContent 経由で入れる）----
function h(tag, attrs, ...kids) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs || {})) {
    if (k === 'class') el.className = v;
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (v !== false && v != null) el.setAttribute(k, v === true ? '' : v);
  }
  for (const kid of kids.flat()) if (kid != null) el.append(kid);
  return el;
}

const state = {
  A: null, // { file, data, error, loading }
  B: null,
  opts: { ignoreSpace: false, ignoreCase: false, ignoreWidth: true, compareFormula: true, collapse: true },
  mode: 'side',
  sheet: 0,
  token: 0,
};
const CONTEXT = 3;
const KIND_LABEL = { excel: 'Excel', word: 'Word', pdf: 'PDF' };

const app = document.getElementById('app');
const wrap = h('div', { class: 'wrap' });
app.append(wrap);

const dropsEl = h('div', { class: 'drops' });
const optsEl = h('div', { class: 'opts' });
const resultEl = h('div', { id: 'result' });
wrap.append(
  h('header', null, h('h1', null, 'DocDiff'), h('p', null, t('subtitle'))),
  dropsEl,
  optsEl,
  resultEl,
  h('footer', null, t('footer')),
);

// ---- ファイル選択 ----
function fmtSize(n) {
  return n > 1048576 ? `${(n / 1048576).toFixed(1)} MB` : `${Math.max(1, Math.round(n / 1024))} KB`;
}

function dropZone(slot, role) {
  const s = state[slot];
  const input = h('input', { type: 'file', accept: '.xlsx,.xlsm,.xls,.csv,.docx,.pdf' });
  const zone = h(
    'label',
    { class: `drop${s?.error ? ' err' : ''}` },
    h('span', { class: 'role' }, role),
    s ? h('span', { class: 'fname' }, s.file.name) : h('span', { class: 'meta' }, t('dropHint')),
    s && h('span', { class: 'meta' }, s.loading ? t('loading') : s.data ? `${KIND_LABEL[s.data.kind]} · ${fmtSize(s.file.size)}` : fmtSize(s.file.size)),
    s?.error && h('span', { class: 'errmsg' }, s.error),
    input,
  );
  input.addEventListener('change', () => input.files[0] && load(slot, input.files[0]));
  zone.addEventListener('dragover', (e) => { e.preventDefault(); zone.classList.add('over'); });
  zone.addEventListener('dragleave', () => zone.classList.remove('over'));
  zone.addEventListener('drop', (e) => {
    e.preventDefault();
    zone.classList.remove('over');
    if (e.dataTransfer.files[0]) load(slot, e.dataTransfer.files[0]);
  });
  return zone;
}

function renderDrops() {
  dropsEl.replaceChildren(
    dropZone('A', t('roleA')),
    h('button', { class: 'swap', title: t('swap'), onclick: () => { [state.A, state.B] = [state.B, state.A]; renderDrops(); compare(); } }, '⇄'),
    dropZone('B', t('roleB')),
  );
}

async function load(slot, file) {
  const mine = { file, data: null, error: null, loading: true };
  state[slot] = mine;
  renderDrops();
  try {
    mine.data = await extract(file);
  } catch (e) {
    mine.error = e.message || String(e);
  }
  mine.loading = false;
  renderDrops();
  compare();
}

// ---- オプション ----
function renderOpts() {
  const cb = (key, label) =>
    h('label', null, h('input', { type: 'checkbox', checked: state.opts[key], onchange: (e) => { state.opts[key] = e.target.checked; compare(); } }), label);
  optsEl.replaceChildren(
    cb('ignoreSpace', t('ignoreSpace')),
    cb('ignoreCase', t('ignoreCase')),
    cb('ignoreWidth', t('ignoreWidth')),
    cb('compareFormula', t('compareFormula')),
    cb('collapse', t('collapse')),
    h('span', { class: 'sep' }),
    h('button', { id: 'export', disabled: true, onclick: exportHtml }, t('saveHtml')),
  );
}

// ---- 比較 ----
let current = null; // { A, B, kind, text?, sheets? }

async function compare() {
  const { A, B } = state;
  current = null;
  if (document.getElementById('export')) document.getElementById('export').disabled = true;
  if (!A || !B || A.loading || B.loading) {
    resultEl.replaceChildren(h('div', { class: 'status' }, t('pickBoth')));
    return;
  }
  if (A.error || B.error) {
    resultEl.replaceChildren(h('div', { class: 'status' }, t('loadFailed')));
    return;
  }
  const ka = A.data.kind;
  const kb = B.data.kind;
  if ((ka === 'excel') !== (kb === 'excel')) {
    resultEl.replaceChildren(h('div', { class: 'status' }, t('incompatible', { a: KIND_LABEL[ka], b: KIND_LABEL[kb] })));
    return;
  }
  const token = ++state.token;
  resultEl.replaceChildren(h('div', { class: 'status' }, t('comparing')));
  await new Promise((r) => setTimeout(r, 15));
  if (token !== state.token) return;
  try {
    if (ka === 'excel') {
      current = { kind: 'excel', sheets: diffWorkbooks(A.data, B.data, state.opts) };
      if (state.sheet >= current.sheets.length) state.sheet = 0;
    } else {
      current = { kind: 'text', ...diffLines(A.data.lines, B.data.lines, state.opts) };
    }
  } catch (e) {
    resultEl.replaceChildren(h('div', { class: 'status' }, t('compareFailed', { msg: e.message })));
    return;
  }
  renderResult();
  document.getElementById('export').disabled = false;
}

// ---- 表示 ----
const chip = (cls, text) => h('span', { class: `chip ${cls}` }, text);

function renderResult() {
  if (!current) return;
  const out = [];
  for (const side of [state.A, state.B]) {
    if (side.data.scanned) out.push(h('div', { class: 'warn' }, t('scanned', { name: side.file.name })));
  }
  out.push(current.kind === 'excel' ? renderExcel() : renderText());
  resultEl.replaceChildren(...out);
}

function navButtons(container) {
  const marks = () => {
    const rows = [...container.querySelectorAll('tr[data-chg]')];
    return rows.filter((r) => !r.previousElementSibling?.hasAttribute('data-chg'));
  };
  let idx = -1;
  const go = (d) => {
    const m = marks();
    if (!m.length) return;
    idx = (idx + d + m.length) % m.length;
    const el = m[idx];
    el.scrollIntoView({ block: 'center' });
    el.classList.add('flash');
    setTimeout(() => el.classList.remove('flash'), 900);
  };
  return [h('button', { onclick: () => go(-1) }, t('prevDiff')), h('button', { onclick: () => go(1) }, t('nextDiff'))];
}

// 変更行とその前後 CONTEXT 行だけを見せるための可視判定
function visibility(flags) {
  if (!state.opts.collapse) return flags.map(() => true);
  const vis = flags.map(() => false);
  flags.forEach((f, i) => {
    if (!f) return;
    for (let k = Math.max(0, i - CONTEXT); k <= Math.min(flags.length - 1, i + CONTEXT); k++) vis[k] = true;
  });
  return vis;
}

// rows を tbody に流し込む。renderRow(row) は <tr> の配列を返す
function fillBody(tbody, rows, flags, colspan, renderRow) {
  const vis = visibility(flags);
  let i = 0;
  while (i < rows.length) {
    if (vis[i]) {
      tbody.append(...renderRow(rows[i]));
      i++;
      continue;
    }
    let j = i;
    while (j < rows.length && !vis[j]) j++;
    const hidden = rows.slice(i, j);
    const gap = h('tr', { class: 'gap' }, h('td', { colspan, title: t('expand') }, t('unchangedRows', { n: hidden.length })));
    gap.addEventListener('click', () => gap.replaceWith(...hidden.flatMap(renderRow)));
    tbody.append(gap);
    i = j;
  }
}

function hlSpans(segs, cls) {
  return segs.map((s) => (s.hl ? h('mark', { class: cls }, s.t) : s.t));
}

function lineLabel(doc, i) {
  const l = doc.lines[i];
  return l.page ? `p${l.page}·${i + 1}` : String(i + 1);
}

function renderText() {
  const { rows, stats } = current;
  const A = state.A.data;
  const B = state.B.data;
  const wrapEl = h('div', { class: 'scroll' });
  const changed = stats.mod + stats.add + stats.del;
  const bar = h('div', { class: 'bar' },
    changed ? chip('', t('diffCount', { n: changed })) : chip('', t('noDiff')),
    stats.mod ? chip('mod', t('mod', { n: stats.mod })) : null,
    stats.add ? chip('add', t('add', { n: stats.add })) : null,
    stats.del ? chip('del', t('del', { n: stats.del })) : null,
    ...navButtons(wrapEl),
    h('button', { class: state.mode === 'side' ? 'on' : '', onclick: () => { state.mode = state.mode === 'side' ? 'unified' : 'side'; renderResult(); } }, state.mode === 'side' ? t('viewSide') : t('viewUnified')),
  );

  const side = state.mode === 'side';
  const table = h('table', { class: `diff ${side ? 'side' : 'unified'}` });
  const tbody = h('tbody');
  table.append(tbody);
  const diffOf = (r) => inlineDiff(A.lines[r.a].text, B.lines[r.b].text, state.opts);

  const renderRow = (r) => {
    const textA = r.a != null ? A.lines[r.a].text : '';
    const textB = r.b != null ? B.lines[r.b].text : '';
    const nA = r.a != null ? lineLabel(A, r.a) : '';
    const nB = r.b != null ? lineLabel(B, r.b) : '';
    const chg = r.type === 'same' ? {} : { 'data-chg': '' };
    if (side) {
      let left = textA;
      let right = textB;
      if (r.type === 'mod') {
        const d = diffOf(r);
        left = hlSpans(d.left, 'd');
        right = hlSpans(d.right, 'i');
      }
      return [h('tr', { class: r.type, ...chg }, h('td', { class: 'n' }, nA), h('td', { class: 't a' }, left), h('td', { class: 'n' }, nB), h('td', { class: 't b' }, right))];
    }
    const mk = (cls, sign, na, nb, content) =>
      h('tr', { class: cls, ...chg }, h('td', { class: 'n' }, na), h('td', { class: 'n' }, nb), h('td', { class: 'sign' }, sign), h('td', { class: 't' }, content));
    if (r.type === 'same') return [mk('same', '', nA, nB, textB)];
    if (r.type === 'add') return [mk('u-add', '+', '', nB, textB)];
    if (r.type === 'del') return [mk('u-del', '−', nA, '', textA)];
    const d = diffOf(r);
    return [mk('u-del', '−', nA, '', hlSpans(d.left, 'd')), mk('u-add', '+', '', nB, hlSpans(d.right, 'i'))];
  };

  fillBody(tbody, rows, rows.map((r) => r.type !== 'same'), 4, renderRow);
  wrapEl.append(table);
  return h('div', null, bar, wrapEl);
}

// ---- Excel ----
function colName(c) {
  let s = '';
  for (c++; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s;
  return s;
}

const STATUS_LABEL = { mod: t('stMod'), added: t('stAdded'), removed: t('stRemoved'), same: t('stSame') };

function renderExcel() {
  const sheets = current.sheets;
  const sh = sheets[state.sheet];
  const norm = makeNorm(state.opts);

  const totals = sheets.reduce((t, s) => {
    if (s.stats) { t.cells += s.stats.cells; t.add += s.stats.add; t.del += s.stats.del; t.mod += s.stats.mod; }
    return t;
  }, { cells: 0, add: 0, del: 0, mod: 0 });
  const wrapEl = h('div', { class: 'scroll' });

  const tabs = h('div', { class: 'tabs' }, sheets.map((s, i) =>
    h('button', { class: i === state.sheet ? 'on' : '', title: STATUS_LABEL[s.status], onclick: () => { state.sheet = i; renderResult(); } },
      s.name, s.status !== 'same' && h('span', { class: `dot ${s.status}` }))));

  const bar = h('div', { class: 'bar' },
    totals.cells + totals.add + totals.del ? chip('', t('changedCells', { n: totals.cells })) : chip('', t('noDiff')),
    totals.add ? chip('add', t('addedRows', { n: totals.add })) : null,
    totals.del ? chip('del', t('removedRows', { n: totals.del })) : null,
    ...navButtons(wrapEl),
    h('span', { class: 'chip' }, `${sh.name}: ${STATUS_LABEL[sh.status]}`));

  const ncols = Math.max(0, ...sh.rows.map((r) => Math.max(r.cells?.length || 0, sh.sheetA.rows[r.a]?.length || 0, sh.sheetB.rows[r.b]?.length || 0)));
  const table = h('table', { class: 'diff sheet' });
  table.append(h('thead', null, h('tr', null, h('th', null, t('rowHeader')), Array.from({ length: ncols }, (_, c) => h('th', null, colName(c))))));
  const tbody = h('tbody');
  table.append(tbody);

  const plain = (cells) => Array.from({ length: ncols }, (_, c) => h('td', null, cells?.[c]?.v ?? ''));

  const renderRow = (r) => {
    const label = r.type === 'add' ? `+${r.b + 1}` : r.type === 'del' ? `−${r.a + 1}` : r.a === r.b ? String(r.b + 1) : `${r.a + 1}→${r.b + 1}`;
    const chg = r.type === 'same' ? {} : { 'data-chg': '' };
    const nCell = h('td', { class: 'n' }, label);
    if (r.type === 'same') return [h('tr', { class: 'same' }, nCell, plain(sh.sheetB.rows[r.b]))];
    if (r.type === 'add') return [h('tr', { class: 'add', ...chg }, nCell, plain(sh.sheetB.rows[r.b]))];
    if (r.type === 'del') return [h('tr', { class: 'del', ...chg }, nCell, plain(sh.sheetA.rows[r.a]))];
    const tds = Array.from({ length: ncols }, (_, c) => {
      const cell = r.cells[c];
      if (!cell || cell.state === 'same') return h('td', null, cell?.y.v ?? '');
      const { x, y } = cell;
      const title = `${colName(c)}${r.b + 1}${x.f || y.f ? `  ${t('formula')}: ${x.f ? '=' + x.f : `(${t('none')})`} → ${y.f ? '=' + y.f : `(${t('none')})`}` : ''}`;
      if (cell.state === 'mod' && norm(x.v) === norm(y.v)) return h('td', { class: 'fchg', title }, y.v);
      if (cell.state === 'add') return h('td', { class: 'c-add', title }, h('ins', null, y.v));
      if (cell.state === 'del') return h('td', { class: 'c-del', title }, h('del', null, x.v));
      return h('td', { class: 'c-mod', title }, h('del', null, x.v), h('ins', null, y.v));
    });
    return [h('tr', { class: 'mod', ...chg }, nCell, tds)];
  };

  fillBody(tbody, sh.rows, sh.rows.map((r) => r.type !== 'same'), ncols + 1, renderRow);
  wrapEl.append(table);
  const note = sh.status === 'same' ? h('div', { class: 'status' }, t('sheetSame')) : null;
  return h('div', null, bar, tabs, note, wrapEl);
}

// ---- HTMLレポート保存 ----
function exportHtml() {
  const esc = (s) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
  const body = resultEl.cloneNode(true);
  body.querySelectorAll('button').forEach((b) => (b.closest('.tabs') ? null : b.remove()));
  const html = `<!doctype html><html lang="${lang}"><head><meta charset="utf-8"><title>${t('reportTitle')}</title><style>${css}</style></head><body><div class="wrap"><h1>${t('reportTitle')}</h1><p>${t('reportFrom')}: ${esc(state.A.file.name)} / ${t('reportTo')}: ${esc(state.B.file.name)}</p>${body.innerHTML}</div></body></html>`;
  const url = URL.createObjectURL(new Blob([html], { type: 'text/html' }));
  const a = h('a', { href: url, download: 'docdiff-report.html' });
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

renderDrops();
renderOpts();
compare();
