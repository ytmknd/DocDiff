import { diffArrays } from 'diff';

// opts: { ignoreSpace, ignoreCase, ignoreWidth, compareFormula }
export function makeNorm(opts) {
  return (s) => {
    let t = s;
    if (opts.ignoreWidth) t = t.normalize('NFKC');
    if (opts.ignoreCase) t = t.toLowerCase();
    if (opts.ignoreSpace) t = t.replace(/[\s　]+/g, '');
    return t;
  };
}

const seg = typeof Intl !== 'undefined' && Intl.Segmenter ? new Intl.Segmenter('ja', { granularity: 'word' }) : null;
const tokenize = (s) => (seg ? [...seg.segment(s)].map((x) => x.segment) : [...s]);

function bigrams(s) {
  const m = new Map();
  for (let i = 0; i < s.length - 1; i++) {
    const g = s.slice(i, i + 2);
    m.set(g, (m.get(g) || 0) + 1);
  }
  return m;
}

export function textSimilarity(a, b) {
  if (a === b) return 1;
  if (a.length < 2 || b.length < 2) return 0;
  const A = bigrams(a);
  const B = bigrams(b);
  let hit = 0;
  for (const [g, n] of A) hit += Math.min(n, B.get(g) || 0);
  return (2 * hit) / (a.length - 1 + b.length - 1);
}

const THRESHOLD = 0.4;
const MAX_DP = 40000;

// 削除ブロックと追加ブロックを類似度で対応付ける。戻り値: [{a, b}]（どちらか null なら単独の削除/追加）
function pairBlock(aIdx, bIdx, sim) {
  const m = aIdx.length;
  const n = bIdx.length;
  const out = [];
  if (m * n > MAX_DP) {
    for (let i = 0; i < Math.max(m, n); i++) out.push({ a: aIdx[i] ?? null, b: bIdx[i] ?? null });
    return out;
  }
  const S = Array.from({ length: m + 1 }, () => new Float32Array(n + 1));
  const W = Array.from({ length: m }, () => new Float32Array(n));
  for (let i = 1; i <= m; i++) {
    for (let j = 1; j <= n; j++) {
      const s = sim(aIdx[i - 1], bIdx[j - 1]);
      W[i - 1][j - 1] = s;
      const diag = s >= THRESHOLD ? S[i - 1][j - 1] + s : -1;
      S[i][j] = Math.max(S[i - 1][j], S[i][j - 1], diag);
    }
  }
  const rev = [];
  let i = m;
  let j = n;
  while (i > 0 || j > 0) {
    if (i > 0 && j > 0 && W[i - 1][j - 1] >= THRESHOLD && S[i][j] === S[i - 1][j - 1] + W[i - 1][j - 1]) {
      rev.push({ a: aIdx[i - 1], b: bIdx[j - 1] });
      i--;
      j--;
    } else if (j > 0 && (i === 0 || S[i][j] === S[i][j - 1])) {
      rev.push({ a: null, b: bIdx[j - 1] });
      j--;
    } else {
      rev.push({ a: aIdx[i - 1], b: null });
      i--;
    }
  }
  return rev.reverse();
}

// 2つのキー配列を整列する。戻り値: [{type:'same'|'mod'|'del'|'add', a, b}]
function align(keysA, keysB, sim) {
  const parts = diffArrays(keysA, keysB);
  const rows = [];
  let ia = 0;
  let ib = 0;
  for (let k = 0; k < parts.length; k++) {
    const p = parts[k];
    if (!p.added && !p.removed) {
      for (let c = 0; c < p.count; c++) rows.push({ type: 'same', a: ia++, b: ib++ });
    } else if (p.removed) {
      const next = parts[k + 1];
      const addCount = next && next.added ? next.count : 0;
      const aIdx = Array.from({ length: p.count }, (_, c) => ia + c);
      const bIdx = Array.from({ length: addCount }, (_, c) => ib + c);
      for (const pr of pairBlock(aIdx, bIdx, sim)) {
        rows.push({ type: pr.a == null ? 'add' : pr.b == null ? 'del' : 'mod', a: pr.a, b: pr.b });
      }
      ia += p.count;
      ib += addCount;
      if (addCount) k++;
    } else {
      for (let c = 0; c < p.count; c++) rows.push({ type: 'add', a: null, b: ib++ });
    }
  }
  return rows;
}

// 行内の語単位差分。戻り値: { left: [{t, hl}], right: [{t, hl}] }
export function inlineDiff(a, b, opts) {
  const norm = makeNorm(opts);
  const ta = tokenize(a);
  const tb = tokenize(b);
  const parts = diffArrays(ta, tb, { comparator: (x, y) => norm(x) === norm(y) });
  const left = [];
  const right = [];
  let ia = 0;
  let ib = 0;
  for (const p of parts) {
    const text = (arr, from) => arr.slice(from, from + p.count).join('');
    if (p.added) {
      const t = text(tb, ib);
      right.push({ t, hl: !(opts.ignoreSpace && !t.trim()) });
      ib += p.count;
    } else if (p.removed) {
      const t = text(ta, ia);
      left.push({ t, hl: !(opts.ignoreSpace && !t.trim()) });
      ia += p.count;
    } else {
      left.push({ t: text(ta, ia), hl: false });
      right.push({ t: text(tb, ib), hl: false });
      ia += p.count;
      ib += p.count;
    }
  }
  return { left, right };
}

// ---- テキスト（Word / PDF）----
export function diffLines(linesA, linesB, opts) {
  const norm = makeNorm(opts);
  const ka = linesA.map((l) => norm(l.text));
  const kb = linesB.map((l) => norm(l.text));
  const rows = align(ka, kb, (i, j) => textSimilarity(ka[i], kb[j]));
  const stats = { same: 0, mod: 0, add: 0, del: 0 };
  for (const r of rows) stats[r.type]++;
  return { rows, stats };
}

// ---- Excel ----
const trimRow = (cells) => {
  let n = cells.length;
  while (n > 0 && !cells[n - 1].v && !cells[n - 1].f) n--;
  return n;
};

export function diffSheet(sa, sb, opts) {
  const norm = makeNorm(opts);
  const key = (c) => norm(c.v) + (opts.compareFormula ? `\u0002${c.f}` : '');
  const rowKey = (cells) => cells.slice(0, trimRow(cells)).map(key).join('\u0001');
  const ka = sa.rows.map(rowKey);
  const kb = sb.rows.map(rowKey);

  const cellsSim = (i, j) => {
    const A = sa.rows[i];
    const B = sb.rows[j];
    const n = Math.max(trimRow(A), trimRow(B));
    if (!n) return 1;
    let eq = 0;
    let used = 0;
    for (let c = 0; c < n; c++) {
      const x = A[c];
      const y = B[c];
      const ea = !x || (!x.v && !x.f);
      const eb = !y || (!y.v && !y.f);
      if (ea && eb) continue;
      used++;
      if (!ea && !eb && key(x) === key(y)) eq++;
    }
    return used ? eq / used : 1;
  };

  const rows = align(ka, kb, cellsSim);
  const stats = { cells: 0, add: 0, del: 0, mod: 0 };
  for (const r of rows) {
    if (r.type === 'same') continue;
    stats[r.type]++;
    if (r.type === 'mod') {
      const A = sa.rows[r.a];
      const B = sb.rows[r.b];
      const n = Math.max(A.length, B.length);
      r.cells = [];
      for (let c = 0; c < n; c++) {
        const x = A[c] || { v: '', f: '' };
        const y = B[c] || { v: '', f: '' };
        const ex = !x.v && !x.f;
        const ey = !y.v && !y.f;
        let state = 'same';
        if (key(x) !== key(y)) state = ex ? 'add' : ey ? 'del' : 'mod';
        if (state !== 'same') stats.cells++;
        r.cells.push({ state, x, y });
      }
    }
  }
  return { rows, stats, ncols: Math.max(sa.rows[0]?.length || 0, sb.rows[0]?.length || 0) };
}

export function diffWorkbooks(A, B, opts) {
  const mapA = new Map(A.sheets.map((s) => [s.name, s]));
  const mapB = new Map(B.sheets.map((s) => [s.name, s]));
  const result = [];
  for (const sb of B.sheets) {
    const sa = mapA.get(sb.name);
    if (!sa) {
      result.push({ name: sb.name, status: 'added', sheetA: { rows: [] }, sheetB: sb, ...diffSheet({ rows: [] }, sb, opts) });
    } else {
      const d = diffSheet(sa, sb, opts);
      const changed = d.stats.add + d.stats.del + d.stats.mod > 0;
      result.push({ name: sb.name, status: changed ? 'mod' : 'same', sheetA: sa, sheetB: sb, ...d });
    }
  }
  for (const sa of A.sheets) {
    if (!mapB.has(sa.name)) {
      result.push({ name: sa.name, status: 'removed', sheetA: sa, sheetB: { rows: [] }, ...diffSheet(sa, { rows: [] }, opts) });
    }
  }
  return result;
}
