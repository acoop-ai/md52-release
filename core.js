// 52週MD の決まり（画面と窓口で同じ物を使う。gas/Core.gs は tools/build_parts.js がこれを写す）。
//   週の鍵・欄の位置・式の計算（SUM・IF・IFERROR と四則）・表示形式・打った字の読み方・書ける欄の決まり。
//   外の部品は使わない。DOM も使わない（Node・GAS でも動く）。
(function (root) {
  'use strict';
  const DEPTS = ['運営', '野菜', '果実', '精肉', '加工肉', '鮮魚', '塩干', '惣菜', '米飯', '和', '洋', '一食', '菓子'];
  const ADD_MAX = 30; // かたまり1つに足せる行の数
  const PAPER = { 8: [297, 420], 9: [210, 297], 11: [148, 210], 12: [257, 364], 13: [182, 257] }; // Excel の用紙の番号 → mm（A3・A4・A5・B4・B5）
  const TEXT_MAX = 2000;
  const WD = ['日', '月', '火', '水', '木', '金', '土'];

  // ---------------------------------------------------------------- 週の鍵（年度＋週番号＋日付の範囲）
  function pad2(n) { return (n < 10 ? '0' : '') + n; }
  function isoOf(d) { return d.getUTCFullYear() + '-' + pad2(d.getUTCMonth() + 1) + '-' + pad2(d.getUTCDate()); }
  function parseIso(s) { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || '')); if (!m) return null; const d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])); return isoOf(d) === s ? d : null; }
  function addDays(iso, n) { const d = parseIso(iso); d.setUTCDate(d.getUTCDate() + n); return isoOf(d); }
  function weekKey(fy, w) { return String(fy) + '-' + pad2(Number(w)); }
  function parseWeekKey(k) { const m = /^(\d{4})-(\d{2})$/.exec(String(k || '')); if (!m) return null; const w = Number(m[2]); return w >= 1 && w <= 53 ? { fy: Number(m[1]), w: w } : null; }
  /** 年度の週1の初日（月曜・3/20〜4/10）から、その週の日付の範囲 */
  function weekRange(fyStartIso, w) { const start = addDays(fyStartIso, 7 * (Number(w) - 1)); return { start: start, end: addDays(start, 6) }; }
  function validFyStart(fy, iso) { const d = parseIso(iso); if (!d || d.getUTCDay() !== 1) return false; return iso >= fy + '-03-20' && iso <= fy + '-04-10'; }
  function mdw(iso) { const d = parseIso(iso); return (d.getUTCMonth() + 1) + '/' + d.getUTCDate() + '（' + WD[d.getUTCDay()] + '）'; }
  function weekLabel(fy, w, range) { return fy + '年度 ' + w + '週' + (range ? '　' + mdw(range.start) + '〜' + mdw(range.end) : ''); }

  // ---------------------------------------------------------------- セルの番地
  function colNum(s) { let n = 0; for (let i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64); return n; }
  function colName(c) { let s = ''; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - m - 1) / 26); } return s; }
  function parseRef(ref) { const m = /^\$?([A-Z]{1,3})\$?(\d{1,6})$/.exec(String(ref || '')); return m ? { r: Number(m[2]), c: colNum(m[1]) } : null; }
  function refOf(r, c) { return colName(c) + r; }
  function parseRange(s) { const p = String(s).split(':'); const a = parseRef(p[0]), b = parseRef(p[1] || p[0]); if (!a || !b) return null; return { r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) }; }

  /** 型の結合: 覆われたセル → 親の番地 */
  function mergeMap(template) {
    if (template._mm) return template._mm;
    const covered = {}, master = {};
    (template.merges || []).forEach((m) => { const g = parseRange(m); if (!g) return; master[refOf(g.r1, g.c1)] = g; for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) if (r !== g.r1 || c !== g.c1) covered[refOf(r, c)] = refOf(g.r1, g.c1); });
    Object.defineProperty(template, '_mm', { value: { covered: covered, master: master }, enumerable: false });
    return template._mm;
  }
  /** 表の大きさ（行・列）。元の冊の大きさと、印刷の範囲の広い方 */
  function dims(template) { const g = parseRange(template.dim || 'A1:A1'), p = parseRange((template.page && template.page.printArea) || 'A1:A1'); return { rows: Math.max(g.r2, p ? p.r2 : 1), cols: Math.max(g.c2, p ? p.c2 : 1) }; }

  // ---------------------------------------------------------------- 値（日付は {d:'yyyy-mm-dd'}・式は {f:'=…'}）
  const EPOCH = Date.UTC(1899, 11, 30);
  function serialOf(iso) { const d = parseIso(String(iso).slice(0, 10)); return d ? Math.round((d.getTime() - EPOCH) / 86400000) : null; }
  function isoOfSerial(n) { return isoOf(new Date(EPOCH + Math.round(n) * 86400000)); }
  function isFormulaVal(v) { return v && typeof v === 'object' && typeof v.f === 'string'; }
  function isDateVal(v) { return v && typeof v === 'object' && typeof v.d === 'string'; }
  /** その週のセルの中身（型＋その週の違い）。{v} か {f} */
  function cellContent(template, cells, ref) {
    const t = template.cells[ref] || {};
    if (cells && Object.prototype.hasOwnProperty.call(cells, ref)) {
      const v = cells[ref];
      if (isFormulaVal(v)) return v.f ? { f: v.f } : {};
      return v === '' || v === null ? {} : { v: v };
    }
    if (t.f) return { f: t.f };
    if (t.v !== undefined && t.v !== null && t.v !== '') return { v: t.v };
    return {};
  }
  /** 欄の種類: formula（式・打てない）／auto（窓口が決める）／covered（結合で隠れる）／outside（型の外）／input */
  function cellKind(template, cells, ref) {
    const p = parseRef(ref); if (!p) return 'outside';
    const d = dims(template); if (p.r > d.rows || p.c > d.cols) return 'outside';
    if (mergeMap(template).covered[ref]) return 'covered';
    if (template.auto && template.auto[ref]) return 'auto';
    const c = cellContent(template, cells, ref);
    if (c.f) return 'formula';
    return 'input';
  }

  /** 欄の書式の番号。Excel と同じ順: その欄 → その行 → その列 → なし（-1） */
  function styleIndex(template, ref) {
    const tc = template.cells[ref]; if (tc) return tc.s || 0;
    const p = parseRef(ref), ra = (template.rows || {})[p.r]; if (ra && ra.s !== undefined && ra.customFormat) return ra.s;
    const c = (template.cols || []).find((q) => p.c >= Number(q.min) && p.c <= Number(q.max)); return c && c.style !== undefined ? c.style : -1;
  }

  // ---------------------------------------------------------------- 行を足す
  //   足せるのは、型の「かたまり」（単品計画の商品の行・運営の部門ごとの行）だけ。
  //   覚えるとき（欄・世代・記録・送る前の値）は、いつも型の番地のまま: かたまり b（0始まり）に足した k 本目の行＝行 1000×(b+1)＋k・足した数＝欄 AAA{b+1}。
  //   見せるとき・計算・Excel は、行を差し込んだ型（expand）の番地。だから、ほかの人が行を足しても、打った欄の番地は動かない。
  function countRef(b) { return 'AAA' + (b + 1); }
  function countIndex(ref) { const m = /^AAA(\d{1,2})$/.exec(String(ref || '')); return m ? Number(m[1]) - 1 : -1; }
  function blockAt(blocks, r) { if (r >= 1000) { const b = Math.floor(r / 1000) - 1; return b < blocks.length ? b : -1; } for (let i = 0; i < blocks.length; i++) if (r >= blocks[i].first && r <= blocks[i].last) return i; return -1; }
  // 式の中の番地: 字（"…"）と、ほかのシートを指す物は、そのまま
  const REFS = /"(?:[^"]|"")*"|(?:'[^']+'|[A-Za-z0-9_\u3000-\uFFFF]+)!\$?[A-Z]{1,3}\$?\d{1,6}(?::\$?[A-Z]{1,3}\$?\d{1,6})?|(\$?[A-Z]{1,3}\$?)(\d{1,6})(?::(\$?[A-Z]{1,3}\$?)(\d{1,6}))?(?![A-Za-z0-9_(.])/g;
  /** fn(行, 終わりの行か null) → [行, 終わりの行]。0 の行は、もう無い行 */
  function mapRefs(f, fn) {
    return String(f).replace(REFS, (m, c1, r1, c2, r2) => { if (c1 === undefined) return m; const x = fn(Number(r1), c2 === undefined ? null : Number(r2)); return !x[0] || (c2 !== undefined && !x[1]) ? ERR.ref : c1 + x[0] + (c2 === undefined ? '' : ':' + c2 + x[1]); });
  }
  /** 見本の行の式を、かたまり b のその行（型の番地）の式にする。写せない形なら空 */
  function modelFormula(template, b, c, row) {
    const blocks = template.blocks, m = blocks[b].model, tc = template.cells[refOf(m, c)]; if (!tc || !tc.f) return '';
    let ok = true;
    const f = mapRefs(tc.f, (r1, r2) => { const near = (r) => r !== m && blockAt(blocks, r) === b; if (near(r1) || (r2 !== null && (near(r2) || (r1 === m) !== (r2 === m)))) ok = false; return [r1 === m ? row : r1, r2 === m ? row : r2]; });
    return ok ? f : '';
  }
  /** かたまりごとの、足した行の数。count＝見せる数（決めた数か、中身のある最後の行まで）・used＝中身のある最後の行（見本の行から写した式だけなら、空と見る） */
  function countsOf(template, cells) {
    const blocks = template.blocks || [], used = blocks.map(() => 0);
    if (blocks.length) Object.keys(cells || {}).forEach((ref) => {
      const p = parseRef(ref), v = cells[ref]; if (!p || p.r < 1000 || v === '' || v === null || v === undefined) return;
      const b = blockAt(blocks, p.r), k = p.r % 1000; if (b < 0 || k <= used[b] || (isFormulaVal(v) && (!v.f || v.f === modelFormula(template, b, p.c, p.r)))) return; used[b] = k;
    });
    return { count: used.map((n, b) => Math.max(n, Math.min(ADD_MAX, Number((cells || {})[countRef(b)]) || 0))), used: used };
  }
  /** その部門のいまの形: 足した行を差し込んだ型と、番地の行き来 */
  function layoutOf(template, cells) { return expand(template, countsOf(template, cells).count); }
  function expand(template, counts) {
    const blocks = template.blocks || [], ks = blocks.map((b, i) => Math.max(0, Math.min(ADD_MAX, Number((counts || [])[i]) || 0))), key = ks.join(',');
    if (!template._x) Object.defineProperty(template, '_x', { value: {}, enumerable: false });
    if (template._x[key]) return template._x[key];
    const any = ks.some(Boolean), n0 = dims(template).rows, inBlock = (r) => blockAt(blocks, r);
    const lift = (r) => blocks.reduce((s, b, i) => s + (b.last < r ? ks[i] : 0), 0);
    const viewRow = (r) => { if (r < 1000) return r + (any ? lift(r) : 0); const b = inBlock(r), k = r % 1000; return b >= 0 && k >= 1 && k <= ks[b] ? blocks[b].last + lift(blocks[b].last) + k : 0; };
    const back = {}; if (any) { for (let r = 1; r <= n0; r++) back[viewRow(r)] = r; blocks.forEach((b, i) => { for (let k = 1; k <= ks[i]; k++) back[viewRow(1000 * (i + 1) + k)] = 1000 * (i + 1) + k; }); }
    const total = ks.reduce((n, k) => n + k, 0), baseRow = (r) => (any ? back[r] || r - total : r);
    const swap = (row) => (ref) => { const p = parseRef(ref), r = p ? row(p.r) : 0; return r ? refOf(r, p.c) : ''; };
    const viewRef = swap(viewRow), baseRef = swap(baseRow);
    /** 型の番地の式 → 見せる番地の式。かたまりの外の式で、かたまりの頭から（か、終わりまで）を足す範囲は、足した行まで伸ばす */
    function viewFormula(f, row) {
      if (!any || !f) return f;
      const home = inBlock(row), chain = /^=\+?([A-Z]{1,3})(\d+)((?:\+\1\d+)+)$/.exec(f);
      if (chain) { const b = inBlock(Number(chain[2])), b0 = blocks[b]; if (b >= 0 && b !== home && ks[b] && Number(chain[2]) === b0.first && chain[3].replace(/[A-Z]/g, '').split('+').filter(Boolean).every((r) => inBlock(Number(r)) === b)) return '=SUM(' + chain[1] + viewRow(b0.first) + ':' + chain[1] + (viewRow(b0.last) + ks[b]) + ')'; }
      return mapRefs(f, (r1, r2) => {
        if (r2 === null) return [viewRow(r1)];
        const b = inBlock(r2), b0 = blocks[b];
        if (b >= 0 && b !== home && ks[b] && r2 < 1000 && r1 <= b0.first && (r2 === b0.last || r1 === b0.first)) return [viewRow(r1), viewRow(b0.last) + ks[b]];
        return [viewRow(r1), viewRow(r2)];
      });
    }
    /** 見せる番地の式 → 型の番地の式（viewFormula の逆） */
    function baseFormula(f, viewRowNo) {
      if (!any || !f) return f;
      const home = inBlock(baseRow(viewRowNo));
      return mapRefs(f, (r1, r2) => {
        if (r2 === null) return [baseRow(r1)];
        const b = inBlock(baseRow(r2)), b0 = blocks[b];
        if (b >= 0 && b !== home && ks[b] && r2 === viewRow(b0.last) + ks[b] && r1 <= viewRow(b0.first)) return [baseRow(r1), b0.last];
        return [baseRow(r1), baseRow(r2)];
      });
    }
    // 画像の掛けるセル（行は 0 始まり）。しまった行に掛けてあった物は、そのかたまりの最後の行へ
    const shift = (a, row) => { if (!any && a.from.row < 999 && (!a.to || a.to.row < 999)) return a; const one = (m) => Object.assign({}, m, { row: row(m.row + 1) - 1 }); return Object.assign({}, a, { from: one(a.from) }, a.to ? { to: one(a.to) } : {}); };
    const seenRow = (r) => { const v = viewRow(r); if (v) return v; const b = inBlock(r); return b < 0 ? n0 : viewRow(blocks[b].last) + ks[b]; };
    const x = { key: key, counts: ks, anchorView: (a) => shift(a, seenRow), anchorBase: (a) => shift(a, baseRow), viewRef: viewRef, baseRef: baseRef, viewRow: viewRow, baseRow: baseRow, viewFormula: viewFormula, baseFormula: baseFormula,
      blocks: blocks.map((b, i) => ({ name: b.name, first: viewRow(b.first), last: viewRow(b.last) + ks[i], added: ks[i] })),
      /** 欄（型の番地）→ 見せる番地の欄 */
      cells: (cells) => { if (!blocks.length) return cells || {}; const out = {}; Object.keys(cells || {}).forEach((ref) => { const p = parseRef(ref); if (!p || countIndex(ref) >= 0) return; const r = viewRow(p.r); if (r) out[refOf(r, p.c)] = any && isFormulaVal(cells[ref]) ? { f: viewFormula(cells[ref].f, p.r) } : cells[ref]; }); return out; } };
    x.t = any ? grow() : template;
    template._x[key] = x;
    return x;

    function grow() {
      const t = Object.assign({}, template, { blocks: [], cells: {}, rows: {}, auto: {} });
      const hidden = (r) => ((template.rows || {})[r] || {}).hidden === '1';
      const plain = blocks.map((b) => { for (let r = b.last - 1; r >= b.first; r--) if (!hidden(r)) return r; return b.last; }); // 途中の行の見本（いちばん下の行は、下の太い罫線を持つ）
      Object.keys(template.cells).forEach((ref) => {
        const p = parseRef(ref), tc = Object.assign({}, template.cells[ref]), b = inBlock(p.r);
        if (tc.f) tc.f = viewFormula(tc.f, p.r);
        if (b >= 0 && ks[b] && p.r === blocks[b].last) { const like = template.cells[refOf(plain[b], p.c)]; if (like) tc.s = like.s; }
        t.cells[refOf(viewRow(p.r), p.c)] = tc;
        if (b >= 0 && ks[b] && (p.r === plain[b] || p.r === blocks[b].last)) for (let k = 1; k <= ks[b]; k++) if (p.r === (k === ks[b] ? blocks[b].last : plain[b])) { // 書式は、途中の行＝途中の見本・いちばん下＝元の下の行
          t.cells[refOf(viewRow(1000 * (b + 1) + k), p.c)] = { s: template.cells[ref].s }; // 式は、打ったときに fillFormulas が入れる（空の行に式だけ置くと、単価が無くて割れず、合計まで #DIV/0! になる）
        }
      });
      Object.keys(template.rows || {}).forEach((r) => { t.rows[viewRow(Number(r))] = template.rows[r]; });
      blocks.forEach((b, i) => { for (let k = 1; k <= ks[i]; k++) { const ra = Object.assign({}, (template.rows || {})[b.last] || {}); delete ra.hidden; t.rows[viewRow(1000 * (i + 1) + k)] = ra; } });
      Object.keys(template.auto || {}).forEach((ref) => { t.auto[viewRef(ref)] = template.auto[ref]; });
      const span = (g, r1, r2) => refOf(r1, g.c1) + (r1 === r2 && g.c1 === g.c2 ? '' : ':' + refOf(r2, g.c2));
      const move = (s, one) => { const g = parseRange(s), b = inBlock(g.r2), end = b >= 0 && ks[b] && g.r2 === blocks[b].last && (g.r1 < g.r2 || one); return span(g, viewRow(g.r1), viewRow(g.r2) + (end ? ks[b] : 0)); };
      t.merges = (template.merges || []).map((m) => move(m));
      blocks.forEach((b, i) => { // 横に結んだ欄は、足した行にも写す
        if (!ks[i]) return; const flat = (r) => (template.merges || []).map(parseRange).filter((g) => g.r1 === r && g.r2 === r); const like = flat(b.last).length ? flat(b.last) : flat(plain[i]);
        for (let k = 1; k <= ks[i]; k++) like.forEach((g) => t.merges.push(span(g, viewRow(1000 * (i + 1) + k), viewRow(1000 * (i + 1) + k))));
      });
      t.dv = (template.dv || []).map((d) => Object.assign({}, d, { sqref: String(d.sqref || '').split(' ').map((q) => move(q, true)).join(' '), formula1: d.formula1 ? viewFormula(d.formula1, 0) : d.formula1 }));
      const pg = template.page || {}, pa = pg.printArea ? parseRange(pg.printArea) : null; const dm = dims(template);
      const endRow = (r) => { const b = inBlock(r); return viewRow(r) + (b >= 0 && r === blocks[b].last ? ks[b] : 0); }; // 表や印刷の範囲の終わりが、かたまりの終わりなら（運営の日雑）、足した行まで
      t.dim = 'A1:' + refOf(endRow(dm.rows), dm.cols);
      if (template.imageArea) t.imageArea = Object.assign({}, template.imageArea, { r1: viewRow(template.imageArea.r1), r2: viewRow(template.imageArea.r2) });
      t.page = Object.assign({}, pg, pa ? { printArea: refOf(viewRow(pa.r1), pa.c1) + ':' + refOf(endRow(pa.r2), pa.c2) } : {});
      if (pa && pg.pageSetup && pg.pageSetup.scale) { // 足した行の分だけ縮めて、1枚のまま
        const tall = (q, a) => { let n = 0; for (let r = a.r1; r <= a.r2; r++) n += rowPt(q, r); return n; }; const h0 = tall(template, pa), h1 = tall(t, parseRange(t.page.printArea)), now = Number(pg.pageSetup.scale);
        const mm = PAPER[pg.pageSetup.paperSize] || PAPER[9], m = pg.pageMargins || {}, room = (pg.pageSetup.orientation === 'landscape' ? mm[0] : mm[1]) / 25.4 * 72 - (Number(m.top || 0) + Number(m.bottom || 0)) * 72;
        t.page.pageSetup = Object.assign({}, pg.pageSetup, { scale: String(Math.max(10, Math.min(now, Math.max(Math.floor(now * h0 / h1), Math.floor(98 * room / h1))))) });
      }
      return t;
    }
  }
  /** 行の高さ（ポイント） */
  function rowPt(t, r) { const ra = (t.rows || {})[r] || {}; return ra.hidden === '1' ? 0 : Number(ra.ht || (t.sheetFormatPr || {}).defaultRowHeight || 15); }
  /** 人に見せる番地: 見えている番地。しまった行なら「単品計画の足した行2 の C」 */
  function labelOf(template, x, ref) {
    const b = countIndex(ref), p = parseRef(ref), name = (i) => ((template.blocks || [])[i] || { name: '表' }).name; if (b >= 0) return name(b) + 'の行の数';
    const v = p ? x.viewRef(ref) : ''; if (v || !p) return v || String(ref || '');
    return name(Math.floor(p.r / 1000) - 1) + 'の足した行' + (p.r % 1000) + ' の ' + colName(p.c);
  }
  /**
   * 商品の行に打ったとき、見本の行にある式（昨比・利益率など）を、空いている欄に入れる（Excel の「式を広げる」と同じ動き）。まだ割れない式は入れず、単価などを打って答えが出るときに入れる。
   *   cells＝見せる番地の欄・rows＝打った行。返す物は [[見せる番地, {f}], …]。印刷の範囲の中だけ・自分で消した欄には入れない
   */
  function fillFormulas(template, x, cells, rows) {
    let out = []; const d = dims(x.t), pa = (x.t.page || {}).printArea ? parseRange(x.t.page.printArea) : { c2: d.cols };
    rows.forEach((r) => {
      const b = x.blocks.findIndex((q) => r >= q.first && r <= q.last); if (b < 0) return;
      const base = x.baseRow(r), model = (c) => { const f = modelFormula(template, b, c, base); return f ? x.viewFormula(f, base) : ''; };
      for (let c = 1; c <= pa.c2; c++) { const f = cellContent(x.t, cells, refOf(r, c)).f; if (f && f !== model(c)) return; } // 計算の向きが見本と違う行（洋の上の4行など）には入れない。入れると、式が輪になる
      for (let c = 1; c <= pa.c2; c++) {
        const ref = refOf(r, c); if (Object.prototype.hasOwnProperty.call(cells, ref) || cellKind(x.t, cells, ref) !== 'input' || cellContent(x.t, cells, ref).v !== undefined) continue;
        const f = model(c); if (f) out.push([ref, { f: f }]);
      }
    });
    if (out.length) { const trial = Object.assign({}, cells); out.forEach((q) => { trial[q[0]] = q[1]; }); const v = evaluateAll(x.t, trial); out = out.filter((q) => !errOf(v[q[0]])); }
    return out;
  }

  // ---------------------------------------------------------------- 式（SUM・IF・IFERROR・四則・比べ）
  const ERR = { div0: '#DIV/0!', value: '#VALUE!', ref: '#REF!', name: '#NAME?', na: '#N/A' };
  function isErr(v) { return typeof v === 'string' && /^#(DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!)$/.test(v) && v._err !== false; }
  function Err(code) { return { err: code }; }
  function errOf(v) { return v && typeof v === 'object' && v.err ? v.err : null; }
  function tokenize(src) {
    const s = String(src).replace(/^=/, ''); const out = []; let i = 0;
    while (i < s.length) {
      const ch = s[i];
      if (/\s/.test(ch)) { i++; continue; }
      let m;
      const rest = s.slice(i);
      if ((m = /^"((?:[^"]|"")*)"/.exec(rest))) { out.push({ t: 'str', v: m[1].replace(/""/g, '"') }); i += m[0].length; continue; }
      if ((m = /^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/.exec(rest))) { out.push({ t: 'num', v: Number(m[0]) }); i += m[0].length; continue; }
      if ((m = /^('[^']+'|[A-Za-z0-9_　-￿]+)!/.exec(rest))) { out.push({ t: 'sheet', v: m[1] }); i += m[0].length; continue; }
      if ((m = /^\$?[A-Z]{1,3}\$?\d{1,6}(:\$?[A-Z]{1,3}\$?\d{1,6})?/.exec(rest)) && !/^[A-Z]{1,3}\$?\d{1,6}\(/.test(rest)) { out.push({ t: m[1] ? 'range' : 'ref', v: m[0].replace(/\$/g, '') }); i += m[0].length; continue; }
      if ((m = /^[A-Z][A-Z0-9.]*(?=\()/i.exec(rest))) { out.push({ t: 'fn', v: m[0].toUpperCase() }); i += m[0].length; continue; }
      if ((m = /^(<>|<=|>=|[-+*\/^&=<>(),%:])/.exec(rest))) { out.push({ t: 'op', v: m[0] }); i += m[0].length; continue; }
      if ((m = /^#(DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!)/.exec(rest))) { out.push({ t: 'err', v: m[0] }); i += m[0].length; continue; }
      throw new Error('式を読めません: ' + src);
    }
    return out;
  }
  function parse(src) {
    const toks = tokenize(src); let p = 0;
    const peek = () => toks[p]; const next = () => toks[p++];
    const isOp = (v) => peek() && peek().t === 'op' && peek().v === v;
    function cmp() { let l = concat(); while (peek() && peek().t === 'op' && ['=', '<>', '<', '>', '<=', '>='].indexOf(peek().v) >= 0) { const o = next().v; l = { k: 'bin', o: o, l: l, r: concat() }; } return l; }
    function concat() { let l = add(); while (isOp('&')) { next(); l = { k: 'bin', o: '&', l: l, r: add() }; } return l; }
    function add() { let l = mul(); while (peek() && peek().t === 'op' && (peek().v === '+' || peek().v === '-')) { const o = next().v; l = { k: 'bin', o: o, l: l, r: mul() }; } return l; }
    function mul() { let l = pow(); while (peek() && peek().t === 'op' && (peek().v === '*' || peek().v === '/')) { const o = next().v; l = { k: 'bin', o: o, l: l, r: pow() }; } return l; }
    function pow() { let l = unary(); while (isOp('^')) { next(); l = { k: 'bin', o: '^', l: l, r: unary() }; } return l; }
    function unary() { if (isOp('-')) { next(); return { k: 'neg', a: unary() }; } if (isOp('+')) { next(); return unary(); } return pct(); }
    function pct() { let a = prim(); while (isOp('%')) { next(); a = { k: 'bin', o: '/', l: a, r: { k: 'num', v: 100 } }; } return a; }
    function prim() {
      const t = next(); if (!t) throw new Error('式が途中で終わっています');
      if (t.t === 'num') return { k: 'num', v: t.v };
      if (t.t === 'str') return { k: 'str', v: t.v };
      if (t.t === 'err') return { k: 'err', v: t.v };
      if (t.t === 'ref') return { k: 'ref', v: t.v };
      if (t.t === 'range') return { k: 'range', v: t.v };
      if (t.t === 'sheet') { const u = next(); return { k: 'xref', sheet: t.v, v: u ? u.v : '' }; }
      if (t.t === 'fn') { next(); const args = []; if (!isOp(')')) { for (;;) { args.push(cmp()); if (isOp(',')) { next(); continue; } break; } } if (!isOp(')')) throw new Error('かっこが閉じていません'); next(); return { k: 'fn', n: t.v, a: args }; }
      if (t.t === 'op' && t.v === '(') { const e = cmp(); if (!isOp(')')) throw new Error('かっこが閉じていません'); next(); return e; }
      throw new Error('式を読めません');
    }
    const ast = cmp(); if (p < toks.length) throw new Error('式の終わりに余分な字があります'); return ast;
  }
  const PARSE_MEMO = {};
  function parseMemo(src) { if (!Object.prototype.hasOwnProperty.call(PARSE_MEMO, src)) { try { PARSE_MEMO[src] = { ast: parse(src) }; } catch (e) { PARSE_MEMO[src] = { error: String(e.message || e) }; } } return PARSE_MEMO[src]; }
  function toNum(v) {
    if (errOf(v)) return v;
    if (v === undefined || v === null || v === '') return 0;
    if (typeof v === 'number') return v;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (isDateVal(v)) return serialOf(v.d);
    const s = String(v).trim().replace(/,/g, '');
    if (/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(s)) return Number(s);
    return Err(ERR.value);
  }
  /** 1つのシートの全部の式を計算する。get(ref) は値（式の答えを含む）を返す */
  function evaluator(template, cells) {
    const memo = {}, busy = {};
    function value(ref) {
      if (Object.prototype.hasOwnProperty.call(memo, ref)) return memo[ref];
      const c = cellContent(template, cells, ref);
      if (!c.f) { memo[ref] = c.v === undefined ? '' : c.v; return memo[ref]; }
      if (busy[ref]) return Err(ERR.ref);
      busy[ref] = true;
      const pm = parseMemo(c.f);
      let out;
      if (pm.error) out = Err(ERR.name); else { try { out = ev(pm.ast); } catch (e) { out = Err(ERR.value); } }
      if (Array.isArray(out)) out = out.length ? out[0] : 0;
      if (out === '' || out === undefined || out === null) out = 0; // 空のセルだけを指す式は 0（Excel と同じ）
      busy[ref] = false; memo[ref] = out; return out;
    }
    function rangeVals(s) { const g = parseRange(s); const out = []; for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) out.push(value(refOf(r, c))); return out; }
    function ev(n) {
      switch (n.k) {
        case 'num': return n.v;
        case 'str': return n.v;
        case 'err': return Err(n.v);
        case 'ref': { const v = value(n.v); return v; }
        case 'range': return rangeVals(n.v);
        case 'xref': return Err(ERR.ref); // ほかのシート・ほかの冊は指さない（型で外した）
        case 'neg': { const a = toNum(ev1(n.a)); return errOf(a) ? a : -a; }
        case 'bin': return bin(n.o, ev1(n.l), ev1(n.r));
        case 'fn': return fn(n.n, n.a);
        default: return Err(ERR.value);
      }
    }
    function ev1(n) { const v = ev(n); return Array.isArray(v) ? (v.length ? v[0] : 0) : v; }
    function bin(o, a, b) {
      if (errOf(a)) return a; if (errOf(b)) return b;
      if (o === '&') return String(a === undefined ? '' : (isDateVal(a) ? serialOf(a.d) : a)) + String(b === undefined ? '' : (isDateVal(b) ? serialOf(b.d) : b));
      if (['=', '<>', '<', '>', '<=', '>='].indexOf(o) >= 0) {
        const na = typeof a === 'number' || isDateVal(a) || a === '' ? toNum(a) : a, nb = typeof b === 'number' || isDateVal(b) || b === '' ? toNum(b) : b;
        const x = typeof na === 'string' ? na.toUpperCase() : na, y = typeof nb === 'string' ? nb.toUpperCase() : nb;
        switch (o) { case '=': return x === y; case '<>': return x !== y; case '<': return x < y; case '>': return x > y; case '<=': return x <= y; default: return x >= y; }
      }
      const x = toNum(a), y = toNum(b); if (errOf(x)) return x; if (errOf(y)) return y;
      switch (o) { case '+': return x + y; case '-': return x - y; case '*': return x * y; case '/': return y === 0 ? Err(ERR.div0) : x / y; case '^': return Math.pow(x, y); default: return Err(ERR.value); }
    }
    function fn(name, args) {
      if (name === 'SUM') { let s = 0; for (let i = 0; i < args.length; i++) { const v = ev(args[i]); const list = Array.isArray(v) ? v : [v]; for (let k = 0; k < list.length; k++) { const x = list[k]; if (errOf(x)) return x; if (typeof x === 'number') s += x; else if (isDateVal(x)) s += serialOf(x.d); else if (!Array.isArray(v) && x !== '' && x !== undefined) { const n = toNum(x); if (errOf(n)) return n; s += n; } } } return s; }
      if (name === 'IFERROR') { const v = ev1(args[0]); return errOf(v) ? (args[1] ? ev1(args[1]) : '') : v; }
      if (name === 'IF') { const c = ev1(args[0]); if (errOf(c)) return c; const t = typeof c === 'boolean' ? c : (typeof c === 'number' ? c !== 0 : (c === '' ? false : null)); if (t === null) return Err(ERR.value); return t ? (args[1] ? ev1(args[1]) : true) : (args[2] ? ev1(args[2]) : false); }
      if (name === 'ROUND' || name === 'ROUNDDOWN' || name === 'ROUNDUP') { const x = toNum(ev1(args[0])), d = toNum(args[1] ? ev1(args[1]) : 0); if (errOf(x)) return x; const f = Math.pow(10, d); return name === 'ROUND' ? Math.round(x * f) / f : (name === 'ROUNDDOWN' ? Math.trunc(x * f) / f : Math.sign(x) * Math.ceil(Math.abs(x) * f) / f); }
      if (name === 'MAX' || name === 'MIN' || name === 'AVERAGE') { const nums = []; args.forEach((a) => { const v = ev(a); (Array.isArray(v) ? v : [v]).forEach((x) => { if (typeof x === 'number') nums.push(x); }); }); if (!nums.length) return name === 'AVERAGE' ? Err(ERR.div0) : 0; return name === 'MAX' ? Math.max.apply(null, nums) : (name === 'MIN' ? Math.min.apply(null, nums) : nums.reduce((s, x) => s + x, 0) / nums.length); }
      return Err(ERR.name);
    }
    return { value: value };
  }
  /** 全部の式の答え {ref: 値} */
  function evaluateAll(template, cells) {
    const e = evaluator(template, cells); const out = {};
    const refs = {}; Object.keys(template.cells).forEach((r) => { refs[r] = 1; }); Object.keys(cells || {}).forEach((r) => { refs[r] = 1; });
    Object.keys(refs).forEach((r) => { const c = cellContent(template, cells, r); if (c.f) out[r] = e.value(r); });
    return out;
  }
  function errText(v) { return errOf(v) || null; }

  // ---------------------------------------------------------------- 表示形式（型で使う物と、よくある物）
  function splitSections(fmt) { const out = []; let cur = '', q = false, br = 0; for (let i = 0; i < fmt.length; i++) { const ch = fmt[i]; if (ch === '"') q = !q; if (!q && ch === '\\') { cur += ch + (fmt[i + 1] || ''); i++; continue; } if (!q && ch === '[') br++; if (!q && ch === ']') br--; if (!q && br === 0 && ch === ';') { out.push(cur); cur = ''; continue; } cur += ch; } out.push(cur); return out; }
  function fmtNumberPart(n, part) {
    let color = null; part = part.replace(/\[(Red|Blue|Green|Black|White|Magenta|Cyan|Yellow|Color\d+)\]/gi, (m, c) => { color = c.toLowerCase(); return ''; }).replace(/\[[^\]]*\]/g, '');
    // 字（"…"・\x・_x）と数の部分を分ける
    let out = '', numPat = '', i = 0, placedNum = false, pre = '', post = '';
    const lits = [];
    while (i < part.length) {
      const ch = part[i];
      if (ch === '"') { const j = part.indexOf('"', i + 1); lits.push(part.slice(i + 1, j < 0 ? part.length : j)); i = j < 0 ? part.length : j + 1; (placedNum ? (post += lits[lits.length - 1]) : (pre += lits[lits.length - 1])); continue; }
      if (ch === '\\') { (placedNum ? (post += part[i + 1] || '') : (pre += part[i + 1] || '')); i += 2; continue; }
      if (ch === '_') { (placedNum ? (post += ' ') : (pre += ' ')); i += 2; continue; }
      if (ch === '*') { i += 2; continue; }
      if ('0#?,.'.indexOf(ch) >= 0) { numPat += ch; placedNum = true; i++; continue; }
      if (ch === '%') { numPat += '%'; placedNum = true; i++; continue; }
      if (ch === '@') { i++; continue; }
      (placedNum ? (post += ch) : (pre += ch)); i++;
    }
    if (!numPat) return { text: pre + post, color: color };
    let v = n;
    if (numPat.indexOf('%') >= 0) v = v * 100;
    const dot = numPat.indexOf('.');
    const decPat = dot >= 0 ? numPat.slice(dot + 1).replace(/[^0#?]/g, '') : '';
    const minDec = (decPat.match(/0/g) || []).length, maxDec = decPat.length;
    const intPat = (dot >= 0 ? numPat.slice(0, dot) : numPat).replace(/%/g, '');
    const comma = intPat.indexOf(',') >= 0 && /[0#?],[0#?]/.test(intPat);
    let s = Math.abs(v).toFixed(maxDec);
    if (maxDec > minDec) { s = s.replace(/0+$/, (z) => z.slice(0, Math.max(0, z.length - (maxDec - minDec)))); if (/\.$/.test(s)) s = s.slice(0, -1); }
    let [ip, dp] = s.split('.');
    const minInt = (intPat.match(/0/g) || []).length;
    if (ip === '0' && minInt === 0) ip = '';
    while (ip.length < minInt) ip = '0' + ip;
    if (comma) ip = ip.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
    out = ip + (dp !== undefined && dp !== '' ? '.' + dp : (dot >= 0 && minDec > 0 ? '.' : '')) + (numPat.indexOf('%') >= 0 ? '%' : '');
    return { text: pre + out + post, color: color };
  }
  function fmtDate(serialOrIso, fmt) {
    if (serialOrIso === 0) return fmtParts({ y: 1900, m: 1, dd: 0, wd: 6 }, fmt); // Excel の 0 は「1900年1月0日」
    const iso = typeof serialOrIso === 'number' ? isoOfSerial(serialOrIso < 60 ? serialOrIso + 1 : serialOrIso) : String(serialOrIso).slice(0, 10); // 60 より前は1日ずれる（Excel は 1900年をうるう年と数える）
    const d = parseIso(iso); if (!d) return String(serialOrIso);
    return fmtParts({ y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, dd: d.getUTCDate(), wd: d.getUTCDay(), iso: iso }, fmt);
  }
  const ERAS = [['2019-05-01', '令和', 'R'], ['1989-01-08', '平成', 'H'], ['1926-12-25', '昭和', 'S'], ['1912-07-30', '大正', 'T'], ['1868-01-25', '明治', 'M']];
  function fmtParts(p, fmt) {
    const y = p.y, m = p.m, dd = p.dd, wd = p.wd, era = ERAS.filter((e) => (p.iso || '1900-01-01') >= e[0])[0] || ERAS[4], ey = y - Number(era[0].slice(0, 4)) + 1;
    let f = fmt.replace(/\[[^\]]*\]/g, '').replace(/;@$/, '');
    let out = '', i = 0;
    while (i < f.length) {
      const rest = f.slice(i);
      let mm;
      if (rest[0] === '"') { const j = f.indexOf('"', i + 1); out += f.slice(i + 1, j); i = j + 1; continue; }
      if (rest[0] === '\\') { out += rest[1] || ''; i += 2; continue; }
      if ((mm = /^(yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|aaaa|aaa|ggg|gg|g|ee|e)/i.exec(rest))) {
        const t = mm[0].toLowerCase();
        out += { yyyy: y, yy: String(y).slice(2), mmmm: m, mmm: m, mm: pad2(m), m: m, dddd: WD[wd] + '曜日', ddd: WD[wd], dd: pad2(dd), d: dd, aaaa: WD[wd] + '曜日', aaa: WD[wd], ggg: era[1], gg: era[1][0], g: era[2], ee: pad2(ey), e: ey }[t];
        i += mm[0].length; continue;
      }
      out += rest[0]; i++;
    }
    return out;
  }
  function isDateFmt(fmt) { const f = String(fmt || '').replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, ''); return /[ymd]/i.test(f) && !/[0#?]/.test(f.replace(/[ymd]/gi, '')) || /^m\/d/.test(f); }
  /** 表示の字と色（Excel の見え方に近づける） */
  function formatValue(v, fmt) {
    fmt = fmt || 'General';
    const e = errOf(v); if (e) return { text: e, color: null, align: 'center' };
    if (v === '' || v === undefined || v === null) return { text: '', color: null };
    if (typeof v === 'boolean') return { text: v ? 'TRUE' : 'FALSE', color: null, align: 'center' };
    if (isDateVal(v)) return { text: isDateFmt(fmt) ? fmtDate(v.d, fmt) : String(serialOf(v.d)), color: null, num: true };
    if (typeof v === 'number') {
      if (isDateFmt(fmt)) return { text: fmtDate(v, fmt), color: null, num: true };
      if (fmt === 'General' || fmt === '@') { let s = String(Math.round(v * 1e10) / 1e10); if (s.length > 11 && Math.abs(v) >= 1) s = String(Number(v.toPrecision(10))); else if (s.length > 11) s = String(Number(v.toPrecision(9))); return { text: s, color: null, num: true }; }
      const secs = splitSections(fmt);
      let part = secs[0], n = v;
      if (v < 0 && secs.length > 1) { part = secs[1]; n = -v; }
      else if (v === 0 && secs.length > 2) part = secs[2];
      const r = fmtNumberPart(n, part);
      if (v < 0 && secs.length === 1) r.text = '-' + r.text;
      r.num = true;
      return r;
    }
    const secs = splitSections(fmt);
    if (secs.length >= 4 && secs[3].indexOf('@') >= 0) return { text: secs[3].replace(/"/g, '').replace('@', String(v)), color: null };
    return { text: String(v), color: null };
  }

  // ---------------------------------------------------------------- 打った字の読み方
  function zen2han(s) { return String(s).replace(/[０-９．，－＋]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0)).replace(/[ー−‐]/g, '-'); }
  /** 打った字 → 欄の値（数・日付・字・空）。fmt は欄の表示形式 */
  function readInput(text, fmt, today) {
    const raw = String(text === undefined || text === null ? '' : text);
    if (raw.length > TEXT_MAX) return { error: '長すぎます（' + TEXT_MAX + '字まで）' };
    if (raw.trim() === '') return { value: '' };
    if (/^[=＝]/.test(raw)) { const q = readFormula(raw); return q.error ? { error: q.error + '。字として書くときは、頭に \' を付けます' } : { value: { f: q.f } }; }
    if (/^'/.test(raw)) return { value: raw.slice(1) };
    const s = zen2han(raw.trim());
    if (/^[+-]?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?%?$/.test(s)) { let n = Number(s.replace(/[,%]/g, '')); if (/%$/.test(s)) n = Math.round(n / 100 * 1e12) / 1e12; return { value: n }; }
    let m;
    if ((m = /^(\d{4})[\/\-年](\d{1,2})[\/\-月](\d{1,2})日?$/.exec(s))) { const iso = m[1] + '-' + pad2(+m[2]) + '-' + pad2(+m[3]); if (parseIso(iso)) return { value: { d: iso } }; }
    if (isDateFmt(fmt) && (m = /^(\d{1,2})[\/月](\d{1,2})日?$/.exec(s))) { const y = (today || '2026-01-01').slice(0, 4); const iso = y + '-' + pad2(+m[1]) + '-' + pad2(+m[2]); if (parseIso(iso)) return { value: { d: iso } }; }
    return { value: raw };
  }
  const FNS = ['SUM', 'IF', 'IFERROR', 'ROUND', 'ROUNDDOWN', 'ROUNDUP', 'MAX', 'MIN', 'AVERAGE'];
  /** 打った式を確かめる: この画面で計算できる物だけ（同じシートの欄・決まった関数・四則・比べ）。{f} か {error} */
  function readFormula(text) {
    const f = '=' + String(text).trim().replace(/^[=＝]/, '').replace(/"[^"]*"|[^"]+/g, (m) => (m[0] === '"' ? m : zen2han(m.normalize('NFKC')).toUpperCase()));
    if (f.length > 300) return { error: '式が長すぎます（300字まで）' };
    try {
      const toks = tokenize(f), bad = toks.filter((t) => t.t === 'fn' && FNS.indexOf(t.v) < 0)[0];
      if (bad) return { error: bad.v + ' は使えません（使えるのは ' + FNS.join('・') + '）' };
      if (toks.some((t) => t.t === 'sheet')) return { error: 'ほかのシートは指せません' };
      if (toks.some((t) => t.t === 'err')) return { error: '式の中にエラーの字があります' };
      parse(f);
    } catch (e) { return { error: '式を読めません（打ちまちがいがないか見てください）' }; }
    return { f: f };
  }
  /** 欄の値 → 数式バー・入力の字 */
  function editText(v) { if (v === undefined || v === null) return ''; if (isDateVal(v)) { const p = v.d.slice(0, 10).split('-'); return p[0] + '/' + Number(p[1]) + '/' + Number(p[2]); } if (isFormulaVal(v)) return v.f; return String(v); }
  function sameValue(a, b) { return JSON.stringify(a === undefined ? '' : a) === JSON.stringify(b === undefined ? '' : b); }

  /** 窓口で確かめる: 届いた変更の形（欄の鍵・値）。書ける欄だけ。{ok, list|error} */
  function validChanges(template, cells, changes) {
    if (!Array.isArray(changes) || !changes.length || changes.length > 300) return { error: '変更の形を確かめられません。' };
    const seen = {}; const list = []; const grown = countsOf(template, cells).count, blocks = template.blocks || [];
    changes.forEach((ch) => { const p = parseRef(String((ch || {}).ref || '')), b = p && p.r >= 1000 ? blockAt(blocks, p.r) : -1; if (b >= 0 && p.r % 1000 <= ADD_MAX) grown[b] = Math.max(grown[b], p.r % 1000); }); // まだ足していない行に打った分も、足した形で見る
    const x = expand(template, grown), shown = x.cells(cells);
    for (let i = 0; i < changes.length; i++) {
      const ch = changes[i] || {};
      const ref = String(ch.ref || '');
      if (!parseRef(ref) || /\$/.test(ref) || seen[ref]) return { error: '欄の番地を確かめられません。', cell: ref };
      seen[ref] = 1;
      const cb = countIndex(ref), kind = cb >= 0 ? (cb < blocks.length ? 'count' : 'outside') : cellKind(x.t, shown, x.viewRef(ref));
      if (kind === 'auto') return { error: 'この欄は窓口が決めます。', cell: ref };
      if (kind === 'covered' || kind === 'outside') return { error: '書けない欄です。', cell: ref };
      let v = ch.value;
      if (v === null || v === undefined) v = '';
      if (kind === 'count') { if (!Number.isInteger(v) || v < 0 || v > ADD_MAX) return { error: '足せる行は ' + ADD_MAX + ' 行までです。', cell: ref }; }
      else if (isFormulaVal(v)) { const q = readFormula(v.f); if (q.error) return { error: q.error, cell: ref }; v = { f: q.f }; }
      else
      if (typeof v === 'string') { if (v.length > TEXT_MAX) return { error: '長すぎます。', cell: ref }; if (/^[=+\-@]/.test(v) && !/^[+-]?\d/.test(v)) { /* 字として持つ（式にしない） */ } }
      else if (typeof v === 'number') { if (!isFinite(v)) return { error: '数を確かめられません。', cell: ref }; }
      else if (isDateVal(v)) { if (!parseIso(String(v.d).slice(0, 10))) return { error: '日付を確かめられません。', cell: ref }; v = { d: String(v.d).slice(0, 10) }; }
      else if (typeof v !== 'boolean') return { error: '値の形を確かめられません。', cell: ref };
      const base = ch.base === undefined || ch.base === null ? 0 : Number(ch.base);
      if (!Number.isInteger(base) || base < 0) return { error: '世代を確かめられません。', cell: ref };
      list.push({ ref: ref, value: v, base: base, over: ch.over === true }); // over＝重なりを見て「自分の値で上書き」を選んだ印（記録の名前だけ。世代は同じに比べる）
    }
    return { ok: true, list: list };
  }

  /**
   * 変更の記録を1件、順に当てる（保存・読み込み・まとめ直しの3か所で同じ物を使う）。
   *   state = {cells, rev, by}・list = [[欄, 値, 読んだ世代], …]。読んだ世代が今と違えば重なり＝当てない。
   *   同じ値なら世代を上げない。返す物は list と同じ並び。
   */
  function applyChanges(state, list, who, at) {
    const has = (o, k) => Object.prototype.hasOwnProperty.call(o, k);
    return list.map((ch) => {
      const ref = ch[0], value = ch[1], base = Number(ch[2]) || 0, cur = Number(state.rev[ref] || 0);
      const before = has(state.cells, ref) ? state.cells[ref] : undefined;
      if (before !== undefined && sameValue(before, value)) return { ref: ref, rev: cur, ok: true, same: true, before: before };
      if (cur !== base) return { ref: ref, rev: cur, ok: false, before: before };
      state.cells[ref] = value; state.rev[ref] = cur + 1; state.by[ref] = [who, at];
      return { ref: ref, rev: cur + 1, ok: true, before: before };
    });
  }
  /** 週×部門の欄の全部を、表のセルに入る長さの字に分ける（字の組の真ん中では切らない） */
  function packState(state, pieceChars) {
    const who = [], by = {};
    Object.keys(state.by || {}).forEach((ref) => { const b = state.by[ref]; let i = who.indexOf(b[0]); if (i < 0) { who.push(b[0]); i = who.length - 1; } by[ref] = [i, b[1]]; });
    const text = JSON.stringify({ cells: state.cells || {}, rev: state.rev || {}, who: who, by: by });
    const out = []; let p = 0;
    while (p < text.length) { let e = Math.min(text.length, p + pieceChars); const c = text.charCodeAt(e - 1); if (e < text.length && c >= 0xD800 && c <= 0xDBFF) e -= 1; out.push(text.slice(p, e)); p = e; }
    return out;
  }
  function unpackState(pieces) {
    const text = pieces.join(''); if (!text) return { cells: {}, rev: {}, by: {} };
    const o = JSON.parse(text); const by = {};
    Object.keys(o.by || {}).forEach((ref) => { const b = o.by[ref]; by[ref] = [(o.who || [])[b[0]] || '', b[1]]; });
    return { cells: o.cells || {}, rev: o.rev || {}, by: by };
  }

  /** 新しい週の欄: 前の週の欄を写し、窓口が決める欄は新しい週の値にする */
  function newWeekCells(template, prevCells, fy, w, range) {
    const out = {}; Object.keys(prevCells || {}).forEach((k) => { out[k] = prevCells[k]; });
    const auto = template.auto || {};
    Object.keys(auto).forEach((ref) => {
      if (auto[ref] === '週') out[ref] = Number(w);
      if (auto[ref] === '今期の初日') out[ref] = { d: range.start };
      if (auto[ref] === '今期の末日') out[ref] = { d: range.end };
      if (auto[ref] === '昨年の初日') out[ref] = { d: addDays(range.start, -364) };
      if (auto[ref] === '昨年の末日') out[ref] = { d: addDays(range.end, -364) };
      if (auto[ref] === '題') out[ref] = titleOf(cellContent(template, prevCells, ref).v, w, range);
    });
    return out;
  }
  // ---------------------------------------------------------------- 商品名の欄と、番号の欄（候補から選ぶ）
  //   行＝単品計画のかたまり（1つめ）の行。name＝商品名の列・no＝番号の列。
  //   side＝番号の欄が、印刷の外の空いている列にある部門（今の冊に番号の列が無い）。番号と名前を組で入れる（「0216033 ミニトマト」）＝店内の番号は、番号だけでは品が決まらない。
  //   side でない部門は、今の冊の A列（JAN）。hero＝イチオシの商品名の欄 → JAN の欄（無ければ空）
  const freshPick = { name: 'A', no: 'Q', side: true, hero: { C6: '' } }, janPick = (hero) => ({ name: 'B', no: 'A', side: false, hero: hero });
  const PICKS = {
    '野菜': freshPick, '果実': freshPick, '精肉': freshPick, '鮮魚': freshPick, '塩干': freshPick, '惣菜': freshPick, '米飯': freshPick,
    '加工肉': { name: 'A', no: 'R', side: true, hero: { C6: 'L10' } },
    '和': janPick({ C6: '', K6: '' }), '洋': janPick({ C6: '', K6: '' }), '一食': janPick({ E6: '', G6: '', I6: '', K6: '', M6: '' }), '菓子': janPick({ C6: '' })
  };
  /** 候補から選べる部門か */
  function pickable(dept) { return Object.prototype.hasOwnProperty.call(PICKS, dept); }
  /** その欄（型の番地）が、商品名か番号の欄なら {field: 'name'か'no', name, no, side, hero}。違えば null */
  function pickAt(dept, template, ref) {
    const k = PICKS[dept], p = parseRef(ref); if (!k || !p) return null;
    if (Object.prototype.hasOwnProperty.call(k.hero, ref)) return { field: 'name', name: ref, no: k.hero[ref], side: false, hero: true };
    const col = colName(p.c); if ((col !== k.name && col !== k.no) || blockAt((template.blocks || []).slice(0, 1), p.r) !== 0) return null;
    return { field: col === k.name ? 'name' : 'no', name: k.name + p.r, no: k.no + p.r, side: k.side, hero: false };
  }
  /** 単品計画の、商品名か番号の入っている行 [{row, name, no, nameRef, noRef, side}]（型の番地・上から） */
  function planRows(dept, template, cells) {
    const k = PICKS[dept], b = (template.blocks || [])[0]; if (!k || !b) return [];
    const rows = [], n = countsOf(template, cells).count[0], text = (ref) => { const c = cellContent(template, cells, ref); return c.f || c.v === undefined || isDateVal(c.v) ? '' : String(c.v).trim(); };
    for (let r = b.first; r <= b.last; r++) rows.push(r); for (let i = 1; i <= n; i++) rows.push(1000 + i);
    return rows.map((r) => ({ row: r, name: text(k.name + r), no: text(k.no + r), nameRef: k.name + r, noRef: k.no + r, side: k.side })).filter((x) => (x.name && !/^[.．・0]$/.test(x.name)) || x.no);
  }
  /** 計画書に書いた商品 [[名前, 番号の欄の字], …]（単品計画の行とイチオシ。次の週から、候補のいちばん上に出す） */
  function writtenOf(dept, template, cells) {
    const k = PICKS[dept]; if (!k) return []; const out = [], named = {}, seen = {};
    const add = (name, no) => { name = String(name).replace(/[\t ]+/g, ' ').trim(); no = numberOf(no) ? String(no).trim().slice(0, 120) : ''; const key = name + '|' + no; if (!name || name.length > 80 || /[\r\n]/.test(name) || seen[key]) return; seen[key] = named[name] = true; out.push([name, no]); };
    planRows(dept, template, cells).forEach((x) => add(x.name, x.no));
    Object.keys(k.hero).forEach((ref) => { const c = cellContent(template, cells, ref); if (c.f || typeof c.v !== 'string' || named[c.v.replace(/[\t ]+/g, ' ').trim()]) return; add(c.v, k.hero[ref] ? cellContent(template, cells, k.hero[ref]).v : ''); }); // 2つの品を改行で並べたイチオシは、拾わない
    return out;
  }
  /** 番号の欄の字 → 番号だけ（「0216033 ミニトマト」→「0216033」）。数字でも分類でもなければ '' */
  function numberOf(text) { const m = /^\s*(\d{7,14}|分類\d{2}-\d{2}(?:-\d{2})?)(?:\.0)?(?=\s|$)/.exec(String(text === undefined || text === null ? '' : text).normalize('NFKC')); return m ? m[1] : ''; }

  /** 運営の題: 「第39週 … 12/21（月）～12/27（日）」の、週の番号と2つの日付だけを替える */
  function titleOf(text, w, range) {
    let n = 0;
    return String(text === undefined ? '' : text).replace(/第\s*[0-9０-９]+\s*週/, '第' + w + '週').replace(/\d{1,2}\/\d{1,2}\s*[（(][日月火水木金土][）)]/g, (m) => (n < 2 ? mdw(n++ ? range.end : range.start) : m));
  }
  /** 見える週の並びと公開の印を、短い字にする（画面と窓口で同じなら、週の一覧は変わっていない） */
  function weeksSig(weeks) { const s = (weeks || []).map(function (x) { return x.key + (x.published ? '+' : '-'); }).join('|'); let h = 2166136261; for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 16777619); } return (weeks || []).length + '.' + (h >>> 0).toString(36); }
  /** シートの名前: 型が持つ名前（今の冊のまま。'ｗ野菜'・'W（和）'）の前に週の番号を付ける。運営は番号なし */
  function sheetName(dept, w, title) { return dept === '運営' ? '運営' : w + (title || 'ｗ' + dept); }
  function bookName(fy, w) { return w + 'w（北関東）' + fy + '.xlsx'; }

  root.Md52Core = {
    DEPTS: DEPTS, TEXT_MAX: TEXT_MAX, ADD_MAX: ADD_MAX, PAPER: PAPER,
    weekKey: weekKey, parseWeekKey: parseWeekKey, weekRange: weekRange, validFyStart: validFyStart, weekLabel: weekLabel, mdw: mdw, addDays: addDays, parseIso: parseIso,
    colNum: colNum, colName: colName, parseRef: parseRef, refOf: refOf, parseRange: parseRange, mergeMap: mergeMap, dims: dims,
    serialOf: serialOf, isoOfSerial: isoOfSerial, isFormulaVal: isFormulaVal, isDateVal: isDateVal, cellContent: cellContent, cellKind: cellKind, styleIndex: styleIndex,
    parse: parse, evaluator: evaluator, evaluateAll: evaluateAll, errOf: errOf, errText: errText,
    formatValue: formatValue, isDateFmt: isDateFmt, readInput: readInput, readFormula: readFormula, editText: editText, sameValue: sameValue,
    countRef: countRef, countIndex: countIndex, countsOf: countsOf, expand: expand, layoutOf: layoutOf, labelOf: labelOf, fillFormulas: fillFormulas, rowPt: rowPt,
    validChanges: validChanges, applyChanges: applyChanges, packState: packState, unpackState: unpackState,
    newWeekCells: newWeekCells, pickable: pickable, pickAt: pickAt, planRows: planRows, writtenOf: writtenOf, numberOf: numberOf, weeksSig: weeksSig, sheetName: sheetName, bookName: bookName
  };
})(typeof window !== 'undefined' ? window : (typeof globalThis !== 'undefined' ? globalThis : this));
