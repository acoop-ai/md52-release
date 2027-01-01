// 表の画面（Excel と同じ見た目・同じ打ち方）。データからの描画は textContent だけ（innerHTML に値を入れない）。
//   打ち方: セルを選んでそのまま打つ（日本語の変換もそのまま）／F2・2回押しで中を直す／Enter で下へ・Tab で右へ／Delete で消す／Esc でやめる
//   数式バー: 選んだセルの全文（式なら式）。書ける週なら、ここでも直せる。
//   式の欄: 打ち始め・Delete・貼り付けでは消えない（まちがって消さない）。直すときは、F2・2回押し・数式バー。
//   画像・図形: 掛けるセルとずれで置く（Excel と同じ）。1つの物の中に、絵・四角・線が何個も入る。書ける人は、掴んで動かす・角で大きさ・× で外す。
(function (root) {
  'use strict';
  const C = root.Md52Core;
  const EMU = 9525;
  const PAL = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF', '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99', '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];
  function tint(hex, t) {
    if (!t) return hex;
    let r = parseInt(hex.slice(0, 2), 16) / 255, g = parseInt(hex.slice(2, 4), 16) / 255, b = parseInt(hex.slice(4, 6), 16) / 255;
    const mx = Math.max(r, g, b), mn = Math.min(r, g, b); let h = 0, s = 0, l = (mx + mn) / 2;
    if (mx !== mn) { const d = mx - mn; s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn); h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : (mx === g ? (b - r) / d + 2 : (r - g) / d + 4); h /= 6; }
    l = t < 0 ? l * (1 + t) : l * (1 - t) + t;
    const f = (p, q, x) => { if (x < 0) x += 1; if (x > 1) x -= 1; if (x < 1 / 6) return p + (q - p) * 6 * x; if (x < 1 / 2) return q; if (x < 2 / 3) return p + (q - p) * (2 / 3 - x) * 6; return p; };
    if (s === 0) r = g = b = l; else { const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q; r = f(p, q, h + 1 / 3); g = f(p, q, h); b = f(p, q, h - 1 / 3); }
    const hx = (v) => Math.round(Math.max(0, Math.min(1, v)) * 255).toString(16).padStart(2, '0');
    return hx(r) + hx(g) + hx(b);
  }
  function colorOf(c, theme, fallback) {
    if (!c) return fallback;
    if (c.rgb) return '#' + String(c.rgb).slice(-6);
    if (c.theme !== undefined) { const base = (theme || [])[Number(c.theme)] || '000000'; return '#' + tint(base, Number(c.tint || 0)); }
    if (c.indexed !== undefined) { const i = Number(c.indexed); return i === 64 ? fallback : '#' + (PAL[i] || '000000'); }
    return fallback;
  }
  const BORDER = { thin: '1px solid', hair: '1px dotted', medium: '2px solid', thick: '3px solid', double: '3px double', dotted: '1px dotted', dashed: '1px dashed', mediumDashed: '2px dashed', dashDot: '1px dashed', mediumDashDot: '2px dashed', dashDotDot: '1px dotted', slantDashDot: '2px dashed' };
  function fontFamily(name) { const n = String(name || ''); if (/ゴシック|Gothic/i.test(n)) return '"' + n + '","MS PGothic","Yu Gothic",sans-serif'; if (/明朝|Mincho/i.test(n)) return '"' + n + '","MS PMincho","Yu Mincho",serif'; return '"' + n + '","Yu Gothic",sans-serif'; }
  function borderCss(b, theme) { return (BORDER[b.style] || '1px solid') + ' ' + colorOf(b.color, theme, '#000'); }
  function cssRule(cls, st, theme) {
    const p = [];
    const f = st.font || {};
    if (f.name) p.push('font-family:' + fontFamily(f.name));
    if (f.sz) p.push('font-size:' + f.sz + 'pt');
    if (f.b) p.push('font-weight:700');
    if (f.i) p.push('font-style:italic');
    if (f.u || f.strike) p.push('text-decoration:' + (f.u ? 'underline ' : '') + (f.strike ? 'line-through' : ''));
    p.push('color:' + colorOf(f.color, theme, '#000'));
    const fl = st.fill || {};
    if (fl.type === 'solid' && fl.fg) p.push('background-color:' + colorOf(fl.fg, theme, '#fff'), 'background-image:none');
    const b = st.border || {};
    ['left', 'right', 'top', 'bottom'].forEach((s) => { if (b[s] && b[s].style) p.push('border-' + s + ':' + borderCss(b[s], theme)); });
    if (st.h === 'center' || st.h === 'centerContinuous') p.push('text-align:center'); else if (st.h === 'right') p.push('text-align:right'); else if (st.h === 'left') p.push('text-align:left');
    if (st.v === 'top') p.push('vertical-align:top'); else if (st.v === 'center') p.push('vertical-align:middle');
    if (st.indent) p.push('padding-left:' + (2 + st.indent * 9) + 'px');
    return '.' + cls + '{' + p.join(';') + '}';
  }
  const sheetsOf = []; // [{key, sheet}] 新しく使った順
  function injectStyles(t) {
    const key = 'g' + C.DEPTS.indexOf(t.dept) + '-' + String(t.version).replace(/[^A-Za-z0-9-]/g, '') + (t.look ? 'v' : '');
    const i = sheetsOf.findIndex((x) => x.key === key); if (i >= 0) { sheetsOf.unshift(sheetsOf.splice(i, 1)[0]); return key; }
    const sheet = new CSSStyleSheet();
    (t.styles.css || []).forEach((st, n) => { try { sheet.insertRule(cssRule(key + '-' + n, st, t.themeColors), sheet.cssRules.length); } catch (e) { /* 読めない書式は飛ばす（見た目だけ） */ } });
    sheetsOf.unshift({ key, sheet }); if (sheetsOf.length > 16) sheetsOf.pop();
    document.adoptedStyleSheets = sheetsOf.map((x) => x.sheet); return key;
  }
  function px(n) { return Math.round(n) + 'px'; }

  function create(scroll, opts) {
    const st = { t: null, cells: {}, values: {}, editable: false, reason: '', sel: { r: 1, c: 1 }, editing: false, mode: '', zoom: 1, images: [], imgData: {}, imgEditable: false, td: {}, colX: [], colW: [], rowY: [], rowH: [], key: '' };
    const inner = document.createElement('div'); inner.className = 'grid-inner';
    const table = document.createElement('table'); table.className = 'sheet';
    const selBox = document.createElement('div'); selBox.className = 'sel-box';
    const edge = document.createElement('div'); edge.className = 'print-edge';
    const imgs = document.createElement('div'); imgs.className = 'imgs';
    const editor = document.createElement('textarea'); editor.className = 'editor'; editor.setAttribute('aria-label', 'セルに打つ'); editor.spellcheck = false;
    const sug = document.createElement('div'); sug.className = 'sug'; sug.id = 'sug'; sug.hidden = true; sug.setAttribute('role', 'listbox'); sug.setAttribute('aria-label', '商品の候補'); // 候補の一覧（商品名・番号の欄で打っている間だけ）
    inner.append(table, edge, imgs, selBox, editor, sug);
    scroll.replaceChildren(inner);
    let conflictBox = null;

    function load(o) {
      st.t = o.template; st.cells = o.cells || {}; st.values = o.values || C.evaluateAll(st.t, st.cells); st.editable = Boolean(o.editable); st.reason = o.reason || '';
      st.key = injectStyles(st.t); st.headW = o.blocks && o.blocks.length ? 74 : 36; // 行番号の列（行を足す釦がある表は、その分だけ広く）
      inner.style.zoom = '1'; build(); inner.style.zoom = String(st.zoom); // 寸法は、いつも 100% で測る（縮めた表示のまま測ると、丸めで画像の場所がずれる）
      setBlocks(o.blocks || []);
      setImages(o.images || [], o.imgData || {}, Boolean(o.imgEditable));
      const p = o.place; st.picked = Boolean(p && p.picked); // 自分で欄を選んだか（画像を貼る場所・行を足すかたまりを決めるのに使う）
      select(p ? p.r : 6, p ? p.c : 3, true);
      if (p && p.x !== undefined) { const at = p.top ? st.rowY[p.top.r] : undefined; scroll.scrollLeft = p.x; scroll.scrollTop = p.y + (at === undefined ? 0 : (at - p.top.y) * st.zoom); } else if (!p) { scroll.scrollLeft = 0; scroll.scrollTop = 0; }
    }
    /** 行を足す・しまう釦: かたまり（商品の行など）のいちばん下の行番号の横に出す。しまえるのは、足した行が空のときだけ */
    function setBlocks(list) {
      const sig = JSON.stringify(list); if (st.blockSig === sig && table.querySelector('.rowadd')) return; st.blockSig = sig;
      table.querySelectorAll('.rowadd').forEach((b) => b.remove()); table.querySelectorAll('th.has-add').forEach((x) => x.classList.remove('has-add'));
      const mk = (text, title, run) => { const b = document.createElement('button'); b.type = 'button'; b.textContent = text; b.title = title; b.setAttribute('aria-label', title); b.addEventListener('mousedown', (e) => e.preventDefault()); b.addEventListener('click', (e) => { e.stopPropagation(); run(); }); return b; };
      list.forEach((q, i) => {
        const tr = table.tBodies[0].rows[q.last - 1]; if (!tr) return; const th = tr.cells[0]; th.classList.add('has-add');
        const box = document.createElement('span'); box.className = 'rowadd';
        if (q.spare) box.append(mk('−', '「' + q.name + '」の、いちばん下の空の行をしまう', () => opts.onDropRow(i)));
        box.append(mk('＋行', '「' + q.name + '」に1行足す', () => opts.onAddRow(i))); th.append(box);
      });
    }
    function showSel() { keepVisible(rectOf(selRef())); }
    function place() { return { r: st.sel.r, c: st.sel.c, picked: Boolean(st.picked), x: scroll.scrollLeft, y: scroll.scrollTop, top: topRow() }; }
    /** いちばん上に見えている行と、その位置（上の行が増減しても、見ている所を動かさないため） */
    function topRow() { const y = scroll.scrollTop / st.zoom + (st.rowY[1] || 0); let r = 1; while (r + 1 < st.rowY.length && st.rowY[r + 1] <= y) r++; return { r, y: st.rowY[r] || 0 }; }
    function colWidthPx(c) {
      const cols = st.t.cols || []; const sf = st.t.sheetFormatPr || {};
      let w = Number(sf.defaultColWidth || 8.43);
      for (let i = 0; i < cols.length; i++) if (c >= Number(cols[i].min) && c <= Number(cols[i].max)) { if (cols[i].hidden === '1') return 0; w = Number(cols[i].width); }
      return Math.trunc((256 * w + 16) / 256 * 8); // Excel の幅 → 点の数（標準の字＝游ゴシック 11 の、数字1つの幅 8 点）
    }
    function rowHeightPx(r) { const ra = (st.t.rows || {})[r] || {}; if (ra.hidden === '1') return 0; const sf = st.t.sheetFormatPr || {}; const pt = Number(ra.ht || sf.defaultRowHeight || 15); return Math.round(pt * 96 / 72); }
    function build() {
      const d = C.dims(st.t); const mm = C.mergeMap(st.t);
      const pa = st.t.page && st.t.page.printArea ? C.parseRange(st.t.page.printArea) : null;
      st.td = {}; table.replaceChildren();
      const cg = document.createElement('colgroup'); const c0 = document.createElement('col'); c0.style.width = px(st.headW); cg.append(c0);
      st.colW = [0]; let total = st.headW; for (let c = 1; c <= d.cols; c++) { const w = colWidthPx(c); st.colW[c] = w; total += w; const col = document.createElement('col'); col.style.width = px(w); cg.append(col); }
      table.append(cg);
      table.style.width = px(total); // 決めた幅で並べる（中の字の長さで広げない）
      const thead = document.createElement('thead'); const hr = document.createElement('tr');
      const corner = document.createElement('th'); corner.className = 'corner'; hr.append(corner);
      for (let c = 1; c <= d.cols; c++) { const th = document.createElement('th'); th.textContent = C.colName(c); th.dataset.c = c; hr.append(th); }
      thead.append(hr); table.append(thead);
      const tb = document.createElement('tbody');
      for (let r = 1; r <= d.rows; r++) {
        const tr = document.createElement('tr'); const h = rowHeightPx(r);
        tr.style.height = px(h); if (!h) tr.style.display = 'none';
        const th = document.createElement('th'); th.textContent = r; th.dataset.r = r; if (h && h < 16) th.style.fontSize = px(Math.max(5, h - 5)); tr.append(th); // 低い行を、番号の字で押し広げない
        for (let c = 1; c <= d.cols; c++) {
          const ref = C.refOf(r, c);
          if (mm.covered[ref]) continue;
          const td = document.createElement('td'); td.dataset.ref = ref;
          const g = mm.master[ref]; if (g) { if (g.c2 > g.c1) td.colSpan = g.c2 - g.c1 + 1; if (g.r2 > g.r1) td.rowSpan = g.r2 - g.r1 + 1; mergedEdge(td, C.refOf(g.r1, g.c2), 'right'); mergedEdge(td, C.refOf(g.r2, g.c1), 'bottom'); }
          if (pa && (r > pa.r2 || c > pa.c2)) td.classList.add('out-print');
          tr.append(td); st.td[ref] = td;
          paint(ref);
        }
        tb.append(tr);
      }
      table.append(tb);
      measure();
      fixOverflow();
      edge.style.display = pa ? '' : 'none'; if (pa) { edge.style.left = '0px'; edge.style.top = '0px'; edge.style.width = px(st.colX[pa.c2] + st.colW[pa.c2]); edge.style.height = px(st.rowY[pa.r2] + st.rowH[pa.r2]); }
    }
    /** 結んだ欄の右と下の罫線は、端の欄の書式が持っている */
    function mergedEdge(td, ref, side) { const b = ((st.t.styles.css[styleOf(ref)] || {}).border || {})[side]; if (b && b.style) td.style[side === 'right' ? 'borderRight' : 'borderBottom'] = borderCss(b, st.t.themeColors); }
    function measure() {
      const ths = table.tHead.rows[0].cells; st.colX = [0];
      for (let c = 1; c < ths.length; c++) st.colX[c] = ths[c].offsetLeft;
      st.rowY = [0]; st.rowH = [0];
      const rows = table.tBodies[0].rows;
      for (let i = 0; i < rows.length; i++) { const th = rows[i].cells[0]; st.rowY[i + 1] = rows[i].style.display === 'none' ? (st.rowY[i] || 0) + (st.rowH[i] || 0) : rows[i].offsetTop; st.rowH[i + 1] = rows[i].style.display === 'none' ? 0 : rows[i].offsetHeight; }
    }
    function styleOf(ref) { return C.styleIndex(st.t, ref); }
    function paint(ref) {
      const td = st.td[ref]; if (!td) return;
      const s = styleOf(ref); const css = st.t.styles.css[s] || {};
      const kind = C.cellKind(st.t, st.cells, ref);
      td.className = st.key + '-' + s + (css.wrap ? ' wrap' : '') + (td.classList.contains('out-print') ? ' out-print' : '') + ' k-' + kind;
      const content = C.cellContent(st.t, st.cells, ref);
      const v = content.f ? st.values[ref] : content.v;
      const f = C.formatValue(v === undefined ? '' : v, css.fmt);
      td.replaceChildren();
      if (f.text !== '') { const span = document.createElement('span'); span.className = 'cv'; span.textContent = f.text; if (f.color) span.style.color = f.color === 'red' ? '#d00' : f.color; td.append(span); }
      if (!css.h || css.h === 'general') td.style.textAlign = f.num ? 'right' : (f.align || 'left');
      td.dataset.empty = f.text === '' ? '1' : ''; td.dataset.num = f.num ? '1' : ''; td.dataset.full = ''; td.title = '';
    }
    /** 字が右の空いたセルへはみ出す（Excel と同じ）。次の字のあるセルで止まる */
    function fixOverflow(rowsOnly) {
      const d = C.dims(st.t); const mm = C.mergeMap(st.t), tight = [];
      for (let r = 1; r <= d.rows; r++) {
        if (rowsOnly && rowsOnly.indexOf(r) < 0) continue;
        for (let c = 1; c <= d.cols; c++) {
          const ref = C.refOf(r, c); const td = st.td[ref]; if (!td) continue;
          td.classList.remove('ov');
          const span = td.firstChild;
          if (span && ((st.t.styles.css[styleOf(ref)] || {}).shrink || td.dataset.num === '1')) { if (td.dataset.full) { span.textContent = td.dataset.full; td.dataset.full = ''; td.title = ''; } span.style.fontSize = ''; tight.push({ ref, td, span }); }
          if (!span || td.classList.contains('wrap') || mm.master[ref]) { if (span) span.style.maxWidth = ''; continue; }
          const h = (st.t.styles.css[styleOf(ref)] || {}).h; // 型の書式から決める（getComputedStyle を1セルずつ呼ぶと、描くたびに全部を測り直して遅い）
          const align = !h || h === 'general' ? td.style.textAlign : (h === 'left' ? 'left' : h);
          if (align !== 'left' && align !== 'start') { span.style.maxWidth = ''; continue; }
          let w = st.colW[c] - 4;
          for (let k = c + 1; k <= d.cols; k++) { const n = C.refOf(r, k); if (mm.covered[n] || mm.master[n]) break; const nt = st.td[n]; if (!nt || nt.dataset.empty !== '1') break; w += st.colW[k]; }
          if (w > st.colW[c]) { td.classList.add('ov'); span.style.maxWidth = px(w); } else span.style.maxWidth = '';
        }
      }
      // 欄に入らない字: 「縮めて表示」の欄は字を小さく・数は ###（途中で切れた数を、正しい数と読まないように）。先に全部測ってから、まとめて直す
      tight.forEach((o) => { o.need = o.span.scrollWidth; o.room = Math.max(4, rectW(o.ref) - 5); });
      tight.forEach((o) => {
        if (o.need <= o.room) return;
        if ((st.t.styles.css[styleOf(o.ref)] || {}).shrink) o.span.style.fontSize = Math.max(30, Math.floor(o.room / o.need * 100)) + '%';
        else { o.td.dataset.full = o.span.textContent; o.td.title = o.span.textContent; o.span.textContent = '#'.repeat(Math.max(1, Math.floor(o.room / 9))); }
      });
    }
    function rectW(ref) { const p = C.parseRef(ref), g = C.mergeMap(st.t).master[ref] || { c1: p.c, c2: p.c }; let w = 0; for (let c = g.c1; c <= g.c2; c++) w += st.colW[c]; return w; }
    function update(cells, values, refs) {
      st.cells = cells; st.values = values;
      const rows = {};
      (refs || Object.keys(st.td)).forEach((ref) => { paint(ref); const p = C.parseRef(ref); if (p) rows[p.r] = 1; });
      fixOverflow(Object.keys(rows).map(Number));
      showFx();
    }
    function flash(refs) { refs.forEach((ref) => { const td = st.td[ref]; if (!td) return; td.classList.remove('flash'); void td.offsetWidth; td.classList.add('flash'); setTimeout(() => td.classList.remove('flash'), 1700); }); }
    // ---------------------------------------------------------------- 選ぶ・動く
    function masterOf(r, c) { const ref = C.refOf(r, c); const m = C.mergeMap(st.t).covered[ref]; return m ? C.parseRef(m) : { r, c }; }
    function rectOf(ref) {
      const p = C.parseRef(ref); const g = C.mergeMap(st.t).master[ref] || { r1: p.r, c1: p.c, r2: p.r, c2: p.c };
      const left = st.colX[g.c1], top = st.rowY[g.r1];
      let w = 0, h = 0; for (let c = g.c1; c <= g.c2; c++) w += st.colW[c]; for (let r = g.r1; r <= g.r2; r++) h += st.rowH[r];
      return { left, top, width: w, height: h };
    }
    function select(r, c, noScroll) {
      const d = C.dims(st.t);
      r = Math.max(1, Math.min(d.rows, r)); c = Math.max(1, Math.min(d.cols, c));
      const m = masterOf(r, c); st.sel = m;
      const ref = C.refOf(m.r, m.c); const rc = rectOf(ref);
      Object.assign(selBox.style, { left: px(rc.left - 1), top: px(rc.top - 1), width: px(rc.width + 1), height: px(rc.height + 1) });
      if (!st.editing) Object.assign(editor.style, { left: px(rc.left), top: px(rc.top), width: px(Math.max(rc.width, 60)), height: px(Math.max(rc.height, 22)) });
      table.querySelectorAll('th.cur').forEach((x) => x.classList.remove('cur'));
      const hc = table.tHead.rows[0].cells[m.c]; if (hc) hc.classList.add('cur');
      const hr = table.tBodies[0].rows[m.r - 1]; if (hr) hr.cells[0].classList.add('cur');
      if (!noScroll) keepVisible(rc);
      showFx();
      if (opts.onSelect) opts.onSelect(ref);
    }
    function keepVisible(rc) {
      const z = st.zoom; const headH = 22 * z, headW = st.headW * z;
      const L = rc.left * z, T = rc.top * z, R = (rc.left + rc.width) * z, B = (rc.top + rc.height) * z;
      if (L < scroll.scrollLeft + headW) scroll.scrollLeft = L - headW; else if (R > scroll.scrollLeft + scroll.clientWidth) scroll.scrollLeft = R - scroll.clientWidth + 4;
      if (T < scroll.scrollTop + headH) scroll.scrollTop = T - headH; else if (B > scroll.scrollTop + scroll.clientHeight) scroll.scrollTop = B - scroll.clientHeight + 4;
    }
    function move(dr, dc) {
      const ref = C.refOf(st.sel.r, st.sel.c); const g = C.mergeMap(st.t).master[ref] || { r1: st.sel.r, c1: st.sel.c, r2: st.sel.r, c2: st.sel.c };
      let r = dr > 0 ? g.r2 + dr : (dr < 0 ? g.r1 + dr : st.sel.r), c = dc > 0 ? g.c2 + dc : (dc < 0 ? g.c1 + dc : st.sel.c);
      while (dr && st.rowH[r] === 0 && r > 1 && r < C.dims(st.t).rows) r += dr;
      st.picked = true; select(r, c);
    }
    function selRef() { return C.refOf(st.sel.r, st.sel.c); }
    function kindOf(ref) { return C.cellKind(st.t, st.cells, ref); }
    /** 直せるか（F2・2回押し・数式バー）。式の欄も直せる */
    function canEdit(ref) { const k = kindOf(ref); return st.editable && (k === 'input' || k === 'formula'); }
    /** そのまま打てるか（打ち始め・Delete・貼り付け）。型の式がある欄は、まちがって消さないように止める */
    function canType(ref) { return canEdit(ref) && !(kindOf(ref) === 'formula' && (st.t.cells[ref] || {}).f); }
    function whyNot(ref) { if (!st.editable) return st.reason || 'この週は読むだけです'; const k = kindOf(ref); return k === 'formula' ? '式の欄です。直すときは F2（か2回押し）' : (k === 'auto' ? 'この欄は自動で決まります（週・日付）' : '書けない欄です'); }
    function ownText(ref) { const c = C.cellContent(st.t, st.cells, ref); return c.f ? c.f : C.editText(c.v); }
    // ---------------------------------------------------------------- 数式バー
    const fxRef = document.getElementById('fx-ref'), fxIn = document.getElementById('fx-input'), fxNote = document.getElementById('fx-note');
    function showFx() {
      const ref = selRef(); const c = C.cellContent(st.t, st.cells, ref);
      fxRef.textContent = ref;
      if (document.activeElement !== fxIn) fxIn.value = c.f ? c.f : C.editText(c.v);
      fxIn.readOnly = !canEdit(ref);
      fxNote.textContent = !canEdit(ref) ? whyNot(ref) : (canType(ref) ? (opts.noteOf ? opts.noteOf(ref) : '') : '式の欄です（ここか F2 で直せます・空にすると元の式に戻ります）');
    }
    fxIn.addEventListener('keydown', (e) => {
      if (e.isComposing) return;
      if (e.key === 'Enter') { e.preventDefault(); const ref = selRef(); if (canEdit(ref)) opts.onCommit(ref, fxIn.value); focusGrid(); move(1, 0); }
      else if (e.key === 'Escape') { e.preventDefault(); showFx(); focusGrid(); }
    });
    // ---------------------------------------------------------------- 打つ
    function begin(mode, text) {
      const ref = selRef();
      if (!(mode === 'edit' ? canEdit(ref) : canType(ref))) { opts.onToast(whyNot(ref)); editor.value = ''; return false; }
      st.editing = true; st.mode = mode; st.editRef = ref; // 打っている欄は、打ち始めに決める
      const rc = rectOf(ref);
      Object.assign(editor.style, { left: px(rc.left), top: px(rc.top), width: px(Math.max(rc.width, 120)), height: px(Math.max(rc.height, 24)) });
      const css = st.t.styles.css[styleOf(ref)] || {};
      editor.style.fontSize = css.font && css.font.sz ? css.font.sz + 'pt' : '11pt';
      editor.classList.add('on');
      if (text !== undefined) editor.value = text;
      return true;
    }
    function end(commit) {
      if (!st.editing) return;
      const ref = st.editRef; const text = editor.value; hideSug();
      st.editing = false; st.mode = ''; editor.classList.remove('on'); editor.value = '';
      if (commit) opts.onCommit(ref, text);
      select(st.sel.r, st.sel.c, true);
    }
    function focusGrid() { editor.focus({ preventScroll: true }); }
    // ---------------------------------------------------------------- 候補から選ぶ（中身は opts.suggest が渡す）
    //   ↓ で候補へ・Enter か押すと選ぶ。候補へ動かしていなければ、Enter は打ったまま。Esc は候補だけを閉じる（もう一度で、打つのをやめる）
    //   置く所は、打っている欄の右（日本語の変換の小窓は、欄のすぐ下に出る）。右に入らなければ左、それも無理なら下
    const SUG_W = 430, SUG_ROW = 44, SUG_FOOT = 24; let sugItems = [], sugAt = -1, composing = false, hold = false;
    function hideSug() { if (!sug.hidden) { sug.hidden = true; sug.replaceChildren(); editor.removeAttribute('aria-activedescendant'); } sugItems = []; sugAt = -1; }
    function showSug() {
      const got = st.editing && opts.suggest ? opts.suggest(st.editRef, editor.value) : null;
      if (!got || (!got.items.length && !got.note)) { hideSug(); return; }
      sugItems = got.items; sugAt = -1; editor.removeAttribute('aria-activedescendant');
      const span = (cls, text) => { const s = document.createElement('span'); s.className = cls; s.textContent = text; return s; };
      const list = document.createElement('div'); list.className = 'sug-list';
      sugItems.forEach((it, i) => {
        const o = document.createElement('div'); o.className = 'sug-row'; o.id = 'sug-' + i; o.setAttribute('role', 'option'); o.setAttribute('aria-selected', 'false');
        const top = document.createElement('div'); top.className = 'sug-name'; const nm = span('sug-t', ''); nm.title = it.title;
        if (it.hl && it.hl[1] > it.hl[0]) { const m = document.createElement('mark'); m.textContent = it.title.slice(it.hl[0], it.hl[1]); nm.append(it.title.slice(0, it.hl[0]), m, it.title.slice(it.hl[1])); } else nm.textContent = it.title;
        top.append(nm); if (it.tag) top.append(span('sug-tag' + (it.kind ? ' ' + it.kind : ''), it.tag)); o.append(top, span('sug-sub', it.sub || ''));
        o.addEventListener('click', () => pickSug(i, 0)); list.append(o);
      });
      sug.replaceChildren(list); sug.append(span('sug-foot', got.note || (sugItems.length + '件・↓ で選ぶ・Enter は打ったまま')));
      const z = st.zoom, rc = rectOf(st.editRef), w = Math.max(rc.width, 120), vl = scroll.scrollLeft / z, vt = scroll.scrollTop / z, vw = scroll.clientWidth / z, vh = scroll.clientHeight / z;
      const need = sugItems.length * SUG_ROW + SUG_FOOT + 4; let left = rc.left + w + 8, top = rc.top, h = Math.min(need, 468, vh - 34);
      if (left + SUG_W > vl + vw - 4) { if (rc.left - SUG_W - 8 >= vl + st.headW) left = rc.left - SUG_W - 8; else { left = Math.max(vl + 4, Math.min(rc.left, vl + vw - SUG_W - 4)); top = rc.top + Math.max(rc.height, 24) + 4; h = Math.min(h, Math.max(vt + vh - top - 6, 120)); } }
      if (top !== rc.top + Math.max(rc.height, 24) + 4) top = Math.max(vt + 26, Math.min(top, vt + vh - h - 6)); // 下で切れるときは、入る所まで上げる
      Object.assign(sug.style, { left: px(left), top: px(top), width: px(SUG_W), height: px(h) }); sug.hidden = false;
    }
    function moveSug(d) {
      const rows = sug.querySelectorAll('.sug-row'); if (sugAt >= 0) { rows[sugAt].classList.remove('on'); rows[sugAt].setAttribute('aria-selected', 'false'); }
      sugAt = Math.max(-1, Math.min(sugItems.length - 1, sugAt + d)); if (sugAt < 0) { editor.removeAttribute('aria-activedescendant'); return; }
      const o = rows[sugAt]; o.classList.add('on'); o.setAttribute('aria-selected', 'true'); editor.setAttribute('aria-activedescendant', o.id);
      const box = sug.firstChild; if (o.offsetTop < box.scrollTop) box.scrollTop = o.offsetTop; else if (o.offsetTop + o.offsetHeight > box.scrollTop + box.clientHeight) box.scrollTop = o.offsetTop + o.offsetHeight - box.clientHeight;
    }
    function pickSug(i, dr, dc) {
      const it = sugItems[i], ref = st.editRef; if (!it || !st.editing) return;
      if (composing) { hold = true; editor.blur(); setTimeout(() => { hold = false; if (!st.editing) editor.value = ''; }, 0); } // 変換の途中で押したとき: 変換の字を捨ててから入れる
      end(false); opts.onPick(ref, it.value); focusGrid(); if (dr || dc) move(dr || 0, dc || 0);
    }
    sug.addEventListener('mousedown', (e) => e.preventDefault()); // 押しても、打つ欄から離れない（離れると、打ったままの字が入る）
    editor.addEventListener('compositionend', () => { composing = false; });
    editor.addEventListener('compositionstart', () => { composing = true; if (!st.editing) { if (!begin('enter')) { /* 書けない欄: 変換を捨てる */ } } });
    editor.addEventListener('input', () => { if (hold) return; if (!st.editing) { const t = editor.value; editor.value = ''; if (!begin('enter', t)) return; } showSug(); });
    editor.addEventListener('keydown', (e) => {
      if (e.isComposing || e.keyCode === 229) return;
      const k = e.key;
      if (st.editing) {
        if (sugItems.length && !e.altKey) {
          if (k === 'ArrowDown' || (k === 'ArrowUp' && sugAt >= 0)) { e.preventDefault(); moveSug(k === 'ArrowDown' ? 1 : -1); return; }
          if ((k === 'Enter' || k === 'Tab') && sugAt >= 0) { e.preventDefault(); if (k === 'Enter') pickSug(sugAt, 1); else pickSug(sugAt, 0, 1); return; }
        }
        if (k === 'Escape' && !sug.hidden) { e.preventDefault(); hideSug(); return; }
        if (k === 'Enter' && e.altKey) { e.preventDefault(); const s = editor.selectionStart; editor.value = editor.value.slice(0, s) + '\n' + editor.value.slice(editor.selectionEnd); editor.selectionStart = editor.selectionEnd = s + 1; return; }
        if (k === 'Enter') { e.preventDefault(); end(true); move(e.shiftKey ? -1 : 1, 0); return; }
        if (k === 'Tab') { e.preventDefault(); end(true); move(0, e.shiftKey ? -1 : 1); return; }
        if (k === 'Escape') { e.preventDefault(); end(false); return; }
        if (st.mode === 'enter' && /^Arrow/.test(k)) { e.preventDefault(); end(true); move(k === 'ArrowDown' ? 1 : (k === 'ArrowUp' ? -1 : 0), k === 'ArrowRight' ? 1 : (k === 'ArrowLeft' ? -1 : 0)); return; }
        return;
      }
      if (/^Arrow/.test(k)) { e.preventDefault(); move(k === 'ArrowDown' ? 1 : (k === 'ArrowUp' ? -1 : 0), k === 'ArrowRight' ? 1 : (k === 'ArrowLeft' ? -1 : 0)); return; }
      if (k === 'Enter') { e.preventDefault(); move(e.shiftKey ? -1 : 1, 0); return; }
      if (k === 'Tab') { e.preventDefault(); move(0, e.shiftKey ? -1 : 1); return; }
      if (k === 'F2') { e.preventDefault(); if (begin('edit', ownText(selRef()))) { editor.selectionStart = editor.selectionEnd = editor.value.length; } return; }
      if (k === 'Delete' || k === 'Backspace') { e.preventDefault(); const ref = selRef(); if (canType(ref)) opts.onCommit(ref, ''); else opts.onToast(whyNot(ref)); return; }
      if ((e.ctrlKey || e.metaKey) && (k === 'c' || k === 'C')) { e.preventDefault(); const c = C.cellContent(st.t, st.cells, selRef()); const v = c.f ? st.values[selRef()] : c.v; const text = C.formatValue(v === undefined ? '' : v, (st.t.styles.css[styleOf(selRef())] || {}).fmt).text; if (navigator.clipboard) navigator.clipboard.writeText(text).catch(() => {}); opts.onToast('写しました'); return; }
    });
    editor.addEventListener('paste', (e) => {
      if (st.editing) return;
      e.preventDefault();
      const text = (e.clipboardData && e.clipboardData.getData('text/plain')) || '';
      const files = Array.from((e.clipboardData && e.clipboardData.files) || []).filter((f) => /^image\//.test(f.type));
      if (!text.trim() && files.length) { if (opts.onPasteImages) opts.onPasteImages(files); return; } // Excel の欄を写すと、字と、その見た目の絵の両方が来る → 字を貼る
      if (!text) return;
      const rows = text.replace(/\r?\n$/, '').split(/\r?\n/).map((l) => l.split('\t'));
      const list = []; let skipped = 0;
      rows.forEach((row, i) => row.forEach((v, j) => { const m = masterOf(st.sel.r + i, st.sel.c + j); const ref = C.refOf(m.r, m.c); if (canType(ref)) list.push([ref, v]); else skipped++; }));
      if (opts.onCommitMany) opts.onCommitMany(list); else list.forEach(([ref, v]) => opts.onCommit(ref, v));
      if (skipped) opts.onToast('式・自動・書けない欄 ' + skipped + ' か所は飛ばしました');
    });
    editor.addEventListener('blur', () => { if (st.editing && !hold) end(true); });
    function cellFromEvent(e) { const td = e.target.closest && e.target.closest('td[data-ref]'); return td ? C.parseRef(td.dataset.ref) : null; }
    table.addEventListener('mousedown', (e) => { const p = cellFromEvent(e); if (!p) return; e.preventDefault(); if (st.editing) end(true); st.picked = true; select(p.r, p.c); focusGrid(); });
    table.addEventListener('dblclick', (e) => { const p = cellFromEvent(e); if (!p) return; if (begin('edit', ownText(selRef()))) { editor.focus(); editor.selectionStart = editor.selectionEnd = editor.value.length; } });
    scroll.addEventListener('focus', () => focusGrid());
    // ---------------------------------------------------------------- 画像
    function anchorRect(a) {
      const left = (st.colX[a.from.col + 1] || 0) + a.from.colOff / EMU, top = (st.rowY[a.from.row + 1] || 0) + a.from.rowOff / EMU;
      let w, h;
      if (a.ext && a.ext.cx) { w = a.ext.cx / EMU; h = a.ext.cy / EMU; }
      else { w = (st.colX[a.to.col + 1] || 0) + a.to.colOff / EMU - left; h = (st.rowY[a.to.row + 1] || 0) + a.to.rowOff / EMU - top; }
      if (a.to && a.tag !== 'oneCellAnchor') { w = (st.colX[a.to.col + 1] || 0) + a.to.colOff / EMU - left; h = (st.rowY[a.to.row + 1] || 0) + a.to.rowOff / EMU - top; }
      return { left, top, width: Math.max(8, w), height: Math.max(8, h) };
    }
    /** 位置 → 掛けるセルとずれ。g＝貼った時の表の寸法（縮めている間に週・部門を替えても、貼った所に付く） */
    function anchorOf(left, top, w, h, g) {
      g = g || st;
      const at = (xs, ws, v) => { let i = 1; while (i + 1 < xs.length && xs[i + 1] <= v) i++; return { i, off: Math.max(0, Math.round((v - xs[i]) * EMU)) }; };
      const fc = at(g.colX, g.colW, left), fr = at(g.rowY, g.rowH, top), tc = at(g.colX, g.colW, left + w), tr = at(g.rowY, g.rowH, top + h);
      return { from: { col: fc.i - 1, colOff: fc.off, row: fr.i - 1, rowOff: fr.off }, to: { col: tc.i - 1, colOff: tc.off, row: tr.i - 1, rowOff: tr.off }, ext: { cx: Math.round(w * EMU), cy: Math.round(h * EMU) } };
    }
    function geometry() { return { colX: st.colX.slice(), colW: st.colW.slice(), rowY: st.rowY.slice(), rowH: st.rowH.slice() }; }
    function printArea() { const pg = st.t.page || {}, d = C.dims(st.t); return (pg.printArea && C.parseRange(pg.printArea)) || { r1: 1, c1: 1, r2: d.rows, c2: d.cols }; }
    /** 画面の点 → 表の中の位置（画像を落とした所） */
    function pointAt(x, y) { const b = inner.getBoundingClientRect(); return { left: Math.max(0, (x - b.left) / st.zoom), top: Math.max(0, (y - b.top) / st.zoom) }; }
    /** 画像を置き始める所: 落とした点 → 選んだ欄 → どれも無ければ、売場の画像の欄（byButton＝貼る釦のときは、画像の欄の中を選んでいるときだけ、その欄） */
    function imageSpot(point, byButton) {
      const a = printArea(), right = st.colX[a.c2] + st.colW[a.c2], area = st.t.imageArea || { r1: a.r1, r2: a.r2, c: 1 };
      if (point) return { left: point.left, top: point.top, right };
      const own = st.picked && (!byButton || (st.sel.r >= area.r1 && st.sel.r <= area.r2));
      const rc = rectOf(own ? selRef() : C.refOf(area.r1 + 1, area.c)); return { left: rc.left, top: rc.top, right };
    }
    const SVG = 'http://www.w3.org/2000/svg';
    function svgEl(tag, at) { const e = document.createElementNS(SVG, tag); Object.keys(at).forEach((k) => e.setAttribute(k, at[k])); return e; }
    /** 物の中身: 部品（位置は枠の割合）を、重なりの順に置く */
    function drawItems(box, items, rc) {
      items.forEach((p) => {
        let w = p.w * rc.width, h = p.h * rc.height, x = p.x * rc.width, y = p.y * rc.height; const quarter = ((p.rot || 0) % 180 + 180) % 180;
        if (items.length === 1 && p.w === 1 && p.h === 1 && quarter >= 45 && quarter < 135) { x += (w - h) / 2; y += (h - w) / 2; const t = w; w = h; h = t; } // 横に倒した物は、Excel では、枠の縦と横が入れ替わって入っている
        const el = document.createElement('div'); el.className = 'it';
        const pc = (v, whole) => (whole ? v / whole * 100 : 0) + '%';
        Object.assign(el.style, { left: pc(x, rc.width), top: pc(y, rc.height), width: pc(w, rc.width), height: pc(h, rc.height) });
        const tf = (p.rot ? 'rotate(' + p.rot + 'deg) ' : '') + (p.fh ? 'scaleX(-1) ' : '') + (p.fv ? 'scaleY(-1)' : ''); if (tf && p.k !== 'line') el.style.transform = tf;
        if (p.k === 'pic') picture(el, p, h); else shape(el, p, w, h);
        box.append(el);
      });
    }
    function picture(el, p, h) {
      el.classList.add('pic'); if (p.round) el.style.borderRadius = p.round === 2 ? '50%' : px(Math.min(24, h * 0.12));
      if (p.ln) { el.style.outline = Math.max(1, p.ln.w) + 'px solid #' + p.ln.c; el.style.outlineOffset = -Math.max(1, p.ln.w) / 2 + 'px'; }
      const src = st.imgData[p.sha];
      if (!src) { const ld = document.createElement('div'); ld.className = 'ld'; ld.textContent = src === '' ? '画像がありません' : '画像を読み込み中…'; el.append(ld); return; }
      const im = document.createElement('img'); im.src = src; im.alt = '売場の画像'; el.append(im);
      if (p.crop) { const kw = 1 - p.crop[0] - p.crop[2], kh = 1 - p.crop[1] - p.crop[3]; if (kw > 0 && kh > 0) Object.assign(im.style, { left: -p.crop[0] / kw * 100 + '%', top: -p.crop[1] / kh * 100 + '%', width: 100 / kw + '%', height: 100 / kh + '%' }); }
    }
    const DASH = { dash: [4, 3], sysDash: [3, 1], lgDash: [8, 3], dot: [1, 3], sysDot: [1, 1], dashDot: [4, 3, 1, 3], lgDashDot: [8, 3, 1, 3], sysDashDot: [3, 1, 1, 1] };
    /** 線・四角・丸・吹き出し（SVG）と、その中の字 */
    function shape(el, p, w, h) {
      w = Math.max(w, 1); h = Math.max(h, 1);
      const svg = svgEl('svg', { viewBox: '0 0 ' + w + ' ' + h, preserveAspectRatio: 'none' }), ln = p.ln || {}, lw = ln.w || 0;
      const at = { fill: p.fill ? '#' + p.fill : 'none', stroke: lw ? '#' + ln.c : 'none', 'stroke-width': lw }; if (ln.d && DASH[ln.d]) at['stroke-dasharray'] = DASH[ln.d].map((v) => v * Math.max(1, lw)).join(' ');
      if (p.k === 'line') {
        const flat = (v) => (v <= 1 ? 0 : v), W = flat(w), H = flat(h), a = [p.fh ? W : 0, p.fv ? H : 0], b = [p.fh ? 0 : W, p.fv ? 0 : H];
        svg.append(svgEl('line', Object.assign({ x1: a[0], y1: a[1], x2: b[0], y2: b[1] }, at)));
        const head = (tip, from) => { const d = Math.hypot(tip[0] - from[0], tip[1] - from[1]) || 1, ux = (tip[0] - from[0]) / d, uy = (tip[1] - from[1]) / d, L = Math.max(6, lw * 3.5), s = L * 0.5; svg.append(svgEl('polygon', { points: [[tip[0], tip[1]], [tip[0] - ux * L - uy * s, tip[1] - uy * L + ux * s], [tip[0] - ux * L + uy * s, tip[1] - uy * L - ux * s]].map((q) => q.join(',')).join(' '), fill: '#' + ln.c })); };
        if (ln.head) head(a, b); if (ln.tail) head(b, a);
      } else if (p.k === 'ellipse') svg.append(svgEl('ellipse', Object.assign({ cx: w / 2, cy: h / 2, rx: w / 2, ry: h / 2 }, at)));
      else if (p.k === 'callout') svg.append(svgEl('path', Object.assign({ d: calloutPath(w, h, p.adj || [-0.2, 0.62]), 'stroke-linejoin': 'round' }, at)));
      else svg.append(svgEl('rect', Object.assign({ x: 0, y: 0, width: w, height: h, rx: p.k === 'round' ? Math.min(w, h) / 6 : 0 }, at)));
      el.append(svg); if (!p.text) return;
      const tx = document.createElement('div'); tx.className = 'tx va-' + p.va;
      p.text.forEach((q) => { const d = document.createElement('div'); d.className = 'al-' + q.a; q.r.forEach((r) => { const sp = document.createElement('span'); sp.textContent = r.t; if (r.s) sp.style.fontSize = r.s + 'pt'; if (r.b) sp.style.fontWeight = '700'; if (r.c) sp.style.color = '#' + r.c; d.append(sp); }); if (!q.r.length) d.append('\u00a0'); tx.append(d); });
      el.append(tx);
    }
    /** 吹き出し: 四角の、先に近い辺から三角を出す（Excel の決まりと同じ向き） */
    function calloutPath(w, h, adj) {
      const tx = w / 2 + adj[0] * w, ty = h / 2 + adj[1] * h, r = Math.min(w, h) / 6, side = Math.abs(adj[0]) * w > Math.abs(adj[1]) * h ? (adj[0] < 0 ? 'l' : 'r') : (adj[1] < 0 ? 't' : 'b');
      const u = (v, len) => { const c = v < len / 2 ? len * 0.17 : len * 0.58; return [c, c + len * 0.25]; }, [x1, x2] = u(tx, w), [y1, y2] = u(ty, h), tip = 'L' + tx + ' ' + ty;
      return 'M' + r + ' 0' + (side === 't' ? 'L' + x1 + ' 0' + tip + 'L' + x2 + ' 0' : '') + 'L' + (w - r) + ' 0Q' + w + ' 0 ' + w + ' ' + r + (side === 'r' ? 'L' + w + ' ' + y1 + tip + 'L' + w + ' ' + y2 : '') + 'L' + w + ' ' + (h - r) + 'Q' + w + ' ' + h + ' ' + (w - r) + ' ' + h
        + (side === 'b' ? 'L' + x2 + ' ' + h + tip + 'L' + x1 + ' ' + h : '') + 'L' + r + ' ' + h + 'Q0 ' + h + ' 0 ' + (h - r) + (side === 'l' ? 'L0 ' + y2 + tip + 'L0 ' + y1 : '') + 'L0 ' + r + 'Q0 0 ' + r + ' 0Z';
    }
    function setImages(list, data, editable) {
      if (st.drag) { st.later = [list, data, editable]; return; } // 掴んでいる間は描き直さない（手から離れてしまう）。離したら描く
      st.images = list; st.imgData = data || {}; st.imgEditable = editable; // data＝絵の指紋 → 中身（中身が '' の絵は、置き場に無かった物）
      imgs.replaceChildren();
      list.forEach((img) => {
        const rc = anchorRect(img);
        const box = document.createElement('div'); box.className = 'img-box' + (editable ? ' edit' : ''); box.dataset.id = img.id;
        Object.assign(box.style, { left: px(rc.left), top: px(rc.top), width: px(rc.width), height: px(rc.height) });
        if (img.note) { const nt = document.createElement('div'); nt.className = 'nt' + (img.err ? ' err' : ''); nt.textContent = img.note; if (img.err) { const b = document.createElement('button'); b.type = 'button'; b.className = 'btn btn-small'; b.textContent = 'もう一度'; b.addEventListener('pointerdown', (e) => e.stopPropagation()); b.addEventListener('click', (e) => { e.stopPropagation(); if (opts.onImageRetry) opts.onImageRetry(img); }); nt.append(b); } box.append(nt); }
        drawItems(box, img.items || [], rc);
        if (editable) {
          const hd = document.createElement('div'); hd.className = 'h'; hd.title = '掴んで大きさを変える'; box.append(hd);
          const x = document.createElement('button'); x.className = 'x'; x.type = 'button'; x.textContent = '×'; x.title = '画像を外す'; box.append(x);
          x.addEventListener('click', (e) => { e.stopPropagation(); if (opts.onImageDelete) opts.onImageDelete(img); });
          let drag = null;
          box.addEventListener('pointerdown', (e) => {
            if (e.target === x) return;
            e.preventDefault(); box.setPointerCapture(e.pointerId); imgs.querySelectorAll('.img-box.on').forEach((b) => b.classList.remove('on')); box.classList.add('on');
            drag = { x: e.clientX, y: e.clientY, l: parseFloat(box.style.left), t: parseFloat(box.style.top), w: parseFloat(box.style.width), h: parseFloat(box.style.height), resize: e.target === hd, moved: false }; st.drag = true;
          });
          box.addEventListener('pointermove', (e) => {
            if (!drag) return; const dx = (e.clientX - drag.x) / st.zoom, dy = (e.clientY - drag.y) / st.zoom; if (Math.abs(dx) + Math.abs(dy) > 2) drag.moved = true;
            if (drag.resize) { const k = Math.max(0.1, (drag.w + dx) / drag.w); box.style.width = px(drag.w * k); box.style.height = px(drag.h * k); }
            else { box.style.left = px(Math.max(0, drag.l + dx)); box.style.top = px(Math.max(0, drag.t + dy)); }
          });
          box.addEventListener('pointerup', () => {
            if (!drag) return; const d = drag; drag = null; st.drag = false; const late = st.later; st.later = null; if (!d.moved) { if (late) setImages(late[0], late[1], late[2]); return; }
            const a = anchorOf(parseFloat(box.style.left), parseFloat(box.style.top), parseFloat(box.style.width), parseFloat(box.style.height));
            if (opts.onImageMove) opts.onImageMove(img, a);
          });
          box.addEventListener('pointercancel', () => { if (!drag) return; drag = null; st.drag = false; st.later = null; setImages(st.images, st.imgData, st.imgEditable); });
        }
        imgs.append(box);
      });
    }
    /** 画像が見える所まで送る（貼った所が画面の外のとき） */
    function reveal(rc) { const z = st.zoom; if (rc.left * z < scroll.scrollLeft || rc.top * z < scroll.scrollTop || (rc.left + rc.width) * z > scroll.scrollLeft + scroll.clientWidth || (rc.top + rc.height) * z > scroll.scrollTop + scroll.clientHeight) keepVisible(rc); }
    // ---------------------------------------------------------------- 印刷（型の印刷の範囲を、型の用紙・向き・余白のまま1枚に収める。行と列の見出し・選んでいる枠・範囲の外は出さない）
    function printOn() {
      if (!st.t || st.print) return;
      const pg = st.t.page || {}, ps = pg.pageSetup || {}, pm = pg.pageMargins || {}, po = pg.printOptions || {}, a = printArea();
      const mm = (C.PAPER[ps.paperSize] || C.PAPER[9]).slice(); if (ps.orientation === 'landscape') mm.reverse();
      const x0 = st.colX[a.c1] - 2, y0 = st.rowY[a.r1] - 2, w = st.colX[a.c2] + st.colW[a.c2] - x0 + 2, h = st.rowY[a.r2] + st.rowH[a.r2] - y0 + 2; // 2＝ふちの太い罫線の分
      const W = Math.floor(mm[0] * 96 / 25.4), H = Math.floor(mm[1] * 96 / 25.4) - 1, m = (k) => Number(pm[k] || 0) * 96, iw = W - m('left') - m('right'), ih = H - m('top') - m('bottom');
      const k = Math.min(iw / w, ih / h, Number(ps.scale || 100) / 100);
      const css = (document.getElementById('main-css') || {}).sheet; css.insertRule('@page{size:' + mm[0] + 'mm ' + mm[1] + 'mm;margin:0}', css.cssRules.length);
      st.print = { css, rule: css.cssRules[css.cssRules.length - 1], x: scroll.scrollLeft, y: scroll.scrollTop, k };
      scroll.classList.add('printing'); scroll.scrollLeft = 0; scroll.scrollTop = 0;
      Object.assign(scroll.style, { left: (m('left') + (po.horizontalCentered === '1' ? (iw - w * k) / 2 : 0)) + 'px', top: (m('top') + (po.verticalCentered === '1' ? (ih - h * k) / 2 : 0)) + 'px', width: w * k + 'px', height: h * k + 'px' });
      inner.style.zoom = String(k); inner.style.marginLeft = -x0 + 'px'; inner.style.marginTop = -y0 + 'px';
    }
    function printOff() {
      const p = st.print; if (!p) return; st.print = null;
      for (let i = p.css.cssRules.length - 1; i >= 0; i--) if (p.css.cssRules[i] === p.rule) { p.css.deleteRule(i); break; }
      scroll.classList.remove('printing'); Object.assign(scroll.style, { left: '', top: '', width: '', height: '' });
      inner.style.marginLeft = ''; inner.style.marginTop = ''; inner.style.zoom = String(st.zoom); scroll.scrollLeft = p.x; scroll.scrollTop = p.y;
    }
    function setZoom(z) { st.zoom = z; inner.style.zoom = String(z); }
    function hideConflict() { if (conflictBox) { conflictBox.remove(); conflictBox = null; } }
    /** いま打っている欄（表か、上の数式バー）。打っていなければ空 */
    function editingRef() { return st.editing ? st.editRef : (document.activeElement === fxIn && !fxIn.readOnly ? selRef() : ''); }
    function showConflict(ref, name, text, actions) { // ref＝重なりの箱を出す欄・name＝人に見せる番地
      hideConflict();
      const rc = rectOf(ref); const box = document.createElement('div'); box.className = 'conflict';
      Object.assign(box.style, { left: px(rc.left), top: px(rc.top + rc.height + 4) });
      const head = document.createElement('b'); head.textContent = '⚠ ' + name + ' は、ほかの人が先に直しました'; box.append(head);
      const p = document.createElement('div'); p.textContent = text; box.append(p);
      const row = document.createElement('div'); row.className = 'row';
      actions.forEach((a) => { const b = document.createElement('button'); b.type = 'button'; b.className = 'btn btn-small' + (a.main ? ' btn-main' : ''); b.textContent = a.label; b.addEventListener('click', () => { hideConflict(); a.run(); focusGrid(); }); row.append(b); });
      box.append(row); inner.append(box); conflictBox = box;
    } // 選んでいる欄も、見えている所も動かさない（次の欄を押す・打つ途中に動くと、別の欄に字が入る）
    /** 重なりの知らせが見える所まで送る（利用者が押したとき） */
    function showConflictPlace() { if (!conflictBox) return; const b = conflictBox; keepVisible({ left: b.offsetLeft, top: b.offsetTop - 60, width: b.offsetWidth, height: b.offsetHeight + 60 }); }
    return { load, update, setBlocks, showSel, flash, select: (ref) => { const p = C.parseRef(ref); if (p) select(p.r, p.c); }, selRef, focus: focusGrid, refreshSuggest: () => { if (st.editing && !sug.hidden && sugAt < 0) showSug(); }, setImages, setZoom, showConflict, hideConflict, showConflictPlace, editingRef, anchorOf, rectOf, geometry, pointAt, imageSpot, reveal, printOn, printOff, commitEdit: () => end(true), imagesReady: () => Promise.all(Array.from(imgs.querySelectorAll('img')).map((im) => (im.decode ? im.decode().catch(() => {}) : null))), state: st, place, canType, measure: () => { measure(); setImages(st.images, st.imgData, st.imgEditable); } };
  }
  /** 冊で使う字の形を、返事を待つ間に読んでおく（はじめて表を並べるときに待たせない） */
  function warm() {
    const box = document.createElement('div'); Object.assign(box.style, { position: 'absolute', visibility: 'hidden', left: '0', top: '0', whiteSpace: 'nowrap' }); box.setAttribute('aria-hidden', 'true');
    ['游ゴシック', 'HGP創英角ﾎﾟｯﾌﾟ体', 'ＭＳ ゴシック', 'ＭＳ Ｐゴシック'].forEach((f) => ['400', '700'].forEach((w) => { const s = document.createElement('span'); Object.assign(s.style, { fontFamily: fontFamily(f), fontWeight: w, fontSize: '11pt' }); s.textContent = '今週の計画実績 0123456789.%¥～◆①あいアイabcABC'; box.append(s); }));
    document.body.append(box); void box.offsetWidth; box.remove();
  }
  root.Md52Sheet = { create, warm };
})(typeof window !== 'undefined' ? window : globalThis);
