// xlsx を書く部品（外の部品なし・zip は縮めない stored・CRC32 は自前）。番号表の xlsx-write.js から写し、
//   52週MD の型（元の冊の書式をそのまま写した物）・入力規則・絵の置き方（掛けるセルとずれ）・テーマ・行の高さ・印刷の設定を足した。
//   入れる物: [{ name, template, cells（その週の違い）, values（式の答え）, objects: [{ tag, editAs, from, to, ext, items, xml }], media: { 絵の指紋: { bytes, ext } } }]
//   xml＝元の冊の絵・図形・まとまりの形（絵は「sha:指紋」で指す）。無ければ（アプリで貼った絵）、1枚の絵として書く。同じ絵は、冊の中で1つのファイル
(function (root) {
  'use strict';
  const C = root.Md52Core;
  const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const PKG_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const CRC_TABLE = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc32(bytes) { let c = 0xFFFFFFFF; for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
  function dosTime(d) { return { time: (d.getHours() << 11) | (d.getMinutes() << 5) | Math.floor(d.getSeconds() / 2), date: ((Math.max(1980, d.getFullYear()) - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate() }; }
  function zipStored(files, when) {
    const enc = new TextEncoder(); const t = dosTime(when || new Date());
    const parts = []; const central = []; let offset = 0;
    files.forEach((f) => {
      const name = enc.encode(f.name); const data = f.bytes ? f.bytes : enc.encode(f.text); const crc = crc32(data);
      const local = new DataView(new ArrayBuffer(30));
      local.setUint32(0, 0x04034b50, true); local.setUint16(4, 20, true); local.setUint16(6, 0x0800, true); local.setUint16(8, 0, true);
      local.setUint16(10, t.time, true); local.setUint16(12, t.date, true); local.setUint32(14, crc, true); local.setUint32(18, data.length, true); local.setUint32(22, data.length, true); local.setUint16(26, name.length, true); local.setUint16(28, 0, true);
      const cd = new DataView(new ArrayBuffer(46));
      cd.setUint32(0, 0x02014b50, true); cd.setUint16(4, 20, true); cd.setUint16(6, 20, true); cd.setUint16(8, 0x0800, true); cd.setUint16(10, 0, true);
      cd.setUint16(12, t.time, true); cd.setUint16(14, t.date, true); cd.setUint32(16, crc, true); cd.setUint32(20, data.length, true); cd.setUint32(24, data.length, true); cd.setUint16(28, name.length, true); cd.setUint32(42, offset, true);
      parts.push(new Uint8Array(local.buffer), name, data); central.push(new Uint8Array(cd.buffer), name);
      offset += 30 + name.length + data.length;
    });
    const cdSize = central.reduce((n, p) => n + p.length, 0);
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true); end.setUint16(8, files.length, true); end.setUint16(10, files.length, true); end.setUint32(12, cdSize, true); end.setUint32(16, offset, true);
    const all = parts.concat(central, [new Uint8Array(end.buffer)]);
    const out = new Uint8Array(all.reduce((n, p) => n + p.length, 0)); let at = 0;
    all.forEach((p) => { out.set(p, at); at += p.length; });
    return out;
  }
  const xml = (v) => String(v === null || v === undefined ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const attrs = (o, keys) => keys.filter((k) => o[k] !== undefined && o[k] !== null).map((k) => ' ' + k + '="' + xml(o[k]) + '"').join('');
  const BLANK = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0, 31, 21, 196, 137, 0, 0, 0, 13, 73, 68, 65, 84, 120, 156, 99, 0, 1, 0, 0, 5, 0, 1, 13, 10, 45, 180, 0, 0, 0, 0, 73, 69, 78, 68, 174, 66, 96, 130]); // 透き通った1点の PNG
  const MIME = { png: 'image/png', jpeg: 'image/jpeg', jpg: 'image/jpeg', gif: 'image/gif', emf: 'image/x-emf', wmf: 'image/x-wmf', wdp: 'image/vnd.ms-photo', bmp: 'image/bmp', tif: 'image/tiff', tiff: 'image/tiff', svg: 'image/svg+xml' };

  /** 型ごとの書式を1つの表にまとめる（型が違うシートが混ざっても番号がずれないように） */
  function StyleBook() {
    const fonts = [], fills = [], borders = [], xfs = [], numFmts = [];
    const codes = new Map(); let nextFmt = 164; // 表示形式の中身 → この冊での番号（型ごとに同じ番号で中身が違う）
    const offsets = new Map(); // 型の版 → xf の番号のずれ
    function add(template) {
      const key = template.dept + '|' + template.version;
      if (offsets.has(key)) return offsets.get(key);
      const st = template.styles;
      const f0 = fonts.length, fl0 = fills.length, b0 = borders.length, x0 = xfs.length;
      st.fonts.forEach((x) => fonts.push(x)); st.fills.forEach((x) => fills.push(x)); st.borders.forEach((x) => borders.push(x));
      const to = {}; st.numFmts.forEach((n) => { if (!codes.has(n.code)) { codes.set(n.code, nextFmt); numFmts.push({ id: nextFmt++, code: n.code }); } to[n.id] = codes.get(n.code); });
      st.xfs.forEach((x) => xfs.push(x.replace(/numFmtId="(\d+)"/, (m, n) => 'numFmtId="' + (to[n] === undefined ? n : to[n]) + '"').replace(/fontId="(\d+)"/, (m, n) => 'fontId="' + (Number(n) + f0) + '"').replace(/fillId="(\d+)"/, (m, n) => 'fillId="' + (Number(n) + fl0) + '"').replace(/borderId="(\d+)"/, (m, n) => 'borderId="' + (Number(n) + b0) + '"')));
      offsets.set(key, x0);
      return x0;
    }
    function toXml() {
      return XML_HEAD + '<styleSheet xmlns="' + MAIN_NS + '">' + (numFmts.length ? '<numFmts count="' + numFmts.length + '">' + numFmts.map((n) => '<numFmt numFmtId="' + n.id + '" formatCode="' + xml(n.code) + '"/>').join('') + '</numFmts>' : '')
        + '<fonts count="' + fonts.length + '">' + fonts.join('') + '</fonts><fills count="' + fills.length + '">' + fills.join('') + '</fills><borders count="' + borders.length + '">' + borders.join('') + '</borders>'
        + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="' + xfs.length + '">' + xfs.join('') + '</cellXfs>'
        + '<cellStyles count="1"><cellStyle name="標準" xfId="0" builtinId="0"/></cellStyles><dxfs count="0"/><tableStyles count="0"/></styleSheet>';
    }
    return { add, toXml };
  }
  function SharedStrings() {
    const items = []; const idx = new Map(); let total = 0;
    function add(text) { total++; const body = '<t xml:space="preserve">' + xml(text) + '</t>'; let i = idx.get(body); if (i === undefined) { i = items.length; items.push(body); idx.set(body, i); } return i; }
    function toXml() { return XML_HEAD + '<sst xmlns="' + MAIN_NS + '" count="' + total + '" uniqueCount="' + items.length + '">' + items.map((b) => '<si>' + b + '</si>').join('') + '</sst>'; }
    return { add, toXml };
  }
  function cellXml(ref, sAttr, content, cached, sst) {
    if (content.f) {
      const f = String(content.f).replace(/^=/, '');
      let v = '', t = '';
      const e = C.errOf(cached);
      if (e) { t = ' t="e"'; v = '<v>' + xml(e) + '</v>'; }
      else if (typeof cached === 'number' && isFinite(cached)) v = '<v>' + cached + '</v>';
      else if (typeof cached === 'boolean') { t = ' t="b"'; v = '<v>' + (cached ? 1 : 0) + '</v>'; }
      else if (C.isDateVal(cached)) v = '<v>' + C.serialOf(cached.d) + '</v>';
      else if (cached !== undefined && cached !== '') { t = ' t="str"'; v = '<v>' + xml(cached) + '</v>'; }
      return '<c r="' + ref + '"' + sAttr + t + '><f>' + xml(f) + '</f>' + v + '</c>';
    }
    const v = content.v;
    if (v === undefined || v === '' || v === null) return sAttr ? '<c r="' + ref + '"' + sAttr + '/>' : '';
    if (typeof v === 'number') return '<c r="' + ref + '"' + sAttr + '><v>' + v + '</v></c>';
    if (typeof v === 'boolean') return '<c r="' + ref + '"' + sAttr + ' t="b"><v>' + (v ? 1 : 0) + '</v></c>';
    if (C.isDateVal(v)) return '<c r="' + ref + '"' + sAttr + '><v>' + C.serialOf(v.d) + '</v></c>';
    return '<c r="' + ref + '"' + sAttr + ' t="s"><v>' + sst.add(String(v)) + '</v></c>';
  }
  function sheetXml(sh, index, styleBase, sst, hasDrawing) {
    const t = sh.template; const cells = sh.cells || {}; const values = sh.values || C.evaluateAll(t, cells);
    const all = new Map();
    Object.keys(t.cells).forEach((ref) => all.set(ref, true)); Object.keys(cells).forEach((ref) => all.set(ref, true));
    const byRow = new Map();
    all.forEach((_, ref) => { const p = C.parseRef(ref); if (!p) return; if (!byRow.has(p.r)) byRow.set(p.r, []); byRow.get(p.r).push(p); });
    Object.keys(t.rows || {}).forEach((r) => { if (!byRow.has(Number(r))) byRow.set(Number(r), []); });
    let maxR = 1, maxC = 1;
    const rows = Array.from(byRow.keys()).sort((a, b) => a - b).map((r) => {
      const ra = (t.rows || {})[r] || {};
      const list = byRow.get(r).sort((a, b) => a.c - b.c);
      let cx = '';
      list.forEach((p) => {
        const ref = C.refOf(p.r, p.c); const tc = t.cells[ref];
        const si = C.styleIndex(t, ref), s = si < 0 ? 0 : si + styleBase;
        const content = C.cellContent(t, cells, ref);
        const one = cellXml(ref, s ? ' s="' + s + '"' : '', content, values[ref], sst);
        if (one) { cx += one; maxR = Math.max(maxR, p.r); maxC = Math.max(maxC, p.c); }
      });
      const ro = Object.assign({ r: r }, ra.spans ? { spans: ra.spans } : {}, ra.s !== undefined ? { s: ra.s + styleBase, customFormat: ra.customFormat } : {}, ra.ht ? { ht: ra.ht } : {}, ra.hidden ? { hidden: ra.hidden } : {}, ra.customHeight ? { customHeight: ra.customHeight } : {});
      return '<row' + attrs(ro, ['r', 'spans', 's', 'customFormat', 'ht', 'hidden', 'customHeight']) + '>' + cx + '</row>';
    });
    const cols = (t.cols || []).map((c) => '<col' + attrs(Object.assign({}, c, c.style !== undefined ? { style: c.style + styleBase } : {}), ['min', 'max', 'width', 'style', 'hidden', 'bestFit', 'customWidth']) + '/>').join('');
    const pg = t.page || {};
    const sv = Object.assign({}, t.sheetView || {}, index === 0 ? { tabSelected: '1' } : {}, { workbookViewId: '0' });
    const dvs = (t.dv || []).map((d) => '<dataValidation' + attrs(d, ['type', 'operator', 'allowBlank', 'showInputMessage', 'showErrorMessage', 'sqref']) + '>' + (d.formula1 ? '<formula1>' + xml(d.formula1) + '</formula1>' : '') + '</dataValidation>').join('');
    const dim = t.dim || ('A1:' + C.colName(maxC) + maxR);
    return XML_HEAD + '<worksheet xmlns="' + MAIN_NS + '" xmlns:r="' + REL_NS + '">'
      + (pg.sheetPr || '')
      + '<dimension ref="' + dim + '"/>'
      + '<sheetViews><sheetView' + attrs(sv, ['tabSelected', 'showGridLines', 'view', 'zoomScale', 'zoomScaleNormal', 'zoomScaleSheetLayoutView', 'workbookViewId']) + '/></sheetViews>'
      + '<sheetFormatPr' + attrs(t.sheetFormatPr || { defaultRowHeight: '15' }, ['baseColWidth', 'defaultColWidth', 'defaultRowHeight', 'customHeight', 'zeroHeight', 'thickTop', 'thickBottom', 'outlineLevelRow', 'outlineLevelCol']) + '/>'
      + (cols ? '<cols>' + cols + '</cols>' : '')
      + '<sheetData>' + rows.join('') + '</sheetData>'
      + ((t.merges || []).length ? '<mergeCells count="' + t.merges.length + '">' + t.merges.map((m) => '<mergeCell ref="' + m + '"/>').join('') + '</mergeCells>' : '')
      + (pg.phoneticPr || '')
      + (dvs ? '<dataValidations count="' + t.dv.length + '">' + dvs + '</dataValidations>' : '')
      + (pg.printOptions && Object.keys(pg.printOptions).length ? '<printOptions' + attrs(pg.printOptions, ['horizontalCentered', 'verticalCentered', 'headings', 'gridLines', 'gridLinesSet']) + '/>' : '')
      + '<pageMargins' + attrs(Object.assign({ left: '0.7', right: '0.7', top: '0.75', bottom: '0.75', header: '0.3', footer: '0.3' }, pg.pageMargins || {}), ['left', 'right', 'top', 'bottom', 'header', 'footer']) + '/>'
      + '<pageSetup' + attrs(pg.pageSetup || {}, ['paperSize', 'scale', 'fitToWidth', 'fitToHeight', 'pageOrder', 'orientation', 'horizontalDpi', 'verticalDpi']) + '/>'
      + (hasDrawing ? '<drawing r:id="rId1"/>' : '')
      + '</worksheet>';
  }
  function mark(tag, x) { return '<xdr:' + tag + '><xdr:col>' + x.col + '</xdr:col><xdr:colOff>' + x.colOff + '</xdr:colOff><xdr:row>' + x.row + '</xdr:row><xdr:rowOff>' + x.rowOff + '</xdr:rowOff></xdr:' + tag + '>'; }
  /** 物の並び → drawing の中身。rid(指紋) がその絵の参照の番号を返す */
  function drawingXml(objects, rid) {
    const body = (o, k) => {
      if (o.xml) return o.xml.replace(/sha:([0-9a-f]*)/g, (m, h) => rid(h));
      const p = o.items[0], ext = o.ext || { cx: 0, cy: 0 };
      return '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="' + (5000 + k) + '" name="貼った画像 ' + (k + 1) + '"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>'
        + '<xdr:blipFill><a:blip r:embed="' + rid(p.sha) + '"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
        + '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + ext.cx + '" cy="' + ext.cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>';
    };
    const anchors = objects.map((o, k) => (o.tag === 'oneCellAnchor'
      ? '<xdr:oneCellAnchor>' + mark('from', o.from) + '<xdr:ext cx="' + o.ext.cx + '" cy="' + o.ext.cy + '"/>' + body(o, k) + '<xdr:clientData/></xdr:oneCellAnchor>'
      : '<xdr:twoCellAnchor' + (o.editAs ? ' editAs="' + xml(o.editAs) + '"' : '') + '>' + mark('from', o.from) + mark('to', o.to) + body(o, k) + '<xdr:clientData/></xdr:twoCellAnchor>')).join('');
    return XML_HEAD + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="' + REL_NS + '">' + anchors + '</xdr:wsDr>';
  }

  /** シートの束 → xlsx の中身（Uint8Array）。when を同じにすれば、同じ入力から同じ中身 */
  function writeBook(sheets, when) {
    const sb = StyleBook(); const sst = SharedStrings(); const files = []; const types = []; const media = new Map(); const exts = new Set();
    let theme = null;
    const sheetFiles = sheets.map((sh, i) => {
      const base = sb.add(sh.template);
      if (!theme && sh.template.theme) theme = sh.template.theme;
      const objects = (sh.objects || []).filter((o) => o.xml || (o.items && o.items.length === 1 && o.items[0].k === 'pic'));
      return { xml: sheetXml(sh, i, base, sst, objects.length > 0), objects, media: sh.media || {} };
    });
    types.push('<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>', '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>', '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>');
    if (theme) types.push('<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>');
    sheets.forEach((s, i) => types.push('<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'));
    let dn = 0;
    sheetFiles.forEach((f, i) => {
      files.push({ name: 'xl/worksheets/sheet' + (i + 1) + '.xml', text: f.xml });
      if (!f.objects.length) return;
      dn++;
      files.push({ name: 'xl/worksheets/_rels/sheet' + (i + 1) + '.xml.rels', text: XML_HEAD + '<Relationships xmlns="' + PKG_NS + '"><Relationship Id="rId1" Type="' + REL_NS + '/drawing" Target="../drawings/drawing' + dn + '.xml"/></Relationships>' });
      const used = []; // この部品が指す絵（指紋の順＝rId の順）
      const rid = (h) => {
        let i = used.indexOf(h); if (i < 0) i = used.push(h) - 1;
        if (!media.has(h)) { const m = f.media[h] || { bytes: BLANK, ext: 'png' }, ext = String(m.ext).toLowerCase(); exts.add(ext); media.set(h, { name: 'xl/media/image' + (media.size + 1) + '.' + ext, bytes: m.bytes }); } // 置き場に無い絵は、見えない1点の絵で代える（冊が壊れないように）
        return 'rId' + (i + 1);
      };
      files.push({ name: 'xl/drawings/drawing' + dn + '.xml', text: drawingXml(f.objects, rid) });
      files.push({ name: 'xl/drawings/_rels/drawing' + dn + '.xml.rels', text: XML_HEAD + '<Relationships xmlns="' + PKG_NS + '">' + used.map((h, k) => '<Relationship Id="rId' + (k + 1) + '" Type="' + REL_NS + '/image" Target="../' + media.get(h).name.slice(3) + '"/>').join('') + '</Relationships>' });
      types.push('<Override PartName="/xl/drawings/drawing' + dn + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>');
    });
    media.forEach((m) => files.push(m));
    if (theme) files.unshift({ name: 'xl/theme/theme1.xml', text: theme });
    files.unshift({ name: 'xl/sharedStrings.xml', text: sst.toXml() });
    files.unshift({ name: 'xl/styles.xml', text: sb.toXml() });
    const n = sheets.length;
    files.unshift({ name: 'xl/_rels/workbook.xml.rels', text: XML_HEAD + '<Relationships xmlns="' + PKG_NS + '">' + sheets.map((s, i) => '<Relationship Id="rId' + (i + 1) + '" Type="' + REL_NS + '/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>').join('') + '<Relationship Id="rId' + (n + 1) + '" Type="' + REL_NS + '/styles" Target="styles.xml"/><Relationship Id="rId' + (n + 2) + '" Type="' + REL_NS + '/sharedStrings" Target="sharedStrings.xml"/>' + (theme ? '<Relationship Id="rId' + (n + 3) + '" Type="' + REL_NS + '/theme" Target="theme/theme1.xml"/>' : '') + '</Relationships>' });
    const quote = (s) => "'" + String(s).replace(/'/g, "''") + "'";
    const pa = sheets.map((s, i) => { const a = s.template.page && s.template.page.printArea; const g = a && C.parseRange(a); return g ? '<definedName name="_xlnm.Print_Area" localSheetId="' + i + '">' + xml(quote(s.name)) + '!$' + C.colName(g.c1) + '$' + g.r1 + ':$' + C.colName(g.c2) + '$' + g.r2 + '</definedName>' : ''; }).join('');
    files.unshift({ name: 'xl/workbook.xml', text: XML_HEAD + '<workbook xmlns="' + MAIN_NS + '" xmlns:r="' + REL_NS + '"><bookViews><workbookView activeTab="0"/></bookViews><sheets>' + sheets.map((s, i) => '<sheet name="' + xml(s.name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>').join('') + '</sheets>' + (pa ? '<definedNames>' + pa + '</definedNames>' : '') + '<calcPr calcId="0" fullCalcOnLoad="1"/></workbook>' });
    files.unshift({ name: '_rels/.rels', text: XML_HEAD + '<Relationships xmlns="' + PKG_NS + '"><Relationship Id="rId1" Type="' + REL_NS + '/officeDocument" Target="xl/workbook.xml"/></Relationships>' });
    const defaults = Array.from(exts).map((e) => '<Default Extension="' + xml(e) + '" ContentType="' + (MIME[e] || 'application/octet-stream') + '"/>').join('');
    files.unshift({ name: '[Content_Types].xml', text: XML_HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' + defaults + types.join('') + '</Types>' });
    return zipStored(files, when);
  }

  root.Md52Xlsx = { writeBook, zipStored, crc32 };
})(typeof window !== 'undefined' ? window : (typeof globalThis !== 'undefined' ? globalThis : this));
