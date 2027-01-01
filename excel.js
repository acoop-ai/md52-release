// Excel の組み立て（画面の中で作る・窓口へは画像と図形だけ取りに行く）。1部門の冊と、1週の冊（全部門）。
(function (root) {
  'use strict';
  const C = root.Md52Core;
  function b64bytes(s) {
    if (typeof atob === 'function') { const b = atob(s); const out = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) out[i] = b.charCodeAt(i); return out; }
    return new Uint8Array(Buffer.from(s, 'base64'));
  }
  /** 1枚のシート。template・cells＝見せる番地（足した行を差し込んだ形）・objects＝貼ってある物・bytes＝絵の指紋 → data URL（か base64・中身そのもの） */
  function sheetFor(o) {
    const media = {};
    (o.objects || []).forEach((q) => {
      const shas = (q.items || []).filter((p) => p.sha).map((p) => p.sha).concat((String(q.xml || '').match(/sha:[0-9a-f]+/g) || []).map((x) => x.slice(4)));
      shas.forEach((h) => { const v = (o.bytes || {})[h]; if (!v || media[h]) return; const b = v instanceof Uint8Array ? v : b64bytes(String(v).replace(/^data:[^,]*,/, '')); media[h] = { bytes: b, ext: b[0] === 0x89 ? 'png' : 'jpeg' }; });
    });
    return { name: o.name, template: o.template, cells: o.cells || {}, values: o.values || C.evaluateAll(o.template, o.cells || {}), objects: o.objects || [], media: media };
  }
  function bookBytes(sheets, when) { return root.Md52Xlsx.writeBook(sheets, when); }
  function fileNameDept(fy, w, dept) { return w + 'ｗ' + dept + '_' + fy + '年度.xlsx'; }
  function fileNameBook(fy, w) { return C.bookName(fy, w); }
  root.Md52Excel = { sheetFor, bookBytes, fileNameDept, fileNameBook, b64bytes };
})(typeof window !== 'undefined' ? window : (typeof globalThis !== 'undefined' ? globalThis : this));
