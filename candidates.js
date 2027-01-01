// 商品名の欄で、候補から選ぶための部品（画面には触らない。node でも試せる）
//   候補の元: ①これまでの計画書に書いた商品（written）②POS の商品の一覧と分類（file・売れている順。tools/make_candidates.py が作る）
//   1つの品＝番号と名前の組（番号が同じでも名前が違えば別の品・名前が同じでも番号が違えば別の品）。だから、寄せずに並べ、選んだ組をそのまま入れる。
//   字のゆれ（ひらがな・カタカナ・ローマ字・漢字の読み）は SearchNorm（_共通\探す欄 の写し）が吸収する。
(function (root) {
  'use strict';
  const C = root.Md52Core, S = root.SearchNorm;
  const MAX = 30, WRITTEN_MAX = 4, CLASS_MAX = 3, AREA = { 1: '首都圏', 2: '北関東', 3: '両エリア' };
  const squeeze = (s) => String(s === undefined || s === null ? '' : s).normalize('NFKC').toLowerCase().replace(/[\s・･,，.．、。()（）【】\[\]「」『』/／!！&＆~～ー\-×*]/g, '');
  const noKey = (no) => { const n = C.numberOf(no); return /^分類/.test(n) ? n : n.replace(/^0+/, ''); };
  const isClass = (no) => /^分類/.test(String(no));

  // ---------------------------------------------------------------- 名前の似かた（番号と名前が、同じ品を指しているかの目安）
  function pairs(s) { const m = new Map(); for (let i = 0; i + 1 < s.length; i++) { const k = s.slice(i, i + 2); m.set(k, (m.get(k) || 0) + 1); } return m; }
  function shared(a, b) { let n = 0; a.forEach((v, k) => { const w = b.get(k); if (w) n += Math.min(v, w); }); return n; }
  const reads = (name, q) => { const Q = S.terms(String(q)); return Q.length > 0 && S.hit(S.key(String(name)), Q); };
  /** 同じ品の名前と見てよいか: 字をそろえ、片方が片方を含むか、2字の並びの4分の1以上が同じか、読みが同じ（はくさい ⇔ 白菜） */
  function nameLike(a, b) {
    const x = squeeze(a), y = squeeze(b); if (!x || !y) return false; if (x.indexOf(y) >= 0 || y.indexOf(x) >= 0) return true;
    const n = Math.min(x.length, y.length) - 1; if (n > 0 && shared(pairs(x), pairs(y)) / n >= 0.25) return true;
    return Boolean(S) && (reads(b, a) || reads(a, b));
  }

  // ---------------------------------------------------------------- 部門ごとの候補
  const wordsSeen = {}; // 同じ「別の書き方」の組は、部門をまたいで1回だけ渡す
  function loadWords(sn) {
    if (!sn || !S) return; const once = (kind, v) => { const k = kind + JSON.stringify(v); if (wordsSeen[k]) return false; wordsSeen[k] = true; return true; };
    S.load({ yomi: sn.yomi, alias: (sn.alias || []).filter((g) => once('a', g)), word: (sn.word || []).filter((w) => once('w', w)) });
  }
  /** file＝開いた候補のファイル（無ければ null）・written＝[[名前, 番号の欄の字, 年度, 週], …]（新しい順） */
  function build(dept, file, written) {
    const cls = (file && file.cls) || [], list = [], byNo = new Map(), byName = new Map();
    if (file) loadWords(file.sn);
    ((file && file.items) || []).forEach((r) => { const it = { name: String(r[0]), no: String(r[1]), cls: isClass(r[1]) ? '' : (cls[r[2]] || ''), price: Number(r[3]) || 0, area: Number(r[4]) || 0, stores: Number(r[5]) || 0, old: Boolean(r[6]), whole: isClass(r[1]), key: '' }; list.push(it); push(byNo, noKey(it.no), it); push(byName, squeeze(it.name), it); });
    // 前に書いた品。番号が無くても、同じ名前の品が一覧に1つだけなら、その番号を付ける（2つ以上なら、決めつけずに名前だけ）
    const past = []; (written || []).forEach((r) => {
      const name = String(r[0]), no = C.numberOf(r[1]), at = { fy: Number(r[2]), w: Number(r[3]) }; let twin = null;
      if (no) twin = (byNo.get(noKey(no)) || []).filter((x) => nameLike(x.name, name))[0] || null; else { const same = (byName.get(squeeze(name)) || []).filter((x) => !x.old); if (same.length === 1) twin = same[0]; }
      const own = /^\S+\s+(.+)$/.exec(String(r[1] || '')); // 「0216033 ミニトマト」の、番号の品の名前
      past.push({ name, no: no || (twin ? twin.no : ''), noName: own && no ? own[1] : (twin ? twin.name : name), cls: twin ? twin.cls : '', price: twin ? twin.price : 0, area: twin ? twin.area : 0, stores: twin ? twin.stores : 0, whole: Boolean(twin && twin.whole), old: false, past: at, key: '' });
    });
    return { dept, made: (file && file.made) || '', items: list, past, byNo, byName, ready: 0 };
  }
  function push(m, k, v) { const a = m.get(k); if (a) a.push(v); else m.set(k, [v]); }
  /** 探すための鍵を、ms ミリ秒だけ進める（手の空いた間に少しずつ）。全部できたら true */
  function work(x, ms) {
    const all = x.past.length + x.items.length, end = Date.now() + ms;
    while (x.ready < all) { const it = x.ready < x.past.length ? x.past[x.ready] : x.items[x.ready - x.past.length]; it.key = S ? S.key(it.name) : squeeze(it.name); x.ready++; if (ms !== undefined && x.ready % 16 === 0 && Date.now() >= end) break; }
    return x.ready >= all;
  }
  const hits = (it, Q) => (S ? it.key !== '' && S.hit(it.key, Q) : it.key.indexOf(Q) >= 0);

  /** 打った字の候補（多くて30件）: 前に書いた品 → 分類まるごと → 商品（売れている順・いまは別の名前の番号は後ろ）。数字だけなら番号で探す（4けたから・頭が合う物を先に） */
  function search(x, text) {
    const q = String(text || '').trim(); if (!x || !q || /[\r\n]/.test(q) || q.length > 60 || /^[=＝'.．]/.test(q)) return [];
    const digits = q.normalize('NFKC').replace(/[\s-]/g, ''), out = [], used = {};
    const add = (it) => { if (out.length >= MAX) return false; const k = noKey(it.no) + '|' + squeeze(it.name); if (used[k]) return false; used[k] = true; out.push(it); return true; };
    if (/^\d+$/.test(digits)) {
      if (digits.length < 4) return []; const d = digits.replace(/^0+/, ''), all = x.past.concat(x.items).filter((it) => it.no && !it.whole); if (!d) return [];
      all.forEach((it) => { if (noKey(it.no).indexOf(d) === 0) add(it); }); all.forEach((it) => { if (it.no.indexOf(digits) > 0) add(it); }); return out;
    }
    const Q = S ? S.terms(q) : squeeze(q); if (!Q.length) return [];
    let n = 0; for (const it of x.past) if (n < WRITTEN_MAX && hits(it, Q) && add(it)) n++;
    n = 0; for (const it of x.items) if (it.whole && n < CLASS_MAX && hits(it, Q) && add(it)) n++;
    const later = []; for (const it of x.items) { if (out.length >= MAX) break; if (it.whole || !hits(it, Q)) continue; if (it.old) later.push(it); else add(it); }
    later.forEach(add); return out;
  }

  // ---------------------------------------------------------------- 番号の無い行
  /** 計画の行で、番号が無いか、番号と名前が合わない物。rows＝core の planRows。[{row, name, no, why:'none'|'differ', noName}] */
  function lacking(x, rows) {
    const out = [];
    rows.forEach((r) => {
      const no = C.numberOf(r.no); if (!r.name) return; // 名前がまだ無い行は、数えない
      if (!no) { out.push(Object.assign({ why: 'none', noName: '' }, r)); return; }
      const own = r.side ? (/^\S+\s+(.+)$/.exec(r.no) || [])[1] : ''; const known = own ? [own] : ((x && x.byNo.get(noKey(no))) || []).map((it) => it.name);
      if (known.length && !known.some((nm) => nameLike(nm, r.name))) out.push(Object.assign({ why: 'differ', noName: known[0] }, r));
    });
    return out;
  }
  /** 名前だけの行に勧める候補（多くて n 件・近い順。同じ近さなら売れている順）。字の形が遠いとき（だいこん ⇔ 大根）は、読みで探した物を先に。近い物が無ければ空 */
  function suggest(x, name, n) {
    if (!x) return []; const forms = [name, String(name).replace(/[（(【][^）)】]*[）)】]/g, '')].concat((String(name).match(/[（(【]([^）)】]+)[）)】]/g) || []).map((s) => s.slice(1, -1)));
    const tries = Array.from(new Set(forms.map(squeeze).filter((s) => s.length >= 2))).map((s) => ({ s, p: pairs(s) })); if (!tries.length) return [];
    const scored = [];
    const look = (it, i) => {
      if (it.old || !it.no) return; if (!it.sq) { it.sq = squeeze(it.name); it.pairs = pairs(it.sq); } if (it.sq.length < 2) return;
      let best = 0; tries.forEach((t) => { const v = t.s === it.sq ? 1 : 2 * shared(t.p, it.pairs) / (t.s.length + it.sq.length - 2); if (v > best) best = v; });
      if (best >= 0.4) scored.push({ it, v: best, i });
    };
    x.past.forEach((it, i) => look(it, i)); x.items.forEach((it, i) => look(it, x.past.length + i));
    scored.sort((a, b) => b.v - a.v || a.i - b.i); const out = [], used = {};
    const read = scored.length && scored[0].v >= 0.6 ? [] : search(x, name).filter((it) => it.no && !it.old).map((it) => ({ it }));
    for (const s of read.concat(scored)) { const k = noKey(s.it.no) + '|' + squeeze(s.it.noName || s.it.name); if (used[k]) continue; used[k] = true; out.push(s.it); if (out.length >= (n || 3)) break; }
    return out;
  }

  // ---------------------------------------------------------------- 欄に入れる字・見せる字
  /** 番号の欄に入れる字。side＝番号と名前の組（「0216033 ミニトマト」）。JAN の列は番号だけ（0 で始まる番号は、0 が消えないように字で） */
  function numberText(it, side) { if (!it.no) return ''; if (side) return it.no + ' ' + String(it.noName || it.name).replace(/\s+/g, ' ').slice(0, 100); return /^0/.test(it.no) ? "'" + it.no : it.no; }
  /** 1件の、名前の下に出す字 */
  function describe(it) {
    const out = [it.whole ? '分類まるごと ' + it.no.replace('分類', '') : (it.no || '番号なし')]; if (it.cls) out.push(it.cls); if (it.price) out.push('平均 ' + it.price.toLocaleString('ja-JP') + '円');
    if (it.stores) out.push((AREA[it.area] ? AREA[it.area] + ' ' : '') + it.stores + '店'); return out.join('・');
  }
  root.Md52Cand = { build, work, search, lacking, suggest, nameLike, numberText, describe, isClass, MAX };
})(typeof window !== 'undefined' ? window : globalThis);
