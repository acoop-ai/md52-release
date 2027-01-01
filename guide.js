// 利用ガイドの入れ物（左の目次と本文の行き来・画面のその場所へ飛ぶ・戻る）。本文と写真は置かない＝ログインした人にだけ、窓口が渡す（gas/Guide.html・GuideImg.html）。
//   窓口から来た本文も、そのままは差し込まない。決めた札・決めた名前だけを写して作り直す（draw）。
//   戻る: ガイドを開く・節へ飛ぶ・画面へ飛ぶたびに、履歴に積む（ブラウザの「戻る」でも、元の位置へ戻れる）。別の画面の枠の中では、ガイドを出さない（app.js が作らない）。
(function (root) {
  'use strict';
  const TAGS = { SECTION: 1, H3: 1, H4: 1, P: 1, B: 1, SMALL: 1, KBD: 1, BR: 1, OL: 1, UL: 1, LI: 1, DIV: 1, SPAN: 1, FIGURE: 1, TABLE: 1, THEAD: 1, TBODY: 1, TR: 1, TH: 1, TD: 1, BUTTON: 1 };
  const NAME = /^[a-z0-9-]{1,40}$/, CLASS = /^[a-z0-9 -]{1,80}$/, GLOW_MS = 10000;
  const make = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text !== undefined) e.textContent = text; return e; };

  /** hooks: api(action, data)・as()＝'store' か ''・show(開く?)＝画面の側の切り替え・go(行き先)→ 光らせる物・why(行き先)→ 行けない理由・ready()＝開いてよいか・perf */
  function create(box, hooks) {
    let got = null, busy = null, body = null, items = [], here = '', held = 0, glowOff = null, open = false, returnTo = null, last = null, anim = 0, turn = 0;
    const pics = Object.create(null), waits = Object.create(null);
    const state = () => (history.state && history.state.md52) || {};
    const put = (kind, st) => { const q = new URLSearchParams(location.search); q.delete('guide'); try { history[kind + 'State']({ md52: st }, '', location.pathname + (q.toString() ? '?' + q : '')); } catch (e) { /* 履歴に積めなくても、画面は動く */ } };

    // ---------------------------------------------------------------- 取る（本文と、はじめの写真 → 残りの写真を2本同時に）
    function load() {
      if (got || busy) return busy || Promise.resolve(got); const as = hooks.as(), t0 = performance.now(), my = turn; let lost = false;
      const mine = () => { if (my !== turn) throw new Error('アカウントが替わりました'); }; // 頼んでいる間にログアウトした・人が替わった → 前の人の分は捨てる
      const rest = (part) => hooks.api('getGuideImg', { as, part }).then((r) => { mine(); take(r.imgs); }).catch(() => { lost = true; }), extra = [rest(1), rest(2)]; // 本文を待たずに頼む
      const asked = hooks.api('getGuide', { as }).then((r) => {
        mine(); got = r; take(r.imgs); hooks.perf('guide:loaded', performance.now() - t0);
        Promise.all(extra).then(() => { if (my !== turn) return; hooks.perf('guide:pictures', performance.now() - t0); if (lost) got = null; }); return r; // 写真が欠けても読める。次に開いたとき、頼み直す
      });
      const end = () => { if (busy === asked) busy = null; }; busy = asked; asked.then(end, end); return asked;
    }
    function take(imgs) { Object.keys(imgs || {}).forEach((n) => { if (!NAME.test(n) || !/^[A-Za-z0-9+/]+=*$/.test(imgs[n])) return; pics[n] = imgs[n]; (waits[n] || []).forEach((f) => f()); delete waits[n]; }); }
    function forget() { turn++; got = null; Object.keys(waits).forEach((k) => { delete waits[k]; }); busy = null; body = null; items = []; Object.keys(pics).forEach((k) => { delete pics[k]; }); box.replaceChildren(); stopGlow(); returnTo = null; open = false; }

    // ---------------------------------------------------------------- 描く
    function draw(html, shots) {
      const src = new DOMParser().parseFromString(html, 'text/html').body;
      const copy = (from, to) => { from.childNodes.forEach((n) => {
        if (n.nodeType === 3) { if (n.nodeValue.trim() || to.childNodes.length) to.append(n.nodeValue.replace(/\s*\n\s*/g, '')); return; }
        if (n.nodeType !== 1 || !TAGS[n.tagName]) return;
        const e = document.createElement(n.tagName); if (CLASS.test(n.className || '')) e.className = n.className;
        ['shot', 'go', 'to'].forEach((k) => { if (NAME.test(n.dataset[k] || '')) e.dataset[k] = n.dataset[k]; });
        if (NAME.test(n.id || '')) e.id = 'g-' + n.id;
        if (e.tagName === 'BUTTON') { e.type = 'button'; e.className = 'btn btn-small' + (e.dataset.go ? ' g-go' : ''); }
        if (e.dataset.shot) { const pic = picture(e.dataset.shot, shots[e.dataset.shot]); if (!pic) return; e.append(pic); const side = make('div', 'g-side'); copy(n, side); e.append(side); } else copy(n, e);
        if (e.dataset.go) reason(e);
        to.append(e);
      }); };
      const nav = make('nav', 'g-nav'), main = make('div', 'g-body'); nav.setAttribute('aria-label', '目次'); main.tabIndex = -1;
      main.append(make('h2', 'g-title', '52週MD計画書利用ガイド')); copy(src, main);
      const list = make('ol', 'g-toc'); items = Array.from(main.querySelectorAll('section')).map((sec, i) => {
        const h = sec.querySelector('h3'), b = make('button', '', h.textContent), li = make('li'); b.type = 'button'; b.dataset.n = String(i + 1); h.dataset.n = String(i + 1); b.dataset.to = sec.id.slice(2); li.append(b); list.append(li); return { id: sec.id.slice(2), sec, b };
      });
      main.querySelectorAll('.g-legend').forEach((ol) => Array.from(ol.children).forEach((li, i) => { li.dataset.n = String(i + 1); }));
      nav.append(make('b', 'g-nav-t', '目次'), list); box.replaceChildren(nav, main); body = main;
      main.addEventListener('scroll', spy, { passive: true }); ['wheel', 'touchstart', 'keydown', 'mousedown'].forEach((ev) => main.addEventListener(ev, () => { held = 0; }, { passive: true }));
      here = ''; spy();
    }
    /** 写真1枚と番号の丸。届く前から同じ大きさの場所を取る（届いたときに、読んでいる所が動かない） */
    function picture(name, m) {
      if (!m || !(m.w > 0) || !(m.h > 0)) return null;
      const f = make('div', 'g-shot'), im = document.createElement('img'); im.width = m.w; im.height = m.h; im.alt = String(m.alt || ''); f.style.maxWidth = m.w + 'px'; f.append(im);
      const show = () => { im.src = 'data:' + (m.mime === 'image/png' ? 'image/png' : 'image/webp') + ';base64,' + pics[name]; f.classList.add('on'); }; if (pics[name]) show(); else (waits[name] = waits[name] || []).push(show);
      (m.pins || []).forEach((p, i) => { const s = make('span', 'g-pin', String(i + 1)); s.style.left = Number(p[0]) + '%'; s.style.top = Number(p[1]) + '%'; f.append(s); }); return f;
    }
    /** 行けない場所の釦は、押せない形で残し、理由を1行出す */
    function reason(b) { const why = hooks.why(b.dataset.go); b.disabled = Boolean(why); b.title = why || ''; b.dataset.why = why || ''; }

    // ---------------------------------------------------------------- 目次と本文の行き来
    const topOf = (sec) => body.scrollTop + sec.getBoundingClientRect().top - body.getBoundingClientRect().top - 12;
    function mark(id) { if (here === id) return; here = id; items.forEach((x) => { const on = x.id === id; x.b.classList.toggle('on', on); if (on) { x.b.setAttribute('aria-current', 'true'); const n = x.b.closest('.g-nav'), r = x.b.getBoundingClientRect(), q = n.getBoundingClientRect(); if (r.top < q.top) n.scrollTop -= q.top - r.top + 8; else if (r.bottom > q.bottom) n.scrollTop += r.bottom - q.bottom + 8; if (r.left < q.left) n.scrollLeft -= q.left - r.left + 8; else if (r.right > q.right) n.scrollLeft += r.right - q.right + 8; } else x.b.removeAttribute('aria-current'); }); }
    function spy() {
      if (!body || !items.length || held > Date.now()) return; const y = body.getBoundingClientRect().top + 90, end = body.scrollTop + body.clientHeight >= body.scrollHeight - 4;
      let at = items[0]; items.forEach((x) => { const t = x.sec.getBoundingClientRect().top; if (t <= y || (end && t < body.getBoundingClientRect().bottom - 60)) at = x; }); mark(at.id);
    }
    /** その位置まで、滑らせて着く（0.3 秒）。裏のタブ・動きを減らす設定では、すぐ着く */
    function slide(y, done) {
      const my = ++anim, from = body.scrollTop, to = Math.max(0, Math.min(y, body.scrollHeight - body.clientHeight)), t0 = performance.now(), land = () => { if (my !== anim) return; anim++; body.scrollTop = to; if (done) done(); };
      if (document.visibilityState === 'hidden' || Math.abs(to - from) < 4 || matchMedia('(prefers-reduced-motion: reduce)').matches) return land();
      const step = () => { if (my !== anim) return; const k = Math.min(1, (performance.now() - t0) / 300); body.scrollTop = from + (to - from) * (1 - Math.pow(1 - k, 3)); if (k < 1) requestAnimationFrame(step); else land(); }; requestAnimationFrame(step); setTimeout(land, 420);
    }
    function jump(id, push) {
      const x = items.find((q) => q.id === id); if (!x) return; const st = state();
      if (push) { put('replace', Object.assign({}, st, { y: body.scrollTop })); put('push', { at: 'guide', d: (st.d || 0) + 1, sec: id }); }
      held = Date.now() + 60000; mark(id); slide(topOf(x.sec)); // 目次で選んだ節は、利用者が自分で送るまで「いまここ」のまま（いちばん下の節は、上まで来ない）
    }
    box.addEventListener('click', (e) => { const b = e.target.closest('button'); if (!b || b.disabled) return; if (b.dataset.to) jump(b.dataset.to, true); else if (b.dataset.go) leaveTo(b.dataset.go); });

    // ---------------------------------------------------------------- 開く・閉じる・画面へ飛ぶ・戻る
    async function show(st, moving) {
      open = true; stopGlow(); hooks.show(true, moving); const t0 = performance.now();
      if (!got || !body) { box.replaceChildren(waiting()); try { const r = await load(); if (!open) return; draw(r.html, r.shots || {}); } catch (e) { if (open) box.replaceChildren(failed(e)); return; } } else body.querySelectorAll('[data-go]').forEach(reason);
      hooks.perf('guide:open', performance.now() - t0);
      const x = st.sec && items.find((q) => q.id === st.sec); body.scrollTop = st.y !== undefined ? st.y : (x ? topOf(x.sec) : 0); held = 0; if (x && st.y === undefined) { held = Date.now() + 60000; mark(x.id); } else spy(); body.focus({ preventScroll: true });
    }
    function waiting() { const d = make('div', 'g-wait'); d.append(make('span', 'spin'), make('span', '', '利用ガイドを読み込み中…')); return d; }
    function failed(e) { const d = make('div', 'g-wait'), b = make('button', 'btn', 'もう一度'); b.type = 'button'; b.addEventListener('click', () => show({})); d.append(make('span', '', '利用ガイドを開けませんでした: ' + (e && e.message || '')), b); return d; }
    /** 右上の「利用ガイド」 */
    function enter() { if (open) return; if (returnTo) return back(); put('replace', { at: 'app' }); put('push', { at: 'guide', d: 1 }); return show({}); }
    /** アドレスの ?guide=1 で開いたとき・読み込み直したとき */
    function start(byUrl) { const st = state(); if (st.at === 'guide') return show(st); return byUrl ? enter() : null; }
    /** ガイド → 計画書（開く前の画面へ）。目次で何回飛んでいても、1回で戻る */
    function close() { if (!open) return; const d = state().at === 'guide' ? state().d || 1 : 0; open = false; anim++; hooks.show(false); if (d) history.go(-d); }
    /** ガイドを開いたまま、ほかの釦で別の画面へ移ったとき */
    function left() { open = false; anim++; }
    /** ガイド → 画面のその場所。着いた所を10秒光らせる */
    async function leaveTo(dest) {
      const st = state(), y = body.scrollTop, back = Object.assign({}, st, { at: 'guide', y }); open = false; anim++;
      put('replace', back); put('push', { at: 'app', from: 'guide' }); returnTo = last = back; hooks.show(false, true);
      const el = await hooks.go(dest); if (el && !open) glow(el);
    }
    /** 「← 利用ガイドに戻る」 */
    function back() { const st = returnTo; if (!st) return; if (state().from === 'guide') { history.back(); return; } returnTo = null; show(st, true); }
    root.addEventListener('popstate', () => { if (!hooks.ready()) return; const st = state(), moving = Boolean(returnTo); if (st.at === 'guide') { returnTo = null; if (open && body && st.y === undefined && st.sec) jump(st.sec); else if (open && body && st.y !== undefined) { held = 0; slide(st.y, spy); } else show(st, moving); return; } open = false; anim++; stopGlow(); returnTo = st.from === 'guide' ? last : null; hooks.show(false); });

    // ---------------------------------------------------------------- 着いた所を光らせる（薄い黄色の枠が、10秒ゆっくり点滅して消える。中は塗らない・下の釦はそのまま押せる）
    function glow(el) {
      stopGlow(); const g = make('div', 'glow'); document.body.append(g);
      const put2 = () => { const r = el.isConnected ? el.getBoundingClientRect() : null; if (!r || !r.width || !r.height) { g.hidden = true; return; } g.hidden = false; const L = Math.max(4, r.left - 5), T = Math.max(4, r.top - 5), R = Math.min(innerWidth - 4, r.right + 5), B = Math.min(innerHeight - 4, r.bottom + 5); Object.assign(g.style, { left: L + 'px', top: T + 'px', width: Math.max(0, R - L) + 'px', height: Math.max(0, B - T) + 'px' }); };
      put2(); const t = setInterval(put2, 150), end = setTimeout(stopGlow, GLOW_MS); addEventListener('scroll', put2, true); addEventListener('resize', put2); glowOff = () => { clearInterval(t); clearTimeout(end); removeEventListener('scroll', put2, true); removeEventListener('resize', put2); g.remove(); };
    }
    function stopGlow() { if (glowOff) { const f = glowOff; glowOff = null; f(); } }
    return { enter, start, close, left, back, load, forget, jump, top: () => { if (body) { held = 0; slide(0, spy); } }, isOpen: () => open, canBack: () => Boolean(returnTo), names: () => items.map((x) => x.id) };
  }
  root.Md52Guide = { create };
})(window);
