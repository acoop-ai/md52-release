// 52週MD計画書の画面。窓口（GAS）と、登録だけスマレコの窓口を呼ぶ。
//   週を開くと、13部門の欄・型・貼ってある物の場所を1回で受け取る（部門を替えても、窓口を待たない）。
//   欄の番地は2通り: 覚える番地（型のまま。保存・送る前の値・ほかの人の直し）と、見せる番地（足した行を差し込んだ形。表・計算・Excel）。行き来は core.js の layoutOf。
//   どの役割で何を見せるかは窓口が決める（画面は返ってきた物を出すだけ）。値の描画は textContent だけ。
(function () {
  'use strict';
  const C = window.Md52Core, CFG = window.APP_CONFIG || {};
  const BUILD = '0.6.0'; // 画面の版（ver.js・index.html の ?v= と同じ字。公開のたびに上げる）
  const $ = (s) => document.querySelector(s);
  const SESSION_KEY = 'md52-session-v1', TMPL_KEY = 'md52-templates-v2', DEPT_KEY = 'md52-dept-v1', PEND_KEY = 'md52-pending-v1:', LATEST_KEY = 'md52-latest-week-v1', OPEN_KEY = 'md52-open-v1';
  const state = { session: '', principal: null, weeks: [], fyStarts: {}, week: null, sheets: {}, templates: {}, opened: {}, dept: '野菜', want: '', view: 'sheet', pending: {}, place: {}, saving: null, imgSha: {}, shapes: {}, shapeDone: {}, googleToken: '', smareco: null, values: {}, lastSaveAt: '' };
  window.__md52perf = [];
  const perf = (op, ms, extra) => { window.__md52perf.push(Object.assign({ op, ms: Math.round(ms * 10) / 10, at: Date.now() }, extra || {})); };
  const ls = { get: (k) => { try { return localStorage.getItem(k); } catch (e) { return null; } }, set: (k, v) => { try { localStorage.setItem(k, v); } catch (e) { /* 覚えなくても動く */ } }, del: (k) => { try { localStorage.removeItem(k); } catch (e) { /* なし */ } } };
  /** アドレスの指定: ?week=2026-39&dept=野菜（その週・部門を開く）・&mode=view（見るだけの部品＝週・部門・印刷だけ。書ける人が開いても書けない）・&guide=1（利用ガイドから開く） */
  function readOpen(q) { const p = new URLSearchParams(q || ''), d = p.get('dept') || ''; return { view: p.get('mode') === 'view', week: C.parseWeekKey(p.get('week')), dept: C.DEPTS.indexOf(d) >= 0 ? d : '', signin: p.get('signin') === '1', guide: p.get('guide') === '1' }; }
  let open = readOpen(location.search); const framed = window.__md52framed === true;
  const watching = () => open.view || Boolean(state.principal && state.principal.role === 'VIEW'); // 見るだけの画面
  let reqSeq = 0;
  const rid = () => 'r' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 8) + '-' + (++reqSeq);

  // ---------------------------------------------------------------- 窓口
  async function post(url, body) {
    const t0 = performance.now();
    const res = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(body), redirect: 'follow', signal: AbortSignal.timeout(90000) }); // 返事が来ないまま止まらないように、90秒で打ち切って送り直す
    const out = await res.json();
    return { out, ms: performance.now() - t0 };
  }
  async function api(action, data, withId) {
    const body = { action, session: state.session, data: data || {} };
    if (withId) body.requestId = typeof withId === 'string' ? withId : rid();
    const { out, ms } = await post(CFG.gasUrl, body);
    perf('api:' + action, ms, { server: out.ms && out.ms.t });
    if (!out.ok) { const e = new Error(out.message || '処理を完了できませんでした。'); e.code = out.code; e.cell = out.cell; if (out.code === 'SESSION') { logoutLocal(); showLogin(out.message); } throw e; }
    return out.data;
  }
  /** 混雑・通信の失敗だけ、間をあけて送り直す（同じ操作番号なので、二重にならない）。送り直しても変わらない断りは、すぐ返す */
  const FINAL = ['SESSION', 'INPUT', 'DENIED', 'NOTFOUND', 'NOIMAGE'];
  async function apiHard(action, data, id) {
    for (let i = 0; ; i++) { try { return await api(action, data, id); } catch (e) { if (i >= 2 || FINAL.indexOf(e.code) >= 0) throw e; await new Promise((res) => setTimeout(res, 900 * (i + 1) + Math.random() * 700)); } }
  }
  async function smareco(action, data) {
    const { out, ms } = await post(CFG.smarecoUrl, Object.assign({ action }, data || {}));
    perf('smareco:' + action, ms);
    if (out.error) throw new Error(out.error);
    return out;
  }

  // ---------------------------------------------------------------- 知らせ
  let toastT = null;
  function toast(msg) { const t = $('#toast'); t.textContent = msg; t.hidden = false; clearTimeout(toastT); toastT = setTimeout(() => { t.hidden = true; }, 3200); }
  let busyT = null;
  const busySay = (text) => { $('#busy-text').textContent = text; };
  function busy(on, text) { clearTimeout(busyT); if (on) { busySay(text || '読み込み中…'); busyT = setTimeout(() => { $('#busy').hidden = false; }, 300); } else $('#busy').hidden = true; }
  function setSave(kind, text) { const s = $('#save-state'); s.hidden = false; s.className = 'save-state' + (kind ? ' ' + kind : ''); s.replaceChildren(); if (kind === 'busy') { const sp = document.createElement('span'); sp.className = 'spin'; s.append(sp); } s.append(document.createTextNode(text)); }
  function hhmm(d) { d = d || new Date(); return String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0'); }

  // ---------------------------------------------------------------- ログイン
  function showLogin(msg) {
    leaveSheet(); closeGuide(); // 打ちかけの値を、いまの人の物として覚えてから隠す
    ['#topbar .week-nav', '#subbar', '#banner', '#excel-wrap', '#account-wrap', '#guide-button'].forEach((s) => { const e = $(s); if (e) e.hidden = true; });
    document.querySelectorAll('.view').forEach((v) => { v.hidden = true; });
    $('#save-state').hidden = true;
    $('#login').hidden = false; $('#login-msg').textContent = msg || '';
    if (CFG.dev) { $('#login-dev').hidden = false; devList($('#login-dev-list')); }
  }
  function devList(box) {
    box.replaceChildren();
    (CFG.devAccounts || []).forEach((a) => { const b = document.createElement('button'); b.type = 'button'; b.className = 'btn btn-small'; b.textContent = a.label; b.dataset.dev = a.key; b.addEventListener('click', () => loginWith(a.token)); box.append(b); });
  }
  function logoutLocal() { state.session = ''; forgetCands(); ls.del(SESSION_KEY); ls.del(LATEST_KEY); state.imgPrefetch = null; }
  async function loginWith(accessToken) {
    $('#login-msg').textContent = '';
    busy(true, 'ログインしています…');
    const t0 = performance.now(); setTimeout(window.Md52Sheet.warm, 60); // 返事を待つ間に
    try {
      await settle();
      const { out, ms } = await post(CFG.gasUrl, { action: 'startSession', data: Object.assign({ accessToken, withWorkspace: true, knownTemplates: knownTemplates() }, wanted()) });
      perf('api:startSession', ms);
      if (!out.ok) { showLogin(out.message); return; }
      state.session = out.data.session; if (guide && open.guide) guide.load().catch(() => { /* 開いたときに、理由を出す */ });
      state.googleToken = accessToken; state.googleAt = Date.now(); ls.set(SESSION_KEY, JSON.stringify({ s: out.data.session, exp: out.data.expiresAt }));
      await applyWorkspace(out.data.workspace);
      perf('open:login', performance.now() - t0);
      let ask = ''; try { ask = sessionStorage.getItem(ASK_KEY) || ''; sessionStorage.removeItem(ASK_KEY); } catch (e) { ask = ''; }
      if (ask && state.principal.notRegistered) askRegister(); // 「登録をお願いする」を押してから、ログインし直した人
    } catch (e) { showLogin('つながりませんでした。少し待ってから、もう一度お試しください。'); } finally { busy(false); }
  }
  const wanted = () => Object.assign({}, PLAIN, open.week ? { fy: open.week.fy, w: open.week.w } : {});
  async function googleLogin() {
    if (framed) { window.open(location.pathname + '?mode=view&signin=1', '_blank'); $('#login-msg').textContent = '開いたタブでログインしてください。終わると、この画面が続きます。'; return; } // Google の画面は枠の中に出せない
    const boot = await post(CFG.gasUrl, { action: 'bootstrap' });
    const clientId = boot.out.data && boot.out.data.clientId;
    if (!clientId || !CFG.oauthRedirectUri) { $('#login-msg').textContent = 'ログインの設定がまだです（確認用サーバーでは、下の見本のアカウントを使ってください）。'; return; }
    const L = window.Md52Login; const s = L.randomState(window.crypto); L.rememberState(localStorage, s, Date.now());
    try { sessionStorage.setItem(OPEN_KEY, location.search); } catch (e) { /* 戻ったら、いちばん新しい週を開く */ }
    location.href = L.buildRedirectUrl(clientId, CFG.oauthRedirectUri, s);
  }
  // 型（直近の冊から起こした、部門ごとの形）と過去の週は、縮めた字（gzip）で届く。型は縮めたまま覚え、使うときに開く
  const PLAIN = typeof DecompressionStream === 'function' ? {} : { plain: 1 }; // 開けない古いブラウザには、窓口が開いた字を返す
  async function unzip(text) {
    const b = atob(text), u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i);
    return new Response(new Blob([u]).stream().pipeThrough(new DecompressionStream('gzip'))).text();
  }
  async function openText(text) { return JSON.parse(text[0] === '{' ? text : await unzip(text)); }
  async function openTemplate(dept) {
    const k = state.templates[dept]; if (!k) return null; const o = state.opened[dept]; if (o && o.version === k.version) return o.t;
    const t = await openText(k.text); if (state.templates[dept] === k) state.opened[dept] = { version: k.version, t }; return t;
  }
  function knownTemplates() { const t = {}; Object.keys(state.templates).forEach((d) => { t[d] = state.templates[d].version; }); return t; }
  function loadTemplateCache() { ls.del('md52-templates-v1'); try { const o = JSON.parse(ls.get(TMPL_KEY) || '{}'); Object.keys(o).forEach((d) => { if (o[d] && o[d].version && o[d].text) state.templates[d] = o[d]; }); } catch (e) { /* 覚えなし */ } }
  function forgetTemplates() { state.templates = {}; state.opened = {}; ls.del(TMPL_KEY); }

  // ---------------------------------------------------------------- 開く
  let openNo = 0; // 週を続けて替えたとき、後から押した方だけを出す
  async function applyWorkspace(ws) {
    leaveSheet(); state.pending = {}; // 前の人の打ちかけは、その人の名前でこの端末に残っている（この人の名前では送らない）
    if (state.principal && state.principal.email !== ws.principal.email) closeGuide(); // 前の人のガイドを、ほかの人に見せない
    state.principal = ws.principal; state.weeks = ws.weeks || []; imgJobs.slice().forEach((j) => { if (j.by !== ws.principal.email) dropJob(j); }); // 前の人が送り残した画像を、ほかの人の名前で送らない
    state.fyStarts = ws.fyStarts || {}; state.canCreate = Boolean(ws.canCreate);
    $('#login').hidden = true; $('#subbar').hidden = false; $('#week-nav').hidden = false; $('#account-wrap').hidden = false; $('#guide-button').hidden = !guide;
    $('#account-label').textContent = ws.principal.label;
    $('#account-role').textContent = ws.principal.roleLabel + (ws.principal.role === 'HQ' && ws.principal.publisher ? '（店に公開できる）' : '') + '・' + ws.principal.email;
    if (CFG.dev) { $('#dev-switch').hidden = false; devList($('#dev-switch-list')); }
    document.querySelectorAll('.view-tabs [data-need]').forEach((b) => { const need = b.dataset.need; b.hidden = need === 'po' ? ws.principal.role !== 'PO' : ws.principal.role === 'VIEW'; });
    state.want = open.dept || state.want || ls.get(DEPT_KEY) || (ws.principal.role === 'VIEW' ? '運営' : '野菜'); // 前に見ていた部門
    if (state.weeks.length) ls.set(LATEST_KEY, state.weeks[state.weeks.length - 1].key); // 次に開くとき、画像を先に頼むため
    state.note = open.signin ? 'ログインできました。元の画面に戻ってください（このタブは閉じてかまいません）。' : '';
    if (ws.week && open.week && ws.week.week.key !== C.weekKey(open.week.fy, open.week.w)) state.note = open.week.w + '週は、まだ店に公開されていません。いちばん新しい公開の週（' + ws.week.week.w + '週）を出しています。';
    open.week = null; // 指した週を開くのは、最初の1回だけ
    if (ws.week) await applyWeek(ws.week, ++openNo); else { banner('まだ見られる週がありません（店に公開した週だけ見られます）。'); showView('weeks'); }
    if (ws.week || ws.principal.notRegistered) renderBanner();
    if (guide && !guideBegan) { guideBegan = true; guide.start(open.guide); open.guide = false; }
    nextPoll();
  }
  async function applyWeek(wd, my, again) {
    let sheets = wd.sheets || {}; const key = wd.week.key, look = Boolean(wd.view);
    try {
      if (look) { // 過去の週: 見る形（答えの値だけ）
        const o = await openText(wd.view); sheets = {};
        Object.keys(o.depts).forEach((d) => { sheets[d] = { look: true, t: o.depts[d].t, images: o.depts[d].images || [], cells: {}, rev: {}, seq: 0, beat: '', editable: false }; });
      } else {
        const fresh = Object.keys(wd.templates || {}); fresh.forEach((d) => { state.templates[d] = { version: sheets[d].template, text: wd.templates[d] }; });
        if (fresh.length) { try { ls.set(TMPL_KEY, JSON.stringify(state.templates)); } catch (e) { /* 覚えなくても動く */ } }
      }
      const want = state.want || state.dept, first = sheets[want] ? want : C.DEPTS.filter((d) => sheets[d])[0];
      if (!look && first) await openTemplate(first);
    } catch (e) { // この端末が覚えていた型が壊れていた → 忘れて、全部もらい直す
      if (again || look) throw e; forgetTemplates();
      return applyWeek(await api('getWeek', Object.assign({ fy: wd.week.fy, w: wd.week.w }, PLAIN)), my, true);
    }
    if (my !== openNo) return;
    leaveSheet(); if (count()) { await settle(); if (my !== openNo) return; } // 開いている間に打った分
    clearConflicts();
    state.week = wd.week; state.sheets = sheets; state.canPublish = wd.canPublish; lastFull = Date.now();
    const want = state.want || state.dept; state.dept = sheets[want] ? want : (C.DEPTS.filter((d) => sheets[d])[0] || want); state.lack = sheets[want] ? '' : lackText(want);
    Object.keys(sheets).forEach((d) => { sheets[d].freshAt = hhmm(); if (open.view) sheets[d].editable = false; });
    trimImages(); restorePending();
    renderWeekBar(); renderDeptTabs();
    const v = ['weeks', 'settings', 'guide'].indexOf(state.view) >= 0 ? state.view : 'sheet';
    showView(v, true); // 表はここで1回だけ描く（2回描いていた）
    if (v === 'sheet') renderSheet();
    if (!look) setTimeout(async () => { for (const d of C.DEPTS) { if (!state.week || state.week.key !== key) return; try { await openTemplate(d); } catch (e) { return; } await new Promise((res) => setTimeout(res, 20)); } }, 400); // ほかの部門の型も、手の空いた間に開いておく
  }
  /** 部門を替える: 欄・型・物の場所はもう手元にあるので、その場で出してから、新しい直しを確かめる */
  async function selectDept(d) {
    if (!state.sheets[d]) { toast(lackText(d)); return; }
    state.want = d; ls.set(DEPT_KEY, d); if (d === state.dept) return;
    const t0 = performance.now(), my = openNo;
    try { await openTemplate(d); } catch (e) { forgetTemplates(); toast('この部門の型を開けませんでした。もう一度開き直します'); openWeek(state.week.fy, state.week.w); return; }
    if (my !== openNo || state.want !== d) return;
    leaveSheet(); state.dept = d; state.lack = '';
    renderDeptTabs(); renderSheet(); restMark(); nextConflict(true);
    perf('open:dept', performance.now() - t0, { dept: d }); nextPoll(0);
  }
  const lackText = (d) => '「' + d + '」は、この週の冊に無いか、確かめが要るため取り込んでいません';
  /** 週の中身と同時に、その週の画像も頼む（画像を表のあとに直列で待たない）。違う週・部門なら使わない */
  function prefetchImages(fy, w) {
    if (window.__md52 && window.__md52.noPrefetch) return; // 速さの比べ（前と後）のときだけ止める
    const dept = state.want || ls.get(DEPT_KEY) || state.dept;
    state.imgPrefetch = { key: C.weekKey(fy, w), dept, p: api('getImages', { fy, w, dept, have: Object.keys(state.imgSha).filter((h) => state.imgSha[h]).slice(-600) }).catch(() => null) };
  }
  async function openWeek(fy, w) {
    await settle(); state.note = ''; if (state.fresh && state.fresh.key === C.weekKey(fy, w)) state.fresh = null;
    const t0 = performance.now(), my = ++openNo; busy(true, '週を開いています…');
    prefetchImages(fy, w);
    try { const wd = await api('getWeek', Object.assign({ fy, w, knownTemplates: knownTemplates() }, PLAIN)); if (my !== openNo) return; await applyWeek(wd, my); perf('open:week', performance.now() - t0); }
    catch (e) { toast(e.message); } finally { if (my === openNo) busy(false); }
  }
  function weekIndex() { return state.weeks.findIndex((x) => x.fy === state.week.fy && x.w === state.week.w); }
  function renderWeekBar() {
    const wk = state.week; const range = { start: wk.start, end: wk.end };
    $('#week-label').textContent = C.weekLabel(wk.fy, wk.w, range);
    const i = weekIndex(); $('#week-prev').disabled = i <= 0; $('#week-next').disabled = i < 0 || i >= state.weeks.length - 1;
    const src = $('#week-source'); src.textContent = wk.source === 'アプリ' ? 'アプリで作った週' : '取り込んだ週（読むだけ）'; src.className = 'chip' + (wk.source === 'アプリ' ? ' app' : '');
    if (open.view) { src.hidden = wk.published; src.textContent = '店にはまだ出ていません'; } // 本部の人が見るだけの部品で開いたとき
    $('#print-button').hidden = false;
    const pub = $('#week-publish');
    pub.hidden = !(!watching() && wk.source === 'アプリ');
    pub.disabled = !state.canPublish; pub.setAttribute('aria-pressed', String(wk.published)); pub.textContent = wk.published ? '店に公開中' : '店に非公開';
    pub.title = state.canPublish ? (wk.published ? '押すと、店から見えなくなります' : '押すと、店から見えるようになります') : '店に公開できるのは、PO と「公開できる人」だけです';
    const app = wk.source === 'アプリ'; $('#excel-wrap').hidden = !app && !(wk.books || []).length; document.querySelectorAll('[data-excel]').forEach((b) => { b.hidden = !app; }); // 過去の週の Excel は、元の冊そのもの
    const ob = $('#excel-originals'); ob.replaceChildren();
    (wk.books || []).forEach((id, n) => { const b = document.createElement('button'); b.type = 'button'; b.dataset.original = id; b.textContent = '元の冊' + ((wk.books.length > 1) ? '（' + (n + 1) + '）' : '') + 'を落とす'; ob.append(b); });
  }
  function renderDeptTabs() {
    const box = $('#dept-tabs');
    if (!box.children.length) C.DEPTS.forEach((d) => { const b = document.createElement('button'); b.type = 'button'; b.textContent = d; b.dataset.dept = d; b.setAttribute('role', 'tab'); b.addEventListener('click', () => selectDept(d)); b.addEventListener('pointerenter', () => { if (state.sheets[d] && d !== state.dept) fetchImages(d).catch(() => { /* 押したときに頼み直す */ }); }); box.append(b); }); // 指を向けたら、画像を先に頼む
    Array.from(box.children).forEach((b) => { const d = b.dataset.dept, on = d === state.dept, lack = !state.sheets[d]; b.classList.toggle('on', on); b.setAttribute('aria-selected', String(on)); b.classList.toggle('lack', lack); b.title = lack ? lackText(d) : ''; if (on && b.scrollIntoView) b.scrollIntoView({ block: 'nearest', inline: 'nearest' }); });
    document.querySelector('[data-excel="dept"]').textContent = 'この部門（' + state.dept + '）の Excel';
  }
  function banner(text, kind, action) {
    const b = $('#banner'); b.replaceChildren(); if (!text) { b.hidden = true; return; }
    b.className = 'banner' + (kind ? ' ' + kind : ''); b.append(document.createTextNode(text));
    if (action) { const btn = document.createElement('button'); btn.type = 'button'; btn.className = 'btn btn-small btn-main'; btn.textContent = action.label; btn.addEventListener('click', action.run); b.append(btn); }
    b.hidden = false;
  }
  function renderBanner() {
    const p = state.principal; if (!p) return;
    const nw = state.fresh; if (nw && state.week) return banner(nw.w + '週の計画書が公開されました。', 'info', { label: nw.w + '週を見る', run: () => openWeek(nw.fy, nw.w) });
    if (state.note) return banner(state.note, 'info');
    if (state.lack) return banner(state.lack + '。いまは「' + state.dept + '」を出しています。', 'info');
    if (open.view) return banner('');
    if (p.waiting) return banner('スマレコの登録をお願いしてあります。管理者が所属を決めると、本部の人は計画書に書けます（見るのは、今のままでもできます）。', 'info');
    if (p.notRegistered) return banner('スマレコの名簿に、まだ載っていません。載ると、本部の人は計画書に書けます（見るのは、今のままでもできます）。', '', { label: '登録をお願いする', run: askRegister });
    if (p.masterNote) return banner(p.masterNote);
    if (state.week && state.week.source !== 'アプリ') return banner('取り込んだ過去の週は読むだけです（元の冊は「Excel ▾」から落とせます）。', 'info');
    banner('');
  }

  // ---------------------------------------------------------------- 表
  let view = null;
  /** 部門のいまの形: sh＝欄（覚える番地）・tm＝型・x＝番地の行き来・t と cells＝見せる番地の型と欄 */
  function sheetData(dept) {
    dept = dept || state.dept; const sh = state.sheets[dept]; if (!sh) return {};
    const tm = sh.look ? sh.t : (state.opened[dept] || {}).t; if (!tm) return { sh };
    const x = C.layoutOf(tm, sh.cells); return { sh, tm, x, t: x.t, cells: x.cells(sh.cells) };
  }
  const shapeKey = (x) => state.week.key + ':' + state.dept + ':' + x.key;
  /** 行を足せるかたまり。spare＝いちばん下の足した行が空（しまえる） */
  function blocksOf(d) { if (!d.sh.editable) return []; const n = C.countsOf(d.tm, d.sh.cells); return d.x.blocks.map((b, i) => ({ name: b.name, last: b.last, spare: n.count[i] > n.used[i] })); }
  /** 表から離れる前（部門・週・画面を替える、作り直す）に、打ちかけの値を入れ、見ていた所を部門ごとに覚える */
  function leaveSheet() { if (!view || !state.shownDept) return; view.commitEdit(); state.place[state.shownDept] = Object.assign(view.place(), { lay: state.lay }); state.shownDept = ''; }
  /** 前に見ていた所。その後に行の数が変わっていれば（ほかの人が足した・別の週に替えた）、選んでいた欄といちばん上の行を、同じ欄のまま出す */
  function lastPlace(x) {
    const p = state.place[state.dept]; if (!p || !p.lay || p.lay.key === x.key) return p;
    const to = (r) => x.viewRow(p.lay.baseRow(r)) || r; return Object.assign({}, p, { r: to(p.r), top: { r: to(p.top.r), y: p.top.y } });
  }
  function renderSheet(place) {
    if (!sheetData().t) return; leaveSheet();
    const d = sheetData(), { sh, x, t, cells } = d, t0 = performance.now();
    if (!view) view = window.Md52Sheet.create($('#grid-scroll'), { onCommit: commit, onCommitMany: commitMany, suggest: suggestFor, onPick: pickCand, noteOf: pickNote, onToast: toast, onSelect: () => {}, onImageMove: moveImage, onImageDelete: deleteImage, onImageRetry: retryImage, onPasteImages: (files) => addImages(files), onAddRow: addRow, onDropRow: dropRow });
    const reason = open.view ? '見るだけの画面です' : state.week.source !== 'アプリ' ? '過去の週は読むだけです' : '見るだけのアカウントです';
    state.values = sh.look ? {} : C.evaluateAll(t, cells); state.shown = shapeKey(x); state.shownDept = state.dept; const last = place || lastPlace(x); state.lay = x;
    view.load({ template: t, cells, values: state.values, editable: sh.editable, reason, images: shownImages(), imgData: state.imgSha, imgEditable: sh.editable, place: last, blocks: blocksOf(d) });
    view.setZoom(Number($('#zoom').value));
    $('#add-image').hidden = !sh.editable;
    perf('render:sheet', performance.now() - t0);
    renderBanner(); drawLack(); warmCands();
    loadImages();
    view.focus();
  }
  // 画像の中身は、指紋（中身から決まる字）で覚える。同じ絵は、部門や週をまたいでも1回だけ取る
  const imgWait = {}, onServer = {};
  const itemsOf = (list) => { const out = {}; (list || []).forEach((o) => (o.items || []).forEach((p) => { if (p.sha) out[p.sha] = true; })); return Object.keys(out); };
  const lackOf = (dept) => itemsOf((state.sheets[dept] || {}).images).filter((h) => state.imgSha[h] === undefined);
  function takeImages(got) { Object.keys(got || {}).forEach((h) => { state.imgSha[h] = 'data:image/' + (/^iVBOR/.test(got[h]) ? 'png' : 'jpeg') + ';base64,' + got[h]; onServer[h] = true; }); }
  /** その部門の、まだ持っていない絵を頼む（多いときは、窓口が分けて返す）。shapes＝Excel に書き戻す形も */
  function fetchImages(dept, shapes) {
    const week = state.week, key = week.key + ':' + dept, list = itemsOf(state.sheets[dept].images), lack = () => list.filter((h) => state.imgSha[h] === undefined);
    if (!(state.sheets[dept].images || []).length) return Promise.resolve(); // 貼ってある物が無い部門は、頼まない
    if (imgWait[key]) return shapes ? imgWait[key].catch(() => { /* 下で頼み直す */ }).then(() => fetchImages(dept, true)) : imgWait[key];
    shapes = Boolean(shapes && !state.shapeDone[key]); if (!lack().length && !shapes) return Promise.resolve();
    const t0 = performance.now(), n = lack().length, pf = state.imgPrefetch && state.imgPrefetch.key === week.key && state.imgPrefetch.dept === dept ? state.imgPrefetch.p : null; if (pf) state.imgPrefetch = null;
    const p = (async () => {
      let r = pf ? await pf : null; if (r) takeImages(r.images);
      for (let i = 0; i < 12 && (shapes || lack().length); i++) {
        r = await api('getImages', Object.assign({ fy: week.fy, w: week.w, dept, have: list.filter((h) => state.imgSha[h]) }, shapes ? { shapes: true } : {})); takeImages(r.images);
        if (r.shapes) { Object.assign(state.shapes, r.shapes); state.shapeDone[key] = true; shapes = false; }
        if (!r.more) { lack().forEach((h) => { state.imgSha[h] = ''; }); break; } // 置き場に無い絵。待たせ続けず「画像がありません」と出す
      }
      perf('api:images', performance.now() - t0, { n, dept });
    })();
    imgWait[key] = p; const free = () => { delete imgWait[key]; }; p.then(free, free); return p;
  }
  /** いま出ている部門の絵を、取って出す。取れなければ、少しあけて2回まで頼み直す */
  async function loadImages(again) {
    const week = state.week, dept = state.dept; if (!week || !state.sheets[dept] || !lackOf(dept).length) return;
    try { await fetchImages(dept); if (isHere(week, dept)) { drawImages(); if (lackOf(dept).length) loadImages(); } }
    catch (e) { if (!isHere(week, dept)) return; if ((again || 0) < 2) setTimeout(() => { if (isHere(week, dept)) loadImages((again || 0) + 1); }, 4000); else toast('画像を読み込めませんでした: ' + e.message); }
  }
  /** 覚えた絵が多くなりすぎたら、いまの週に無い物から捨てる */
  function trimImages() {
    let size = 0; Object.keys(state.imgSha).forEach((h) => { size += state.imgSha[h].length; }); if (size < 60000000) return;
    const keep = {}; Object.keys(state.sheets).forEach((d) => itemsOf(state.sheets[d].images).forEach((h) => { keep[h] = true; })); imgJobs.forEach((j) => { keep[j.sha] = true; });
    Object.keys(state.imgSha).forEach((h) => { if (!keep[h]) delete state.imgSha[h]; });
  }
  function commit(ref, text) { commitMany([[ref, text]]); }
  function commitMany(list) {
    const { sh, tm, x, t, cells } = sheetData(); if (!t || !sh.editable) return;
    list = dropOldNumbers(list); const t0 = performance.now(), changed = [], rows = {}, pend = pendOf(state.dept);
    const put = (base, value) => { putPending(pend, sh, base, value, Number(sh.rev[base] || 0)); changed.push(base); };
    for (const [ref, text] of list) { // ref＝見せる番地
      const kind = C.cellKind(t, cells, ref), p = C.parseRef(ref), base = x.baseRef(ref), own = t.cells[ref] || {}, css = t.styles.css[C.styleIndex(t, ref)] || {}; if (kind !== 'input' && kind !== 'formula') continue;
      const now = C.cellContent(t, cells, ref); if (now.f && text === now.f) continue; // 式を見ただけ
      const r = C.readInput(text, css.fmt, state.week.start);
      if (r.error) { toast(ref + ': ' + r.error); continue; }
      let value = r.value; if (value === '' && own.f) value = { f: own.f }; // 型に式がある欄を空にしたら、型の式に戻す
      if (C.isFormulaVal(value)) value = { f: x.baseFormula(value.f, p.r) };
      const cur = now.f ? { f: x.baseFormula(now.f, p.r) } : (now.v === undefined ? '' : now.v);
      if (C.sameValue(cur, value)) continue;
      put(base, value); if (value !== '' && !C.isFormulaVal(value)) rows[p.r] = true;
    }
    if (!changed.length) return;
    C.fillFormulas(tm, x, x.cells(sh.cells), Object.keys(rows).map(Number)).forEach(([ref, v]) => put(x.baseRef(ref), { f: x.baseFormula(v.f, C.parseRef(ref).r) })); // 空の商品の行に初めて打ったら、見本の行の式（昨比・利益率など）も入れる
    repaint(changed);
    perf('edit:recalc', performance.now() - t0, { cells: changed.length });
    keepPending(); scheduleSave();
  }
  /** 欄の値が変わったあと（覚える番地で渡す）: 計算し直して、変わった欄だけを描く。行の数が変わったときだけ、表を作り直す */
  function repaint(refs) {
    const d = sheetData(), { x, t, cells } = d; if (!t || !view || state.shownDept !== state.dept) return;
    if (state.shown !== shapeKey(x)) { renderSheet(); return; }
    const before = state.values || {}; state.values = C.evaluateAll(t, cells);
    const diff = refs.map(x.viewRef).filter(Boolean); Object.keys(state.values).forEach((k) => { if (!C.sameValue(before[k], state.values[k])) diff.push(k); });
    view.update(cells, state.values, diff); view.setBlocks(blocksOf(d)); drawLack();
  }

  // ---------------------------------------------------------------- 商品名の欄で、候補から選ぶ（番号と名前を、組で入れる）
  //   候補は部門ごとに1回だけ取り、画面を開いている間だけ覚える（この PC には残さない）。取れなくても、打つのは止めない。
  const Cand = window.Md52Cand; let cands = {};
  function forgetCands() { cands = {}; }
  function loadCands(dept) {
    const old = cands[dept]; if (old && old.got) { old.go(); return; } if (old && (old.busy || Date.now() - old.at < 20000)) return;
    const c = cands[dept] = { x: null, busy: true, at: Date.now(), got: null }, t0 = performance.now(), here = () => cands[dept] === c; let on = false, done = false;
    // 探す鍵は、手の空いた間に少しずつ作る。ほかの部門を見ている間は止める（部門の切り替えを遅くしない）。戻ったら続きから
    const step = () => { if (!here() || state.dept !== dept) { on = false; return; } if (!c.x) c.x = Cand.build(dept, c.got.file, c.got.written); if (!Cand.work(c.x, 8)) { setTimeout(step, 0); return; } on = false; done = true; const N = window.SearchNorm, Q = N.terms('あ'); Cand.search(c.x, 'あ').forEach((it) => N.locate(it.name, Q)); /* 1字めを打つ前に、探す部品を一度動かしておく（初めの1回だけ重い） */ perf('cand:ready', performance.now() - t0, { dept }); drawLack(); if (view) view.refreshSuggest(); };
    c.go = () => { if (on || done) return; on = true; setTimeout(step, 0); };
    api('getCandidates', Object.assign({ dept }, PLAIN)).then(async (r) => { const file = r.file ? await openText(r.file) : null; if (!here()) return; c.got = { file, written: r.written }; c.busy = false; c.go(); }).catch(() => { c.busy = false; c.failed = true; if (here() && view) view.refreshSuggest(); });
  }
  let candT = null;
  function warmCands() { clearTimeout(candT); const dept = state.dept, d = sheetData(); if (!d.t || !d.sh.editable || !C.pickable(dept)) return; candT = setTimeout(() => { if (state.dept === dept && state.session) loadCands(dept); }, 1500); } // 表を出して落ち着いてから
  /** 打っている欄（見せる番地）の候補。商品名・番号の欄でなければ null */
  function suggestFor(ref, text) {
    const d = sheetData(); if (!d.t || !d.sh.editable || !text.trim()) return null; const at = C.pickAt(state.dept, d.tm, d.x.baseRef(ref)); if (!at) return null;
    const c = cands[state.dept]; if (!c || !c.x) { loadCands(state.dept); return cands[state.dept].failed ? null : { items: [], note: '候補を読み込んでいます…' }; }
    if (!Cand.work(c.x, 30)) { loadCands(state.dept); return { items: [], note: '候補を読み込んでいます…' }; }
    const t0 = performance.now(), Q = window.SearchNorm.terms(text), list = Cand.search(c.x, text); perf('cand:search', performance.now() - t0, { n: list.length });
    return { items: list.map((it) => ({ title: it.name, sub: Cand.describe(it), tag: it.past ? '前に書いた ' + (it.past.fy === state.week.fy ? '' : it.past.fy + '年度 ') + it.past.w + '週' : (it.whole ? '分類' : (it.old ? 'いまは別の名前' : '')), kind: it.past ? 'past' : (it.whole ? 'whole' : 'old'), hl: window.SearchNorm.locate(it.name, Q), value: it })),
      note: list.length || text.trim().length < 2 || /[\r\n]/.test(text) ? '' : '候補に無い名前です。このまま入れられます' };
  }
  const asText = (s) => (/^[=＝'\d]/.test(s) ? "'" + s : s); // 数字や = で始まる名前も、字のまま入れる
  const cellText = (d, ref) => { const c = ref ? C.cellContent(d.t, d.cells, ref) : {}; return c.f || c.v === undefined || C.isDateVal(c.v) ? '' : String(c.v).trim(); };
  /** 選んだ品を入れる。名前の欄から選んだら名前と番号・番号の欄から選んだら番号（名前が空か、別の品なら名前も） */
  function pickCand(ref, it) {
    const d = sheetData(), at = d.t && C.pickAt(state.dept, d.tm, d.x.baseRef(ref)); if (!at) return;
    const nameRef = d.x.viewRef(at.name), noRef = at.no ? d.x.viewRef(at.no) : '', like = Cand.nameLike(cellText(d, nameRef), it.name), list = [];
    if (at.field === 'name' || !like) list.push([nameRef, asText(it.name)]);
    if (noRef && (it.no ? !(at.hero && it.whole) : !like)) list.push([noRef, Cand.numberText(it, at.side)]);
    commitMany(list);
  }
  /** 外の列の番号は、名前とひと組。名前を別の商品に打ち替えた（か消した）ら、前の番号も外す */
  function dropOldNumbers(list) {
    const d = sheetData(); if (!C.pickable(state.dept)) return list; const has = {}, more = []; list.forEach((x) => { has[x[0]] = true; });
    list.forEach(([ref, text]) => {
      const at = C.pickAt(state.dept, d.tm, d.x.baseRef(ref)); if (!at || at.field !== 'name' || !at.side) return; const noRef = d.x.viewRef(at.no), no = cellText(d, noRef), old = cellText(d, ref), now = String(text).trim();
      if (!no || has[noRef] || now === old || (now && (Cand.nameLike(now, old) || Cand.nameLike(now, no.replace(/^\S+\s*/, ''))))) return; more.push([noRef, '']);
    });
    if (more.length) toast('別の商品になったので、番号も外しました'); return more.length ? list.concat(more) : list;
  }
  function pickNote(ref) {
    const d = sheetData(); if (!d.t) return ''; const at = C.pickAt(state.dept, d.tm, d.x.baseRef(ref)); if (!at) return '';
    return at.field === 'name' ? '打つと商品の候補が出ます（↓ で選ぶ・Enter は打ったまま）' : (at.side ? '商品の番号（名前の欄で候補を選ぶと入ります・印刷には出ません）' : '番号か名前を打つと、商品の候補が出ます');
  }
  /** 「番号なし n」: 番号の無い行・番号と名前が合わない行。押すと、行ごとに近い候補を出し、その場で入れられる */
  function lackRows() { const d = sheetData(); if (!d.t || !d.sh.editable || !C.pickable(state.dept)) return []; return Cand.lacking((cands[state.dept] || {}).x, C.planRows(state.dept, d.tm, d.sh.cells)); }
  function drawLack() {
    const n = lackRows().length, b = $('#lack-button'); $('#lack-wrap').hidden = !n; if (!n) { $('#lack-menu').hidden = true; return; }
    b.textContent = '番号なし ' + n + ' ▾'; if (!$('#lack-menu').hidden) drawLackList();
  }
  function drawLackList() {
    const box = $('#lack-menu'), rows = lackRows(), c = cands[state.dept] || {}, el = (tag, cls, text) => { const e = document.createElement(tag); e.className = cls || ''; if (text !== undefined) e.textContent = text; return e; };
    loadCands(state.dept); const d = sheetData(), view1 = (r) => d.x.viewRow(r), put = (r, text) => { commitMany([[d.x.viewRef(r.noRef), text]]); toast(view1(r.row) + ' 行目に' + (text ? '番号を入れました' : 'あった番号を外しました')); };
    const top = box.scrollTop; box.replaceChildren(el('p', 'pop-note', '番号があると、後で売れた数と比べられます。名前は変わりません。'));
    rows.forEach((r) => {
      const one = el('div', 'lack-row'), head = el('div', 'lack-head'), go = el('button', 'lack-go', view1(r.row) + '行目　' + r.name); go.type = 'button'; go.title = 'この行へ'; go.addEventListener('click', () => { box.hidden = true; view.select(d.x.viewRef(r.nameRef)); view.focus(); }); head.append(go);
      if (r.why === 'differ') { const off = el('button', 'btn btn-small', '番号を外す'); off.type = 'button'; off.addEventListener('click', () => put(r, '')); head.append(el('span', 'lack-why', 'いまの番号は「' + r.noName + '」'), off); } one.append(head);
      const near = c.x && Cand.work(c.x, 60) ? Cand.suggest(c.x, r.name, 3) : null;
      if (!near) one.append(el('p', 'pop-note', c.failed ? '候補を読めませんでした' : '候補を読み込んでいます…')); else if (!near.length) one.append(el('p', 'pop-note', '近い名前の候補がありません（名前の欄で打つと探せます）'));
      (near || []).forEach((it) => { const line = el('div', 'lack-cand'), tx = el('div', 'lack-tx'); tx.append(el('span', 'sug-t', it.noName || it.name), el('span', 'sug-sub', Cand.describe(it))); const b = el('button', 'btn btn-small', '入れる'); b.type = 'button'; b.addEventListener('click', () => put(r, Cand.numberText(it, r.side))); line.append(tx, b); one.append(line); });
      box.append(one);
    });
    box.scrollTop = top;
  }
  /** 行を足す・しまう: 足した行の数も、1つの欄として保存する（ほかの人の欄の番地は動かない） */
  function setRows(i, change, done) {
    if (!view) return; view.commitEdit(); const d = sheetData(); if (!d.t || !d.sh.editable || state.shownDept !== state.dept) return;
    const n = C.countsOf(d.tm, d.sh.cells), ref = C.countRef(i), next = n.count[i] + change;
    if (next > C.ADD_MAX) { toast('足せるのは ' + C.ADD_MAX + ' 行までです'); return; } if (next < n.used[i]) { toast('中身のある行は、しまえません（先に消してください）'); return; }
    putPending(pendOf(state.dept), d.sh, ref, next, Number(d.sh.rev[ref] || 0));
    const at = sheetData().x.blocks[i].last; renderSheet(Object.assign(view.place(), { r: at, picked: true })); view.showSel(); keepPending(); scheduleSave(); toast('「' + d.x.blocks[i].name + '」' + done(at));
  }
  function addRow(i) { setRows(i, 1, (at) => 'に1行足しました（' + at + ' 行目）'); }
  function dropRow(i) { setRows(i, -1, () => 'の空の行を1つしまいました'); }

  // ---------------------------------------------------------------- 自動保存（手が止まって 0.7秒・1本ずつ）
  //   送る前の値は state.pending（部門 → 欄〈覚える番地〉 → {value, base＝読んだ世代, over＝相手の値を見て上書き, was＝打つ前の値}）と、この PC の覚えの両方に置く。
  //   保存できたと返るまで消さない。同じ値を何度送っても、窓口の世代で1回になる。
  let saveT = null;
  const has = (o, k) => Object.prototype.hasOwnProperty.call(o, k);
  const pendOf = (dept) => state.pending[dept] || (state.pending[dept] = {});
  const count = () => Object.keys(state.pending).reduce((n, d) => n + Object.keys(state.pending[d]).length, 0); // 全部門の、まだ送っていない欄
  function putPending(pend, sh, ref, value, base, over) {
    const old = pend[ref];
    pend[ref] = { value, base: old ? old.base : base, was: old ? old.was : (has(sh.cells, ref) ? sh.cells[ref] : undefined) };
    if (over) { pend[ref].base = base; pend[ref].over = true; }
    sh.cells[ref] = value;
  }
  function putBack(sh, ref, was) { if (was === undefined) delete sh.cells[ref]; else sh.cells[ref] = was; }
  function pendKey(week, dept) { return PEND_KEY + week.key + ':' + dept; }
  function storePending(week, dept, pend) { const k = pendKey(week, dept); if (Object.keys(pend).length) ls.set(k, JSON.stringify({ by: state.principal ? state.principal.email : '', items: pend })); else ls.del(k); }
  function keepPending() { if (!state.week) return; storePending(state.week, state.dept, pendOf(state.dept)); if (count()) setSave('busy', '保存中…（' + count() + ' 欄）'); }
  function restorePending() {
    state.pending = {}; if (!state.week) return;
    Object.keys(state.sheets).forEach((dept) => {
      const sh = state.sheets[dept]; if (!sh.editable) return;
      try {
        const p = JSON.parse(ls.get(pendKey(state.week, dept)) || 'null'); if (!p || !p.items || p.by !== state.principal.email) return;
        const pend = pendOf(dept); Object.keys(p.items).forEach((ref) => { const x = p.items[ref]; putPending(pend, sh, ref, x.value, x.base, x.over === true); pend[ref].base = x.base; });
      } catch (e) { /* なし */ }
    });
    if (count()) { setSave('busy', '保存中…（' + count() + ' 欄）'); setTimeout(scheduleSave, 50); } else restMark();
  }
  /** 送る字が無いときの、上の印: 重なり → 送れていない画像 → 送っている画像 → ✓ */
  function restMark() {
    const sh = state.sheets[state.dept]; if (sh && !sh.editable) { freshMark(true); return; }
    if (count()) { setSave('busy', '保存中…（' + count() + ' 欄）'); return; } if (conflicts.length) { conflictMark(); return; }
    const bad = imgJobs.filter((j) => j.err).length, run = imgJobs.length - bad;
    if (bad) setSave('err', '⚠ 画像 ' + bad + ' 枚を送れていません（画像の「もう一度」を押してください）'); else if (run) setSave('busy', '画像を送っています…（' + run + ' 枚）'); else if (imgBusy) setSave('busy', '画像の置き場を保存しています…'); else setSave('', '✓ 自動保存' + (state.lastSaveAt ? ' ' + state.lastSaveAt : ''));
  }
  function scheduleSave() { clearTimeout(saveT); saveT = setTimeout(() => { flushNow(); }, 700); }
  /** 週を替える・公開する・Excel にする前に、送る前の値を全部送り終える */
  async function settle() { for (let bad = 0; bad < 3 && (count() || state.saving);) { const n = count(); await flushNow(); if (count() && count() >= n) bad++; } }
  const SAVE_MAX = 250; // 1回に送る欄の数
  function flushNow() {
    clearTimeout(saveT);
    if (state.saving) return state.saving.then(() => (count() ? flushNow() : null));
    if (!count() || !state.week || !state.session) return Promise.resolve();
    // 送る間に週や部門を替えても混ざらないように、いまの物を手元に取る。見ている部門から順に、1本ずつ
    const week = state.week, sheets = state.sheets, all = state.pending, depts = Object.keys(all).sort((a, b) => (b === state.dept) - (a === state.dept));
    setSave('busy', '保存中…'); state.saveErr = false;
    state.saving = (async () => {
      for (const dept of depts) {
        const pend = all[dept], refs = Object.keys(pend);
        for (let i = 0; i < refs.length; i += SAVE_MAX) {
          const some = refs.slice(i, i + SAVE_MAX).filter((r) => pend[r]); if (!some.length) continue;
          const job = { week, dept, sh: sheets[dept], pend, batch: {}, id: rid() }; some.forEach((r) => { job.batch[r] = pend[r]; });
          if (!(await sendJob(job, some))) return;
        }
      }
    })().finally(() => { state.saving = null; if (!count() && !state.saveErr && state.session) restMark(); });
    return state.saving;
  }
  async function sendJob(job, refs) {
    const { week, dept, pend, batch } = job; const t0 = performance.now(), ops = imageOps;
    const changes = refs.map((r) => ({ ref: r, value: batch[r].value, base: batch[r].base, over: batch[r].over === true }));
    const live = () => Boolean(state.week && state.week.key === week.key && state.sheets[dept]), here = () => live() && state.dept === dept;
    const done = () => { storePending(week, dept, pend); if (live() && count()) setSave('busy', '保存中…（' + count() + ' 欄）'); };
    for (let attempt = 0; attempt < 3; attempt++) {
      try {
        const r = await api('saveCells', { fy: week.fy, w: week.w, dept, changes, since: job.sh.seq }, job.id);
        const sh = live() ? state.sheets[dept] : job.sh; const clash = [], back = [];
        r.applied.forEach((a) => {
          sh.rev[a.ref] = a.rev; const p = pend[a.ref]; if (!p) return;
          if (C.sameValue(p.value, batch[a.ref].value)) delete pend[a.ref]; else { p.base = a.rev; p.was = batch[a.ref].value; delete p.over; } // 送っている間に打ち直した → 次に送る
        });
        r.conflicts.forEach((c) => {
          const mine = (pend[c.ref] || batch[c.ref]).value; delete pend[c.ref]; sh.cells[c.ref] = c.theirs; sh.rev[c.ref] = c.rev; back.push(c.ref);
          if (C.countIndex(c.ref) < 0) clash.push({ c, mine }); else if (mine > Number(c.theirs || 0)) putPending(pend, sh, c.ref, mine, c.rev, true); // 足した行の数の重なりは、多い方にそろえる（聞かない）
        });
        state.lastSaveAt = hhmm(); done(); if (Object.keys(pend).length) scheduleSave();
        if (live()) { if (back.length && here()) repaint(back); if (clash.length) addConflicts(week, dept, clash); applyNews(r, week, dept, ops); }
        else if (clash.length) toast(week.w + '週 ' + dept + ' の ' + clash.length + ' 欄は、ほかの人が先に直していました（その人の値のままです）');
        perf('save:roundtrip', performance.now() - t0, { cells: changes.length });
        return true;
      } catch (e) {
        if (e.code === 'SESSION') return false; // 打った値は、この PC に残っている。同じ人がログインし直すと続きから送る
        if (e.code === 'INPUT' || e.code === 'DENIED' || e.code === 'NOTFOUND') { // 送り直しても通らない物だけ。ほか（混雑・通信・設定）は、値を残して送り直す
          const bad = e.cell && batch[e.cell] ? [e.cell] : refs; // 1欄だけの理由なら、その欄だけ戻して、ほかは送り直す
          const sh = live() ? state.sheets[dept] : job.sh; state.saveErr = true;
          bad.forEach((ref) => { const p = pend[ref]; if (!p) return; putBack(sh, ref, p.was); delete pend[ref]; });
          storePending(week, dept, pend); if (here()) { repaint(bad); setSave('err', '⚠ ' + e.message); }
          toast((bad.length === 1 ? dept + ' ' + label(dept, bad[0]) + ': ' : '') + e.message + '（打つ前の値に戻しました）');
          if (Object.keys(pend).length) scheduleSave();
          return true;
        }
        await new Promise((res) => setTimeout(res, 800 * (attempt + 1) + Math.random() * 600)); // 混んだときに、みんなが同じ間で送り直さないように散らす
      }
    }
    if (live()) setSave('err', '⚠ 保存できませんでした（入れた値は消えません。続けて打つか、少し待つと送り直します）');
    setTimeout(scheduleSave, 5000); return false;
  }

  // ---------------------------------------------------------------- 重なり（同じ欄を、ほかの人が先に直した）。1つずつ順に聞く
  let conflicts = [];
  /** 人に見せる番地（足した行があると、覚える番地とは違う） */
  function label(dept, ref) { const { tm, x } = sheetData(dept); return tm ? C.labelOf(tm, x, ref) : ref; }
  /** 欄の値 → 人に見せる字（式の中の番地も、見せる番地に） */
  function shownValue(dept, ref, v) { if (v === '' || v === undefined || v === null) return ''; const { x } = sheetData(dept), p = C.parseRef(ref); return C.isFormulaVal(v) && x && p ? x.viewFormula(v.f, p.r) : C.editText(v); }
  function addConflicts(week, dept, list) { list.forEach((x) => { conflicts = conflicts.filter((y) => y.dept !== dept || y.c.ref !== x.c.ref); conflicts.push({ key: week.key, dept, c: x.c, mine: x.mine }); }); nextConflict(); }
  /** 重なりが残っている間は、上の保存の印の所に出しておく（離れた欄に居ても気づけるように）。押すと、その欄へ送る */
  function conflictMark() {
    const n = conflicts.length; if (!n) return; const at = conflicts[0]; setSave('err', '⚠ 重なり ' + n + ' 欄（' + at.dept + ' ' + label(at.dept, at.c.ref) + '）');
    const b = document.createElement('button'); b.type = 'button'; b.className = 'btn btn-small'; b.textContent = '見る'; b.addEventListener('click', async () => { if (state.view !== 'sheet') showView('sheet'); if (state.dept !== at.dept) await selectDept(at.dept); nextConflict(); view.showConflictPlace(); }); $('#save-state').append(b);
  }
  function clearConflicts() { conflicts = []; if (view) view.hideConflict(); }
  function nextConflict(quiet) {
    conflicts = conflicts.filter((x) => state.week && x.key === state.week.key).sort((a, b) => (b.dept === state.dept) - (a.dept === state.dept)); // いまの部門の物から
    if (!view) return;
    const mineHere = conflicts.filter((x) => x.dept === state.dept), dept = state.dept, { x: lay } = sheetData();
    if (!mineHere.length || !lay || state.shownDept !== dept) { view.hideConflict(); if (!quiet && !state.saving) restMark(); return; }
    const { c, mine } = mineHere[0], n = mineHere.length;
    const who = c.by ? c.by.split('@')[0] : 'ほかの人'; const at = c.at ? hhmm(new Date(c.at)) : '';
    const show = (v) => shownValue(dept, c.ref, v) || '（空）', name = lay.viewRef(c.ref) || label(dept, c.ref);
    const theirs = (some) => { conflicts = conflicts.filter((x) => some.indexOf(x) < 0); nextConflict(); toast(some.length === 1 ? name + ' は ' + who + ' さんの値のままです' : some.length + ' 欄とも、先に直した人の値のままです'); };
    const own = (some) => {
      const { sh } = sheetData(); conflicts = conflicts.filter((x) => some.indexOf(x) < 0);
      some.forEach((x) => putPending(pendOf(dept), sh, x.c.ref, x.mine, x.c.rev, true)); // 見た世代のままなら上書き。その間にまた変わっていれば、もう一度聞く
      repaint(some.map((x) => x.c.ref)); keepPending(); nextConflict(); flushNow();
    };
    const actions = [
      { label: who + ' さんの値にする', run: () => theirs([mineHere[0]]) },
      { label: '自分の値で上書き', main: true, run: () => own([mineHere[0]]) }
    ];
    if (n > 1) actions.push({ label: '残り ' + n + ' 欄とも、先に直した人の値', run: () => theirs(mineHere) }, { label: '残り ' + n + ' 欄とも、自分の値', run: () => own(mineHere) });
    view.showConflict(lay.viewRef(c.ref) || C.refOf(lay.blocks.length ? lay.blocks[0].last : 1, 1), name, who + ' さんが ' + at + ' に「' + show(c.theirs) + '」にしました。あなたが打ったのは「' + show(mine) + '」です。どちらにしますか？' + (n > 1 ? '（重なりは、あと ' + n + ' 欄）' : ''), actions);
    if (!count()) conflictMark();
  }

  // ---------------------------------------------------------------- ほかの人の直し（保存の返事と、裏の確かめで届く）
  let imageOps = 0, imgBusy = 0; // 自分が画像を貼る・動かす・外すたびに進む／送っている途中の数（その間に頼んだ返事の画像の並びは使わない）
  function applyNews(r, week, dept, opsBefore) {
    if (r.weeks) applyWeeks(r.weeks);
    const sh = state.sheets[dept]; if (!sh || !state.week || state.week.key !== week.key) return;
    const here = Boolean(view && state.dept === dept && state.shownDept === dept), d = here ? sheetData() : {}, typing = here ? view.editingRef() : '', editing = typing && d.x ? d.x.baseRef(typing) : '';
    const pend = state.pending[dept] || {}, flash = []; let others = 0, left = false;
    let list = (r.full ? Object.keys(r.full.rev).map((ref) => ({ ref, value: r.full.cells[ref], rev: r.full.rev[ref] })) : []).concat(r.changes || [])
      .filter((x) => C.parseRef(x.ref) && !pend[x.ref] && Number(sh.rev[x.ref] || 0) < x.rev); // 自分が送る前の欄は残す（重なりは保存で分かる）
    if (editing) { // 打っている最中は、行の数が変わる直しを当てない（打っている欄がずれる）
      const next = Object.assign({}, sh.cells); list.forEach((x) => { next[x.ref] = x.value; });
      if (C.layoutOf(d.tm, next).key !== d.x.key) list = list.filter((x) => { const moves = C.countIndex(x.ref) >= 0 || C.parseRef(x.ref).r >= 1000; if (moves) left = true; return !moves; });
    }
    list.forEach((x) => {
      if (x.ref === editing) { left = true; return; } // いま打っている欄は、打ち終わって保存したときに重なりを知らせる
      sh.cells[x.ref] = x.value; sh.rev[x.ref] = x.rev; flash.push(x.ref); if (x.by !== state.principal.email) others++;
    });
    if (flash.length && here) {
      repaint(flash); const y = sheetData().x, seen = flash.filter((q) => C.countIndex(q) < 0).map(y.viewRef).filter(Boolean);
      if (others) { view.flash(seen); toast(seen.length ? (watching() ? '計画書が新しくなりました ' : 'ほかの人の直しが届きました ') + seen.length + ' 欄（黄色の欄）' : 'ほかの人が、行を足すか、しまいました'); }
    }
    if (r.images) { if (opsBefore === imageOps && !imgBusy) { sh.images = r.images; itemsOf(r.images).forEach((h) => { if (state.imgSha[h] === '') delete state.imgSha[h]; }); if (here) { drawImages(); loadImages(); } } else left = true; }
    if (r.week) { state.week = r.week; const i = weekIndex(); if (i >= 0) state.weeks[i] = r.week; renderWeekBar(); renderBanner(); }
    if (r.seq && !left) sh.seq = Math.max(sh.seq || 0, r.seq); // 当て残しがあれば進めない（次にもう一度届く）
    sh.beat = left ? '' : (r.beat || sh.beat);
  }
  /** 週の一覧が変わった（足された・店への公開が変わった） */
  function applyWeeks(list) {
    const had = {}; state.weeks.forEach((x) => { had[x.key] = true; }); const add = list.filter((x) => !had[x.key]).pop(); state.weeks = list;
    if (list.length) ls.set(LATEST_KEY, list[list.length - 1].key);
    if (state.week && state.principal) renderWeekBar(); if (state.view === 'weeks') renderWeeks();
    if (!add) return; if (watching()) { state.fresh = add; renderBanner(); } else toast(add.w + '週が足されました');
  }
  /** 見ていた週が、店に公開されなくなった */
  function weekGone(week) {
    state.weeks = state.weeks.filter((x) => x.key !== week.key); const last = state.weeks[state.weeks.length - 1];
    if (last) { openWeek(last.fy, last.w).then(() => { state.note = week.w + '週は、店への公開が止まりました。' + last.w + '週を出しています。'; renderBanner(); }); return; }
    state.week = null; state.sheets = {}; ls.del(LATEST_KEY); $('#view-sheet').hidden = true; $('#week-nav').hidden = true; $('#print-button').hidden = true; $('#save-state').hidden = true; banner(week.w + '週は、店への公開が止まりました。まだ見られる週がありません。');
  }
  // 確かめの間（窓口が同時に動ける本数は全員で 30。触っている間は短く・触っていなければ長く・見ていないタブは止める・失敗が続けば倍に）
  //   たいていは合図だけの確かめ（窓口は表を読まない）。合図の覚えが消えたとき・週の一覧のために、本部は1分・店は5分に1回、本当に読む。
  let pollT = null, polling = null, pollFails = 0, lastPoll = 0, lastFull = 0, lastDept = '', lastTouch = Date.now();
  function pace() { const idle = Date.now() - lastTouch, p = watching() ? [30000, 60000, 300000] : [10000, 30000, 120000]; const ms = idle < 180000 ? p[0] : (idle < 1800000 ? p[1] : p[2]); return pollFails ? Math.max(ms, Math.min(120000, ms * Math.pow(2, Math.min(pollFails, 4)))) : ms; }
  function nextPoll(ms) {
    clearTimeout(pollT); if (document.visibilityState !== 'visible' || !state.session) return;
    pollT = setTimeout(() => { if (window.__md52.noPoll) return nextPoll(); poll().then(() => nextPoll()); }, (ms === undefined ? pace() : ms) * (0.9 + Math.random() * 0.2)); // 全員が同じ時に来ないように散らす
  }
  function touched() { const idle = Date.now() - lastTouch; lastTouch = Date.now(); if (idle > 180000) nextPoll(200); }
  function poll(full) {
    if (polling) return polling.then(() => (state.dept !== lastDept ? poll(full) : undefined)); // 確かめている間に部門を替えた → 続けて、いまの部門を確かめる
    if (document.visibilityState !== 'visible' || !state.session || !state.week || !state.principal || count() || state.saving) return Promise.resolve();
    const week = state.week, dept = state.dept, sh = state.sheets[dept], ops = imageOps, now = Date.now(); if (!sh) return Promise.resolve();
    const real = full === true || !sh.beat || now - lastFull >= (watching() ? 300000 : 60000); lastPoll = now; lastDept = dept;
    polling = (async () => {
      try {
        const r = await api('getChanges', Object.assign({ fy: week.fy, w: week.w, dept, since: sh.seq, weeksSig: C.weeksSig(state.weeks) }, real ? {} : { beat: sh.beat }));
        const was = pollFails; pollFails = 0; sh.freshAt = hhmm(); if (!r.same) lastFull = now;
        applyNews(r, week, dept, ops); if (isHere(week, dept)) freshMark(true, was);
      } catch (e) {
        if (e.code === 'DENIED' && watching() && state.week && state.week.key === week.key) weekGone(week); else if (e.code !== 'SESSION') { pollFails++; freshMark(false); }
      }
    })().finally(() => { polling = null; });
    return polling;
  }
  /** 見るだけの画面: いつの中身か。書く画面: 確かめが3回続けて失敗したときだけ知らせる */
  function freshMark(good, was) {
    const sh = state.sheets[state.dept]; if (!sh) return;
    if (good) { if (!sh.editable) setSave('', '✓ 最新（' + (sh.freshAt || hhmm()) + ' に確かめた）'); else if (was >= 3 && !state.saving) restMark(); return; }
    if (pollFails < 3) return;
    if (!sh.editable) setSave('err', '⚠ つながっていません（' + (sh.freshAt || '') + ' の中身です）'); else if (!count() && !conflicts.length) setSave('err', '⚠ ほかの人の直しが届いていません（通信を確かめています）');
  }

  // ---------------------------------------------------------------- 画像（字の保存とは別の道で送る＝字を待たせない）
  //   貼った時に、週・部門・場所を決める → 縮めて、すぐ表に出す → 裏で2枚ずつ送る。送れなければ、その画像に「もう一度」を出す。
  //   同じ絵は、窓口が中身の指紋で見分けてファイル1つにまとめる。前に送った絵なら、中身を送らず、場所だけを送る。
  const imgJobs = []; let imgSeq = 0, imgRun = 0; const imgLine = {};
  const isHere = (week, dept) => Boolean(state.week && state.week.key === week.key && state.dept === dept);
  const shaOf = (o) => (o.items && o.items.length === 1 && !o.items[0].crop && o.items[0].sha) || ''; // 1枚だけの物の、絵の指紋
  const sameSpot = (a, b) => Boolean(a && b && a.from && b.from && a.from.col === b.from.col && a.from.row === b.from.row);
  const jobsAt = (week, dept) => imgJobs.filter((j) => j.week.key === week.key && j.dept === dept && !j.gone);
  function sheetAt(week, dept, old) { return state.week && state.week.key === week.key && state.sheets[dept] ? state.sheets[dept] : old; }
  /** 貼ってある物（覚える番地）。まだ送っていない物も入れる */
  function imagesAt(dept) {
    const sh = state.sheets[dept]; if (!sh || !state.week) return []; const jobs = jobsAt(state.week, dept);
    return (sh.images || []).filter((o) => !jobs.some((j) => !j.err && shaOf(o) === j.sha && sameSpot(o, j.at)))
      .concat(jobs.map((j) => Object.assign({ id: j.tmp, job: j, tag: 'twoCellAnchor', editAs: 'oneCell', items: [{ k: 'pic', x: 0, y: 0, w: 1, h: 1, sha: j.sha }], note: j.err ? '送れませんでした' : '送っています…', err: Boolean(j.err) }, j.anchor)));
  }
  function shownImages() { const { x } = sheetData(); return x ? imagesAt(state.dept).map((o) => x.anchorView(o)) : []; }
  function drawImages() { const { sh } = sheetData(); if (view && sh && state.shownDept === state.dept) view.setImages(shownImages(), state.imgSha, sh.editable); }
  /** 長い辺 1600px までの JPEG にする（スマホの写真の向きは直し、場所などの情報は落ちる）。指紋も作る */
  async function shrink(file) {
    const bmp = await createImageBitmap(file); const k = Math.min(1, 1600 / Math.max(bmp.width, bmp.height)); const w = Math.max(1, Math.round(bmp.width * k)), h = Math.max(1, Math.round(bmp.height * k));
    const cv = document.createElement('canvas'); cv.width = w; cv.height = h; const g = cv.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, w, h); g.drawImage(bmp, 0, 0, w, h);
    const from = { w: bmp.width, h: bmp.height, bytes: file.size }; bmp.close();
    let blob = null; for (const q of [0.85, 0.7, 0.5]) { blob = await new Promise((res) => cv.toBlob(res, 'image/jpeg', q)); if (blob.size < 2300000) break; }
    const url = await new Promise((res) => { const fr = new FileReader(); fr.onload = () => res(String(fr.result)); fr.readAsDataURL(blob); });
    const sum = new Uint8Array(await crypto.subtle.digest('SHA-256', await blob.arrayBuffer()));
    return { url, w, h, from, bytes: blob.size, sha: Array.from(sum, (b) => b.toString(16).padStart(2, '0')).join('').slice(0, 24) };
  }
  async function addImages(files, point, byButton) {
    const { sh, x: lay } = sheetData(); if (!lay || !sh.editable) { toast('この週・この部門には画像を貼れません'); return; }
    const week = state.week, dept = state.dept, spot = view.imageSpot(point, byButton), geo = view.geometry(), seen = {}; let x = spot.left, y = spot.top, tall = 0, first = true;
    if (!count()) setSave('busy', '画像を縮めています…');
    for (const f of files) {
      const t0 = performance.now(); let s = null;
      try { s = await shrink(f); } catch (e) { toast((f.name || 'この画像') + ' は、読めない形です。JPEG か PNG にして貼ってください'); continue; }
      if (seen[s.sha]) { toast('同じ画像が選ばれていたので、1枚にしました'); continue; } seen[s.sha] = true;
      const k = Math.min(1, 400 / s.w, 300 / s.h), w = s.w * k, h = s.h * k; if (!first && x + w > spot.right) { x = spot.left; y += tall + 8; tall = 0; }
      const at = lay.anchorBase(view.anchorOf(x, y, w, h, geo)); // 覚える番地で持つ
      if ((sheetAt(week, dept, sh).images || []).map((o) => ({ sha: shaOf(o), from: o.from })).concat(jobsAt(week, dept).map((j) => ({ sha: j.sha, from: j.anchor.from }))).some((o) => o.sha === s.sha && sameSpot(o, at))) { toast('この画像は、もうここに貼ってあります'); continue; }
      const j = { tmp: 'tmp-' + (++imgSeq), id: rid(), by: state.principal.email, week, dept, sh, sha: s.sha, url: s.url, anchor: at, at, t0, info: { from: s.from, to: { w: s.w, h: s.h, bytes: s.bytes } } };
      state.imgSha[s.sha] = s.url; imgJobs.push(j); imageOps++;
      if (isHere(week, dept)) { drawImages(); if (first) view.reveal({ left: x, top: y, width: w, height: h }); }
      perf('image:shown', performance.now() - t0); first = false; x += w + 8; tall = Math.max(tall, h); pumpImages();
    }
    if (!state.saving) restMark();
  }
  function pumpImages() {
    while (imgRun < 2) {
      const j = imgJobs.find((x) => !x.run && !x.err); if (!j) break; j.run = true; imgRun++;
      sendImage(j).catch((e) => { j.err = e.message || '送れませんでした'; if (j.gone) dropJob(j); if (e.code !== 'SESSION') toast('画像を送れませんでした: ' + j.err); })
        .finally(() => { j.run = false; imgRun--; if (isHere(j.week, j.dept)) drawImages(); if (!state.saving) restMark(); pumpImages(); });
    }
  }
  function dropJob(j) { const i = imgJobs.indexOf(j); if (i >= 0) imgJobs.splice(i, 1); }
  async function sendImage(j) {
    const at = j.anchor; j.at = at; const body = { fy: j.week.fy, w: j.week.w, dept: j.dept, sha: j.sha, anchor: at }, whole = () => apiHard('uploadImage', Object.assign({ data: j.url.split(',')[1] }, body), j.id);
    let out = null; if (onServer[j.sha]) { try { out = await apiHard('uploadImage', body, j.id); } catch (e) { if (e.code !== 'NOIMAGE') throw e; } } // 前に送った絵は、場所だけを送る
    const thin = Boolean(out); if (!out) out = await whole();
    const real = out.image; imageOps++; onServer[j.sha] = true; j.real = real; dropJob(j);
    const sh = sheetAt(j.week, j.dept, j.sh); sh.images = (sh.images || []).filter((x) => x.id !== real.id).concat([real]);
    state.lastSaveAt = hhmm(); perf('image:upload', performance.now() - j.t0, Object.assign({ thin }, j.info));
    if (j.gone) imageOp(j.week, j.dept, real.id, 'deleteImage', {}, (list) => list.filter((x) => x.id !== real.id)); // 送っている間に外した・動かした分を、続けて送る
    else if (j.anchor !== at) placeImage(j.week, j.dept, real.id, j.anchor);
  }
  function retryImage(img) { const j = img.job; if (!j || !j.err) return; j.err = ''; drawImages(); pumpImages(); restMark(); }
  async function settleImages() { for (let i = 0; i < 150 && (imgRun || imgBusy); i++) await new Promise((res) => setTimeout(res, 200)); }
  /** 画像の置き場を変える・外す: 先に画面を変えて、裏で送る。断られたら元に戻す。同じ画像の分は、順に1つずつ */
  function imageOp(week, dept, id, action, extra, change) {
    const sh = sheetAt(week, dept, null); const before = sh && (sh.images || []).slice(), rq = rid(); imageOps++; imgBusy++;
    if (sh) { sh.images = change(sh.images || []); if (isHere(week, dept)) drawImages(); }
    if (!state.saving) restMark();
    const run = () => apiHard(action, Object.assign({ fy: week.fy, w: week.w, dept, id }, extra), rq); const p = (imgLine[id] || Promise.resolve()).then(run, run); imgLine[id] = p;
    return p.then(() => { state.lastSaveAt = hhmm(); }, (e) => { const s2 = sheetAt(week, dept, null), old = before && before.find((x) => x.id === id); if (s2 && old) { s2.images = s2.images.filter((x) => x.id !== id).concat([old]); if (isHere(week, dept)) drawImages(); } toast(e.message + '（画像を元に戻しました）'); })
      .finally(() => { imageOps++; imgBusy--; if (imgLine[id] === p) delete imgLine[id]; if (!state.saving) restMark(); });
  }
  function placeImage(week, dept, id, a) { return imageOp(week, dept, id, 'updateImage', { anchor: a }, (list) => list.map((x) => (x.id === id ? Object.assign({}, x, { from: a.from, to: a.to, ext: a.ext, tag: 'twoCellAnchor' }) : x))); }
  function moveImage(img, seen) { const a = sheetData().x.anchorBase(seen), j = img.job; if (j && !j.real) { j.anchor = a; drawImages(); return; } placeImage(state.week, state.dept, j ? j.real.id : img.id, a); }
  function deleteImage(img) {
    const j = img.job; if (j && !j.real) { if (j.run) j.gone = true; else dropJob(j); drawImages(); restMark(); return; } // まだ送り終えていない画像
    if (!window.confirm('この画像を外しますか？（記録に残り、ファイルは消しません）')) return; const id = j ? j.real.id : img.id; imageOp(state.week, state.dept, id, 'deleteImage', {}, (list) => list.filter((x) => x.id !== id));
  }

  // ---------------------------------------------------------------- Excel（画面の中で作る）
  function download(bytes, name, type) { const blob = new Blob([bytes], { type: type || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }); const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.append(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000); }
  /** アプリの週の Excel: 1部門か、1週の冊（全部門）。絵と図形を集めて（5部門ずつ）、画面の中で組み立てる */
  async function excel(kind) {
    if (view) view.commitEdit(); await settle();
    const t0 = performance.now(), week = state.week, depts = kind === 'book' ? C.DEPTS.filter((d) => state.sheets[d]) : [state.dept];
    const say = (n) => 'Excel を作っています…' + (depts.length > 1 ? '（画像 ' + n + '／' + depts.length + ' 部門）' : ''); busy(true, say(0));
    try {
      const line = depts.slice(); let n = 0;
      await Promise.all([0, 1, 2, 3, 4].map(async () => { while (line.length) { const d = line.shift(); await openTemplate(d); await fetchImages(d, true); busySay(say(++n)); } }));
      const sheets = [], lost = {};
      for (const d of depts) {
        const { tm, x, t, cells } = sheetData(d), objects = [];
        for (const o of imagesAt(d)) { itemsOf([o]).forEach((h) => { if (!state.imgSha[h]) lost[h] = true; }); objects.push(Object.assign({}, x.anchorView(o), { xml: state.shapes[o.id] ? await unzip(state.shapes[o.id]) : '' })); }
        sheets.push(window.Md52Excel.sheetFor({ template: t, cells, objects, bytes: state.imgSha, name: C.sheetName(d, week.w, tm.sheetName) }));
      }
      const bytes = window.Md52Excel.bookBytes(sheets);
      const name = kind === 'book' ? window.Md52Excel.fileNameBook(week.fy, week.w) : window.Md52Excel.fileNameDept(week.fy, week.w, state.dept);
      download(bytes, name); if (Object.keys(lost).length) toast('置き場に無い画像 ' + Object.keys(lost).length + ' 枚は、入っていません');
      perf('excel:' + kind, performance.now() - t0, { bytes: bytes.length });
      window.__md52lastExcel = { name, bytes };
    } catch (e) { toast('Excel を作れませんでした: ' + e.message); } finally { busy(false); }
  }
  /** 印刷: 型の印刷の範囲を、型の用紙のまま1枚に（sheet-view.js の printOn）。画像が全部出てから、印刷の窓を開く */
  async function printSheet() {
    if (!view || state.view !== 'sheet') return; view.commitEdit();
    busy(true, '画像をそろえています…'); try { await fetchImages(state.dept); drawImages(); await view.imagesReady(); } catch (e) { toast('画像を読み込めないまま刷ります: ' + e.message); } finally { busy(false); }
    window.print();
  }
  async function original(id) {
    const t0 = performance.now(); busy(true, '元の冊を取り寄せています…');
    try { const r = await api('getOriginal', { id }); const bin = atob(r.data); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); download(u, r.name); perf('excel:original', performance.now() - t0, { bytes: u.length }); }
    catch (e) { toast(e.message); } finally { busy(false); }
  }

  // ---------------------------------------------------------------- 一覧の表
  function table(wrap, heads, rows, onRow) {
    const t = document.createElement('table'); t.className = 'list';
    const th = document.createElement('thead'); const hr = document.createElement('tr'); heads.forEach((h) => { const c = document.createElement('th'); c.textContent = h; hr.append(c); }); th.append(hr); t.append(th);
    const tb = document.createElement('tbody');
    rows.forEach((r) => { const tr = document.createElement('tr'); r.cells.forEach((v, i) => { const td = document.createElement('td'); if (v instanceof Node) td.append(v); else td.textContent = v === undefined || v === null ? '' : String(v); if (r.wrap && r.wrap.indexOf(i) >= 0) td.className = 'wrapc'; tr.append(td); }); if (r.cls) tr.className = r.cls; if (onRow) { tr.classList.add('click'); tr.addEventListener('click', () => onRow(r)); } tb.append(tr); });
    t.append(tb); wrap.replaceChildren(t); return t;
  }
  function renderWeeks() {
    const cur = state.week ? state.week.key : '';
    const rows = state.weeks.slice().reverse().map((x) => ({ x, cls: x.key === cur ? 'cur' : '', cells: [x.fy + '年度 ' + x.w + '週', C.mdw(x.start) + '〜' + C.mdw(x.end), x.source === 'アプリ' ? 'アプリで作った' : '取り込み（読むだけ）', x.published ? '公開' : '非公開', (x.books || []).length ? (x.books.length + ' 冊') : '—'] }));
    table($('#weeks-wrap'), ['週', '日付', '出どころ', '店に', '元の冊'], rows, (r) => { openWeek(r.x.fy, r.x.w).then(() => showView('sheet')); });
    $('#weeks-note').textContent = state.weeks.length + ' 週・行を押すと開きます';
    const last = state.weeks[state.weeks.length - 1];
    $('#create-week').hidden = !state.canCreate || !last;
    if (last) $('#create-week').textContent = '＋ ' + last.fy + '年度 ' + (last.w + 1) + '週を作る（前の週から写す）';
  }
  async function createWeek() {
    const last = state.weeks[state.weeks.length - 1];
    busy(true, '週を作っています…');
    try { const r = await api('createWeek', { fy: last.fy, w: last.w + 1 }, true); state.weeks.push(r.week); forgetCands(); await openWeek(r.week.fy, r.week.w); showView('sheet'); toast(r.week.fy + '年度 ' + r.week.w + '週を作りました（店には非公開）'); }
    catch (e) { toast(e.message); } finally { busy(false); }
  }
  async function renderLog() {
    if (!state.week) return;
    try {
      const r = await api('getHistory', { fy: state.week.fy, w: state.week.w });
      for (const d of C.DEPTS) if (r.rows.some((x) => x.dept === d)) await openTemplate(d); // 番地を、いま見えている番地に直して出すため
      const isPic = (x) => /^img-/.test(x.ref), at = (x) => (C.parseRef(x.ref) ? label(x.dept, x.ref) : (isPic(x) ? '画像' : x.ref)), val = (x, v) => (isPic(x) && /^\{/.test(String(v || '')) ? '置いた所・大きさ' : shownValue(x.dept, x.ref, v)); // 画像の番号と位置の数字は、シートの記録にだけ残す
      table($('#log-wrap'), ['番号', '時刻', 'だれ', '操作', '部門', '欄', '前の値', '後の値'], r.rows.map((x) => ({ cells: [x.no, new Date(x.at).toLocaleString('ja-JP'), x.by.split('@')[0], x.op, x.dept, at(x), val(x, x.before), val(x, x.after)], wrap: [6, 7] })));
    } catch (e) { toast(e.message); }
  }
  async function renderChecks() {
    try {
      const r = await api('getChecks', {});
      const n = {}; r.rows.forEach((x) => { n[x.kind] = (n[x.kind] || 0) + 1; });
      $('#checks-note').textContent = '取り込まずに、ここへ出した物（どれを正にするかは、バイヤーか PO が決める）: ' + Object.keys(n).map((k) => k + ' ' + n[k]).join('・');
      table($('#checks-wrap'), ['種類', '年度', '週', '部門', '冊', '理由'], r.rows.map((x) => ({ cells: [x.kind, x.fy, x.w, x.dept, x.book, x.reason], wrap: [4, 5] })));
    } catch (e) { toast(e.message); }
  }
  let publishers = [];
  async function renderPublishers() {
    try { const r = await api('getPublishers', {}); publishers = r.rows; drawPublishers(); } catch (e) { toast(e.message); }
  }
  function drawPublishers() {
    const rows = publishers.map((x, i) => {
      const mk = (k, ph) => { const inp = document.createElement('input'); inp.type = 'text'; inp.value = x[k]; inp.placeholder = ph; inp.addEventListener('input', () => { x[k] = inp.value; }); return inp; };
      const ck = document.createElement('input'); ck.type = 'checkbox'; ck.checked = x.active; ck.addEventListener('change', () => { x.active = ck.checked; });
      return { cells: [mk('email', 'name@本部のドメイン'), mk('name', '表示名'), ck] };
    });
    table($('#publishers-wrap'), ['メール', '表示名', '使う'], rows);
  }
  async function savePublishers() {
    busy(true, '「公開できる人」を保存しています…');
    try { const r = await api('setPublishers', { rows: publishers }, true); publishers = r.rows; drawPublishers(); toast('「公開できる人」を保存しました（その場で反映）'); } catch (e) { toast(e.message); } finally { busy(false); }
  }
  function showView(v, skipSheet) {
    if (v !== 'sheet') leaveSheet(); if (state.view === 'guide' && v !== 'guide' && guide) guide.left(); state.view = v; drawGuideBar();
    document.querySelectorAll('.view-tabs button').forEach((b) => { const on = b.dataset.view === v; b.classList.toggle('on', on); b.setAttribute('aria-selected', String(on)); });
    ['sheet', 'weeks', 'log', 'checks', 'settings', 'guide'].forEach((k) => { $('#view-' + k).hidden = k !== v; });
    $('#dept-tabs').hidden = v !== 'sheet'; $('#print-button').hidden = v !== 'sheet' || !state.week; $('#add-image').hidden = v !== 'sheet' || !(state.sheets[state.dept] && state.sheets[state.dept].editable);
    $('.zoom-l').hidden = v !== 'sheet';
    if (v === 'weeks') renderWeeks();
    if (v === 'log') renderLog();
    if (v === 'checks') renderChecks();
    if (v === 'settings') renderPublishers();
    if (v === 'sheet' && view && !skipSheet) { renderSheet(); }
  }

  // ---------------------------------------------------------------- 利用ガイド（入れ物は guide.js・本文は窓口）
  /** ガイドから飛べる場所（ここが唯一の表。gas/Guide.html の data-go は、この名前だけ）: view＝画面・at＝光らせる物・app＝書ける週で開く・need＝その人だけ */
  const GUIDE_GO = {
    week: { view: 'sheet', at: '#week-nav' }, dept: { view: 'sheet', at: '#dept-tabs' }, print: { view: 'sheet', at: '#print-button' }, excel: { view: 'sheet', at: '#excel-wrap' },
    weeks: { view: 'weeks', at: '#weeks-wrap' }, create: { view: 'weeks', at: '#create-week', need: 'create' }, log: { view: 'log', at: '#log-wrap', need: 'hq' }, people: { view: 'settings', at: '#publishers-wrap', need: 'po' },
    publish: { view: 'sheet', at: '#week-publish', app: true, need: 'publish' }, image: { view: 'sheet', at: '#add-image', app: true }, rows: { view: 'sheet', at: rowsPlace, app: true },
    cell: { view: 'sheet', at: namePlace, app: true, pick: true }, lack: { view: 'sheet', at: '#lack-button', app: true, pick: true, none: 'いまは、番号の無い行はありません' }
  };
  const guide = framed ? null : window.Md52Guide.create($('#view-guide'), { api, perf, as: () => (open.view ? 'store' : ''), ready: () => Boolean(state.session), show: guideShow, why: guideWhy, go: guideGo });
  let guideBegan = false, beforeGuide = 'sheet';
  const appWeek = () => state.weeks.filter((x) => x.source === 'アプリ').pop();
  function closeGuide() { if (!guide) return; guide.forget(); if (state.view === 'guide') state.view = 'sheet'; drawGuideBar(); }
  const goOf = (dest) => (Object.prototype.hasOwnProperty.call(GUIDE_GO, dest) ? GUIDE_GO[dest] : null);
  /** moving＝ガイドの釦で飛ぶ・飛んだ先から戻る途中（「計画書に戻る」の先は、ガイドを開く前の画面のまま） */
  function guideShow(on, moving) {
    if (on) { if (state.view !== 'guide') { if (!moving) beforeGuide = state.view; showView('guide'); } } else if (state.view === 'guide' && !moving) showView(beforeGuide);
    drawGuideBar();
  }
  function drawGuideBar() { const on = state.view === 'guide'; document.body.classList.toggle('in-guide', on); $('#guide-close').hidden = !on; $('#guide-top').hidden = !on; $('#guide-back').hidden = on || !guide || !guide.canBack(); }
  /** その場所へ行けない理由（行けるなら空） */
  function guideWhy(dest) {
    const g = goOf(dest), p = state.principal || {}; if (!g) return 'この場所は、いまはありません'; if (watching()) return g.app || g.need ? '見るだけの画面です' : '';
    if (g.need === 'po' && p.role !== 'PO') return 'PO だけが開けます'; if ((g.need === 'create' && !state.canCreate) || (g.need === 'publish' && !state.canPublish)) return '「公開できる人」だけができます';
    return g.app && !appWeek() ? '書ける週が、まだありません' : '';
  }
  async function guideGo(dest) {
    const g = goOf(dest), wk = appWeek(); if (!g) return null; if (g.app && state.week.source !== 'アプリ' && wk) await openWeek(wk.fy, wk.w);
    showView(g.view); if (g.pick && !C.pickable(state.dept)) await selectDept('野菜'); // 商品名の欄のある部門で
    if (state.view !== g.view) return null; const el = typeof g.at === 'function' ? g.at() : $(g.at); if (el && el.offsetWidth) return el;
    toast(g.none || 'その場所は、いまの週では出ていません'); return null;
  }
  /** はじめの、空いている商品名の欄 */
  function namePlace() {
    const d = sheetData(), b = d.x && d.x.blocks[0]; if (!b) return null; let to = '';
    for (let r = b.first; r <= b.last; r++) ['A', 'B'].forEach((c) => { const at = C.pickAt(state.dept, d.tm, d.x.baseRef(c + r)); if (at && at.field === 'name' && (!to || (cellText(d, to) && !cellText(d, c + r)))) to = c + r; });
    if (!to) return null; view.select(to); view.focus(); return view.state.td[to];
  }
  function rowsPlace() { const b = $('#grid-scroll .rowadd'), d = sheetData(); if (b) view.select('A' + d.x.blocks[0].last); return b; }

  // ---------------------------------------------------------------- 登録のお願い（スマレコの窓口に頼む。名前と所属を決めるのは管理者だけ＝スマレコ v88.23・PO 12/25）
  const ASK_KEY = 'md52-ask-register'; let asking = false;
  async function askRegister() {
    if (asking) return;
    asking = true; busy(true, '登録をお願いしています…'); const t0 = performance.now();
    try {
      if (!CFG.dev && !state.smareco && !(state.googleToken && Date.now() - state.googleAt < 50 * 60 * 1000)) { try { sessionStorage.setItem(ASK_KEY, '1'); } catch (e) { /* 戻ってから、もう一度押す */ } await googleLogin(); return; } // 前の札で開いた人（Google の札は約1時間）は、もう一度ログインしてから頼む
      if (!state.smareco) state.smareco = (await smareco('startSession', { accessToken: state.googleToken })).sessionToken;
      const r = await smareco('requestRegistration', { sessionToken: state.smareco });
      if (r.registered) { const me = await api('refreshMe', Object.assign({ withWorkspace: true, fy: state.week && state.week.fy, w: state.week && state.week.w, knownTemplates: knownTemplates() }, PLAIN)); await applyWorkspace(me.workspace); toast('もう名簿に載っています。画面を新しくしました。'); }
      else { state.principal.notRegistered = false; state.principal.waiting = true; renderBanner(); api('refreshMe', {}).catch(() => { /* 5分たてば替わる */ }); /* 窓口の名簿の覚えを捨てる（すぐ開き直しても「お願いしてあります」と出る） */ toast('登録をお願いしました。管理者が所属を決めたあと、開き直すと使えます。'); }
      perf('register:ask', performance.now() - t0);
    } catch (e) { toast(e.message || 'お願いできませんでした。少し待ってから、もう一度押してください。'); } finally { asking = false; busy(false); }
  }

  // ---------------------------------------------------------------- 新しい版の知らせ（公開の置き場は画面を最大10分覚える → ver.js を毎回ちがうアドレスで読んで比べる）
  //   開いた直後でまだ何も押していない → 1回だけ読み直す／使っている途中・ログインの戻りの直後・読み直してもまだ前の版 → 上に知らせだけ
  const VER_KEY = 'md52-ver-tried', ver = { why: 'later', at: 0, touched: false, seen: '' };
  window.__md52Ver = (v) => {
    v = String(v || ''); if (!/^[0-9]+(\.[0-9]+){1,3}$/.test(v)) return;
    if (v === BUILD) { $('#ver-note').hidden = true; try { sessionStorage.removeItem(VER_KEY); } catch (e) { /* 覚えが無いだけ */ } return; }
    if (ver.why === 'open' && !ver.touched && Date.now() - ver.at < 20000 && !count() && !imgJobs.length) {
      let again = true; try { again = sessionStorage.getItem(VER_KEY) === v; if (!again) sessionStorage.setItem(VER_KEY, v); } catch (e) { again = true; } // 覚えられない端末は、くり返さないように知らせだけ
      if (!again) { location.reload(); return; }
    }
    ver.seen = v; $('#ver-note-text').textContent = '新しい版があります（いま ' + BUILD + ' → 新 ' + v + '）。'; $('#ver-note').hidden = false;
  };
  function verCheck(why) {
    ver.why = why; ver.at = Date.now();
    const s = document.createElement('script'); s.src = 'ver.js?t=' + Date.now(); s.async = true; s.onload = s.onerror = () => s.remove(); document.head.append(s);
  }
  function watchVersion(back) {
    $('#build').textContent = ' 版 ' + BUILD;
    ['pointerdown', 'keydown'].forEach((ev) => window.addEventListener(ev, () => { ver.touched = true; }, { capture: true, passive: true }));
    $('#ver-note-reload').addEventListener('click', async () => { await settle(); await settleImages(); try { sessionStorage.setItem(VER_KEY, ver.seen); } catch (e) { /* 覚えが無いだけ */ } location.reload(); }); // 打った分を保存してから。読み直しは1回だけ
    document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') verCheck('later'); });
    window.addEventListener('pageshow', (e) => { if (e.persisted) verCheck('later'); });
    setInterval(() => { if (document.visibilityState === 'visible') verCheck('later'); }, 20 * 60 * 1000);
    verCheck(back ? 'login' : 'open'); // 窓口の返事と並べて読む＝待ちを足さない
  }

  // ---------------------------------------------------------------- 押す所
  function wire() {
    document.body.classList.toggle('view-only', open.view); document.body.classList.toggle('framed', framed);
    $('#login-button').addEventListener('click', googleLogin);
    $('#week-prev').addEventListener('click', () => { const i = weekIndex(); if (i > 0) openWeek(state.weeks[i - 1].fy, state.weeks[i - 1].w); });
    $('#week-next').addEventListener('click', () => { const i = weekIndex(); if (i >= 0 && i < state.weeks.length - 1) openWeek(state.weeks[i + 1].fy, state.weeks[i + 1].w); });
    $('#week-publish').addEventListener('click', async () => {
      const on = !state.week.published; const t0 = performance.now();
      if (on && !window.confirm(state.week.fy + '年度 ' + state.week.w + '週を、店に公開しますか？（公開すると、店・店長が見られます）')) return;
      await settle(); busy(true, on ? '店に公開しています…' : '店から外しています…');
      try { const r = await api('setPublished', { fy: state.week.fy, w: state.week.w, on }, true); state.week = r.week; const i = weekIndex(); if (i >= 0) state.weeks[i] = r.week; renderWeekBar(); perf('publish', performance.now() - t0); toast(on ? '店に公開しました' : '店から見えなくしました'); }
      catch (e) { toast(e.message); } finally { busy(false); }
    });
    document.querySelectorAll('.view-tabs button').forEach((b) => b.addEventListener('click', () => showView(b.dataset.view)));
    $('#zoom').addEventListener('change', () => { if (view) { view.setZoom(Number($('#zoom').value)); } });
    $('#add-image').addEventListener('click', () => $('#image-file').click());
    $('#image-file').addEventListener('change', (e) => { const files = Array.from(e.target.files || []); e.target.value = ''; if (files.length) addImages(files, null, true); });
    // 画像を落とす: 表の上ならそこへ。外れて落としても、ブラウザがその画像を開いて画面が消えないように止める
    const grid = $('#grid-scroll'), overGrid = (e) => grid.contains(e.target), light = (on) => grid.classList.toggle('dropping', on);
    window.addEventListener('dragover', (e) => { e.preventDefault(); const { sh } = sheetData(); light(Boolean(overGrid(e) && sh && sh.editable)); });
    window.addEventListener('dragleave', (e) => { if (!e.relatedTarget) light(false); });
    window.addEventListener('drop', (e) => {
      e.preventDefault(); light(false); const files = Array.from((e.dataTransfer && e.dataTransfer.files) || []).filter((f) => /^image\//.test(f.type));
      if (!files.length || !view || state.view !== 'sheet') return; addImages(files, overGrid(e) ? view.pointAt(e.clientX, e.clientY) : null, !overGrid(e));
    });
    document.addEventListener('paste', (e) => { // 表の外を押したあとの Ctrl+V でも、画像なら貼る
      if (e.defaultPrevented || !view || state.view !== 'sheet' || (e.target.closest && e.target.closest('input, textarea, select'))) return;
      const files = Array.from((e.clipboardData && e.clipboardData.files) || []).filter((f) => /^image\//.test(f.type)); if (files.length) { e.preventDefault(); addImages(files); }
    });
    $('#print-button').addEventListener('click', printSheet);
    if (guide) { const b = $('#guide-button'); b.addEventListener('pointerenter', () => { if (state.session) guide.load().catch(() => { /* 押したときに、理由を出す */ }); }); b.addEventListener('click', () => guide.enter()); $('#guide-close').addEventListener('click', () => guide.close()); $('#guide-top').addEventListener('click', () => guide.top()); $('#guide-back').addEventListener('click', () => guide.back()); }
    window.addEventListener('beforeprint', () => { if (view && state.view === 'sheet') view.printOn(); }); // Ctrl+P でも同じ形で刷れる
    window.addEventListener('afterprint', () => { if (view) view.printOff(); });
    const menu = (btn, pop) => { $(btn).addEventListener('click', (e) => { e.stopPropagation(); const open = $(pop).hidden; document.querySelectorAll('.pop').forEach((p) => { p.hidden = true; }); $(pop).hidden = !open; $(btn).setAttribute('aria-expanded', String(open)); }); };
    menu('#excel-button', '#excel-menu'); menu('#account-button', '#account-menu'); menu('#lack-button', '#lack-menu');
    $('#lack-button').addEventListener('click', () => { if (!$('#lack-menu').hidden) drawLackList(); }); $('#lack-menu').addEventListener('click', (e) => e.stopPropagation()); // 続けて入れられるように、押しても閉じない
    document.addEventListener('click', () => { document.querySelectorAll('.pop').forEach((p) => { p.hidden = true; }); });
    $('#excel-button').addEventListener('click', () => { if (state.week && state.week.source === 'アプリ' && state.sheets[state.dept]) fetchImages(state.dept, true).catch(() => { /* 作るときに頼み直す */ }); }); // 選んでいる間に、図形の形を取っておく
    $('#excel-menu').addEventListener('click', (e) => { const b = e.target.closest('button'); if (!b) return; if (b.dataset.excel) excel(b.dataset.excel); if (b.dataset.original) original(b.dataset.original); });
    $('#logout').addEventListener('click', async () => { await settle(); await settleImages(); try { await api('endSession', {}); } catch (e) { /* 札を捨てるだけ */ } logoutLocal(); state.smareco = null; showLogin('ログアウトしました。'); });
    $('#create-week').addEventListener('click', createWeek);
    $('#publishers-add').addEventListener('click', () => { publishers.push({ email: '', name: '', active: true }); drawPublishers(); });
    $('#publishers-save').addEventListener('click', savePublishers);
    window.addEventListener('beforeunload', (e) => { if (count() || imgJobs.length || imgBusy) { flushNow(); e.preventDefault(); e.returnValue = ''; } });
    document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') { flushNow(); clearTimeout(pollT); } else nextPoll(Date.now() - lastPoll > 5000 ? 100 : undefined); }); // 見ていない間は確かめない・戻ったらすぐ
    ['pointerdown', 'keydown', 'wheel', 'touchstart'].forEach((ev) => document.addEventListener(ev, touched, { passive: true, capture: true }));
    window.addEventListener('storage', (e) => { if (e.key === SESSION_KEY && e.newValue && !state.session) resume(); }); // 別のタブでログインした → この画面も続ける
  }
  /** この端末の札で続きから開く。札が無ければ false */
  async function resume() {
    let saved = null; try { saved = JSON.parse(ls.get(SESSION_KEY) || 'null'); } catch (e) { saved = null; }
    if (!saved || !saved.s || saved.exp <= Date.now()) return false;
    state.session = saved.s; if (guide && open.guide) guide.load().catch(() => { /* 開いたときに、理由を出す */ });
    busy(true, '開いています…'); const t0 = performance.now();
    const guess = open.week || C.parseWeekKey(ls.get(LATEST_KEY) || ''); if (guess) prefetchImages(guess.fy, guess.w); // 指した週か、前に開いたときのいちばん新しい週＝たいてい今回も開く週
    setTimeout(window.Md52Sheet.warm, 60);
    try { const ws = await api('getWorkspace', Object.assign({ knownTemplates: knownTemplates() }, wanted())); await applyWorkspace(ws); perf('open:saved', performance.now() - t0); }
    catch (e) { if (e.code !== 'SESSION') showLogin(e.message); } finally { busy(false); }
    return true;
  }
  async function start() {
    if (window.__md52stop) return; // 知らないサイトの枠の中（画面も隠してある）
    const back = window.__oauthRedirectHash;
    if (back && !location.search) { let q = ''; try { q = sessionStorage.getItem(OPEN_KEY) || ''; sessionStorage.removeItem(OPEN_KEY); } catch (e) { q = ''; } if (/^\?/.test(q)) { open = readOpen(q); history.replaceState(null, '', location.pathname + q); } } // ログインの前に指していた週・部門へ戻す
    state.want = open.dept || ''; wire(); watchVersion(back); loadTemplateCache();
    const L = window.Md52Login;
    if (back && L) { const r = L.consumeRedirect(back, localStorage, Date.now()); if (r && r.accessToken) return loginWith(r.accessToken); if (r && r.error) return showLogin('ログインできませんでした。もう一度お試しください。'); }
    if (!(await resume())) showLogin('');
  }
  window.__md52 = { state, sheetData, selectDept, addRow, dropRow, commitMany, count, flushNow, poll: async (full) => { if (polling) await polling; return poll(full); }, nextPoll, openWeek, excel, printSheet, imgJobs, pace, guide, guideGo: GUIDE_GO, view: () => view, perf: () => window.__md52perf };
  start();
})();
