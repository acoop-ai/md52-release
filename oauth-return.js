// Google のログイン画面から戻ったところなら、アドレスの # 以降（Google の札）を、ほかのスクリプトより先に取り出して、アドレスから消す。
// （スマレコ v83 の形。CSP で書き込みのスクリプトを許さないので、<head> の最初に読む別のファイルにしてある）
(function () {
  'use strict';
  // ほかのサイトの枠（iframe）の中では開かない（GitHub Pages では frame-ancestors を出せないため、ここで止める）。
  // 開いてよいのは、同じ置き場（同じオリジン）の店の入口が、見るだけの部品（?mode=view）として開くときだけ。間の枠も全部確かめる
  if (window.top !== window.self) {
    var mine = /[?&]mode=view(&|$)/.test(location.search);
    try { for (var w = window; mine && w !== window.top; w = w.parent) if (w.parent.location.origin !== location.origin) mine = false; } catch (e) { mine = false; }
    if (!mine) { window.__md52stop = true; document.documentElement.style.display = 'none'; try { window.top.location = window.self.location.href; } catch (e) { /* 隠したまま */ } return; }
    window.__md52framed = true;
  }
  try {
    var h = location.hash || '';
    if (/(^#|&)(access_token|error)=/.test(h)) {
      window.__oauthRedirectHash = h;
      history.replaceState(null, '', location.pathname + location.search);
    }
  } catch (e) { /* 取り出せなければ、ふつうに開く */ }
})();
