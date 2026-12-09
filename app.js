// 部門損益転記の画面（0.1.8）: 画面は「作る」と「管理（PO だけ）」の2つ。
//   作る＝上に「1 元データを入れる」（受け口の横に ②③④⑤ と土台の札・止まる理由・閉店の確かめ）・その下に「2 確かめてダウンロード」（Excel と同じ見た目の表・単月と累計のタブ）。
//   元データを入れる前の 2 は、窓口のいちばん新しい本（例 8月）をそのまま見せて落とせる（控えない）。
//   元データ4本がそろうと、ブラウザの中で、窓口（GAS）に置いた前の月の本を土台に検討表を作る（元データのファイルは外へ出さない）。
//   ダウンロードは手元の本をすぐ渡し、同じ本を窓口に控える（次の月の土台）。同じ土台・同じ元データ・同じ答えなら、何回押しても控えは1つ。
//   いますることは黄色の印で1か所に（受け口 → 足りない札 → 閉店の確かめ → ダウンロード）。印が替わったときだけ光る。
//   管理＝月の本（版・直した本の入れ替え・前の版に戻す・いちばん新しい月を下げる）・閉店の答え・費用の枠の表・記録。どれも窓口が毎回 PO かを確かめる（画面で隠すのは見た目だけ）。
//   信頼境界: 入れたファイル・窓口の返事は、どれも確かめる前の値。画面に出す字は textContent だけで出す（HTML として使わない）。
//   利用ガイドの本文（窓口が返す HTML）は、決まったタグと属性だけを残してから出す（sanitizeGuide）。
(function () {
  'use strict';
  var C = window.APP_CONFIG || {};
  var I = window.BumonInputs, T = window.BumonTransfer, V = window.BumonView, L = window.BumonLogin, BK = window.BumonBook;
  var MB = window.Mitsubachi || null; // ミツバチの部品（_共通\ミツバチ の写し）。読めない端末では字だけで待つ
  var APP_BUILD = 'bumon-web-0.1.8'; // 画面の版（ver.js と同じ字。公開のたびに上げる）
  var SESSION_KEY = 'bumon-transfer-session-v1';
  var KINDS = ['sales', 'cost', 'personnel', 'labor'];
  var KIND_SHORT = { sales: '②売上', cost: '③部門別集計表', personnel: '④人件費', labor: '⑤労働時間' };
  var KIND_HINT = { sales: '受払表（部門別）の Excel', cost: '貼付1 の CSV', personnel: '期間集計表（多元）の Excel', labor: '時間外実績状況2 の Excel' };
  var MAX_FILE = 30 * 1024 * 1024;
  var $ = function (id) { return document.getElementById(id); };
  var state = { session: '', principal: null, ws: null, files: [], seq: 0, inputs: null, month: '', stop: [], result: null, base: null, key: '', building: false, buildErr: null, answers: {}, view: 0, save: null, navStack: [], screen: 'make', guideLoaded: false, perf: {} };
  var bases = new Map(); // 'YYYY.M#版' → Promise<{ ver, bytes }>（窓口から受け取った前の月の本）
  var rids = {};         // 本の鍵 → 操作番号（控えるのをやり直しても同じ番号＝窓口で1回）

  // ---------- 小さな部品 ----------
  function el(tag, attrs) {
    var e = document.createElement(tag);
    if (attrs) Object.keys(attrs).forEach(function (k) {
      if (k === 'text') e.textContent = attrs[k];
      else if (k === 'class') e.className = attrs[k];
      else if (k === 'on') Object.keys(attrs.on).forEach(function (ev) { e.addEventListener(ev, attrs.on[ev]); });
      else if (attrs[k] !== undefined && attrs[k] !== null && attrs[k] !== false) e.setAttribute(k, attrs[k] === true ? '' : attrs[k]);
    });
    for (var i = 2; i < arguments.length; i++) { var kid = arguments[i]; if (kid === null || kid === undefined || kid === false) continue; e.appendChild(typeof kid === 'string' ? document.createTextNode(kid) : kid); }
    return e;
  }
  function clear(node) { while (node.firstChild) node.removeChild(node.firstChild); }
  function tag(kind, text) { return el('span', { class: 'tag ' + kind, text: text }); }
  var toastTimer = 0;
  function toast(msg) { var t = $('toast'); t.textContent = msg; t.hidden = false; clearTimeout(toastTimer); toastTimer = setTimeout(function () { t.hidden = true; }, 3600); }
  function rid() { var a = new Uint8Array(8); crypto.getRandomValues(a); return 'req-' + Date.now().toString(36) + '-' + Array.prototype.map.call(a, function (b) { return (b < 16 ? '0' : '') + b.toString(16); }).join(''); }
  function fmtNum(v, dig) { if (typeof v !== 'number' || !isFinite(v)) return '—'; var p = Math.pow(10, dig || 0), x = Math.round(Math.abs(v) * p) / p; var s = (dig ? x.toFixed(dig) : String(Math.round(x))).replace(/\B(?=(\d{3})+(?!\d))/g, ','); return (v < 0 ? '−' : '') + s; }
  function fmtSize(n) { return n >= 1048576 ? (n / 1048576).toFixed(1) + 'MB' : Math.max(1, Math.round(n / 1024)) + 'KB'; }
  function b64ToBytes(b64) { var bin = atob(b64); var u = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; }
  function bytesToB64(u8) { var s = ''; for (var i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(s); }
  function b64url(buf) { return bytesToB64(new Uint8Array(buf)).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''); }
  async function sha256(u8) { return b64url(await crypto.subtle.digest('SHA-256', u8)); }
  function isPO() { return state.principal && state.principal.role === 'PO'; }
  // 月（窓口と同じ「2026.9」の形）
  function mVal(s) { var m = /^(\d{4})\.(\d{1,2})$/.exec(String(s || '')); return m ? Number(m[1]) * 12 + Number(m[2]) - 1 : 0; }
  function mOf(v) { return Math.floor(v / 12) + '.' + (v % 12 + 1); }
  function mLabel(s) { var m = /^(\d{4})\.(\d{1,2})$/.exec(String(s || '')); return m ? Number(m[2]) + '月' : ''; }
  function mLong(s) { var m = /^(\d{4})\.(\d{1,2})$/.exec(String(s || '')); return m ? m[1] + '年' + Number(m[2]) + '月' : ''; }
  function prevMonth(s) { return mOf(mVal(s) - 1); }
  function nextMonth(s) { return mOf(mVal(s) + 1); }
  function fileNameOf(month) { return '部門損益検討表_' + month + '.xlsx'; }
  function shortAt(s) { var m = /^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})[ T]?(\d{1,2}:\d{2})?/.exec(String(s || '')); return m ? Number(m[2]) + '/' + Number(m[3]) + (m[4] ? ' ' + m[4] : '') : String(s || ''); }
  function download(bytes, name) {
    var url = URL.createObjectURL(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    var a = el('a', { href: url, download: name }); document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
  }

  // ---------- 待つ間のハチ（_共通\ミツバチ）: 0.3 秒を超えた待ちだけカード・8 秒で「時間がかかっています」・30 秒で「もう一度」 ----------
  //   画面ぜんたいの待ち（開く・ログイン）は幕に。元データを読む間は 1 の頭の札・本を作る間は 2 の表の場所・控える間はダウンロードの横・利用ガイドは本文の真ん中。
  var busyH = null;
  function busy(on, text) {
    var v = $('busy'); if (busyH) { busyH.end(); busyH = null; }
    clear(v); v.classList.remove('on');
    if (!on) { v.hidden = true; return; }
    v.hidden = false;
    if (MB) { busyH = MB.wait(v, { text: text || '読み込み中…', onShown: function () { v.classList.add('on'); } }); return; }
    busyH = { end: function () {} }; v.classList.add('on'); v.appendChild(el('p', { class: 'veil-t', text: text || '読み込み中…' }));
  }
  function busyRetry(title, text, again) {
    busy(false); var v = $('busy'); v.hidden = false; v.classList.add('on');
    var go = function () { busy(false); again(); };
    if (MB) MB.error(v, { title: title, text: text, retryLabel: 'もう一度', onRetry: go });
    else v.appendChild(el('div', { class: 'veil-t' }, el('strong', { text: title }), el('p', { text: text }), el('button', { type: 'button', class: 'btn main', text: 'もう一度', on: { click: go } })));
  }
  function retryable(e) { return !!e && (e.code === 'TIMEOUT' || e.code === 'NET'); }
  function waitIn(host, text, inline) { if (MB) return MB.wait(host, { text: text, place: inline ? 'inline' : 'center' }); var p = el('p', { class: inline ? 'dim' : 'empty', text: text }); host.appendChild(p); return { end: function () { p.remove(); } }; }

  // ---------- 窓口 ----------
  async function callGAS(action, data, requestId) {
    if (!C.gasUrl) throw new Error('窓口のアドレスが設定されていません（公開の準備の前）。');
    var ctl = typeof AbortController !== 'undefined' ? new AbortController() : null;
    var stop = setTimeout(function () { if (ctl) ctl.abort(); }, 30000);
    try {
      var res = await fetch(C.gasUrl, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action: action, data: data || {}, session: state.session, requestId: requestId || '' }), signal: ctl ? ctl.signal : undefined, credentials: 'omit', cache: 'no-store' });
      var j = await res.json();
      if (!j.ok) { var e = new Error(j.message || '処理を完了できませんでした。'); e.code = j.code; throw e; }
      return j.data;
    } catch (err) {
      if (err && err.name === 'AbortError') { var e2 = new Error('窓口の返事が30秒ありませんでした。少し待ってから、もう一度お試しください。'); e2.code = 'TIMEOUT'; throw e2; }
      if (err && err.code === 'SESSION') { forgetSession(); showLogin('ログインの期限が切れました。もう一度ログインしてください。（入れた元データは、この画面に残っています）'); }
      if (err && err.name === 'TypeError') { var e3 = new Error('窓口につながりませんでした。通信を確かめて、もう一度お試しください。'); e3.code = 'NET'; throw e3; }
      throw err;
    } finally { clearTimeout(stop); }
  }

  // ---------- ログイン ----------
  function saveSession(s) { try { localStorage.setItem(SESSION_KEY, JSON.stringify(s)); } catch (_) { /* 覚えられない端末では、開いている間だけ */ } }
  function loadSession() { try { var s = JSON.parse(localStorage.getItem(SESSION_KEY) || 'null'); return s && s.token && s.exp > Date.now() + 60000 ? s : null; } catch (_) { return null; } }
  function forgetSession() { state.session = ''; try { localStorage.removeItem(SESSION_KEY); } catch (_) { /* 無くてよい */ } }
  function showLogin(msg) {
    $('loginBox').hidden = false;
    $('loginErr').textContent = msg || '';
    var box = $('accounts'); clear(box);
    if (C.dev && Array.isArray(C.devAccounts)) {
      box.appendChild(el('p', { text: '確かめ用（作り物のアカウント）:' }));
      C.devAccounts.forEach(function (a) { box.appendChild(el('button', { type: 'button', class: 'btn', 'data-acct': a.key, text: a.label, on: { click: function () { startSession(a.token); } } })); });
    } else box.appendChild(el('button', { type: 'button', class: 'btn main', id: 'googleLogin', text: 'Google でログイン', on: { click: googleLogin } }));
  }
  async function startSession(accessToken) {
    $('loginErr').textContent = '';
    busy(true, 'ログインしています…');
    try {
      var d = await callGAS('startSession', { accessToken: accessToken, withWorkspace: true });
      state.session = d.session;
      saveSession({ token: d.session, exp: d.expiresAt, principal: d.principal });
      afterLogin(d.principal, d.workspace);
    } catch (e) { $('loginErr').textContent = e.message; }
    finally { busy(false); }
  }
  var clientId = '';
  async function googleLogin() {
    try {
      if (!clientId) { var b = await callGAS('bootstrap', {}); clientId = b.clientId; }
      if (!clientId) throw new Error('ログインの設定（Client ID）が窓口にありません。');
      var mode = L.chooseMode({ ua: navigator.userAgent, standalone: matchMedia('(display-mode: standalone)').matches || navigator.standalone === true, redirectUri: C.oauthRedirectUri, origin: location.origin, hasUnsaved: state.files.length > 0 });
      if (mode.mode === 'redirect') { var st = L.randomState(crypto); L.rememberState(localStorage, st, Date.now()); location.assign(L.buildRedirectUrl(clientId, C.oauthRedirectUri, st)); return; }
      await loadGis();
      var tc = google.accounts.oauth2.initTokenClient({ client_id: clientId, scope: 'openid email profile', prompt: 'select_account', callback: function (r) { if (r && r.access_token) startSession(r.access_token); else $('loginErr').textContent = 'ログインできませんでした。'; }, error_callback: function (er) { $('loginErr').textContent = er && er.type === 'popup_failed_to_open' ? 'ログインの窓が開けませんでした。ブラウザの「ポップアップを止める」を外してから、もう一度押してください。' : 'ログインを止めました。'; } });
      tc.requestAccessToken();
    } catch (e) { $('loginErr').textContent = e.message; }
  }
  function loadGis() { return new Promise(function (ok, ng) { if (window.google && google.accounts && google.accounts.oauth2) return ok(); var s = document.createElement('script'); s.src = 'https://accounts.google.com/gsi/client'; s.async = true; s.onload = function () { ok(); }; s.onerror = function () { ng(new Error('Google のログインの部品を読めませんでした。通信を確かめてください。')); }; document.head.appendChild(s); }); }
  function afterLogin(principal, ws) {
    // 窓口の返事がこの画面の版と合わないとき（例 0.1.0 の窓口が店名のそろえ方の表を返さない）は、半分開いた画面にしない。
    // ログインの箱に止まる理由を出す（札は捨てない＝窓口が直れば、読み直すだけで入れる）
    if (ws) {
      try { setWorkspace(ws); }
      catch (e) { state.ws = null; return showLogin('窓口の返事が、この画面の版と合いません（' + String(e.message).replace(/。$/, '') + '）。管理者に知らせてください。'); }
    }
    state.principal = principal;
    $('loginBox').hidden = true;
    $('who').textContent = principal.email + '（' + principal.roleLabel + '）';
    $('who2').textContent = $('who').textContent;
    $('logout').hidden = false;
    document.querySelectorAll('.po-only').forEach(function (n) { n.hidden = !isPO(); });
    ADMIN_SECS.forEach(function (id) { $(id).hidden = !isPO(); });
    if (!isPO() && state.screen === 'admin') showScreen('make');
    renderAll();
    if (state.ws && state.ws.latest) baseOf(state.ws.latest).catch(function () { /* 先に受け取っておくだけ。失敗は作るときに出す */ });
    prefetchGuide();
    if (C.dev) devSetup();
  }
  async function resume() {
    if (C.dev === false && location.hash && /access_token|error/.test(location.hash)) {
      var got = L.consumeRedirect(location.hash, localStorage, Date.now());
      history.replaceState(null, '', location.pathname + location.search);
      if (got && got.accessToken) return startSession(got.accessToken);
      if (got && got.error) return showLogin('ログインできませんでした（' + got.error + '）。もう一度お試しください。');
    }
    var s = loadSession();
    if (!s) return showLogin();
    state.session = s.token;
    busy(true, '読み込み中…');
    var again = null;
    try { var ws = await callGAS('getWorkspace', {}); afterLogin(s.principal, ws); }
    catch (e) { if (retryable(e)) again = e; else if (e.code !== 'SESSION') showLogin(e.message); }
    finally { busy(false); }
    if (again) busyRetry('開けませんでした', again.message, resume);
  }
  async function logout() { try { await callGAS('endSession', {}); } catch (_) { /* 札を捨てるだけでよい */ } forgetSession(); location.reload(); }
  $('logout').addEventListener('click', logout);
  $('logout2').addEventListener('click', logout);

  // ---------- 窓口の中身（月の本の目録・閉店の答え・費用の枠の表） ----------
  function setWorkspace(ws) {
    BumonNorm.setStoreNames(ws.names); // 店名のそろえ方の表（実在の店の名前なので、公開の画面に置かず窓口から受け取る）
    state.ws = {
      books: Array.isArray(ws.books) ? ws.books : [],
      latest: typeof ws.latest === 'string' ? ws.latest : '',
      closing: Array.isArray(ws.closing) ? ws.closing : [],
      slots: ws.slots && Array.isArray(ws.slots.list) ? ws.slots : { list: [], ver: 0, by: '', at: '' }
    };
  }
  /** 窓口の中身を読み直す（控えた・入れ替えた後）。今の表の土台が入れ替わっていたら作り直す */
  async function reloadWorkspace() {
    var ws = await callGAS('getWorkspace', {});
    setWorkspace(ws);
    if (state.base && !state.building) { var cur = currentBook(state.base.month); if (!cur || cur.ver !== state.base.ver) { toast(mLabel(state.base.month) + 'の本（土台）が入れ替わったので、作り直します。'); recompute(); return; } }
    renderAll();
  }
  function currentBook(month) { var hit = null; (state.ws ? state.ws.books : []).forEach(function (b) { if (b.month === month && b.state === '使う') hit = b; }); return hit; }
  function storedAnswers() { var o = {}; (state.ws ? state.ws.closing : []).forEach(function (x) { if (x && /^\d{1,6}$/.test(String(x.code))) o[x.code] = { closed: !!x.closed, month: x.month || '' }; }); return o; }
  function prevMonthOf(m) { var p = /^(\d{4})\.(\d{1,2})$/.exec(m || ''); if (!p) return ''; var y = Number(p[1]), n = Number(p[2]); return n === 1 ? (y - 1) + '.12' : y + '.' + (n - 1); }
  /** 前の月に閉店と答えた店 → その月（自動で閉店にする・聞かない。2026-12-09 PO「明らかな場合は自動で閉店」）。続けるに変えられる。控えると、この月の答えとして窓口に残る＝次の月も続く */
  function autoClosed() { var o = {}, s = storedAnswers(), pm = prevMonthOf(state.month); Object.keys(s).forEach(function (k) { if (s[k].closed && pm && s[k].month === pm) o[k] = pm; }); return o; }
  /** 作るときに渡す閉店の答え: { 店番: true 閉店 / false 続ける }。前の月に閉店の店は閉店 → 作る月に窓口で答えた分 → この画面で答えた分 の順に上書き。前の月が「続ける」の店は、また聞く */
  function answersNow() { var o = {}, s = storedAnswers(), auto = autoClosed(); Object.keys(auto).forEach(function (k) { o[k] = true; }); Object.keys(s).forEach(function (k) { if (s[k].month === state.month) o[k] = s[k].closed; }); Object.keys(state.answers).forEach(function (k) { o[k] = state.answers[k]; }); return o; }
  /** 前の月の本（窓口から1回だけ受け取って覚える） */
  function baseOf(month) {
    var cur = currentBook(month);
    if (!cur) return Promise.reject(new Error(mLong(month) + 'の本が窓口にありません（管理者が入れます）。'));
    var k = month + '#' + cur.ver;
    if (!bases.has(k)) {
      var t0 = performance.now();
      var p = callGAS('getBook', { month: month }).then(function (d) {
        if (typeof d.b64 !== 'string' || d.month !== month) throw new Error(mLong(month) + 'の本を受け取れませんでした。');
        state.perf.base = Math.round(performance.now() - t0);
        return { month: month, ver: Number(d.ver), bytes: b64ToBytes(d.b64) };
      });
      p.catch(function () { bases.delete(k); });
      bases.set(k, p);
    }
    return bases.get(k);
  }
  /** 元データを入れる前（作った本が無いとき）に 2 で見せる本＝窓口のいちばん新しい本。中身は窓口の本のまま（作り直さない・控えない） */
  var latestBook = null; // { key, month, ver, loading, err, bytes, views, models }
  function latestShown() {
    if (state.result || state.building || !state.principal || !state.ws || !state.ws.latest) return null;
    var m = state.ws.latest, cur = currentBook(m); if (!cur) return null;
    var key = 'latest#' + m + '#' + cur.ver;
    if (latestBook && latestBook.key === key) return latestBook;
    var lb = latestBook = { key: key, month: m, ver: cur.ver, loading: true, err: null, bytes: null, views: null, models: {} };
    baseOf(m).then(function (b) { return T.viewBook(b.bytes, m).then(function (v) { lb.bytes = b.bytes; lb.views = v.views; }); })
      .catch(function (e) { lb.err = e; })
      .then(function () { lb.loading = false; if (latestBook === lb) renderOut(); });
    return lb;
  }

  // ---------- 入れる ----------
  $('pick').addEventListener('click', function (e) { e.stopPropagation(); $('file').click(); });
  $('file').addEventListener('change', function () { addFiles(Array.prototype.slice.call(this.files)); this.value = ''; });
  var drop = $('drop');
  drop.addEventListener('click', function (e) { if (e.target === drop) $('file').click(); });
  drop.addEventListener('keydown', function (e) { if ((e.key === 'Enter' || e.key === ' ') && e.target === drop) { e.preventDefault(); $('file').click(); } });
  ['dragenter', 'dragover'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('over'); }); });
  ['dragleave', 'drop'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('over'); }); });
  drop.addEventListener('drop', function (e) { var fl = e.dataTransfer && e.dataTransfer.files; if (fl && fl.length) addFiles(Array.prototype.slice.call(fl)); });
  document.addEventListener('dragover', function (e) { e.preventDefault(); });
  document.addEventListener('drop', function (e) { e.preventDefault(); });
  $('clear').addEventListener('click', function () { state.files = []; state.answers = {}; recompute(); });

  var readH = null, reading = 0;
  /** 入れた物を積み上げる: 同じファイル（名前と大きさ）は1回・同じ役目の物は新しい方に入れ替える。1本ずつ読み、そろったら作る */
  async function addFiles(list) {
    if (!state.principal) return showLogin('先にログインしてください。');
    var added = [], same = 0;
    list.forEach(function (f) {
      var name = String(f.name || '');
      var size = f.u8 instanceof Uint8Array ? f.u8.length : (f.size || 0); // 作り物（確かめ用）は u8 に中身
      var key = name + '|' + size;
      if (state.files.some(function (x) { return x.key === key; })) { same++; return; }
      var e = { id: ++state.seq, key: key, name: name, size: size, file: f, res: null };
      if (!/\.(xlsx|xlsm|csv)$/i.test(name)) e.res = { name: name, error: name + ' は Excel（xlsx）か CSV ではありません。' };
      else if (size > MAX_FILE) e.res = { name: name, error: name + ' は大きすぎます（30MB まで）。' };
      state.files.push(e); added.push(e);
    });
    if (same) toast('同じファイルが ' + same + ' 本ありました（1回だけ使います）。');
    if (!added.length) return;
    reading++; renderInputs();
    if (!readH) readH = waitIn($('inWait'), '元データを読んでいます…', true);
    var t0 = performance.now();
    try {
      for (var i = 0; i < added.length; i++) {
        var e = added[i];
        if (!e.res) {
          var bytes = e.file.u8 instanceof Uint8Array ? e.file.u8 : new Uint8Array(await e.file.arrayBuffer());
          e.hash = await sha256(bytes);
          e.res = await I.readFile({ name: e.name, bytes: bytes });
        }
        delete e.file; // 中身は読んだ結果だけ持つ
        if (e.res && !e.res.error) { // 同じ役目の前の物は外す（新しく入れた方を使う）
          var old = state.files.filter(function (x) { return x !== e && x.res && !x.res.error && x.res.kind === e.res.kind; });
          if (old.length) { state.files = state.files.filter(function (x) { return old.indexOf(x) < 0; }); toast(KIND_SHORT[e.res.kind] + 'を、新しく入れた「' + e.name + '」に入れ替えました。'); }
        }
        renderInputs();
      }
    } finally {
      reading--;
      if (!reading && readH) { readH.end(); readH = null; }
      state.perf.read = Math.round(performance.now() - t0);
    }
    if (!reading) recompute();
  }
  /** 入れた物から、作る月と止まる理由を決め、そろっていれば作る */
  function recompute() {
    var ok = state.files.filter(function (x) { return x.res; });
    state.inputs = ok.length ? I.combine(ok.map(function (x) { return x.res; })) : null;
    state.stop = []; state.month = '';
    var inp = state.inputs;
    if (inp) {
      state.stop = inp.problems.slice();
      state.month = inp.month || '';
      if (!state.stop.length && !inp.missing.length && state.month && state.ws) {
        var latest = state.ws.latest;
        if (!latest) state.stop.push('土台になる本が窓口にまだありません（管理者が最初の土台を入れます）。');
        else if (state.month !== latest && state.month !== nextMonth(latest)) state.stop.push('作れるのは ' + mLong(latest) + ' か ' + mLong(nextMonth(latest)) + ' の検討表だけです（入れた元データは ' + mLong(state.month) + '）。');
        else if (!currentBook(prevMonth(state.month))) state.stop.push(mLong(prevMonth(state.month)) + 'の本（土台）が窓口にありません（管理者が入れます）。');
      }
    }
    var ready = inp && !state.stop.length && !inp.missing.length && state.month;
    if (!ready) { buildSeq++; state.result = null; state.base = null; state.key = ''; state.building = false; state.buildErr = null; state.save = null; renderAll(); return; }
    build();
  }

  // ---------- 作る ----------
  var buildSeq = 0;
  async function build() {
    var my = ++buildSeq, month = state.month, pm = prevMonth(month);
    state.building = true; state.buildErr = null; state.save = null;
    renderAll();
    var t0 = performance.now();
    try {
      var b = await baseOf(pm);
      if (my !== buildSeq) return;
      if (buildH) buildH.text(mLabel(month) + 'の検討表を作っています…');
      var answers = answersNow();
      var t1 = performance.now();
      var res = await T.buildMonth(b.bytes, state.inputs, { slots: state.ws.slots.list, closing: answers, keepViews: true });
      if (my !== buildSeq) return;
      state.perf.build = Math.round(performance.now() - t1);
      state.perf.total = Math.round(performance.now() - t0);
      var asked = {}; res.closing.suspects.forEach(function (s) { if (Object.prototype.hasOwnProperty.call(answers, s.store_code)) asked[s.store_code] = answers[s.store_code]; });
      var hashes = KINDS.map(function (k) { var f = state.files.filter(function (x) { return x.res && x.res.kind === k; })[0]; return f ? f.hash : ''; });
      state.key = await sha256(new TextEncoder().encode(JSON.stringify(['bumon-v1', month, b.ver, hashes, Object.keys(asked).sort().map(function (k) { return [k, asked[k]]; })])));
      if (my !== buildSeq) return;
      state.result = res; state.base = { month: pm, ver: b.ver }; state.models = {};
      if (state.view > 1) state.view = 0;
    } catch (e) {
      if (my !== buildSeq) return;
      state.result = null; state.base = null; state.buildErr = e;
    } finally {
      if (my === buildSeq) { state.building = false; renderAll(); }
    }
  }
  /** 閉店の確かめに答える（答えはこの画面に覚え、全部の店に答えたら作り直す）。窓口へは、控えるときに一緒に送る */
  function answer(code, closed) {
    state.answers[code] = closed;
    var r = state.result; if (!r) return;
    var all = answersNow();
    var left = r.closing.suspects.filter(function (s) { return !Object.prototype.hasOwnProperty.call(all, s.store_code); });
    renderClose();
    if (!left.length) build();
  }

  // ---------- ダウンロードと、窓口に控える ----------
  $('dlBtn').addEventListener('click', onDownload);
  function onDownload() {
    var lb = latestShown();
    if (lb) { if (lb.bytes) download(lb.bytes, fileNameOf(lb.month)); return; } // 窓口の本をそのまま渡す（もう窓口にあるので控えない）
    var r = state.result; if (!r || r.closing.unconfirmed.length || state.building) return;
    var t0 = performance.now();
    download(r.bytes, fileNameOf(state.month));
    state.perf.download = Math.round(performance.now() - t0);
    saveToDesk();
  }
  async function saveToDesk() {
    var r = state.result, key = state.key, month = state.month;
    if (!r || !key || (state.save && state.save.key === key && (state.save.st === 'saving' || state.save.st === 'ok'))) { renderOut(); return; }
    var names = {}; r.closing.suspects.forEach(function (s) { names[s.store_code] = s.store_name; });
    var all = answersNow(), closing = {};
    r.closing.suspects.forEach(function (s) { if (Object.prototype.hasOwnProperty.call(all, s.store_code)) closing[s.store_code] = { closed: !!all[s.store_code], name: String(names[s.store_code] || '').slice(0, 40) }; });
    if (!rids[key]) rids[key] = rid();
    state.save = { key: key, st: 'saving' }; renderOut();
    var t0 = performance.now();
    try {
      var d = await callGAS('saveBook', { month: month, b64: bytesToB64(r.bytes), key: key, baseVer: state.base.ver, closing: closing, note: '' }, rids[key]);
      state.perf.save = Math.round(performance.now() - t0);
      if (state.key !== key) return;
      state.save = { key: key, st: 'ok', ver: d.ver, same: !!d.same, month: d.month };
      Object.keys(closing).forEach(function (c) { delete state.answers[c]; }); // 窓口の答えになった
      reloadWorkspace().catch(function () { /* 目録の読み直しだけ。次に開いたときに直る */ });
    } catch (e) {
      if (state.key !== key) return;
      state.save = { key: key, st: 'ng', err: e };
    }
    renderOut();
  }

  // ---------- 描く ----------
  function renderAll() { renderHead(); renderInputs(); renderOut(); renderMarks(); renderAdmin(); updateCounts(); }
  function renderHead() {
    $('monthLbl').textContent = state.month ? mLong(state.month) : '—';
    var b = $('baseLbl');
    if (state.base) b.textContent = '（土台 ' + mLabel(state.base.month) + 'の本・版 ' + state.base.ver + '）';
    else if (state.ws && state.ws.latest) b.textContent = '（窓口の最新 ' + mLong(state.ws.latest) + '）';
    else b.textContent = '';
  }
  /** いまする所: in＝何も入れていない／short＝足りない／stop＝止まる理由／wait＝作っている／close＝閉店の確かめ／out＝ダウンロード */
  function stageOf() {
    if (!state.principal) return '';
    if (!state.files.length) return 'in';
    if (reading) return 'wait';
    if (state.stop.length || state.buildErr) return 'stop';
    if (state.inputs && state.inputs.missing.length) return 'short';
    if (state.building) return 'wait';
    if (state.result) return state.result.closing.unconfirmed.length ? 'close' : 'out';
    return '';
  }
  var lastStage = null;
  function renderMarks() {
    var st = stageOf();
    if (st === 'wait') return; // 作っている間は前の印のまま（ちらつかせない）
    $('drop').classList.toggle('hl', st === 'in' || st === 'stop');
    var dm = $('dropMark'); dm.hidden = !(st === 'in' || st === 'stop'); dm.textContent = st === 'stop' ? '入れ直してください' : '元データを入れてください';
    $('cards').classList.toggle('hl', st === 'short');
    $('closeBox').classList.toggle('hl', st === 'close');
    $('dlBtn').classList.toggle('hl', st === 'out'); $('dlMark').hidden = st !== 'out';
    [['colIn', st === 'in' || st === 'short' || st === 'stop' || st === 'close'], ['colOut', st === 'out']].forEach(function (p) { var h = $(p[0]).querySelector('h2.stp'); if (p[1]) h.setAttribute('aria-current', 'step'); else h.removeAttribute('aria-current'); });
    if (st === lastStage) return;
    lastStage = st;
    var lit = st === 'in' || st === 'stop' ? [$('drop')] : st === 'short' ? [$('cards').querySelector('.hlm')] : st === 'close' ? [$('closeBox')] : st === 'out' ? [$('dlMark')] : [];
    lit.forEach(function (x) { if (!x) return; x.classList.remove('hl-pulse'); void x.offsetWidth; x.classList.add('hl-pulse'); });
  }
  /** 1 の札（②③④⑤と土台）・止まる理由・閉店の確かめ */
  function renderInputs() {
    var box = $('cards'); clear(box);
    var has = state.files.length > 0;
    $('clear').hidden = !has;
    if (!state.principal) return;
    var byKind = {}, bad = [];
    state.files.forEach(function (x) { if (!x.res) return; if (x.res.error) bad.push(x); else byKind[x.res.kind] = x; });
    var missing = KINDS.filter(function (k) { return !byKind[k]; });
    if (has && missing.length && !reading) box.appendChild(el('p', { class: 'hlrow' }, el('span', { class: 'hlm', text: 'あと ' + missing.length + ' 本（' + missing.map(function (k) { return KIND_SHORT[k]; }).join('・') + '）' })));
    KINDS.forEach(function (k) {
      var f = byKind[k], waiting = !f && state.files.some(function (x) { return !x.res; });
      var c = el('div', { class: 'icard ' + (f ? 'ok' : 'miss'), role: 'listitem' },
        el('span', { class: 'ic', 'aria-hidden': 'true', text: f ? '✓' : (waiting ? '…' : '—') }),
        el('span', { class: 'k', text: KIND_SHORT[k] }),
        el('span', { class: 'f', text: f ? f.name : KIND_HINT[k] }),
        f && f.res.month ? el('span', { class: 's', text: mLong(f.res.month) + 'の分' }) : null);
      box.appendChild(c);
    });
    // 土台（前の月の本）: 窓口の版
    var bm = state.month ? prevMonth(state.month) : (state.ws && state.ws.latest) || '';
    var cur = bm ? currentBook(bm) : null;
    box.appendChild(el('div', { class: 'icard base' + (state.base ? ' ok' : ''), role: 'listitem' },
      el('span', { class: 'ic', 'aria-hidden': 'true', text: state.base ? '✓' : '⌂' }),
      el('span', { class: 'k', text: '土台' }),
      el('span', { class: 'f', text: cur ? mLong(bm) + 'の本（窓口・版 ' + cur.ver + '）' : (bm ? mLong(bm) + 'の本は窓口にありません' : '窓口にまだ本がありません') }),
      cur && cur.at ? el('span', { class: 's', text: shortAt(cur.at) + ' ' + (cur.why || '') }) : null));
    bad.forEach(function (x) {
      box.appendChild(el('div', { class: 'icard ng', role: 'listitem' },
        el('span', { class: 'ic', 'aria-hidden': 'true', text: '✕' }),
        el('span', { class: 'k', text: '使えない' }),
        el('span', { class: 'f', text: x.name }),
        el('button', { type: 'button', class: 'x', text: '外す', on: { click: function () { state.files = state.files.filter(function (y) { return y !== x; }); recompute(); } } })));
    });
    // 止まる理由（赤・1行ずつ）
    var sb = $('stopBox'); clear(sb);
    var reasons = state.stop.concat(state.buildErr ? [state.buildErr.userMessage || state.buildErr.message] : []);
    bad.forEach(function (x) { if (reasons.indexOf(x.res.error) < 0) reasons.push(x.res.error); });
    if (reasons.length) { var ul = el('ul'); reasons.forEach(function (t) { ul.appendChild(el('li', { text: t })); }); sb.appendChild(el('strong', { text: '作れません' })); sb.appendChild(ul); }
    if (state.buildErr && retryable(state.buildErr)) sb.appendChild(el('div', null, el('button', { type: 'button', class: 'btn sm', text: 'もう一度', on: { click: function () { recompute(); } } })));
    sb.hidden = !reasons.length;
    renderClose();
  }
  /** 閉店の確かめ: 売上が無いのに費用・人件費が残る店（1店1行・閉店／続ける）。前の月に閉店の店は閉店を押した形で出す（聞かない・押し直せる）。ほかの店は前の月の答えを店名の横に出す */
  function renderClose() {
    var box = $('closeBox'); clear(box);
    var r = state.result;
    if (!r || !r.closing.suspects.length) { box.hidden = true; return; }
    var all = answersNow(), stored = storedAnswers(), auto = autoClosed();
    var left = r.closing.suspects.filter(function (s) { return !Object.prototype.hasOwnProperty.call(all, s.store_code); }).length;
    // 閉店処理済み: 前の月から閉店のままの店（前の月の答えが閉店・または前の月の累計に「〇月から閉店」）で、この月も閉店（2026-12-09 PO「確かめましたではなく、すでに閉店処理済みです」）
    var since = r.closing.since || {};
    var doneBefore = function (code) { return all[code] === true && !!(since[code] || auto[code]); };
    var allDone = r.closing.suspects.every(function (s) { return doneBefore(s.store_code); });
    box.appendChild(el('p', { class: 'ch' }, el('strong', { text: left ? '閉店の確かめ: あと ' + left + ' 店' : allDone ? '閉店の確かめ: すでに閉店処理済みです' : '閉店の確かめ: 答えました' }), el('span', { class: 'of', text: '売上が無いのに、費用・人件費が残っている店です。閉店なら、その月の単月から外します（累計には足します）。前の月に閉店の店は、自動で閉店にします。' })));
    var ul = el('ul');
    r.closing.suspects.forEach(function (s) {
      var a = Object.prototype.hasOwnProperty.call(all, s.store_code) ? all[s.store_code] : null;
      var nums = '粗利の費用 ' + fmtNum(s.gross_total, 0) + '・売上割の費用 ' + fmtNum(s.sales_alloc, 0) + '・一般管理費 ' + fmtNum(s.ga_total, 0) + '・人件費 ' + fmtNum(s.personnel, 0) + '（千円）・労働時間 ' + fmtNum(s.labor_hours, 1);
      var st = stored[s.store_code];
      var from = since[s.store_code] || auto[s.store_code];
      var past = doneBefore(s.store_code) ? '（' + mLabel(from) + 'から閉店・処理済み）' : st && st.month !== state.month ? '（' + (st.month ? mLabel(st.month) + 'は' : '前は') + (st.closed ? '閉店' : '続ける') + '）' : '';
      ul.appendChild(el('li', { class: a === null ? '' : 'done' },
        el('span', { class: 'nm' }, String(s.store_name), el('span', { class: 'cd', text: '店番 ' + s.store_code + past })),
        el('span', { class: 'nums', text: nums }),
        el('span', { class: 'ans', role: 'group', 'aria-label': String(s.store_name) + 'の答え' },
          el('button', { type: 'button', class: 'ab cl', 'aria-pressed': a === true ? 'true' : 'false', 'data-code': s.store_code, 'data-a': 'close', text: '閉店', on: { click: function () { answer(s.store_code, true); } } }),
          el('button', { type: 'button', class: 'ab', 'aria-pressed': a === false ? 'true' : 'false', 'data-code': s.store_code, 'data-a': 'keep', text: '続ける', on: { click: function () { answer(s.store_code, false); } } }))));
    });
    box.appendChild(ul);
    if (left) box.appendChild(el('p', { class: 'past', text: '全部の店に答えると、作り直してダウンロードできます。' }));
    box.hidden = false;
  }
  /** 2: ダウンロードと控えた結果・知らせ・表 */
  function renderOut() {
    var r = state.result, lb = latestShown(), col = $('colOut');
    var showing = !!(r || state.building || lb);
    col.classList.toggle('wait', !showing);
    $('outTop').hidden = !(r || lb);
    var btn = $('dlBtn');
    if (lb) { btn.disabled = !lb.bytes; btn.textContent = 'ダウンロード（' + fileNameOf(lb.month) + '）'; btn.title = ''; }
    else {
      btn.disabled = !r || state.building || r.closing.unconfirmed.length > 0;
      btn.textContent = r ? 'ダウンロード（' + fileNameOf(state.month) + '）' : 'ダウンロード';
      btn.title = r && r.closing.unconfirmed.length ? '先に、閉店の確かめに答えてください' : '';
    }
    renderSaveMsg();
    renderNotes(lb);
    renderViewer(lb);
  }
  var saveH = null;
  function renderSaveMsg() {
    var m = $('outMsg'); if (saveH) { saveH.end(); saveH = null; } clear(m);
    var r = state.result, s = state.save;
    if (!r) return;
    if (r.closing.unconfirmed.length) { m.textContent = '閉店の確かめ（1 の下）に答えると、ダウンロードできます。'; return; }
    if (!s || s.key !== state.key) return;
    if (s.st === 'saving') { m.appendChild(el('span', { text: 'ダウンロードしました。' })); saveH = waitIn(m, '窓口に控えています…', true); return; }
    if (s.st === 'ok') { m.appendChild(el('span', { class: 'ok', text: '✓ ' })); m.appendChild(el('span', { text: (s.same ? '窓口にもう控えてあります' : '窓口に控えました') + '（' + mLabel(s.month) + 'の本・版 ' + s.ver + '）。次の月の土台になります。' })); return; }
    if (s.st === 'ng') {
      m.appendChild(el('span', { class: 'ng', text: '✕ 窓口に控えられませんでした: ' }));
      m.appendChild(el('span', { text: s.err.message + ' ' }));
      if (s.err.code === 'CONFLICT') m.appendChild(el('button', { type: 'button', class: 'btn sm', text: '読み込み直して作り直す', on: { click: function () { reloadWorkspace().catch(function (e) { toast(e.message); }); } } }));
      else m.appendChild(el('button', { type: 'button', class: 'btn sm', text: 'もう一度控える', on: { click: function () { state.save = null; saveToDesk(); } } }));
    }
  }
  /** できた1行と知らせ（直した店番・拾わなかった店・式の答えが出ないセル）。知らせは「開いて見る」にたたむ */
  function renderNotes(lb) {
    var box = $('outNotes'); clear(box);
    if (lb) {
      if (lb.err) { box.appendChild(el('p', { class: 'sum' }, el('span', { class: 'ng', text: '✕ ' }), lb.err.message + ' ', el('button', { type: 'button', class: 'btn sm', text: 'もう一度', on: { click: function () { latestBook = null; renderOut(); } } }))); return; }
      box.appendChild(el('p', { class: 'sum' }, '窓口のいちばん新しい本です（' + mLabel(lb.month) + '・版 ' + lb.ver + '）。' + mLabel(nextMonth(lb.month)) + 'の元データ4本を入れると、' + mLabel(nextMonth(lb.month)) + 'の検討表に替わります。'));
      return;
    }
    var r = state.result; if (!r || state.building) return;
    box.appendChild(el('p', { class: 'sum' }, el('span', { class: 'ok', text: '✓ ' }), mLong(state.month) + 'の検討表ができました（' + r.sheet + '・' + r.ytdSheet + 'の2枚・式の答え入り）。'));
    var items = [];
    r.coverage.forEach(function (c) { items.push({ w: true, t: '売上があるのに ' + c.missing.join('・') + ' が入っていない店: ' + c.store_name + '（店番 ' + c.store_code + '）' }); });
    if (r.counts.formulaErrors) items.push({ w: true, t: '式の答えが出ないセルが ' + r.counts.formulaErrors + ' 個あります（Excel で開くと答えが出ます）。' });
    r.corrections.forEach(function (c) { items.push({ t: c.sheet + ' ' + c.row + '行目（' + c.store_name + '・' + c.dept + '）の店番を ' + (c.old_code || '空') + ' → ' + c.new_code + ' に直しました。' }); });
    (r.notes || []).forEach(function (t) { items.push({ t: t + '。' }); });
    var sk = r.skipped || {};
    if (sk.cost && sk.cost.length) items.push({ w: true, t: '③の費用の枠に当たらなかった店番: ' + sk.cost.join('・') + '（費用の枠の表を確かめます）' });
    if (sk.personnel && sk.personnel.length) items.push({ t: '④人件費のうち、検討表に無い所（' + sk.personnel.length + ' か所・本部・食材センターなど）は拾っていません。' });
    if (sk.labor && sk.labor.length) items.push({ t: '⑤労働時間のうち、検討表に無い店（' + sk.labor.length + ' 店: ' + sk.labor.slice(0, 6).join('・') + (sk.labor.length > 6 ? ' ほか' : '') + '）は拾っていません。' });
    if (!items.length) return;
    var warn = items.filter(function (x) { return x.w; }).length;
    var d = el('details', { class: 'notes', open: warn ? true : null }, el('summary', { text: '知らせ ' + items.length + ' 件' + (warn ? '（うち確かめる ' + warn + ' 件）' : '') }));
    var ul = el('ul', { class: 'nl' }); items.forEach(function (x) { ul.appendChild(el('li', { class: x.w ? 'w' : '', text: x.t })); });
    d.appendChild(ul); box.appendChild(d);
  }
  // ---------- Excel と同じ見た目の表（単月・累計のタブ・枠の中で見出しの行と左の列が貼り付く） ----------
  var xlStyle = null, shownKey = '', buildH = null;
  function endBuildWait() { if (buildH) { buildH.end(); buildH = null; } $('xlWrap').classList.remove('waiting'); }
  function renderViewer(lb) {
    var r = state.result, wrap = $('xlWrap'), bar = $('xlBar');
    var left = wrap.scrollLeft, top = wrap.scrollTop;
    // 見せる本: 作った本か、元データを入れる前は窓口のいちばん新しい本
    var src = r && !state.building ? { key: state.key, month: state.month, views: r.views, models: state.models || (state.models = {}) } : lb && lb.views ? { key: lb.key, month: lb.month, views: lb.views, models: lb.models } : null;
    var loadingLatest = !!(lb && lb.loading);
    if (!src) {
      bar.hidden = true; $('xlCap').hidden = true; shownKey = '';
      wrap.hidden = !(state.building || loadingLatest);
      if (state.building || loadingLatest) {
        if (!buildH) {
          endBuildWait(); clear(wrap); wrap.classList.add('waiting');
          var t = loadingLatest ? mLabel(lb.month) + 'の本を窓口から受け取っています…' : state.base || bases.size ? mLabel(state.month) + 'の検討表を作っています…' : '土台（' + mLabel(prevMonth(state.month)) + 'の本）を受け取っています…';
          if (MB) { var wo = { text: t }, h = MB.wait(wrap, wo); buildH = { end: h.end, text: function (s) { wo.text = s; var c = wrap.querySelector('.mb-cap'); if (c) c.textContent = s; } }; } // カードが出る前（0.3 秒まで）に替えても、出るときに新しい字で出る
          else { var p0 = el('p', { class: 'empty', text: t }); wrap.appendChild(p0); buildH = { end: function () { p0.remove(); }, text: function (s) { p0.textContent = s; } }; }
        }
      } else { endBuildWait(); clear(wrap); }
      return;
    }
    if (buildH) { endBuildWait(); clear(wrap); }
    if (!src.views) { clear(wrap); wrap.hidden = false; wrap.appendChild(el('p', { class: 'empty', text: '表の中身がありません（作り直してください）。' })); return; }
    var i = Math.max(0, Math.min(state.view, src.views.sheets.length - 1));
    var st = $('sheetTabs'); clear(st);
    src.views.sheets.forEach(function (s, j) { st.appendChild(el('button', { type: 'button', class: 'tb', 'aria-pressed': j === i ? 'true' : 'false', text: mLabel(src.month) + (/累計$/.test(s.name) ? '（累計）' : '（単月）'), on: { click: function () { state.view = j; renderViewer(latestShown()); } } })); });
    bar.hidden = false;
    var cap = $('xlCap'); clear(cap); cap.appendChild(el('span', { class: 'hlm', text: 'この表で確認' })); cap.appendChild(el('span', { text: 'シート「' + src.views.sheets[i].name + '」・ダウンロードする本と同じ中身' })); cap.hidden = false;
    var key = src.key + '#' + i;
    if (key === shownKey && wrap.firstChild) return;
    var sameBook = shownKey && shownKey.slice(0, shownKey.lastIndexOf('#')) === src.key;
    shownKey = key;
    var t0 = performance.now();
    if (!src.models[i]) src.models[i] = V.sheetModel(src.views, i);
    var model = src.models[i];
    if (!xlStyle) { xlStyle = document.createElement('style'); document.head.appendChild(xlStyle); }
    // 一度描いた表は、同じ本の間は隠して取っておく（タブを戻すときは描き直さない・content-visibility で並べ直しも省く）
    if (domCache.key !== src.key) { domCache = { key: src.key, panes: {}, css: {} }; clear(wrap); }
    var pane = domCache.panes[i], fresh = !pane;
    if (fresh) {
      var tb0 = V.toDom(model, 'xv' + i); // 書式の名前はタブごとに別（両方の表の書式を同時に置ける）
      pane = el('div', { class: 'xlpane' }); pane.appendChild(tb0); domCache.panes[i] = pane;
      domCache.css[i] = V.cssOf(model, 'xv' + i);
      var css = Object.keys(domCache.css).map(function (k) { return domCache.css[k]; }).join('\n');
      if (xlStyle.textContent !== css) xlStyle.textContent = css;
      if (!(sameBook && top > 0)) tb0.__rest = holdBack(tb0); // 前のタブで下の方を見ていたときは、同じ所を出すため全部を一度に描く
    }
    Array.prototype.slice.call(wrap.childNodes).forEach(function (n) { if (!(n.classList && n.classList.contains('xlpane'))) wrap.removeChild(n); });
    Object.keys(domCache.panes).forEach(function (k) { var p = domCache.panes[k]; if (p.parentNode !== wrap) wrap.appendChild(p); p.classList.toggle('off', Number(k) !== i); });
    wrap.hidden = false;
    if (sameBook) { wrap.scrollLeft = left; wrap.scrollTop = top; } // タブを替えても同じ所を見比べる
    var table = pane.firstChild;
    if (fresh) fitNums(table);
    feedRows(table, pane, key);
    state.perf.draw = Math.round(performance.now() - t0);
    window.__bumonShown = { key: key, at: performance.now() }; // 速さを測る道具が読む
  }
  // 大きい表は、画面1枚分の行を先に出し、残りの行は少しずつ足す（待たずに見られる・その間も操作できる）
  var domCache = { key: '', panes: {}, css: {} }, FIRST_ROWS = 80, CHUNK_ROWS = 120;
  function holdBack(table) {
    var tb = table.tBodies[0]; if (!tb || tb.rows.length <= FIRST_ROWS + CHUNK_ROWS) return null;
    var n = FIRST_ROWS;
    for (var r = 0; r < n && r < tb.rows.length; r++) { var cs = tb.rows[r].cells; for (var c = 0; c < cs.length; c++) if (cs[c].rowSpan > 1) n = Math.max(n, r + cs[c].rowSpan); } // 結んだ升を切らない
    if (n >= tb.rows.length) return null;
    var rg = document.createRange(); rg.setStartBefore(tb.rows[n]); rg.setEndAfter(tb.rows[tb.rows.length - 1]);
    return rg.extractContents();
  }
  function feedRows(table, pane, key) {
    if (!table.__rest || table.__feeding) { if (!table.__rest) window.__bumonFull = { key: key, at: performance.now() }; return; }
    table.__feeding = true;
    (function step() {
      var frag = table.__rest;
      if (!pane.isConnected || pane.classList.contains('off')) { table.__feeding = false; return; } // 見ていない表は止め、また出したときに続ける
      var tb = table.tBodies[0], part = document.createDocumentFragment(), added = [];
      for (var k = 0; k < CHUNK_ROWS && frag.firstChild; k++) { added.push(frag.firstChild); part.appendChild(frag.firstChild); }
      tb.appendChild(part);
      fitNums(added);
      if (frag.firstChild) { setTimeout(step, 0); return; }
      table.__rest = null; table.__feeding = false;
      window.__bumonFull = { key: key, at: performance.now() }; // 速さを測る道具が読む（表の終わりの行まで出た）
    })();
  }
  /** 列に入りきらない字を Excel と同じにする: 「縮小して全体を表示」のセル（店舗名など）は字を小さくして入れる・ほかの数は ### にする（押さえると数が出る） */
  //   先に全部を測り（読むだけ）、あとでまとめて直す（書く）。読む・書くを交互にすると、そのたびに配置を計算し直して遅くなる
  var CELL_PAD = 6; // table.xl td の左右の余白（styles.css の padding 0 3px）
  function fitNums(roots) {
    roots = Array.isArray(roots) ? roots : [roots];
    var over = [];
    roots.forEach(function (root) { var tds = root.querySelectorAll('td.n, td.sh'); for (var k = 0; k < tds.length; k++) { var td = tds[k], sw = td.scrollWidth, cw = td.clientWidth; if (sw > cw + 1) over.push({ td: td, sw: sw, cw: cw }); } });
    if (!over.length) return;
    var size = {}; // 書式の名前ごとの字の大きさ（同じ書式は1回だけ読む）
    over.forEach(function (o) {
      if (!o.td.classList.contains('sh')) return;
      var k = o.td.className; if (!(k in size)) size[k] = parseFloat(getComputedStyle(o.td).fontSize) || 11;
      var room = o.cw - CELL_PAD, need = o.sw - CELL_PAD;
      o.fs = room > 0 && need > 0 ? Math.max(5, Math.floor(size[k] * room / need * 10) / 10) : 0;
    });
    over.forEach(function (o) {
      o.td.title = o.td.textContent;
      if (o.td.classList.contains('sh')) { if (o.fs) o.td.style.fontSize = o.fs + 'px'; return; }
      o.td.textContent = new Array(Math.max(2, Math.floor(o.cw / 8))).join('#');
    });
  }
  function updateCounts() {
    var n = 0; KINDS.forEach(function (k) { if (state.files.some(function (x) { return x.res && !x.res.error && x.res.kind === k; })) n++; });
    $('cnt-in').textContent = n + '/4';
    if (state.ws) { $('cnt-books').textContent = String(state.ws.books.filter(function (b) { return b.state === '使う'; }).length); $('cnt-closing').textContent = String(state.ws.closing.length); $('cnt-slots').textContent = String(state.ws.slots.list.length); }
  }

  // ---------- 管理（PO だけ・窓口が毎回確かめる） ----------
  function renderAdmin() { if (state.screen !== 'admin' || !isPO() || !state.ws) return; renderBooks(); renderClosingAdmin(); renderSlots(); }
  var revertArm = '';
  function renderBooks() {
    var tb = $('tBooks').tBodies[0]; clear(tb);
    // 表に出すのは「使う」と、その月の「前の版」だけ。下げた・戻した本は出さない（窓口の中と記録には残る。PO 2026-12-09「消したほうがいい・訳が分からなくなる」）
    var list = state.ws.books.filter(function (b) { return b.state === '使う' || (b.state === '前の版' && currentBook(b.month)); }).sort(function (a, b) { return mVal(b.month) - mVal(a.month) || b.ver - a.ver; });
    if (!list.length) { tb.appendChild(el('tr', null, el('td', { colspan: '8', class: 'dim', text: 'まだ本がありません。「直した本を入れる」で最初の土台を入れます。' }))); return; }
    list.forEach(function (b) {
      var acts = el('div', { class: 'acts' }); // 本のダウンロードは「作る」の 2 から（PO 2026-12-09「管理画面でダウンロードできる意味はない」）
      var prev = state.ws.books.filter(function (x) { return x.month === b.month && x.state === '前の版' && x.hasBody; }).sort(function (x, y) { return y.ver - x.ver; })[0];
      if (b.state === '使う' && prev) {
        var armed = revertArm === b.month + '#' + b.ver;
        acts.appendChild(el('button', { type: 'button', class: 'btn sm' + (armed ? ' del' : ''), text: armed ? '戻す（版 ' + b.ver + ' → 版 ' + prev.ver + '）' : '前の版に戻す', on: { click: function () { if (!armed) { revertArm = b.month + '#' + b.ver; renderBooks(); return; } revertArm = ''; revert(b, this); } } }));
      }
      // いちばん新しい月だけ下げられる（間違えて入れた月・試しで作った月を外す。間の月を抜くと鎖が切れるので、窓口も新しい月だけ受ける）。2回押しで下げる
      if (b.state === '使う' && b.month === state.ws.latest) {
        var wdArmed = revertArm === 'wd:' + b.month + '#' + b.ver;
        acts.appendChild(el('button', { type: 'button', class: 'btn sm' + (wdArmed ? ' del' : ''), text: wdArmed ? '下げる（' + mLabel(b.month) + '・版 ' + b.ver + '）' : 'この月を下げる', on: { click: function () { if (!wdArmed) { revertArm = 'wd:' + b.month + '#' + b.ver; renderBooks(); return; } revertArm = ''; withdraw(b, this); } } }));
      }
      tb.appendChild(el('tr', { class: b.state === '使う' ? 'use' : '' },
        el('td', { text: mLong(b.month) }), el('td', { class: 'num', text: String(b.ver) }),
        el('td', null, tag(b.state === '使う' ? 'ok' : 'gray', b.state)), el('td', { text: b.why || '' }),
        el('td', { text: b.by || '' }), el('td', { text: b.at || '' }), el('td', { class: 'num', text: b.size ? fmtSize(b.size * 0.75) : '—' }), el('td', null, acts)));
    });
  }
  async function revert(b, btn) {
    btn.disabled = true;
    try { var d = await callGAS('revertBook', { month: b.month, ver: b.ver }, rid()); $('booksMsg').textContent = mLong(b.month) + 'を版 ' + d.ver + ' に戻しました。'; await reloadWorkspace(); }
    catch (e) { $('booksMsg').textContent = e.message; if (e.code === 'CONFLICT') reloadWorkspace().catch(function () {}); }
    finally { btn.disabled = false; }
  }
  async function withdraw(b, btn) {
    btn.disabled = true; var h = waitIn($('booksMsg'), mLong(b.month) + 'の本を下げています…', true);
    try {
      var d = await callGAS('withdrawBook', { month: b.month, ver: b.ver }, rid());
      h.end();
      // 窓口の返事で先に表を直して見せる（読み直しは裏で。待たせない）
      state.ws.books.forEach(function (x) { if (x.month === b.month && x.ver === b.ver) x.state = '戻した'; });
      var now = state.ws.latest = typeof d.latest === 'string' ? d.latest : '';
      renderAll();
      reloadWorkspace().catch(function () { /* 表は窓口の返事で直してある。次に開くとき読み直す */ });
      $('booksMsg').textContent = mLong(b.month) + 'の本を下げました。' + (now ? 'いちばん新しい月は' + mLong(now) + 'です（次に作れるのは' + mLabel(nextMonth(now)) + 'まで）。' : '窓口に「使う」本がありません。「直した本を入れる」で土台を入れてください。');
    } catch (e) { h.end(); $('booksMsg').textContent = e.message; if (e.code === 'CONFLICT') reloadWorkspace().catch(function () {}); }
    finally { btn.disabled = false; }
  }
  // 直した本を入れる: 本の中のいちばん新しい月のシートで月を決め、確かめてから入れる
  $('pickFixed').addEventListener('click', function () { $('fixedFile').click(); });
  $('fixedFile').addEventListener('change', function () { var f = this.files[0]; this.value = ''; if (f) checkFixed(f); });
  async function checkFixed(f) {
    var box = $('fixCheck'); clear(box);
    if (!/\.xlsx$/i.test(f.name) || f.size > 15 * 1024 * 1024) { box.appendChild(el('p', { class: 'why', text: 'Excel（.xlsx・15MB まで）を入れてください。' })); return; }
    var h = waitIn(box, '本を確かめています…', true), bytes, month = '';
    try {
      bytes = new Uint8Array(await f.arrayBuffer());
      var wb = await BK.openWorkbook(bytes);
      wb.names().forEach(function (n) { if (/^\d{4}\.\d{1,2}$/.test(n) && mVal(n) > mVal(month)) month = n; });
      if (!month || !wb.has(month + '累計')) throw new Error('「2026.10」と「2026.10累計」のような月のシートがありません。検討表の Excel を入れてください。');
    } catch (e) { h.end(); box.appendChild(el('p', { class: 'why', text: e.userMessage || e.message })); return; }
    h.end();
    var cur = currentBook(month);
    var later = state.ws.books.filter(function (b) { return b.state === '使う' && mVal(b.month) > mVal(month); }).map(function (b) { return mLabel(b.month); });
    var p = el('div', { class: 'fixcheck' },
      el('p', null, el('strong', { text: f.name }), '（' + fmtSize(f.size) + '）を、' + mLong(month) + 'の本として入れます。' + (cur ? 'いまの版 ' + cur.ver + ' は「前の版」として残ります。' : '')),
      later.length ? el('p', { class: 'why', text: '後ろの月（' + later.join('・') + '）は、前の土台で作った本のまま残ります。作り直すときは、入れたあと、新しい月から順に「この月を下げる」で外してから作ります。' }) : null,
      el('div', { class: 'tools' },
        el('button', { type: 'button', class: 'btn main', text: '入れる', on: { click: function () { sendFixed(month, bytes, f.name, this); } } }),
        el('button', { type: 'button', class: 'btn', text: 'やめる', on: { click: function () { clear(box); } } })));
    box.appendChild(p);
  }
  async function sendFixed(month, bytes, name, btn) {
    btn.disabled = true; var box = $('fixCheck'); var h = waitIn($('booksMsg'), '窓口に入れています…', true);
    try {
      var d = await callGAS('replaceBook', { month: month, b64: bytesToB64(bytes), name: name }, rid());
      clear(box);
      $('booksMsg').textContent = d.same ? '同じ中身でした（' + mLabel(month) + 'の本は版 ' + d.ver + ' のまま）。' : mLong(month) + 'の本を版 ' + d.ver + ' にしました。' + (d.later && d.later.length ? '後ろの月（' + d.later.map(mLabel).join('・') + '）は前の土台のままです。作り直すときは、新しい月から順に「この月を下げる」で外してください。' : '');
      await reloadWorkspace();
    } catch (e) { $('booksMsg').textContent = e.message; btn.disabled = false; }
    finally { h.end(); }
  }
  function renderClosingAdmin() {
    var tb = $('tClosing').tBodies[0]; clear(tb);
    if (!state.ws.closing.length) { tb.appendChild(el('tr', null, el('td', { colspan: '6', class: 'dim', text: 'まだ答えがありません（作るときに聞きます）。' }))); return; }
    state.ws.closing.slice().sort(function (a, b) { return Number(a.code) - Number(b.code); }).forEach(function (x) {
      var acts = el('div', { class: 'acts' });
      [[true, '閉店'], [false, '続ける'], [null, '答えを消す']].forEach(function (p) {
        acts.appendChild(el('button', { type: 'button', class: 'btn sm', disabled: p[0] === x.closed ? true : null, text: p[1], on: { click: function () { setClosing(x, p[0], this); } } }));
      });
      tb.appendChild(el('tr', null, el('td', { text: x.name + '（店番 ' + x.code + '）' }), el('td', null, tag(x.closed ? 'ng' : 'ok', x.closed ? '閉店' : '続ける')), el('td', { text: mLabel(x.month) || '—' }), el('td', { text: x.by || '' }), el('td', { text: x.at || '' }), el('td', null, acts)));
    });
  }
  async function setClosing(x, closed, btn) {
    btn.disabled = true;
    try {
      var d = await callGAS('setClosing', { code: x.code, closed: closed, name: x.name }, rid());
      state.ws.closing = Array.isArray(d.closing) ? d.closing : state.ws.closing;
      delete state.answers[x.code];
      $('closingMsg').textContent = x.name + ' の答えを「' + (closed === null ? '答えなし' : closed ? '閉店' : '続ける') + '」にしました。';
      if (state.result && state.result.closing.suspects.some(function (s) { return s.store_code === x.code; })) build(); else renderAll();
    } catch (e) { $('closingMsg').textContent = e.message; btn.disabled = false; }
  }
  function renderSlots() {
    var s = state.ws.slots;
    $('slotsSum').textContent = s.list.length ? s.list.length + ' 件（版 ' + s.ver + '・' + (s.by || '') + '・' + (s.at || '') + '）' : 'まだ入っていません。';
    if ($('slotsAll').open) renderSlotRows();
  }
  function renderSlotRows() {
    var tb = $('tSlots').tBodies[0]; clear(tb);
    state.ws.slots.list.forEach(function (x) { tb.appendChild(el('tr', null, el('td', { text: '店番 ' + x.store_code }), el('td', { class: 'num', text: String(x.block) }), el('td', { class: 'num', text: String(x.slot) }))); });
  }
  $('slotsAll').addEventListener('toggle', function () { if (this.open) renderSlotRows(); });
  $('pickSlots').addEventListener('click', function () { $('slotsFile').click(); });
  $('slotsFile').addEventListener('change', async function () {
    var f = this.files[0]; this.value = ''; if (!f) return;
    var msg = $('slotsMsg');
    try {
      if (f.size > 200 * 1024) throw new Error('大きすぎます（費用の枠の表は数KB ほどです）。');
      var list = JSON.parse(await f.text());
      if (!Array.isArray(list) || !list.length) throw new Error('[{ "store_code": "763", "block": 0, "slot": 0 }, …] の形の表を入れてください。');
      var d = await callGAS('replaceSlots', { list: list }, rid());
      state.ws.slots = d.slots;
      msg.textContent = d.same ? '同じ表でした（版 ' + d.slots.ver + ' のまま）。' : '版 ' + d.slots.ver + ' に入れ替えました（' + d.slots.list.length + ' 件）。';
      if (!d.same && state.result) build(); else renderAll();
    } catch (e) { msg.textContent = e.message; }
  });
  // 記録（はじめはたたむ・開いたときに読む）
  var folds = { log: false };
  function setFold(id, open) {
    folds[id] = open;
    var b = document.querySelector('button.fold[data-fold="' + id + '"]'); b.setAttribute('aria-expanded', open ? 'true' : 'false');
    $(id + 'Body').hidden = !open;
    if (open && id === 'log') loadLog();
  }
  document.querySelectorAll('button.fold').forEach(function (b) { b.addEventListener('click', function () { var id = b.getAttribute('data-fold'); setFold(id, !folds[id]); }); });
  $('loadLog').addEventListener('click', loadLog);
  async function loadLog() {
    var msg = $('logMsg'), tb = $('tLog').tBodies[0]; msg.textContent = '';
    var h = waitIn(msg, '読んでいます…', true);
    try {
      var d = await callGAS('getLog', {});
      clear(tb);
      (d.items || []).forEach(function (x) { tb.appendChild(el('tr', null, el('td', { text: x.at }), el('td', { text: x.email }), el('td', { text: x.op }), el('td', { text: mLabel(x.month) }), el('td', { class: 'num', text: x.ver === '' ? '' : String(x.ver) }), el('td', { class: 'wrap', text: x.note }))); });
      if (!(d.items || []).length) tb.appendChild(el('tr', null, el('td', { colspan: '6', class: 'dim', text: 'まだ記録がありません。' })));
    } catch (e) { msg.textContent = e.message; }
    finally { h.end(); }
  }

  // ---------- 動く: 目次と連動・戻る・TOP ----------
  function scrollToY(y) {
    var start = window.scrollY, d = y - start, t0 = performance.now(), dur = Math.min(450, 160 + Math.abs(d) / 6);
    if (document.visibilityState === 'hidden' || Math.abs(d) < 4) { window.scrollTo(0, y); return; }
    function step(t) { var p = Math.min(1, (t - t0) / dur); var e = p < .5 ? 2 * p * p : 1 - Math.pow(-2 * p + 2, 2) / 2; window.scrollTo(0, start + d * e); if (p < 1) requestAnimationFrame(step); }
    requestAnimationFrame(step);
    setTimeout(function () { if (Math.abs(window.scrollY - y) > 4) window.scrollTo(0, y); spy(); }, dur + 90);
  }
  var ADMIN_SECS = ['books', 'closing', 'slotsSec', 'log'];
  var SCREEN_OF = { make: 'make', colIn: 'make', colOut: 'make', admin: 'admin', books: 'admin', closing: 'admin', slotsSec: 'admin', log: 'admin' };
  function showScreen(scr) {
    if (scr === 'admin' && !isPO()) scr = 'make';
    var changed = state.screen !== scr;
    state.screen = scr;
    $('make').hidden = scr !== 'make';
    $('admin').hidden = scr !== 'admin';
    var b = $('adminBtn'), open = scr === 'admin';
    b.textContent = open ? '✕' : '管理'; if (open) b.appendChild(el('span', { class: 'mid', text: ' 管理を閉じる' })); b.title = open ? '管理を閉じて「作る」へ戻る' : '管理（PO だけ）を開く'; b.setAttribute('aria-label', b.title);
    if (changed && scr === 'admin') renderAdmin();
    spy();
  }
  /** 戻るの釦: 次に戻る先が利用ガイドなら「← 利用ガイドに戻る」 */
  function setBack() {
    var b = $('back'), top = state.navStack[state.navStack.length - 1], g = !!(top && top.guideY != null);
    b.disabled = !top; clear(b);
    b.appendChild(document.createTextNode('←'));
    b.appendChild(g ? el('span', { class: 'mid', text: ' 利用ガイドに戻る' }) : el('span', { class: 'mid' }, ' ', el('span', { class: 'long', text: 'ひとつ前に' }), '戻る'));
    b.title = g ? '利用ガイドの元の所へ戻る' : 'ひとつ前に見ていた所へ戻る'; b.setAttribute('aria-label', g ? '利用ガイドに戻る' : 'ひとつ前に戻る');
  }
  /** id の所へ行く。guideY＝利用ガイドから来たときのガイドの位置（戻るでガイドのその位置へ戻る） */
  var spyPin = '';   // 押して行った段（下の方の段は上まで送れない＝自分で送るまで、目次はこの段を指す）
  ['wheel', 'touchstart', 'keydown', 'mousedown'].forEach(function (ev) { window.addEventListener(ev, function () { spyPin = ''; }, { passive: true, capture: true }); });
  function jumpTo(id, guideY) {
    var scr = SCREEN_OF[id]; if (!scr || (scr === 'admin' && !isPO())) return;
    if (id === scr) id = scr === 'make' ? 'colIn' : 'books';   // 画面へ行くときは、その最初の段に着いて光らせる
    state.navStack.push({ screen: state.screen, y: window.scrollY, guideY: guideY == null ? null : guideY }); setBack();
    spyPin = id;
    var moved = scr !== state.screen;
    if (moved) { showScreen(scr); window.scrollTo(0, 0); }
    if (Object.prototype.hasOwnProperty.call(folds, id) && !folds[id]) setFold(id, true);
    var sec = $(id);
    if (id !== scr && sec && !sec.hidden) {
      var bar = document.querySelector('header.top').getBoundingClientRect().bottom;
      var y = Math.max(0, window.scrollY + sec.getBoundingClientRect().top - bar - 12);
      if (moved) window.scrollTo(0, y); else scrollToY(y);
      sec.classList.remove('lit'); void sec.offsetWidth; sec.classList.add('lit');
    } else if (!moved) scrollToY(0);
    spy();
    closeSide();
  }
  document.querySelectorAll('#tree a').forEach(function (a) { a.addEventListener('click', function (e) { e.preventDefault(); jumpTo(a.getAttribute('data-sec')); }); });
  $('adminBtn').addEventListener('click', function () { jumpTo(state.screen === 'admin' ? 'make' : 'admin'); });
  $('back').addEventListener('click', function () {
    if (!state.navStack.length) return;
    var p = state.navStack.pop();
    if (p.guideY != null) { if (p.screen !== state.screen) showScreen(p.screen); window.scrollTo(0, p.y); spy(); openGuide(); $('guideBody').scrollTop = p.guideY; guideSpy(); }
    else if (p.screen !== state.screen) { showScreen(p.screen); window.scrollTo(0, p.y); spy(); } else scrollToY(p.y);
    setBack();
  });
  $('totop').addEventListener('click', function () { if (window.scrollY > 4) { state.navStack.push({ screen: state.screen, y: window.scrollY }); setBack(); } scrollToY(0); });
  /** サイドの木の印: いまの画面に色の面・いま見ている段に「いまここ」 */
  function spy() {
    var bar = document.querySelector('header.top').getBoundingClientRect().bottom + 40;
    var ids = state.screen === 'admin' ? ADMIN_SECS : ['colIn', 'colOut'];
    var secs = ids.map($).filter(function (s) { return s && !s.hidden; });
    var cur = secs.length ? secs[0].id : state.screen;
    secs.forEach(function (s) { if (s.getBoundingClientRect().top <= bar) cur = s.id; });
    if (window.scrollY > 0 && window.innerHeight + window.scrollY >= document.documentElement.scrollHeight - 2) { var vis = secs.filter(function (s) { return s.getBoundingClientRect().top < window.innerHeight; }); if (vis.length) cur = vis[vis.length - 1].id; }
    if (spyPin && secs.some(function (s) { return s.id === spyPin; })) cur = spyPin;
    document.querySelectorAll('#tree a').forEach(function (a) {
      var sec = a.getAttribute('data-sec');
      a.setAttribute('aria-current', sec === cur ? 'true' : 'false');
      a.classList.toggle('in', sec === state.screen);
    });
  }
  var spyRaf = 0;
  window.addEventListener('scroll', function () { if (document.visibilityState === 'hidden') { spy(); return; } if (!spyRaf) spyRaf = requestAnimationFrame(function () { spyRaf = 0; spy(); }); }, { passive: true });
  function closeSide() { $('side').classList.remove('open'); $('menu').setAttribute('aria-expanded', 'false'); }
  $('menu').addEventListener('click', function () { var o = $('side').classList.toggle('open'); this.setAttribute('aria-expanded', o ? 'true' : 'false'); });

  // ---------- 利用ガイド（本文は窓口から・決まったタグだけ残して出す・目次と本文が連動） ----------
  var ALLOW = { SECTION: ['id', 'data-role'], H3: ['id'], H4: [], P: ['class'], UL: ['class'], OL: [], LI: [], DL: ['class'], DT: [], DD: [], STRONG: [], BR: [], FIGURE: ['class'], FIGCAPTION: [], BUTTON: ['type', 'data-go'], SPAN: ['class'], DETAILS: ['class'], SUMMARY: [],
    TABLE: ['class'], THEAD: [], TBODY: [], TR: [], TH: ['scope'], TD: [], DIV: ['class', 'data-bee'],
    svg: ['viewBox', 'role', 'aria-label'], g: ['class'], rect: ['x', 'y', 'width', 'height', 'rx', 'class'], text: ['x', 'y', 'class'], tspan: ['x', 'y', 'dy', 'class'], path: ['d', 'class'], circle: ['cx', 'cy', 'r', 'class'], line: ['x1', 'y1', 'x2', 'y2', 'class'], polygon: ['points', 'class'] };
  var GO = /^(make|colIn|colOut|admin|books|closing|slotsSec|log)$/;
  function sanitizeGuide(html) {
    var doc = new DOMParser().parseFromString('<div>' + String(html || '') + '</div>', 'text/html');
    function clean(node, out) {
      Array.prototype.forEach.call(node.childNodes, function (n) {
        if (n.nodeType === 3) { out.appendChild(document.createTextNode(n.nodeValue)); return; }
        if (n.nodeType !== 1) return;
        var svgNs = n.namespaceURI === 'http://www.w3.org/2000/svg';
        var name = svgNs ? n.localName : n.tagName;
        var allow = ALLOW[name];
        if (!allow) { clean(n, out); return; }
        var e = svgNs ? document.createElementNS('http://www.w3.org/2000/svg', name) : document.createElement(name);
        allow.forEach(function (a) { if (n.hasAttribute(a)) { var v = n.getAttribute(a); if (a === 'data-go' && !GO.test(v)) return; if (a === 'data-bee' && v !== 'pick') return; if (a === 'type' && v !== 'button') return; e.setAttribute(a, v); } });
        clean(n, e); out.appendChild(e);
      });
    }
    var frag = document.createDocumentFragment();
    clean(doc.body.firstChild, frag);
    return frag;
  }
  var lastFocus = null, guideBusy = false, guidePre = null;
  /** 利用ガイドの本文を、ログインの後に先に受け取っておく（開くときに窓口の往復を待たない・本文は役割ごとに窓口が決める） */
  function prefetchGuide() {
    if (guidePre || state.guideLoaded || guideBusy) return;
    guidePre = callGAS('getGuide', {});
    guidePre.catch(function () { /* 開くときに受け取り直す */ });
  }
  function openGuide() {
    lastFocus = document.activeElement;
    $('guideBox').hidden = false; $('guideClose').focus();
    if (state.guideLoaded || guideBusy) return;
    loadGuide();
  }
  async function loadGuide() {
    var body0 = $('guideBody'); clear(body0); guideBusy = true;
    var gw = waitIn(body0, '利用ガイドを読んでいます…'), g0 = performance.now();
    try {
      var d = null, pre = guidePre; guidePre = null;
      if (pre) { try { d = await pre; } catch (_) { d = null; } } // 先に受け取った本文（失敗していたら、いま受け取り直す）
      if (!d) d = await callGAS('getGuide', {});
      var g1 = performance.now(); state.perf.guideRt = Math.round(g1 - g0);
      gw.end();
      var body = $('guideBody'); clear(body); body.appendChild(sanitizeGuide(d.html));
      body.querySelectorAll('[data-bee="pick"]').forEach(function (h) { if (MB && MB.picker) MB.picker(h, { label: '待つ間のハチの絵' }); });
      $('guideTitle').textContent = d.title || '部門損益転記利用ガイド';
      var nav = $('guideNav'); clear(nav);
      body.querySelectorAll('section').forEach(function (s, i) { var h = s.querySelector('h3'); if (!h) return; if (!s.id) s.id = 'g-' + i; nav.appendChild(el('a', { href: '#' + s.id, 'data-g': s.id, text: h.textContent, on: { click: function (e) { e.preventDefault(); guideScroll(s); } } })); });
      body.querySelectorAll('button[data-go]').forEach(function (b) { b.addEventListener('click', function () { var gy = $('guideBody').scrollTop; closeGuide(); jumpTo(b.getAttribute('data-go'), gy); }); });
      body.addEventListener('scroll', guideSpy, { passive: true });
      state.guideLoaded = true; guideSpy();
      state.perf.guideDraw = Math.round(performance.now() - g1);
    } catch (e) {
      gw.end();
      var body2 = $('guideBody'); clear(body2);
      if (MB && retryable(e)) MB.error(body2, { title: '利用ガイドを開けませんでした', text: e.message, retryLabel: 'もう一度', onRetry: function () { loadGuide(); } });
      else body2.appendChild(el('p', { class: 'why', text: e.message }));
    } finally { guideBusy = false; }
  }
  function guideScroll(sec) { var body = $('guideBody'); body.scrollTop = body.scrollTop + sec.getBoundingClientRect().top - body.getBoundingClientRect().top - 8; guideSpy(sec.id); }
  function guideSpy(force) {
    var body = $('guideBody'); var top = body.getBoundingClientRect().top + 30; var cur = typeof force === 'string' ? force : '';
    if (!cur) body.querySelectorAll('section').forEach(function (s) { if (s.getBoundingClientRect().top <= top) cur = s.id; });
    if (!cur) { var f = body.querySelector('section'); cur = f ? f.id : ''; }
    $('guideNav').querySelectorAll('a').forEach(function (a) { a.setAttribute('aria-current', a.getAttribute('data-g') === cur ? 'true' : 'false'); });
  }
  function closeGuide() { $('guideBox').hidden = true; if (lastFocus && lastFocus.focus) lastFocus.focus(); }
  $('guideBtn').addEventListener('click', openGuide);
  $('guideClose').addEventListener('click', closeGuide);
  document.addEventListener('keydown', function (e) { if (e.key === 'Escape' && !$('guideBox').hidden) closeGuide(); });

  // ---------- 新しい版の知らせ（公開の置き場は index.html を最大10分覚える＝ver.js を毎回ちがうアドレスで読んで比べる） ----------
  var touched = false, fromRedirect = /access_token|error=/.test(location.hash);
  ['pointerdown', 'keydown', 'drop'].forEach(function (ev) { document.addEventListener(ev, function () { touched = true; }, { capture: true, passive: true }); });
  function verCheck(atOpen) {
    var s = document.createElement('script');
    s.src = 'ver.js?t=' + Date.now();
    s.onload = s.onerror = function () { s.remove(); };
    window.__bumonVer = function (v) {
      v = String(v || '');
      if (!v || v === APP_BUILD) return;
      var tried = ''; try { tried = sessionStorage.getItem('bumon-ver-tried') || ''; } catch (_) { tried = v; }
      if (atOpen && !touched && !fromRedirect && tried !== v && !state.files.length) { try { sessionStorage.setItem('bumon-ver-tried', v); } catch (_) { return showVer(v); } location.reload(); return; }
      showVer(v);
    };
    document.head.appendChild(s);
  }
  function showVer(v) {
    var bar = $('verBar'); clear(bar);
    bar.appendChild(el('span', { text: '新しい版があります（いま ' + APP_BUILD + ' → 新 ' + v + '）' }));
    bar.appendChild(el('button', { type: 'button', class: 'btn sm', text: '読み直す', on: { click: function () { location.reload(); } } }));
    bar.hidden = false;
  }
  if (!C.dev) {
    verCheck(true);
    document.addEventListener('visibilitychange', function () { if (document.visibilityState === 'visible') verCheck(false); });
    setInterval(function () { if (document.visibilityState === 'visible') verCheck(false); }, 20 * 60 * 1000);
  }

  // ---------- 確かめ用（手元の確認用サーバーだけ・手元の元データ） ----------
  var devReady = false;
  async function devSetup() {
    if (devReady) return; devReady = true;
    var box = $('devBox');
    try {
      var list = await (await fetch('/__dev/inputs', { cache: 'no-store' })).json();
      list.forEach(function (x) { box.appendChild(el('button', { type: 'button', class: 'btn sm', 'data-dev': x.month, text: '確かめ用: ' + mLabel(x.month) + 'の元データ（手元・' + x.files.length + ' 本）', on: { click: function (e) { e.stopPropagation(); devAdd(x.month); } } })); });
      box.hidden = !list.length;
      var dm = /[?&]demo=(\d{4}\.\d{1,2})\b/.exec(location.search);
      if (dm && !state.files.length) devAdd(dm[1]);
    } catch (_) { box.hidden = true; }
  }
  async function devAdd(month) {
    var list = await (await fetch('/__dev/inputs', { cache: 'no-store' })).json();
    var x = list.filter(function (y) { return y.month === month; })[0]; if (!x) return;
    var files = [];
    for (var i = 0; i < x.files.length; i++) { var r = await fetch('/__dev/inputs/' + encodeURIComponent('input_' + month) + '/' + encodeURIComponent(x.files[i]), { cache: 'no-store' }); files.push({ name: x.files[i], u8: new Uint8Array(await r.arrayBuffer()) }); }
    await addFiles(files);
  }

  // ---------- はじめ ----------
  $('build').textContent = '版 ' + APP_BUILD;
  renderAll(); spy();
  if (!C.gasUrl) showLogin('窓口のアドレスがまだ設定されていません（公開の準備の前の画面です）。');
  else resume();
  window.__bumon = { state: state, jumpTo: jumpTo, showScreen: showScreen, addFiles: addFiles, devAdd: devAdd, build: build, answer: answer };
})();
