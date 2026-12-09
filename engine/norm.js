// 名前・番号・数のそろえ方（今のエンジン src\report_engine.py と同じ決まり）。外の部品なし。
//   店名のゆれ・別名・店番の形・Python と同じ丸め（偶数への丸め）・Python の float() と同じ数の読み方。
(function (root) {
  'use strict';

  // 店名のそろえ方の表（別名・字の直し・年度の前から閉めた店・解いた親子店舗。今のエンジンの STORE_ALIAS ほかと同じ中身）。
  //   実在の店の名前なので、ここ（公開の画面）には置かない。窓口（GAS）の Code.gs の STORE_NAMES が正で、ログインした人にだけ渡す（getWorkspace の names）。
  //   画面・手元の道具が setStoreNames で入れる。入れる前は、読む・作るを止める（表が無いまま作ると、店が黙って抜ける）。
  var NAMES = null;
  function setStoreNames(t) {
    var bad = function (what) { var e = new Error('店名のそろえ方の表の形が違います（' + what + '）。'); e.userMessage = e.message; return e; };
    if (!t || typeof t !== 'object' || !t.alias || typeof t.alias !== 'object' || Array.isArray(t.alias)) throw bad('alias');
    ['fix', 'closed', 'dissolved'].forEach(function (k) { if (!Array.isArray(t[k])) throw bad(k); });
    var alias = Object.create(null);
    Object.keys(t.alias).forEach(function (k) { alias[String(k)] = String(t.alias[k]); });
    var fix = t.fix.map(function (p) { if (!Array.isArray(p) || p.length !== 2 || !p[0]) throw bad('fix'); return [String(p[0]), String(p[1])]; });
    NAMES = { alias: alias, fix: fix, closed: t.closed.map(String), dissolved: t.dissolved.map(String) };
  }
  function storeNamesReady() { return !!NAMES; }
  function names() {
    if (NAMES) return NAMES;
    var e = new Error('店名のそろえ方の表を、窓口から受け取れていません。画面を開き直して、もう一度ログインしてください。'); e.userMessage = e.message; throw e;
  }
  function closedNames() { return names().closed.slice(); }
  function dissolvedNames() { return names().dissolved.slice(); }
  // 店名の頭に付く会社・業態の名前（NFKC の後の字）
  var STORE_PREFIX_RE = /^(Aコープ|[Aa]&[Cc][Oo][Oo][Pp]|[Aa]&[Cc]|JAFファーマーズ|JAF|店)/;

  /** Python の str() と同じ字にする（無い＝'None'・pandas の空＝'nan'） */
  function pyStr(v, missing) {
    if (v === null || v === undefined) return missing === undefined ? 'None' : missing;
    if (typeof v === 'number') return Number.isNaN(v) ? 'nan' : String(v);
    if (typeof v === 'boolean') return v ? 'True' : 'False';
    if (typeof v === 'object' && v.formula !== undefined) return '=' + v.formula;
    if (typeof v === 'object' && v.error !== undefined) return v.error;
    return String(v);
  }
  // Python の str.strip() と同じ空白（Unicode の空白）
  function pyStrip(s) { return s.replace(/^[\s\u001c-\u001f\u0085]+|[\s\u001c-\u001f\u0085]+$/g, ''); }

  /** 見出し・部門の名前のそろえ方（nk）: 前後の空白を除き NFKC・空白を除く */
  function nk(v) {
    if (v === null || v === undefined) return '';
    var t = pyStrip(pyStr(v)).normalize('NFKC');
    return t.replace(/ /g, '').replace(/　/g, '').replace(/･/g, '・');
  }
  /** 店名（別の店を同じにしない形）: clean_store_name_master */
  function cleanMaster(v, missing) {
    var t = pyStrip(pyStr(v, missing)).normalize('NFKC');
    t = t.replace(/　/g, '').replace(/ /g, '').replace(/･/g, '・');
    t = t.replace(/薮/g, '藪').replace(/籔/g, '藪');
    var fix = names().fix;
    for (var i = 0; i < fix.length; i++) t = t.split(fix[i][0]).join(fix[i][1]);
    t = t.replace(STORE_PREFIX_RE, '');
    return t.replace(/店/g, '');
  }
  function alias(t) { var a = names().alias; return Object.prototype.hasOwnProperty.call(a, t) ? a[t] : t; }

  /** 店名 → 店番（①②④⑤で書き方が違っても同じ店に寄せる）。nameToCode: Map */
  function StoreResolver(nameToCode) {
    this.exact = new Map(); this.canon = new Map();
    var self = this;
    (nameToCode || new Map()).forEach(function (code, name) {
      var key = cleanMaster(name);
      if (!key || code === null || code === undefined || code === '') return;
      if (!self.exact.has(key)) self.exact.set(key, String(code));
      var c = alias(key);
      if (!self.canon.has(c)) self.canon.set(c, new Set());
      self.canon.get(c).add(String(code));
    });
  }
  StoreResolver.prototype.empty = function () { return this.exact.size === 0; };
  StoreResolver.prototype.resolve = function (raw) {
    if (raw === null || raw === undefined) return null;
    var key = cleanMaster(raw);
    if (!key) return null;
    if (this.exact.has(key)) return this.exact.get(key);
    var c = alias(key);
    if (this.exact.has(c)) return this.exact.get(c);
    var codes = this.canon.get(c);
    if (codes && codes.size === 1) return codes.values().next().value;
    return null;
  };

  /** 番号の数字だけ（normalize_digits_code） */
  function digits(v) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'number') {
      if (Number.isNaN(v)) return '';
      if (Number.isInteger(v)) return BigInt(v).toString();
    }
    var t = pyStrip(pyStr(v));
    if (/^\d+\.0$/.test(t)) t = t.slice(0, -2);
    return t.replace(/\D/g, '');
  }
  /** 店番（先頭の 0 を除く）: normalize_store_code。無ければ null */
  function storeCode(v) { var d = digits(v); return d ? BigInt(d).toString() : null; }

  /** Python の float(文字) と同じ読み方。読めなければ null */
  function pyFloat(s) {
    var t = pyStrip(String(s)).replace(/_/g, '');
    if (/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(t)) return Number(t);
    return null;
  }
  /** セルの値 → 数（_to_float）。式・読めない字は 0 */
  function toFloat(v) {
    if (v === null || v === undefined) return 0;
    if (typeof v === 'number') return v;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (typeof v === 'object') return 0; // 式・エラー
    var f = pyFloat(v);
    return f === null ? 0 : f;
  }
  /** pandas の to_numeric（カンマを除いて）→ 読めなければ 0 */
  function amount(v) {
    if (v === null || v === undefined) return 0;
    if (typeof v === 'number') return Number.isNaN(v) ? 0 : v;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (typeof v === 'object') return 0;
    var f = pyFloat(String(v).replace(/,/g, ''));
    return f === null ? 0 : f;
  }

  /** Python の round(x, d) と同じ（ちょうど半分は偶数へ・2進の正確な値で判定） */
  function pyRound(x, d) {
    if (typeof x !== 'number' || !isFinite(x) || x === 0) return x;
    var neg = x < 0, a = neg ? -x : x;
    var full = a.toFixed(Math.min(100, d + 90));
    var p = full.indexOf('.');
    var n = BigInt(full.slice(0, p) + full.slice(p + 1, p + 1 + d));
    var tail = full.slice(p + 1 + d);
    var first = tail.charCodeAt(0) - 48;
    var restZero = /^0*$/.test(tail.slice(1));
    if (first > 5 || (first === 5 && (!restZero || n % 2n === 1n))) n += 1n;
    var s = n.toString();
    if (d > 0) { s = s.padStart(d + 1, '0'); s = s.slice(0, s.length - d) + '.' + s.slice(s.length - d); }
    var out = Number(s);
    return neg ? -out : out;
  }

  var api = { setStoreNames: setStoreNames, storeNamesReady: storeNamesReady, closedNames: closedNames, dissolvedNames: dissolvedNames, pyStr: pyStr, nk: nk, cleanMaster: cleanMaster, alias: alias, StoreResolver: StoreResolver, digits: digits, storeCode: storeCode, pyFloat: pyFloat, toFloat: toFloat, amount: amount, pyRound: pyRound };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.BumonNorm = api;
})(typeof window !== 'undefined' ? window : globalThis);
