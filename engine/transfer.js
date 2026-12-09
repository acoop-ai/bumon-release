// 月の検討表を作る本体: 前の月の検討表（土台）＋元データ4本 → その月の検討表（単月・累計の2枚を足した本）。外の部品なし。
//   計算の決まりは今のエンジン（BumonSoneki_Eel_Dev\src\report_engine.py の run_build）と同じ。同じ土台・同じ元データで同じ値になる。
//   違い: 式の答えもこちらで入れる（確認の画面で見えるように）・開いたときに出すシートを今の月にする・今の月だけタブに色を残す。
//   信頼境界: 土台は窓口（GAS）が渡す本・元データは担当が基幹から書き出したファイル。どちらもブラウザの中だけで扱う。
(function (root) {
  'use strict';
  var isNode = typeof module !== 'undefined' && module.exports;
  var X = isNode ? require('./xlsx.js') : root.YakuinXlsx;
  var N = isNode ? require('./norm.js') : root.BumonNorm;
  var B = isNode ? require('./book.js') : root.BumonBook;
  var nk = N.nk;

  // 年度の前から閉めた店（単月・累計とも 0）・2026 年度に解いた親子店舗は、店名のそろえ方の表（窓口が渡す）の closed・dissolved
  var EXPLICIT_DEPTS = ['農産', '畜産', '水産', '惣菜', '日配', 'グロ'];
  var KEEP_COLS = { 1: 1, 3: 1, 5: 1, 7: 1 };   // A エリア・C 店名・E ラベル・G 部門
  var COL = { B: 2, C: 3, D: 4, G: 7, H: 8, I: 9, J: 10, K: 11, L: 12, M: 13, N: 14, O: 15, P: 16, Q: 17, S: 19, T: 20, U: 21, V: 22, W: 23, X: 24, Y: 25, Z: 26, AA: 27, AB: 28, AC: 29, AD: 30, AE: 31, AF: 32 };
  var SINGLE_COLS = [8, 9, 11, 12, 15, 16, 17, 19, 20, 21, 22, 28, 29, 30];
  var DATA_COLS = []; for (var dc = 8; dc <= 32; dc++) if (dc !== 26) DATA_COLS.push(dc); // H..AF（Z を除く）

  function fail(msg) { return X.fail(msg); }
  function key(code, dept) { return code + '\t' + dept; }
  function unkey(k) { var i = k.indexOf('\t'); return [k.slice(0, i), k.slice(i + 1)]; }
  function r3(x) { return N.pyRound(x, 3); }
  function sum(list) { var t = 0; for (var i = 0; i < list.length; i++) t += list[i]; return t; }

  // ── 月の名前 ──
  function parseSheet(s) { var m = /^(\d{4})\.(\d+)$/.exec(s); return m ? { y: Number(m[1]), m: Number(m[2]) } : null; }
  function sheetVal(s) { var p = parseSheet(s); return p ? p.y * 12 + p.m : 0; }
  function fiscalYear(s) { var p = parseSheet(s); return p ? (p.m >= 4 ? p.y : p.y - 1) : 0; }
  function prevSheet(s) { var p = parseSheet(s); return p.m === 1 ? (p.y - 1) + '.12' : p.y + '.' + (p.m - 1); }
  function reiwa(s, suffix) { var p = parseSheet(s); return '令和' + (p.y - 2018) + '年' + p.m + '月度' + (suffix || ''); }
  function bakeryHidden(s) { var p = parseSheet(s); return p.y > 2026 || (p.y === 2026 && p.m >= 4); }

  // ── pandas の groupby().sum() と同じ足し方（補正つきの足し算） ──
  function GroupSum(fields) { this.fields = fields; this.map = new Map(); }
  GroupSum.prototype.add = function (k, rec) {
    var g = this.map.get(k);
    if (!g) { g = { s: {}, c: {} }; this.fields.forEach(function (f) { g.s[f] = 0; g.c[f] = 0; }); this.map.set(k, g); }
    this.fields.forEach(function (f) {
      var v = rec[f];
      if (typeof v !== 'number' || Number.isNaN(v)) return;
      var y = v - g.c[f]; var t = g.s[f] + y;
      g.c[f] = t - g.s[f] - y; if (Number.isNaN(g.c[f])) g.c[f] = 0;
      g.s[f] = t;
    });
  };
  /** 鍵（店番, 部門）の順に並べて返す（pandas と同じ並び） */
  GroupSum.prototype.sorted = function () {
    var keys = Array.from(this.map.keys()).sort(function (a, b) {
      var x = unkey(a), y = unkey(b);
      return x[0] < y[0] ? -1 : x[0] > y[0] ? 1 : (x[1] < y[1] ? -1 : x[1] > y[1] ? 1 : 0);
    });
    var self = this;
    return keys.map(function (k) { return [k, self.map.get(k).s]; });
  };

  /** 決まっていない部門の名前で止めるときの文（②④⑤で同じ形）。黙って落とす・他共通へ入れると、部門の数が違って出るため */
  function unknownLines(file, unknown, amountText, what) {
    var lines = Array.from(unknown.keys()).sort().map(function (c) { var u = unknown.get(c); return '  ・「' + c + '」' + u.n + '行・' + amountText(u); });
    return file + ' に、どの部門へ入れるか決まっていない名前があります:\n' + lines.join('\n') + '\nこのまま作ると、この分の' + what + 'が正しい部門に入らないため止めました。開発側へ連絡してください。';
  }

  // ── ② 売上 ──
  function buildSales(sales) {
    // どの部門にも入らない分類に金額があれば止める（黙って落とすと他共通・合計が少なく出る）
    var unknown = new Map();
    sales.rows.forEach(function (r) {
      if (r.code === null || r.dept !== '' || !r.cat2 || r.cat2 === 'nan') return;
      if (Math.abs(r.sales) + Math.abs(r.gp) + Math.abs(r.waste) + Math.abs(r.discount) <= 0) return;
      var u = unknown.get(r.cat2) || { n: 0, sales: 0 }; u.n++; u.sales += r.sales; unknown.set(r.cat2, u);
    });
    if (unknown.size) throw fail(unknownLines('売上データ(②) ' + sales.name, unknown, function (u) { return '売上 ' + N.pyRound(u.sales / 1000, 0).toLocaleString('ja-JP') + '千円'; }, '売上'));
    var g = new GroupSum(['sales', 'gp', 'waste', 'discount']);
    sales.rows.forEach(function (r) { if (r.code !== null && r.dept !== '') g.add(key(r.code, r.dept), r); });
    var map = new Map();
    g.sorted().forEach(function (e) { map.set(e[0], { sales: e[1].sales / 1000, gross_profit: e[1].gp / 1000, waste: e[1].waste / 1000, discount: e[1].discount / 1000 }); });

    // 店の一覧（店番 ↔ 店名）。同じ店番に別の店名があれば止める
    var seen = new Set(); var pairs = [];
    sales.rows.forEach(function (r) {
      if (r.code === null || r.name === '') return;
      var k = key(r.code, r.name); if (seen.has(k)) return; seen.add(k); pairs.push([r.code, r.name]);
    });
    if (!pairs.length) throw fail('売上データ(②) ' + sales.name + ' から店の一覧を作れませんでした。');
    var names = new Map(); pairs.forEach(function (p) { (names.get(p[0]) || names.set(p[0], new Set()).get(p[0])).add(p[1]); });
    var bad = []; names.forEach(function (s, c) { if (s.size > 1) bad.push(c + ':' + s.size + '件'); });
    if (bad.length) throw fail('売上データ(②) の店番に、別の店名が付いています（' + bad.slice(0, 10).join(', ') + '）。');
    var codeToName = new Map(), nameToCode = new Map();
    pairs.forEach(function (p) { if (!codeToName.has(p[0])) codeToName.set(p[0], p[1]); if (!nameToCode.has(p[1])) nameToCode.set(p[1], p[0]); });
    return { map: map, codeToName: codeToName, nameToCode: nameToCode };
  }

  // ── ④ 人件費 ──
  function buildPersonnel(personnel, nameToCode) {
    var resolver = new N.StoreResolver(nameToCode);
    var map = new Map(); var skipped = []; var unknown = new Map();
    personnel.stores.forEach(function (st) {
      var code = resolver.resolve(st.name);
      if (!code) { if (st.name !== null && st.name !== '' && skipped.indexOf(String(st.name)) < 0) skipped.push(String(st.name)); return; } // 検討表に無い店（卸・本部・食材センターなど）
      (st.unknown || []).forEach(function (u) { var x = unknown.get(u.dept) || { n: 0, amount: 0 }; x.n++; x.amount += u.amount; unknown.set(u.dept, x); });
      var explicit = 0; EXPLICIT_DEPTS.forEach(function (d) { explicit += st.dept.has(d) ? st.dept.get(d) : 0; });
      var totalExcl = (st.total2 !== null ? st.total2 : explicit + st.bunrui2) - st.bunrui2;
      var other = totalExcl - explicit;
      st.dept.forEach(function (v, d) { var k = key(code, d); map.set(k, (map.has(k) ? map.get(k) : 0) + v / 1000); });
      if (Math.abs(other) > 1e-6) { var k2 = key(code, '他共通'); map.set(k2, (map.has(k2) ? map.get(k2) : 0) + other / 1000); }
    });
    if (unknown.size) throw fail(unknownLines('人件費(④) ' + personnel.name, unknown, function (x) { return N.pyRound(x.amount / 1000, 0).toLocaleString('ja-JP') + '千円'; }, '人件費'));
    return { map: map, skipped: skipped };
  }

  // ── ⑤ 労働時間 ──
  function buildLabor(labor, nameToCode) {
    var resolver = new N.StoreResolver(nameToCode);
    var map = new Map(); var skipped = new Set();
    if (resolver.empty()) return { map: map, skipped: [] };
    var g = new GroupSum(['emp', 'ot', 'part']); var unknown = new Map();
    labor.rows.forEach(function (r) {
      var code = resolver.resolve(r.store);
      if (!code) { skipped.add(r.store); return; } // 検討表の外の店（別事業部・本部など）
      if (!r.dept) { // 決まっていない部門の名前（黙って落とさない）
        var h = r.emp + r.ot + r.part; if (h === 0) return;
        var x = unknown.get(r.deptName) || { n: 0, hours: 0 }; x.n++; x.hours += h; unknown.set(r.deptName, x); return;
      }
      g.add(key(code, r.dept), r);
    });
    if (unknown.size) throw fail(unknownLines('労働時間(⑤) ' + labor.name, unknown, function (x) { return N.pyRound(x.hours, 1).toLocaleString('ja-JP') + '時間'; }, '時間'));
    g.sorted().forEach(function (e) { map.set(e[0], { emp: e[1].emp, ot: e[1].ot, part: e[1].part }); });
    return { map: map, skipped: Array.from(skipped) };
  }

  // ── ③ 部門別集計表（貼付1）→ 店ごとの費用 ──
  function amountK(v) {
    if (v === undefined || v === null) return 0;
    var s = String(v).replace(/,/g, '').trim();
    if (s === '') return 0;
    var f = N.pyFloat(s);
    return f === null ? 0 : f / 1000;
  }
  function buildCost(cost, slots) {
    var out = new Map(); var skipped = [];
    if (!slots || !slots.length || !cost.rows.length) return { map: out, skipped: skipped };
    var starts = [];
    cost.rows.forEach(function (r, i) { if (r.code === '811000' && r.name === nk('店舗売上高')) starts.push(i); });
    if (!starts.length) cost.rows.forEach(function (r, i) { if (r.code === '811000') starts.push(i); });
    if (!starts.length) throw fail('部門別集計表(③) ' + cost.name + ' に、店舗売上高（811000）の行がありません。');
    var blocks = starts.map(function (st, b) {
      var end = b + 1 < starts.length ? starts[b + 1] : cost.rows.length; var m = new Map();
      for (var p = st; p < end; p++) { var c = cost.rows[p].code; if (c && !m.has(c)) m.set(c, p); }
      return m;
    });
    slots.forEach(function (s) {
      var code = String(s.store_code), b = Number(s.block), slot = Number(s.slot);
      if (b < 0 || b >= starts.length) { skipped.push(code); return; }
      var col = 3 + slot * 2;
      if (col >= cost.width) { skipped.push(code); return; }
      if (amountK(cost.rows[starts[b]].cells[col]) === 0) return; // 空きの枠
      var cm = blocks[b];
      var get = function (c) { return cm.has(c) ? amountK(cost.rows[cm.get(c)].cells[col]) : 0; };
      var insB = get('835200') + get('835400');
      var vals = {
        other_income: r3(get('813500') + get('813550') + get('813600')),
        gross_total: r3(get('9909616')),
        sales_alloc: r3(get('831000')),
        ga_a: r3(get('833000') + get('834000') + insB),
        ga_b: r3(get('835000') - insB),
        depr_alloc: r3(get('836000'))
      };
      if (out.has(code)) { var o = out.get(code); Object.keys(vals).forEach(function (k) { o[k] = r3(o[k] + vals[k]); }); }
      else out.set(code, vals);
    });
    return { map: out, skipped: skipped };
  }

  // ── シートを読む・書く（openpyxl で開いたときと同じ見え方: 式のセルは「式」） ──
  function SheetIO(wb, name) {
    this.wb = wb; this.name = name; this.md = wb.model(name);
    this.cells = new Map(); this.maxRow = 0; this.maxCol = 0;
    var self = this;
    this.md.rows.forEach(function (row) {
      row.cells.forEach(function (c) {
        self.cells.set(row.r * 20000 + c.c, c);
        if (row.r > self.maxRow) self.maxRow = row.r;
        if (c.c > self.maxCol) self.maxCol = c.c;
      });
    });
  }
  SheetIO.prototype.cell = function (r, c) { return this.cells.get(r * 20000 + c) || null; };
  SheetIO.prototype.isF = function (r, c) { var x = this.cell(r, c); return !!x && x.f !== null; };
  /** openpyxl（式のまま開く）と同じ値: 式 → { formula } */
  SheetIO.prototype.py = function (r, c) {
    var x = this.cell(r, c); if (!x) return null;
    if (x.f !== null) return { formula: x.f };
    return this.wb.valueOf(x);
  };
  /** 式の答え（data_only で開いたときと同じ値） */
  SheetIO.prototype.cached = function (r, c) { var x = this.cell(r, c); return x ? this.wb.valueOf(x) : null; };
  SheetIO.prototype.num = function (r, c) { return N.toFloat(this.py(r, c)); };
  SheetIO.prototype.track = function (cell, r) { this.cells.set(r * 20000 + cell.c, cell); if (r > this.maxRow) this.maxRow = r; if (cell.c > this.maxCol) this.maxCol = cell.c; return cell; };
  /** 値を書く（null＝空にする。書式はそのまま。式のセルにも書く＝今のエンジンと同じ） */
  SheetIO.prototype.put = function (r, c, v) {
    var ref = X.colName(c) + r;
    if (v === null || v === undefined) { if (this.cell(r, c)) this.md.set(ref, { kind: 'blank' }); return; }
    if (typeof v === 'number') { this.track(this.md.set(ref, { kind: 'num', value: v }), r); return; }
    this.track(this.md.set(ref, { kind: 'str', sstIndex: this.wb.addString(String(v)) }), r);
  };
  SheetIO.prototype.putFormula = function (r, c, f) {
    var cell = this.track(this.md.set(X.colName(c) + r, { kind: 'blank' }), r);
    cell.f = f; cell.fAttrs = ''; cell.t = undefined; cell.v = null; cell.dirty = true;
  };
  SheetIO.prototype.hideRow = function (r) {
    var row = this.md.byRow.get(r); if (!row) return false;
    if (/\bhidden="(1|true)"/.test(row.attrs)) return false;
    row.attrs = row.attrs.replace(/\s+hidden="[^"]*"/, '') + ' hidden="1"'; row.dirty = true; return true;
  };
  SheetIO.prototype.showRow = function (r) {
    var row = this.md.byRow.get(r); if (!row || !/\bhidden="(1|true)"/.test(row.attrs)) return false;
    row.attrs = row.attrs.replace(/\s+hidden="[^"]*"/, ''); row.dirty = true; return true;
  };
  SheetIO.prototype.code = function (r) { return N.storeCode(this.py(r, COL.B)); };
  SheetIO.prototype.dept = function (r) { return nk(this.py(r, COL.G)); };

  // ── シートの下ごしらえ（今のエンジンと同じ順） ──
  function fixAreaFormulas(ws) {
    var n = 0;
    for (var r = 1; r <= ws.maxRow; r++) {
      var c3 = ws.py(r, COL.C);
      if (c3 === null || c3 === '' || c3 === 0 || N.pyStr(c3).indexOf('エリア計') < 0) continue;
      var k = ws.cell(r, COL.K), l = ws.cell(r, COL.L);
      if (k && k.f !== null && !(l && l.f !== null)) { ws.putFormula(r, COL.L, k.f.replace(/K(\d+)/g, 'L$1')); n++; }
    }
    return n;
  }
  function clearRowExceptKeep(ws, r) {
    var row = ws.md.byRow.get(r); if (!row) return;
    row.cells.slice().forEach(function (c) { if (!KEEP_COLS[c.c]) ws.put(r, c.c, null); });
  }
  function hideBakeryRows(ws) {
    var n = 0;
    for (var r = 6; r <= ws.maxRow; r++) {
      if (ws.dept(r) !== 'ベーカリー') continue;
      clearRowExceptKeep(ws, r); ws.hideRow(r); n++;
    }
    return n;
  }
  function blankDissolvedRows(ws) {
    var n = 0, dissolved = N.dissolvedNames();
    for (var r = 6; r <= ws.maxRow; r++) {
      if (dissolved.indexOf(nk(ws.py(r, COL.C))) < 0 || nk(ws.py(r, 5)) !== '親子店舗') continue;
      clearRowExceptKeep(ws, r); n++;
    }
    return n;
  }
  /** 店名から店番を引き直して B 列を直す（②の店の一覧が正） */
  function applyStoreMaster(ws, nameToCode) {
    var out = []; var resolver = new N.StoreResolver(nameToCode);
    for (var r = 6; r <= ws.maxRow; r++) {
      var dept = ws.dept(r); if (!dept) continue;
      var raw = ws.py(r, COL.C);
      if (!N.cleanMaster(raw)) continue;
      var nc = resolver.resolve(raw); if (!nc) continue;
      var oc = ws.code(r);
      if (oc !== nc) { ws.put(r, COL.B, Number(nc)); out.push({ sheet: ws.name, row: r, store_name: raw === null ? '' : N.pyStr(raw), old_code: oc || '', new_code: nc, dept: dept }); }
    }
    return out;
  }
  function rowIndex(ws) {
    var rows = new Map(), totals = new Map(), block = [];
    for (var r = 6; r <= ws.maxRow; r++) {
      var code = ws.code(r), dept = ws.dept(r);
      if (!code || !dept) continue;
      block.push(r);
      if (dept === '合計') totals.set(code, r); else rows.set(key(code, dept), r);
    }
    return { rows: rows, totals: totals, block: block };
  }
  function clearCells(ws, rowList, cols) {
    rowList.forEach(function (r) { cols.forEach(function (c) { if (!ws.isF(r, c)) ws.put(r, c, null); }); });
  }
  function closedCodes(ws) {
    var out = new Set();
    var closed = N.closedNames();
    for (var r = 6; r <= ws.maxRow; r++) { var code = ws.code(r); if (code && closed.indexOf(N.cleanMaster(ws.py(r, COL.C))) >= 0) out.add(code); }
    return out;
  }
  function zeroOutClosed(ws, idx, codes) {
    if (!codes.size) return;
    var list = [];
    idx.rows.forEach(function (r, k) { if (codes.has(unkey(k)[0])) list.push(r); });
    idx.totals.forEach(function (r, code) { if (codes.has(code)) list.push(r); });
    clearCells(ws, list, DATA_COLS);
  }
  /** 単月の面積の配分（Z）: 閉店の店は空ける（一般管理費B の割り振りから外す。管理課が本で手で空けている所・今の exe は空けない・2026-12-09 PO）。
   *  閉店でない店で単月の Z が空なら、累計の同じ行の Z に戻す（前の月に閉店で空けた店が、続けるに戻ったとき）。累計の Z は変えない */
  function areaForSingle(ws, idx, wy, iy, closed) {
    var cleared = new Set(), restored = new Set();
    function one(r, ry, code) {
      if (ws.isF(r, COL.Z)) return;
      var z = N.toFloat(ws.py(r, COL.Z));
      if (closed.has(code)) { if (z !== 0 && isFinite(z)) { ws.put(r, COL.Z, null); cleared.add(code); } return; }
      if (z !== 0 && isFinite(z)) return;
      if (!ry || wy.isF(ry, COL.Z)) return;
      var zy = N.toFloat(wy.py(ry, COL.Z));
      if (zy !== 0 && isFinite(zy)) { ws.put(r, COL.Z, zy); restored.add(code); }
    }
    idx.rows.forEach(function (r, k) { one(r, iy.rows.get(k), unkey(k)[0]); });
    idx.totals.forEach(function (r, code) { one(r, iy.totals.get(code), code); });
    return { cleared: Array.from(cleared), restored: Array.from(restored) };
  }

  // ── 閉店の店の累計: いつまでの累計かを、店名のセル（C）のコメントで示す（親子店舗は表の上の注記）。2026-12-09 PO「⚠などのマークでホバーしてコメントが出れば十分」・印刷には出なくてよい ──
  //   閉店と答えた月から、閉店のあいだは次の月へ引き継ぐ（前の月の累計のコメントから始めの月を読む）。続けるに戻した・売上が戻った・累計に出さない店は付けない。
  var CLOSED_NOTE_RE = /^(\d{4})年(\d{1,2})月から閉店/;
  function closedNoteText(start, target) {
    var t = parseSheet(target), fy = t.m >= 4 ? t.y : t.y - 1;
    var head = start.y + '年' + start.m + '月から閉店。';
    if (start.y * 12 + start.m <= fy * 12 + 4) return head + 'この年度の累計は残った費用だけ';
    return head + '累計は' + (start.m === 1 ? 12 : start.m - 1) + '月までの営業と、' + start.m + '月からの残った費用';
  }
  /** 店ごとの最初の行（店名のセル C にコメントを付ける行） */
  function firstRows(ws) { var m = new Map(); for (var r = 6; r <= ws.maxRow; r++) { var code = ws.code(r); if (code && ws.dept(r) && !m.has(code)) m.set(code, r); } return m; }
  function isHiddenRow(ws, r) { var row = ws.md.byRow.get(r); return !!row && /\bhidden="(1|true)"/.test(row.attrs); }
  function closedNotes(wb, wy, target, closed, hardClosed, answers, salesMap) {
    var prevName = prevSheet(target) + '累計', prevStart = new Map();
    if (wb.has(prevName)) {
      var pc = wb.comments(prevName);
      if (pc.size) firstRows(new SheetIO(wb, prevName)).forEach(function (r, code) { var m = CLOSED_NOTE_RE.exec(pc.get('C' + r) || ''); if (m) prevStart.set(code, { y: Number(m[1]), m: Number(m[2]) }); });
    }
    var selling = new Set(); salesMap.forEach(function (v, k) { if (v.sales) selling.add(unkey(k)[0]); });
    var p = parseSheet(target), list = [], codes = [], since = {};
    firstRows(wy).forEach(function (r, code) {
      if (isHiddenRow(wy, r)) return;
      var start = prevStart.get(code) || null;
      if (closed.has(code)) { if (!start) { if (hardClosed.has(code)) return; start = { y: p.y, m: p.m }; } else since[code] = start.y + '.' + start.m; } // 店の一覧で閉店の店は、始めの月が分からないので付けない
      else if (!start || answers[code] === false || selling.has(code)) return;
      list.push({ ref: 'C' + r, text: closedNoteText(start, target) }); codes.push(code);
    });
    return { list: list, codes: codes, since: since }; // since: 前の月より前から閉店の店（店番 → 始めの月 'YYYY.M'）＝画面で「閉店処理済み」
  }

  // ── 表に出す店（2026-12-09 PO）: データの無い店は行を隠す（消さない＝式と合計が崩れず、データが戻れば出す） ──
  //   単月＝その月にデータ（売上・費用・人件費・時間）が無い店／累計＝4月からデータが無い店。
  //   親子店舗＝データのある店が2店そろう月だけ単月に出す。そろわなくなった月から、累計は前の月末の数字で止めて、表の上（H3）に注記。
  //   親子店舗の名前は、年度の初め（4月）にだけ、データの無い店の字を抜いて直す。
  var OYAKO = '親子店舗';
  var NOTE_ROW = 3, NOTE_COL = 8; // H3＝表の上の空いた行・固定した列（A〜G）のすぐ右（1〜5 行目は送っても残る・開いた位置で見え、右の空いたセルへはみ出して読める。固定した列の中は画面の表ではみ出せない）
  function noteText(wy) { var v = wy.py(NOTE_ROW, NOTE_COL); return typeof v === 'string' ? v : ''; }
  function hasValue(ws, r) {
    for (var i = 0; i < SINGLE_COLS.length; i++) {
      var x = ws.cell(r, SINGLE_COLS[i]); if (!x || x.f !== null) continue; // 値を入れる列だけ（式の古い答えは見ない）
      var v = N.toFloat(ws.wb.valueOf(x)); if (v !== 0 && isFinite(v)) return true;
    }
    return false;
  }
  function storeBlocks(ws) {
    var m = new Map();
    for (var r = 6; r <= ws.maxRow; r++) { var code = ws.code(r), dept = ws.dept(r); if (!code || !dept) continue; if (!m.has(code)) m.set(code, []); m.get(code).push(r); }
    return m;
  }
  function nameAt(ws, r) { var v = ws.py(r, COL.C); return v === null || typeof v === 'object' ? '' : N.pyStr(v, '').trim(); }
  /** データの無い店を隠し、データのある店は出す（ベーカリーの行は隠したまま）→ { active: 店番 → データがあるか, hidden: [店名] } */
  function showStores(ws, keepBakeryHidden) {
    var active = new Map(), hidden = [];
    storeBlocks(ws).forEach(function (rows, code) {
      var on = rows.some(function (r) { return hasValue(ws, r); });
      active.set(code, on);
      rows.forEach(function (r) { if (!on) ws.hideRow(r); else if (!(keepBakeryHidden && ws.dept(r) === 'ベーカリー')) ws.showRow(r); });
      if (!on) hidden.push(nameAt(ws, rows[0]) || code);
    });
    return { active: active, hidden: hidden };
  }
  /** 親子店舗の欄: 名前・行・足している店（式が指す行の店）・式が生きているか（止めた欄は値だけ） */
  function oyakoBlocks(ws) {
    var out = [], cur = null;
    for (var r = 6; r <= ws.maxRow; r++) {
      if (nk(ws.py(r, 5)) !== OYAKO || !ws.dept(r)) { cur = null; continue; }
      var name = nameAt(ws, r);
      if (!cur || cur.name !== name) { cur = { name: name, rows: [], members: [], live: false }; out.push(cur); }
      cur.rows.push(r);
    }
    out.forEach(function (b) {
      var seen = {};
      b.rows.forEach(function (r) {
        var row = ws.md.byRow.get(r); if (!row) return;
        row.cells.forEach(function (c) {
          if (c.f === null || c.c < COL.D || c.c > COL.AF) return;
          b.live = true;
          var re = /\$?[A-Z]{1,3}\$?(\d+)/g, m;
          while ((m = re.exec(c.f))) {
            var rr = Number(m[1]); if (b.rows.indexOf(rr) >= 0) continue;
            var code = ws.code(rr); if (!code || seen[code]) continue;
            seen[code] = 1; b.members.push({ code: code, name: nameAt(ws, rr) });
          }
        });
      });
    });
    return out;
  }
  function activeCount(b, active) { return b.members.filter(function (m) { return active.get(m.code); }).length; }
  /** 単月: データのある店が2店そろう親子店舗だけ出す → 名前 → 出すか */
  function showOyakoSingle(ws, active) {
    var out = {}, off = [];
    oyakoBlocks(ws).forEach(function (b) {
      var on = b.live && activeCount(b, active) >= 2;
      b.rows.forEach(function (r) { if (on) ws.showRow(r); else ws.hideRow(r); });
      out[b.name] = on; if (!on) off.push(b.name);
    });
    return { on: out, off: off };
  }
  /** 累計の親子店舗を前の月末の数字で止める（写した前の月の累計の答えを値にする）・注記を表の上（H3）に足す */
  function freezeOyako(wy, b, target) {
    b.rows.forEach(function (r) {
      var row = wy.md.byRow.get(r); if (!row) return;
      row.cells.slice().forEach(function (c) {
        if (c.f === null || c.c < COL.D || c.c > COL.AF) return;
        var v = wy.wb.valueOf(c);
        wy.put(r, c.c, typeof v === 'number' && isFinite(v) ? v : null);
      });
    });
    var p = parseSheet(target), pm = p.m === 1 ? 12 : p.m - 1, cur = noteText(wy);
    var add = '※' + b.name + 'は' + p.m + '月から単月なし。累計は' + pm + '月末の数字';
    if (cur && cur.charAt(0) !== '※') return; // 人が書いた字には足さない（知らせには出る）
    putNote(wy, cur ? cur + '　' + add : add);
  }
  function putNote(wy, text) {
    wy.put(NOTE_ROW, NOTE_COL, text);
    var cell = wy.cell(NOTE_ROW, NOTE_COL), row = wy.md.byRow.get(NOTE_ROW);
    if (text !== null && cell) { var rs = /\bs="(\d+)"/.exec(row ? row.attrs : ''); cell.s = rs ? rs[1] : '0'; } // 行の書式（縮小しない）にする。元の書式が「セルに合わせて縮小」だと、字が読めないほど小さくなる
  }
  /** 累計: 単月で出さなくなった月に止める・止めた欄は年度の初めに空けて隠す・ほかは2店にデータがあれば出す */
  function showOyakoYtd(wy, single, active, target, isApril) {
    var frozen = [], cleared = [], off = [];
    oyakoBlocks(wy).forEach(function (b) {
      if (!b.live) { // 止めた欄（値だけ）
        if (isApril) { b.rows.forEach(function (r) { clearRowExceptKeep(wy, r); wy.hideRow(r); }); cleared.push(b.name); return; }
        var any = b.rows.some(function (r) { return hasValue(wy, r); });
        b.rows.forEach(function (r) { if (any) wy.showRow(r); else wy.hideRow(r); });
        if (!any) off.push(b.name);
        return;
      }
      var n = activeCount(b, active);
      if (!isApril && single[b.name] === false && n >= 2) { freezeOyako(wy, b, target); b.rows.forEach(function (r) { wy.showRow(r); }); frozen.push(b.name); return; }
      b.rows.forEach(function (r) { if (n >= 2) wy.showRow(r); else wy.hideRow(r); });
      if (n < 2) off.push(b.name);
    });
    if (cleared.length && noteText(wy).charAt(0) === '※') putNote(wy, null); // 年度の初め: 止めた欄の注記も外す
    return { frozen: frozen, cleared: cleared, off: off };
  }
  /** 親子店舗の新しい名前: 名前の字を、足している店の頭の字に当て、データの無い店の字（と、どの店にも当たらない字）を抜く。当たらない店があれば変えない */
  function oyakoName(name, members, isOn) {
    var own = []; for (var i = 0; i < name.length; i++) own.push(null);
    var ok = members.every(function (m) {
      for (var len = Math.min(m.name.length, name.length); len >= 1; len--) {
        var pre = m.name.slice(0, len), from = 0, at;
        while ((at = name.indexOf(pre, from)) >= 0) {
          var free = true; for (var j = at; j < at + len; j++) if (own[j] !== null) free = false;
          if (free) { for (var k2 = at; k2 < at + len; k2++) own[k2] = m.code; return true; }
          from = at + 1;
        }
      }
      return false;
    });
    if (!ok) return name;
    var out = ''; for (var q = 0; q < name.length; q++) if (own[q] !== null && isOn(own[q])) out += name[q];
    return out || name;
  }
  /** 前に作った月のシートにも同じ決まりで出す・隠す（土台を作り直すとき用。値も式も変えない）→ { hidden, oyakoOff } */
  function tidyPast(wb, name) {
    var ws = new SheetIO(wb, name), keep = bakeryHidden(name.replace(/累計$/, ''));
    var vis = showStores(ws, keep), off = [];
    oyakoBlocks(ws).forEach(function (b) {
      var on = (!b.live && b.rows.some(function (r) { return hasValue(ws, r); })) || (b.live && activeCount(b, vis.active) >= 2);
      b.rows.forEach(function (r) { if (on) ws.showRow(r); else ws.hideRow(r); });
      if (!on) off.push(b.name);
    });
    return { hidden: vis.hidden, oyakoOff: off };
  }
  /** 年度の初め（4月）: 単月で出す親子店舗の名前を直す（単月・累計の両方）→ [{ from, to }] */
  function renameOyako(ws, wy, active) {
    var stores = {}; storeBlocks(ws).forEach(function (rows) { stores[nameAt(ws, rows[0])] = 1; });
    var out = [], ytd = {}; oyakoBlocks(wy).forEach(function (b) { ytd[b.name] = b; });
    oyakoBlocks(ws).forEach(function (b) {
      if (!b.live || activeCount(b, active) < 2) return;
      var to = oyakoName(b.name, b.members, function (code) { return !!active.get(code); });
      if (to === b.name || stores[to]) return; // 本物の店と同じ名前にはしない（店の行と取り違える）
      b.rows.forEach(function (r) { ws.put(r, COL.C, to); });
      if (ytd[b.name]) ytd[b.name].rows.forEach(function (r) { wy.put(r, COL.C, to); });
      out.push({ from: b.name, to: to });
    });
    return out;
  }

  // ── 割り振り・売上総利益・率 ──
  function distribute(total, nums) {
    if (!nums.length) return [];
    var den = sum(nums);
    if (den === 0) return nums.map(function () { return 0; });
    var vals = nums.map(function (n) { return r3(total * (n / den)); });
    var diff = r3(total - sum(vals));
    if (diff !== 0) {
      var idx = nums.length - 1;
      for (var i = nums.length - 1; i >= 0; i--) if (nums[i] !== 0) { idx = i; break; }
      vals[idx] = r3(vals[idx] + diff);
    }
    return vals;
  }
  function byStore(rows) {
    var m = new Map();
    rows.forEach(function (r, k) { var p = unkey(k); if (!m.has(p[0])) m.set(p[0], []); m.get(p[0]).push([p[1], r]); });
    return m;
  }
  function allocate(ws, idx, costMap) {
    byStore(idx.rows).forEach(function (deptRows, code) {
      var t = costMap.get(code); if (!t) return;
      var salesN = deptRows.map(function (d) { return ws.num(d[1], COL.H); });
      var gpN = deptRows.map(function (d) { return ws.num(d[1], COL.I); });
      var area = deptRows.map(function (d) { return ws.num(d[1], COL.D); });
      var tr = idx.totals.get(code);
      if (tr !== undefined) {
        var ta = ws.num(tr, COL.D);
        if (ta > 0) { var sa = sum(area); if (sa > 0) area = area.map(function (a) { return a * (ta / sa); }); }
      }
      var o = distribute(t.other_income || 0, gpN), q = distribute(t.sales_alloc || 0, salesN), tt = distribute(t.ga_a || 0, gpN);
      var v = distribute(t.depr_alloc || 0, gpN), u = distribute(t.ga_b || 0, area);
      deptRows.forEach(function (d, i) { ws.put(d[1], COL.O, o[i]); ws.put(d[1], COL.Q, q[i]); ws.put(d[1], COL.T, tt[i]); ws.put(d[1], COL.U, u[i]); ws.put(d[1], COL.V, v[i]); });
    });
  }
  /** 部門の P＝I＋O・店の合計の P＝③の値・他共通の P＝残り */
  function grossPolicy(ws, idx, costMap) {
    byStore(idx.rows).forEach(function (deptRows, code) {
      var tr = idx.totals.get(code); if (tr === undefined) return;
      var c = costMap.get(code) || {};
      var totalP = c.gross_total || 0;
      ws.put(tr, COL.P, r3(totalP));
      var otherRow = null, nonCommon = 0;
      deptRows.forEach(function (d) {
        if (nk(d[0]) === '他共通') { otherRow = d[1]; return; }
        var p = r3(ws.num(d[1], COL.I) + ws.num(d[1], COL.O));
        ws.put(d[1], COL.P, p); nonCommon += p;
      });
      if (otherRow !== null) ws.put(otherRow, COL.P, r3(totalP - nonCommon));
    });
  }
  function rate(a, b) { return b === 0 ? null : a / b * 100; }
  function prod(a, h) { return h === 0 ? null : a * 1000 / h; }
  function derived(ws, rowList) {
    rowList.forEach(function (r) {
      var h = ws.num(r, COL.H), i = ws.num(r, COL.I), k = ws.num(r, COL.K), l = ws.num(r, COL.L), o = ws.num(r, COL.O);
      var p = ws.py(r, COL.P);
      var q = ws.num(r, COL.Q), s = ws.num(r, COL.S), t = ws.num(r, COL.T), u = ws.num(r, COL.U), v = ws.num(r, COL.V);
      var hours = ws.num(r, COL.AB) + ws.num(r, COL.AC) + ws.num(r, COL.AD);
      ws.put(r, COL.J, rate(i, h)); ws.put(r, COL.M, rate(k, h)); ws.put(r, COL.N, rate(l, h));
      if (p === null || p === '') { p = i + o; ws.put(r, COL.P, p); } else p = N.toFloat(p);
      ws.put(r, COL.X, i - s);
      var w = p - q - s - t - u - v;
      ws.put(r, COL.W, w); ws.put(r, COL.Y, w + v);
      ws.put(r, COL.AA, rate(s, i));
      ws.put(r, COL.AE, prod(h, hours)); ws.put(r, COL.AF, prod(i, hours));
    });
  }

  // ── 閉店の疑い・転記もれ ──
  function storeCodesSorted(rows) {
    var s = new Set(); rows.forEach(function (r, k) { s.add(unkey(k)[0]); });
    return Array.from(s).sort(function (a, b) { return Number(a) - Number(b); });
  }
  function sumBy(map, code, fn) { var t = 0; map.forEach(function (v, k) { if (unkey(k)[0] === code) t += fn(v); }); return t; }
  function closingSuspects(rows, sales, cost, pers, labor, codeToName, closed) {
    var storeSales = new Map();
    sales.forEach(function (v, k) { var c = unkey(k)[0]; storeSales.set(c, (storeSales.get(c) || 0) + v.sales); });
    var out = [];
    storeCodesSorted(rows).forEach(function (sc) {
      if (closed.has(sc) || (storeSales.get(sc) || 0) > 0) return;
      var e = cost.get(sc) || {};
      var gross = e.gross_total || 0, alloc = e.sales_alloc || 0, gaA = e.ga_a || 0, gaB = e.ga_b || 0, depr = e.depr_alloc || 0;
      var p = sumBy(pers, sc, function (v) { return v; });
      var h = sumBy(labor, sc, function (v) { return v.emp + v.ot + v.part; });
      if (![gross, alloc, gaA, gaB, depr, p, h].some(function (x) { return x !== 0; })) return;
      out.push({ store_code: sc, store_name: codeToName.get(sc) || sc, gross_total: gross, sales_alloc: alloc, ga_total: r3(gaA + gaB + depr), personnel: r3(p), labor_hours: r3(h) });
    });
    return out;
  }
  function coverage(rows, sales, pers, labor, codeToName, closed) {
    var out = [];
    storeCodesSorted(rows).forEach(function (sc) {
      if (closed.has(sc)) return;
      if (sumBy(sales, sc, function (v) { return v.sales; }) <= 0) return;
      var miss = [];
      var anyP = false; pers.forEach(function (v, k) { if (unkey(k)[0] === sc && Math.abs(v) > 0) anyP = true; });
      var anyL = false; labor.forEach(function (v, k) { if (unkey(k)[0] === sc && v.emp + v.ot + v.part > 0) anyL = true; });
      if (!anyP) miss.push('人件費(④)');
      if (!anyL) miss.push('労働時間(⑤)');
      if (miss.length) out.push({ store_code: sc, store_name: codeToName.get(sc) || sc, missing: miss });
    });
    return out;
  }

  // ── 累計 ──
  function readPrevCumulative(wb, prevName, nameToCode) {
    var ws = new SheetIO(wb, prevName);
    var resolver = new N.StoreResolver(nameToCode);
    var map = new Map(), totals = new Map();
    var last = Math.min(ws.maxRow, 1200);
    for (var r = 6; r <= last; r++) {
      var raw = ws.code(r), dept = ws.dept(r);
      if (!raw || !dept) continue;
      var code = resolver.empty() ? raw : (resolver.resolve(ws.py(r, COL.C)) || raw);
      if (dept === '合計') {
        totals.set(code, { other_income: ws.num(r, COL.O), gross_total: ws.num(r, COL.P), sales_alloc: ws.num(r, COL.Q), ga_a: ws.num(r, COL.T), ga_b: ws.num(r, COL.U), depr_alloc: ws.num(r, COL.V) });
      } else {
        map.set(key(code, dept), { sales: ws.num(r, COL.H), gross_profit: ws.num(r, COL.I), waste: ws.num(r, COL.K), discount: ws.num(r, COL.L), personnel: ws.num(r, COL.S), labor_emp: ws.num(r, COL.AB), labor_ot: ws.num(r, COL.AC), labor_part: ws.num(r, COL.AD) });
      }
    }
    return { map: map, totals: totals };
  }
  function cumulate(prev, sales, pers, labor, cost) {
    var keys = new Set();
    [prev.map, sales, labor, pers].forEach(function (m) { m.forEach(function (_, k) { keys.add(k); }); });
    var map = new Map();
    keys.forEach(function (k) {
      var p = prev.map.get(k) || {}, s = sales.get(k) || {}, l = labor.get(k) || {}, c = pers.has(k) ? pers.get(k) : 0;
      var g = function (o, f) { return o[f] === undefined ? 0 : o[f]; };
      map.set(k, {
        sales: g(p, 'sales') + g(s, 'sales'), gross_profit: g(p, 'gross_profit') + g(s, 'gross_profit'),
        waste: g(p, 'waste') + g(s, 'waste'), discount: g(p, 'discount') + g(s, 'discount'),
        personnel: g(p, 'personnel') + c,
        labor_emp: g(p, 'labor_emp') + g(l, 'emp'), labor_ot: g(p, 'labor_ot') + g(l, 'ot'), labor_part: g(p, 'labor_part') + g(l, 'part')
      });
    });
    var tk = new Set(); prev.totals.forEach(function (_, k) { tk.add(k); }); cost.forEach(function (_, k) { tk.add(k); });
    var totals = new Map();
    var F6 = ['other_income', 'gross_total', 'sales_alloc', 'ga_a', 'ga_b', 'depr_alloc'];
    tk.forEach(function (k) {
      var p = prev.totals.get(k) || {}, c = cost.get(k) || {}; var o = {};
      F6.forEach(function (f) { o[f] = (p[f] === undefined ? 0 : p[f]) + (c[f] === undefined ? 0 : c[f]); });
      totals.set(k, o);
    });
    return { map: map, totals: totals };
  }

  // ── 合計の行に書く ──
  var TOTAL_FIELDS = [[COL.H, 'sales'], [COL.I, 'gross_profit'], [COL.K, 'waste'], [COL.L, 'discount'], [COL.S, 'personnel'], [COL.AB, 'emp'], [COL.AC, 'ot'], [COL.AD, 'part']];
  var COST_FIELDS = [[COL.O, 'other_income'], [COL.P, 'gross_total'], [COL.Q, 'sales_alloc'], [COL.T, 'ga_a'], [COL.U, 'ga_b'], [COL.V, 'depr_alloc']];
  function emptyTotal() { return { sales: 0, gross_profit: 0, waste: 0, discount: 0, personnel: 0, emp: 0, ot: 0, part: 0 }; }
  function writeTotals(ws, idx, storeTotals, costMap) {
    idx.totals.forEach(function (r, code) {
      var agg = storeTotals.get(code) || {};
      TOTAL_FIELDS.forEach(function (f) { ws.put(r, f[0], r3(agg[f[1]] || 0)); });
      var c = costMap.get(code); if (!c) return;
      COST_FIELDS.forEach(function (f) { ws.put(r, f[0], r3(c[f[1]] || 0)); });
    });
  }

  // ── シートの並び（土台から今の月の2枚を作る） ──
  function bestFallback(names, target) {
    var months = names.filter(function (s) { return /^\d{4}\.\d+$/.test(s); });
    if (!months.length) throw fail('土台の検討表に、月のシート（2026.9 の形）がありません。');
    if (months.indexOf(target) >= 0) return target;
    var tv = sheetVal(target);
    var past = months.filter(function (s) { return sheetVal(s) < tv; });
    if (past.length) return past.reduce(function (a, b) { return sheetVal(b) > sheetVal(a) ? b : a; });
    return months.reduce(function (a, b) { return Math.abs(sheetVal(b) - tv) < Math.abs(sheetVal(a) - tv) ? b : a; });
  }
  function prepareSheets(wb, target) {
    var ytd = target + '累計'; var notes = [];
    if (!wb.has(target)) {
      var src = bestFallback(wb.names(), target);
      wb.clone(src, target); notes.push('「' + src + '」から「' + target + '」を作りました');
      if (wb.has(src + '累計')) wb.clone(src + '累計', ytd);
    }
    var fy = fiscalYear(target);
    if (parseSheet(target).m === 4) {
      wb.names().forEach(function (s) { var m = /^(\d{4}\.\d+)/.exec(s); if (m && fiscalYear(m[1]) !== fy) wb.remove(s); });
    }
    wb.names().forEach(function (s) {
      var m = /^(\d{4}\.\d+)/.exec(s);
      if (m && fiscalYear(m[1]) === fy && sheetVal(m[1]) > sheetVal(target)) { wb.remove(s); notes.push('後の月の「' + s + '」を外しました'); }
    });
    if (!wb.has(ytd)) throw fail('土台の検討表から「' + ytd + '」シートを作れませんでした。');
    return notes;
  }
  function ensureAutoFilter(wb, name) {
    var md = wb.model(name);
    if (/<autoFilter\b/.test(md.tail) || /<autoFilter\b/.test(md.head)) return;
    var maxRow = 6; md.rows.forEach(function (row) { if (row.cells.length && row.r > maxRow) maxRow = row.r; });
    var af = '<autoFilter ref="A5:AF' + maxRow + '"/>';
    var after = /<\/sheetData>((?:<sheetCalcPr\b[^>]*\/>)?(?:<sheetProtection\b[^>]*\/>)?(?:<protectedRanges>[\s\S]*?<\/protectedRanges>)?(?:<scenarios\b[\s\S]*?<\/scenarios>)?)/.exec(md.tail);
    md.tail = after ? md.tail.slice(0, after.index + after[0].length) + af + md.tail.slice(after.index + after[0].length) : md.tail;
  }

  /** 土台の本の店の一覧（今の月のシートがあればそれ、無ければ1枚目のシートの、式の答えで見る） */
  function templateNameToCode(wb, target) {
    var ws = new SheetIO(wb, wb.has(target) ? target : wb.names()[0]);
    var out = new Map();
    for (var r = 6; r <= ws.maxRow; r++) {
      var code = N.storeCode(ws.cached(r, COL.B)), dept = nk(ws.cached(r, COL.G));
      if (!code || !dept) continue;
      var name = N.cleanMaster(ws.cached(r, COL.C)); if (!name) continue;
      if (!out.has(name)) out.set(name, code);
    }
    return out;
  }

  /** 画面の表の材料: 本に1つの書式・共有の文字・中身と、シートごとの行・結合（view.js の sheetModel が読む） */
  function viewsOf(wb, names) {
    return {
      styles: wb.book.styles, sst: wb.book.sst, files: wb.book.files,
      sheets: names.map(function (n) {
        var m = wb.model(n), merges = [], re = /<mergeCell\b[^>]*ref="([^"]+)"/g, g;
        while ((g = re.exec(m.tail))) merges.push(X.rangeOf(g[1]));
        return { name: n, sheet: m, merges: merges, comments: wb.comments(n) };
      })
    };
  }

  /**
   * 月の検討表を作る。
   * base: 前の月までの検討表（xlsx の bytes）／ inputs: BumonInputs.readAll の結果（byKind・month）
   * opts: { slots: 費用の枠の表 [{store_code, block, slot}], closing: { 店番: true=閉店 / false=続ける }, compress, when }
   * → { bytes, sheet, ytdSheet, closing: { suspects, unconfirmed, closed }, coverage, corrections, skipped, notes, counts, ms }
   */
  async function buildMonth(base, inputs, opts) {
    opts = opts || {};
    N.closedNames(); // 店名のそろえ方の表を受け取っていなければ、ここで止める（表が無いまま作ると、店が黙って抜ける）
    var t0 = Date.now(); var ms = {};
    var k = inputs.byKind || {};
    ['sales', 'cost', 'personnel', 'labor'].forEach(function (x) { if (!k[x]) throw fail('元データの「' + ({ sales: '②売上', cost: '③部門別集計表', personnel: '④人件費', labor: '⑤労働時間' })[x] + '」がありません。'); });
    var target = inputs.month;
    if (!parseSheet(target)) throw fail('作る月が決まっていません（' + target + '）。');
    var isApril = parseSheet(target).m === 4;

    var wb = await B.openWorkbook(base);
    ms.open = Date.now() - t0;
    var sales = buildSales(k.sales);
    var tmpl = templateNameToCode(wb, target);
    var merged = new Map(tmpl); sales.nameToCode.forEach(function (c, n) { merged.set(n, c); });
    var pers = buildPersonnel(k.personnel, merged);
    var salesMap = sales.map, persMap = pers.map;

    var notes = prepareSheets(wb, target);
    var ytdName = target + '累計';
    wb.expandShared(target); wb.expandShared(ytdName);
    ensureAutoFilter(wb, target); ensureAutoFilter(wb, ytdName);

    // ── 単月 ──
    var ws = new SheetIO(wb, target);
    ws.put(2, 1, reiwa(target));
    var fixedL = fixAreaFormulas(ws);
    var hidden = 0, blanked = 0;
    if (bakeryHidden(target)) { hidden = hideBakeryRows(ws); blanked = blankDissolvedRows(ws); }
    var salesN2C = new Map(); sales.codeToName.forEach(function (n, c) { salesN2C.set(n, c); }); // 店名 → 店番（同じ名前は後の店番）
    var corrections = applyStoreMaster(ws, salesN2C);
    var idx = rowIndex(ws);
    clearCells(ws, Array.from(idx.rows.values()).concat(Array.from(idx.totals.values())), SINGLE_COLS);
    clearCells(ws, idx.block, DATA_COLS);
    var lab = buildLabor(k.labor, salesN2C); var laborMap = lab.map;

    idx.rows.forEach(function (r, kk) {
      if (unkey(kk)[1] !== 'ベーカリー') return;
      var s = salesMap.get(kk), l = laborMap.get(kk) || {};
      var sv = s ? s.sales : 0, lv = (l.emp || 0) + (l.ot || 0) + (l.part || 0);
      if (sv === 0 || lv === 0) {
        salesMap.set(kk, { sales: 0, gross_profit: 0, waste: 0, discount: 0 }); persMap.set(kk, 0); laborMap.set(kk, { emp: 0, ot: 0, part: 0 });
        if (!ws.isF(r, COL.D)) ws.put(r, COL.D, null);
      }
    });
    idx.rows.forEach(function (r, kk) {
      var s = salesMap.get(kk);
      if (s) { ws.put(r, COL.H, r3(s.sales)); ws.put(r, COL.I, r3(s.gross_profit)); ws.put(r, COL.K, r3(s.waste)); ws.put(r, COL.L, r3(s.discount)); }
      if (persMap.has(kk)) ws.put(r, COL.S, r3(persMap.get(kk)));
      var l = laborMap.get(kk);
      if (l) { ws.put(r, COL.AB, r3(l.emp)); ws.put(r, COL.AC, r3(l.ot)); ws.put(r, COL.AD, r3(l.part)); }
    });
    var storeTotals = new Map();
    idx.rows.forEach(function (r, kk) {
      var code = unkey(kk)[0]; var s = salesMap.get(kk) || {}, l = laborMap.get(kk) || {};
      if (!storeTotals.has(code)) storeTotals.set(code, emptyTotal());
      var t = storeTotals.get(code);
      t.sales += s.sales || 0; t.gross_profit += s.gross_profit || 0; t.waste += s.waste || 0; t.discount += s.discount || 0;
      t.personnel += persMap.has(kk) ? persMap.get(kk) : 0; t.emp += l.emp || 0; t.ot += l.ot || 0; t.part += l.part || 0;
    });
    var cost = buildCost(k.cost, opts.slots || []); var costMap = cost.map;
    allocate(ws, idx, costMap);
    writeTotals(ws, idx, storeTotals, costMap);
    grossPolicy(ws, idx, costMap);
    derived(ws, idx.block);

    var hardClosed = closedCodes(ws);
    var suspects = closingSuspects(idx.rows, salesMap, costMap, persMap, laborMap, sales.codeToName, hardClosed);
    // 売上の無い店は②に名前が無い（店番のまま）→ 画面で聞くときは、土台の検討表の店名を出す（本の中身は変えない）
    var tmplName = new Map(); tmpl.forEach(function (c, n) { if (!tmplName.has(c)) tmplName.set(c, n); });
    suspects.forEach(function (s) { if (s.store_name === s.store_code && tmplName.has(s.store_code)) s.store_name = tmplName.get(s.store_code); });
    var answers = opts.closing || {};
    var autoClosed = new Set(), unconfirmed = [];
    suspects.forEach(function (s) {
      if (!Object.prototype.hasOwnProperty.call(answers, s.store_code)) { unconfirmed.push(s.store_code); return; }
      if (answers[s.store_code]) autoClosed.add(s.store_code);
    });
    var closed = new Set(hardClosed); autoClosed.forEach(function (c) { closed.add(c); });
    zeroOutClosed(ws, idx, closed);
    var vis = showStores(ws, bakeryHidden(target));
    var oyS = showOyakoSingle(ws, vis.active);
    var cover = coverage(idx.rows, salesMap, persMap, laborMap, sales.codeToName, closed);
    ms.single = Date.now() - t0;

    // ── 累計 ──
    var wy = new SheetIO(wb, ytdName);
    var hiddenY = 0, blankedY = 0;
    if (bakeryHidden(target)) { hiddenY = hideBakeryRows(wy); blankedY = blankDissolvedRows(wy); }
    corrections = corrections.concat(applyStoreMaster(wy, salesN2C));
    wy.put(2, 1, reiwa(target, ' 累計'));
    fixedL += fixAreaFormulas(wy);
    var iy = rowIndex(wy);
    clearCells(wy, iy.block, DATA_COLS);
    var prev = { map: new Map(), totals: new Map() };
    if (!isApril) {
      var pn = prevSheet(target) + '累計';
      if (!wb.has(pn)) throw fail(target + ' の累計の元になる「' + pn + '」シートが、土台の検討表にありません。前の月の検討表を土台にしてください。');
      prev = readPrevCumulative(wb, pn, merged);
    }
    var cum = cumulate(prev, salesMap, persMap, laborMap, costMap);
    var ytdTotals = new Map();
    cum.map.forEach(function (a, kk) {
      var p = unkey(kk); if (p[1] === '合計') return;
      if (!ytdTotals.has(p[0])) ytdTotals.set(p[0], emptyTotal());
      var t = ytdTotals.get(p[0]);
      t.sales += a.sales; t.gross_profit += a.gross_profit; t.waste += a.waste; t.discount += a.discount;
      t.personnel += a.personnel; t.emp += a.labor_emp; t.ot += a.labor_ot; t.part += a.labor_part;
    });
    iy.rows.forEach(function (r, kk) {
      var a = cum.map.get(kk); if (!a) return;
      wy.put(r, COL.H, r3(a.sales)); wy.put(r, COL.I, r3(a.gross_profit)); wy.put(r, COL.K, r3(a.waste)); wy.put(r, COL.L, r3(a.discount));
      wy.put(r, COL.S, r3(a.personnel)); wy.put(r, COL.AB, r3(a.labor_emp)); wy.put(r, COL.AC, r3(a.labor_ot)); wy.put(r, COL.AD, r3(a.labor_part));
    });
    writeTotals(wy, iy, ytdTotals, cum.totals);
    allocate(wy, iy, cum.totals);
    grossPolicy(wy, iy, cum.totals);
    derived(wy, iy.block);
    zeroOutClosed(wy, iy, hardClosed);
    var area = areaForSingle(ws, idx, wy, iy, closed);
    if (area.restored.length) notes.push('面積の配分（Z）を累計の値に戻した店（閉店でなくなった）: ' + area.restored.map(function (c) { return tmplName.get(c) || c; }).join('・'));
    var visY = showStores(wy, bakeryHidden(target));
    var oyY = showOyakoYtd(wy, oyS.on, visY.active, target, isApril);
    var cNotes = closedNotes(wb, wy, target, closed, hardClosed, answers, salesMap);
    wb.setComments(ytdName, cNotes.list, '部門損益転記');
    var closedNoted = cNotes.codes.map(function (c) { return tmplName.get(c) || c; });
    if (closedNoted.length) notes.push('累計の店名にコメントを付けた閉店の店（いつまでの累計か）: ' + closedNoted.join('・'));
    var renamed = isApril ? renameOyako(ws, wy, vis.active) : [];
    var mon = parseSheet(target).m + '月';
    if (vis.hidden.length) notes.push('単月に出さない店（' + mon + 'のデータなし）: ' + vis.hidden.join('・'));
    if (visY.hidden.length) notes.push('累計にも出さない店（4月からデータなし）: ' + visY.hidden.join('・'));
    if (oyS.off.length) notes.push('単月に出さない親子店舗（データのある店が2店そろわない）: ' + oyS.off.join('・'));
    if (oyY.frozen.length) notes.push('累計を前の月末の数字で止めた親子店舗（表の上に注記）: ' + oyY.frozen.join('・'));
    if (oyY.cleared.length) notes.push('前の年度で止めた親子店舗を外しました: ' + oyY.cleared.join('・'));
    renamed.forEach(function (x) { notes.push('親子店舗の名前を直しました（年度の初め）: ' + x.from + ' → ' + x.to); });
    ms.ytd = Date.now() - t0;

    // ── 式の答え・開くシート・タブの色・保存 ──
    var c1 = wb.compute(target), c2 = wb.compute(ytdName);
    wb.setActive(target);
    wb.names().forEach(function (s) { if (s !== target && s !== ytdName) wb.clearTabColor(s); });
    ms.compute = Date.now() - t0;
    var bytes = await wb.save({ compress: opts.compress !== false, when: opts.when });
    ms.save = Date.now() - t0;
    var views = opts.keepViews ? viewsOf(wb, [target, ytdName]) : null; // 画面の表（view.js）が読む形。本を開き直さない

    return {
      bytes: bytes, sheet: target, ytdSheet: ytdName, views: views,
      closing: { suspects: suspects, unconfirmed: unconfirmed, closed: Array.from(closed), hardClosed: Array.from(hardClosed), since: cNotes.since },
      coverage: cover, corrections: corrections,
      skipped: { personnel: pers.skipped, labor: lab.skipped, cost: cost.skipped },
      notes: notes,
      counts: { sales: salesMap.size, personnel: persMap.size, labor: laborMap.size, cost: costMap.size, rows: idx.rows.size, bakeryHidden: hidden + hiddenY, dissolvedBlanked: blanked + blankedY, areaFormulaFixed: fixedL, formulas: c1.formulas + c2.formulas, formulaErrors: c1.errors + c2.errors },
      shown: { hiddenSingle: vis.hidden, hiddenYtd: visY.hidden, oyakoOffSingle: oyS.off, oyakoOffYtd: oyY.off, oyakoFrozen: oyY.frozen, oyakoCleared: oyY.cleared, renamed: renamed, closedNoted: closedNoted },
      ms: ms
    };
  }

  /** 窓口の本を開いて、画面の表の材料だけ返す（作り直さない。式の答えは本に入っている物をそのまま見せる） */
  async function viewBook(base, month) {
    var wb = await B.openWorkbook(base);
    if (!wb.has(month)) throw fail('本に「' + month + '」シートがありません。');
    var ytd = wb.has(month + '累計') ? month + '累計' : null;
    return { sheet: month, ytdSheet: ytd, views: viewsOf(wb, ytd ? [month, ytd] : [month]) };
  }

  var api = { buildMonth: buildMonth, viewBook: viewBook, _internal: { buildSales: buildSales, buildPersonnel: buildPersonnel, buildLabor: buildLabor, buildCost: buildCost, distribute: distribute, reiwa: reiwa, prevSheet: prevSheet, tidyPast: tidyPast, oyakoName: oyakoName, SheetIO: SheetIO, showStores: showStores, showOyakoSingle: showOyakoSingle, oyakoBlocks: oyakoBlocks, closedNoteText: closedNoteText } };
  if (isNode) module.exports = api; else root.BumonTransfer = api;
})(typeof window !== 'undefined' ? window : globalThis);
