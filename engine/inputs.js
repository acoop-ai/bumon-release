// 元データ4本（今の形だけ）を読む部品。役目（②③④⑤）と月を、ファイル名でなく中身で見分ける（外の部品なし）。
//   信頼境界: 担当が基幹（GS・ガリレオ・給与・勤怠）から書き出した社内のファイル。ブラウザの中だけで読み、ファイルそのものは外へ出さない。
//   読み方は今のエンジン（src\report_engine.py）と同じ。古い形（2025年度の科目別部門集計表・勤務実績の csv）は読まずに、今の形を入れるよう伝える。
//   ASSUMPTIONS（毎回確かめる）: ②は 12 行目までに見出し・③は 1 行目が見出し・④は A1 に「期間集計表」・⑤は 4 行目が見出し。
(function (root) {
  'use strict';
  var isNode = typeof module !== 'undefined' && module.exports;
  var X = isNode ? require('./xlsx.js') : root.YakuinXlsx;
  var N = isNode ? require('./norm.js') : root.BumonNorm;
  var nk = N.nk;

  var KIND_LABEL = { sales: '②売上（受払表）', cost: '③部門別集計表（貼付1）', personnel: '④人件費（期間集計表）', labor: '⑤労働時間（時間外実績状況）' };
  function fail(msg) { var e = new Error(msg); e.userMessage = msg; return e; }
  function monthKey(y, m) { return y + '.' + m; }

  // ── ② 売上 ──────────────────────────────────────────────
  var OTHER_COMMON_CAT3 = ['その他(内税)', 'その他(外税)', 'たばこ', '非課税', '駅弁', 'テナント', '焼肉店', 'その他3'];
  var OTHER_CAT2 = ['その他1', 'その他2', 'SM外'];
  /** 部門の名前 → 検討表の部門。旧分類と新分類（2026-09-08 の POS 切替から: 青果・精肉・一般食品）の両方を受ける。②④⑤で同じ表を使う */
  var DEPT_NAME = { '農産': '農産', '青果': '農産', '畜産': '畜産', '精肉': '畜産', '水産': '水産', '惣菜': '惣菜', '日配': '日配', '一食': 'グロ', '一般食品': 'グロ' };
  var SALES_MAIN_CAT2 = Object.assign({ '日雑': 'グロ', '菓子': 'グロ' }, DEPT_NAME);
  /** 分類の名前（_cat_norm）: pandas の空は 'nan' */
  function cat(v) { return N.pyStr(v, 'nan').replace(/^\s+|\s+$/g, '').normalize('NFKC').replace(/　/g, '').replace(/ /g, ''); }
  function salesDept(cat2, cat3) {
    if (OTHER_CAT2.indexOf(cat2) >= 0 || /^その他\d*$/.test(cat2)) return cat3 === 'ベーカリー' ? 'ベーカリー' : '他共通';
    if (Object.prototype.hasOwnProperty.call(SALES_MAIN_CAT2, cat2)) return SALES_MAIN_CAT2[cat2];
    if (cat3 === 'ベーカリー') return 'ベーカリー';
    if (OTHER_COMMON_CAT3.indexOf(cat3) >= 0) return '他共通';
    return '';
  }
  /** 見出しの行の「名前 → 列」（pandas と同じ: 同じ字の見出しは最初の物・字が違って同じ名前になる物は後の物） */
  function headerMap(values) {
    var map = {}; var seen = {};
    values.forEach(function (v, i) {
      var raw = N.pyStr(v, '');
      if (seen[raw]) return; seen[raw] = 1;
      map[nk(v)] = i;
    });
    return map;
  }
  function findSalesHeader(grid) {
    for (var r = 1; r <= Math.min(12, grid.maxRow); r++) {
      var vals = []; for (var c = 1; c <= grid.maxCol; c++) vals.push(grid.value(r, c));
      var m = headerMap(vals);
      var col = function (k) { var i = m[nk(k)]; return i === undefined ? null : i + 1; };
      if (!col('店舗コード') || !col('分類２名')) continue;
      var sales = col('売上）当月') || col('売上当月'), gp = col('粗利）当月') || col('粗利当月');
      if (!sales || !gp) continue;
      return { row: r, store: col('店舗コード'), name: col('店舗名'), cat2: col('分類２名'), cat3: col('分類３名'), sales: sales, gp: gp, waste: col('廃棄金額'), discount: col('売上値引金額') };
    }
    return null;
  }
  function readSales(name, grid, hd) {
    var month = null;
    for (var r = 1; r < hd.row && !month; r++) for (var c = 1; c <= grid.maxCol && !month; c++) {
      var mm = /\[年月\]=(\d{4})(\d{2})/.exec(nk(grid.value(r, c)));
      if (mm) month = monthKey(Number(mm[1]), Number(mm[2]));
    }
    if (!month) throw fail(name + '（' + KIND_LABEL.sales + '）の月が読めませんでした。表の上の「抽出条件」に [年月] = 202609 の形が要ります。');
    if (!hd.name) throw fail(name + '（' + KIND_LABEL.sales + '）に「店舗名」の列がありません。');
    var rows = [];
    for (var r2 = hd.row + 1; r2 <= grid.maxRow; r2++) {
      var cat2 = cat(grid.value(r2, hd.cat2)), cat3 = hd.cat3 ? cat(grid.value(r2, hd.cat3)) : '';
      rows.push({
        r: r2, code: N.storeCode(grid.value(r2, hd.store)), name: N.cleanMaster(grid.value(r2, hd.name), 'nan'),
        cat2: cat2, dept: salesDept(cat2, cat3),
        sales: N.amount(grid.value(r2, hd.sales)), gp: N.amount(grid.value(r2, hd.gp)),
        waste: hd.waste ? N.amount(grid.value(r2, hd.waste)) : 0, discount: hd.discount ? N.amount(grid.value(r2, hd.discount)) : 0
      });
    }
    return { kind: 'sales', month: month, rows: rows };
  }

  // ── ④ 人件費（期間集計表〈多元〉・2026.4 給与〜） ─────────────────────
  var PERIOD_DEPT = DEPT_NAME;
  var PERIOD_OTHER = ['レジ', '管理', '共通']; // 他共通へ入る名前（店の計 − 6部門）
  function isPersonnel(grid) {
    var a1 = nk(grid.value(1, 1)), a2 = nk(grid.value(2, 1));
    return a1.indexOf('期間集計表') >= 0 && (a2.indexOf('所属') >= 0 || a2.indexOf('部門') >= 0 || a2 === '');
  }
  function readPersonnel(name, grid) {
    var mm = /令和(\d+)年(\d+)月度給与から令和(\d+)年(\d+)月度給与/.exec(nk(grid.value(3, 1)));
    if (!mm) throw fail(name + '（' + KIND_LABEL.personnel + '）の月が読めませんでした。3 行目に「令和 8年 ９月度 給与から令和 8年 ９月度 給与」の形が要ります。');
    if (mm[1] !== mm[3] || mm[2] !== mm[4]) throw fail(name + '（' + KIND_LABEL.personnel + '）が2か月以上の集計です（' + grid.value(3, 1) + '）。1か月分で書き出してください。');
    var month = monthKey(2018 + Number(mm[1]), Number(mm[2]));
    function findRow(label) { for (var r = 1; r <= Math.min(grid.maxRow, 200); r++) if (nk(grid.value(r, 2)).indexOf(label) >= 0) return r; return null; }
    var need = ['基本給', 'ライフプラン給', '時間外手当支給額', '通勤手当課税分', '通勤手当非課税分', '社会保険合計'];
    var at = {}; var missing = [];
    need.forEach(function (k) { at[k] = findRow(k); if (at[k] === null) missing.push(k); });
    if (missing.length) throw fail(name + '（' + KIND_LABEL.personnel + '）の B 列に、要る行がありません: ' + missing.join('・'));
    var addRows = [at['時間外手当支給額'], at['通勤手当課税分'], at['通勤手当非課税分'], at['社会保険合計']];
    function calc2(col) {
      var t = 0, v;
      for (var r = at['基本給']; r <= at['ライフプラン給']; r++) { v = grid.value(r, col); if (typeof v === 'number') t += v; }
      addRows.forEach(function (r) { v = grid.value(r, col); if (typeof v === 'number') t += v; });
      return t;
    }
    var stores = []; var cur = null;
    for (var c = 3; c <= grid.maxCol; c += 2) {
      var code = grid.value(7, c);
      if (code !== null && code !== '') { cur = { name: grid.value(6, c), dept: new Map(), total2: null, bunrui2: 0, unknown: [] }; stores.push(cur); }
      if (!cur) continue;
      var d = nk(grid.value(8, c));
      if (!d) continue;
      var two = calc2(c);
      if (/計$/.test(d)) cur.total2 = two;
      else if (d === '分類なし') cur.bunrui2 += two;
      else if (PERIOD_DEPT[d]) cur.dept.set(PERIOD_DEPT[d], (cur.dept.get(PERIOD_DEPT[d]) || 0) + two);
      else if (PERIOD_OTHER.indexOf(d) < 0 && two !== 0) cur.unknown.push({ dept: d, amount: two }); // 決まっていない名前（黙って他共通へ入れない）
    }
    return { kind: 'personnel', month: month, stores: stores };
  }

  // ── ⑤ 労働時間（時間外実績状況2・2026/03〜） ─────────────────────────
  function isLabor(grid) {
    if (grid.maxRow < 5 || grid.maxCol < 26) return false;
    var a4 = nk(grid.value(4, 1)), d4 = nk(grid.value(4, 4)), r4 = nk(grid.value(4, 18)), z4 = nk(grid.value(4, 26));
    return a4.indexOf('所属') >= 0 && (d4.indexOf('汎用区分') >= 0 || d4.indexOf('区分') >= 0) && (r4.indexOf('給与支給') >= 0 || r4.indexOf('支給') >= 0) && z4.indexOf('残業計') >= 0;
  }
  function laborDept(v) {
    var t = nk(v);
    if (DEPT_NAME[t]) return DEPT_NAME[t];
    if (t.indexOf('農産') >= 0 || t.indexOf('青果') >= 0) return '農産';
    if (t.indexOf('畜産') >= 0 || t.indexOf('精肉') >= 0) return '畜産';
    if (t.indexOf('水産') >= 0) return '水産';
    if (t.indexOf('惣菜') >= 0) return '惣菜';
    if (t.indexOf('日配') >= 0) return '日配';
    if (t.indexOf('グロサリー') >= 0 || t.indexOf('グロ') >= 0 || t.indexOf('一食') >= 0 || t.indexOf('一般食品') >= 0) return 'グロ';
    if (t.indexOf('ベーカリ') >= 0) return 'ベーカリー';
    if (t.indexOf('共通') >= 0 || t.indexOf('レジ') >= 0 || t.indexOf('管理') >= 0) return '他共通';
    return '';
  }
  function laborClass(code, name) {
    var c = nk(code), n = nk(name);
    if (c === '00002' || c === '00004' || n.indexOf('正社員') >= 0 || n.indexOf('嘱託') >= 0) return '社員';
    if (c === '00006' || c === '00007' || n.indexOf('パート') >= 0 || n.indexOf('アルバイト') >= 0) return 'パート';
    return '';
  }
  function hours(v) {
    if (v === null || v === undefined) return 0;
    if (typeof v === 'number') return v;
    var s = N.pyStr(v).trim();
    if (s === '' || s.toLowerCase() === 'nan') return 0;
    var p = s.split(':'), f = p.map(function (x) { return N.pyFloat(x); });
    if (f.some(function (x) { return x === null; })) return 0;
    if (p.length === 3) return f[0] + f[1] / 60 + f[2] / 3600;
    if (p.length === 2) return f[0] + f[1] / 60;
    return f[0];
  }
  function readLabor(name, grid) {
    var mm = /指定期間(\d{4})\/(\d{1,2})[~～〜](\d{4})\/(\d{1,2})/.exec(nk(grid.value(2, 1)));
    if (!mm) throw fail(name + '（' + KIND_LABEL.labor + '）の月が読めませんでした。2 行目に「指定期間2026/09～2026/09」の形が要ります。');
    if (mm[1] !== mm[3] || Number(mm[2]) !== Number(mm[4])) throw fail(name + '（' + KIND_LABEL.labor + '）が2か月以上の集計です（' + grid.value(2, 1) + '）。1か月分で書き出してください。');
    var rows = [];
    for (var r = 5; r <= grid.maxRow; r++) {
      var b = grid.value(r, 2);
      if (b === null || b === '' || b === 0) continue;
      var bs = N.pyStr(b);
      if (bs.indexOf('【計】') >= 0) continue;
      var k = bs.indexOf('　');
      if (k < 0) continue; // 本社の部署（店でない）
      var store = bs.slice(0, k).trim(), deptName = bs.slice(k + 1).trim();
      if (!store || !deptName) continue;
      var dept = laborDept(deptName); // 決まっていない名前は '' のまま渡す（検討表の店なら、作るときに止める）
      var cls = laborClass(grid.value(r, 3), grid.value(r, 4)); if (!cls) continue;
      var R = hours(grid.value(r, 18)), S = hours(grid.value(r, 19)), T = hours(grid.value(r, 20)), Z = hours(grid.value(r, 26));
      rows.push(cls === '社員' ? { r: r, store: store, dept: dept, deptName: deptName, emp: Math.max(R - S - T - Z, 0), ot: S + T + Z, part: 0 } : { r: r, store: store, dept: dept, deptName: deptName, emp: 0, ot: 0, part: R });
    }
    return { kind: 'labor', month: monthKey(Number(mm[1]), Number(mm[2])), rows: rows };
  }

  // ── ③ 部門別集計表（貼付1・ガリレオの csv） ─────────────────────────
  /** CSV → 行の配列（"…" の中のカンマ・改行もそのまま）。空の行は飛ばす（pandas と同じ） */
  function parseCsv(text) {
    var rows = []; var row = []; var f = ''; var q = false; var touched = false;
    function endRow() { row.push(f); if (touched) rows.push(row); row = []; f = ''; touched = false; }
    for (var i = 0; i < text.length; i++) {
      var ch = text[i];
      if (q) {
        if (ch === '"') { if (text[i + 1] === '"') { f += '"'; i++; } else q = false; }
        else f += ch;
        continue;
      }
      if (ch === '"') { q = true; touched = true; }
      else if (ch === ',') { row.push(f); f = ''; touched = true; }
      else if (ch === '\r') { if (text[i + 1] !== '\n') endRow(); }
      else if (ch === '\n') endRow();
      else { f += ch; touched = true; }
    }
    if (touched) endRow();
    return rows;
  }
  function decodeCsv(bytes) {
    if (bytes[0] === 0xEF && bytes[1] === 0xBB && bytes[2] === 0xBF) return new TextDecoder('utf-8').decode(bytes.subarray(3));
    try { return new TextDecoder('shift_jis', { fatal: true }).decode(bytes); } catch (e) { return new TextDecoder('utf-8').decode(bytes); }
  }
  function isCostHeader(cells) {
    var h = cells.map(nk);
    return h.indexOf('帳票種別') >= 0 && h.indexOf('コード') >= 0 && h.indexOf('名称') >= 0 && h.some(function (x) { return x.indexOf('月次実績') >= 0; });
  }
  function readCost(name, rows) {
    var head = rows[0].map(nk);
    var cCode = head.indexOf('コード'), cName = head.indexOf('名称');
    var raw = function (r, c) { return r[c] === undefined ? '' : r[c]; };
    // 科目コードの列が全部数なら、pandas と同じく数として読む（先頭の 0 が落ちる）。字が混じれば字のまま
    var codeIsNum = rows.slice(1).every(function (r) { var v = raw(r, cCode); return v.trim() === '' || N.pyFloat(v) !== null; });
    var data = rows.slice(1).map(function (r) {
      var v = raw(r, cCode);
      var code = v.trim() === '' ? '' : N.digits(codeIsNum ? N.pyFloat(v) : v);
      return { code: code, name: nk(raw(r, cName) === '' ? 'nan' : raw(r, cName)), cells: r };
    });
    return { kind: 'cost', month: null, rows: data, width: rows[0].length };
  }

  /** ファイル1本を読む → { name, kind, label, month, ... }。読めない・今の形でないときは { name, error } */
  async function readFile(f) {
    var name = f.name;
    var lower = String(name).toLowerCase();
    try {
      var bytes = f.bytes instanceof Uint8Array ? f.bytes : new Uint8Array(f.bytes);
      if (/\.csv$/.test(lower)) {
        var rows = parseCsv(decodeCsv(bytes));
        if (rows.length && isCostHeader(rows[0])) return withLabel(name, readCost(name, rows));
        if (rows.length && rows[0].map(nk).some(function (x) { return x === '事業所CD' || x === '所属CD'; })) return { name: name, error: name + ' は労働時間の古い形（勤務実績の csv）です。今の形（時間外実績状況2 の Excel）を入れてください。' };
        return { name: name, error: name + ' は、元データ4本のどれにも当たりませんでした（③は 1 行目に 帳票種別・コード・名称・月次実績 の見出しが要ります）。' };
      }
      if (!/\.xlsx$|\.xlsm$/.test(lower)) return { name: name, error: name + ' は Excel（xlsx）か CSV ではありません。' };
      var book = await X.openBook(bytes);
      var grid = X.gridOf(book);
      if (isPersonnel(grid)) return withLabel(name, readPersonnel(name, grid));
      if (isLabor(grid)) return withLabel(name, readLabor(name, grid));
      var hd = findSalesHeader(grid);
      if (hd) return withLabel(name, readSales(name, grid, hd));
      for (var r = 1; r <= Math.min(8, grid.maxRow); r++) {
        var hm = []; for (var c = 1; c <= grid.maxCol; c++) hm.push(nk(grid.value(r, c)));
        if ((hm.indexOf('コード') >= 0 || hm.indexOf(nk('ｺｰﾄﾞ')) >= 0) && hm.indexOf('月次実績') >= 0 && hm.indexOf('帳票種別') < 0) return { name: name, error: name + ' は人件費の古い形（科目別部門集計表）です。今の形（期間集計表〈多元〉）を入れてください。' };
        if (hm.indexOf('帳票種別') >= 0) return { name: name, error: name + ' は③部門別集計表の Excel です。ガリレオから CSV で書き出した物を入れてください。' };
      }
      return { name: name, error: name + ' は、元データ4本のどれにも当たりませんでした（1枚目のシートの見出しで見分けています）。' };
    } catch (e) {
      return { name: name, error: e.userMessage || (name + ' を読めませんでした（' + e.message + '）。') };
    }
  }
  function withLabel(name, d) { d.name = name; d.label = KIND_LABEL[d.kind]; return d; }

  /** まとめて入れたファイル → { files, byKind: {sales, cost, personnel, labor}, month, missing, problems }。月は ②④⑤ がそろっていること */
  async function readAll(list) {
    var files = [];
    for (var i = 0; i < list.length; i++) files.push(await readFile(list[i]));
    return combine(files);
  }
  /** 読んだファイル（readFile の結果）を、役目ごとにまとめて月をそろえる（画面は1本ずつ読んでから、これでまとめる＝入れ直しのたびに全部を読み直さない） */
  function combine(files) {
    var byKind = {}; var problems = [];
    files.forEach(function (f) {
      if (f.error) { problems.push(f.error); return; }
      if (byKind[f.kind]) { problems.push(KIND_LABEL[f.kind] + ' が2本あります（' + byKind[f.kind].name + '・' + f.name + '）。1本にしてください。'); return; }
      byKind[f.kind] = f;
    });
    var months = {};
    ['sales', 'personnel', 'labor'].forEach(function (k) {
      var f = byKind[k]; if (!f) return;
      (months[f.month] = months[f.month] || []).push(KIND_LABEL[k] + '＝' + f.month.replace('.', '年') + '月');
    });
    var keys = Object.keys(months);
    if (keys.length > 1) problems.push('月がそろっていません: ' + keys.map(function (k) { return months[k].join('・'); }).join(' ／ ') + '。同じ月の元データを入れてください。');
    var missing = ['sales', 'cost', 'personnel', 'labor'].filter(function (k) { return !byKind[k]; }).map(function (k) { return KIND_LABEL[k]; });
    return { files: files, byKind: byKind, month: keys.length === 1 ? keys[0] : null, missing: missing, problems: problems };
  }

  var api = { readFile: readFile, readAll: readAll, combine: combine, parseCsv: parseCsv, KIND_LABEL: KIND_LABEL, _internal: { salesDept: salesDept, laborDept: laborDept, PERIOD_DEPT: PERIOD_DEPT, PERIOD_OTHER: PERIOD_OTHER } };
  if (isNode) module.exports = api; else root.BumonInputs = api;
})(typeof window !== 'undefined' ? window : globalThis);
