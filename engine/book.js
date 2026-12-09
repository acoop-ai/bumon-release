// 検討表の本（xlsx）を、シートごとに開く・写す・消す・式の答えを入れる・保存する部品（外の部品なし）。
//   触らないシートは中身（XML）をそのまま残す（前の月の式の答えも残る）。
//   書く: シートの並び（workbook.xml）・つながり（rels）・型（[Content_Types].xml）・シート名の一覧（app.xml）・絞り込みの名前を、今のシートから作り直す。
//   式の計算の順の表（calcChain）は外す（式を値に替えたセルが残ると Excel が開けない）。開いたときに計算し直す印（fullCalcOnLoad）を付ける。
(function (root) {
  'use strict';
  var isNode = typeof module !== 'undefined' && module.exports;
  var Zip = isNode ? require('./zip.js') : root.YakuinZip;
  var X = isNode ? require('./xlsx.js') : root.YakuinXlsx;
  var F = isNode ? require('./formula.js') : root.YakuinFormula;

  var td = new TextDecoder('utf-8');
  var te = new TextEncoder();
  var WS_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';
  var WS_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
  function fail(msg) { return X.fail(msg); }

  /** 本を開く → { names(), has(name), model(name), clone(src, dst), remove(name), setActive(name), compute(name), save() } */
  async function openWorkbook(bytes) {
    var book = await X.openBook(bytes); // 中身を全部解いて持つ
    var files = book.files;
    var text = function (n) { return files.has(n) ? td.decode(files.get(n)) : null; };
    var wbXml = text('xl/workbook.xml');
    var relsXml = text('xl/_rels/workbook.xml.rels') || '';
    var relMap = {}; var rr = /<Relationship\b([^>]*?)\/>/g; var mr;
    while ((mr = rr.exec(relsXml))) { var ra = X.attrsOf(mr[1]); relMap[ra.Id] = ra; }
    var sheets = []; var re = /<sheet\b([^>]*?)\/>/g; var m;
    while ((m = re.exec(wbXml))) {
      var a = X.attrsOf(m[1]);
      var t = ((relMap[a['r:id']] || {}).Target || '').replace(/^\//, '');
      sheets.push({ name: a.name, sheetId: Number(a.sheetId), rid: a['r:id'], state: a.state || 'visible', path: t.startsWith('xl/') ? t : 'xl/' + t, model: null, xml: null });
    }
    if (!sheets.length) throw fail('検討表にシートがありません。');
    var oldNames = sheets.map(function (s) { return s.name; });
    var bv = /<workbookView\b[^>]*\bactiveTab="(\d+)"/.exec(wbXml);
    var activeName = (sheets[bv ? Number(bv[1]) : 0] || sheets[0]).name;
    var removedPaths = [];

    function find(name) { for (var i = 0; i < sheets.length; i++) if (sheets[i].name === name) return sheets[i]; return null; }
    function need(name) { var s = find(name); if (!s) throw fail('検討表に「' + name + '」シートがありません。'); return s; }
    function sheetXml(s) { return s.model ? s.model.toXml() : (s.xml !== null ? s.xml : text(s.path)); }
    function model(name) {
      var s = need(name);
      if (!s.model) { s.model = new X.SheetModel(sheetXml(s)); s.xml = null; }
      return s.model;
    }
    function editHead(s, fn) { if (s.model) s.model.head = fn(s.model.head); else s.xml = fn(sheetXml(s)); }

    /** src を写して dst を後ろに足す（中身・書式・幅・固定・絞り込み・タブの色もそのまま） */
    function clone(src, dst) {
      if (find(dst)) throw fail('「' + dst + '」シートはもうあります。');
      var s = need(src);
      var xml = sheetXml(s)
        .replace(/(<worksheet\b[^>]*?)\s+xr:uid="[^"]*"/, '$1')     // 写しに同じ番号を持たせない
        .replace(/(<autoFilter\b[^>]*?)\s+xr:uid="[^"]*"/, '$1')
        .replace(/\s+tabSelected="1"/, '');
      var used = {};
      sheets.forEach(function (x) { used[x.path] = 1; });
      files.forEach(function (v, k) { used[k] = 1; });
      var n = 1; while (used['xl/worksheets/sheet' + n + '.xml']) n++;
      var maxId = Math.max.apply(null, sheets.map(function (x) { return x.sheetId; }));
      var rels = 'xl/worksheets/_rels/' + s.path.split('/').pop() + '.rels';
      if (files.has(rels)) files.set('xl/worksheets/_rels/sheet' + n + '.xml.rels', files.get(rels));
      sheets.push({ name: dst, sheetId: maxId + 1, rid: nextRid(), state: 'visible', path: 'xl/worksheets/sheet' + n + '.xml', model: null, xml: xml });
    }
    function nextRid() {
      var ids = Object.keys(relMap).concat(sheets.map(function (x) { return x.rid; }));
      var mx = 0; ids.forEach(function (id) { var k = /^rId(\d+)$/.exec(id); if (k) mx = Math.max(mx, Number(k[1])); });
      return 'rId' + (mx + 1);
    }
    function remove(name) {
      var i = sheets.indexOf(need(name));
      removedPaths.push(sheets[i].path);
      sheets.splice(i, 1);
      if (activeName === name) activeName = sheets[0] ? sheets[0].name : null;
    }
    /** 開いたときに出すシート。ほかのシートの選び（tabSelected）は外す */
    function setActive(name) {
      need(name); activeName = name;
      sheets.forEach(function (s) {
        var want = s.name === name;
        var has = /<sheetView\b[^>]*\btabSelected="1"/.test(s.model ? s.model.head : sheetXml(s));
        if (has === want) return;
        editHead(s, function (x) { return want ? x.replace(/<sheetView\b/, '<sheetView tabSelected="1"') : x.replace(/\s+tabSelected="1"/, ''); });
      });
    }
    /** タブの色を外す（今の月だけに色を付けるため） */
    function clearTabColor(name) {
      editHead(need(name), function (x) { return x.replace(/<tabColor\b[^>]*\/>/, ''); });
    }

    /** 共有の式（t="shared"）を、セルごとの式に開く。値を書き込む前に開く（親の式のセルに値を書くと子が壊れるため） */
    function expandShared(name) {
      var md = model(name); var masters = {};
      var isShared = function (c) { return c.f !== null && c.fAttrs && /\bt="shared"/.test(c.fAttrs); };
      md.rows.forEach(function (row) {
        row.cells.forEach(function (c) {
          if (!isShared(c)) return;
          var si = (/\bsi="(\d+)"/.exec(c.fAttrs) || [])[1];
          if (c.f !== '' && /\bref="/.test(c.fAttrs)) masters[si] = { f: c.f, r: row.r, c: c.c };
        });
      });
      var n = 0;
      md.rows.forEach(function (row) {
        row.cells.forEach(function (c) {
          if (!isShared(c)) return;
          var si = (/\bsi="(\d+)"/.exec(c.fAttrs) || [])[1];
          var ms = masters[si];
          if (!ms) throw fail('「' + name + '」シートの式（' + c.ref + '）の元の式が見つかりません。');
          if (c.f === '') c.f = F.translate(ms.f, row.r - ms.r, c.c - ms.c);
          c.fAttrs = ''; c.dirty = true; row.dirty = true; n++;
        });
      });
      return n;
    }

    /** シートの式の答えをすべて計算して入れる。答え: 数・#DIV/0! など */
    function compute(name) {
      var md = model(name);
      var map = new Map();
      md.rows.forEach(function (row) { row.cells.forEach(function (c) { map.set(row.r * 100000 + c.c, c); }); });
      var memo = new Map(); var busy = new Set(); var count = 0, errors = 0;
      function get(r, c) {
        var key = r * 100000 + c; var cell = map.get(key);
        if (!cell) return null;
        if (cell.f === null) {
          var v = X.valueOf(book, cell);
          return (v && typeof v === 'object' && v.error) ? v.error : v;
        }
        if (memo.has(key)) return memo.get(key);
        if (busy.has(key)) throw fail('「' + name + '」シートの式（' + cell.ref + '）が自分を参照しています。');
        var tree;
        try { tree = F.xlParse(cell.f); } catch (e) { throw fail('「' + name + '」シートの式（' + cell.ref + ' =' + cell.f + '）は計算できない形です（' + e.message + '）。'); }
        busy.add(key);
        var out = F.evaluateExcel(cell.f, get, tree);
        busy.delete(key);
        memo.set(key, out);
        return out;
      }
      md.rows.forEach(function (row) {
        row.cells.forEach(function (c) {
          if (c.f === null) return;
          var v = get(row.r, c.c);
          if (typeof v === 'number') { c.t = undefined; c.v = String(v); }
          else if (typeof v === 'boolean') { c.t = 'b'; c.v = v ? '1' : '0'; }
          else if (F.isErr(v)) { c.t = 'e'; c.v = v; errors++; }
          else { c.t = 'str'; c.v = String(v); }
          c.dirty = true; row.dirty = true; count++;
        });
      });
      return { formulas: count, errors: errors };
    }

    /** 保存 → xlsx の bytes */
    async function save(opts) {
      opts = opts || {};
      var out = new Map(files);
      removedPaths.forEach(function (p) {
        if (sheets.some(function (s) { return s.path === p; })) return;
        out.delete(p); out.delete('xl/worksheets/_rels/' + p.split('/').pop() + '.rels');
      });
      sheets.forEach(function (s) { if (s.model || s.xml !== null) out.set(s.path, te.encode(sheetXml(s))); });
      // workbook.xml: シートの並び・絞り込みの名前・開くシート・計算の印
      var activeIdx = Math.max(0, sheets.findIndex(function (s) { return s.name === activeName; }));
      var sheetsXml = '<sheets>' + sheets.map(function (s) {
        return '<sheet name="' + X.esc(s.name) + '" sheetId="' + s.sheetId + '"' + (s.state !== 'visible' ? ' state="' + s.state + '"' : '') + ' r:id="' + s.rid + '"/>';
      }).join('') + '</sheets>';
      var w = wbXml.replace(/<sheets>[\s\S]*?<\/sheets>/, sheetsXml);
      var keep = [];
      var dn = /<definedNames>([\s\S]*?)<\/definedNames>/.exec(wbXml);
      if (dn) {
        var red = /<definedName\b([^>]*)>([\s\S]*?)<\/definedName>/g; var md2;
        while ((md2 = red.exec(dn[1]))) {
          var da = X.attrsOf(md2[1]);
          if (da.name === '_xlnm._FilterDatabase') continue; // 下で作り直す
          if (da.localSheetId !== undefined) {
            var nm = oldNames[Number(da.localSheetId)];
            var ni = sheets.findIndex(function (s) { return s.name === nm; });
            if (ni < 0) continue;
            keep.push(md2[0].replace(/localSheetId="\d+"/, 'localSheetId="' + ni + '"'));
          } else keep.push(md2[0]);
        }
      }
      var fdb = [];
      sheets.forEach(function (s, i) {
        var af = /<autoFilter\b[^>]*\bref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/.exec(sheetXml(s));
        if (af) fdb.push('<definedName name="_xlnm._FilterDatabase" localSheetId="' + i + '" hidden="1">\'' + X.esc(s.name).replace(/'/g, "''") + '\'!$' + af[1] + '$' + af[2] + ':$' + af[3] + '$' + af[4] + '</definedName>');
      });
      var dnList = fdb.concat(keep);
      var dnXml = dnList.length ? '<definedNames>' + dnList.join('') + '</definedNames>' : '';
      if (dn) w = w.replace(/<definedNames>[\s\S]*?<\/definedNames>/, dnXml);
      else if (dnXml) w = w.replace('</sheets>', '</sheets>' + dnXml);
      w = w.replace(/(<workbookView\b[^>]*?)\s+activeTab="\d+"/, '$1').replace(/(<workbookView\b[^>]*?)\s+firstSheet="\d+"/, '$1');
      w = w.replace(/<workbookView\b/, '<workbookView firstSheet="' + Math.max(0, activeIdx - 6) + '" activeTab="' + activeIdx + '"');
      if (opts.fullCalcOnLoad !== false) {
        if (/<calcPr\b/.test(w)) w = w.replace(/<calcPr\b([^>]*?)\s*(\/?)>/, function (all, at, sl) { return '<calcPr' + at.replace(/\s+fullCalcOnLoad="[^"]*"/, '') + ' fullCalcOnLoad="1"' + (sl ? '/' : '') + '>'; });
        else w = w.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
      }
      out.set('xl/workbook.xml', te.encode(w));
      // rels: シートを今の並びで・計算の順の表を外す
      var relsOut = Object.keys(relMap).filter(function (id) {
        var r = relMap[id];
        return r.Type !== WS_TYPE && !/calcChain/.test(r.Type || '');
      }).map(function (id) { var r = relMap[id]; return '<Relationship Id="' + id + '" Type="' + r.Type + '" Target="' + X.esc(r.Target) + '"/>'; });
      sheets.forEach(function (s) { relsOut.push('<Relationship Id="' + s.rid + '" Type="' + WS_TYPE + '" Target="' + s.path.replace(/^xl\//, '') + '"/>'); });
      out.set('xl/_rels/workbook.xml.rels', te.encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + relsOut.join('') + '</Relationships>'));
      out.delete('xl/calcChain.xml');
      // [Content_Types].xml
      var ct = text('[Content_Types].xml')
        .replace(/<Override\b[^>]*PartName="\/xl\/calcChain\.xml"[^>]*\/>/, '')
        .replace(/<Override\b[^>]*PartName="\/xl\/worksheets\/sheet\d+\.xml"[^>]*\/>/g, '');
      ct = ct.replace('</Types>', sheets.map(function (s) { return '<Override PartName="/' + s.path + '" ContentType="' + WS_CT + '"/>'; }).join('') + '</Types>');
      out.set('[Content_Types].xml', te.encode(ct));
      // app.xml: シート名の一覧
      var app = text('docProps/app.xml');
      if (app) {
        var hp = '<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>ワークシート</vt:lpstr></vt:variant><vt:variant><vt:i4>' + sheets.length + '</vt:i4></vt:variant></vt:vector></HeadingPairs>';
        var tp = '<TitlesOfParts><vt:vector size="' + sheets.length + '" baseType="lpstr">' + sheets.map(function (s) { return '<vt:lpstr>' + X.esc(s.name) + '</vt:lpstr>'; }).join('') + '</vt:vector></TitlesOfParts>';
        app = app.replace(/<HeadingPairs>[\s\S]*?<\/HeadingPairs>/, '').replace(/<TitlesOfParts>[\s\S]*?<\/TitlesOfParts>/, '');
        app = /<\/ScaleCrop>/.test(app) ? app.replace('</ScaleCrop>', '</ScaleCrop>' + hp + tp) : app.replace('</Properties>', hp + tp + '</Properties>');
        out.set('docProps/app.xml', te.encode(app));
      }
      if (book.sstXml !== null || (book.sstAdded && book.sstAdded.length)) out.set('xl/sharedStrings.xml', te.encode(X.sstXmlOut(book)));
      out.set('xl/styles.xml', te.encode(book.styles.toXml()));
      var order = ['[Content_Types].xml', '_rels/.rels'];
      var names = Array.from(out.keys()).sort(function (a, b) { var ia = order.indexOf(a), ib = order.indexOf(b); if (ia >= 0 || ib >= 0) return (ia < 0 ? 99 : ia) - (ib < 0 ? 99 : ib); return 0; });
      return Zip.writeZip(names.map(function (n) { return { name: n, bytes: out.get(n) }; }), { compress: opts.compress !== false, when: opts.when });
    }

    return {
      book: book,
      names: function () { return sheets.map(function (s) { return s.name; }); },
      has: function (name) { return !!find(name); },
      model: model, clone: clone, remove: remove, setActive: setActive, clearTabColor: clearTabColor,
      expandShared: expandShared, compute: compute, save: save,
      addString: function (t) { return X.addSst(book, t); },
      valueOf: function (cell) { return X.valueOf(book, cell); }
    };
  }

  var api = { openWorkbook: openWorkbook };
  if (isNode) module.exports = api; else root.BumonBook = api;
})(typeof window !== 'undefined' ? window : globalThis);
