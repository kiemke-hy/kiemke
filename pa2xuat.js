/* PA2 – Xuất file nhập liệu (1 sheet) + TH_KK + TON_SO, và phiếu kiểm kê theo khu vực × nhóm.
   Dùng ExcelJS. Chạy được trong trình duyệt (window.X2) và Node (module.exports). */
(function (root) {
  'use strict';
  var FN = 'Times New Roman';
  var F = function (o) { return Object.assign({ name: FN, size: 11 }, o || {}); };
  var thin = { style: 'thin', color: { argb: 'FF7F7F7F' } }, box = { top: thin, left: thin, bottom: thin, right: thin };
  var solid = function (hex) { return { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + hex } }; };
  var T = { acc: '2E8B6A', head: 'D5E8E0', mute: 'EFEFEF', input: 'FFF8E1' };
  var INT = '#,##0;[Red]-#,##0';
  var ENTRY = ['Số phiếu', 'Số nhóm', 'STT', 'Mã dòng', 'Khu vực', 'Kho', 'D-Ô-T', 'Dãy', 'Ô', 'Tầng', 'Mã hàng', 'Mã đánh lại', 'Mã chốt', 'Tên hàng hóa', 'ĐVT', 'Quy cách', 'SL kiểm kê nhóm 1', 'SL kiểm kê nhóm 2', 'So sánh 1 (N1 - N2)', 'SL chốt lần 1', 'SL chốt lần 2', 'SL chốt', 'Ghi chú', 'Có trong TH_KK', 'Dòng gốc'];
  var DEFAULT_SIGN = ['Người đếm', 'Người ghi chép', 'Thủ kho', 'Quản lý kho', 'Giám đốc', 'Đại diện kế toán', 'Đại diện kiểm toán (nếu có)'];
  function colL(n) { var s = ''; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
  var EC = {}; ENTRY.forEach(function (n, i) { EC[n] = colL(i + 1); });
  function hdrRow(r, h) { r.height = h || 30; r.eachCell({ includeEmpty: false }, function (c) { c.font = F({ bold: true, size: 10 }); c.fill = solid(T.head); c.border = box; c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; }); }
  function put(ws, ref, v, st) {
    st = st || {}; var p = ref.split(':'); if (p[1]) ws.mergeCells(ref);
    var c = ws.getCell(p[0]); c.value = v; c.font = F(st.font); if (st.alignment) c.alignment = st.alignment; if (st.fill) c.fill = st.fill; if (st.border) c.border = st.border; if (st.numFmt) c.numFmt = st.numFmt; return c;
  }
  function kvSort(a, b) { var x = /(\d+)/.exec(a), y = /(\d+)/.exec(b); return x && y && String(a).replace(/\d+/, '') === String(b).replace(/\d+/, '') ? x[1] - y[1] : String(a).localeCompare(String(b), 'vi'); }
  function up(s) { return String(s == null ? '' : s).trim().toUpperCase(); }
  function khoLabel(k) { return /l[eẻ]/i.test(String(k || '')) ? 'Lẻ' : 'Chẵn'; }
  function fmtExpr(bt) { return String(bt || '').split('|').filter(String).map(function (c) { return c.split('×').join('×'); }).join(' + '); }

  /* ---------- Gom bản ghi thành các dòng: mỗi (D-Ô-T, mã chốt) của một dãy là một dòng ---------- */
  // groups: [1,2] hoặc [g] khi in phiếu cho 1 nhóm
  function buildEntries(data, dmMap, groups) {
    var linesByDay = {}, recsByDay = {};
    data.lines.forEach(function (l) { (linesByDay[l.day] = linesByDay[l.day] || []).push(l); });
    data.recs.forEach(function (r) { if (!groups || groups.indexOf(+r.nhom) >= 0) (recsByDay[r.day] = recsByDay[r.day] || []).push(r); });
    var out = [], kvs = data.kvs.slice().sort(function (a, b) { return kvSort(a.kv, b.kv); });
    kvs.forEach(function (K) {
      K.days.forEach(function (day) {
        var L = (linesByDay[day] || []).slice().sort(function (a, b) { return a.stt - b.stt; });
        if (!L.length) return;
        var soNhom = L[0].soNhom, lineBy = {}, baseByDot = {}, E = {}, order = [], seq = 0;
        L.forEach(function (l) { lineBy[l.maDong] = l; if (!baseByDot[l.dot]) baseByDot[l.dot] = l; });
        var ent = function (dot, mc) {
          var k = dot + '|' + mc;
          if (!E[k]) { E[k] = { k: k, dot: dot, mc: mc, n: {}, seen: {}, ex: {}, notes: [], qc: [], plan: null, redo: null, redos: [], ps: '', isPs: false, stt: 1e9, seq: seq++, kho: '', o: '', tang: '', ai: {} }; order.push(E[k]); }
          return E[k];
        };
        var note = function (e, t) { if (e.notes.indexOf(t) < 0) e.notes.push(t); };
        L.forEach(function (l) { var e = ent(l.dot, up(l.ma)); if (!e.plan) e.plan = l; e.stt = Math.min(e.stt, l.stt); e.kho = l.kho; e.o = l.o; e.tang = l.tang; });
        var daySeen = {};
        (recsByDay[day] || []).forEach(function (r) {
          var mc = up(r.maDoi || r.ma), line = r.loai === 'plan' ? lineBy[r.maDong] : null, e = ent(r.dot, mc), g = +r.nhom;
          daySeen[g] = 1;
          if (line) {
            e.stt = Math.min(e.stt, line.stt); e.kho = e.kho || line.kho; e.o = e.o || line.o; e.tang = e.tang || line.tang;
            if (up(r.maDoi)) { e.redo = e.redo || line; if (e.redos.indexOf(line) < 0) e.redos.push(line); note(e, line.ma ? 'Đánh lại (mã trên danh sách: ' + line.ma + ')' : 'Mã thực tế (ô chưa có mã trên danh sách)'); }
            else if (!e.plan) e.plan = line;
          } else {
            var base = baseByDot[r.dot]; e.stt = Math.min(e.stt, base ? base.stt + 0.5 : 9999);
            e.isPs = true; if (!e.ps) e.ps = r.maDong || ''; note(e, 'Phát sinh');
            e.kho = e.kho || (base ? base.kho : (L[0].kho || '')); e.o = e.o || r.o || ''; e.tang = e.tang || r.tang || '';
          }
          e.seen[g] = 1;
          e.n[g] = (e.n[g] || 0) + (r.tt === 'ghi' ? (+r.tong || 0) : 0);
          if (r.tt === 'ghi') (e.ex[g] = e.ex[g] || []).push(fmtExpr(r.bt));
          if (r.tt === 'khong') note(e, 'Không có hàng');
          if (r.tt === 'trong') note(e, 'Ô trống');
          String(r.qc || '').split(';').forEach(function (q) { q = q.trim(); if (q && e.qc.indexOf(q) < 0) e.qc.push(q); });
          if (r.ten) e.ai[r.ten] = 1;
        });
        // dòng gốc đã được cả 2 nhóm đánh lại sang mã khác → gộp: 1 dòng mang Mã dòng + Mã hàng gốc + Mã đánh lại
        order.forEach(function (e) {
          e.redos.forEach(function (ln) {
            var orig = E[ln.dot + '|' + up(ln.ma)];
            if (orig && orig !== e && orig.plan === ln && !Object.keys(orig.seen).length) { orig.dead = true; if (!e.own) { e.plan = ln; e.own = true; } }
          });
        });
        order.filter(function (e) { return !e.dead; }).sort(function (a, b) { return a.stt - b.stt || a.seq - b.seq; }).forEach(function (e) {
          var own = e.own ? e.plan : (e.plan && up(e.plan.ma) === e.mc ? e.plan : null);
          var d = dmMap[e.mc] || null, src = own || e.redo || e.plan || null;
          var n = {}, gs = groups || (soNhom === 2 ? [1, 2] : [1]);
          gs.forEach(function (g) { n[g] = e.seen[g] ? Math.round(e.n[g] * 1000) / 1000 : (daySeen[g] ? 0 : null); });
          if (!Object.keys(e.seen).length && own && !own.ma) { /* ô trống chưa ai ghi */ }
          out.push({
            kv: K.kv, day: day, phieu: L[0].phieu, soNhom: soNhom, maDong: own ? own.maDong : (e.ps || ''),
            kho: e.kho || L[0].kho || '', dot: e.dot, o: e.o, tang: e.tang,
            maHang: own ? (own.ma || '') : (e.isPs ? e.mc : ''), maDoi: own ? (e.mc !== up(own.ma) ? e.mc : '') : (e.isPs ? '' : e.mc),
            mc: e.mc, ten: d ? d.ten : (src && src.ma === e.mc ? src.ten : (e.mc ? '(ngoài danh mục)' : '')), dvt: d ? d.dvt : (src && src.ma === e.mc ? src.dvt : ''),
            qc: e.qc.join('; '), n: n, ex: e.ex, notes: e.notes, src: own ? own.src : '', empty: !e.mc, counted: Object.keys(e.seen).length > 0, ai: Object.keys(e.ai)
          });
        });
      });
    });
    return out;
  }

  /* ---------- File nhập liệu PA2: 1 sheet NHAP_LIEU + TH_KK + TON_SO + DM + _META ---------- */
  function entryWorkbook(ExcelJS, data, dmRows, stock, opt) {
    opt = opt || {};
    if (!stock && data.ton && data.ton.length) {
      var kh0 = []; data.ton.forEach(function (t) { if (kh0.indexOf(t.kho) < 0) kh0.push(t.kho); });
      stock = { rows: data.ton, khos: kh0.sort() };
    }
    var dmMap = {}; dmRows.forEach(function (r) { dmMap[up(r[0])] = { ma: up(r[0]), ten: r[1], dvt: r[2], qc: r[3], th: r[4], nc: r[5] }; });
    var rows = buildEntries(data, dmMap, null);
    var wb = new ExcelJS.Workbook(); wb.creator = 'Kiểm kê PA2'; wb.calcProperties = { fullCalcOnLoad: true };
    var ws = wb.addWorksheet('NHAP_LIEU', { views: [{ state: 'frozen', xSplit: 4, ySplit: 1 }] });
    var W = [10, 7, 6, 15, 8, 7, 15, 9, 6, 7, 16, 16, 16, 40, 7, 9, 12, 12, 11, 11, 11, 11, 34, 9, 12];
    ws.columns = W.map(function (w, i) { return { header: ENTRY[i], width: w }; });
    hdrRow(ws.getRow(1), 36);
    var ci = function (n) { return ENTRY.indexOf(n) + 1; };
    var r = 2, prevPh = '', stt = 0;
    rows.forEach(function (e) {
      if (e.phieu !== prevPh) stt = 0; stt++;
      var row = ws.getRow(r), two = e.soNhom === 2;
      var ex1 = (e.ex[1] || []).join(' + '), ex2 = (e.ex[2] || []).join(' + ');
      var gc = e.notes.slice();
      if (ex1 || ex2) gc.push(two ? 'N1: ' + (ex1 || '—') + ' | N2: ' + (ex2 || '—') : ex1);
      row.values = [e.phieu, e.soNhom, stt, e.maDong || null, e.kv, e.kho || null, e.dot || null, e.day, e.o || null, e.tang || null, e.maHang || null, e.maDoi || null, e.mc || null,
        e.ten || null, e.dvt || null, e.qc || null, e.n[1] == null ? null : e.n[1], two && e.n[2] != null ? e.n[2] : null, null, null, null, null, gc.join(' · ') || null, null, e.src || null];
      var n1 = EC['SL kiểm kê nhóm 1'] + r, n2 = EC['SL kiểm kê nhóm 2'] + r, g = EC['Số nhóm'] + r;
      row.getCell(ci('So sánh 1 (N1 - N2)')).value = { formula: 'IF(AND(' + g + '=2,ISNUMBER(' + n1 + '),ISNUMBER(' + n2 + ')),' + n1 + '-' + n2 + ',"")' };
      row.getCell(ci('SL chốt lần 1')).value = { formula: 'IF(' + g + '=2,IF(AND(ISNUMBER(' + n1 + '),ISNUMBER(' + n2 + '),' + n1 + '=' + n2 + '),' + n1 + ',""),IF(ISNUMBER(' + n1 + '),' + n1 + ',""))' };
      row.getCell(ci('SL chốt')).value = { formula: 'IF(ISNUMBER(' + EC['SL chốt lần 2'] + r + '),' + EC['SL chốt lần 2'] + r + ',' + EC['SL chốt lần 1'] + r + ')' };
      row.getCell(ci('Có trong TH_KK')).value = { formula: 'IF(' + EC['Mã chốt'] + r + '="","",IF(COUNTIF(TH_KK!$A:$A,' + EC['Mã chốt'] + r + ')>0,"Có","Chưa"))' };
      for (var c = 1; c <= ENTRY.length; c++) {
        var cell = row.getCell(c); cell.font = F({ size: 10.5 });
        if (c === ci('SL chốt lần 2')) cell.fill = solid(T.input);
        if (!two && c === ci('SL kiểm kê nhóm 2')) cell.fill = solid(T.mute);
        if (c >= ci('SL kiểm kê nhóm 1') && c <= ci('SL chốt')) cell.numFmt = 'General';
      }
      if (e.phieu !== prevPh) for (var c2 = 1; c2 <= ENTRY.length; c2++) row.getCell(c2).border = { top: { style: 'medium', color: { argb: 'FF' + T.acc } } };
      prevPh = e.phieu; r++;
    });
    var R0 = r, NB = opt.blankRows == null ? 300 : opt.blankRows;
    (function () { var kh = opt.khos && opt.khos.length ? opt.khos : (stock ? stock.khos : []), s = {}; rows.forEach(function (e) { if (e.mc) s[e.mc] = 1; }); if (stock) stock.rows.forEach(function (t) { if (kh.indexOf(t.kho) >= 0) s[t.ma] = 1; }); opt._thN = Object.keys(s).length; })();
    var kvAll = (data.allKvs || []).slice(); rows.forEach(function (e) { if (kvAll.indexOf(e.kv) < 0) kvAll.push(e.kv); }); kvAll.sort(kvSort);
    var dsN = 1 + (function () { var s = {}; data.lines.forEach(function (l) { s[l.dot] = 1; }); return Object.keys(s).length; })();
    var IN = 'E8F1FB';
    for (var b = 0; b < NB; b++, r++) {
      var row2 = ws.getRow(r), G = '$' + EC['D-Ô-T'] + r, Kc = '$' + EC['Mã hàng'] + r, Lc = '$' + EC['Mã đánh lại'] + r, Mc = '$' + EC['Mã chốt'] + r, H = '$' + EC['Dãy'] + r;
      var n1b = EC['SL kiểm kê nhóm 1'] + r, n2b = EC['SL kiểm kê nhóm 2'] + r, gb = EC['Số nhóm'] + r;
      var lk = function (col, parse) { return { formula: 'IF(' + G + '="","",IFERROR(INDEX(DS!$' + col + ':$' + col + ',MATCH(' + G + ',DS!$A:$A,0))&"",' + parse + '))' }; };
      row2.getCell(ci('Dãy')).value = lk('B', 'IFERROR(LEFT(' + G + ',FIND("-",' + G + ')-1),' + G + ')');
      row2.getCell(ci('Ô')).value = lk('C', 'IFERROR(MID(' + G + ',FIND("-",' + G + ')+1,FIND("-",' + G + ',FIND("-",' + G + ')+1)-FIND("-",' + G + ')-1),"")');
      row2.getCell(ci('Tầng')).value = lk('D', 'IFERROR(MID(' + G + ',FIND("-",' + G + ',FIND("-",' + G + ')+1)+1,10),"")');
      row2.getCell(ci('Kho')).value = { formula: 'IF(' + H + '="","",IFERROR(INDEX(DS!$E:$E,MATCH(' + H + ',DS!$B:$B,0)),""))' };
      row2.getCell(ci('Mã chốt')).value = { formula: 'IF(' + Lc + '<>"",' + Lc + ',IF(' + Kc + '<>"",' + Kc + ',""))' };
      row2.getCell(ci('Tên hàng hóa')).value = { formula: 'IF(' + Mc + '="","",IFERROR(VLOOKUP(' + Mc + ',DM!$A:$B,2,FALSE),"(ngoài danh mục)"))' };
      row2.getCell(ci('ĐVT')).value = { formula: 'IF(' + Mc + '="","",IFERROR(VLOOKUP(' + Mc + ',DM!$A:$C,3,FALSE),""))' };
      row2.getCell(ci('So sánh 1 (N1 - N2)')).value = { formula: 'IF(AND(' + gb + '=2,ISNUMBER(' + n1b + '),ISNUMBER(' + n2b + ')),' + n1b + '-' + n2b + ',"")' };
      row2.getCell(ci('SL chốt lần 1')).value = { formula: 'IF(' + gb + '=2,IF(AND(ISNUMBER(' + n1b + '),ISNUMBER(' + n2b + '),' + n1b + '=' + n2b + '),' + n1b + ',""),IF(ISNUMBER(' + n1b + '),' + n1b + ',""))' };
      row2.getCell(ci('SL chốt')).value = { formula: 'IF(ISNUMBER(' + EC['SL chốt lần 2'] + r + '),' + EC['SL chốt lần 2'] + r + ',' + EC['SL chốt lần 1'] + r + ')' };
      row2.getCell(ci('Có trong TH_KK')).value = { formula: 'IF(' + Mc + '="","",IF(COUNTIF(TH_KK!$A:$A,' + Mc + ')>0,"Có","Chưa"))' };
      for (var c5 = 1; c5 <= ENTRY.length; c5++) {
        var cl5 = row2.getCell(c5); cl5.font = F({ size: 10.5 });
        if (['Khu vực', 'D-Ô-T', 'Mã hàng', 'Mã đánh lại', 'SL kiểm kê nhóm 1', 'SL chốt lần 2', 'Ghi chú', 'Số nhóm'].indexOf(ENTRY[c5 - 1]) >= 0) cl5.fill = solid(IN);
      }
      if (b === 0) for (var c6 = 1; c6 <= ENTRY.length; c6++) row2.getCell(c6).border = { top: { style: 'medium', color: { argb: 'FF2F6FB0' } } };
    }
    if (NB) {
      var rb = R0 + ':' + (R0 + NB - 1), rng = function (n) { return EC[n] + R0 + ':' + EC[n] + (R0 + NB - 1); };
      ws.dataValidations.add(rng('Khu vực'), { type: 'list', allowBlank: true, showErrorMessage: true, errorTitle: 'Khu vực', error: 'Chọn khu vực trong danh sách', formulae: ['"' + kvAll.join(',') + '"'] });
      ws.dataValidations.add(rng('D-Ô-T'), { type: 'list', allowBlank: true, showErrorMessage: true, errorStyle: 'warning', errorTitle: 'Vị trí mới', error: 'Vị trí không có trong danh sách vị trí – vẫn ghi được (bấm Yes). Gõ dạng A07-01-1.', formulae: ['DS!$A$2:$A$' + dsN] });
      ws.dataValidations.add(rng('Mã hàng'), { type: 'list', allowBlank: true, showErrorMessage: true, errorStyle: 'warning', errorTitle: 'Mã mới', error: 'Mã không có trong TH_KK – vẫn ghi được (bấm Yes).', formulae: ['TH_KK!$A$6:$A$' + (5 + Math.max(1, opt._thN || 6000))] });
      ws.dataValidations.add(rng('Số nhóm'), { type: 'list', allowBlank: true, formulae: ['"1,2"'] });
      ws.getCell(EC['Số phiếu'] + R0).value = 'NHẬP THÊM'; ws.getCell(EC['Số phiếu'] + R0).font = F({ bold: true, size: 10, color: { argb: 'FF2F6FB0' } });
    }
    var R = Math.max(2, r - 1);
    ['SL kiểm kê nhóm 1', 'SL kiểm kê nhóm 2', 'SL chốt lần 1', 'SL chốt lần 2'].forEach(function (h) {
      ws.dataValidations.add(EC[h] + '2:' + EC[h] + (R + 300), { type: 'decimal', operator: 'greaterThanOrEqual', allowBlank: true, showErrorMessage: true, errorTitle: 'Số lượng', error: 'Nhập số hoặc công thức, ví dụ =5*24+3', formulae: [0] });
    });
    var ss = EC['So sánh 1 (N1 - N2)'], c1 = EC['SL chốt lần 1'];
    ws.addConditionalFormatting({ ref: ss + '2:' + ss + R, rules: [{ type: 'expression', priority: 1, formulae: ['AND(ISNUMBER(' + ss + '2),' + ss + '2<>0)'], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFF6D5D1' } }, font: { color: { argb: 'FF9C2B20' }, bold: true } } }] });
    ws.addConditionalFormatting({ ref: c1 + '2:' + c1 + R, rules: [{ type: 'expression', priority: 2, formulae: ['AND(' + EC['Số nhóm'] + '2=2,ISNUMBER(' + EC['SL kiểm kê nhóm 1'] + '2),ISNUMBER(' + EC['SL kiểm kê nhóm 2'] + '2),NOT(ISNUMBER(' + c1 + '2)))'], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFBE3C4' } } } }] });
    var y = EC['Có trong TH_KK'];
    ws.addConditionalFormatting({ ref: y + '2:' + y + R, rules: [{ type: 'cellIs', operator: 'equal', priority: 3, formulae: ['"Chưa"'], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFBE3C4' } } } }] });
    ws.autoFilter = { from: 'A1', to: colL(ENTRY.length) + '1' };

    /* ---- TON_SO ---- */
    var khos = opt.khos && opt.khos.length ? opt.khos : (stock ? stock.khos : []);
    var tso = wb.addWorksheet('TON_SO', { views: [{ state: 'frozen', ySplit: 1 }] });
    tso.columns = [{ header: 'Mã', width: 18 }, { header: 'Tên', width: 44 }, { header: 'Kho', width: 9 }, { header: 'Số lượng', width: 13 }, { header: 'Giá trị', width: 16 }];
    hdrRow(tso.getRow(1), 26);
    var book = {};
    if (stock) stock.rows.forEach(function (s) {
      if (khos.indexOf(s.kho) < 0) return;
      tso.addRow([s.ma, s.ten, s.kho, s.sl, s.gt || 0]).font = F({ size: 10.5 });
      var b = book[s.ma] = book[s.ma] || { ma: s.ma, ten: s.ten, dvt: s.dvt, sl: 0, gt: 0 }; b.sl += s.sl; b.gt += s.gt || 0;
    });
    tso.getColumn(4).numFmt = 'General'; tso.getColumn(5).numFmt = INT;
    tso.autoFilter = { from: 'A1', to: 'E1' };

    /* ---- TH_KK ---- */
    var th = wb.addWorksheet('TH_KK', { views: [{ state: 'frozen', xSplit: 2, ySplit: 5 }] });
    var kvs = (data.allKvs || []).slice(); rows.forEach(function (e) { if (kvs.indexOf(e.kv) < 0) kvs.push(e.kv); }); kvs.sort(kvSort);
    var codes = {}, pos = {}, days = {};
    Object.keys(book).forEach(function (m) { codes[m] = 1; });
    rows.forEach(function (e) {
      if (!e.mc) return; codes[e.mc] = 1;
      var dl = days[e.mc] = days[e.mc] || []; if (dl.indexOf(e.day) < 0) dl.push(e.day);
      var tot = Math.max(e.n[1] || 0, e.n[2] || 0);
      if (tot > 0) { var p = pos[e.mc] = pos[e.mc] || { 'Chẵn': [], 'Lẻ': [] }, kl = khoLabel(e.kho); if (p[kl].indexOf(e.dot) < 0) p[kl].push(e.dot); }
    });
    var head = ['Mã chốt', 'Tên hàng hóa', 'Thương hiệu', 'ĐVT'].concat(khos.map(function (k) { return 'Tồn ' + k; }), ['Tổng sổ sách', 'SL kiểm kê'], kvs, ['Chênh lệch', 'Tình trạng', 'Đơn giá BQ', 'Giá trị chênh', 'Dãy', 'Vị trí kho Chẵn', 'Vị trí kho Lẻ']);
    var cK0 = 5, cTot = cK0 + khos.length, cKK = cTot + 1, cKV0 = cKK + 1, cDiff = cKV0 + kvs.length, cSt = cDiff + 1, cPr = cSt + 1, cVal = cPr + 1, cDay = cVal + 1, cPC = cDay + 1, cPL = cPC + 1;
    head.forEach(function (h, i) { th.getColumn(i + 1).width = { 1: 16, 2: 40, 3: 11, 4: 7 }[i + 1] || 12; });
    th.getColumn(cTot).width = 13; th.getColumn(cKK).width = 13; th.getColumn(cDiff).width = 12; th.getColumn(cSt).width = 10; th.getColumn(cVal).width = 19; th.getColumn(cPr).width = 13; th.getColumn(cDay).width = 22; th.getColumn(cPC).width = 34; th.getColumn(cPL).width = 34;
    var endT = colL(head.length);
    put(th, 'A1:' + endT + '1', 'TỔNG HỢP KIỂM KÊ — ' + (data.ky || ''), { font: { bold: true, size: 16, color: { argb: 'FFFFFFFF' } }, fill: solid(T.acc), alignment: { horizontal: 'center', vertical: 'middle' } });
    th.getRow(1).height = 34;
    put(th, 'A2:' + endT + '2', 'SL kiểm kê lấy từ cột "SL chốt" của sheet NHAP_LIEU (tự cập nhật khi gõ SL chốt lần 2). Tồn sổ lấy từ sheet TON_SO (dán tồn mới vào đó nếu sổ sách điều chỉnh). Lọc cột "Tình trạng" = Lệch để ra danh sách đi kiểm lại.', { font: { italic: true, size: 9.5 }, alignment: { horizontal: 'center', vertical: 'middle', wrapText: true } });
    th.getRow(2).height = 28;
    var hr = th.getRow(5); hr.values = head; hdrRow(hr, 34);
    var n0 = 6, rr = n0, NL = 'NHAP_LIEU!';
    var colRef = function (n) { return NL + '$' + EC[n] + ':$' + EC[n]; };
    Object.keys(codes).sort().forEach(function (m) {
      var d = dmMap[m] || {}, b = book[m] || { sl: 0, gt: 0 }, row = th.getRow(rr), p = pos[m] || { 'Chẵn': [], 'Lẻ': [] };
      var vals = [m, d.ten || b.ten || '', d.th || '', d.dvt || b.dvt || ''];
      khos.forEach(function (k) { vals.push({ formula: 'SUMIFS(TON_SO!$D:$D,TON_SO!$A:$A,$A' + rr + ',TON_SO!$C:$C,"' + k + '")' }); });
      vals.push(khos.length ? { formula: 'SUM(' + colL(cK0) + rr + ':' + colL(cTot - 1) + rr + ')' } : 0);
      vals.push({ formula: 'SUMIF(' + colRef('Mã chốt') + ',$A' + rr + ',' + colRef('SL chốt') + ')' });
      kvs.forEach(function (kv) { vals.push({ formula: 'SUMIFS(' + colRef('SL chốt') + ',' + colRef('Mã chốt') + ',$A' + rr + ',' + colRef('Khu vực') + ',"' + kv + '")' }); });
      vals.push({ formula: colL(cKK) + rr + '-' + colL(cTot) + rr });
      vals.push({ formula: 'IF(ROUND(' + colL(cDiff) + rr + ',3)<>0,"Lệch","Khớp")' });
      vals.push(b.sl ? Math.round(b.gt / b.sl) : 0);
      vals.push({ formula: colL(cDiff) + rr + '*' + colL(cPr) + rr });
      vals.push((days[m] || []).join(', ') || null);
      vals.push(p['Chẵn'].join(', ') || null); vals.push(p['Lẻ'].join(', ') || null);
      row.values = vals; row.font = F({ size: 10.5 });
      row.getCell(cDay).alignment = { wrapText: true, vertical: 'top' }; row.getCell(cPC).alignment = { wrapText: true, vertical: 'top' }; row.getCell(cPL).alignment = { wrapText: true, vertical: 'top' };
      rr++;
    });
    var n1 = Math.max(n0, rr - 1);
    put(th, 'A4', 'Tổng (theo bộ lọc)', { font: { bold: true } });
    for (var c3 = cK0; c3 <= cVal; c3++) if (c3 !== cSt && c3 !== cPr) { var cl = th.getCell(4, c3); cl.value = { formula: 'SUBTOTAL(9,' + colL(c3) + n0 + ':' + colL(c3) + (n1 + 500) + ')' }; cl.font = F({ bold: true }); cl.numFmt = INT; }
    for (var c4 = cK0; c4 <= cVal; c4++) if (c4 !== cSt) th.getColumn(c4).numFmt = INT;
    th.autoFilter = { from: { row: 5, column: 1 }, to: { row: 5, column: head.length } };
    th.addConditionalFormatting({ ref: colL(cDiff) + n0 + ':' + colL(cSt) + n1, rules: [{ type: 'expression', priority: 1, formulae: ['ROUND($' + colL(cDiff) + n0 + ',3)<>0'], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFF6D5D1' } }, font: { color: { argb: 'FF9C2B20' }, bold: true } } }] });

    /* ---- DS: danh sách vị trí (cho ô chọn D-Ô-T ở dòng nhập thêm) ---- */
    var ds = wb.addWorksheet('DS', { state: 'hidden' });
    ds.addRow(['D-Ô-T', 'Dãy', 'Ô', 'Tầng', 'Kho', 'Khu vực']);
    var seenDot = {}; data.lines.slice().sort(function (a, b) { return kvSort(a.kv, b.kv) || a.stt - b.stt; }).forEach(function (l) {
      if (seenDot[l.dot]) return; seenDot[l.dot] = 1; ds.addRow([l.dot, l.day, l.o || '', l.tang || '', l.kho || '', l.kv]);
    });
    /* ---- DM, _META ---- */
    var dm = wb.addWorksheet('DM', { state: 'hidden' });
    dm.addRow(['Mã', 'Tên', 'ĐVT', 'Quy cách', 'Thương hiệu', 'Nhóm chính']);
    dmRows.forEach(function (x) { dm.addRow([x[0], x[1], x[2], x[3] === '' || x[3] == null ? null : Number(x[3]), x[4], x[5]]); });
    var meta = wb.addWorksheet('_META', { state: 'veryHidden' });
    meta.getCell('A1').value = JSON.stringify({ v: 4, src: 'PA2', ky: data.ky, loai: 'all', khoBook: khos, kvs: kvs, sheets: [{ kv: 'Tất cả', sn: 'NHAP_LIEU' }], live: data.live || [] });
    [ws, th, tso].forEach(function (s) { s.properties.defaultRowHeight = 16; });
    return wb.xlsx.writeBuffer().then(function (buf) { return { buf: buf, nRows: rows.length, nCodes: Object.keys(codes).length, kvs: kvs }; });
  }

  /* ---------- Phiếu kiểm kê: mỗi khu vực × mỗi nhóm một sheet ---------- */
  var PW = [6, 15, 22, 7, 16, 16, 11, 22];
  var PSIGN = [[['A-B', 0], ['C-D', 1], ['E-F', 2], ['G-H', 3]], [['A-C', 4], ['D-F', 5], ['G-H', 6]]];
  function signRows(ws, r, titles) {
    var rr = r;
    PSIGN.forEach(function (grp) {
      grp.forEach(function (g) { if (titles[g[1]] == null) return; var ab = g[0].split('-'); put(ws, ab[0] + rr + ':' + ab[1] + rr, titles[g[1]], { font: { bold: true, size: 10.5 }, alignment: { horizontal: 'center', vertical: 'top', wrapText: true } }); });
      grp.forEach(function (g) { if (titles[g[1]] == null) return; var ab = g[0].split('-'); put(ws, ab[0] + (rr + 1) + ':' + ab[1] + (rr + 1), '(Ký, ghi rõ họ tên)', { font: { italic: true, size: 9 }, alignment: { horizontal: 'center', vertical: 'top' } }); });
      ws.getRow(rr).height = 18; ws.getRow(rr + 1).height = 14; ws.getRow(rr + 2).height = 46; rr += 3;
    });
    return rr;
  }
  function slipWorkbook(ExcelJS, data, dmRows, kvs, cfg) {
    cfg = cfg || {};
    var dmMap = {}; dmRows.forEach(function (r) { dmMap[up(r[0])] = { ma: up(r[0]), ten: r[1], dvt: r[2] }; });
    var titles = cfg.sign && cfg.sign.length ? cfg.sign : DEFAULT_SIGN;
    var wb = new ExcelJS.Workbook(); wb.creator = 'Kiểm kê PA2';
    var logoId = null;
    if (cfg.logo && cfg.logo.base64) logoId = wb.addImage({ base64: cfg.logo.base64, extension: cfg.logo.ext === 'jpg' ? 'jpeg' : (cfg.logo.ext || 'png') });
    var count = 0;
    data.kvs.filter(function (K) { return kvs.indexOf(K.kv) >= 0; }).sort(function (a, b) { return kvSort(a.kv, b.kv); }).forEach(function (K) {
      var chot = data.chot && data.chot[K.kv];
      for (var g = 1; g <= K.soNhom; g++) {
        var rows = buildEntries({ kvs: [K], lines: data.lines.filter(function (l) { return l.kv === K.kv; }), recs: data.recs.filter(function (r) { return r.kv === K.kv; }) }, dmMap, [g]);
        var sn = (K.soNhom === 2 ? K.kv + ' N' + g : K.kv).slice(0, 31);
        var ws = wb.addWorksheet(sn, { views: [{ showGridLines: false }], pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: '10:10', horizontalCentered: true, margins: { left: 0.35, right: 0.35, top: 0.4, bottom: 0.6, header: 0.2, footer: 0.25 } },
          headerFooter: { oddFooter: '&L&"Times New Roman"&9Phiếu ' + sn + ' · ' + (data.ky || '') + ' · Số liệu chốt lần 1&R&"Times New Roman"&9Trang &P/&N' } });
        PW.forEach(function (w, i) { ws.getColumn(i + 1).width = w; });
        ws.getRow(1).height = 46; ws.getRow(2).height = 8;
        if (logoId != null) {
          var ratio = (cfg.logo.w || 1) / (cfg.logo.h || 1), h = 50, w = Math.round(h * ratio); if (w > 150) { w = 150; h = Math.round(150 / ratio); }
          ws.addImage(logoId, { tl: { col: 0.15, row: 0.12 }, ext: { width: w, height: h }, editAs: 'oneCell' });
        } else put(ws, 'A1:B1', cfg.company || '', { font: { size: 9 }, alignment: { vertical: 'middle', wrapText: true } });
        put(ws, 'C1:F1', 'PHIẾU KIỂM KÊ', { font: { bold: true, size: 18 }, alignment: { horizontal: 'center', vertical: 'middle' } });
        put(ws, 'G1:H1', cfg.formCode || 'BM-TCKT11', { font: { size: 9.5, italic: true }, alignment: { horizontal: 'right', vertical: 'middle' } });
        var Lb = { font: { bold: true }, alignment: { vertical: 'middle' } }, V = { alignment: { vertical: 'middle' } }, dots = '.......................................................';
        var tm = K.n1 ? (g === 2 ? K.n2 : K.n1) : { dem: '', ghi: '' };
        put(ws, 'A3:B3', 'Bộ phận kho:', Lb); put(ws, 'C3:E3', cfg.boPhan || 'Kho thành phẩm', V);
        put(ws, 'F3', 'Số phiếu:', { font: { bold: true }, alignment: { horizontal: 'right', vertical: 'middle' } }); put(ws, 'G3:H3', sn, { font: { bold: true, size: 14 }, alignment: { vertical: 'middle' } });
        put(ws, 'A4:B4', 'Thời gian kiểm kê:', Lb); put(ws, 'C4:E4', 'từ ' + (cfg.start || '..........') + ' đến ' + (cfg.end || '..........'), V);
        put(ws, 'F4', 'Ngày:', { font: { bold: true }, alignment: { horizontal: 'right', vertical: 'middle' } }); put(ws, 'G4:H4', cfg.ngay || '....../....../........', V);
        put(ws, 'A5:E5', 'BAN KIỂM KÊ' + (K.soNhom === 2 ? ' — NHÓM ' + g + '/2' : '') + ':', { font: { bold: true } });
        put(ws, 'B6:C6', 'Người đếm:', Lb); put(ws, 'D6:H6', tm.dem || dots, V);
        put(ws, 'B7:C7', 'Người ghi chép:', Lb); put(ws, 'D7:H7', tm.ghi || dots, V);
        var ai = {}; rows.forEach(function (e) { e.ai.forEach(function (x) { ai[x] = 1; }); });
        put(ws, 'B8:C8', 'Ghi nhận trên app:', Lb); put(ws, 'D8:H8', Object.keys(ai).join(', ') || dots, V);
        put(ws, 'A9:B9', 'Khu vực kiểm kê:', Lb); put(ws, 'C9', K.kv + (K.kho ? ' - ' + K.kho : ''), { font: { bold: true }, alignment: { vertical: 'middle' } });
        put(ws, 'D9', 'Dãy:', { font: { bold: true }, alignment: { horizontal: 'right', vertical: 'middle' } }); put(ws, 'E9:F9', K.days.join(', '), { font: { bold: true }, alignment: { wrapText: true, vertical: 'middle' } });
        put(ws, 'G9', 'Kho hàng:', { font: { bold: true }, alignment: { horizontal: 'right', vertical: 'middle' } }); put(ws, 'H9', K.khoHang || '', { font: { bold: true }, alignment: { vertical: 'middle' } });
        ws.getRow(9).height = Math.max(20, 16 * Math.ceil((K.days.join(', ').length || 1) / 28));
        var hr = ws.getRow(10); hr.values = ['STT', 'Dãy - Ô - Tầng', 'Mã hàng', 'ĐVT', 'Số lượng kiểm đếm', null, 'Tổng', 'Ghi chú']; ws.mergeCells('E10:F10'); hdrRow(hr, 30);
        var stt = 0;
        rows.forEach(function (e) {
          stt++;
          var ex = (e.ex[g] || []).join(' + '), tot = e.n[g];
          var nt = e.notes.slice(); if (!e.counted) nt.push('Chưa đếm');
          var r = ws.addRow([stt, e.dot || '', e.mc || '', e.dvt || '', ex || (tot === 0 ? '0' : ''), null, tot == null ? null : tot, nt.join('; ')]);
          var rn = r.number; ws.mergeCells('E' + rn + ':F' + rn);
          r.height = ex.length > 30 || nt.join('; ').length > 26 ? 32 : 24;
          r.eachCell({ includeEmpty: true }, function (c, n) {
            c.border = box; c.font = F({ size: 11, bold: n === 3 || n === 7 });
            c.alignment = { vertical: 'middle', horizontal: n === 2 || n === 3 || n === 5 || n === 8 ? 'left' : n === 7 ? 'right' : 'center', wrapText: n === 5 || n === 8, shrinkToFit: n === 2 || n === 3 };
          });
          r.getCell(8).font = F({ size: 9.5 });
          r.getCell(1).numFmt = '0'; r.getCell(7).numFmt = 'General';
          if (e.empty) r.getCell(3).fill = solid(T.mute);
        });
        var last = ws.rowCount + 1;
        put(ws, 'A' + last + ':H' + last, 'Số liệu chốt lần 1 ghi nhận trên app đếm' + (chot && chot.luc ? ' (chốt lúc ' + chot.luc + ')' : '') + '. Số lượng ghi theo dạng số hộp × quy cách + lẻ; các cụm nối bằng dấu +. Ô mã tô xám: vị trí không có mã.', { font: { italic: true, size: 9 }, alignment: { wrapText: true, vertical: 'top' } });
        ws.getRow(last).height = 28;
        signRows(ws, last + 2, titles);
        count++;
      }
    });
    return wb.xlsx.writeBuffer().then(function (buf) { return { buf: buf, sheets: count }; });
  }

  var X2 = { ENTRY: ENTRY, buildEntries: buildEntries, entryWorkbook: entryWorkbook, slipWorkbook: slipWorkbook, DEFAULT_SIGN: DEFAULT_SIGN };
  if (typeof module !== 'undefined' && module.exports) module.exports = X2; else root.X2 = X2;
})(typeof window !== 'undefined' ? window : this);
