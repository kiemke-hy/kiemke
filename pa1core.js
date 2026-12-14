/* Lõi xử lý dữ liệu kiểm kê — đầu vào → masterdata → phiếu in / file nhập liệu → tổng hợp. SheetJS đọc, ExcelJS ghi. */
(function (root) {
  const K = {};
  const g = typeof globalThis !== 'undefined' ? globalThis : root;
  const XL = () => g.XLSX, EJ = () => g.ExcelJS;

  /* ---------- tiện ích ---------- */
  const pad = (n, w = 3) => String(n).padStart(w, '0');
  K.norm = s => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[đĐ]/g, 'd').toLowerCase().replace(/\s+/g, ' ').trim();
  K.txt = v => v == null ? '' : (v instanceof Date ? v.toLocaleDateString('vi-VN') : String(v).replace(/\s+/g, ' ').trim());
  K.code = v => K.txt(v).toUpperCase();
  K.num = v => {
    if (v == null || v === '') return null;
    if (typeof v === 'number') return isFinite(v) ? v : null;
    let t = String(v).trim().replace(/\s/g, ''); if (!t) return null;
    if (/[+*/x×()]/i.test(t.replace(/^=/, '')) || /\d-\d/.test(t)) { const v = K.calc(t.replace(/^=/, '')); return v == null ? NaN : v; } // "5*24+3", "=5x24+3"
    if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(t)) t = t.replace(/\./g, '').replace(',', '.');
    else if (/^-?\d+,\d+$/.test(t)) t = t.replace(',', '.');
    else t = t.replace(/,/g, '');
    const n = Number(t); return isFinite(n) ? n : NaN;
  };
  // máy tính nhỏ cho + - * / ( ) — không dùng eval
  K.calc = src => {
    const s = String(src).replace(/[x×]/gi, '*').replace(/\s/g, ''); let i = 0;
    const num = () => { const m = /^\d+(?:[.,]\d+)?/.exec(s.slice(i)); if (!m) throw 0; i += m[0].length; return Number(m[0].replace(',', '.')); };
    const fac = () => { if (s[i] === '-') { i++; return -fac(); } if (s[i] === '+') { i++; return fac(); } if (s[i] === '(') { i++; const v = add(); if (s[i] !== ')') throw 0; i++; return v; } return num(); };
    const mul = () => { let v = fac(); while (s[i] === '*' || s[i] === '/') { const o = s[i++]; const w = fac(); v = o === '*' ? v * w : v / w; } return v; };
    const add = () => { let v = mul(); while (s[i] === '+' || s[i] === '-') { const o = s[i++]; const w = mul(); v = o === '+' ? v + w : v - w; } return v; };
    try { const v = add(); return i === s.length && isFinite(v) ? v : null; } catch (e) { return null; }
  };
  K.esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  K.fmt = (n, d = 0) => n == null || isNaN(n) ? '' : Number(n).toLocaleString('vi-VN', { maximumFractionDigits: d });
  K.read = buf => XL().read(buf, { type: 'array', cellDates: true });
  K.readRaw = buf => XL().read(buf, { type: 'array' });
  K.aoa = ws => XL().utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true });
  const serialDate = v => { const d = XL().SSF.parse_date_code(v); return d ? pad(d.d, 2) + '/' + pad(d.m, 2) + '/' + d.y : ''; };
  const serialTime = v => { const m = Math.round((v % 1) * 1440) % 1440; return pad(Math.floor(m / 60), 2) + ':' + pad(m % 60, 2); };
  const dayKey = d => K.code(d).replace(/\s+/g, ' ');
  K.kvSort = (a, b) => { const x = /(\d+)/.exec(a), y = /(\d+)/.exec(b); return x && y && String(a).replace(/\d+/, '') === String(b).replace(/\d+/, '') ? x[1] - y[1] : String(a).localeCompare(String(b), 'vi'); };
  const colL = n => { let s = ''; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }; // 1 → A
  K.colL = colL;

  /* ---------- 1. Danh sách vị trí ---------- */
  K.parseLocations = wb => {
    const rows = [], warn = [], seen = new Set(); let dup = 0, ord = 0;
    wb.SheetNames.forEach((sn, si) => {
      const a = K.aoa(wb.Sheets[sn]); const col = {}; let hdr = -1;
      for (let r = 0; r < Math.min(8, a.length); r++) (a[r] || []).forEach((v, c) => {
        const n = K.norm(v); if (!n) return; let k = null;
        if (n === 'day') k = 'day'; else if (n === 'o') k = 'o'; else if (n === 'tang') k = 'tang';
        else if (n.replace(/\s/g, '') === 'd-o-t') k = 'dot';
        else if (/^ma\b/.test(n) && (n.includes('sap') || n.includes('hang') || n.includes('vat tu'))) k = 'ma';
        if (k && col[k] == null) { col[k] = c; hdr = Math.max(hdr, r); }
      });
      if (col.day == null || col.ma == null) return;
      const ns = K.norm(sn);
      const kho = ns.includes('chan') ? 'Chẵn' : /\ble\b/.test(ns) ? 'Lẻ' : sn.trim();
      const kc = ns.includes('chan') ? 'C' : /\ble\b/.test(ns) ? 'L' : 'K' + (si + 1);
      for (let r = hdr + 1; r < a.length; r++) {
        const row = a[r] || []; const day = dayKey(row[col.day]);
        if (!day || day === 'X') continue;
        let o = col.o != null ? K.txt(row[col.o]) : ''; if (/^\d$/.test(o)) o = '0' + o; if (o.toUpperCase() === 'X') o = '';
        let t = col.tang != null ? K.txt(row[col.tang]) : ''; t = t.replace(/\s*l[ủu]ng/i, ' Lửng').trim(); if (t.toUpperCase() === 'X') t = '';
        const note = !o && col.dot != null ? K.txt(row[col.dot]) : '';
        let ma = K.code(row[col.ma]); if (ma === 'X') ma = '';
        const pos = [kc, day, o, t, note].join('|');
        if (ma) { const k = pos + '|' + ma; if (seen.has(k)) { dup++; continue; } seen.add(k); }
        rows.push({ kho, kc, sheet: sn, day, o, tang: t, note, ma, pos, src: sn + '!' + (r + 1), ord: ord++ });
      }
    });
    const coded = new Set(rows.filter(r => r.ma).map(r => r.pos)), seenEmpty = new Set();
    const out = rows.filter(r => { if (r.ma) return true; if (coded.has(r.pos) || seenEmpty.has(r.pos)) return false; seenEmpty.add(r.pos); return true; });
    if (dup) warn.push(dup + ' dòng trùng (cùng vị trí, cùng mã) đã gộp.');
    if (rows.length - out.length) warn.push((rows.length - out.length) + ' dòng vị trí trống trùng với vị trí đã có mã đã gộp.');
    const khos = [...new Map(out.map(r => [r.kc, r.kho])).entries()].map(([kc, kho]) => ({ kc, kho, sheet: out.find(r => r.kc === kc).sheet }));
    if (!out.length) throw new Error('Không tìm thấy sheet có cột Dãy và Mã SAP.');
    return { rows: out, khos, warn };
  };

  /* ---------- 2. Danh mục hàng hóa ---------- */
  K.parseProducts = wb => {
    for (const sn of wb.SheetNames) {
      const a = K.aoa(wb.Sheets[sn]); let hdr = -1, col = {};
      for (let r = 0; r < Math.min(10, a.length) && hdr < 0; r++) {
        const n = (a[r] || []).map(K.norm);
        const ma = n.findIndex(x => x === 'ma hang hoa' || x === 'ma hang' || x === 'ma vat tu');
        if (ma < 0) continue; hdr = r; col.ma = ma;
        const f = p => n.findIndex(p);
        col.ten = f(x => x.startsWith('mo ta') || x.startsWith('ten hang') || x.startsWith('ten vat tu'));
        col.dvt = f(x => x === 'don vi mua hang' || x === 'dvt' || x === 'don vi tinh'); if (col.dvt < 0) col.dvt = f(x => x === 'nhom dvt');
        col.nhh = f(x => x === 'nhom hang hoa'); col.nc = f(x => x === 'nhom chinh'); col.th = f(x => x === 'thuong hieu');
        col.qc = f(x => x.startsWith('quy cach'));
      }
      if (hdr < 0) continue;
      const map = new Map();
      for (let r = hdr + 1; r < a.length; r++) {
        const row = a[r] || []; const ma = K.code(row[col.ma]); if (!ma) continue;
        const v = i => i >= 0 ? K.txt(row[i]) : '';
        const qc = col.qc >= 0 ? K.num(row[col.qc]) : null;
        map.set(ma, { ma, ten: v(col.ten), dvt: v(col.dvt), nhh: v(col.nhh) || '(Chưa phân nhóm)', nc: v(col.nc) || '(Chưa phân nhóm)', th: v(col.th), qc: qc > 0 ? qc : null });
      }
      return { map, sheet: sn };
    }
    throw new Error('Không tìm thấy cột "Mã Hàng hóa" trong danh mục.');
  };

  /* ---------- 3. Tồn kho sổ sách ---------- */
  K.parseStock = wb => {
    let best = null, company = '';
    for (const sn of wb.SheetNames) {
      const a = K.aoa(wb.Sheets[sn]);
      for (let r = 0; r < Math.min(6, a.length) && !company; r++) for (const v of (a[r] || [])) if (/^c[ôo]ng ty/i.test(K.txt(v))) { company = K.txt(v); break; }
      for (let r = 0; r < Math.min(15, a.length); r++) {
        const n = (a[r] || []).map(K.norm); const ma = n.findIndex(x => x === 'ma vat tu' || x === 'ma hang' || x === 'ma hang hoa');
        if (ma < 0) continue; const f = p => n.findIndex(p);
        const col = { ma, kho: f(x => x === 'kho' || x === 'ma kho'), ten: f(x => x.startsWith('ten')), dvt: f(x => x === 'dvt' || x === 'don vi tinh'), sl: f(x => x === 'so luong' || x === 'ton cuoi' || x === 'sl ton'), gt: f(x => x === 'gia tri' || x === 'thanh tien') };
        if (col.sl < 0) continue;
        const cand = { sn, a, r, col }; if (!best || (best.col.kho < 0 && col.kho >= 0)) best = cand; break;
      }
    }
    if (!best) throw new Error('Không tìm thấy cột "Mã vật tư" và "Số lượng" trong báo cáo tồn kho.');
    const { a, r: hdr, col } = best; const rows = []; let cur = '';
    for (let r = hdr + 1; r < a.length; r++) {
      const row = a[r] || []; const ma = K.code(row[col.ma]);
      if (!ma) { for (const v of row) { const m = /kho\s*-\s*([A-Z0-9_]+)/i.exec(K.txt(v)); if (m) { cur = m[1].toUpperCase(); break; } } continue; }
      rows.push({ kho: col.kho >= 0 ? K.code(row[col.kho]) : (cur || 'KHO'), ma, ten: col.ten >= 0 ? K.txt(row[col.ten]) : '', dvt: col.dvt >= 0 ? K.txt(row[col.dvt]) : '', sl: K.num(row[col.sl]) || 0, gt: col.gt >= 0 ? (K.num(row[col.gt]) || 0) : 0 });
    }
    return { rows, khos: [...new Set(rows.map(x => x.kho))], company, sheet: best.sn };
  };
  K.bookBy = (stock, khos) => {
    const m = new Map(); if (!stock) return m; const ks = new Set(khos || []);
    for (const r of stock.rows) {
      if (ks.size && !ks.has(r.kho)) continue;
      const b = m.get(r.ma) || { ma: r.ma, ten: r.ten, dvt: r.dvt, sl: 0, gt: 0, per: {} };
      b.sl += r.sl; b.gt += r.gt; b.per[r.kho] = (b.per[r.kho] || 0) + r.sl; m.set(r.ma, b);
    }
    return m;
  };

  /* ---------- 4. Lịch kiểm kê + bảng Dãy → Khu vực ---------- */
  K.parseLich = wb => {
    const out = { teams: [], map: new Map(), ban: { truong: [], pho: [], giamSat: [], laiXe: [] }, info: {}, sign: [], company: '' };
    for (const sn of wb.SheetNames) {
      const a = K.aoa(wb.Sheets[sn]), ns = K.norm(sn);
      let hr = -1;
      for (let r = 0; r < Math.min(40, a.length); r++) { const n = (a[r] || []).map(K.norm); if (n.includes('to') && n.includes('khu vuc')) { hr = r; break; } }
      if (hr >= 0 && !out.teams.length) {
        const h = (a[hr] || []).map(K.norm), sub = (a[hr + 1] || []).map(K.norm), f = p => h.findIndex(p);
        const c = { to: f(x => x === 'to'), kh: f(x => x === 'kho hang'), th: f(x => x === 'thuong hieu'), kho: f(x => x === 'kho'), kv: f(x => x === 'khu vuc'), nd: f(x => x === 'so day'), rg: f(x => x.replace(/\s/g, '') === 'khuvuc/day' || x === 'day'), tg: f(x => x.startsWith('thoi gian')), nh: f(x => x.startsWith('nguoi nhap')) };
        const dem = [], ghi = []; sub.forEach((x, i) => { if (x === 'nguoi dem') dem.push(i); if (x.startsWith('nguoi ghi')) ghi.push(i); });
        for (let r = hr + 2; r < a.length; r++) {
          const x = a[r] || [], kv = K.code(x[c.kv]); if (!kv) { if (out.teams.length) break; continue; }
          const v = i => i >= 0 && i != null ? K.txt(x[i]) : '';
          const tm = t => typeof t === 'number' ? serialTime(t) : K.txt(t);
          out.teams.push({ to: v(c.to), khoHang: v(c.kh), th: v(c.th), kho: v(c.kho), kv, nDay: v(c.nd), range: v(c.rg), start: c.tg >= 0 ? tm(x[c.tg]) : '', end: c.tg >= 0 ? tm(x[c.tg + 1]) : '', dem: v(dem[0]), ghi: v(ghi[0]), demB: v(dem[1]), ghiB: v(ghi[1]), nhap: v(c.nh) });
        }
        let vc = -1;
        for (let r = 0; r < hr; r++) for (const cell of (a[r] || [])) if (/^cong ty/.test(K.norm(cell)) && !out.company) out.company = K.txt(cell);
        for (let r = 0; r < hr; r++) { const x = a[r] || []; const li = x.findIndex(v => K.norm(v).startsWith('doi tuong kiem ke')); if (li >= 0) { vc = x.findIndex((v, i) => i > li && K.txt(v)); break; } }
        let cur = null;
        for (let r = 0; r < hr; r++) {
          const x = a[r] || [];
          x.forEach((cell, i) => {
            const n = K.norm(cell);
            if (n.includes('lai xe')) { const nm = x.slice(i + 1).map(K.txt).find(Boolean); if (nm) out.ban.laiXe.push(nm); }
            const lab = [['doi tuong kiem ke', 'doiTuong'], ['loai hang', 'loaiHang'], ['bo phan chiu trach nhiem', 'boPhan'], ['ngay tien hanh', 'ngay'], ['ma kho', 'maKho']].find(p => n.startsWith(p[0]));
            if (lab) { const nm = x.slice(i + 1).find(v => K.txt(v)); if (nm != null) out.info[lab[1]] = lab[1] === 'ngay' && typeof nm === 'number' ? serialDate(nm) : K.txt(nm); }
          });
          const lbl = x.map(K.norm).find(n => /truong ban|pho ban|giam sat/.test(n));
          if (lbl) cur = lbl.includes('truong ban') ? 'truong' : lbl.includes('pho ban') ? 'pho' : 'giamSat';
          if (cur && vc >= 0) { const nm = K.txt(x[vc]); if (nm && !/:$/.test(nm)) out.ban[cur].push(nm); }
        }
      }
      for (let r = 0; r < Math.min(6, a.length); r++) {
        const n = (a[r] || []).map(K.norm);
        n.forEach((x, i) => {
          if (x !== 'day') return;
          const kc = n[i + 1] === 'khu vuc' ? i + 1 : n[i - 1] === 'khu vuc' ? i - 1 : -1; if (kc < 0) return;
          for (let rr = r + 1; rr < a.length; rr++) { const d = dayKey((a[rr] || [])[i]), kv = K.code((a[rr] || [])[kc]); if (d && /^KV/.test(kv) && !out.map.has(d)) out.map.set(d, kv); }
        });
      }
      if (ns.includes('template') || ns.includes('ky')) { const row = (a.find(r => r && r.filter(v => K.txt(v)).length >= 3) || []).map(K.txt).filter(Boolean); if (row.length >= 3 && row.some(t => /nguoi dem|thu kho|ke toan/.test(K.norm(t)))) out.sign = row; }
    }
    if (!out.teams.length && !out.map.size) throw new Error('Không tìm thấy sheet Lịch KK (cột Tổ, Khu vực) hoặc bảng Dãy – Khu vực.');
    return out;
  };
  K.rangeDays = (txt, allDays) => {
    const res = []; const s = K.txt(txt);
    for (const part of s.split(/[+,;]/)) {   /* PA2: nhận cả danh sách cách nhau dấu phẩy, chấm phẩy (VD "A36, A37, A38") */
      const m = /([A-Z]+)\s*(\d+)\s*(?:-+>|-|–|đến)\s*([A-Z]+\s*(?=\d)|)(\d+)/i.exec(part);
      if (m) { const w = m[2].length; for (let i = +m[2]; i <= +m[4]; i++) res.push(m[1].toUpperCase() + String(i).padStart(w, '0')); continue; }
      const one = /^\s*([A-Z]+\d+)\s*$/i.exec(part); if (one) { res.push(one[1].toUpperCase()); continue; }
      const nn = K.norm(part); if (nn) for (const d of allDays) if (K.norm(d).includes(nn)) res.push(d);
    }
    return res;
  };

  /* ---------- Phạm vi ---------- */
  K.scopeFn = (cfg, products) => {
    if (cfg.loai === 'all') return () => true;
    const h = new Set(cfg.nhh || []), c = new Set(cfg.nc || []);
    return ma => { const p = products.get(ma); if (!p) return false; return (!h.size || h.has(p.nhh)) && (!c.size || c.has(p.nc)); };
  };
  K.scopeLabel = cfg => cfg.loai === 'all' ? 'Toàn bộ' : [...(cfg.nc && cfg.nc.length ? cfg.nc : cfg.nhh || [])].join(', ') || 'Theo nhóm';

  /* ---------- 5. Masterdata ---------- */
  K.buildMaster = (D, cfg) => {
    const P = D.products.map, inScope = K.scopeFn(cfg, P), book = K.bookBy(D.stock, cfg.khoBook), L = D.lich, warn = [];
    const locs = D.locations.rows, allDays = [...new Set(locs.map(r => r.day))];
    const kvOf = new Map(L ? L.map : []);
    if (L) for (const t of L.teams) for (const d of K.rangeDays(t.range, allDays)) if (!kvOf.has(d)) kvOf.set(d, t.kv);
    const team = new Map((L ? L.teams : []).map(t => [t.kv, t]));
    const dayHas = new Set(locs.filter(r => r.ma && inScope(r.ma)).map(r => r.kc + '|' + r.day));
    const keep = locs.filter(r => r.ma ? inScope(r.ma) : cfg.empty === 'all' ? true : cfg.empty === 'day' ? dayHas.has(r.kc + '|' + r.day) : false);
    const unknown = [...new Set(locs.filter(r => r.ma && !P.has(r.ma)).map(r => r.ma))];
    if (unknown.length) warn.push({ lv: 'bad', t: 'Mã trong danh sách vị trí không có trong danh mục (' + unknown.length + ')', d: unknown });
    const noKv = [...new Set(keep.filter(r => !kvOf.has(r.day)).map(r => r.day))];
    if (noKv.length) warn.push({ lv: 'bad', t: 'Dãy chưa gán khu vực trong Lịch KK / Thong tin kho (' + noKv.length + ') — xếp vào "Chưa gán"', d: noKv });
    const rows = keep.map((r, i) => {
      const p = P.get(r.ma), b = book.get(r.ma), kv = kvOf.get(r.day) || 'Chưa gán', t = team.get(kv);
      return { i, kv, kho: r.kho, kc: r.kc, khoHang: t ? t.khoHang : '', day: r.day, o: r.o, tang: r.tang, note: r.note, dot: r.o ? [r.day, r.o, r.tang].filter(Boolean).join('-') : r.day, ma: r.ma, ten: p ? p.ten : b ? b.ten : '', dvt: p ? p.dvt : b ? b.dvt : '', qc: p ? p.qc : null, th: p ? p.th : '', nc: p ? p.nc : '', book: b ? b.sl : null, src: r.src };
    });
    const located = new Set(locs.filter(r => r.ma).map(r => r.ma));
    const unloc = [...book.values()].filter(b => b.sl > 0 && inScope(b.ma) && !located.has(b.ma)).sort((a, b) => a.ma.localeCompare(b.ma));
    const noQc = [...new Set(rows.filter(r => r.ma && !r.qc).map(r => r.ma))];
    if (noQc.length) warn.push({ lv: 'warn', t: 'Mã chưa có quy cách đóng gói (' + noQc.length + ') — người đếm ghi số lượng theo ĐVT', d: noQc });
    const kvs = new Map();
    for (const r of rows) { if (!kvs.has(r.kv)) kvs.set(r.kv, { kv: r.kv, days: [], khos: new Set(), n: 0, nCode: 0, team: team.get(r.kv) || null }); const k = kvs.get(r.kv); if (!k.days.includes(r.day)) k.days.push(r.day); k.khos.add(r.kho); k.n++; if (r.ma) k.nCode++; }
    const kvList = [...kvs.values()].sort((a, b) => K.kvSort(a.kv, b.kv)).map(k => Object.assign(k, { khos: [...k.khos], groups: k.team && (k.team.demB || k.team.ghiB) ? 2 : 1 }));
    const dm = [...P.values()].filter(p => inScope(p.ma));
    const posAll = [...new Set(locs.map(r => r.o ? [r.day, r.o, r.tang].filter(Boolean).join('-') : r.day))];
    const dayKho = [...new Map(locs.map(r => [r.day, r.kho])).entries()];
    const lists = { pos: posAll, dayKho, kv: kvList.map(k => k.kv), kho: [...new Set(locs.map(r => r.kho))], day: allDays, o: [...new Set(locs.map(r => r.o).filter(Boolean))].sort(), tang: [...new Set(locs.map(r => r.tang).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'vi', { numeric: true })) };
    return { cfg, rows, kvList, unloc, warn, book, dm, team, lists, stockKhos: D.stock ? D.stock.khos : [], nScopeBook: [...book.values()].filter(b => b.sl > 0 && inScope(b.ma)).length };
  };

  /* ---------- 6. Phiếu: mỗi dòng bảng = 1 phiếu (KV + 1..n dãy; 1 hoặc 2 nhóm) ---------- */
  K.autoSlips = (M, mode) => {
    const out = [];
    for (const k of M.kvList) { if (mode === 'kv') out.push({ kv: k.kv, days: [...k.days], groups: k.groups }); else for (const d of k.days) out.push({ kv: k.kv, days: [d], groups: k.groups }); }
    return out;
  };
  K.parseSlipText = (txt, M) => {
    const out = [], bad = [];
    for (const line of String(txt).split(/\r?\n/)) {
      if (!line.trim()) continue;
      const parts = line.split(/\t|;|,|\s+/).map(s => s.trim()).filter(Boolean);
      const kv = K.code(parts.shift()); const k = M.kvList.find(x => x.kv === kv);
      if (!k) { bad.push(line.trim()); continue; }
      let groups = k.groups, days = [];
      for (const p of parts) { if (/^(1|2)\s*nh[oó]m$|^N[12]$/i.test(p)) { groups = /2/.test(p) ? 2 : 1; continue; } if (/->/.test(p)) days.push(...K.rangeDays(p, k.days)); else days.push(dayKey(p)); }
      days = days.filter(d => k.days.includes(d)); if (!days.length && !parts.some(p => /\d/.test(p) && !/nh[oó]m|^N[12]$/i.test(p))) days = [...k.days];
      if (days.length) out.push({ kv, days: [...new Set(days)], groups }); else bad.push(line.trim());
    }
    return { slips: out, bad };
  };
  K.planSlips = (M, slips, cfg) => {
    const res = [], lines = [], used = new Map(), cnt = {};
    const kvIdx = new Map(M.kvList.map((k, i) => [k.kv, i])), dayIdx = kv => { const k = M.kvList.find(x => x.kv === kv); return d => k ? k.days.indexOf(d) : 0; };
    const order = slips.map((s, i) => ({ s, i })).filter(o => o.s.days && o.s.days.length)
      .sort((a, b) => (kvIdx.get(a.s.kv) ?? 999) - (kvIdx.get(b.s.kv) ?? 999) || Math.min(...a.s.days.map(dayIdx(a.s.kv))) - Math.min(...b.s.days.map(dayIdx(b.s.kv))));
    for (const { s, i } of order) {
      cnt[s.kv] = (cnt[s.kv] || 0) + 1;
      const id = (/^KV\s*\d+$/i.test(s.kv) ? s.kv.replace(/\s+/g, '').toUpperCase() : 'CG') + '-' + pad(cnt[s.kv], 2);
      const di = dayIdx(s.kv), days = [...s.days].sort((a, b) => di(a) - di(b)), set = new Set(days);
      const all = M.rows.filter(r => r.kv === s.kv && set.has(r.day));
      const L = all.filter(r => r.ma).concat(all.filter(r => !r.ma)); // vị trí chưa có mã dồn xuống cuối
      L.forEach(r => used.set(r.i, (used.get(r.i) || 0) + 1));
      const k = M.kvList.find(x => x.kv === s.kv), t = k && k.team;
      const khos = [...new Set(L.map(r => r.kho))], G = s.groups === 2 ? 2 : 1;
      const ph = { id, src: i, kind: 'loc', kv: s.kv, days, groups: G, kho: khos.join(', '), khoHang: t ? t.khoHang : '', th: t ? t.th : '', to: t ? t.to : '', dem: t ? t.dem : '', ghi: t ? t.ghi : '', demB: t ? t.demB : '', ghiB: t ? t.ghiB : '', nhap: t ? t.nhap : '', nCode: L.filter(r => r.ma).length, nEmpty: L.filter(r => !r.ma).length };
      const ln = L.map((r, j) => Object.assign({ key: id + '-' + pad(j + 1), phieu: id, stt: j + 1, kind: 'plan', groups: G }, r));
      for (let j = 0; j < (cfg.blankRows || 0); j++) ln.push({ key: id + '-' + pad(L.length + j + 1), phieu: id, stt: L.length + j + 1, kind: 'blank', groups: G, kv: s.kv, kho: khos.length === 1 ? khos[0] : '', day: '', o: '', tang: '', dot: '', ma: '' });
      ph.n = ln.length; res.push(ph); lines.push(...ln);
    }
    const missing = M.rows.filter(r => !used.has(r.i)), dupl = M.rows.filter(r => used.get(r.i) > 1);
    return { phieu: res, lines, missing, missDays: [...new Set(missing.map(r => r.kv + ' · ' + r.day))], dupl };
  };
  K.splitDot = s => {
    const t = K.txt(s); if (!t) return { day: '', o: '', tang: '' };
    if (/^KV\b/i.test(t) || !t.includes('-')) return { day: dayKey(t), o: '', tang: '' };
    const p = t.split('-').map(x => x.trim()); let o = p[1] || ''; if (/^\d$/.test(o)) o = '0' + o;
    return { day: dayKey(p[0]), o, tang: p.slice(2).join('-').replace(/\s*l[ủu]ng/i, ' Lửng').trim() };
  };
  // Lưu / khôi phục dữ liệu đầu vào (cho bộ nhớ trình duyệt)
  K.pack = D => ({ products: D.products ? { sheet: D.products.sheet, file: D.products.file, list: [...D.products.map.values()] } : null, locations: D.locations || null, lich: D.lich ? Object.assign({}, D.lich, { map: [...D.lich.map.entries()] }) : null });
  K.unpack = P => ({ products: P.products ? { sheet: P.products.sheet, file: P.products.file, map: new Map(P.products.list.map(p => [p.ma, p])) } : null, locations: P.locations || null, lich: P.lich ? Object.assign({}, P.lich, { map: new Map(P.lich.map) }) : null });

  /* ---------- Ghi Excel: định dạng chung (Times New Roman, tông màu dịu theo logo) ---------- */
  const FN = 'Times New Roman';
  const F = (o = {}) => Object.assign({ name: FN, size: 11 }, o);
  const thin = { style: 'thin', color: { argb: 'FF7F7F7F' } }, box = { top: thin, left: thin, bottom: thin, right: thin };
  const solid = hex => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + hex } });
  const mix = (hex, t) => { const n = parseInt(hex, 16), r = n >> 16, gg = (n >> 8) & 255, b = n & 255, m = c => Math.round(c + (255 - c) * t).toString(16).padStart(2, '0'); return (m(r) + m(gg) + m(b)).toUpperCase(); };
  const theme = cfg => { const a = /^[0-9a-f]{6}$/i.test(cfg && cfg.accent || '') ? cfg.accent.toUpperCase() : '4E7F7C'; return { acc: a, head: mix(a, 0.8), zone: mix(a, 0.93), input: 'FFF8E1', mute: 'EFEFEF' }; };
  const hdrRow = (r, T, h = 30) => { r.height = h; r.eachCell({ includeEmpty: false }, c => { c.font = F({ bold: true, size: 10 }); c.fill = solid(T.head); c.border = box; c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; }); };
  const put = (ws, ref, v, st = {}) => { const [a, b] = ref.split(':'); if (b) ws.mergeCells(ref); const c = ws.getCell(a); c.value = v; c.font = F(st.font || {}); if (st.alignment) c.alignment = st.alignment; if (st.fill) c.fill = st.fill; if (st.border) c.border = st.border; if (st.numFmt) c.numFmt = st.numFmt; return c; };
  const INT = '#,##0;[Red]-#,##0', DEC = '#,##0.00;[Red]-#,##0.00', NUM = INT; // không để dấu chấm thừa sau số nguyên
  const fmtFor = v => typeof v === 'number' && !Number.isInteger(Math.round(v * 1e6) / 1e6) ? DEC : INT;
  const banner = (ws, ref, text, T, size = 15) => put(ws, ref, text, { font: { bold: true, size, color: { argb: 'FFFFFFFF' } }, fill: solid(T.acc), alignment: { horizontal: 'center', vertical: 'middle' } });
  K.DEFAULT_SIGN = ['Người đếm', 'Người ghi chép', 'Thủ kho', 'Quản lý kho', 'Giám đốc', 'Đại diện kế toán', 'Đại diện kiểm toán (nếu có)'];
  // Logo: cfg.logo = { base64, ext, w, h } — đặt ở góc trên trái, cao ~42px
  const addLogo = (wb, ws, cfg, hPx = 42, o = {}) => {
    if (!cfg || !cfg.logo || !cfg.logo.base64) return false;
    if (!wb.__logo) wb.__logo = wb.addImage({ base64: cfg.logo.base64, extension: cfg.logo.ext === 'jpg' ? 'jpeg' : cfg.logo.ext });
    const maxW = o.maxW || 220, ratio = (cfg.logo.w || 1) / (cfg.logo.h || 1); let h = hPx, w = Math.round(hPx * ratio); if (w > maxW) { w = maxW; h = Math.round(maxW / ratio); }
    ws.addImage(wb.__logo, { tl: { col: o.col != null ? o.col : 0.15, row: o.row != null ? o.row : 0.12 }, ext: { width: w, height: h }, editAs: 'oneCell' });
    return true;
  };
  // Khối chữ ký cân đối: 2 hàng (4 + 3) căn theo các cột của phiếu
  const signRows = (ws, r, titles, rowsDef) => {
    let rr = r;
    for (const grp of rowsDef) {
      grp.forEach(([ref, idx]) => { if (titles[idx] == null) return; const [a, b] = ref.split('-'); put(ws, a + rr + (b ? ':' + b + rr : ''), titles[idx], { font: { bold: true, size: 10.5 }, alignment: { horizontal: 'center', vertical: 'top', wrapText: true } }); });
      grp.forEach(([ref, idx]) => { if (titles[idx] == null) return; const [a, b] = ref.split('-'); put(ws, a + (rr + 1) + (b ? ':' + b + (rr + 1) : ''), '(Ký, ghi rõ họ tên)', { font: { italic: true, size: 9 }, alignment: { horizontal: 'center', vertical: 'top' } }); });
      ws.getRow(rr).height = 18; ws.getRow(rr + 1).height = 14; ws.getRow(rr + 2).height = 46; rr += 3;
    }
    return rr;
  };

  /* ---------- 7. Phiếu in Excel: 1 file, mỗi phiếu (mỗi nhóm) 1 sheet ---------- */
  // Cột: A STT · B Dãy-Ô-Tầng · C Mã hàng · D ĐVT · E Quy cách · F:G Số lượng kiểm đếm (gộp) · H Ghi chú
  const PW = [6, 15, 24, 7, 9, 17, 17, 16];
  const PSIGN = [[['A-B', 0], ['C-D', 1], ['E-F', 2], ['G-H', 3]], [['A-C', 4], ['D-F', 5], ['G-H', 6]]];
  K.printWorkbook = async (M, plan, ids, cfg) => {
    const wb = new (EJ().Workbook)(); const sel = new Set(ids); const T = theme(cfg);
    const info = Object.assign({ boPhan: 'Kho thành phẩm' }, cfg.info || {});
    const titles = cfg.sign && cfg.sign.length ? cfg.sign : K.DEFAULT_SIGN;
    const ix = cfg.noIndex ? null : wb.addWorksheet('BANG_KE_PHIEU', { views: [{ showGridLines: false }], pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: '5:5' } });
    if (ix) {
    const ic = [['Số phiếu', 11], ['Nhóm', 7], ['Khu vực', 9], ['Kho', 8], ['Dãy', 24], ['Tổ', 5], ['Người đếm', 26], ['Người ghi chép', 26], ['Người nhập liệu', 24], ['Số dòng', 8], ['Ký nhận', 14], ['Ký trả', 14]];
    ic.forEach((c, i) => ix.getColumn(i + 1).width = c[1]);
    const hasLogo = addLogo(wb, ix, cfg, 52);
    put(ix, 'C1:L1', 'BẢNG KÊ PHIẾU KIỂM KÊ', { font: { bold: true, size: 16 }, alignment: { horizontal: 'center', vertical: 'middle' } }); ix.getRow(1).height = 44;
    put(ix, 'C2:L2', (hasLogo ? '' : (cfg.company ? cfg.company + ' · ' : '')) + 'Kỳ: ' + cfg.ky + ' · Ngày: ' + (cfg.ngay || '') + ' · Phạm vi: ' + K.scopeLabel(cfg), { alignment: { horizontal: 'center' } });
    const ih = ix.getRow(5); ih.values = ic.map(c => c[0]); hdrRow(ih, T);
    for (const p of plan.phieu) if (sel.has(p.id) && !p.template) for (let gN = 1; gN <= p.groups; gN++) {
      const B = gN === 2; const r = ix.addRow([p.id, p.groups === 2 ? 'Nhóm ' + gN : '', p.kv, p.kho, p.days.join(', '), p.to ? Number(p.to) || p.to : '', B ? p.demB : p.dem, B ? p.ghiB : p.ghi, p.nhap, p.n, '', '']);
      r.eachCell({ includeEmpty: true }, c => { c.border = box; c.font = F({ size: 10.5 }); c.alignment = { vertical: 'middle', wrapText: true }; }); r.getCell(10).numFmt = INT; r.height = 22;
    }
    if (ix && plan.phieu.some(p => p.template && sel.has(p.id))) {
      const r0 = ix.rowCount + 2; put(ix, 'A' + r0 + ':L' + r0, 'PHIẾU TRẮNG ĐÃ PHÁT (ghi tay khi phát bản photo)', { font: { bold: true } });
      const h2 = ix.getRow(r0 + 1); h2.values = ['Số phiếu', 'Nhóm', 'Khu vực', 'Kho', 'Dãy', 'Tổ', 'Người đếm (nhận phiếu)', 'Người ghi chép', 'Người nhập liệu', 'Số dòng', 'Ký nhận', 'Ký trả']; hdrRow(h2, T);
      for (let i = 1; i <= (cfg.ptLog || 20); i++) { const r = ix.addRow(['PT-' + pad(i, 2)]); r.height = 22; r.eachCell({ includeEmpty: true }, c => { c.border = box; c.font = F({ size: 10.5 }); }); for (let c = 2; c <= 12; c++) { const cell = r.getCell(c); cell.border = box; } }
    }
    }
    for (const p of plan.phieu) {
      if (!sel.has(p.id)) continue;
      const lines = plan.lines.filter(l => l.phieu === p.id), X = p.kind === 'extra';
      for (let gN = 1; gN <= p.groups; gN++) {
        const B = gN === 2, sn = p.template ? 'PHIEU_TRANG' : p.groups === 2 ? p.id + ' N' + gN : p.id;
        const ws = wb.addWorksheet(sn, { views: [{ showGridLines: false }], pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: '10:10', horizontalCentered: true, margins: { left: 0.35, right: 0.35, top: 0.4, bottom: 0.6, header: 0.2, footer: 0.25 } }, headerFooter: { oddFooter: p.template ? '&L&"Times New Roman"&9Phiếu trắng · ' + cfg.ky + ' · Số phiếu ghi ở đầu trang' : '&L&"Times New Roman"&9Số phiếu ' + sn + ' · ' + cfg.ky + '&R&"Times New Roman"&9Trang &P/&N' } });
        PW.forEach((w, i) => ws.getColumn(i + 1).width = w);
        ws.getRow(1).height = 46; ws.getRow(2).height = 8;
        const logo = addLogo(wb, ws, cfg, 50, { col: 0.15, row: 0.12, maxW: 150 });
        if (!logo) put(ws, 'A1:B1', cfg.company || '', { font: { size: 9 }, alignment: { vertical: 'middle', wrapText: true } });
        put(ws, 'C1:F1', X ? 'PHIẾU KIỂM KÊ BỔ SUNG' : 'PHIẾU KIỂM KÊ', { font: { bold: true, size: 18 }, alignment: { horizontal: 'center', vertical: 'middle' } });
        put(ws, 'G1:H1', cfg.formCode || 'BM-TCKT11', { font: { size: 9.5, italic: true }, alignment: { horizontal: 'right', vertical: 'middle' } });
        const L = { font: { bold: true }, alignment: { vertical: 'middle' } }, V = { alignment: { vertical: 'middle' } }, dots = '.......................................................';
        put(ws, 'A3:B3', 'Bộ phận kho:', L); put(ws, 'C3:E3', info.boPhan || '', V);
        put(ws, 'F3', 'Số phiếu:', { font: { bold: true }, alignment: { horizontal: 'right', vertical: 'middle' } }); put(ws, 'G3:H3', p.template ? 'PT-.........' : sn, { font: { bold: true, size: 14 }, alignment: { vertical: 'middle' } });
        put(ws, 'A4:B4', 'Thời gian kiểm kê:', L); put(ws, 'C4:E4', 'từ ' + (!X && cfg.start ? cfg.start : '..........') + ' đến ' + (!X && cfg.end ? cfg.end : '..........'), V);
        put(ws, 'F4', 'Ngày:', { font: { bold: true }, alignment: { horizontal: 'right', vertical: 'middle' } }); put(ws, 'G4:H4', cfg.ngay || '....../....../........', V);
        put(ws, 'A5:D5', 'BAN KIỂM KÊ' + (p.groups === 2 ? ' — NHÓM ' + gN + '/2' : '') + ':', { font: { bold: true } });
        put(ws, 'B6:C6', 'Người đếm:', L); put(ws, 'D6:H6', (B ? p.demB : p.dem) || dots, V);
        put(ws, 'B7:C7', 'Người ghi chép:', L); put(ws, 'D7:H7', (B ? p.ghiB : p.ghi) || dots, V);
        put(ws, 'B8:C8', 'Người nhập liệu:', L); put(ws, 'D8:H8', p.nhap || dots, V);
        const area = X ? '...........' : p.kind === 'cxd' ? 'Chưa xác định vị trí' : p.kv + (p.kho ? ' - ' + p.kho : '');
        put(ws, 'A9:B9', 'Khu vực kiểm kê:', L); put(ws, 'C9', area, { font: { bold: true }, alignment: { vertical: 'middle' } });
        put(ws, 'D9', 'Dãy:', { font: { bold: true }, alignment: { horizontal: 'right', vertical: 'middle' } }); put(ws, 'E9:F9', X ? '...........' : p.days.join(', '), { font: { bold: true }, alignment: { wrapText: true, vertical: 'middle' } });
        put(ws, 'G9', 'Kho hàng:', { font: { bold: true }, alignment: { horizontal: 'right', vertical: 'middle' } }); put(ws, 'H9', p.khoHang || (X ? '.........' : ''), { font: { bold: true }, alignment: { vertical: 'middle' } });
        ws.getRow(9).height = Math.max(20, 16 * Math.ceil((p.days.join(', ').length || 1) / 28));
        const hr = ws.getRow(10); hr.values = ['STT', 'Dãy - Ô - Tầng', 'Mã hàng', 'ĐVT', 'Quy cách', 'Số lượng kiểm đếm', null, 'Ghi chú']; ws.mergeCells('F10:G10'); hdrRow(hr, T, 30);
        lines.forEach(l => {
          const r = ws.addRow([l.stt, l.dot || '', l.ma || '', l.dvt || '', l.qc != null ? Number(l.qc) : null, null, null, null]); r.height = 26;
          const rn = r.number; ws.mergeCells(`F${rn}:G${rn}`);
          r.eachCell({ includeEmpty: true }, (c, n) => { c.border = box; c.font = F({ size: 11, bold: n === 3 }); c.alignment = { vertical: 'middle', horizontal: n === 2 || n === 3 ? 'left' : 'center', shrinkToFit: n === 2 || n === 3 }; });
          r.getCell(1).numFmt = '0'; r.getCell(5).numFmt = INT;
          if (l.kind === 'plan' && !l.ma) r.getCell(3).fill = solid(T.mute);
        });
        const last = ws.rowCount + 1;
        put(ws, 'A' + last + ':H' + last, (p.template ? 'Phiếu trắng: người phát ghi số PT-01, PT-02… vào ô Số phiếu và vào bảng kê. Ghi đủ Kho, Dãy - Ô - Tầng, Mã hàng cho từng dòng. ' : '') + 'Ghi số lượng theo dạng kiện × quy cách + lẻ (ví dụ 5×24+3) hoặc tổng số. Mã thực tế khác mã in sẵn: gạch mã in sẵn, ghi mã thực tế vào Ghi chú. Ô mã tô xám: vị trí chưa có mã, ghi mã thực tế. Mã phát sinh: ghi vào dòng trống cuối phiếu. Vị trí hết hàng: ghi 0.', { font: { italic: true, size: 9 }, alignment: { wrapText: true, vertical: 'top' } });
        ws.getRow(last).height = 28;
        signRows(ws, last + 2, titles, PSIGN);
      }
    }
    return wb.xlsx.writeBuffer();
  };

  /* ---------- 7b. Form phiếu trắng: in 2 mặt, 30 dòng mỗi mặt, không có phần ký ---------- */
  K.blankFormWorkbook = async (cfg) => {
    const wb = new (EJ().Workbook)(); const T = theme(cfg); const per = cfg.ptRows || 30;
    const ws = wb.addWorksheet('PHIEU_TRANG', { views: [{ showGridLines: false }], pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, horizontalCentered: true, margins: { left: 0.35, right: 0.35, top: 0.4, bottom: 0.45, header: 0.2, footer: 0.2 } }, headerFooter: { oddFooter: '&L&"Times New Roman"&8Phiếu kiểm kê (phiếu trắng) · ' + (cfg.ky || '') + '&R&"Times New Roman"&8Mặt &P/&N' } });
    PW.forEach((w, i) => ws.getColumn(i + 1).width = w);
    ws.getRow(1).height = 42;
    const logo = addLogo(wb, ws, cfg, 46, { maxW: 150 });
    if (!logo) put(ws, 'A1:B1', cfg.company || '', { font: { size: 9 }, alignment: { vertical: 'middle', wrapText: true } });
    put(ws, 'C1:F1', 'PHIẾU KIỂM KÊ', { font: { bold: true, size: 17 }, alignment: { horizontal: 'center', vertical: 'middle' } });
    put(ws, 'G1:H1', cfg.formCode || 'BM-TCKT11', { font: { size: 9.5, italic: true }, alignment: { horizontal: 'right', vertical: 'middle' } });
    const L = { font: { bold: true }, alignment: { vertical: 'middle' } }, V = { alignment: { vertical: 'middle' } }, dots = '................................................';
    put(ws, 'A2:B2', 'Khu vực:', L); put(ws, 'C2', '....................', V); put(ws, 'D2', 'Dãy:', { font: { bold: true }, alignment: { horizontal: 'right', vertical: 'middle' } }); put(ws, 'E2:F2', '..................................', V);
    put(ws, 'G2', 'Số phiếu:', { font: { bold: true }, alignment: { horizontal: 'right', vertical: 'middle' } }); put(ws, 'H2', 'PT-........', { font: { bold: true, size: 12 }, alignment: { vertical: 'middle' } });
    put(ws, 'A3:B3', 'Người đếm:', L); put(ws, 'C3:E3', dots, V); put(ws, 'F3', 'Ngày:', { font: { bold: true }, alignment: { horizontal: 'right', vertical: 'middle' } }); put(ws, 'G3:H3', cfg.ngay || '....../....../........', V);
    put(ws, 'A4:B4', 'Người ghi chép:', L); put(ws, 'C4:E4', dots, V); put(ws, 'F4', 'Kho hàng:', { font: { bold: true }, alignment: { horizontal: 'right', vertical: 'middle' } }); put(ws, 'G4:H4', '....................', V);
    [2, 3, 4].forEach(r => ws.getRow(r).height = 20);
    const head = r => { const hr = ws.getRow(r); hr.values = ['STT', 'Dãy - Ô - Tầng', 'Mã hàng', 'ĐVT', 'Số lượng kiểm đếm', null, null, 'Ghi chú']; ws.mergeCells(`E${r}:G${r}`); hdrRow(hr, T, 26); };
    const body = (r0, from) => { for (let j = 0; j < per; j++) { const r = ws.getRow(r0 + j); r.values = [from + j, null, null, null, null, null, null, null]; ws.mergeCells(`E${r0 + j}:G${r0 + j}`); r.height = 25; r.eachCell({ includeEmpty: true }, (c, n) => { c.border = box; c.font = F({ size: 11 }); c.alignment = { vertical: 'middle', horizontal: 'center' }; }); } };
    head(5); body(6, 1);
    const p2 = 6 + per; ws.getRow(p2 - 1).addPageBreak();
    put(ws, `A${p2}:E${p2}`, 'Mặt sau', { font: { italic: true, size: 10 }, alignment: { vertical: 'middle' } }); put(ws, `G${p2}`, 'Số phiếu:', { font: { bold: true }, alignment: { horizontal: 'right', vertical: 'middle' } }); put(ws, `H${p2}`, 'PT-........', { font: { bold: true, size: 12 }, alignment: { vertical: 'middle' } }); ws.getRow(p2).height = 24;
    head(p2 + 1); body(p2 + 2, per + 1);
    return wb.xlsx.writeBuffer();
  };
  /* ---------- 7c. Xem trước 1 phiếu trên app (HTML) ---------- */
  K.previewHtml = (plan, id, cfg, logoUrl, nShow = 18) => {
    const e = K.esc, blank = id === 'PT'; const p = blank ? { id: 'PT-........', kv: '', days: [], kho: '', khoHang: '', dem: '', ghi: '', nhap: '', groups: 1 } : plan.phieu.find(x => x.id === id); if (!p) return '';
    const L = blank ? Array.from({ length: nShow }, (_, i) => ({ stt: i + 1 })) : plan.lines.filter(l => l.phieu === id);
    const rows = L.slice(0, nShow).map(l => `<tr><td>${l.stt}</td><td class="l">${e(l.dot || '')}</td><td class="l b${!blank && l.kind === 'plan' && !l.ma ? ' g' : ''}">${e(l.ma || '')}</td><td>${e(l.dvt || '')}</td>${blank ? '' : `<td>${l.qc != null ? e(K.fmt(l.qc)) : ''}</td>`}<td class="w"></td><td></td></tr>`).join('');
    const more = L.length > nShow ? `<p class="more">… còn ${L.length - nShow} dòng${blank ? '' : ' và phần chữ ký'} trong file tải về</p>` : '';
    const d = '..........................';
    return `<div class="pv-page"><div class="pv-h"><div class="pv-logo">${logoUrl ? `<img src="${e(logoUrl)}" alt="">` : e(cfg.company || '')}</div><div class="pv-t">PHIẾU KIỂM KÊ</div><div class="pv-c">${e(cfg.formCode || 'BM-TCKT11')}</div></div>
<div class="pv-m"><span><b>Số phiếu:</b> ${e(p.id)}${p.groups === 2 ? ' (N1, N2)' : ''}</span><span><b>Khu vực:</b> ${e(blank ? d : p.kv + (p.kho ? ' - ' + p.kho : ''))}</span><span><b>Dãy:</b> ${e(blank ? d : p.days.join(', '))}</span><span><b>Kho hàng:</b> ${e(p.khoHang || (blank ? d : ''))}</span><span><b>Người đếm:</b> ${e(p.dem || d)}</span><span><b>Người ghi:</b> ${e(p.ghi || d)}</span>${blank ? '' : `<span><b>Người nhập liệu:</b> ${e(p.nhap || d)}</span>`}</div>
<table class="pv-tb"><thead><tr><th>STT</th><th>Dãy - Ô - Tầng</th><th>Mã hàng</th><th>ĐVT</th>${blank ? '' : '<th>Quy cách</th>'}<th class="w"${blank ? ' style="width:40%"' : ''}>Số lượng kiểm đếm</th><th>Ghi chú</th></tr></thead><tbody>${rows}</tbody></table>${more}</div>`;
  };

  /* ---------- 8. File nhập liệu: mỗi khu vực 1 sheet + TH_KK cộng từ các sheet ---------- */
  K.ENTRY = ['Số phiếu', 'Số nhóm', 'STT', 'Mã dòng', 'Khu vực', 'Kho', 'D-Ô-T', 'Dãy', 'Ô', 'Tầng', 'Mã hàng', 'Mã đánh lại', 'Mã chốt', 'Tên hàng hóa', 'ĐVT', 'Quy cách', 'SL kiểm kê nhóm 1', 'SL kiểm kê nhóm 2', 'So sánh 1 (N1 - N2)', 'SL chốt lần 1', 'SL chốt lần 2', 'SL chốt', 'Ghi chú', 'Có trong TH_KK', 'Dòng gốc'];
  const EC = Object.fromEntries(K.ENTRY.map((n, i) => [n, colL(i + 1)])); K.EC = EC;
  const sheetName = kv => String(kv).replace(/[\[\]:*?\/\\]/g, ' ').slice(0, 31) || 'KV';
  const qs = n => /^[A-Za-z0-9_]+$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`;
  const rowFormulas = (r, free, th) => {
    const c = EC, f = {};
    const D = `${c['D-Ô-T']}${r}`, T = `TRIM(${D})`, kvLike = `LEFT(${T},2)="KV"`, p1 = `FIND("-",${D})`, p2 = `FIND("-",${D},${p1}+1)`;
    if (free) {
      f[c['Dãy']] = `IF(${T}="","",IF(OR(${kvLike},ISERROR(${p1})),UPPER(${T}),UPPER(TRIM(LEFT(${D},${p1}-1)))))`;
      f[c['Ô']] = `IF(OR(${T}="",${kvLike}),"",IFERROR(TRIM(MID(${D},${p1}+1,IFERROR(${p2},LEN(${D})+1)-${p1}-1)),""))`;
      f[c['Tầng']] = `IF(OR(${T}="",${kvLike}),"",IFERROR(TRIM(MID(${D},${p2}+1,50)),""))`;
      f[c['Kho']] = `IF(${c['Dãy']}${r}="","",IFERROR(VLOOKUP(${c['Dãy']}${r},DS!$C:$D,2,FALSE),""))`;
    }
    f[c['Mã chốt']] = `IF(TRIM(${c['Mã đánh lại']}${r})<>"",UPPER(TRIM(${c['Mã đánh lại']}${r})),IF(TRIM(${c['Mã hàng']}${r})<>"",UPPER(TRIM(${c['Mã hàng']}${r})),""))`;
    f[c['Tên hàng hóa']] = `IF(${c['Mã chốt']}${r}="","",IFERROR(VLOOKUP(${c['Mã chốt']}${r},DM!$A:$D,2,FALSE),"Mã không có trong danh mục"))`;
    f[c['ĐVT']] = `IF(${c['Mã chốt']}${r}="","",IFERROR(VLOOKUP(${c['Mã chốt']}${r},DM!$A:$D,3,FALSE),""))`;
    f[c['Quy cách']] = `IF(${c['Mã chốt']}${r}="","",IFERROR(VLOOKUP(${c['Mã chốt']}${r},DM!$A:$D,4,FALSE),""))`;
    const n1 = `${c['SL kiểm kê nhóm 1']}${r}`, n2 = `${c['SL kiểm kê nhóm 2']}${r}`, g = `${c['Số nhóm']}${r}`;
    f[c['So sánh 1 (N1 - N2)']] = `IF(AND(${g}=2,ISNUMBER(${n1}),ISNUMBER(${n2})),${n1}-${n2},"")`;
    f[c['SL chốt lần 1']] = `IF(${g}=2,IF(AND(ISNUMBER(${n1}),ISNUMBER(${n2}),${n1}=${n2}),${n1},""),IF(ISNUMBER(${n1}),${n1},""))`;
    f[c['SL chốt']] = `IF(ISNUMBER(${c['SL chốt lần 2']}${r}),${c['SL chốt lần 2']}${r},${c['SL chốt lần 1']}${r})`;
    if (th) f[c['Có trong TH_KK']] = `IF(${c['Mã chốt']}${r}="","",IF(COUNTIF(TH_KK!$A:$A,${c['Mã chốt']}${r})>0,"Có","Chưa"))`;
    return f;
  };
  K.entryWorkbook = async (M, plan, cfg, stock) => {
    const wb = new (EJ().Workbook)(); wb.creator = 'Hệ thống hỗ trợ công tác kiểm kê'; const T = theme(cfg);
    const book = K.bookBy(stock, cfg.khoBook); const extra = cfg.extraRows || 150;
    const ci = n => K.ENTRY.indexOf(n) + 1;
    const W = [10, 7, 6, 13, 8, 7, 15, 9, 6, 7, 16, 16, 16, 40, 7, 8, 12, 12, 11, 11, 11, 11, 18, 9, 12];
    const IN = ['Mã đánh lại', 'SL kiểm kê nhóm 1', 'SL chốt lần 2', 'Ghi chú'].map(ci);
    const NUMC = ['Quy cách', 'SL kiểm kê nhóm 1', 'SL kiểm kê nhóm 2', 'So sánh 1 (N1 - N2)', 'SL chốt lần 1', 'SL chốt lần 2', 'SL chốt'].map(ci);
    const kvs = [...new Set(plan.phieu.map(p => p.kv))].sort(K.kvSort), sheets = [];
    for (const kv of kvs) {
      const sn = sheetName(kv); sheets.push({ kv, sn });
      const ws = wb.addWorksheet(sn, { views: [{ state: 'frozen', xSplit: 4, ySplit: 1 }] });
      ws.columns = W.map((w, i) => ({ header: K.ENTRY[i], width: w })); hdrRow(ws.getRow(1), T, 36);
      const lines = plan.lines.filter(l => l.kv === kv && plan.phieu.some(p => p.id === l.phieu && p.kv === kv));
      let r = 2, prev = '';
      const write = (l) => {
        const row = ws.getRow(r), free = !l || l.kind === 'blank', emp = l && l.kind === 'plan' && !l.ma, two = l ? l.groups === 2 : false;
        const vals = l ? [l.phieu, l.groups, l.stt, l.key, kv, free ? null : (l.kho || ''), l.dot || null, free ? null : l.day, free ? null : (l.o || ''), free ? null : (l.tang || ''), l.ma || null] : [null, 1, null, null, kv];
        row.values = vals; row.getCell(ci('Dòng gốc')).value = l ? (l.src || null) : null;
        for (const [col, fx] of Object.entries(rowFormulas(r, free, cfg.thSheet !== false))) row.getCell(col).value = { formula: fx };
        for (let c = 1; c <= K.ENTRY.length; c++) {
          const cell = row.getCell(c); cell.font = F({ size: 10.5 }); let edit = IN.includes(c);
          if (c === ci('SL kiểm kê nhóm 2') || c === ci('SL chốt lần 1')) edit = two || !l;
          if (free && (c === ci('D-Ô-T') || c === ci('Mã hàng'))) edit = true;
          if (emp && c === ci('Mã hàng')) edit = true;
          if (!l && (c === ci('Số phiếu') || c === ci('Số nhóm'))) edit = true;
          cell.protection = { locked: !edit };
          if (edit) cell.fill = solid(T.input); else if (c === ci('SL kiểm kê nhóm 2') || c === ci('SL chốt lần 1')) cell.fill = solid(T.mute);
          if (NUMC.includes(c)) cell.numFmt = c === ci('Quy cách') ? INT : 'General';
        }
        const pk = l ? l.phieu : '__extra';
        if (pk !== prev) for (let c = 1; c <= K.ENTRY.length; c++) row.getCell(c).border = { top: { style: 'medium', color: { argb: l ? 'FF' + T.acc : 'FFB45309' } } };
        prev = pk; r++;
      };
      lines.forEach(write); for (let j = 0; j < extra; j++) write(null);
      const R = r - 1;
      ws.dataValidations.add(`${EC['D-Ô-T']}2:${EC['D-Ô-T']}${R}`, { type: 'list', allowBlank: true, showErrorMessage: false, formulae: [`DS!$A$2:$A$${Math.max(2, M.lists.pos.length + 1)}`] });
      for (const h of ['Mã đánh lại', 'Mã hàng']) ws.dataValidations.add(`${EC[h]}2:${EC[h]}${R}`, { type: 'list', allowBlank: true, showErrorMessage: false, formulae: [`DM!$A$2:$A$${Math.max(2, M.dm.length + 1)}`] });
      for (const h of ['SL kiểm kê nhóm 1', 'SL kiểm kê nhóm 2', 'SL chốt lần 1', 'SL chốt lần 2']) ws.dataValidations.add(`${EC[h]}2:${EC[h]}${R}`, { type: 'decimal', operator: 'greaterThanOrEqual', allowBlank: true, showErrorMessage: true, errorTitle: 'Số lượng', error: 'Nhập số hoặc công thức, ví dụ =5*24+3', formulae: [0] });
      ws.dataValidations.add(`${EC['Số nhóm']}2:${EC['Số nhóm']}${R}`, { type: 'list', allowBlank: true, formulae: ['"1,2"'] });
      const ss = EC['So sánh 1 (N1 - N2)'], c1 = EC['SL chốt lần 1'], n1 = EC['SL kiểm kê nhóm 1'], n2 = EC['SL kiểm kê nhóm 2'], sg = EC['Số nhóm'];
      ws.addConditionalFormatting({ ref: `${ss}2:${ss}${R}`, rules: [{ type: 'expression', priority: 1, formulae: [`AND(ISNUMBER(${ss}2),${ss}2<>0)`], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFF6D5D1' } }, font: { color: { argb: 'FF9C2B20' }, bold: true } } }] });
      ws.addConditionalFormatting({ ref: `${c1}2:${c1}${R}`, rules: [{ type: 'expression', priority: 2, formulae: [`AND(${sg}2=2,ISNUMBER(${n1}2),ISNUMBER(${n2}2),NOT(ISNUMBER(${c1}2)))`], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFBE3C4' } } } }] });
      if (cfg.thSheet !== false) { const y = EC['Có trong TH_KK']; ws.addConditionalFormatting({ ref: `${y}2:${y}${R}`, rules: [{ type: 'cellIs', operator: 'equal', priority: 3, formulae: ['"Chưa"'], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFBE3C4' } } } }] }); }
      ws.autoFilter = { from: 'A1', to: colL(K.ENTRY.length) + '1' };
      if (cfg.protect) await ws.protect('', { selectLockedCells: true, selectUnlockedCells: true, autoFilter: true, formatColumns: true });
    }
    if (cfg.thSheet !== false) K.thSheet(wb, M, cfg, T, sheets, book);
    const ds = wb.addWorksheet('DS', { state: 'hidden' });
    ds.getCell('A1').value = 'D-Ô-T'; M.lists.pos.forEach((v, i) => ds.getCell(i + 2, 1).value = v);
    ds.getCell('C1').value = 'Dãy'; ds.getCell('D1').value = 'Kho'; M.lists.dayKho.forEach(([d, k], i) => { ds.getCell(i + 2, 3).value = d; ds.getCell(i + 2, 4).value = k; });
    const dm = wb.addWorksheet('DM', { state: 'hidden' });
    dm.addRow(['Mã', 'Tên', 'ĐVT', 'Quy cách', 'Thương hiệu', 'Nhóm chính']);
    for (const p of M.dm) dm.addRow([p.ma, p.ten, p.dvt, p.qc != null ? Number(p.qc) : null, p.th, p.nc]);
    const meta = wb.addWorksheet('_META', { state: 'veryHidden' });
    meta.getCell('A1').value = JSON.stringify({ v: 4, ky: cfg.ky, ngay: cfg.ngay, company: cfg.company, loai: cfg.loai, nhh: cfg.nhh, nc: cfg.nc, khoBook: cfg.khoBook, kvs, sheets, sign: cfg.sign, accent: cfg.accent, phieu: plan.phieu.map(p => ({ id: p.id, kv: p.kv, days: p.days, groups: p.groups, kho: p.kho, kind: p.kind, nhap: p.nhap, dem: p.dem, demB: p.demB, n: p.n, nCode: p.nCode })) });
    return wb.xlsx.writeBuffer();
  };
  // TH_KK: mọi mã có tồn sổ + mọi mã trong masterdata; mỗi cột KV = SUMIF trên sheet KV đó; SL kiểm kê = tổng các cột KV
  K.thSheet = (wb, M, cfg, T, sheets, book) => {
    const th = wb.addWorksheet('TH_KK', { properties: { outlineLevelCol: 1 } });
    const k0 = cfg.khoBook && cfg.khoBook.length ? cfg.khoBook : []; const khos = k0.length ? k0 : ['Sổ sách'];
    const codes = new Map(), dmMap = new Map(M.dm.map(p => [p.ma, p])), inScope = K.scopeFn(cfg, dmMap);
    for (const b of book.values()) if (inScope(b.ma)) codes.set(b.ma, dmMap.get(b.ma) || { ma: b.ma, ten: b.ten, dvt: b.dvt, qc: null, th: '' });
    for (const r of M.rows) if (r.ma && !codes.has(r.ma)) codes.set(r.ma, dmMap.get(r.ma) || { ma: r.ma, ten: r.ten, dvt: r.dvt, qc: r.qc, th: '' });
    const daysOf = new Map(); for (const r of M.rows) if (r.ma) { if (!daysOf.has(r.ma)) daysOf.set(r.ma, []); const a = daysOf.get(r.ma); if (!a.includes(r.day)) a.push(r.day); }
    const kvs = sheets.map(s => s.kv);
    const head = ['Mã chốt', 'Tên hàng hóa', 'Thương hiệu', 'ĐVT', 'Quy cách', ...khos, 'Tổng sổ sách', 'SL kiểm kê', ...kvs, 'Chênh lệch', 'Đơn giá BQ', 'Giá trị chênh', 'Dãy'];
    const cK0 = 6, cTot = cK0 + khos.length, cKK = cTot + 1, cKV0 = cKK + 1, cDiff = cKV0 + kvs.length, cPrice = cDiff + 1, cVal = cPrice + 1, cDay = cVal + 1;
    const wd = { 1: 16, 2: 40, 3: 11, 4: 7, 5: 9 }; head.forEach((h, i) => th.getColumn(i + 1).width = wd[i + 1] || 12);
    th.getColumn(cTot).width = 14; th.getColumn(cKK).width = 13; th.getColumn(cDiff).width = 13; th.getColumn(cPrice).width = 13; th.getColumn(cVal).width = 17; th.getColumn(cDay).width = 26;
    for (let c = cK0; c < cTot; c++) th.getColumn(c).outlineLevel = 1;
    for (let c = cKV0; c < cDiff; c++) th.getColumn(c).outlineLevel = 1;
    [3, 4, 5, cPrice].forEach(c => th.getColumn(c).outlineLevel = 1);
    const endT = colL(cDiff - 1);
    banner(th, 'A1:' + endT + '1', 'TỔNG HỢP KIỂM KÊ — ' + cfg.ky, T, 16); th.getRow(1).height = 34;
    put(th, 'A2:' + endT + '2', 'Tự cộng từ các sheet khu vực. Bấm dấu +/− trên đầu cột để mở/đóng cột chi tiết.', { font: { italic: true, size: 9.5 }, alignment: { horizontal: 'center', vertical: 'middle' } });
    const colRef = (sn, n) => `${qs(sn)}!$${EC[n]}:$${EC[n]}`;
    put(th, colL(cDiff) + '1:' + colL(cPrice) + '1', 'Tổng SL chốt các sheet khu vực', { font: { size: 10 }, alignment: { horizontal: 'right', vertical: 'middle' } });
    put(th, colL(cVal) + '1', { formula: sheets.map(s => `SUM(${colRef(s.sn, 'SL chốt')})`).join('+') || '0' }, { font: { bold: true }, numFmt: INT, alignment: { vertical: 'middle' } });
    put(th, colL(cDiff) + '2:' + colL(cPrice) + '2', 'SL của mã chưa có trong bảng này', { font: { size: 10 }, alignment: { horizontal: 'right', vertical: 'middle' } });
    const hr = th.getRow(5); hr.values = head; hdrRow(hr, T, 34);
    const n0 = 6; let r = n0;
    for (const p of codes.values()) {
      const b = book.get(p.ma) || { per: {}, sl: 0, gt: 0 }; const row = th.getRow(r);
      row.values = [p.ma, p.ten, p.th || '', p.dvt, p.qc != null ? Number(p.qc) : null, ...khos.map(k => k === 'Sổ sách' ? b.sl : (b.per[k] || 0)),
        { formula: `SUM(${colL(cK0)}${r}:${colL(cTot - 1)}${r})` }, kvs.length ? { formula: `SUM(${colL(cKV0)}${r}:${colL(cDiff - 1)}${r})` } : 0,
        ...sheets.map(s => ({ formula: `SUMIF(${colRef(s.sn, 'Mã chốt')},$A${r},${colRef(s.sn, 'SL chốt')})` })),
        { formula: `${colL(cKK)}${r}-${colL(cTot)}${r}` }, b.sl ? Math.round(b.gt / b.sl) : 0, { formula: `${colL(cDiff)}${r}*${colL(cPrice)}${r}` }, (daysOf.get(p.ma) || []).join(', ')];
      row.font = F({ size: 10.5 }); r++;
    }
    const n1 = Math.max(n0, r - 1);
    put(th, colL(cVal) + '2', { formula: `${colL(cVal)}1-SUM(${colL(cKK)}${n0}:${colL(cKK)}${n1 + 500})` }, { font: { bold: true, color: { argb: 'FF9C2B20' } }, numFmt: INT, alignment: { vertical: 'middle' } });
    put(th, 'A4', 'Tổng (theo bộ lọc)', { font: { bold: true } });
    for (let c = cK0; c <= cVal; c++) if (c !== cPrice) { const cell = th.getCell(4, c); cell.value = { formula: `SUBTOTAL(9,${colL(c)}${n0}:${colL(c)}${n1 + 500})` }; cell.font = F({ bold: true }); cell.numFmt = INT; }
    for (let c = 5; c <= cVal; c++) th.getColumn(c).numFmt = INT;
    th.autoFilter = { from: { row: 5, column: 1 }, to: { row: 5, column: head.length } };
    th.addConditionalFormatting({ ref: `${colL(cDiff)}${n0}:${colL(cDiff)}${n1}`, rules: [{ type: 'cellIs', operator: 'notEqual', priority: 1, formulae: ['0'], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFF6D5D1' } } } }] });
    return th;
  };

  K.unknownWorkbook = async (locs, products, cfg) => {
    const wb = new (EJ().Workbook)(); const T = theme(cfg); const P = products.map;
    const bad = locs.rows.filter(r => r.ma && !P.has(r.ma));
    sheet(wb, T, 'MA_KHONG_CO_TRONG_DM', [['STT', 6], ['Kho', 8], ['Dãy', 10], ['Ô', 6], ['Tầng', 8], ['D-Ô-T', 16], ['Mã hàng', 18], ['Sheet', 12], ['Dòng trong file vị trí', 12], ['Ghi chú xử lý', 30]],
      bad.map((r, i) => { const [sh, row] = r.src.split('!'); return [i + 1, r.kho, r.day, r.o, r.tang, r.o ? [r.day, r.o, r.tang].filter(Boolean).join('-') : r.day, r.ma, sh, Number(row), '']; }), [1, 9],
      ['MÃ TRONG DANH SÁCH VỊ TRÍ KHÔNG CÓ TRONG DANH MỤC', bad.length + ' dòng · ' + new Set(bad.map(r => r.ma)).size + ' mã · file vị trí: ' + (locs.file || '') + ' · danh mục: ' + (products.file || '')], cfg, [], true);
    return wb.xlsx.writeBuffer();
  };
  /* ---------- 9. Masterdata (xuất xem) ---------- */
  K.masterWorkbook = async (M, cfg) => {
    const wb = new (EJ().Workbook)(); const T = theme(cfg); const ws = wb.addWorksheet('MASTERDATA', { views: [{ state: 'frozen', ySplit: 1 }] });
    const cols = [['STT', 6], ['Khu vực', 8], ['Kho', 6], ['Kho hàng', 10], ['Dãy', 8], ['Ô', 5], ['Tầng', 6], ['D-Ô-T', 12], ['Mã hàng', 15], ['Tên hàng hóa', 44], ['ĐVT', 6], ['Quy cách', 8], ['Thương hiệu', 10], ['Nhóm chính', 24], ['Tồn sổ', 10], ['Dòng gốc', 12]];
    cols.forEach((c, i) => ws.getColumn(i + 1).width = c[1]); const h = ws.getRow(1); h.values = cols.map(c => c[0]); hdrRow(h, T);
    M.rows.forEach((r, i) => { const row = ws.addRow([i + 1, r.kv, r.kho, r.khoHang, r.day, r.o, r.tang, r.dot, r.ma, r.ten, r.dvt, r.qc != null ? Number(r.qc) : null, r.th, r.nc, r.book != null ? Number(r.book) : null, r.src]); row.font = F({ size: 10.5 }); });
    ws.getColumn(12).numFmt = INT; ws.getColumn(15).numFmt = NUM; ws.autoFilter = { from: 'A1', to: 'P1' };
    return wb.xlsx.writeBuffer();
  };

  /* ---------- 10. Đọc file nhập liệu (mọi sheet khu vực) ---------- */
  K.parseEntry = (wb, fname) => {
    let meta = null; const ms = wb.Sheets['_META']; if (ms && ms.A1) try { meta = JSON.parse(ms.A1.v); } catch (e) { }
    const dm = new Map(); const ds = wb.Sheets['DM'];
    if (ds) for (const r of K.aoa(ds).slice(1)) { const m = K.code(r[0]); if (m) dm.set(m, { ma: m, ten: K.txt(r[1]), dvt: K.txt(r[2]), qc: K.num(r[3]) || null, th: K.txt(r[4]), nc: K.txt(r[5]) }); }
    const rows = [], warn = []; let nSheets = 0;
    for (const sn of wb.SheetNames) {
      if (['TH_KK', 'DM', 'DS', '_META', 'TIEN_DO'].includes(sn)) continue;
      const sh = wb.Sheets[sn], a = K.aoa(sh); const h = (a[0] || []).map(K.norm), ix = n => h.indexOf(K.norm(n));
      const c = Object.fromEntries(K.ENTRY.map(n => [n, ix(n)]));
      if (c['Mã dòng'] < 0 || c['SL kiểm kê nhóm 1'] < 0) continue; nSheets++;
      let extra = 0;
      const cellAt = (r, n) => c[n] >= 0 ? sh[XL().utils.encode_cell({ r, c: c[n] })] : null;
      for (let r = 1; r < a.length; r++) {
        const x = a[r] || [], gv = n => c[n] >= 0 ? x[c[n]] : null;
        let key = K.txt(gv('Mã dòng'));
        const maIn = K.code(gv('Mã hàng')), maRe = K.code(gv('Mã đánh lại')), ma = maRe || maIn;
        const n1 = K.num(gv('SL kiểm kê nhóm 1')), n2 = K.num(gv('SL kiểm kê nhóm 2')), c2 = K.num(gv('SL chốt lần 2'));
        const grp = K.num(gv('Số nhóm')) === 2 ? 2 : 1;
        const cc = cellAt(r, 'SL chốt lần 1'); const typed = cc && !cc.f && cc.v != null && cc.v !== '' ? K.num(cc.v) : null;
        const dotTxt = K.txt(gv('D-Ô-T'));
        if (!key && !ma && n1 == null && n2 == null && c2 == null && typed == null) continue;
        if (!key) key = 'THEM-' + sn + '-' + pad(++extra);
        const bad = [n1, n2, c2, typed].some(v => Number.isNaN(v)), ok = v => v != null && !Number.isNaN(v);
        let c1 = null, mismatch = false;
        if (ok(typed)) c1 = typed; else if (grp === 2) { if (ok(n1) && ok(n2)) { if (n1 === n2) c1 = n1; else mismatch = true; } } else if (ok(n1)) c1 = n1;
        const fin = ok(c2) ? c2 : c1, d = dm.get(ma);
        const sp = K.splitDot(dotTxt); const day = dayKey(gv('Dãy')) || sp.day; let o = K.txt(gv('Ô')) || sp.o; if (/^\d$/.test(o)) o = '0' + o;
        const row = { key, sheet: sn, phieu: K.txt(gv('Số phiếu')) || (key.startsWith('THEM-') ? '' : key.replace(/-\d+$/, '')), groups: grp, stt: K.num(gv('STT')), kv: K.code(gv('Khu vực')) || K.code(sn), kho: K.txt(gv('Kho')), dot: dotTxt, day, o, tang: K.txt(gv('Tầng')) || sp.tang, maIn, maRe, ma, ten: d ? d.ten : K.txt(gv('Tên hàng hóa')), dvt: d ? d.dvt : K.txt(gv('ĐVT')), qc: d ? d.qc : null, n1: ok(n1) ? n1 : null, n2: ok(n2) ? n2 : null, c1, c2: ok(c2) ? c2 : null, q1: c1, kl: ok(c2) ? c2 : null, fin, mismatch, note: K.txt(gv('Ghi chú')), src: K.txt(gv('Dòng gốc')), file: fname, kind: key.startsWith('THEM-') ? 'free' : maIn ? 'plan' : 'free', xl: r + 1 };
        if (bad) warn.push({ k: 'Số lượng không phải số', r: row });
        if (mismatch) warn.push({ k: 'Hai nhóm đếm lệch nhau, chưa có SL chốt lần 1', r: row });
        if (fin != null && fin !== 0 && !ma) warn.push({ k: 'Có số lượng nhưng thiếu mã hàng', r: row });
        if (ma && dm.size && !dm.has(ma)) warn.push({ k: 'Mã không có trong danh mục của file', r: row });
        if (key.startsWith('THEM-') && fin != null && !row.day) warn.push({ k: 'Dòng nhập thêm chưa có D-Ô-T', r: row });
        if (maRe && maIn && maRe !== maIn) row.recode = true;
        rows.push(row);
      }
    }
    if (!nSheets) throw new Error(fname + ': không tìm thấy sheet nhập liệu (cần cột Mã dòng và SL kiểm kê nhóm 1).');
    return { rows, warn, meta, dm, file: fname, nSheets };
  };

  /* ---------- 11. Đối chiếu ---------- */
  K.reconcile = (entries, stock, opt) => {
    const byKey = new Map(), warn = [], dm = new Map(); let meta = null;
    for (const E of entries) {
      meta = meta || E.meta; for (const [k, v] of E.dm) dm.set(k, v); warn.push(...E.warn);
      for (const r of E.rows) {
        const key = r.key.startsWith('THEM-') ? E.file + ':' + r.key : r.key; const o = byKey.get(key);
        if (o) { if (o.fin != null && r.fin != null && o.fin !== r.fin) warn.push({ k: 'Một mã dòng có số liệu khác nhau ở hai file (' + o.file + ' / ' + r.file + ')', r }); if (r.fin == null && o.fin != null) continue; }
        byKey.set(key, r);
      }
    }
    const rows = [...byKey.values()];
    const cfg = Object.assign({ loai: 'all' }, meta || {}, opt.cfg || {});
    const inScope = ma => cfg.loai === 'all' || dm.has(ma);
    const khoBook = opt.khoBook || cfg.khoBook, book = K.bookBy(stock, khoBook);
    const kvs = (meta && meta.kvs) || [...new Set(rows.map(r => r.kv).filter(Boolean))].sort(K.kvSort);
    const codes = new Map();
    const get = ma => { if (!codes.has(ma)) { const d = dm.get(ma), b = book.get(ma); codes.set(ma, { ma, ten: d?.ten || b?.ten || '', dvt: d?.dvt || b?.dvt || '', qc: d?.qc || null, th: d?.th || '', nc: d?.nc || '(Ngoài danh mục)', book: b ? b.sl : 0, bookGt: b ? b.gt : 0, per: b ? b.per : {}, cnt: 0, nLines: 0, nPending: 0, byKv: {}, lines: [] }); } return codes.get(ma); };
    for (const r of rows) {
      if (!r.ma) continue; const c = get(r.ma); c.lines.push(r);
      if (r.fin == null) { if (r.kind === 'plan' || r.mismatch) c.nPending++; continue; }
      c.cnt += r.fin; c.nLines++; const kv = r.kv || '(Khác)'; c.byKv[kv] = (c.byKv[kv] || 0) + r.fin;
    }
    for (const r of rows) if (r.recode) { const c = get(r.maIn); c.lines.push(Object.assign({}, r, { ma: r.maIn, fin: 0, note: 'Đánh lại thành ' + r.ma })); }
    for (const b of book.values()) if (inScope(b.ma)) get(b.ma); // toàn bộ mã trên sổ sách
    const tol = opt.tol || 0, tolPct = opt.tolPct || 0;
    for (const c of codes.values()) {
      c.price = c.book ? c.bookGt / c.book : 0; c.diff = c.cnt - c.book; c.diffGt = c.diff * c.price;
      const lim = Math.max(tol, Math.abs(c.book) * tolPct / 100);
      c.st = Math.abs(c.diff) <= lim + 1e-9 ? 'Khớp' : c.book <= 0 ? 'Ngoài sổ sách' : c.cnt === 0 && c.nLines === 0 ? 'Không tìm thấy' : c.diff > 0 ? 'Thừa' : 'Thiếu';
      c.final = c.lines.some(l => l.c2 != null);
    }
    const list = [...codes.values()].sort((a, b) => Math.abs(b.diffGt) - Math.abs(a.diffGt) || Math.abs(b.diff) - Math.abs(a.diff) || a.ma.localeCompare(b.ma));
    const kvSum = kvs.map(kv => { const R = rows.filter(r => r.kv === kv); const P = R.filter(r => r.kind === 'plan'); return { kv, plan: P.length, done: P.filter(r => r.fin != null).length, mism: R.filter(r => r.mismatch).length, qty: R.reduce((s, r) => s + (r.fin || 0), 0), nVar: list.filter(c => c.st !== 'Khớp' && c.byKv[kv] != null).length }; });
    const pending = rows.filter(r => r.kind === 'plan' && r.fin == null && !r.mismatch), mism = rows.filter(r => r.mismatch);
    const khos = khoBook && khoBook.length ? khoBook : (stock ? stock.khos : []);
    return { rows, list, cfg, warn, kvSum, kvs, khos, pending, mism, meta, dm, book };
  };
  K.groupSum = (R, key = 'nc') => {
    const m = new Map();
    for (const c of R.list) { const k = c[key] || '(Khác)'; const g = m.get(k) || { k, n: 0, nVar: 0, bookGt: 0, cntGt: 0, plus: 0, minus: 0 }; g.n++; if (c.st !== 'Khớp') g.nVar++; g.bookGt += c.bookGt; g.cntGt += c.cnt * c.price; if (c.diffGt > 0) g.plus += c.diffGt; else g.minus += c.diffGt; m.set(k, g); }
    return [...m.values()].sort((a, b) => b.bookGt - a.bookGt);
  };
  K.recountLines = (R, sel) => { const S = new Set(sel); const out = R.rows.filter(r => r.ma && S.has(r.ma)).sort((a, b) => a.key.localeCompare(b.key)); return { out, noLine: R.list.filter(c => S.has(c.ma) && !c.lines.length) }; };

  /* ---------- 12. Phiếu kiểm lại (xlsx, mỗi khu vực 1 sheet) ---------- */
  K.recountWorkbook = async (R, sel, cfg, showBook) => {
    const wb = new (EJ().Workbook)(); const T = theme(cfg); const { out, noLine } = K.recountLines(R, sel); const byMa = new Map(R.list.map(c => [c.ma, c]));
    const groups = new Map(); for (const r of out) { const k = r.kv || (r.phieu === 'CX001' ? 'Chưa có vị trí' : 'Khác'); if (!groups.has(k)) groups.set(k, []); groups.get(k).push(r); }
    if (noLine.length) groups.set('Tìm toàn kho', noLine.map(c => ({ key: '', phieu: '', stt: null, day: '', o: '', tang: '', ma: c.ma, ten: c.ten, dvt: c.dvt, c1: null })));
    const W = showBook ? [9, 5, 14, 16, 30, 7, 11, 11, 11, 14, 12] : [9, 5, 14, 16, 34, 7, 12, 16, 14];
    const last = colL(W.length);
    for (const [kv, L] of [...groups].sort((a, b) => K.kvSort(a[0], b[0]))) {
      const ws = wb.addWorksheet(kv.slice(0, 31), { views: [{ showGridLines: false }], pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: '6:6', horizontalCentered: true, margins: { left: 0.35, right: 0.35, top: 0.45, bottom: 0.6, header: 0.2, footer: 0.25 } }, headerFooter: { oddFooter: '&L&"Times New Roman"&9Phiếu đếm lại · ' + kv + '&R&"Times New Roman"&9Trang &P/&N' } });
      W.forEach((w, i) => ws.getColumn(i + 1).width = w);
      const logo = addLogo(wb, ws, cfg);
      put(ws, 'C1:' + last + '1', 'PHIẾU KIỂM ĐẾM LẠI', { font: { bold: true, size: 16 }, alignment: { horizontal: 'center', vertical: 'middle' } }); ws.getRow(1).height = 38;
      if (!logo && cfg.company) put(ws, 'A2:' + last + '2', cfg.company, { font: { size: 9 } });
      put(ws, 'A3:' + last + '3', 'Kỳ: ' + (cfg.ky || '') + '   ·   Khu vực: ' + kv + '   ·   Số dòng: ' + L.length + '   ·   Ngày: ....../....../........', { font: { bold: true } });
      const t = R.meta && R.meta.phieu ? R.meta.phieu.find(p => p.kv === kv) : null;
      put(ws, 'A4:' + last + '4', 'Người đếm: ' + (t && t.dem ? t.dem : '..............................') + '      Người nhập liệu: ' + (t && t.nhap ? t.nhap : '..............................'));
      const head = ['Số phiếu', 'STT', 'Dãy - Ô - Tầng', 'Mã chốt', 'Tên hàng hóa', 'ĐVT', 'SL chốt lần 1', ...(showBook ? ['Tồn sổ (mã)', 'Chênh (mã)'] : []), 'SL đếm lại', 'Ghi chú'];
      const hr = ws.getRow(6); hr.values = head; hdrRow(hr, T, 30);
      for (const r of L) {
        const c = byMa.get(r.ma) || {};
        const row = ws.addRow([r.phieu, r.stt, [r.day, r.o, r.tang].filter(Boolean).join('-'), r.ma, r.ten || c.ten || '', r.dvt || c.dvt || '', r.c1 != null ? r.c1 : (r.mismatch ? null : null), ...(showBook ? [c.book, c.diff] : []), null, r.mismatch ? 'N1 ' + r.n1 + ' / N2 ' + r.n2 : (r.note || '')]);
        row.height = 24; row.eachCell({ includeEmpty: true }, (cell, n) => { cell.border = box; cell.font = F({ size: 10.5, bold: n === 4 }); cell.alignment = { vertical: 'middle', wrapText: n === 5, horizontal: n === 5 || n === 4 || n === 3 ? 'left' : 'center' }; });
        row.getCell(2).numFmt = '0'; row.getCell(7).numFmt = NUM; if (showBook) { row.getCell(8).numFmt = NUM; row.getCell(9).numFmt = NUM; }
      }
      const lr = ws.rowCount + 2;
      put(ws, 'A' + lr + ':' + last + lr, 'Ghi SL đếm lại theo ĐVT. Người nhập liệu điền vào cột "SL chốt lần 2" đúng Số phiếu + STT trong file nhập liệu chung.', { font: { italic: true, size: 9 }, alignment: { wrapText: true } });
      signRows(ws, lr + 2, ['Người đếm', 'Thủ kho', 'Giám sát', 'Kế toán'], [[['A-C', 0], ['D-E', 1], ['F-G', 2], [showBook ? 'H-K' : 'H-I', 3]]]);
    }
    if (!wb.worksheets.length) wb.addWorksheet('Trống');
    return wb.xlsx.writeBuffer();
  };

  /* ---------- 13. Bảng tổng hợp / báo cáo (xlsx, số cố định, có nhóm cột) ---------- */
  const sheet = (wb, T, name, cols, rows, numCols = [], title, cfg, groupCols = [], noFreeze) => {
    const ws = wb.addWorksheet(name, { views: noFreeze ? [] : [{ state: 'frozen', xSplit: title ? 2 : 0, ySplit: title ? 5 : 1 }], properties: { outlineLevelCol: groupCols.length ? 1 : 0 }, pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: title ? '5:5' : '1:1' } });
    let start = 1;
    cols.forEach((c, i) => { ws.getColumn(i + 1).width = c[1]; });
    groupCols.forEach(i => ws.getColumn(i).outlineLevel = 1);
    if (title) { const end = colL(Math.max(4, title[2] || cols.length)); banner(ws, 'A1:' + end + '1', title[0], T, 15); ws.getRow(1).height = 34; put(ws, 'A2:' + end + '2', (cfg.company ? cfg.company + ' · ' : '') + title[1], { font: { italic: true, size: 10 }, alignment: { horizontal: 'center' } }); start = 5; }
    const hr = ws.getRow(start); hr.values = cols.map(c => c[0]); hdrRow(hr, T, 34);
    numCols.forEach(i => { ws.getColumn(i).numFmt = INT; });
    rows.forEach(r => { const row = ws.addRow(r); row.font = F({ size: 10.5 }); numCols.forEach(i => { const v = r[i - 1]; if (typeof v === 'number' && fmtFor(v) === DEC) row.getCell(i).numFmt = DEC; }); });
    ws.autoFilter = { from: { row: start, column: 1 }, to: { row: start, column: cols.length } };
    return ws;
  };
  K.reportWorkbook = async (R, cfg, final) => {
    const wb = new (EJ().Workbook)(); const T = theme(cfg); const sub = 'Kỳ: ' + (cfg.ky || '') + ' · Ngày: ' + (cfg.ngay || '') + ' · Phạm vi: ' + K.scopeLabel(cfg) + ' · Kho sổ sách: ' + ((R.khos || []).join(', ') || 'tất cả');
    const kh = R.khos || [], kv = R.kvs || [];
    const cols = [['Mã chốt', 16], ['Tên hàng hóa', 40], ['Thương hiệu', 11], ['ĐVT', 7], ['Quy cách', 9], ...kh.map(k => [k, 12]), ['Tổng SL sổ sách', 14], ['Số kiện chẵn', 10], ['SL lẻ', 10], ['SL kiểm kê', 13], ...kv.map(k => [k, 11]), ['Chênh lệch', 13], ['Đơn giá BQ', 13], ['Giá trị chênh', 17], ['Dãy', 26], ['Trạng thái', 14], ['Vị trí (Dãy-Ô-Tầng: SL)', 46]];
    const cK0 = 6, cTot = cK0 + kh.length, cKK = cTot + 3, cKV0 = cKK + 1, cDiff = cKV0 + kv.length;
    const daysOf = c => [...new Set(c.lines.map(l => l.day).filter(Boolean))].join(', ');
    const rows = R.list.map(c => { const kc = c.qc > 0 ? Math.floor(c.book / c.qc) : null; return [c.ma, c.ten, c.th, c.dvt, c.qc != null ? Number(c.qc) : null, ...kh.map(k => Number(c.per[k] || 0)), Number(c.book), kc, kc != null ? c.book - kc * c.qc : Number(c.book), Number(c.cnt), ...kv.map(k => Number(c.byKv[k] || 0)), Number(c.diff), Math.round(c.price), Math.round(c.diffGt), daysOf(c), c.st, c.lines.map(l => ([l.day, l.o, l.tang].filter(Boolean).join('-') || l.phieu) + ': ' + (l.fin == null ? '?' : l.fin)).join('; ').slice(0, 1500)]; });
    const num = []; for (let i = 5; i <= cDiff + 2; i++) num.push(i);
    const grp = [3, 4, 5]; for (let i = cK0; i < cTot; i++) grp.push(i); grp.push(cTot + 1, cTot + 2); for (let i = cKV0; i < cDiff; i++) grp.push(i); grp.push(cDiff + 1, cols.length);
    const ws = sheet(wb, T, 'TH_KK', cols, rows, num, [(final ? 'BÁO CÁO KIỂM KÊ HÀNG TỒN KHO' : 'TỔNG HỢP KIỂM KÊ KHO') + ' — ' + (cfg.ky || ''), sub, cDiff - 1], cfg, grp, true);
    const n0 = 6, n1 = 5 + rows.length;
    const tr = ws.getRow(4); tr.getCell(1).value = 'TỔNG CỘNG'; tr.getCell(1).font = F({ bold: true });
    for (const c of [...kh.map((_, i) => cK0 + i), cTot, cKK, ...kv.map((_, i) => cKV0 + i), cDiff, cDiff + 2]) { const cell = tr.getCell(c); cell.value = { formula: `SUBTOTAL(9,${colL(c)}${n0}:${colL(c)}${Math.max(n0, n1)})` }; cell.font = F({ bold: true }); cell.numFmt = INT; }
    ws.addConditionalFormatting({ ref: `${colL(cDiff)}${n0}:${colL(cDiff)}${Math.max(n0, n1)}`, rules: [{ type: 'cellIs', operator: 'notEqual', priority: 1, formulae: ['0'], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFF6D5D1' } } } }] });
    if (final) {
      const titles = cfg.sign && cfg.sign.length ? cfg.sign : K.DEFAULT_SIGN; const r0 = ws.rowCount + 3; const n = cols.length;
      const span = (a, b) => colL(a) + '-' + colL(b); const q = Math.floor(n / 4), t3 = Math.floor(n / 3);
      signRows(ws, r0, titles, [[[span(1, q), 0], [span(q + 1, 2 * q), 1], [span(2 * q + 1, 3 * q), 2], [span(3 * q + 1, n), 3]], [[span(1, t3), 4], [span(t3 + 1, 2 * t3), 5], [span(2 * t3 + 1, n), 6]]]);
    }
    const G = K.groupSum(R, 'th'), G2 = K.groupSum(R, 'nc');
    sheet(wb, T, 'THEO_NHOM', [['Thương hiệu / Nhóm chính', 36], ['Số mã', 9], ['Mã chênh lệch', 11], ['Giá trị sổ sách', 18], ['Giá trị thực tế', 18], ['Giá trị thừa', 16], ['Giá trị thiếu', 16], ['Chênh lệch thuần', 18]],
      [...G.map(g => ['Thương hiệu: ' + g.k, g.n, g.nVar, g.bookGt, g.cntGt, g.plus, g.minus, g.plus + g.minus]), [], ...G2.map(g => ['Nhóm: ' + g.k, g.n, g.nVar, g.bookGt, g.cntGt, g.plus, g.minus, g.plus + g.minus])], [2, 3, 4, 5, 6, 7, 8], ['CHÊNH LỆCH THEO NHÓM', sub], cfg);
    sheet(wb, T, 'THEO_KHU_VUC', [['Khu vực', 12], ['Dòng có mã', 12], ['Đã nhập', 10], ['Tỉ lệ', 8], ['Hai nhóm lệch chưa chốt', 14], ['SL kiểm kê', 14], ['Số mã có chênh lệch', 14]], R.kvSum.map(k => [k.kv, k.plan, k.done, k.plan ? k.done / k.plan : null, k.mism, k.qty, k.nVar]), [2, 3, 5, 6, 7]).getColumn(4).numFmt = '0%';
    const vc = new Set(R.list.filter(c => c.st !== 'Khớp').map(c => c.ma)), byMa = new Map(R.list.map(c => [c.ma, c]));
    sheet(wb, T, 'KIEM_LAI', [['Số phiếu', 9], ['STT', 5], ['Khu vực', 8], ['Dãy', 8], ['Ô', 5], ['Tầng', 6], ['Mã chốt', 16], ['Tên hàng hóa', 40], ['SL nhóm 1', 10], ['SL nhóm 2', 10], ['SL chốt lần 1', 11], ['SL chốt lần 2', 11], ['Chênh lệch mã', 12], ['Trạng thái mã', 13]],
      K.recountLines(R, [...vc]).out.map(r => { const c = byMa.get(r.ma); return [r.phieu, r.stt, r.kv, r.day, r.o, r.tang, r.ma, r.ten || c.ten, r.n1, r.n2, r.c1, r.c2, c.diff, c.st]; }), [2, 9, 10, 11, 12, 13]);
    const W = [...R.warn.map(w => [w.k, w.r.key, w.r.ma, w.r.file, w.r.xl]), ...R.pending.map(r => ['Dòng có mã nhưng chưa nhập số lượng', r.key, r.ma, r.file, r.xl])];
    sheet(wb, T, 'CANH_BAO', [['Cảnh báo', 60], ['Mã dòng', 13], ['Mã', 16], ['File', 26], ['Dòng Excel', 10]], W, [5]);
    return wb.xlsx.writeBuffer();
  };

  /* ---------- 13b. Tổng hợp nhập liệu (nối mọi sheet khu vực) và mã lệch từng lần nạp ---------- */
  K.stackWorkbook = async (R, cfg) => {
    const wb = new (EJ().Workbook)(); const T = theme(cfg);
    const rows = [...R.rows].sort((a, b) => K.kvSort(a.kv, b.kv) || String(a.phieu).localeCompare(String(b.phieu)) || (a.stt || 1e9) - (b.stt || 1e9) || a.xl - b.xl);
    const cols = [['Khu vực', 9], ['Số phiếu', 10], ['STT', 6], ['Mã dòng', 14], ['Kho', 7], ['D-Ô-T', 15], ['Mã hàng', 16], ['Mã đánh lại', 16], ['Mã chốt', 16], ['Tên hàng hóa', 40], ['ĐVT', 7], ['Quy cách', 9], ['SL nhóm 1', 11], ['SL nhóm 2', 11], ['So sánh 1', 10], ['SL chốt lần 1', 11], ['SL chốt lần 2', 11], ['SL chốt', 11], ['Ghi chú', 18], ['Sheet', 9], ['Dòng Excel', 8]];
    sheet(wb, T, 'TONG_HOP_NHAP_LIEU', cols, rows.map(r => [r.kv, r.phieu, r.stt, r.key.startsWith('THEM-') ? '' : r.key, r.kho, r.dot || [r.day, r.o, r.tang].filter(Boolean).join('-'), r.maIn, r.maRe, r.ma, r.ten, r.dvt, r.qc, r.n1, r.n2, r.groups === 2 && r.n1 != null && r.n2 != null ? r.n1 - r.n2 : null, r.c1, r.c2, r.fin, r.note, r.sheet, r.xl]), [3, 12, 13, 14, 15, 16, 17, 18, 21], ['TỔNG HỢP NHẬP LIỆU — ' + (cfg.ky || ''), 'Nối từ các sheet khu vực của file nhập liệu · ' + rows.length + ' dòng có dữ liệu'], cfg, [], true);
    return wb.xlsx.writeBuffer();
  };
  K.varWorkbook = async (R, cfg, label, prev) => {
    const wb = new (EJ().Workbook)(); const T = theme(cfg); const P = new Map((prev || []).map(v => [v.ma, v]));
    const V = R.list.filter(c => c.st !== 'Khớp'); const days = c => [...new Set(c.lines.map(l => l.day).filter(Boolean))].join(', ');
    const cols = [['Mã chốt', 16], ['Tên hàng hóa', 40], ['ĐVT', 7], ['Tồn sổ sách', 13], ['SL kiểm kê', 13], ['Chênh lệch', 12], ['Giá trị chênh', 16], ['Trạng thái', 14], ['So với lần trước', 16], ['Dãy', 22], ['Vị trí (Dãy-Ô-Tầng: SL)', 46]];
    sheet(wb, T, 'MA_LECH', cols, V.map(c => [c.ma, c.ten, c.dvt, c.book, c.cnt, c.diff, Math.round(c.diffGt), c.st, !prev ? '' : P.has(c.ma) ? (P.get(c.ma).diff === c.diff ? 'Vẫn lệch, không đổi' : 'Vẫn lệch, số đã đổi') : 'Mới lệch', days(c), c.lines.map(l => ([l.day, l.o, l.tang].filter(Boolean).join('-') || l.phieu) + ': ' + (l.fin == null ? '?' : l.fin)).join('; ').slice(0, 1500)]), [4, 5, 6, 7], ['MÃ LỆCH — ' + label, 'Kỳ ' + (cfg.ky || '') + ' · ' + V.length + ' mã lệch'], cfg, [], true);
    if (prev) { const now = new Set(V.map(c => c.ma)); const fixed = prev.filter(v => !now.has(v.ma)); sheet(wb, T, 'DA_HET_LECH', [['Mã chốt', 16], ['Tên hàng hóa', 40], ['Chênh lệch lần trước', 16]], fixed.map(v => [v.ma, v.ten, v.diff]), [3], ['MÃ ĐÃ HẾT LỆCH SO VỚI LẦN TRƯỚC', fixed.length + ' mã'], cfg, [], true); }
    return wb.xlsx.writeBuffer();
  };

  K.varList = R => R.list.filter(c => c.st !== 'Khớp').map(c => ({ ma: c.ma, ten: c.ten, dvt: c.dvt, book: c.book, cnt: c.cnt, diff: c.diff, diffGt: Math.round(c.diffGt), st: c.st, days: [...new Set(c.lines.map(l => l.day).filter(Boolean))].join(', '), pos: c.lines.map(l => ([l.day, l.o, l.tang].filter(Boolean).join('-') || l.phieu) + ': ' + (l.fin == null ? '?' : l.fin)).join('; ').slice(0, 1500) }));
  K.varListWorkbook = async (V, prev, cfg, label) => {
    const wb = new (EJ().Workbook)(); const T = theme(cfg); const P = new Map((prev || []).map(v => [v.ma, v]));
    const cols = [['Mã chốt', 16], ['Tên hàng hóa', 40], ['ĐVT', 7], ['Tồn sổ sách', 13], ['SL kiểm kê', 13], ['Chênh lệch', 12], ['Giá trị chênh', 16], ['Trạng thái', 14], ['So với lần trước', 18], ['Dãy', 22], ['Vị trí (Dãy-Ô-Tầng: SL)', 46]];
    sheet(wb, T, 'MA_LECH', cols, V.map(c => [c.ma, c.ten, c.dvt, c.book, c.cnt, c.diff, c.diffGt, c.st, !prev ? '' : P.has(c.ma) ? (P.get(c.ma).diff === c.diff ? 'Vẫn lệch, không đổi' : 'Vẫn lệch, số đã đổi') : 'Mới lệch', c.days, c.pos]), [4, 5, 6, 7], ['MÃ LỆCH — ' + label, 'Kỳ ' + (cfg.ky || '') + ' · ' + V.length + ' mã lệch'], cfg, [], true);
    if (prev) { const now = new Set(V.map(c => c.ma)); const fixed = prev.filter(v => !now.has(v.ma)); sheet(wb, T, 'DA_HET_LECH', [['Mã chốt', 16], ['Tên hàng hóa', 40], ['Chênh lệch lần trước', 16]], fixed.map(v => [v.ma, v.ten, v.diff]), [3], ['MÃ ĐÃ HẾT LỆCH SO VỚI LẦN TRƯỚC', fixed.length + ' mã'], cfg, [], true); }
    return wb.xlsx.writeBuffer();
  };
  /* ---------- 14. Danh sách vị trí cập nhật cho kỳ sau ---------- */
  K.updatedLocations = async (R, locs, cfg) => {
    const T = theme(cfg); const bySrc = new Map(); for (const r of R.rows) if (r.src) bySrc.set(r.src, r);
    const res = new Map(locs.khos.map(k => [k.kc, []])); const ins = new Map(), other = []; const stat = { kept: 0, emptied: 0, recoded: 0, added: 0 };
    const khoOf = (t, day) => { const n = K.norm(t); if (n.includes('chan')) return 'C'; if (/\ble\b/.test(n)) return 'L'; const k = locs.khos.find(k => K.norm(k.kho) === n || K.norm(k.sheet) === n); if (k) return k.kc; const l = locs.rows.find(l => l.day === day); return l ? l.kc : null; };
    for (const r of R.rows) if (r.kind === 'free' && r.ma && r.fin > 0) { const kc = khoOf(r.kho, r.day); if (!kc || !res.has(kc) || !r.day) { other.push(r); continue; } const pk = [kc, r.day, r.o, r.tang].join('|'); if (!ins.has(pk)) ins.set(pk, []); ins.get(pk).push(r); }
    const posKey = l => [l.kc, l.day, l.o, l.tang].join('|'), used = new Set();
    locs.rows.forEach((l, i) => {
      const r = bySrc.get(l.src); let ma = l.ma, gc = '';
      if (r && r.fin === 0 && (r.ma || l.ma)) { ma = ''; gc = 'Kiểm kê: không còn hàng'; stat.emptied++; }
      else if (r && r.ma && r.ma !== l.ma) { ma = r.ma; gc = l.ma ? 'Kiểm kê: đánh lại ' + l.ma + ' → ' + r.ma : 'Kiểm kê: điền mã ' + r.ma; stat.recoded++; }
      else stat.kept++;
      const pk = posKey(l); res.get(l.kc).push([l.day, l.o, l.tang, l.note, ma, gc, pk]);
      const nx = locs.rows[i + 1];
      if (ins.has(pk) && !used.has(pk) && (!nx || posKey(nx) !== pk)) { for (const a of ins.get(pk)) { res.get(l.kc).push([l.day, l.o, l.tang, '', a.ma, 'Kiểm kê: phát hiện thêm (' + a.key + ')', pk]); stat.added++; } used.add(pk); }
    });
    for (const [pk, arr] of ins) if (!used.has(pk)) { const [kc, day, o, t] = pk.split('|'); for (const a of arr) { res.get(kc).push([day, o, t, '', a.ma, 'Kiểm kê: vị trí mới (' + a.key + ')', pk]); stat.added++; } }
    for (const [kc, arr] of res) { const has = new Set(arr.filter(x => x[4]).map(x => x[6])), one = new Set(); res.set(kc, arr.filter(x => { if (x[4]) return true; if (has.has(x[6]) || one.has(x[6])) return false; one.add(x[6]); return true; })); }
    const wb = new (EJ().Workbook)();
    for (const k of locs.khos) {
      const ws = wb.addWorksheet(k.sheet.slice(0, 31)); ws.columns = [['STT', 6], ['DÃY', 10], ['Ô', 6], ['TẦNG', 8], ['D-Ô-T', 16], ['MÃ SAP', 18], ['GHI CHÚ', 44]].map(c => ({ header: c[0], width: c[1] })); hdrRow(ws.getRow(1), T);
      res.get(k.kc).forEach((x, i) => { const row = ws.addRow([i + 1, x[0], x[1], x[2], x[1] ? [x[0], x[1], x[2]].filter(Boolean).join('-') : x[3], x[4], x[5]]); row.font = F({ size: 10.5 }); if (x[5]) row.getCell(7).font = F({ size: 10.5, color: { argb: 'FFB45309' } }); });
      ws.views = [{ state: 'frozen', ySplit: 1 }]; ws.autoFilter = 'A1:G1';
    }
    if (other.length) { const ws = wb.addWorksheet('CHUA_XAC_DINH_KHO'); ws.addRow(['Mã dòng', 'Kho ghi', 'Dãy', 'Ô', 'Tầng', 'Mã', 'SL']); other.forEach(r => ws.addRow([r.key, r.kho, r.day, r.o, r.tang, r.ma, r.fin])); }
    return { buf: await wb.xlsx.writeBuffer(), stat, other: other.length };
  };

  if (typeof module !== 'undefined' && module.exports) module.exports = K; else root.KK = K;
})(this);
