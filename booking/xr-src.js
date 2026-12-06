/* XR V1.4 — อ่านไฟล์ .xlsx ในเบราว์เซอร์โดยไม่ใช้ไลบรารีภายนอก (unzip ด้วย DecompressionStream)
   และแปลงไฟล์ Raw_data_update_Quota เป็นชุดข้อมูล AVG / STK / BAL / Target สำหรับฟอร์ม Allocation Quota */
var XR = (function () {
  'use strict';
  function u16(b, o) { return b[o] | (b[o + 1] << 8); }
  function u32(b, o) { return (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0; }
  function err(msg) { var e = new Error(msg); e.code = 'XLSX'; return e; }
  function unzip(buf) {
    var b = new Uint8Array(buf), i, eo = -1;
    for (i = b.length - 22; i >= 0 && i >= b.length - 70000; i--) if (u32(b, i) === 0x06054b50) { eo = i; break; }
    if (eo < 0) throw err('ไฟล์นี้ไม่ใช่ไฟล์ .xlsx');
    var n = u16(b, eo + 10), p = u32(b, eo + 16), files = {}, dec = new TextDecoder('utf-8');
    for (i = 0; i < n; i++) {
      if (u32(b, p) !== 0x02014b50) throw err('โครงสร้างไฟล์ .xlsx เสียหาย');
      var method = u16(b, p + 10), csize = u32(b, p + 20), nl = u16(b, p + 28), xl = u16(b, p + 30), cl = u16(b, p + 32), lo = u32(b, p + 42);
      var name = dec.decode(b.subarray(p + 46, p + 46 + nl));
      files[name] = { method: method, csize: csize, lo: lo };
      p += 46 + nl + xl + cl;
    }
    function read(name) {
      var f = files[name]; if (!f) return Promise.resolve(null);
      var st = f.lo + 30 + u16(b, f.lo + 26) + u16(b, f.lo + 28), data = b.subarray(st, st + f.csize);
      if (f.method === 0) return Promise.resolve(dec.decode(data));
      if (f.method !== 8) return Promise.reject(err('ไฟล์ .xlsx ใช้การบีบอัดที่ไม่รองรับ'));
      if (typeof DecompressionStream === 'undefined') return Promise.reject(err('เบราว์เซอร์นี้เก่าเกินไป อ่านไฟล์ .xlsx ไม่ได้ — กรุณาใช้ Chrome หรือ Edge รุ่นใหม่'));
      return new Response(new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).text();
    }
    return { names: Object.keys(files), read: read };
  }
  var ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
  function xml(s) {
    return s.indexOf('&') < 0 ? s : s.replace(/&(#x[0-9a-fA-F]+|#\d+|\w+);/g, function (m, e) {
      if (e[0] === '#') return String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
      return ENT[e] === undefined ? m : ENT[e];
    });
  }
  function texts(s) { var o = '', re = /<t\b[^>]*>([\s\S]*?)<\/t>/g, m; while ((m = re.exec(s))) o += xml(m[1]); return o; }
  function colIx(ref) { var c = 0, i, ch; for (i = 0; i < ref.length; i++) { ch = ref.charCodeAt(i); if (ch < 65 || ch > 90) break; c = c * 26 + ch - 64; } return c - 1; }
  function sheetRows(x, sst) {
    var rows = [], re = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, m;
    while ((m = re.exec(x))) {
      if (m[2] == null) continue;
      var a = m[1], r = /\br="([A-Z]+)(\d+)"/.exec(a); if (!r) continue;
      var t = (/\bt="(\w+)"/.exec(a) || [])[1] || 'n', vm = /<v>([\s\S]*?)<\/v>/.exec(m[2]), v;
      if (t === 'inlineStr') v = texts(m[2]);
      else if (!vm) continue;
      else if (t === 's') v = sst[+vm[1]];
      else if (t === 'str' || t === 'e') v = xml(vm[1]);
      else if (t === 'b') v = vm[1] === '1';
      else { v = Number(vm[1]); if (isNaN(v)) v = xml(vm[1]); }
      var ri = +r[2] - 1; (rows[ri] || (rows[ri] = []))[colIx(r[1])] = v;
    }
    return rows;
  }
  // อ่านเฉพาะชีตที่ต้องการ (ชื่อชีตเทียบแบบไม่สนตัวพิมพ์/ช่องว่างหัวท้าย) -> {ชื่อชีต: rows[r][c]}
  // V1.4: แยกขั้น "เลือกชีต" ออกมา ใช้ได้ทั้งเบราว์เซอร์ (อ่านแบบ async) และ Backend (Utilities.unzip อ่านแบบ sync)
  function sheetPlan(wbXml, relXml, want, extra) {
    if (!wbXml || !relXml) throw err('ไฟล์นี้ไม่ใช่ไฟล์ Excel (.xlsx)');
    var rel = {}, re = /<Relationship\b[^>]*>/g, m, jobs = [], found = [], wl = want.map(function (w) { return w.toLowerCase(); });
    while ((m = re.exec(relXml))) { var id = /\bId="([^"]+)"/.exec(m[0]), tg = /\bTarget="([^"]+)"/.exec(m[0]); if (id && tg) rel[id[1]] = tg[1].replace(/^\/?(xl\/)?/, 'xl/'); }
    var sh = /<sheet\b[^>]*>/g;
    while ((m = sh.exec(wbXml))) {
      var tag = m[0], nm = /\bname="([^"]*)"/.exec(tag), rid = /\br:id="([^"]+)"/.exec(tag); if (!nm || !rid) continue;
      var name = xml(nm[1]).trim(), k = wl.indexOf(name.toLowerCase()); found.push(name);
      if ((k < 0 && !(extra && extra.test(name))) || !rel[rid[1]]) continue;
      jobs.push({ key: k < 0 ? name : want[k], path: rel[rid[1]] });
    }
    return { jobs: jobs, found: found };
  }
  function sstOf(x) { var sst = [], si = /<si\b[^>]*>([\s\S]*?)<\/si>/g, m; if (x) while ((m = si.exec(x))) sst.push(texts(m[1].replace(/<rPh\b[\s\S]*?<\/rPh>/g, ''))); return sst; }
  function readSheets(buf, want, extra) {   // extra: RegExp ของชื่อชีตเสริม (เก็บภายใต้ชื่อชีตจริง)
    var z = unzip(buf), out = {}, pl, sst;
    return Promise.all([z.read('xl/workbook.xml'), z.read('xl/_rels/workbook.xml.rels'), z.read('xl/sharedStrings.xml')]).then(function (r) {
      pl = sheetPlan(r[0], r[1], want, extra); sst = sstOf(r[2]);
      return Promise.all(pl.jobs.map(function (j) { return z.read(j.path).then(function (x) { if (x) out[j.key] = sheetRows(x, sst); }); }));
    }).then(function () { return { sheets: out, names: pl.found }; });
  }
  function readSheetsSync(get, want, extra) {   // get(path) -> ข้อความ XML หรือ null
    var pl = sheetPlan(get('xl/workbook.xml'), get('xl/_rels/workbook.xml.rels'), want, extra), sst = sstOf(get('xl/sharedStrings.xml')), out = {};
    pl.jobs.forEach(function (j) { var x = get(j.path); if (x) out[j.key] = sheetRows(x, sst); });
    return { sheets: out, names: pl.found };
  }

  /* ---------- Raw_data_update_Quota -> ชุดข้อมูล ---------- */
  var PIVOTS = ['DLS', 'DLS AVG', 'THS', 'BAL', 'STK'], WANT = ['DLR TG'].concat(PIVOTS);
  var SUM = '#SUM';   // ยอดรวมระดับ TR / Block / ทั้งประเทศ: ['TR:19' | 'BLK:04' | 'ALL', '#SUM', ปี, 'THS' | 'BAL' | 'THSY', ค่า, ...] และเป้ารวมใช้ '#TARGET' กับรหัสเดียวกัน
  var THSY = '#THS', EXTRA = /^THS\s+\d{4}$/i;   // แถวยอด THS ทั้งปี (ชีต "THS <ปี>"): [dealer, '#THS', ปี, 'DEALER' | 'TR' | 'BLK', ค่า, 0, 0, 0, 0]
  var TARGET = '#TARGET';   // แถวเป้าร้าน: [dealer, '#TARGET', ปี, 'YEAR' | 'M01'..'M12', ค่า, 0, 0, 0, 0]
  function S(v) { return v == null ? '' : String(v).trim(); }
  function code(v) { var s = S(v).replace(/\.0+$/, ''); return /^\d{1,4}$/.test(s) && typeof v === 'number' ? ('00000' + s).slice(-5) : s; }
  function lvl(v) { return S(v).replace(/\.0+$/, ''); }
  function N(v) { return typeof v === 'number' && isFinite(v) ? v : (v == null || v === '' || isNaN(Number(v)) ? 0 : Number(v)); }
  function pivot(rows) {
    var h = -1, i, j;
    for (i = 0; i < Math.min(rows.length, 40); i++) { var r = rows[i] || []; for (j = 0; j < 8; j++) if (/^DEALER\s*CODE$/i.test(S(r[j]))) { h = i; break; } if (h >= 0) break; }
    if (h < 2) return null;
    var cc = j, mc = rows[h - 2] || [], mt = rows[h - 1] || [], co = rows[h] || [], cols = [], gt = -1, f = {};
    for (j = cc + 1; j < mc.length; j++) { if (mc[j] == null) continue; if (/^grand\s*total$/i.test(S(mc[j]))) { gt = j; break; } cols.push([j, S(mc[j]), S(mt[j]), S(co[j])]); }
    for (i = 0; i < h; i++) { var a = rows[i] || []; for (j = 0; j < a.length - 1; j++) if (typeof a[j] === 'string' && /^(MONTH|YEAR NUMBER|DAY NUMBER|PERIOD|MARKET TYPE)$/i.test(a[j].trim())) f[a[j].trim().toUpperCase()] = S(a[j + 1]); }
    var data = [], lb = '', lt = '';
    for (i = h + 1; i < rows.length; i++) {
      var d = rows[i]; if (!d) continue;
      var b0 = S(d[cc - 2]), t0 = S(d[cc - 1]);
      if (/total$/i.test(b0) || /total$/i.test(t0)) continue;
      if (b0) lb = lvl(d[cc - 2]); if (t0) lt = lvl(d[cc - 1]);
      var c = code(d[cc]); if (!c) continue;
      var tot = 0; if (gt >= 0) tot = N(d[gt]); else cols.forEach(function (q) { tot += N(d[q[0]]); });
      data.push({ code: c, blk: lb, tr: lt, row: d, total: tot });
    }
    return { cols: cols, data: data, filters: f };
  }
  // sheets: ผลจาก readSheets, dealerCodes: รหัสร้านในระบบ (เก็บรายละเอียดรายรุ่น/สีเฉพาะร้านเหล่านี้)
  function parseRaw(sheets, dealerCodes) {
    var warn = [], pv = {}, keep = {}, cells = {}, order = [], targets = [], dl = {}, mem = {}, allT = { THS: 0, BAL: 0 }, lvT = {}, allTot = {}, lvY = null, trT = {}, blkT = {}, meta = { year: '', month: '', stkDay: '' };
    dealerCodes.forEach(function (c) { keep[S(c)] = 1; });
    var F = { 'DLS': 4, 'DLS AVG': 5, 'THS': 6, 'BAL': 7, 'STK': 8 }, DF = { 'DLS': 'DLS', 'DLS AVG': 'DLS_AVG', 'THS': 'THS', 'BAL': 'BAL', 'STK': 'STK' };
    PIVOTS.forEach(function (name) {
      if (!sheets[name]) { warn.push('ไม่พบชีต ' + name); return; }
      var p = pivot(sheets[name]); if (!p) { warn.push('ชีต ' + name + ' ไม่พบหัวตาราง DEALER CODE'); return; }
      pv[name] = p;
      p.data.forEach(function (d) {
        if (!mem[d.code]) mem[d.code] = { tr: d.tr, blk: d.blk };
        if (name === 'THS' || name === 'BAL') {
          allT[name] += d.total;
          (trT[d.tr] || (trT[d.tr] = { THS: 0, BAL: 0 }))[name] += d.total; (blkT[d.blk] || (blkT[d.blk] = { THS: 0, BAL: 0 }))[name] += d.total;
        }
        if (!keep[d.code]) return;
        var x = dl[d.code] || (dl[d.code] = { code: d.code, blk: d.blk, tr: d.tr, TG_Year: null, TG_Month: null, DLS: 0, DLS_AVG: 0, THS: 0, BAL: 0, STK: 0 });
        if (!x.blk) x.blk = d.blk; if (!x.tr) x.tr = d.tr;
        x[DF[name]] = d.total;
        p.cols.forEach(function (q) {
          var v = N(d.row[q[0]]); if (!v) return;
          var k = [d.code, q[1], q[2], q[3]].join('\u0001'), c = cells[k];
          if (!c) { c = cells[k] = [d.code, q[1], q[2], q[3], 0, 0, 0, 0, 0]; order.push(k); }
          c[F[name]] = v;
        });
      });
    });
    var ref = pv['DLS'] || pv['THS'] || pv['BAL'] || pv['STK'];
    if (ref) { meta.year = ref.filters['YEAR NUMBER'] || ''; meta.month = ref.filters['MONTH'] || ''; }
    if (pv['STK']) { meta.stkDay = pv['STK'].filters['DAY NUMBER'] || ''; if (!meta.year) meta.year = pv['STK'].filters['YEAR NUMBER'] || ''; if (!/^M\d\d$/.test(meta.month)) meta.month = pv['STK'].filters['MONTH'] || meta.month; }
    var now = new Date();
    if (!/^\d{4}$/.test(meta.year)) meta.year = String(now.getFullYear());
    if (!/^M\d\d$/.test(meta.month)) meta.month = 'M' + ('0' + (now.getMonth() + 1)).slice(-2);
    // เป้าร้าน (DLR TG): คอลัมน์ "TG <ปี>" และ "<ปี>-M<เดือน>" ตัวแรกที่เจอ
    var tg = sheets['DLR TG'];
    if (!tg) warn.push('ไม่พบชีต DLR TG');
    else {
      var h = -1, i, j, cc = -1, cy = -1, cm = -1;
      for (i = 0; i < Math.min(tg.length, 20) && h < 0; i++) { var r = tg[i] || []; for (j = 0; j < 10; j++) if (/^DEALER\s*CODE$/i.test(S(r[j]))) { h = i; cc = j; break; } }
      if (h < 0) warn.push('ชีต DLR TG ไม่พบหัวตาราง DEALER CODE');
      else {
        var hr = tg[h], tcols = [], seen = {};
        for (j = 0; j < hr.length; j++) { var t = S(hr[j]).toUpperCase().replace(/\s+/g, ' '); if (cy < 0 && (t === 'TG ' + meta.year || t === 'NEW TG ' + meta.year)) cy = j; if (cm < 0 && t === meta.year + '-' + meta.month) cm = j;
          // V1.1: เก็บเป้าทั้งปีและรายเดือนทุกเดือน (ปีของไฟล์ขึ้นไป) เพื่อให้ฟอร์มเลือกเดือนตามวันปัจจุบันได้
          var my = /^(?:NEW )?TG (\d{4})$/.exec(t), mm = /^(\d{4})-(M\d{2})$/.exec(t), tk = my ? my[1] + '|YEAR' : (mm ? mm[1] + '|' + mm[2] : '');
          if (tk && !seen[tk] && +tk.slice(0, 4) >= +meta.year) { seen[tk] = 1; tcols.push([j, tk.slice(0, 4), tk.slice(5)]); } }
        if (cy < 0) warn.push('ชีต DLR TG ไม่พบคอลัมน์ TG ' + meta.year); if (cm < 0) warn.push('ชีต DLR TG ไม่พบคอลัมน์ ' + meta.year + '-' + meta.month);
        for (i = h + 1; i < tg.length; i++) {
          var d = tg[i]; if (!d) continue; var c = code(d[cc]);
          // V1.3: เป้ารวมระดับ TR / Block (รวมจากร้านตามกลุ่มในชีตยอดขาย) และทั้งประเทศ (แถว Total ของชีต ถ้ามี)
          var isTot = /^(grand\s*)?total$/i.test(c), mb = mem[c];
          if (isTot || mb) tcols.forEach(function (q) {
            var v = d[q[0]]; if (typeof v !== 'number') return; var kk = q[1] + '|' + q[2];
            if (isTot) { allTot[kk] = v; return; }
            ['TR:' + mb.tr, 'BLK:' + mb.blk, 'ALL'].forEach(function (id) { var o = lvT[id] || (lvT[id] = {}); o[kk] = (o[kk] || 0) + v; });
          });
          if (!keep[c]) continue;
          var x = dl[c] || (dl[c] = { code: c, blk: lvl(d[cc - 2]), tr: lvl(d[cc - 1]), TG_Year: null, TG_Month: null, DLS: 0, DLS_AVG: 0, THS: 0, BAL: 0, STK: 0 });
          if (cy >= 0 && typeof d[cy] === 'number') x.TG_Year = d[cy]; if (cm >= 0 && typeof d[cm] === 'number') x.TG_Month = d[cm];
          tcols.forEach(function (q) { if (typeof d[q[0]] === 'number') targets.push([c, TARGET, q[1], q[2], d[q[0]], 0, 0, 0, 0]); });
        }
      }
    }
    // V1.2: ชีต "THS <ปี>" = ยอด THS ทั้งปี -> ช่องปีใต้ THAI HONDA SALE (ร้าน / TR / Block)
    var yn = null, yused = '';
    Object.keys(sheets).forEach(function (n) { var m = EXTRA.exec(n.trim()); if (m && (!yn || n.trim().slice(-4) === meta.year)) yn = n; });
    if (yn) {
      var py = pivot(sheets[yn]);
      if (!py) warn.push('ชีต ' + yn + ' ไม่พบหัวตาราง DEALER CODE');
      else {
        var yr = /^\d{4}$/.test(py.filters['YEAR NUMBER'] || '') ? py.filters['YEAR NUMBER'] : yn.trim().slice(-4), tY = {}, bY = {};
        py.data.forEach(function (d) { tY[d.tr] = (tY[d.tr] || 0) + d.total; bY[d.blk] = (bY[d.blk] || 0) + d.total; });
        var aY = 0; py.data.forEach(function (d) { aY += d.total; if (keep[d.code]) targets.push([d.code, THSY, yr, 'DEALER', d.total, 0, 0, 0, 0]); });
        lvY = { yr: yr, tr: tY, blk: bY, all: aY };
        yused = yn;
      }
    }
    // แถวระดับ TR / Block ของร้านในระบบ และ ALL (ทั้งประเทศ)
    var lv = { ALL: 1 }; Object.keys(dl).forEach(function (c) { if (dl[c].tr) lv['TR:' + dl[c].tr] = 1; if (dl[c].blk) lv['BLK:' + dl[c].blk] = 1; });
    Object.keys(lv).sort().forEach(function (id) {
      var tsum = lvT[id] || {}, keys = {}, k; for (k in tsum) keys[k] = 1; if (id === 'ALL') for (k in allTot) keys[k] = 1;
      Object.keys(keys).sort().forEach(function (kk) { var v = id === 'ALL' && allTot[kk] != null ? allTot[kk] : tsum[kk]; targets.push([id, TARGET, kk.slice(0, 4), kk.slice(5), v, 0, 0, 0, 0]); });
      var nm = id === 'ALL' ? '' : id.slice(id.indexOf(':') + 1), src = id === 'ALL' ? allT : (id.charAt(0) === 'T' ? trT[nm] : blkT[nm]) || {};
      if (pv['THS']) targets.push([id, SUM, meta.year, 'THS', src.THS || 0, 0, 0, 0, 0]);
      if (pv['BAL']) targets.push([id, SUM, meta.year, 'BAL', src.BAL || 0, 0, 0, 0, 0]);
      if (lvY) targets.push([id, SUM, lvY.yr, 'THSY', (id === 'ALL' ? lvY.all : (id.charAt(0) === 'T' ? lvY.tr[nm] : lvY.blk[nm])) || 0, 0, 0, 0, 0]);
    });
    var dealers = Object.keys(dl).sort().map(function (c) {
      var x = dl[c], t = trT[x.tr] || {}, b = blkT[x.blk] || {};
      x.TR_THS = pv['THS'] ? t.THS || 0 : null; x.TR_BAL = pv['BAL'] ? t.BAL || 0 : null; x.BLK_THS = pv['THS'] ? b.THS || 0 : null; x.BLK_BAL = pv['BAL'] ? b.BAL || 0 : null;
      ['DLS', 'DLS AVG', 'THS', 'BAL', 'STK'].forEach(function (n) { if (!pv[n]) x[DF[n]] = null; });
      return x;
    });
    var missing = dealerCodes.map(S).filter(function (c) { return !dl[c]; });
    return { meta: meta, dealers: dealers, cells: order.map(function (k) { return cells[k]; }).concat(targets), warnings: warn, missing: missing, sheetsFound: Object.keys(pv).concat(yused ? [yused] : []).concat(tg ? ['DLR TG'] : []) };
  }
  return { readSheets: readSheets, readSheetsSync: readSheetsSync, parseRaw: parseRaw, WANT: WANT, EXTRA: EXTRA, TARGET: TARGET, THSY: THSY, SUM: SUM };
})();
