// dtwmemory.js — แม่แบบ DTW ที่ฝังในเว็บ + ข้อมูลลูกค้าที่จำไว้ในเบราว์เซอร์ (localStorage)
//
// แม่แบบในเว็บ (dtw-template.xlsx) มีเฉพาะโครง Head/Line + ตาราง คู่มือ (Payment Group / Series /
// Vat Code / Cost→Income) — ไม่มีข้อมูลลูกค้า เพราะ repo เป็นสาธารณะ
// ข้อมูลลูกค้า (รายชื่อ OUTSOURCE + ใบล่าสุดของแต่ละ CardCode) จะจำจากไฟล์ DTW ที่ผู้ใช้อัปโหลด
// เก็บไว้ในเบราว์เซอร์ของผู้ใช้เท่านั้น อัปโหลดครั้งเดียวแล้วครั้งหน้าไม่ต้องอัปโหลดอีก

var DM_KEY = 'dtwCustomerMemory';
var DM_TEMPLATE_URL = 'dtw-template.xlsx?v=20261210c';

function dmLoad() {
  try { var m = JSON.parse(localStorage.getItem(DM_KEY)); if (m && m.cards) return m; } catch (e) {}
  return { outsource: null, cards: {}, updated: null };
}
function dmSave(m) {
  m.updated = new Date().toISOString();
  try { localStorage.setItem(DM_KEY, JSON.stringify(m)); return true; } catch (e) { return false; }
}
function dmClear() { try { localStorage.removeItem(DM_KEY); } catch (e) {} }
function dmStats(m) {
  m = m || dmLoad();
  return { outsource: m.outsource ? Math.max(0, m.outsource.length - 1) : 0, cards: Object.keys(m.cards).length, updated: m.updated };
}
function dmStatusText() {
  var s = dmStats();
  if (!s.outsource && !s.cards) return 'ยังไม่มีข้อมูลลูกค้าที่จำไว้ — อัปโหลดไฟล์ DTW ที่กรอกแล้วสักไฟล์ (ครั้งเดียว) เพื่อให้จำรายชื่อลูกค้า (OUTSOURCE) และข้อมูลใบล่าสุดของแต่ละลูกค้า';
  return 'ข้อมูลลูกค้าที่จำไว้ในเบราว์เซอร์นี้: รายชื่อ OUTSOURCE ' + s.outsource.toLocaleString() + ' ราย · ใบล่าสุดของลูกค้า ' + s.cards + ' ราย' +
    (s.updated ? ' (อัปเดต ' + s.updated.slice(0, 10) + ')' : '');
}

async function dmFetchTemplate() {
  var r = await fetch(DM_TEMPLATE_URL);
  if (!r.ok) throw new Error('โหลดแม่แบบในเว็บไม่ได้ (' + r.status + ')');
  return await r.arrayBuffer();
}

// จำข้อมูลจากไฟล์ DTW ที่ผู้ใช้อัปโหลด: รายชื่อ OUTSOURCE (ทั้งชีต) + ใบ Vat/Memo ล่าสุดของแต่ละ CardCode
// คืน { outsource: จำนวน, cards: จำนวนที่อัปเดต }
async function dmRememberFromWorkbook(wb, sst) {
  var m = dmLoad(), res = { outsource: 0, cards: 0 };
  try {
    if (wb.sheets['OUTSOURCE'] && typeof readSheetGrid === 'function') {
      var g = await readSheetGrid(wb, 'OUTSOURCE');
      var aoa = g.aoa || [], hdr = -1;
      for (var r = 0; r < Math.min(20, aoa.length); r++) {
        var row = (aoa[r] || []).map(function (x) { return String(x == null ? '' : x).trim(); });
        if (row.indexOf('BP Code') >= 0 && row.indexOf('BP Name') >= 0) { hdr = r; break; }
      }
      if (hdr >= 0) {
        var H = aoa[hdr].map(function (x) { return String(x == null ? '' : x).trim(); });
        var want = ['BP Code', 'BP Name', 'Tax ID', 'Address', 'GroupNum', 'Payment due'];
        var idx = want.map(function (w) { return H.indexOf(w); });
        var rows = [want];
        for (var i = hdr + 1; i < aoa.length; i++) {
          var a = aoa[i] || [];
          if (idx[1] < 0 || a[idx[1]] == null || String(a[idx[1]]).trim() === '') continue;
          rows.push(idx.map(function (j) { return j < 0 || a[j] == null ? '' : String(a[j]); }));
        }
        if (rows.length > 1) { m.outsource = rows; res.outsource = rows.length - 1; }
      }
    }
  } catch (e) { /* ไม่มีชีต OUTSOURCE ที่อ่านได้ -- ข้าม */ }
  try {
    if (wb.sheets['Head'] && wb.sheets['Line']) {
      var head = dbReadHL(await getSheetXml(wb, 'Head'), sst), line = dbReadHL(await getSheetXml(wb, 'Line'), sst);
      var linesBy = {};
      line.data.forEach(function (l) { (linesBy[String(l.vals.ParentKey)] = linesBy[String(l.vals.ParentKey)] || []).push(l.vals); });
      var seen = {};
      head.data.forEach(function (h) {
        var v = h.vals, code = String(v.CardCode || '').trim();
        if (!code) return;
        var ls = linesBy[String(v.DocNum)] || [];
        var isMemo = ls.length > 0 && ls.every(function (l) { return String(l.TaxType).trim().toUpperCase() === 'N' || /^0(\.0+)?$/.test(String(l.TaxPercentagePerRow).trim()); });
        var kind = isMemo ? 'memo' : 'vat';
        if (!seen[code]) { seen[code] = {}; m.cards[code] = m.cards[code] || {}; }
        if (seen[code][kind]) return;          // เก็บใบแรกของแต่ละชนิดในไฟล์นี้ (ทับของเก่า)
        seen[code][kind] = true;
        m.cards[code][kind] = { head: v, lines: ls.slice(0, 1) };
        m.cards[code].project = (ls[0] && ls[0].ProjectCode) || m.cards[code].project || '';
        res.cards++;
      });
    }
  } catch (e) { /* ไม่มี Head/Line ที่อ่านได้ */ }
  if (res.outsource || res.cards) dmSave(m);
  return res;
}

// แถว Head/Line เสมือนจากข้อมูลที่จำไว้ (ใช้เติม template ที่ไม่มีใบของลูกค้ารายนั้น)
// exclude: { CardCode: true } ที่มีอยู่แล้วในไฟล์ template
function dmVirtualRows(exclude) {
  var m = dmLoad(), heads = [], lines = [], n = 0;
  Object.keys(m.cards).forEach(function (code) {
    if (exclude && exclude[code]) return;
    ['vat', 'memo'].forEach(function (kind) {
      var c = m.cards[code][kind]; if (!c) return;
      n++; var dn = 'M' + n;
      var hv = Object.assign({}, c.head, { DocNum: dn });
      heads.push({ rowNum: 0, vals: hv, remembered: true });
      (c.lines || []).forEach(function (l) { lines.push({ rowNum: 0, vals: Object.assign({}, l, { ParentKey: dn }), remembered: true }); });
    });
  });
  return { heads: heads, lines: lines };
}

// aoa ของ OUTSOURCE ที่จำไว้ (แถวแรก = หัวตาราง) สำหรับ buildCustomerLookup
function dmOutsourceAoa() { var m = dmLoad(); return m.outsource && m.outsource.length > 1 ? m.outsource : null; }
