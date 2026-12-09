// dtwmemory.js — แม่แบบ DTW ที่ฝังในเว็บ + ข้อมูลลูกค้าที่จำไว้ในเบราว์เซอร์ (localStorage)
//
// แม่แบบในเว็บ (dtw-template.xlsx) มีเฉพาะโครง Head/Line + ตาราง คู่มือ (Payment Group / Series /
// Vat Code / Cost→Income) — ไม่มีข้อมูลลูกค้า เพราะ repo เป็นสาธารณะ
// ข้อมูลลูกค้า (รายชื่อ OUTSOURCE + ใบล่าสุดของแต่ละ CardCode) จะจำจากไฟล์ DTW ที่ผู้ใช้อัปโหลด
// เก็บไว้ในเบราว์เซอร์ของผู้ใช้เท่านั้น อัปโหลดครั้งเดียวแล้วครั้งหน้าไม่ต้องอัปโหลดอีก

var DM_KEY = 'dtwCustomerMemory';
var DM_TEMPLATE_URL = 'dtw-template.xlsx?v=20261210c';
function dmHasBP() { return !!dmBPRows(); }

function dmLoad() {
  try { var m = JSON.parse(localStorage.getItem(DM_KEY)); if (m && m.cards) return m; } catch (e) {}
  return { outsource: null, cards: {}, updated: null };
}
function dmSave(m) {
  m.updated = new Date().toISOString();
  try { localStorage.setItem(DM_KEY, JSON.stringify(m)); return true; } catch (e) { return false; }
}
function dmClear() { try { localStorage.removeItem(DM_KEY); localStorage.removeItem('dtwEmbedPw'); } catch (e) {} }
function dmStats(m) {
  m = m || dmLoad();
  return { outsource: m.outsource ? Math.max(0, m.outsource.length - 1) : 0, cards: Object.keys(m.cards).length, updated: m.updated };
}
function dmStatusText() {
  var s = dmStats();
  var bp = dmBPRows(), m0 = dmLoad();
  var pmr = dmProjMapRows();
  var bpTxt = (bp ? 'ไฟล์ BP ' + (bp.length - 1).toLocaleString() + ' ราย (' + (m0.bpFile || '') + ', ' + String(m0.bpDate || '').slice(0, 10) + ') · ' : '') +
    (pmr ? 'Project → BP ' + (pmr.length - 1).toLocaleString() + ' แถว (' + (m0.mapFile || '') + ', ' + String(m0.mapDate || '').slice(0, 10) + ') · ' : '');
  if (!s.outsource && !s.cards && bpTxt) return 'ข้อมูลลูกค้าที่จำไว้ในเบราว์เซอร์นี้: ' + bpTxt.replace(/ · $/, '');
  if (!s.outsource && !s.cards) return 'ยังไม่มีข้อมูลลูกค้าที่จำไว้ — อัปโหลดไฟล์ BP หรือไฟล์ DTW ที่กรอกแล้วสักไฟล์ (ครั้งเดียว) ในช่องด้านบน เพื่อให้จำ CardCode / Tax ID / ที่อยู่ ของลูกค้า';
  return 'ข้อมูลลูกค้าที่จำไว้ในเบราว์เซอร์นี้: ' + bpTxt + 'รายชื่อ OUTSOURCE ' + s.outsource.toLocaleString() + ' ราย · ใบล่าสุดของลูกค้า ' + s.cards + ' ราย' +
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
// รายชื่อลูกค้าจากไฟล์ BP (หัวตาราง BP Code/BP Name/Tax ID/Address/GroupNum/Payment due) สำหรับ buildCustomerLookup
function dmCustomerAoa() {
  var b = dmBPRows(); if (!b) return null;
  var body = b.slice(1);   // Active ก่อน -> ชื่อซ้ำจะได้ BP ที่ยังใช้งาน
  return [b[0]].concat(body.filter(dmBPActive), body.filter(function (r) { return !dmBPActive(r); }));
}

// ── ไฟล์ BP (รายชื่อลูกค้าจาก SAP: CardCode / ชื่อ / Tax ID / ที่อยู่) ─────────────────────────────
// เก็บแยกจาก OUTSOURCE ของไฟล์ DTW และใช้ก่อนเสมอ (เป็นข้อมูลหลัก) -- จำในเบราว์เซอร์เท่านั้น
var DM_BP_COLS = [
  ['BP Code', /^(bp ?code|card ?code|customer ?code|รหัสลูกค้า|รหัส bp)$/],
  ['BP Name', /^(bp ?name|card ?name|customer ?name|ชื่อลูกค้า|ชื่อ bp)$/],
  ['Tax ID', /^(tax ?id|lictradnum|federal ?tax ?id|เลขประจำตัวผู้เสียภาษี|เลขผู้เสียภาษี)$/],
  ['Address', /^(address|bill ?to ?address|ที่อยู่|ที่อยู่ลูกค้า)$/],
  ['GroupNum', /^(groupnum|group ?num|payment ?group ?code)$/],
  ['Payment due', /^(payment ?due|payment ?terms?|payment ?group ?name|credit ?term|เครดิตเทอม)$/],
  ['Zip', /^(zip|zip ?code|zipcode|postal ?code|รหัสไปรษณีย์)$/],
  ['PayToCode', /^(pay ?to ?code|paytocode|branch|สาขา|สาขาลูกค้า)$/],
  ['Phone', /^(phone|phone1|telephone|tel\.?|เบอร์โทร|โทรศัพท์)$/],
  ['Status', /^(status|สถานะ)$/]
];
function dmBPActive(r) { return !/^inactive$/i.test(String(r[9] || '').trim()); }
function dmNormHdr(x) { return String(x == null ? '' : x).replace(/\s+/g, ' ').trim().toLowerCase(); }

// คืน null ถ้าไฟล์นี้เป็นไฟล์ DTW (มีชีต Head + Line) -- ไม่งั้นอ่านเป็นไฟล์ BP แล้วจำไว้
// คืน { count, sheet } หรือ throw ถ้าไม่พบหัวตาราง BP
function dmTryRememberBP(buf, fileName) {
  var wb = XLSX.read(new Uint8Array(buf), { type: 'array', cellDates: false });
  if (wb.SheetNames.indexOf('Head') >= 0 && wb.SheetNames.indexOf('Line') >= 0) return null;
  var cands = [];
  var mp = dmReadProjMap(wb);
  if (mp) {
    var m1 = dmLoad();
    m1.projmap = mp.rows; m1.mapFile = fileName; m1.mapDate = new Date().toISOString(); m1.mapFrom = 'user';
    if (!dmSave(m1)) throw new Error('จำไฟล์ไม่ได้ (พื้นที่เก็บในเบราว์เซอร์เต็ม)');
    return { kind: 'map', count: mp.rows.length - 1, projects: mp.projects, multi: mp.multi,
      note: '🔗 จำไฟล์ Project → BP <b>' + dmEsc(fileName) + '</b> แล้ว — ' + mp.projects.toLocaleString() + ' โปรเจค (' + (mp.rows.length - 1).toLocaleString() + ' แถวที่มี BP Code)' +
        (mp.multi ? ' · ' + mp.multi + ' โปรเจคมีหลาย BP Code: เครื่องมือจะใช้ CardCode จากใบเดือนก่อนถ้ามี ไม่งั้นจะแจ้งให้ตรวจ' : '') + (mp.skipped ? ' · ข้าม ' + mp.skipped + ' แถวที่ไม่มี BP Code' : '') };
  }
  var best = null;
  wb.SheetNames.forEach(function (sn) {
    var aoa = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: false, defval: '' });
    for (var r = 0; r < Math.min(30, aoa.length); r++) {
      var H = (aoa[r] || []).map(dmNormHdr), idx = DM_BP_COLS.map(function (c) {
        for (var j = 0; j < H.length; j++) if (c[1].test(H[j])) return j; return -1;
      });
      if (idx[0] < 0 || idx[1] < 0) continue;
      var rows = [DM_BP_COLS.map(function (c) { return c[0]; })];
      for (var i = r + 1; i < aoa.length; i++) {
        var a = aoa[i] || [], code = String(a[idx[0]] || '').trim(), name = String(a[idx[1]] || '').trim();
        if (!code || !name) continue;
        rows.push(idx.map(function (j) { return j < 0 ? '' : String(a[j] == null ? '' : a[j]); }));
      }
      cands.push({ rows: rows, sheet: sn, missing: DM_BP_COLS.filter(function (c, k) { return idx[k] < 0 && c[0] !== 'Status'; }).map(function (c) { return c[0]; }) });
      break;
    }
  });
  // ไฟล์รายชื่อจาก SAP มีหลายบริษัท (OUTSOURCE / RECRUIT / ES / ...) -- DTW เป็นของ PRTR Group จึงใช้ชีต OUTSOURCE ก่อน
  var named = cands.filter(function (c) { return /outsource/i.test(c.sheet); });
  (named.length ? named : cands).forEach(function (c) { if (!best || c.rows.length > best.rows.length) best = c; });
  var others = cands.filter(function (c) { return c !== best; }).map(function (c) { return c.sheet; });
  if (!best || best.rows.length < 2) throw new Error('ไฟล์ "' + fileName + '" ไม่ใช่ไฟล์ DTW (ไม่มีชีต Head/Line) และไม่พบหัวตารางไฟล์ BP (ต้องมีคอลัมน์ BP Code/CardCode และ BP Name/CardName)');
  var m = dmLoad();
  m.bp = best.rows; m.bpFile = fileName; m.bpDate = new Date().toISOString(); m.bpFrom = 'user';
  if (!dmSave(m)) throw new Error('จำไฟล์ BP ไม่ได้ (พื้นที่เก็บในเบราว์เซอร์เต็ม)');
  return { kind: 'bp', count: best.rows.length - 1, sheet: best.sheet, missing: best.missing,
    note: '📇 จำไฟล์ BP <b>' + dmEsc(fileName) + '</b> แล้ว — ลูกค้า ' + (best.rows.length - 1).toLocaleString() + ' ราย (ชีต ' + dmEsc(best.sheet) + ')' + (best.missing.length ? ' · ไม่พบคอลัมน์: ' + dmEsc(best.missing.join(', ')) : '') +
      (others.length ? ' · ไม่ใช้ชีต ' + dmEsc(others.join(', ')) + ' (บริษัทอื่นในกลุ่ม)' : '') };
}
function dmEsc(x) { return String(x == null ? '' : x).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }

// ── ไฟล์ Project → BP (โปรเจคนี้เคยออกใบในนามบริษัทไหน) ───────────────────────────────────────
// หัวตาราง: Project Code | BP Code | ชื่อบริษัท | Tax ID | Address  (อ่านทุกชีต, แถวที่ไม่มี BP Code ข้าม)
// โปรเจคเดียวมีหลาย BP Code ได้ -- ไม่เดา: ใช้ CardCode จากใบเดือนก่อนถ้ามี ไม่งั้นแจ้งให้ตรวจ
var DM_MAP_COLS = [
  ['Project Code', /^(project ?code|project|รหัสโปรเจค|โปรเจค)$/],
  ['BP Code', /^(bp ?code|card ?code|customer ?code|รหัสลูกค้า|รหัส bp)$/],
  ['ชื่อบริษัท', /^(ชื่อบริษัท|bp ?name|card ?name|customer ?name|company ?name|ชื่อลูกค้า)$/],
  ['Tax ID', /^(tax ?id|lictradnum|federal ?tax ?id|เลขประจำตัวผู้เสียภาษี|เลขผู้เสียภาษี)$/],
  ['Address', /^(address|bill ?to ?address|ที่อยู่|ที่อยู่ลูกค้า)$/]
];
function dmReadProjMap(wb) {
  var rows = [DM_MAP_COLS.map(function (c) { return c[0]; })], seen = {}, skipped = 0, found = false;
  wb.SheetNames.forEach(function (sn) {
    var aoa = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: false, defval: '' });
    for (var r = 0; r < Math.min(30, aoa.length); r++) {
      var H = (aoa[r] || []).map(dmNormHdr), idx = DM_MAP_COLS.map(function (c) {
        for (var j = 0; j < H.length; j++) if (c[1].test(H[j])) return j; return -1;
      });
      if (idx[0] < 0 || idx[1] < 0) continue;
      found = true;
      for (var i = r + 1; i < aoa.length; i++) {
        var a = aoa[i] || [], pj = String(a[idx[0]] || '').trim(), code = String(a[idx[1]] || '').trim();
        if (!pj) continue;
        if (!code) { skipped++; continue; }
        var k = pj.toUpperCase() + '|' + code; if (seen[k]) continue; seen[k] = 1;
        rows.push(idx.map(function (j) { return j < 0 ? '' : String(a[j] == null ? '' : a[j]).trim(); }));
      }
      break;
    }
  });
  if (!found) return null;
  var per = {}; rows.slice(1).forEach(function (r) { var k = r[0].toUpperCase(); per[k] = (per[k] || 0) + 1; });
  var ks = Object.keys(per);
  return { rows: rows, projects: ks.length, multi: ks.filter(function (k) { return per[k] > 1; }).length, skipped: skipped };
}
function dmProjMapRows() { var m = dmLoad(); return m.projmap && m.projmap.length > 1 ? m.projmap : null; }
// คืนรายการ BP ของโปรเจคนี้ [{code,name,taxId,address}] (ว่าง = ไม่รู้จัก)
function dmProjFind(project) {
  var rows = dmProjMapRows(), k = String(project || '').trim().toUpperCase(); if (!rows || !k) return [];
  return rows.slice(1).filter(function (r) { return r[0].toUpperCase() === k; })
    .map(function (r) { return { code: r[1], name: r[2], taxId: r[3], address: r[4] }; });
}
// รวมข้อมูลจากไฟล์ BP (ถ้ามี) เข้ากับแถว mapping -> รูปแบบเดียวกับ dmBPFind
function dmProjToBP(pm) {
  var b = dmBPFind(pm.code) || {};
  return { 'BP Code': pm.code, 'BP Name': b['BP Name'] || pm.name, 'Tax ID': b['Tax ID'] || pm.taxId, 'Address': b.Address || pm.address,
    GroupNum: b.GroupNum || '', 'Payment due': b['Payment due'] || '', Zip: b.Zip || '', PayToCode: b.PayToCode || '', Phone: b.Phone || '', inBP: !!b['BP Code'] };
}

function dmBPRows() { var m = dmLoad(); return m.bp && m.bp.length > 1 ? m.bp : null; }

// หาแถว BP ตาม CardCode หรือชื่อ (ไม่สนตัวพิมพ์/ช่องว่าง/จุด)
function dmBPFind(codeOrName) {
  var rows = dmBPRows(); if (!rows) return null;
  var k = String(codeOrName || '').trim(); if (!k) return null;
  var norm = typeof dbNormName === 'function' ? dbNormName : function (x) { return String(x).toLowerCase(); }, nk = norm(k);
  var hit = null, byName = [];
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0].trim() === k) { hit = rows[i]; break; }
    if (norm(rows[i][1]) === nk) byName.push(rows[i]);
  }
  if (!hit && byName.length > 1) { var act = byName.filter(dmBPActive); if (act.length === 1) byName = act; }
  if (!hit && byName.length === 1) hit = byName[0];
  if (!hit) return null;
  var o = {}; DM_BP_COLS.forEach(function (c, j) { o[c[0]] = String(hit[j] || '').trim(); });
  return o;
}

// ── ข้อมูลลูกค้าที่ฝังในเว็บ (dtw-data.json: แบบเปิด plain หรือแบบเข้ารหัส) ─────────────────────────────────────────
// ไฟล์ BP + Project → BP ถูกเข้ารหัส AES-GCM (กุญแจจากรหัสผ่านด้วย PBKDF2) -- repo เป็นสาธารณะ
// คนนอกเห็นแค่ข้อมูลที่อ่านไม่ออก ใส่รหัสครั้งเดียวต่อเบราว์เซอร์ แล้วจะถอดรหัสเก็บไว้ในเครื่องนี้
var DM_EMBED_URL = 'dtw-data.json';
var DM_PW_KEY = 'dtwEmbedPw';
function dmB64(s) { var b = atob(s), u = new Uint8Array(b.length); for (var i = 0; i < b.length; i++) u[i] = b.charCodeAt(i); return u; }
async function dmEmbedDecrypt(pw, e) {
  var S = crypto.subtle;
  var base = await S.importKey('raw', new TextEncoder().encode(pw), 'PBKDF2', false, ['deriveKey']);
  var key = await S.deriveKey({ name: 'PBKDF2', salt: dmB64(e.salt), iterations: e.iter, hash: 'SHA-256' }, base, { name: 'AES-GCM', length: 256 }, false, ['decrypt']);
  var gz = await S.decrypt({ name: 'AES-GCM', iv: dmB64(e.iv) }, key, dmB64(e.ct));
  var txt = await new Response(new Blob([gz]).stream().pipeThrough(new DecompressionStream('gzip'))).text();
  return JSON.parse(txt);
}
var dmEmbedState = { need: false, error: '' };
// โหลดข้อมูลที่ฝังไว้ (ถ้ามีรหัสที่จำไว้ หรือส่งรหัสมา) -- ไฟล์ที่ผู้ใช้อัปโหลดเองหลังวันที่ข้อมูลฝัง จะไม่ถูกทับ
async function dmEmbedLoad(pw) {
  var e;
  try { var r = await fetch(DM_EMBED_URL, { cache: 'no-cache' }); if (!r.ok) return { none: true }; e = await r.json(); }
  catch (x) { return { none: true }; }
  var m = dmLoad();
  if (!pw && m.embedV === e.v && (m.bp || m.projmap)) { dmEmbedState.need = false; return { ok: true }; }
  if (e.plain) { dmEmbedApply(e); return { ok: true, loaded: true }; }   // ข้อมูลเปิด ไม่ต้องใช้รหัส
  var p = pw || (function () { try { return localStorage.getItem(DM_PW_KEY); } catch (x) { return null; } })();
  if (!p) { dmEmbedState.need = true; return { need: true }; }
  var d;
  try { d = await dmEmbedDecrypt(p, e); }
  catch (x) { dmEmbedState.need = true; dmEmbedState.error = pw ? 'รหัสไม่ถูกต้อง' : ''; if (!pw) try { localStorage.removeItem(DM_PW_KEY); } catch (y) {} return { need: true, bad: true }; }
  d.v = e.v; dmEmbedApply(d);
  try { localStorage.setItem(DM_PW_KEY, p); } catch (x) {}
  return { ok: true, loaded: true };
}
// เก็บข้อมูลที่ฝังลงหน่วยความจำของเบราว์เซอร์ -- ไฟล์ที่ผู้ใช้อัปโหลดเองหลังวันที่ข้อมูลฝัง จะไม่ถูกทับ
function dmEmbedApply(d) {
  var m = dmLoad();
  var label = 'ข้อมูลในเว็บ ' + d.date;
  if (!(m.bp && m.bpFrom === 'user' && String(m.bpDate || '') > d.date)) { m.bp = d.bp; m.bpFile = label; m.bpDate = d.date; m.bpFrom = 'embed'; }
  if (!(m.projmap && m.mapFrom === 'user' && String(m.mapDate || '') > d.date)) { m.projmap = d.projmap; m.mapFile = label; m.mapDate = d.date; m.mapFrom = 'embed'; }
  m.embedV = d.v;
  dmSave(m);
  dmEmbedState.need = false; dmEmbedState.error = '';
}
var dmReady = (typeof window !== 'undefined' && typeof fetch === 'function') ? dmEmbedLoad().catch(function () { return {}; }) : Promise.resolve({});

// กล่องใส่รหัส (แสดงในทุก .dm-unlock เมื่อยังไม่ได้ปลดล็อก)
function dmRenderUnlock() {
  var els = document.querySelectorAll('.dm-unlock');
  Array.prototype.forEach.call(els, function (el) {
    if (!dmEmbedState.need) { el.innerHTML = ''; el.style.display = 'none'; return; }
    el.style.display = '';
    el.innerHTML = '🔒 <b>ข้อมูลลูกค้า (BP) ฝังไว้ในเว็บแบบเข้ารหัส</b> — ใส่รหัสครั้งเดียว เบราว์เซอร์นี้จะจำไว้ ' +
      '<input type="password" class="dm-pw" placeholder="รหัสปลดล็อก" style="padding:4px 8px;border:1px solid #ccc;border-radius:6px;width:170px"> ' +
      '<button type="button" class="btn dm-pw-btn" style="padding:4px 12px">ปลดล็อก</button> ' +
      '<span class="dm-pw-msg" style="color:#c62828">' + dmEsc(dmEmbedState.error) + '</span>';
    var inp = el.querySelector('.dm-pw'), btn = el.querySelector('.dm-pw-btn'), msg = el.querySelector('.dm-pw-msg');
    async function go() {
      if (!inp.value.trim()) return;
      btn.disabled = true; msg.style.color = '#666'; msg.textContent = 'กำลังถอดรหัส...';
      var r = await dmEmbedLoad(inp.value.trim());
      if (r.ok) { msg.style.color = '#2e7d32'; msg.textContent = 'ปลดล็อกแล้ว'; location.reload(); }
      else { btn.disabled = false; msg.style.color = '#c62828'; msg.textContent = r.none ? 'ไม่พบไฟล์ข้อมูลในเว็บ' : 'รหัสไม่ถูกต้อง'; }
    }
    btn.addEventListener('click', go);
    inp.addEventListener('keydown', function (ev) { if (ev.key === 'Enter') go(); });
  });
}
if (typeof document !== 'undefined') dmReady.then(function () { if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', dmRenderUnlock); else dmRenderUnlock(); });
