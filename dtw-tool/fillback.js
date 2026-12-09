// ══════════════════════════════════════════════════════
//  เติมเลข invoice กลับเข้าไฟล์ Detail (skill sap-dtw-invoice ข้อ 4)
//  แหล่งเลข = ไฟล์ที่ export จาก SAP (หาแถวหัวตารางจากชื่อคอลัมน์)
//  จับคู่กับใบที่คำนวณจาก Detail (กฎแบ่งใบเดียวกับตอนสร้าง DTW) ด้วย Book Month + ยอดก่อน VAT
//  ยอดซ้ำกันหลายใบ → จับคู่ตามลำดับ (DocNum ↔ เลขเอกสารน้อยไปมาก) เฉพาะเมื่อจำนวนเท่ากันพอดี
//  ไม่ครบ/ไม่แน่ใจ → ไม่เติม แล้วแจ้งผู้ใช้ (ห้ามเดา)
//  เขียนเฉพาะเซลล์คอลัมน์ INVOICE / MEMO (และ PO ของแถว Pending ที่ผู้ใช้กรอก) ที่เดิมว่างอยู่
// ══════════════════════════════════════════════════════

function fbMMYY(v) {
  if (v == null || v === '') return '';
  if (v instanceof Date) return dbPad2(v.getMonth() + 1) + String(v.getFullYear()).slice(-2);
  var s = String(v).trim(), m;
  if ((m = /^(\d{1,2})(\d{2})$/.exec(s)) && s.length === 4) return dbPad2(+m[1]) + m[2];
  if ((m = /^(\d{1,2})\s*[\/\-.]\s*(\d{2}|\d{4})$/.exec(s))) return dbPad2(+m[1]) + m[2].slice(-2);
  if ((m = /^([A-Za-z]{3})[A-Za-z]*[\s\-\/]*(\d{2}|\d{4})$/.exec(s))) {
    var i = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'].indexOf(m[1].toLowerCase());
    if (i >= 0) return dbPad2(i + 1) + m[2].slice(-2);
  }
  if (/^\d{3}$/.test(s)) return '0' + s;                       // 926 → 0926 (Excel ตัดเลข 0 หน้า)
  return s;
}

// aoa = SheetJS sheet_to_json(header:1) ของไฟล์ export จาก SAP (ชีตแรกที่มีหัวตารางครบ)
function parseSapExport(aoa) {
  var hr = -1, C = {};
  for (var r = 0; r < Math.min(aoa.length, 40) && hr < 0; r++) {
    var row = aoa[r] || [], c = {};
    row.forEach(function (v, i) {
      var t = String(v == null ? '' : v).replace(/\s+/g, ' ').trim().toLowerCase();
      if (!t) return;
      if (c.no == null && /(inv|invoice)\.?\s*no|cn\s*no|doc(ument)?\.?\s*(no|num)/.test(t)) c.no = i;
      else if (c.amt == null && /(amt|amount).*(bf|before).*vat|before\s*vat|bf\.?\s*vat/.test(t)) c.amt = i;
      else if (c.book == null && /book\s*m/.test(t)) c.book = i;
      else if (c.type == null && /doc\.?\s*type|document\s*type/.test(t)) c.type = i;
      else if (c.cust == null && /customer\s*name|card\s*name|bp\s*name/.test(t)) c.cust = i;
      else if (c.ref == null && /^(ref|reference|numatcard|reference no\.?|ref\.?\s*no\.?)$/.test(t)) c.ref = i;
    });
    if (c.no != null && c.amt != null) { hr = r; C = c; }
  }
  if (hr < 0) throw new Error('ไม่พบแถวหัวตารางที่มีคอลัมน์เลขเอกสาร (เช่น "Inv No./ CN No.") และยอดก่อน VAT (เช่น "Amt BF Vat")');
  var rows = [];
  for (var i = hr + 1; i < aoa.length; i++) {
    var row = aoa[i] || [], no = row[C.no], amt = row[C.amt];
    if (no == null || String(no).trim() === '') continue;
    var n = typeof amt === 'number' ? amt : parseFloat(String(amt || '').replace(/,/g, ''));
    if (isNaN(n)) continue;
    var type = C.type != null ? String(row[C.type] || '') : '';
    rows.push({
      no: String(no).trim().replace(/\.0+$/, ''), amount: dgRound2(n), book: C.book != null ? fbMMYY(row[C.book]) : '',
      type: type, kind: /memo|debit|\bdn\b/i.test(type) ? 'memo' : (/inv|ar\b|invoice|tax/i.test(type) ? 'vat' : ''),
      cust: C.cust != null ? String(row[C.cust] || '').trim() : '', ref: C.ref != null ? String(row[C.ref] || '').trim() : '', line: i + 1
    });
  }
  return { cols: C, rows: rows, hasBook: C.book != null, hasType: C.type != null };
}

// docs = [{kind:'vat'|'memo', amount, inv, book}] เรียงตาม DocNum
function matchSapNumbers(docs, sap) {
  var used = {}, result = docs.map(function (d) { return { doc: d, no: '', status: '' }; });
  function cand(d) {
    return sap.rows.filter(function (s) {
      if (used[s.no]) return false;
      if (sap.hasBook && d.book && s.book && s.book !== d.book) return false;
      if (s.kind && s.kind !== d.kind) return false;
      if (s.ref && d.inv.ref && s.ref !== d.inv.ref) return false;
      return Math.abs(s.amount - d.amount) < 0.005;
    });
  }
  // จับกลุ่มตามยอด+ประเภท แล้วจับคู่ตามลำดับเฉพาะเมื่อจำนวนใบเท่ากับจำนวนแถว SAP พอดี
  var groups = {};
  result.forEach(function (r, i) { var k = r.doc.kind + '|' + r.doc.amount.toFixed(2) + '|' + (r.doc.book || ''); (groups[k] = groups[k] || []).push(i); });
  Object.keys(groups).forEach(function (k) {
    var idx = groups[k], c = cand(result[idx[0]].doc);
    if (!c.length) { idx.forEach(function (i) { result[i].status = 'ไม่พบใน SAP'; }); return; }
    if (c.length !== idx.length) { idx.forEach(function (i) { result[i].status = 'ยอดซ้ำ ' + idx.length + ' ใบ แต่ใน SAP มี ' + c.length + ' แถว — ไม่เติม'; }); return; }
    c.sort(function (a, b) { return String(a.no).localeCompare(String(b.no), 'en', { numeric: true }); });
    idx.forEach(function (i, j) { result[i].no = c[j].no; result[i].status = idx.length > 1 ? 'จับคู่ตามลำดับ (ยอดซ้ำ ' + idx.length + ' ใบ)' : 'ตรง'; used[c[j].no] = 1; });
  });
  var unusedSap = sap.rows.filter(function (s) { return !used[s.no] && (!sap.hasBook || !docs.length || docs.some(function (d) { return d.book === s.book; })); });
  return { result: result, unusedSap: unusedSap };
}

// เขียนค่าลงเซลล์ของชีต (เฉพาะเซลล์ที่ระบุ) — คืน { xml, conflicts, written }
function fbPatchSheet(xml, sst, writes) {
  var model = parseSheetRows(xml), byRow = {}, conflicts = [], written = 0;
  model.rows.forEach(function (r) { byRow[r.rowNum] = r; });
  writes.forEach(function (w) {
    var m = /^([A-Z]+)(\d+)$/.exec(w.addr), col = m[1], rn = +m[2], row = byRow[rn];
    if (!row) { conflicts.push(w.addr + ': ไม่พบแถว'); return; }
    var raw = row.cellsByCol[col], cur = getCellValue(raw, sst);
    var curS = cur == null ? '' : String(cur).trim().replace(/\.0+$/, '');
    if (curS === String(w.value)) return;                         // มีเลขเดียวกันอยู่แล้ว
    if (curS !== '' && !w.overwrite) { conflicts.push(w.addr + ': มีค่าเดิม "' + curS + '" ไม่ทับ (ต้องการ "' + w.value + '")'); return; }
    var st = getCellStyleIndex(raw);
    row.cellsByCol[col] = /^\d{1,15}$/.test(String(w.value)) ? buildLiteralNumberCell(w.addr, st, String(w.value)) : buildInlineStringCell(w.addr, st, String(w.value));
    written++;
  });
  return { xml: serializeSheetRows(model), conflicts: conflicts, written: written };
}

// detail = ผลจาก parseDetailGL ; writesBySheet = { sheetName: [{addr, value}] }
async function writeFillBack(detail, writesBySheet) {
  var wb = detail.wb, sst = await getSharedStrings(wb), enc = new TextEncoder();
  var patched = {}, conflicts = [], written = 0;
  for (var name in writesBySheet) {
    if (!writesBySheet[name].length) continue;
    var r = fbPatchSheet(await getSheetXml(wb, name), sst, writesBySheet[name]);
    patched[wb.sheets[name]] = r.xml; conflicts = conflicts.concat(r.conflicts.map(function (c) { return name + '!' + c; })); written += r.written;
  }
  var files = [], names = Object.keys(wb.entries);
  for (var i = 0; i < names.length; i++) {
    var n = names[i];
    files.push({ name: n, data: patched[n] != null ? enc.encode(patched[n]) : await decompressEntryBytes(wb.entries[n], wb.buf) });
  }
  files = await applyRecalcFixes(files, enc);
  return { bytes: buildZip(files), conflicts: conflicts, written: written };
}
