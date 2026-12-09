// ══════════════════════════════════════════════════════
//  โหมด "จาก Detail (สูตร GL)": แบ่งใบ → สร้างแถว Head/Line → เขียนไฟล์ DTW (.xlsx) + Head.txt / Line.txt
//  ทำตาม skill sap-dtw-invoice ข้อ 2–3:
//  - ใช้ไฟล์ DTW เดือนก่อนเป็น template (ชีตอื่นไม่แตะ แถวหัว 1–3 ไม่แตะ)
//  - อ้างคอลัมน์ด้วยชื่อฟิลด์ในแถว 1 ไม่ใช่ตำแหน่งตายตัว
//  - ค่าที่ไม่ได้คำนวณ (TaxID, ที่อยู่, ธนาคาร, PaymentGroupCode ฯลฯ) คัดจากใบเดือนก่อนของ CardCode เดียวกัน
// ══════════════════════════════════════════════════════

var DB_NUM_FIELDS = { DocNum: 1, DocTotal: 1, ParentKey: 1, LineNum: 1, Price: 1, PriceAfterVAT: 1, LineTotal: 1 };
var DB_MONTH_EN = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

// ปัดยอด × 1.07 แบบเดียวกับ skill (Python round): ปัดจากค่าจริงของเลขทศนิยมในเครื่อง
// เช่น 9025.5 × 1.07 = 9657.28499… → 9657.28 (DTW เดือน พ.ย. ที่ import แล้วใช้แบบนี้ทุกใบ)
function dbRound2(x) {
  var s = x.toFixed(2);
  if (/\.\d\d50*$/.test(Math.abs(x).toFixed(30))) {       // กึ่งกลางพอดีจริง ๆ (เช่น .125) → ปัดเข้าเลขคู่แบบ Python
    var lo = Math.floor(Math.abs(x) * 100) , n = lo % 2 === 0 ? lo : lo + 1;
    s = ((x < 0 ? -n : n) / 100).toFixed(2);
  }
  return Number(s);
}
function dbPad2(n) { return (n < 10 ? '0' : '') + n; }
function dbYmd(d) { return d.getUTCFullYear() + dbPad2(d.getUTCMonth() + 1) + dbPad2(d.getUTCDate()); }
function dbMonthEnd(m, y) { return new Date(Date.UTC(y, m, 0)); }
function dbParseYmd(s) { var m = /^(\d{4})(\d{2})(\d{2})$/.exec(String(s || '').trim()); return m ? new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])) : null; }
function dbMMYY(mo) { return dbPad2(mo.m) + String(mo.y).slice(-2); }
function dbBasePO(po) { return String(po || '').trim().replace(/\.0+$/, '').replace(/-\d{1,2}$/, ''); }
function dbIsPending(po) { return !String(po || '').trim() || /pending/i.test(po); }
function dbNormName(s) { return String(s || '').toLowerCase().replace(/\(|\)|,|\./g, ' ').replace(/\b(limited|ltd|co|company|public|plc|the)\b/g, ' ').replace(/[^a-z0-9ก-๙]+/g, ''); }

// ── อ่าน DTW เดือนก่อน (template) ───────────────────────────────────────────────────────────
function dbReadHL(xml, sst) {
  var model = parseSheetRows(xml);
  var byRow = {}; model.rows.forEach(function (r) { byRow[r.rowNum] = r; });
  var r1 = byRow[1]; if (!r1) throw new Error('ไม่พบแถวหัวตาราง (แถว 1)');
  var cols = [], letterOf = {};
  Object.keys(r1.cellsByCol).sort(function (a, b) { return colLettersToIndex(a) - colLettersToIndex(b); }).forEach(function (L) {
    var name = getCellValue(r1.cellsByCol[L], sst);
    if (name != null && String(name).trim()) { name = String(name).trim(); cols.push({ L: L, field: name }); if (!(name in letterOf)) letterOf[name] = L; }
  });
  var first = cols.length ? cols[0].L : 'A';
  var data = model.rows.filter(function (r) { return r.rowNum >= 4 && getCellValue(r.cellsByCol[first], sst) != null && String(getCellValue(r.cellsByCol[first], sst)).trim() !== ''; })
    .map(function (r) { var vals = {}; cols.forEach(function (c) { var v = getCellValue(r.cellsByCol[c.L], sst); vals[c.field] = v == null ? '' : v; }); return { rowNum: r.rowNum, vals: vals }; });
  var r4 = byRow[4], sampleVals = {};
  if (r4) cols.forEach(function (c) { var v = getCellValue(r4.cellsByCol[c.L], sst); if (v != null && String(v) !== '') sampleVals[c.field] = v; });
  var hdrText = [1, 2].map(function (n) { var row = byRow[n] || { cellsByCol: {} }; return cols.map(function (c) { var v = getCellValue(row.cellsByCol[c.L], sst); return v == null ? '' : String(v); }); });
  return { model: model, cols: cols, letterOf: letterOf, data: data, hdrText: hdrText, sampleVals: sampleVals, sample: byRow[4] || data.length && byRow[data[0].rowNum] || null };
}

async function readDTWTemplate(buf, fileName, opts) {
  opts = opts || {};
  var wb = await loadWorkbook(buf), sst = await getSharedStrings(wb);
  if (!wb.sheets['Head'] || !wb.sheets['Line']) throw new Error('ไฟล์นี้ไม่มีชีต Head / Line — ต้องเป็นไฟล์ DTW เดือนก่อน');
  var remembered = opts.remember && typeof dmRememberFromWorkbook === 'function' ? await dmRememberFromWorkbook(wb, sst) : null;
  var head = dbReadHL(await getSheetXml(wb, 'Head'), sst), line = dbReadHL(await getSheetXml(wb, 'Line'), sst);
  var fileHeads = head.data.length;
  if (typeof dmVirtualRows === 'function') {   // ลูกค้าที่ไม่มีใบในไฟล์นี้ -> ใช้ใบล่าสุดที่จำไว้ในเบราว์เซอร์
    var have = {}; head.data.forEach(function (r) { have[String(r.vals.CardCode || '').trim()] = true; });
    var mem = dmVirtualRows(have);
    head.data = head.data.concat(mem.heads); line.data = line.data.concat(mem.lines);
  }
  ['DocNum', 'DocDate', 'CardCode', 'NumAtCard', 'DocTotal', 'Series'].forEach(function (f) { if (!head.letterOf[f]) throw new Error('ชีต Head ไม่มีคอลัมน์ ' + f); });
  ['ParentKey', 'LineNum', 'Price', 'AccountCode'].forEach(function (f) { if (!line.letterOf[f]) throw new Error('ชีต Line ไม่มีคอลัมน์ ' + f); });
  if (!head.data.length && !(typeof dmHasBP === 'function' && (dmHasBP() || dmProjMapRows()))) throw new Error((typeof dmEmbedState !== 'undefined' && dmEmbedState.need ? 'ยังไม่ได้ปลดล็อกข้อมูลลูกค้า (BP) ที่ฝังในเว็บ — ใส่รหัสในช่องด้านบน' : 'ยังไม่มีข้อมูลลูกค้าให้คัดค่า (CardCode/TaxID/ที่อยู่)') + ' หรืออัปโหลดไฟล์ DTW / ไฟล์ BP (ครั้งเดียว ระบบจะจำไว้ในเบราว์เซอร์)');
  var tpl = { fileName: fileName, wb: wb, sst: sst, head: head, line: line, fileHeads: fileHeads, remembered: remembered };
  tpl.d = dbDerive(tpl);
  return tpl;
}

// ค่าที่ได้จากไฟล์เดือนก่อน: Series Vat/Memo, บัญชี Memo, ค่าคงที่ของบรรทัด, ข้อมูลต่อ CardCode
function dbDerive(tpl) {
  var linesBy = {};
  tpl.line.data.forEach(function (l) { (linesBy[String(l.vals.ParentKey)] = linesBy[String(l.vals.ParentKey)] || []).push(l.vals); });
  var cards = {}, seriesCount = { vat: {}, memo: {} }, memoAcct = {}, vatLine = null, memoLine = null, email2 = '';
  tpl.head.data.forEach(function (h) {
    var v = h.vals, ls = linesBy[String(v.DocNum)] || [];
    var isMemo = ls.length > 0 && ls.every(function (l) { return String(l.TaxType).trim().toUpperCase() === 'N' || /^0(\.0+)?$/.test(String(l.TaxPercentagePerRow).trim()); });
    var kind = isMemo ? 'memo' : 'vat';
    seriesCount[kind][v.Series] = (seriesCount[kind][v.Series] || 0) + 1;
    if (isMemo) ls.forEach(function (l) { memoAcct[l.AccountCode] = (memoAcct[l.AccountCode] || 0) + 1; });
    if (isMemo && !memoLine && ls[0]) memoLine = ls[0];
    if (!isMemo && !vatLine && ls[0]) vatLine = ls[0];
    if (!isMemo && !email2 && v.U_Email2) email2 = String(v.U_Email2);
    var code = String(v.CardCode).trim();
    var c = cards[code] = cards[code] || { code: code, name: v.CardName, vat: null, memo: null, vatLine: null, memoLine: null, creditDays: null };
    if (!c[kind]) { c[kind] = v; c[kind + 'Line'] = ls[0] || null; }
    if (c.creditDays == null) { var d1 = dbParseYmd(v.DocDate), d2 = dbParseYmd(v.DocDueDate); if (d1 && d2) c.creditDays = Math.round((d2 - d1) / 864e5); }
  });
  function top(o) { var best = '', n = -1; Object.keys(o).forEach(function (k) { if (o[k] > n) { n = o[k]; best = k; } }); return best; }
  var lastBook = tpl.head.data[0] && tpl.head.data[0].vals.U_BookM;
  return {
    cards: cards, seriesVat: top(seriesCount.vat), seriesMemo: top(seriesCount.memo), memoAccount: top(memoAcct),
    vatLine: vatLine, memoLine: memoLine, email2: email2, lastBookM: lastBook ? String(lastBook) : ''
  };
}

// เดาว่า Cost Center ใน Detail คือ CardCode ไหน (ชื่อลูกค้าในใบเดือนก่อน) — ผู้ใช้แก้ได้ แล้วจำไว้ในเบราว์เซอร์
// สร้างข้อมูลลูกค้าจากไฟล์ BP (ใช้เมื่อไม่มีใบของ CardCode นี้ใน DTW เดือนก่อน / ที่จำไว้)
// ค่าคงที่ (ธนาคาร, DocType ฯลฯ) มาจากแถวตัวอย่างของ template เท่านั้น -- ไม่คัดจากลูกค้ารายอื่น
function dbCardFromBP(bp, tpl) {
  var d = tpl.d, consts = {}, KEEP = ['DocType', 'DocCurrency', 'DocRate', 'DocObjectCode', 'U_Bank', 'U_BankName', 'U_BankBranch', 'U_AccType', 'U_Swift', 'U_BP_Brch', 'U_Brch', 'U_KN_ETAX_Export', 'U_KN_SEND_TO_RD', 'U_KN_Country'];
  var src = Object.assign({}, (tpl.head.data[0] && tpl.head.data[0].vals) || {}, tpl.head.sampleVals || {});
  KEEP.forEach(function (k) { if (src[k] != null) consts[k] = src[k]; });
  var zip = bp.Zip || ((/(\d{5})\D*$/.exec(bp.Address || '') || [])[1]) || '';
  var head = Object.assign(consts, {
    CardCode: bp['BP Code'], CardName: bp['BP Name'], FederalTaxID: bp['Tax ID'], PayToCode: bp.PayToCode || 'Head Office',
    Address: bp.Address, U_Address: bp.Address, U_KN_ZipCode: zip, PaymentGroupCode: bp.GroupNum || '', U_Telephone: bp.Phone || '',
    U_Contact: '', U_Email2: d.email2 || "PRTR Group Public Company Limited's outsourcing service fee as follows:\r\nMonth: X."
  });
  var cd = /(\d+)\s*days?/i.exec(bp['Payment due'] || '');
  var line = d.vatLine || tpl.line.sampleVals || {};
  return { code: bp['BP Code'], name: bp['BP Name'], vat: head, memo: null, vatLine: line, memoLine: d.memoLine || null, creditDays: cd ? +cd[1] : null, fromBP: true, paymentDue: bp['Payment due'] || '' };
}

function dbGuessCard(costCenter, cards) {
  var n = dbNormName(costCenter); if (!n) return '';
  var hit = Object.keys(cards).filter(function (k) { return dbNormName(cards[k].name) === n; });
  if (hit.length === 1) return hit[0];
  hit = Object.keys(cards).filter(function (k) { var m = dbNormName(cards[k].name); return m.indexOf(n) >= 0 || n.indexOf(m) >= 0; });
  return hit.length === 1 ? hit[0] : '';
}

// ── แบ่งใบ (skill ข้อ 2.1) ────────────────────────────────────────────────────────────────────
// profile = { cardCodes: {costCenter: cardCode}, groups: [{type:'sheet'|'prefix', value, ref}] }
function dbGroupRule(p, groups) {
  for (var i = 0; i < (groups || []).length; i++) {
    var g = groups[i], v = String(g.value || '').trim().toLowerCase(); if (!v) continue;
    if (g.type === 'sheet' && p.sheet.toLowerCase().indexOf(v) >= 0) return i;
    if (g.type === 'prefix' && p.alt.toLowerCase().indexOf(v) === 0) return i;
  }
  return -1;
}

function groupDetailInvoices(people, profile, opts) {
  opts = opts || {};
  var out = { invoices: [], pending: [], errors: [], warnings: [], skippedInvoiced: [] };
  var order = [], map = {};
  people.forEach(function (p) {
    var po = (opts.poOverride && (opts.poOverride[p.uid] || opts.poOverride[p.sheet + '!' + p.row])) || p.po;
    if (opts.onlyNotInvoiced && p.invoiceNo) { out.skippedInvoiced.push(p); return; }
    if (dbIsPending(po)) { out.pending.push(p); return; }
    var card = (profile.cardCodes || {})[p.costCenter] || '';
    var gi = dbGroupRule(p, profile.groups);
    // กลุ่มพิเศษ (profile) รวมเป็นใบเดียวทั้งกลุ่ม ไม่แยกตาม PO / Line Manager (ตาม skill: profile ชนะค่าเริ่มต้น)
    var mkey = p.month ? dbMMYY(p.month) + '|' : '';          // ใบย้อนเดือน: คนละเดือนค่าใช้จ่าย = คนละใบ
    var key = mkey + (gi >= 0 ? 'G' + gi : [card, p.alt, dbBasePO(po), p.lineManager].join('|'));
    if (!map[key]) {
      map[key] = { key: key, cardCode: card, costCenter: p.costCenter, ref: gi >= 0 ? profile.groups[gi].ref : p.alt, po: dbBasePO(po), poSet: {},
        contact: p.lineManager, people: [], gl: {}, glOrder: [], reim: 0, group: gi >= 0 ? profile.groups[gi] : null, month: p.month || null };
      order.push(key);
    }
    var inv = map[key];
    inv.people.push(p); inv.poSet[dbBasePO(po)] = 1;
    if (card) { inv.cardSet = inv.cardSet || {}; inv.cardSet[card] = 1; if (!inv.cardCode) { inv.cardCode = card; inv.costCenter = p.costCenter; } }
    if (!inv.contact && p.lineManager) inv.contact = p.lineManager;
    (p.glOrder || Object.keys(p.gl)).forEach(function (code) {
      if (!(code in inv.gl)) { inv.gl[code] = 0; inv.glOrder.push(code); }
      inv.gl[code] = dgRound2(inv.gl[code] + p.gl[code]);
    });
    inv.reim = dgRound2(inv.reim + (p.reim || 0));
  });
  order.forEach(function (k) {
    var inv = map[k];
    if (!inv.cardCode) out.errors.push('ยังไม่ได้เลือก CardCode ของ Cost Center "' + (inv.costCenter || '(ว่าง)') + '" (' + inv.people.map(function (p) { return p.alt; }).join(', ') + ')');
    if (inv.cardSet && Object.keys(inv.cardSet).length > 1) out.errors.push('ใบ ' + inv.ref + ' มีหลาย CardCode (' + Object.keys(inv.cardSet).join(', ') + ') — กลุ่มพิเศษต้องเป็นบริษัทเดียวกัน');
    var pos = Object.keys(inv.poSet);
    if (pos.length > 1) out.warnings.push('ใบ ' + inv.ref + ' รวมหลาย PO (' + pos.join(', ') + ') ใช้ PO.' + inv.po + ' ในข้อความ');
    inv.lines = inv.glOrder.map(function (c) { return { account: c, amount: inv.gl[c] }; }).filter(function (l) { return Math.abs(l.amount) > 0.004; });
    inv.totalBeforeVat = dgRound2(inv.lines.reduce(function (s, l) { return s + l.amount; }, 0));
    out.invoices.push(inv);
  });
  return out;
}

// ── สร้างค่าของแต่ละแถว Head/Line ───────────────────────────────────────────────────────────
// settings: { docMonth:{m,y}, bookMonth:{m,y}, taxDate:'doc'|'book', seriesVat, seriesMemo, memoAccount, startDocNum }
function buildDetailDTWRows(invoices, tpl, settings) {
  var d = tpl.d, heads = [], lines = [], warnings = [], docNum = settings.startDocNum || 1;
  var docDate = dbMonthEnd(settings.docMonth.m, settings.docMonth.y);
  function email2(po, monthText) {
    var t = d.email2 || "PRTR Group Public Company Limited's outsourcing service fee as follows:\nMonth: X. PO.Y";
    t = t.replace(/Month\s*:\s*[A-Za-z]+\.?\s*\d{4}\.?/, 'Month: ' + monthText + '.');
    if (/PO\.\s*\S*/.test(t)) t = t.replace(/PO\.\s*\S*/, 'PO.' + po); else t += ' PO.' + po;
    return t;
  }
  invoices.forEach(function (inv) {
    var bookM = inv.month || settings.bookMonth || settings.docMonth;       // เดือนของค่าใช้จ่าย
    var taxDate = settings.taxDate === 'book' ? dbMonthEnd(bookM.m, bookM.y) : docDate;
    var mmyy = dbMMYY(bookM), monthText = DB_MONTH_EN[bookM.m - 1] + ' ' + bookM.y;
    var card = d.cards[inv.cardCode];
    if (!card && typeof dmBPFind === 'function') { var bpr = dmBPFind(inv.cardCode); if (bpr) card = d.cards[inv.cardCode] = dbCardFromBP(bpr, tpl); }
    if (!card) { warnings.push('CardCode ' + inv.cardCode + ' ไม่มีในไฟล์ DTW เดือนก่อน และไม่มีในไฟล์ BP — TaxID/ที่อยู่ว่าง กรุณากรอกเอง (ใบ ' + inv.ref + ')'); }
    else if (card.fromBP && !card._warned) { card._warned = true; warnings.push('CardCode ' + inv.cardCode + ' ใช้ข้อมูลจากไฟล์ BP (ยังไม่มีใบเดือนก่อน) — ตรวจ PayToCode / เบอร์โทร / เครดิตเทอม (' + (card.paymentDue || 'ไม่ระบุ') + ')'); }
    var credit = card && card.creditDays != null ? card.creditDays : null;
    if (credit == null) warnings.push('หาเครดิตเทอมของ ' + inv.cardCode + ' จากไฟล์เดือนก่อนไม่ได้ — DocDueDate = DocDate (ใบ ' + inv.ref + ')');
    var due = new Date(docDate.getTime() + (credit || 0) * 864e5);
    [['vat', inv.lines], ['memo', Math.abs(inv.reim) > 0.004 ? [{ account: settings.memoAccount, amount: inv.reim }] : []]].forEach(function (pair) {
      var kind = pair[0], ls = pair[1]; if (!ls.length) return;
      var base = card ? (card[kind] || card.vat || card.memo) : (tpl.head.sampleVals || {});   // ไม่มีข้อมูลลูกค้า -> ใช้แค่ค่าคงที่ ไม่คัดของลูกค้ารายอื่น
      var h = {};
      Object.keys(base).forEach(function (k) { h[k] = base[k]; });
      ['Comments', 'OpeningRemarks'].forEach(function (k) { if (k in h) h[k] = ''; });
      var sumLines = dgRound2(ls.reduce(function (s, l) { return s + l.amount; }, 0));
      h.DocNum = docNum; h.DocDate = dbYmd(docDate); h.DocDueDate = dbYmd(due); h.TaxDate = dbYmd(taxDate);
      h.CardCode = inv.cardCode; if (card) h.CardName = card.name;
      h.NumAtCard = inv.ref; h.Series = kind === 'vat' ? settings.seriesVat : settings.seriesMemo;
      h.DocTotal = kind === 'vat' ? dbRound2(sumLines * 1.07) : sumLines;
      if ('U_Contact' in h) h.U_Contact = inv.contact || '';
      if ('U_Email2' in h) h.U_Email2 = email2(inv.po, monthText);
      if ('U_BookM' in h) h.U_BookM = mmyy;
      if ('U_BookY' in h) h.U_BookY = String(bookM.y);
      heads.push({ kind: kind, inv: inv, vals: h });
      var lineBase = (card && card[kind + 'Line']) || (kind === 'memo' ? d.memoLine : d.vatLine) || {};
      ls.forEach(function (l, i) {
        var v = {};
        Object.keys(lineBase).forEach(function (k) { v[k] = lineBase[k]; });
        v.ParentKey = docNum; v.LineNum = i; v.ItemDescription = mmyy; v.AccountCode = l.account;
        v.Price = l.amount; v.LineTotal = l.amount;
        v.PriceAfterVAT = kind === 'vat' ? dbRound2(l.amount * 1.07) : l.amount;
        if (kind === 'memo' && !(card && card.memoLine) && !d.memoLine) { v.VatGroup = 'ON00'; v.TaxType = 'N'; v.TaxPercentagePerRow = '0.00'; }
        lines.push({ kind: kind, vals: v });
      });
      docNum++;
    });
  });
  return { heads: heads, lines: lines, warnings: warnings };
}

// ── เขียนไฟล์ ──────────────────────────────────────────────────────────────────────────────
function dbFillSheet(part, rows) {
  var model = { pre: part.model.pre, post: part.model.post, rows: part.model.rows.filter(function (r) { return r.rowNum <= 3; }) };
  var sample = part.sample || { attrsRest: '', cellsByCol: {} };
  rows.forEach(function (rv, i) {
    var rn = 4 + i, cells = {};
    part.cols.forEach(function (c) {
      var v = rv.vals[c.field], st = getCellStyleIndex(sample.cellsByCol[c.L]), addr = c.L + rn;
      if (v === '' || v == null) cells[c.L] = buildBlankCell(addr, st);
      else if (DB_NUM_FIELDS[c.field] && typeof v === 'number') cells[c.L] = buildLiteralNumberCell(addr, st, v);
      else cells[c.L] = buildInlineStringCell(addr, st, String(v));
    });
    model.rows.push({ rowNum: rn, attrsRest: sample.attrsRest || '', cellsByCol: cells });
  });
  var xml = serializeSheetRows(model);
  var lastCol = part.cols.length ? part.cols[part.cols.length - 1].L : 'A';
  return updateDimension(xml, 'A', lastCol, Math.max(3, 3 + rows.length));
}

async function writeDetailDTWXlsx(tpl, built) {
  var enc = new TextEncoder(), headPath = tpl.wb.sheets['Head'], linePath = tpl.wb.sheets['Line'];
  var headXml = dbFillSheet(tpl.head, built.heads), lineXml = dbFillSheet(tpl.line, built.lines);
  var files = [];
  var names = Object.keys(tpl.wb.entries);
  for (var i = 0; i < names.length; i++) {
    var n = names[i];
    if (n === headPath) files.push({ name: n, data: enc.encode(headXml) });
    else if (n === linePath) files.push({ name: n, data: enc.encode(lineXml) });
    else files.push({ name: n, data: await decompressEntryBytes(tpl.wb.entries[n], tpl.wb.buf) });
  }
  files = await applyRecalcFixes(files, enc);
  return buildZip(files);
}

// ── Head.txt / Line.txt: tab คั่น, ขึ้นบรรทัด \r\n, encoding cp874, หัว 2 แถว (skill ข้อ 2.4) ─────
var DB_CP874_EXTRA = { 0x20AC: 0x80, 0x2026: 0x85, 0x2018: 0x91, 0x2019: 0x92, 0x201C: 0x93, 0x201D: 0x94, 0x2022: 0x95, 0x2013: 0x96, 0x2014: 0x97, 0x00A0: 0xA0 };
function dbCp874(text, replaced) {
  var out = [];
  for (var i = 0; i < text.length; i++) {
    var ch = text.charAt(i), cp = text.charCodeAt(i);
    if (cp < 0x80) { out.push(cp); continue; }
    if (cp >= 0x0E01 && cp <= 0x0E3A) { out.push(cp - 0x0E01 + 0xA1); continue; }
    if (cp >= 0x0E3F && cp <= 0x0E5B) { out.push(cp - 0x0E3F + 0xDF); continue; }
    if (DB_CP874_EXTRA[cp]) { out.push(DB_CP874_EXTRA[cp]); continue; }
    var a = ch.normalize('NFD').replace(/[̀-ͯ]/g, '');
    if (a.length && /^[\x00-\x7f]+$/.test(a)) { replaced[ch] = a; for (var k = 0; k < a.length; k++) out.push(a.charCodeAt(k)); }
    else { replaced[ch] = '?'; out.push(0x3F); }
  }
  return new Uint8Array(out);
}
function dbTxtValue(v) {
  if (v == null) return '';
  if (typeof v === 'number') return String(dgRound2(v));
  return String(v).replace(/\r?\n/g, '\r\n');   // ไฟล์ txt ที่ SAP รับได้จริงขึ้นบรรทัดในช่อง U_Email2 ด้วย CRLF
}
function buildDTWTxt(part, rows) {
  var replaced = {};
  var lines = part.hdrText.map(function (r) { return r.join('\t'); });
  rows.forEach(function (rv) { lines.push(part.cols.map(function (c) { return dbTxtValue(rv.vals[c.field]); }).join('\t')); });
  var bytes = dbCp874(lines.join('\r\n') + '\r\n', replaced);
  return { bytes: bytes, replaced: replaced, count: rows.length };
}
