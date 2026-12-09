// ══════════════════════════════════════════════════════
//  UI wiring: template upload -> GL_Invoice upload (multi) -> Detail-of-Invoice upload ->
//  option pickers (grouping key / Reference No. / no-VAT income accounts, all real-detected,
//  never hardcoded) -> preview/confirm -> fill -> verify -> optional password lock -> download.
// ══════════════════════════════════════════════════════

var state = {
  templateBuf: null, templateWb: null, templateSst: null,
  lookups: null, // { costIncomeMap, seriesTable, vatCodeTable, paymentGroupMap, customerMap }
  glParsedFiles: [], // [{sourceLabel, colIndexByName, dataRows, headerRowNum}]
  detailAoa: null, detailParsed: null,
  candidateKeyColumns: [],
  groupingKeyCol: null, refNoCol: null,
  mappedRows: null, unmappedRows: null,
  incomeAccountsPresent: [], noVatIncomeAccounts: new Set(),
  invoices: null,
  resultBytes: null
};

function $(id) { return document.getElementById(id); }
function setStatus(el, html, cls) {
  el.className = 'mapping-status show' + (cls ? ' ' + cls : '');
  el.innerHTML = html;
}
function enableSection(id) { $(id).classList.remove('disabled'); }

async function readFileBuf(file) {
  return await file.arrayBuffer();
}

// SheetJS-based aoa reader for arbitrary, messy real-world exports (GL_Invoice/Detail of
// Invoice) -- same technique doi-tools/rename-lock's readDetailOfInvoiceMeta already uses for
// this file family (label/value split cells, Date-typed cells, decoy legend rows).
//
// requiredLabels (optional): when given, every sheet in the workbook is checked for a header row
// containing all these labels, and the (only) matching sheet's aoa is returned -- rather than
// blindly assuming the data lives on the first sheet. Needed for a real NS BLUESCOPE WK file that
// had an extra Pivot Table summary sheet ordered BEFORE the actual GL_Invoice data sheet, which
// made the old always-take-SheetNames[0] logic read the pivot sheet and fail to find any of the
// required columns. Hard-throws if zero or more than one sheet matches -- never guess which one
// is the real data sheet.
function sheetToAoa(buf, requiredLabels) {
  var wb = XLSX.read(buf, { type: 'array', cellDates: true });
  if (!requiredLabels) {
    var ws = wb.Sheets[wb.SheetNames[0]];
    return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  }
  var matches = [];
  wb.SheetNames.forEach(function (name) {
    var aoa = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: null });
    try {
      findHeaderRow(aoa, requiredLabels, 30);
      matches.push({ name: name, aoa: aoa });
    } catch (e) { /* this sheet doesn't have the required header row -- try the next one */ }
  });
  if (matches.length === 0) {
    throw new Error('ไม่พบชีตที่มีคอลัมน์ครบตามที่ต้องการ (ตรวจสอบทั้งหมด ' + wb.SheetNames.length + ' ชีต: ' + wb.SheetNames.join(', ') + '): ' + requiredLabels.join(', '));
  }
  if (matches.length > 1) {
    throw new Error('พบมากกว่า 1 ชีตที่มีคอลัมน์ครบตามที่ต้องการ (' + matches.map(function (m) { return m.name; }).join(', ') + ') กรุณาตรวจสอบไฟล์');
  }
  return matches[0].aoa;
}

// ── Step 1: DTW template ─────────────────────────────────────────────────────────────────────

function wireDropzone(dropEl, inputEl, onFiles, multi) {
  dropEl.addEventListener('click', function () { inputEl.click(); });
  dropEl.addEventListener('dragover', function (e) { e.preventDefault(); dropEl.classList.add('dragover'); });
  dropEl.addEventListener('dragleave', function () { dropEl.classList.remove('dragover'); });
  dropEl.addEventListener('drop', function (e) {
    e.preventDefault(); dropEl.classList.remove('dragover');
    onFiles(multi ? e.dataTransfer.files : [e.dataTransfer.files[0]]);
  });
  inputEl.addEventListener('change', function (e) { onFiles(e.target.files); e.target.value = ''; });
}

wireDropzone($('templateDrop'), $('templateInput'), function (files) { loadTemplate(files[0]); }, false);

async function loadTemplate(file) {
  if (!file) return;
  try {
    setStatus($('templateStatus'), '⏳ กำลังอ่านไฟล์ template...', '');
    var buf = await readFileBuf(file);
    var bp = dmTryRememberBP(buf, file.name);
    if (bp) {   // ไฟล์ BP -> จำไว้ แล้วโหลด template เดิมใหม่ให้ใช้รายชื่อลูกค้าชุดนี้
      await loadTemplateBuf(state.templateBuf || await dmFetchTemplate(), state.templateFileName || '', !!state.templateIsUser, true);
      $('templateStatus').insertAdjacentHTML('afterbegin', '<div>' + bp.note + '</div>');
      return;
    }
    await loadTemplateBuf(buf, file.name, true);
  } catch (err) {
    setStatus($('templateStatus'), '❌ ' + err.message, 'ms-err');
  }
}

// แม่แบบในเว็บ (ไม่มีข้อมูลลูกค้า) โหลดให้อัตโนมัติ -- อัปโหลดไฟล์ DTW เองเมื่อไรก็ใช้ไฟล์นั้นแทน
(async function () {
  try { await dmReady; var b = await dmFetchTemplate(); if (!state.templateWb) await loadTemplateBuf(b, '', false); }
  catch (e) { setStatus($('templateStatus'), '⚠️ โหลดแม่แบบในเว็บไม่ได้ (' + esc(e.message) + ') — กรุณาอัปโหลดไฟล์ DTW เดือนก่อน', 'ms-err'); }
})();

function clearDtwMemory() {
  if (!confirm('ล้างข้อมูลลูกค้าที่จำไว้ในเบราว์เซอร์นี้ (ไฟล์ BP / Project → BP / รายชื่อ OUTSOURCE / ใบล่าสุดของแต่ละลูกค้า และรหัสปลดล็อก)?')) return;
  dmClear(); location.reload();
}

async function loadTemplateBuf(buf, fileName, isUserFile, noRemember) {
  var statusEl = $('templateStatus');
  try {
    var wb = await loadWorkbook(buf);
    var sst = await getSharedStrings(wb);
    var remembered = isUserFile && !noRemember ? await dmRememberFromWorkbook(wb, sst) : null;
    state.templateFileName = fileName;
    var kumueGrid = await readSheetGrid(wb, 'คู่มือ');
    var outsourceGrid = await readSheetGrid(wb, 'OUTSOURCE');
    var costIncomeMap = buildCostIncomeMap(kumueGrid.aoa);
    var seriesTable = buildSeriesTable(kumueGrid.aoa);
    var vatCodeTable = buildVatCodeTable(kumueGrid.aoa);
    var paymentGroupMap = buildPaymentGroupMap(kumueGrid.aoa);
    var customerMap = buildCustomerLookup(outsourceGrid.aoa);
    var outsourceFrom = 'ไฟล์นี้';
    if (dmHasBP()) {           // ไฟล์ BP เป็นข้อมูลหลัก -> ใช้ก่อน แล้วเติมจาก OUTSOURCE ของไฟล์นี้ / ที่จำไว้
      var merged = buildCustomerLookup(dmCustomerAoa());
      customerMap.forEach(function (v, k) { if (!merged.has(k)) merged.set(k, v); });
      if (dmOutsourceAoa()) buildCustomerLookup(dmOutsourceAoa()).forEach(function (v, k) { if (!merged.has(k)) merged.set(k, v); });
      customerMap = merged; outsourceFrom = 'ไฟล์ BP + OUTSOURCE';
    } else if (!customerMap.size && dmOutsourceAoa()) { customerMap = buildCustomerLookup(dmOutsourceAoa()); outsourceFrom = 'ที่จำไว้ในเบราว์เซอร์'; }

    state.templateBuf = buf;
    state.templateWb = wb;
    state.templateSst = sst;
    var prevCustomers = await buildPrevCustomers(wb, sst);
    state.templateIsUser = !!isUserFile;
    state.templateBuf = buf;
    state.lookups = { costIncomeMap: costIncomeMap, seriesTable: seriesTable, vatCodeTable: vatCodeTable, paymentGroupMap: paymentGroupMap, customerMap: customerMap, prevCustomers: prevCustomers };

    setStatus(statusEl, '<div>' + (isUserFile ? '✅ ใช้ไฟล์ <b>' + esc(fileName) + '</b>' : '✅ ใช้แม่แบบในเว็บ (อัปโหลดไฟล์ DTW เดือนก่อนแทนได้ ไม่บังคับ)') +
      ' — ตาราง Cost→Income ' + costIncomeMap.size + ' รายการ, ลูกค้าใน OUTSOURCE ' + customerMap.size + ' ราย (' + outsourceFrom + ')' +
      (prevCustomers.count ? ', ข้อมูลใบล่าสุดของลูกค้า ' + prevCustomers.count + ' ราย (ใช้เมื่อหาใน OUTSOURCE ไม่เจอ)' : '') +
      (remembered && (remembered.outsource || remembered.cards) ? '<br>💾 จำข้อมูลจากไฟล์นี้ไว้ในเบราว์เซอร์แล้ว — ครั้งหน้าไม่ต้องอัปโหลดอีก' : '') +
      '<div style="font-size:12px;color:#666;margin-top:4px">' + esc(dmStatusText()) + ' <a href="#" onclick="clearDtwMemory();return false" style="color:#999">ล้างข้อมูลที่จำไว้</a></div></div>', 'ms-ok');
    enableSection('glSection');
  } catch (err) {
    setStatus(statusEl, '❌ ' + err.message, 'ms-err');
  }
}

// ข้อมูลลูกค้าจากแถวที่กรอกแล้วในชีต Head/Line ของ template (DTW เดือนก่อน) -- ใช้สำรองเมื่อหาใน
// OUTSOURCE ไม่เจอ จับคู่ด้วย ProjectCode ของ Line (หรือ CardName)
async function buildPrevCustomers(wb, sst) {
  var out = { byProject: new Map(), byName: new Map(), count: 0 };
  try {
    if (!wb.sheets['Head'] || !wb.sheets['Line'] || typeof dbReadHL !== 'function') return out;
    var head = dbReadHL(await getSheetXml(wb, 'Head'), sst), line = dbReadHL(await getSheetXml(wb, 'Line'), sst);
    var have = {}; head.data.forEach(function (r) { have[String(r.vals.CardCode || '').trim()] = true; });
    var mem = dmVirtualRows(have);       // ลูกค้าที่ไม่มีในไฟล์นี้ -> ใช้ใบล่าสุดที่จำไว้
    head = { data: head.data.concat(mem.heads) }; line = { data: line.data.concat(mem.lines) };
    var projByDoc = {};
    line.data.forEach(function (r) { var k = String(r.vals.ParentKey); if (r.vals.ProjectCode && !(k in projByDoc)) projByDoc[k] = normText(r.vals.ProjectCode).toUpperCase(); });
    head.data.forEach(function (r) {
      var v = r.vals; if (!normText(v.CardCode)) return;
      var raw = function (x) { return x == null ? '' : String(x).trim(); };   // ที่อยู่ต้องคงช่องว่างตามต้นฉบับ
      var d1 = dbParseYmd(String(v.DocDate)), d2 = dbParseYmd(String(v.DocDueDate));
      var c = {
        code: normText(v.CardCode), name: normText(v.CardName), taxId: normText(v.FederalTaxID), address: raw(v.Address),
        address2: raw(v.U_Address), phone: normText(v.U_Telephone), zip: normText(v.U_KN_ZipCode), paymentGroupCode: normText(v.PaymentGroupCode),
        payToCode: raw(v.PayToCode),
        creditDays: d1 && d2 ? Math.round((d2 - d1) / 86400000) : null
      };
      var pk = projByDoc[String(v.DocNum)];
      if (pk && !out.byProject.has(pk)) out.byProject.set(pk, c);
      var nk = c.name.toUpperCase();
      if (!out.byName.has(nk)) { out.byName.set(nk, c); out.count++; }
    });
  } catch (e) { /* template ไม่มีแถวตัวอย่าง -- ใช้ OUTSOURCE อย่างเดียว */ }
  return out;
}

// ── Step 2: GL_Invoice (multi) ───────────────────────────────────────────────────────────────

wireDropzone($('glDrop'), $('glInput'), function (files) { addGLFiles(files); }, true);

function renderGLFileList() {
  var wrap = $('glFileList');
  wrap.innerHTML = state.glParsedFiles.map(function (pf, i) {
    return '<div class="file-row"><span>📄</span><span class="row-orig">' + esc(pf.sourceLabel) + '</span>' +
      '<button class="row-remove" onclick="removeGLFile(' + i + ')">✕</button></div>';
  }).join('');
}
function removeGLFile(i) {
  state.glParsedFiles.splice(i, 1);
  renderGLFileList();
  refreshKeyColumnPickers();
}

function addGLFiles(files) {
  var statusEl = $('glStatus');
  var errors = [];
  Promise.all(Array.prototype.map.call(files, function (file) {
    return readFileBuf(file).then(function (buf) {
      var aoa = sheetToAoa(buf, GL_REQUIRED_COLUMNS);
      return parseGLInvoiceAoa(aoa, file.name);
    }).catch(function (err) { errors.push(file.name + ': ' + err.message); return null; });
  })).then(function (parsed) {
    parsed.filter(Boolean).forEach(function (pf) { state.glParsedFiles.push(pf); });
    renderGLFileList();
    if (errors.length) setStatus(statusEl, '⚠️ ' + errors.join(' / '), 'ms-warn');
    else setStatus(statusEl, '✅ อัปโหลดแล้ว ' + state.glParsedFiles.length + ' ไฟล์', 'ms-ok');
    if (state.glParsedFiles.length) {
      enableSection('detailSection');
      refreshKeyColumnPickers();
    }
  });
}

function refreshKeyColumnPickers() {
  if (!state.glParsedFiles.length) { $('optionsSection').classList.add('disabled'); return; }
  var candidates;
  try {
    candidates = detectCandidateKeyColumns(state.glParsedFiles);
  } catch (e) { setStatus($('glStatus'), '❌ ' + e.message, 'ms-err'); return; }
  state.candidateKeyColumns = candidates;
  renderRadioChips('groupingKeyList', 'groupingKey', candidates, function (val) {
    state.groupingKeyCol = val;
    onKeyColumnsChanged();
  });
  renderRadioChips('refNoList', 'refNoCol', candidates.concat([REF_NO_PERIOD_MMYY]), function (val) {
    state.refNoCol = val;
    onKeyColumnsChanged();
  });
  enableSection('optionsSection');
}

function renderRadioChips(containerId, name, options, onChange) {
  var el = $(containerId);
  if (!options.length) { el.innerHTML = '<span style="color:var(--prtr-error-text);font-size:12px">ไม่พบคอลัมน์ที่ใช้เป็นตัวเลือกได้ในไฟล์ GL_Invoice ที่อัปโหลด</span>'; return; }
  el.innerHTML = options.map(function (opt, i) {
    return '<label class="an-col-chip"><input type="radio" name="' + name + '" value="' + esc(opt) + '"' + (i === 0 ? ' checked' : '') + '> ' + esc(opt) + '</label>';
  }).join('');
  Array.prototype.forEach.call(el.querySelectorAll('input'), function (input) {
    input.addEventListener('change', function () { if (input.checked) onChange(input.value); });
  });
  if (options.length) onChange(options[0]);
}

function onKeyColumnsChanged() {
  if (!state.groupingKeyCol || !state.refNoCol) return;
  try {
    var merged = mergeGLInvoiceFiles(state.glParsedFiles);
    var expense = filterExpenseRows(merged);
    var result = mapCostToIncome(expense, state.lookups.costIncomeMap);
    state.mappedRows = result.mapped;
    state.unmappedRows = result.unmapped;
    var accounts = new Map();
    result.mapped.forEach(function (e) {
      var cur = accounts.get(e.incomeAccount) || { incomeAccount: e.incomeAccount, incomeName: e.incomeName, amount: 0 };
      cur.amount += signedAmount(e.row);
      accounts.set(e.incomeAccount, cur);
    });
    state.incomeAccountsPresent = Array.from(accounts.values()).sort(function (a, b) { return b.amount - a.amount; });
    renderNoVatChecklist();
    enableSection('previewSection');
    var mainHint = document.getElementById('mainEmptyHint');
    if (mainHint) mainHint.style.display = 'none';
  } catch (e) {
    setStatus($('glStatus'), '❌ ' + e.message, 'ms-err');
  }
}

function renderNoVatChecklist() {
  var wrap = $('noVatWrap'), list = $('noVatList');
  if (!state.incomeAccountsPresent.length) { wrap.style.display = 'none'; return; }
  wrap.style.display = '';
  list.innerHTML = state.incomeAccountsPresent.map(function (a) {
    var checked = state.noVatIncomeAccounts.has(a.incomeAccount) ? ' checked' : '';
    return '<label class="an-col-chip"><input type="checkbox" value="' + esc(a.incomeAccount) + '"' + checked + ' onchange="toggleNoVatAccount(this)"> ' +
      esc(a.incomeAccount) + ' ' + esc(a.incomeName) + ' (' + a.amount.toLocaleString('en-US', { maximumFractionDigits: 2 }) + ')</label>';
  }).join('');
}
function toggleNoVatAccount(input) {
  if (input.checked) state.noVatIncomeAccounts.add(input.value);
  else state.noVatIncomeAccounts.delete(input.value);
}

// ── Step 3: Detail of Invoice ─────────────────────────────────────────────────────────────────

wireDropzone($('detailDrop'), $('detailInput'), function (files) { loadDetails(files); }, true);

// Several Detail of Invoice files can be used together (e.g. one per cost center). Dropping more
// files ADDS them (a file with the same name replaces the earlier one); every file's rows are
// combined into one ground truth by mergeDetailOfInvoices (same Alternate ID -> totals summed).
state.detailFiles = [];

async function loadDetails(fileList) {
  var files = Array.prototype.filter.call(fileList || [], function (f) { return f && /\.xlsx$/i.test(f.name); });
  if (!files.length) return;
  setStatus($('detailStatus'), '⏳ กำลังอ่านไฟล์...', '');
  for (var i = 0; i < files.length; i++) {
    var f = files[i], entry = { name: f.name, parsed: null, error: null };
    try { entry.parsed = parseDetailOfInvoice(sheetToAoa(await readFileBuf(f))); }
    catch (err) { entry.error = err.message; }
    state.detailFiles = state.detailFiles.filter(function (x) { return x.name !== f.name; });
    state.detailFiles.push(entry);
  }
  refreshDetailState();
}

function removeDetailFile(i) {
  state.detailFiles.splice(i, 1);
  refreshDetailState();
}

function refreshDetailState() {
  var statusEl = $('detailStatus');
  var ok = state.detailFiles.filter(function (x) { return x.parsed; });
  state.detailAoa = null;
  state.detailParsed = ok.length ? mergeDetailOfInvoices(ok.map(function (x) { return x.parsed; })) : null;
  if (!state.detailFiles.length) { statusEl.className = 'mapping-status'; statusEl.innerHTML = ''; return; }
  var dup = 0;
  if (state.detailParsed) state.detailParsed.byAltId.forEach(function (v) { if (v.rows > 1) dup++; });
  var list = state.detailFiles.map(function (x, i) {
    var info = x.parsed
      ? 'พนักงาน ' + x.parsed.byAltId.size + ' ราย' + (x.parsed.hasTotalColumn ? '' : ' (ไม่พบคอลัมน์ยอดรวมต่อคน)')
      : '❌ ' + esc(x.error);
    return '<div style="display:flex;gap:8px;align-items:center;margin-top:4px">' +
      '<span style="flex:1;min-width:0;overflow-wrap:anywhere">' + (i + 1) + '. ' + esc(x.name) + ' — ' + info + '</span>' +
      '<button type="button" onclick="removeDetailFile(' + i + ')" title="เอาไฟล์นี้ออก" style="border:0;background:none;color:var(--prtr-error-text);cursor:pointer;font-size:14px">✕</button></div>';
  }).join('');
  var head, cls;
  if (!state.detailParsed) {
    head = '❌ อ่านไฟล์ไม่สำเร็จ — ยังสามารถทำงานต่อได้โดยข้ามการเช็ค Pending/reconcile'; cls = 'ms-warn';
  } else {
    head = '✅ ใช้ ' + ok.length + ' ไฟล์ รวมพนักงาน ' + state.detailParsed.byAltId.size + ' ราย' +
      (dup ? ' (มี ' + dup + ' รายที่อยู่หลายแถว รวมยอดให้แล้ว)' : '');
    if (!state.detailParsed.hasTotalColumn) head += ' — บางไฟล์ไม่มีคอลัมน์ยอดรวมต่อคน จะเช็คได้แค่สถานะ Pending ไม่เช็คยอด reconcile';
    cls = ok.length === state.detailFiles.length && state.detailParsed.hasTotalColumn ? 'ms-ok' : 'ms-warn';
  }
  setStatus(statusEl, '<div style="width:100%">' + head + list + '</div>', cls);
}

// ── Step 5: preview ───────────────────────────────────────────────────────────────────────────

$('btnPreview').addEventListener('click', function () {
  if (!state.mappedRows) { alert('กรุณาอัปโหลดและเลือกตัวเลือกให้ครบก่อน'); return; }
  try {
    state.invoices = buildInvoiceGroups(state.mappedRows, state.groupingKeyCol, state.refNoCol, state.noVatIncomeAccounts);
    if (!$('docDateInput').value) {   // ค่าเริ่มต้น: วันสิ้นเดือนของงวดล่าสุด
      var last = null;
      state.invoices.forEach(function (inv) { try { var pp = parsePeriod(inv.period); var k = pp.year * 12 + pp.month; if (!last || k > last.k) last = { k: k, y: pp.year, m: pp.month }; } catch (e) {} });
      if (last) $('docDateInput').value = last.y + '-' + pad2(last.m) + '-' + pad2(lastDayOfMonth(last.y, last.m));
    }
    renderPreview();
    var emptyKey = state.mappedRows.filter(function (e) { return !normText(e.row.get(state.groupingKeyCol)); });
    if (emptyKey.length) {
      var amt = emptyKey.reduce(function (s, e) { return s + signedAmount(e.row); }, 0);
      var who = Array.from(new Set(emptyKey.map(function (e) { return normText(e.row.get('Alternate ID')) || normText(e.row.get('NAME')); }).filter(Boolean)));
      $('previewBody').insertAdjacentHTML('afterbegin', '<div class="warn-box err">⚠️ มี ' + emptyKey.length + ' บรรทัด (ยอดรวม ' + amt.toLocaleString('en-US', { maximumFractionDigits: 2 }) +
        ') ที่คอลัมน์ "' + esc(state.groupingKeyCol) + '" ว่าง จึงไม่ได้ออกใบ' + (who.length ? ': ' + esc(who.slice(0, 15).join(', ')) + (who.length > 15 ? ' ...' : '') : '') + '</div>');
    }
    enableSection('runSection');
    $('btnRun').disabled = false;
  } catch (e) {
    $('previewBody').innerHTML = '<div class="warn-box err">❌ ' + esc(e.message) + '</div>';
  }
});

// Preview table sort: click a column header to sort by it (asc), click again to reverse.
// Sorts state.invoices IN PLACE (not just the displayed copy) -- fillHeadLine (step 6) writes
// Head/Line rows in exactly this array's order and numbers DocNum/LineNum sequentially from it,
// so the sort the user sees in the preview is the same order the actual output file ends up in.
var PREVIEW_SORT_COLUMNS = {
  key: { label: 'Key', type: 'text', get: function (i) { return i.groupKey; } },
  refNo: { label: 'Ref No.', type: 'text', get: function (i) { return i.refNo; } },
  name: { label: 'ชื่อ', type: 'text', get: function (i) { return i.name; } },
  type: { label: 'ประเภท', type: 'text', get: function (i) { return i.isNoVat ? 'ไม่มี Vat' : 'มี Vat'; } },
  amount: { label: 'ยอดก่อน Vat', type: 'num', get: function (i) { return i.totalBeforeVat; } }
};
state.previewSort = { col: null, dir: 1 };

function setPreviewSort(col) {
  if (state.previewSort.col === col) state.previewSort.dir *= -1;
  else { state.previewSort.col = col; state.previewSort.dir = 1; }
  var sortCol = PREVIEW_SORT_COLUMNS[col];
  var dir = state.previewSort.dir;
  state.invoices.sort(function (a, b) {
    var va = sortCol.get(a), vb = sortCol.get(b);
    var cmp = sortCol.type === 'num' ? (va - vb) : String(va).localeCompare(String(vb), 'th');
    return cmp * dir;
  });
  renderPreview();
}

function renderPreview() {
  var body = $('previewBody');
  var invoices = state.invoices;
  var totalVat = invoices.filter(function (i) { return !i.isNoVat; }).reduce(function (s, i) { return s + i.totalBeforeVat; }, 0);
  var totalNoVat = invoices.filter(function (i) { return i.isNoVat; }).reduce(function (s, i) { return s + i.totalBeforeVat; }, 0);
  var grandTotal = totalVat + totalNoVat;

  var html = '<div class="stat-row">' +
    '<div class="stat-card"><b>' + invoices.length + '</b>จำนวน invoice</div>' +
    '<div class="stat-card"><b>' + totalVat.toLocaleString('en-US', { maximumFractionDigits: 2 }) + '</b>ยอดก่อน Vat (VAT invoices)</div>' +
    '<div class="stat-card"><b>' + totalNoVat.toLocaleString('en-US', { maximumFractionDigits: 2 }) + '</b>ยอดก่อน Vat (no-VAT invoices)</div>' +
    '<div class="stat-card"><b>' + grandTotal.toLocaleString('en-US', { maximumFractionDigits: 2 }) + '</b>ยอดรวมทั้งหมด (VAT + no-VAT)</div>' +
    (state.unmappedRows && state.unmappedRows.length ? '<div class="stat-card"><b>' + state.unmappedRows.length + '</b>แถวที่ไม่พบใน Cost→Income (ตัดออกแล้ว)</div>' : '') +
    '</div>';

  if (state.detailParsed) {
    var pending = findPossiblyPending(invoices, state.detailParsed, state.groupingKeyCol);
    if (pending.length) {
      html += '<div class="warn-box">⚠️ พบ ' + pending.length + ' invoice ที่ไม่พบ "' + esc(state.groupingKeyCol) + '" ในไฟล์ Detail of Invoice เลย (อาจเป็น Pending) — กรุณาตรวจสอบก่อนกรอกไฟล์จริง: ' +
        pending.slice(0, 20).map(function (i) { return esc(i.groupKey); }).join(', ') + (pending.length > 20 ? ' ...' : '') + '</div>';
    }
  } else {
    html += '<div class="warn-box">⚠️ ไม่มีข้อมูล Detail of Invoice สำหรับเช็ค Pending/reconcile — ระบบจะกรอกทุก invoice ที่คำนวณได้โดยไม่ตัดใครออก</div>';
  }

  html += '<table class="preview-table"><thead><tr>' +
    Object.keys(PREVIEW_SORT_COLUMNS).map(function (key) {
      var col = PREVIEW_SORT_COLUMNS[key];
      var arrow = state.previewSort.col === key ? (state.previewSort.dir === 1 ? ' ▲' : ' ▼') : '';
      return '<th class="sortable' + (col.type === 'num' ? ' num' : '') + '" onclick="setPreviewSort(\'' + key + '\')">' + col.label + arrow + '</th>';
    }).join('') +
    '</tr></thead><tbody>';
  invoices.forEach(function (inv) {
    html += '<tr><td>' + esc(inv.groupKey) + '</td><td>' + esc(inv.refNo) + '</td><td>' + esc(inv.name) + '</td><td>' +
      (inv.isNoVat ? 'ไม่มี Vat' : 'มี Vat') + '</td><td class="num">' + inv.totalBeforeVat.toLocaleString('en-US', { maximumFractionDigits: 2 }) + '</td></tr>';
  });
  html += '</tbody></table>';
  body.innerHTML = html;
}

// ── Step 6: run + verify + download ─────────────────────────────────────────────────────────────

$('pwEye').addEventListener('click', function () {
  var input = $('pwInput');
  input.type = input.type === 'password' ? 'text' : 'password';
});

$('btnRun').addEventListener('click', async function () {
  var msgEl = $('statusMsg');
  $('btnRun').disabled = true;
  try {
    msgEl.textContent = '⏳ กำลังกรอกไฟล์...';
    var headPath = state.templateWb.sheets['Head'];
    var linePath = state.templateWb.sheets['Line'];
    var headXmlOrig = await getSheetXml(state.templateWb, 'Head');
    var lineXmlOrig = await getSheetXml(state.templateWb, 'Line');

    var dd = $('docDateInput').value;   // yyyy-mm-dd
    var cm = document.querySelector('input[name="contactMode"]:checked');
    state.lookups.opts = { docDate: dd ? dd.replace(/-/g, '') : '', contactMode: cm ? cm.value : 'blank' };
    var result = fillHeadLine(headXmlOrig, lineXmlOrig, state.invoices, state.lookups, state.templateSst);

    var headCheck = verifyWrites(result.headXml, result.headWrites);
    var lineCheck = verifyWrites(result.lineXml, result.lineWrites);
    if (!headCheck.ok || !lineCheck.ok) {
      msgEl.innerHTML = '<div class="warn-box err">❌ ตรวจสอบพบข้อผิดพลาดก่อนสร้างไฟล์ — ไม่สร้างไฟล์ให้ กรุณาแจ้งผู้ดูแล<br>' +
        JSON.stringify(headCheck.mismatches.concat(lineCheck.mismatches)).slice(0, 500) + '</div>';
      $('btnRun').disabled = false;
      return;
    }

    var enc = new TextEncoder();
    var zipFiles = [];
    var names = Object.keys(state.templateWb.entries);
    for (var i = 0; i < names.length; i++) {
      var name = names[i];
      var entry = state.templateWb.entries[name];
      if (name === headPath) { zipFiles.push({ name: name, data: enc.encode(result.headXml) }); continue; }
      if (name === linePath) { zipFiles.push({ name: name, data: enc.encode(result.lineXml) }); continue; }
      var bytes = await decompressEntryBytes(entry, state.templateBuf);
      zipFiles.push({ name: name, data: bytes });
    }
    zipFiles = await applyRecalcFixes(zipFiles, enc);
    var zipBytes = buildZip(zipFiles);

    var finalBytes = zipBytes;
    var pw = $('pwInput').value;
    if (pw) {
      msgEl.textContent = '⏳ กำลังล็อกรหัสผ่าน...';
      var wbPop = await XlsxPopulate.fromDataAsync(zipBytes);
      var blob = await wbPop.outputAsync({ password: pw });
      finalBytes = new Uint8Array(await blob.arrayBuffer());
    }

    state.resultBytes = finalBytes;
    var dlBlob = new Blob([finalBytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    var dlUrl = URL.createObjectURL(dlBlob);
    var dlBtn = $('btnDownload');
    dlBtn.href = dlUrl;
    dlBtn.download = 'DTW_filled_' + Date.now() + '.xlsx';
    dlBtn.classList.add('show');

    // Head.txt / Line.txt (tab คั่น, cp874) จากแถวที่เพิ่งกรอก — เหมือนโหมด Detail
    try {
      var hPart = dbReadHL(result.headXml, state.templateSst), lPart = dbReadHL(result.lineXml, state.templateSst);
      var ht = buildDTWTxt(hPart, hPart.data), lt = buildDTWTxt(lPart, lPart.data);
      ['txtHead', 'txtLine'].forEach(function (id) { var o = $(id); if (o) o.remove(); });
      [['txtHead', ht, 'Head.txt'], ['txtLine', lt, 'Line.txt']].forEach(function (x) {
        var a = document.createElement('a'); a.id = x[0]; a.className = 'btn-dl show'; a.textContent = '⬇ ' + x[2];
        a.href = URL.createObjectURL(new Blob([x[1].bytes])); a.download = x[2]; dlBtn.parentNode.appendChild(a);
      });
      var rk = Object.keys(Object.assign({}, ht.replaced, lt.replaced));
      if (rk.length) result.warnings.push('Head.txt/Line.txt: ตัวอักษรที่ cp874 ไม่รองรับ ถอดเป็น ASCII แล้ว: ' + rk.join(' '));
    } catch (txtErr) { result.warnings.push('สร้าง Head.txt / Line.txt ไม่ได้: ' + txtErr.message); }

    var warnHtml = result.warnings.length
      ? '<div class="warn-box">⚠️ มีจุดที่ควรตรวจสอบก่อนใช้ไฟล์จริง (' + result.warnings.length + ' รายการ):<br>' + result.warnings.map(esc).join('<br>') + '</div>'
      : '';
    msgEl.innerHTML = '<div class="warn-box" style="background:var(--prtr-success-bg);border-color:var(--prtr-success);color:var(--prtr-success-text)">✅ กรอกไฟล์สำเร็จ ตรวจสอบความถูกต้องแล้ว (verifyWrites ผ่านทุกจุด)</div>' + warnHtml;
  } catch (err) {
    msgEl.innerHTML = '<div class="warn-box err">❌ ' + esc(err.message) + '</div>';
  } finally {
    $('btnRun').disabled = false;
  }
});

function esc(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}
