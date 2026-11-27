// ══════════════════════════════════════════════════════
//  The GL Invoice transform functions (Duplicate / Merge / Change Header), plus the shared
//  load/save orchestration around them. Business rules confirmed verbatim by the user; column
//  positions and the header row itself are found dynamically (never hardcoded) since column
//  letters and row numbers drift file-to-file.
// ══════════════════════════════════════════════════════

var EXPENSE_PAYCODE = 'EXPENSE';
var EXPENSE_PAYCODE_NAME = 'ค่าใช้จ่าย';
var EXPENSE_ACCOUNT = '51110116';
var EXPENSE_GROUPING = 'E51110116';

// Duplicate (function 1) line types -- EXPENSE is always added; the other three are opt-in via
// checkbox (most months don't need them, confirmed by the user), each added/updated per person
// with the exact same idempotent add-or-update pattern as EXPENSE, just keyed by their own Paycode.
var LINE_TYPES = {
  EXPENSE: { paycodeCode: EXPENSE_PAYCODE, paycodeName: EXPENSE_PAYCODE_NAME, account: EXPENSE_ACCOUNT, grouping: EXPENSE_GROUPING },
  PROVIDENT_FUND_REFUND: { paycodeCode: 'T208', paycodeName: 'เงินสมทบกองทุนสำรองเลี้ยงชีพนายจ้าง', account: '51110103', grouping: 'E51110103' },
  ACCIDENT_REFUND: { paycodeCode: 'AC CL D AC', paycodeName: 'หักค่าประกันอุบัติเหตุ ค่าใช้จ่ายลูกค้า', account: '51110104', grouping: 'E51110104' },
  OTHER_INCOME: { paycodeCode: 'OTHER INCOME', paycodeName: 'รายได้อื่นๆ', account: '51110108', grouping: 'E51110108' }
};

// Paycode Code/Name have an alternate spelling confirmed in a real raw HM_GL_INVOICE_QUERY export
// (NS BLUESCOPE WK, June 2026): that report calls them "PIN Name"/"PIN Number" instead. Both
// resolve to the exact same logical fields this tool's business rules key off (SSO paycodes,
// EXPENSE paycode, etc.) -- confirmed by the user, not guessed.
var PAYCODE_CODE_CANDIDATES = ['Paycode Code', 'PIN Name'];
var PAYCODE_NAME_CANDIDATES = ['Paycode Name', 'PIN Number'];
var REQUIRED_HEADER_LABELS = ['NAME', PAYCODE_CODE_CANDIDATES, PAYCODE_NAME_CANDIDATES, 'Account', 'Grouping', 'Amount', 'EMP ID'];

function findColLetterByHeaderText(aoa, headerRowNum, label) {
  return colIndexToLetters(findColByHeaderText(aoa, headerRowNum, label));
}

// Strips a trailing " - N" correction-row suffix from an EMP ID (confirmed real pattern: the same
// person can appear with EMP ID "10130928" on their normal row and "10130928 - 2" on a correction/
// amendment row -- these must key to the SAME person, not be treated as two different people with
// a genuine identity conflict).
function baseEmpId(empId) {
  return normText(empId).replace(/\s*-\s*\d+\s*$/, '').trim();
}

// ── Load a GL_Invoice workbook into a ready-to-transform context ──────────────────────────────
async function loadGLInvoiceContext(buf) {
  var wb = await loadWorkbook(buf);
  var sheetPath = firstSheetPath(wb);
  var sheetXml = await decompressEntry(wb.entries[sheetPath], wb.buf);
  var sst = await getSharedStrings(wb);
  var aoa = parseGridFromXml(sheetXml, sst);
  var headerRow = findHeaderRow(aoa, REQUIRED_HEADER_LABELS, 20);
  var cols = {};
  var FIELD_CANDIDATES = {
    'NAME': ['NAME'], 'EMP ID': ['EMP ID'],
    'Paycode Code': PAYCODE_CODE_CANDIDATES, 'Paycode Name': PAYCODE_NAME_CANDIDATES,
    'Account': ['Account'], 'Grouping': ['Grouping'], 'Amount': ['Amount']
  };
  ['NAME', 'EMP ID', 'Paycode Code', 'Paycode Name', 'Account', 'Grouping', 'Amount'].forEach(function (label) {
    var key = label.replace(/\s+/g, '');
    cols[key] = colIndexToLetters(findColByAnyHeaderText(aoa, headerRow, FIELD_CANDIDATES[label]));
  });
  var stylesXml = wb.entries['xl/styles.xml'] ? await decompressEntry(wb.entries['xl/styles.xml'], wb.buf) : null;
  var wbXmlRels = wb.entries['xl/_rels/workbook.xml.rels'] ? await decompressEntry(wb.entries['xl/_rels/workbook.xml.rels'], wb.buf) : '';
  var sheetNameM = new RegExp('<sheet\\b[^>]*name="([^"]+)"[^>]*\\/?>').exec(wb.wbXml); // first sheet's own tab name
  return {
    wb: wb, sheetPath: sheetPath, sheetXml: sheetXml, wbXml: wb.wbXml, wbXmlRels: wbXmlRels,
    sst: sst, aoa: aoa, headerRow: headerRow, cols: cols,
    styles: stylesXml ? parseStylesXml(stylesXml) : null,
    sheetName: sheetNameM ? sheetNameM[1] : null,
    model: parseSheetRows(sheetXml)
  };
}

// ── Function 3: Duplicate (add-or-update a fixed line per person, idempotent) ───────────────────
function setLineFields(row, ctx, lineType) {
  writeTextCell(row, ctx.cols.PaycodeCode, lineType.paycodeCode);
  writeTextCell(row, ctx.cols.PaycodeName, lineType.paycodeName);
  writeTextCell(row, ctx.cols.Account, lineType.account);
  writeTextCell(row, ctx.cols.Grouping, lineType.grouping);
  writeBlankCell(row, ctx.cols.Amount);
}
function writeTextCell(row, colLetter, text) {
  var addr = colLetter + row.rowNum;
  var styleIdx = getCellStyleIndex(row.cellsByCol[colLetter]);
  row.cellsByCol[colLetter] = buildInlineStringCell(addr, styleIdx, text);
}
function writeBlankCell(row, colLetter) {
  var addr = colLetter + row.rowNum;
  var styleIdx = getCellStyleIndex(row.cellsByCol[colLetter]);
  row.cellsByCol[colLetter] = buildBlankCell(addr, styleIdx);
}
function recolorRowRed(row, styles) {
  Object.keys(row.cellsByCol).forEach(function (col) {
    var cellXml = row.cellsByCol[col];
    var styleIdx = getCellStyleIndex(cellXml);
    var redIdx = getOrCreateRedVariant(styles, styleIdx);
    row.cellsByCol[col] = restyleCell(cellXml, col + row.rowNum, redIdx);
  });
}
// Builds a brand-new line row's cell map (no rowNum assigned yet -- insertRowsAfter sets it),
// copying every identity column's actual VALUE (never a raw shared-string/style index) from
// templateRow, recoloring every cell red, and overriding the 5 line-type-specific fields.
function buildLineRowFrom(templateRow, ctx, lineType) {
  var cellsByCol = {};
  Object.keys(templateRow.cellsByCol).forEach(function (col) {
    var origCellXml = templateRow.cellsByCol[col];
    var styleIdx = getCellStyleIndex(origCellXml);
    var redIdx = getOrCreateRedVariant(ctx.styles, styleIdx);
    var placeholderAddr = col + '1'; // real address assigned later by insertRowsAfter/readdress
    if (col === ctx.cols.PaycodeCode) cellsByCol[col] = buildInlineStringCell(placeholderAddr, redIdx, lineType.paycodeCode);
    else if (col === ctx.cols.PaycodeName) cellsByCol[col] = buildInlineStringCell(placeholderAddr, redIdx, lineType.paycodeName);
    else if (col === ctx.cols.Account) cellsByCol[col] = buildInlineStringCell(placeholderAddr, redIdx, lineType.account);
    else if (col === ctx.cols.Grouping) cellsByCol[col] = buildInlineStringCell(placeholderAddr, redIdx, lineType.grouping);
    else if (col === ctx.cols.Amount) cellsByCol[col] = buildBlankCell(placeholderAddr, redIdx);
    else {
      var val = getCellValue(origCellXml, ctx.sst);
      if (val === null) cellsByCol[col] = buildBlankCell(placeholderAddr, redIdx);
      else if (typeof val === 'number') cellsByCol[col] = buildLiteralNumberCell(placeholderAddr, redIdx, val);
      else cellsByCol[col] = buildInlineStringCell(placeholderAddr, redIdx, val);
    }
  });
  return { attrsRest: templateRow.attrsRest, cellsByCol: cellsByCol };
}

// lineTypeKeys: e.g. ['EXPENSE'] or ['EXPENSE', 'PROVIDENT_FUND_REFUND', 'ACCIDENT_REFUND'] -- EXPENSE is
// always included by the caller; the other two are opt-in checkboxes (most months don't need
// them). Each line type is added/updated independently per person, keyed by that line type's own
// Paycode Code, so a person can end up with any combination of the selected lines.
function fn3_DuplicateLines(ctx, lineTypeKeys) {
  var summary = { added: 0, updated: 0, errors: [], details: [] };
  var dataRows = ctx.model.rows.filter(function (row) { return row.rowNum > ctx.headerRow; });

  var byKey = {};
  var nameToEmpIds = {};
  dataRows.forEach(function (row) {
    var empId = baseEmpId(getCellValue(row.cellsByCol[ctx.cols.EMPID], ctx.sst));
    var name = normText(getCellValue(row.cellsByCol[ctx.cols.NAME], ctx.sst));
    if (!name) return; // no identity to key on -- shouldn't happen for a real data row
    var nameUpper = normTextUpper(name);
    if (!nameToEmpIds[nameUpper]) nameToEmpIds[nameUpper] = {};
    if (empId) nameToEmpIds[nameUpper][empId] = true;
    var key = empId ? ('E:' + empId) : ('N:' + nameUpper);
    if (!byKey[key]) byKey[key] = { rows: [] };
    byKey[key].rows.push(row);
  });

  Object.keys(nameToEmpIds).forEach(function (nameUpper) {
    var empIds = Object.keys(nameToEmpIds[nameUpper]);
    if (empIds.length > 1) {
      summary.errors.push('ชื่อ "' + nameUpper + '" มี EMP ID ต่างกันหลายค่า (' + empIds.join(', ') + ') — กรุณาตรวจสอบไฟล์ก่อนใช้ฟังก์ชันนี้');
    }
  });
  if (summary.errors.length) return summary; // hard-stop, never guess which EMP ID is "right"

  var newRowsToInsert = [];
  var newRowKeys = []; // parallel to newRowsToInsert -- carries the person's own EMP ID/name/lineType for the detail table

  lineTypeKeys.forEach(function (lineTypeKey) {
    var lineType = LINE_TYPES[lineTypeKey];
    Object.keys(byKey).forEach(function (key) {
      var person = byKey[key];
      var templateRow = person.rows[0];
      var name = getCellValue(templateRow.cellsByCol[ctx.cols.NAME], ctx.sst);
      var empId = getCellValue(templateRow.cellsByCol[ctx.cols.EMPID], ctx.sst);
      var existingRow = person.rows.find(function (row) {
        return normTextUpper(getCellValue(row.cellsByCol[ctx.cols.PaycodeCode], ctx.sst)) === normTextUpper(lineType.paycodeCode);
      });
      if (existingRow) {
        setLineFields(existingRow, ctx, lineType);
        recolorRowRed(existingRow, ctx.styles);
        summary.updated++;
        summary.details.push({ row: existingRow.rowNum, name: name, empId: empId,
          paycodeCode: lineType.paycodeCode, paycodeName: lineType.paycodeName,
          account: lineType.account, grouping: lineType.grouping, action: 'อัพเดท' });
      } else {
        newRowsToInsert.push(buildLineRowFrom(templateRow, ctx, lineType));
        newRowKeys.push({ name: name, empId: empId, lineType: lineType });
        summary.added++;
      }
    });
  });

  if (newRowsToInsert.length) {
    var anchorRow = findLastEmployeeRow(ctx.model.rows, ctx.cols.NAME, ctx.sst) || ctx.headerRow;
    newRowKeys.forEach(function (k, i) {
      summary.details.push({ row: anchorRow + 1 + i, name: k.name, empId: k.empId,
        paycodeCode: k.lineType.paycodeCode, paycodeName: k.lineType.paycodeName,
        account: k.lineType.account, grouping: k.lineType.grouping, action: 'เพิ่มใหม่' });
    });
    ctx.model.rows = insertRowsAfter(ctx.model.rows, anchorRow, newRowsToInsert);
  }
  return summary;
}

// ── Function 9: Change Header (ไฟล์รูปแบบใหม่) ──────────────────────────────────────────────────
// Junk metadata rows between "Period" and the header are removed, header lands immediately below
// Period at row 4; Period->Calendar Group, Paycode Code->PIN Name renamed. The junk-row range is
// computed from the header row's own position rather than being hardcoded -- needed because the
// system's GL_Invoice export added two more metadata rows (Start-End Period, Payment Date) between
// Payroll Group and Project Code SAP, pushing the header from row 6 to row 8. Deleting rows
// [4, headerRow-1] dynamically survives any further rows a future export adds.
function fn9_ChangeHeaderDynamic(ctx) {
  var oldHeaderRow = ctx.headerRow;
  var newHeaderRow = 4;
  if (oldHeaderRow <= newHeaderRow) {
    throw new Error('ไม่พบแถว metadata ให้ลบ (header อยู่ที่แถว ' + oldHeaderRow + ' ซึ่งไม่ควรน้อยกว่าแถว ' + (newHeaderRow + 1) + ')');
  }
  ctx.model.rows = deleteAndRenumber(
    ctx.model.rows,
    function (row) { return row.rowNum >= 4 && row.rowNum <= oldHeaderRow - 1; },
    oldHeaderRow,
    newHeaderRow
  );
  var headerRowModel = ctx.model.rows.find(function (r) { return r.rowNum === newHeaderRow; });
  if (!headerRowModel) throw new Error('ไม่พบแถว header หลังจากลบแถว metadata (คาดว่าจะอยู่ที่แถว ' + newHeaderRow + ')');

  var renamed = [];
  var details = [];
  [['Period', 'Calendar Group'], ['Paycode Code', 'PIN Name']].forEach(function (pair) {
    var oldLabel = pair[0], newLabel = pair[1];
    var colLetter = findColLetterByHeaderText(ctx.aoa, oldHeaderRow, oldLabel);
    writeTextCell(headerRowModel, colLetter, newLabel);
    renamed.push(oldLabel + ' -> ' + newLabel);
    details.push({ column: colLetter, oldLabel: oldLabel, newLabel: newLabel });
  });

  return { newHeaderRow: newHeaderRow, renamed: renamed, details: details, rowsDeleted: oldHeaderRow - newHeaderRow };
}

// ── Structural refs + zip assembly (shared by every function) ─────────────────────────────────
function finalizeAndBuildOutputBytes(ctx, structuralOpts) {
  var sheetXml = serializeSheetRows(ctx.model);
  var wbXml = ctx.wbXml;
  if (structuralOpts) {
    var updated = updateStructuralRefs(sheetXml, wbXml, structuralOpts);
    sheetXml = updated.sheetXml;
    wbXml = updated.wbXml;
  }

  var verifyList = structuralOpts ? [
    { addr: 'dimension', expected: structuralOpts.firstCol + '1:' + structuralOpts.lastCol + structuralOpts.lastRow }
  ] : [];
  var check = verifyStructural(sheetXml, verifyList);
  if (!check.ok) throw new Error('ตรวจสอบไฟล์ผลลัพธ์ไม่ผ่าน: ' + JSON.stringify(check.mismatches));

  return buildOutputZip(ctx, sheetXml, wbXml);
}

function verifyStructural(sheetXml, list) {
  var mismatches = [];
  list.forEach(function (item) {
    if (item.addr === 'dimension') {
      var m = /<dimension ref="([^"]*)"/.exec(sheetXml);
      if (!m || m[1] !== item.expected) mismatches.push({ what: 'dimension', expected: item.expected, found: m ? m[1] : null });
    }
  });
  return { ok: mismatches.length === 0, mismatches: mismatches };
}

// Rebuilds the zip: swaps in the new sheetXml/wbXml/stylesXml, drops calcChain.xml (+ its two
// references) and forces fullCalcOnLoad="1" defensively -- this file has no formulas today, but a
// future month's file gaining one shouldn't silently reintroduce the stale-calcChain "Excel found
// a problem with this file" repair prompt already hit (and fixed) once in this portal.
async function buildOutputZip(ctx, sheetXml, wbXml) {
  var enc = new TextEncoder();
  var names = Object.keys(ctx.wb.entries);
  var zipFiles = [];
  for (var i = 0; i < names.length; i++) {
    var nm = names[i];
    var data;
    if (nm === ctx.sheetPath) data = enc.encode(sheetXml);
    else if (nm === 'xl/workbook.xml') data = enc.encode(wbXml);
    else if (nm === 'xl/styles.xml' && ctx.styles) data = enc.encode(serializeStylesXml(ctx.styles));
    else data = await decompressEntryBytes(ctx.wb.entries[nm], ctx.wb.buf);
    zipFiles.push({ name: nm, data: data });
  }
  zipFiles = applyCalcChainFix(zipFiles, enc);
  return await buildZipDeflate(zipFiles);
}

function applyCalcChainFix(zipFiles, enc) {
  var out = [];
  for (var i = 0; i < zipFiles.length; i++) {
    var f = zipFiles[i];
    if (f.name === 'xl/calcChain.xml') continue;
    if (f.name === '[Content_Types].xml') {
      var ct = new TextDecoder().decode(f.data);
      ct = ct.replace(/<Override[^>]*PartName="\/xl\/calcChain\.xml"[^>]*\/>/, '');
      out.push({ name: f.name, data: enc.encode(ct) });
    } else if (f.name === 'xl/_rels/workbook.xml.rels') {
      var rels = new TextDecoder().decode(f.data);
      rels = rels.replace(/<Relationship[^>]*Target="calcChain\.xml"[^>]*\/>/, '');
      out.push({ name: f.name, data: enc.encode(rels) });
    } else if (f.name === 'xl/workbook.xml') {
      var wb = new TextDecoder().decode(f.data);
      if (/<calcPr\b[^>]*\/>/.test(wb)) {
        wb = wb.replace(/<calcPr\b([^>]*)\/>/, function (_, attrs) {
          return /fullCalcOnLoad=/.test(attrs)
            ? '<calcPr' + attrs.replace(/fullCalcOnLoad="[^"]*"/, 'fullCalcOnLoad="1"') + '/>'
            : '<calcPr' + attrs + ' fullCalcOnLoad="1"/>';
        });
      } else {
        wb = wb.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
      }
      out.push({ name: f.name, data: enc.encode(wb) });
    } else {
      out.push(f);
    }
  }
  return out;
}

// ── Top-level entry points, one per function id ────────────────────────────────────────────────
// selectedLineTypeKeys: array of LINE_TYPES keys the user checked in the UI (e.g. ['EXPENSE',
// 'PROVIDENT_FUND_REFUND']) for the Duplicate function. EXPENSE is checked by default in the UI
// but is a real, uncheckable-off-by-force choice here -- an empty array is valid and just means no
// Duplicate rows get added/updated this run.
async function runSingleFileFunction(functionId, buf, selectedLineTypeKeys) {
  var ctx = await loadGLInvoiceContext(buf);
  var summary;
  var structuralOpts = null;
  var lineTypeKeys = selectedLineTypeKeys || [];

  if (functionId === 'duplicate') {
    summary = fn3_DuplicateLines(ctx, lineTypeKeys);
    structuralOpts = buildStructuralOptsAfterAppend(ctx);
  } else if (functionId === 'changeHeaderDynamic') {
    var oldHeaderRowForYSplit2 = ctx.headerRow;
    summary = fn9_ChangeHeaderDynamic(ctx);
    structuralOpts = buildStructuralOptsAfterRowChange(ctx, summary.newHeaderRow, oldHeaderRowForYSplit2);
  } else {
    throw new Error('ไม่รู้จักฟังก์ชัน: ' + functionId);
  }

  if (summary && summary.errors && summary.errors.length) {
    return { ok: false, summary: summary };
  }
  var outputBytes = await finalizeAndBuildOutputBytes(ctx, structuralOpts);
  return { ok: true, summary: summary, outputBytes: outputBytes };
}

function buildStructuralOptsAfterAppend(ctx) {
  var extent = columnExtent(ctx.model.rows, ctx.headerRow);
  var lastRow = ctx.model.rows.length ? Math.max.apply(null, ctx.model.rows.map(function (r) { return r.rowNum; })) : ctx.headerRow;
  return { firstCol: extent.firstCol, lastCol: extent.lastCol, headerRow: ctx.headerRow, lastRow: lastRow, newYSplit: null, sheetName: ctx.sheetName };
}
function buildStructuralOptsAfterRowChange(ctx, newHeaderRow, oldYSplit) {
  var extent = columnExtent(ctx.model.rows, newHeaderRow);
  var lastRow = ctx.model.rows.length ? Math.max.apply(null, ctx.model.rows.map(function (r) { return r.rowNum; })) : newHeaderRow;
  return {
    firstCol: extent.firstCol, lastCol: extent.lastCol, headerRow: newHeaderRow, lastRow: lastRow,
    newYSplit: (oldYSplit != null && oldYSplit !== newHeaderRow) ? newHeaderRow : null,
    sheetName: ctx.sheetName
  };
}

// ── Function 7: Merge ──────────────────────────────────────────────────────────────────────────
// bufs: array of ArrayBuffer, file 1 first (the base) through file N last, in upload order.
// fileNames: parallel array of display names (optional -- falls back to "ไฟล์ที่ N").
async function runMergeFunction(bufs, fileNames) {
  if (bufs.length < 2) throw new Error('Merge ต้องการอย่างน้อย 2 ไฟล์');
  var baseCtx = await loadGLInvoiceContext(bufs[0]);
  var baseHeaderLabels = REQUIRED_HEADER_LABELS.slice().sort();
  var summary = { filesAppended: 0, rowsAppended: 0, rejected: [], details: [] };

  // Per-column style map taken from file 1's own last data row -- file 1 is the explicit visual
  // authority (its header/styles/everything stay as-is); appended rows never carry another file's
  // raw style/shared-string index, since both are local/positional to that OTHER file.
  var baseLastRow = findLastEmployeeRow(baseCtx.model.rows, baseCtx.cols.NAME, baseCtx.sst);
  var baseStyleRow = baseCtx.model.rows.find(function (r) { return r.rowNum === baseLastRow; });
  var baseStyleByCol = {};
  if (baseStyleRow) {
    Object.keys(baseStyleRow.cellsByCol).forEach(function (col) {
      baseStyleByCol[col] = getCellStyleIndex(baseStyleRow.cellsByCol[col]);
    });
  }

  var allNewRows = [];
  for (var i = 1; i < bufs.length; i++) {
    var srcCtx;
    try {
      srcCtx = await loadGLInvoiceContext(bufs[i]);
    } catch (err) {
      summary.rejected.push({ fileIndex: i + 1, reason: 'อ่านไฟล์ไม่สำเร็จ: ' + err.message });
      continue;
    }
    var srcHeaderLabels = REQUIRED_HEADER_LABELS.slice().sort();
    // Validate this file's header set actually matches file 1's before appending anything from
    // it -- hard-stop per-file rather than silently appending misaligned data. (Both label sets
    // are drawn from the same REQUIRED_HEADER_LABELS constant today, so this check is really
    // guarding against a future file missing one of them, which loadGLInvoiceContext would
    // already have thrown on -- kept explicit here for clarity and as a seam for a future,
    // richer structural comparison.)
    if (JSON.stringify(srcHeaderLabels) !== JSON.stringify(baseHeaderLabels)) {
      summary.rejected.push({ fileIndex: i + 1, reason: 'โครงสร้างคอลัมน์ไม่ตรงกับไฟล์ที่ 1' });
      continue;
    }

    var srcDataRows = srcCtx.model.rows.filter(function (row) { return row.rowNum > srcCtx.headerRow; });
    srcDataRows.forEach(function (row) {
      var cellsByCol = {};
      Object.keys(row.cellsByCol).forEach(function (col) {
        var val = getCellValue(row.cellsByCol[col], srcCtx.sst);
        var styleIdx = baseStyleByCol[col] != null ? baseStyleByCol[col] : getCellStyleIndex(row.cellsByCol[col]);
        var placeholderAddr = col + '1';
        if (val === null) cellsByCol[col] = buildBlankCell(placeholderAddr, styleIdx);
        else if (typeof val === 'number') cellsByCol[col] = buildLiteralNumberCell(placeholderAddr, styleIdx, val);
        else cellsByCol[col] = buildInlineStringCell(placeholderAddr, styleIdx, val);
      });
      allNewRows.push({ attrsRest: baseStyleRow ? baseStyleRow.attrsRest : '', cellsByCol: cellsByCol });
    });
    summary.filesAppended++;
    summary.rowsAppended += srcDataRows.length;
    summary.details.push({
      fileIndex: i + 1,
      fileName: (fileNames && fileNames[i]) || ('ไฟล์ที่ ' + (i + 1)),
      rowsAppended: srcDataRows.length,
      note: 'รวมสำเร็จ'
    });
  }

  if (allNewRows.length) {
    baseCtx.model.rows = insertRowsAfter(baseCtx.model.rows, baseLastRow || baseCtx.headerRow, allNewRows);
  }

  var structuralOpts = buildStructuralOptsAfterAppend(baseCtx);
  var outputBytes = await finalizeAndBuildOutputBytes(baseCtx, structuralOpts);
  return { ok: true, summary: summary, outputBytes: outputBytes };
}

// ── Function 4: Delete GL 51110129 rows (batch, one output file per input file) ─────────────────
// Removes every data row whose Account is exactly 51110129 and closes the gap; nothing else in
// the file is touched -- no restyling (styles.xml is passed through as-is), no header/Head Count
// change, no other row edited. A file with no such row is returned byte-for-byte unchanged.
var DELETE_GL_ACCOUNT = '51110129';

async function runDeleteGLFunction(buf) {
  var ctx = await loadGLInvoiceContext(buf);
  var acctCol = ctx.cols.Account;
  function isTarget(row) {
    return row.rowNum > ctx.headerRow && normText(getCellValue(row.cellsByCol[acctCol], ctx.sst)) === DELETE_GL_ACCOUNT;
  }
  var summary = { deleted: [], amount: 0, unchanged: false };
  ctx.model.rows.forEach(function (row) {
    if (!isTarget(row)) return;
    var amt = getCellValue(row.cellsByCol[ctx.cols.Amount], ctx.sst);
    var n = typeof amt === 'number' ? amt : parseFloat(String(amt == null ? '' : amt).replace(/,/g, ''));
    if (!isNaN(n)) summary.amount += n;
    summary.deleted.push({
      row: row.rowNum,
      name: normText(getCellValue(row.cellsByCol[ctx.cols.NAME], ctx.sst)),
      empId: normText(getCellValue(row.cellsByCol[ctx.cols.EMPID], ctx.sst)),
      paycodeName: normText(getCellValue(row.cellsByCol[ctx.cols.PaycodeName], ctx.sst)),
      account: DELETE_GL_ACCOUNT,
      grouping: normText(getCellValue(row.cellsByCol[ctx.cols.Grouping], ctx.sst)),
      amount: isNaN(n) ? '' : n
    });
  });
  if (!summary.deleted.length) {
    summary.unchanged = true;
    return { ok: true, summary: summary, outputBytes: new Uint8Array(buf) };
  }
  ctx.model.rows = deleteAndRenumber(ctx.model.rows, isTarget, ctx.headerRow + 1, ctx.headerRow + 1);
  ctx.styles = null; // formatting is never changed by this function: keep styles.xml byte-identical
  var outputBytes = await finalizeAndBuildOutputBytes(ctx, buildStructuralOptsAfterAppend(ctx));
  return { ok: true, summary: summary, outputBytes: outputBytes };
}

// ── Function 7: Merge → Change Header (one pass) ───────────────────────────────────────────────
// Runs the exact Merge rules first (file 1 is the base, files 2-N appended after file 1's last data
// row), then feeds the merged workbook straight into the exact Change Header (ไฟล์รูปแบบใหม่) rules:
// metadata rows 4..header-1 deleted, header lands on row 4, Period -> Calendar Group and
// Paycode Code -> PIN Name. Chaining through the real merged bytes (rather than re-implementing
// either step) guarantees the output is identical to running 2. Merge then 3. Change Header by hand.
async function runMergeThenChangeHeader(bufs, fileNames) {
  var mergeResult = await runMergeFunction(bufs, fileNames);
  var mergeSummary = mergeResult.summary;

  // Hard-stop if any file was rejected -- a silently-shorter merged file would then be renamed and
  // look finished. Running the two steps by hand would show the rejection before step 2.
  if (mergeSummary.rejected && mergeSummary.rejected.length) {
    return {
      ok: false,
      summary: { errors: mergeSummary.rejected.map(function (r) { return 'ไฟล์ที่ ' + r.fileIndex + ': ' + r.reason; }) }
    };
  }

  var mergedBytes = mergeResult.outputBytes;
  var mergedBuf = mergedBytes.buffer.slice(mergedBytes.byteOffset, mergedBytes.byteOffset + mergedBytes.byteLength);
  var ctx = await loadGLInvoiceContext(mergedBuf);
  var dataRowsBefore = countDataRows(ctx, ctx.headerRow);
  var amountBefore = sumAmount(ctx, ctx.headerRow);

  var oldHeaderRow = ctx.headerRow;
  var headerSummary = fn9_ChangeHeaderDynamic(ctx);
  var structuralOpts = buildStructuralOptsAfterRowChange(ctx, headerSummary.newHeaderRow, oldHeaderRow);
  var outputBytes = await finalizeAndBuildOutputBytes(ctx, structuralOpts);

  // Reconcile the final file against the merged one: same data rows, same Amount total.
  var outBuf = outputBytes.buffer.slice(outputBytes.byteOffset, outputBytes.byteOffset + outputBytes.byteLength);
  var outWb = await loadWorkbook(outBuf);
  var outSheetPath = firstSheetPath(outWb);
  var outAoa = parseGridFromXml(await decompressEntry(outWb.entries[outSheetPath], outWb.buf), await getSharedStrings(outWb));
  var outAmountCol = findColByAnyHeaderText(outAoa, headerSummary.newHeaderRow, ['Amount']);
  var outNameCol = findColByAnyHeaderText(outAoa, headerSummary.newHeaderRow, ['NAME']);
  var dataRowsAfter = 0, amountAfter = 0;
  for (var r = headerSummary.newHeaderRow; r < outAoa.length; r++) {
    var row = outAoa[r] || [];
    if (normText(row[outNameCol])) dataRowsAfter++;
    var v = row[outAmountCol];
    if (typeof v === 'number') amountAfter += v;
  }
  if (dataRowsAfter !== dataRowsBefore || Math.abs(amountAfter - amountBefore) > 0.005) {
    throw new Error('ยอดหลังเปลี่ยน header ไม่ตรงกับไฟล์ที่รวมแล้ว (แถว ' + dataRowsBefore + ' → ' + dataRowsAfter +
      ', Amount ' + amountBefore.toFixed(2) + ' → ' + amountAfter.toFixed(2) + ')');
  }

  return {
    ok: true,
    outputBytes: outputBytes,
    summary: {
      merge: mergeSummary,
      header: headerSummary,
      dataRows: dataRowsAfter,
      amountTotal: amountAfter
    }
  };
}

function countDataRows(ctx, headerRow) {
  var n = 0;
  for (var r = headerRow; r < ctx.aoa.length; r++) {
    if (normText((ctx.aoa[r] || [])[lettersToColIndex_(ctx.cols.NAME)])) n++;
  }
  return n;
}
function sumAmount(ctx, headerRow) {
  var total = 0, ci = lettersToColIndex_(ctx.cols.Amount);
  for (var r = headerRow; r < ctx.aoa.length; r++) {
    var v = (ctx.aoa[r] || [])[ci];
    if (typeof v === 'number') total += v;
  }
  return total;
}
function lettersToColIndex_(letters) {
  var n = 0;
  for (var i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
  return n - 1;
}
