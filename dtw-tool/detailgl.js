// ══════════════════════════════════════════════════════
//  โหมด "จาก Detail (สูตร GL)" — อ่านไฟล์ Detail of Invoice แล้วคิดยอดต่อบัญชีรายได้ของแต่ละคน
//  จากบล็อกสูตร GL ใต้หรือเหนือตาราง (แถวที่มีรหัส 4112xxxx + สูตรที่อ้างแถวรวม เช่น =+AL120+AM120-EX120)
//  โดยแทนเลขแถวรวมด้วยแถวของคนนั้น — เหมือน skill sap-dtw-invoice ข้อ 2.3 (ไม่ hardcode สูตร)
//
//  ไฟล์ Detail ที่บันทึกจากโปรแกรมอื่น (เช่น openpyxl) จะไม่มีค่าที่คำนวณไว้ของสูตร จึงมีตัวคำนวณสูตร
//  เล็ก ๆ ในนี้ (+ − × ÷ %, ROUND, SUM, ABS, MIN, MAX) ใช้เมื่อเซลล์ไม่มีค่าที่คำนวณไว้เท่านั้น
// ══════════════════════════════════════════════════════

// ── อ่านเซลล์ทั้งหมดของชีต (ค่า + สูตร รวม shared formula) ─────────────────────────────────────
function dgColIdx(letters) { var n = 0; for (var i = 0; i < letters.length; i++) n = n * 26 + letters.charCodeAt(i) - 64; return n; }
function dgColLet(n) { var s = ''; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

// เลื่อน reference ในสูตร (ใช้กับ shared formula) — ไม่แตะข้อความในเครื่องหมายคำพูด
function dgShiftFormula(f, dRow, dCol) {
  return f.split('"').map(function (part, i) {
    if (i % 2) return part;
    return part.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g, function (all, cAbs, col, rAbs, row, off, str) {
      var prev = off > 0 ? str.charAt(off - 1) : '';
      if (/[A-Za-z_.]/.test(prev)) return all;           // ส่วนหนึ่งของชื่อฟังก์ชัน/ชื่ออื่น
      var c = cAbs ? col : dgColLet(dgColIdx(col) + dCol);
      var r = rAbs ? row : String(parseInt(row, 10) + dRow);
      return cAbs + c + rAbs + r;
    });
  }).join('"');
}

function dgReadSheet(xml, sst) {
  var cells = {}, shared = {}, maxRow = 0;
  var re = /<c\s+r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, m;
  while ((m = re.exec(xml)) !== null) {
    var col = m[1], row = parseInt(m[2], 10), attrs = m[3], inner = m[4] || '';
    var tM = /\bt="([^"]+)"/.exec(attrs), t = tM ? tM[1] : null;
    var f = null, fM = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(inner);
    if (fM) {
      var fa = fM[1], ftext = fM[2] != null ? decodeXmlEntities(fM[2]) : '';
      var siM = /\bsi="(\d+)"/.exec(fa);
      if (/t="shared"/.test(fa) && siM) {
        if (ftext) shared[siM[1]] = { f: ftext, row: row, col: dgColIdx(col) };
        else if (shared[siM[1]]) { var b = shared[siM[1]]; ftext = dgShiftFormula(b.f, row - b.row, dgColIdx(col) - b.col); }
      }
      if (ftext) f = ftext;
    }
    var v = null, vM = /<v>([\s\S]*?)<\/v>/.exec(inner);
    if (vM && vM[1] === '') vM = null;           // <v></v> = ไม่มีค่าที่คำนวณไว้ (ไฟล์จาก openpyxl)
    if (t === 's') v = vM ? sst[parseInt(vM[1], 10)] : null;
    else if (t === 'inlineStr') { var tt = /<t[^>]*>([\s\S]*?)<\/t>/.exec(inner); v = tt ? decodeXmlEntities(tt[1]) : null; }
    else if (t === 'str' || t === 'e') v = vM ? decodeXmlEntities(vM[1]) : null;
    else if (t === 'b') v = vM ? vM[1] === '1' : null;
    else if (vM) { var n = parseFloat(vM[1]); v = isNaN(n) ? vM[1] : n; }
    if (v === null && f === null) continue;
    cells[col + row] = { v: v, f: f, hasV: !!vM || (t === 'inlineStr' && v !== null) };
    if (row > maxRow) maxRow = row;
  }
  return { cells: cells, maxRow: maxRow };
}

// ── ตัวคำนวณสูตร ─────────────────────────────────────────────────────────────────────────────
function dgTokenize(f) {
  var toks = [], i = 0, s = f.replace(/^=/, '');
  while (i < s.length) {
    var ch = s.charAt(i), rest = s.slice(i), m;
    if (/\s/.test(ch)) { i++; continue; }
    if ((m = /^('[^']*'|[A-Za-z0-9_.]+)!/.exec(rest))) throw new Error('อ้างชีตอื่น');
    if ((m = /^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?/.exec(rest)) && !/^[A-Z]+\(/.test(rest)) {
      toks.push(m[3] ? { t: 'rng', c1: dgColIdx(m[1]), r1: +m[2], c2: dgColIdx(m[3]), r2: +m[4] } : { t: 'ref', a: m[1] + m[2] }); i += m[0].length; continue;
    }
    if ((m = /^(_xlfn\.)?([A-Z][A-Z0-9.]*)\(/.exec(rest))) { toks.push({ t: 'fn', n: m[2] }); i += m[0].length; continue; }
    if ((m = /^\d+(\.\d+)?([eE][+-]?\d+)?/.exec(rest))) { toks.push({ t: 'num', v: parseFloat(m[0]) }); i += m[0].length; continue; }
    if ('+-*/^%(),'.indexOf(ch) >= 0) { toks.push({ t: 'op', v: ch }); i++; continue; }
    throw new Error('สูตรมีส่วนที่คำนวณเองไม่ได้: ' + rest.slice(0, 20));
  }
  return toks;
}

// getVal(addr) -> number ; คืนผลเป็นตัวเลข (หรือ array สำหรับช่วงเซลล์ภายใน SUM)
function dgEval(f, getVal) {
  var toks = dgTokenize(f), p = 0;
  function peek() { return toks[p]; }
  function isOp(v) { var t = toks[p]; return t && t.t === 'op' && t.v === v; }
  function expr() { var v = term(); while (isOp('+') || isOp('-')) { var o = toks[p++].v, r = term(); v = o === '+' ? v + r : v - r; } return v; }
  function term() { var v = power(); while (isOp('*') || isOp('/')) { var o = toks[p++].v, r = power(); v = o === '*' ? v * r : v / r; } return v; }
  function power() { var v = unary(); while (isOp('^')) { p++; v = Math.pow(v, unary()); } return v; }
  function unary() { if (isOp('+')) { p++; return unary(); } if (isOp('-')) { p++; return -unary(); } return postfix(); }
  function postfix() { var v = primary(); while (isOp('%')) { p++; v = v / 100; } return v; }
  function args() {
    var list = [];
    if (isOp(')')) { p++; return list; }
    while (true) {
      var t = peek();
      if (t && t.t === 'rng' && toks[p + 1] && toks[p + 1].t === 'op' && (toks[p + 1].v === ',' || toks[p + 1].v === ')')) {
        p++; for (var r = Math.min(t.r1, t.r2); r <= Math.max(t.r1, t.r2); r++) for (var c = Math.min(t.c1, t.c2); c <= Math.max(t.c1, t.c2); c++) list.push(getVal(dgColLet(c) + r));
      } else list.push(expr());
      if (isOp(',')) { p++; continue; }
      if (isOp(')')) { p++; return list; }
      throw new Error('รูปแบบสูตรไม่ถูกต้อง');
    }
  }
  function primary() {
    var t = toks[p++];
    if (!t) throw new Error('สูตรไม่ครบ');
    if (t.t === 'num') return t.v;
    if (t.t === 'ref') return getVal(t.a);
    if (t.t === 'op' && t.v === '(') { var v = expr(); if (!isOp(')')) throw new Error('วงเล็บไม่ครบ'); p++; return v; }
    if (t.t === 'fn') {
      var a = args();
      switch (t.n) {
        case 'SUM': return a.reduce(function (s, x) { return s + x; }, 0);
        case 'ROUND': return dgRoundHalfAway(a[0], a[1] || 0);
        case 'ABS': return Math.abs(a[0]);
        case 'MIN': return Math.min.apply(null, a);
        case 'MAX': return Math.max.apply(null, a);
      }
      throw new Error('ฟังก์ชัน ' + t.n + ' คำนวณเองไม่ได้');
    }
    throw new Error('รูปแบบสูตรไม่ถูกต้อง');
  }
  var out = expr();
  if (p !== toks.length) throw new Error('รูปแบบสูตรไม่ถูกต้อง');
  return out;
}

// ตัวอ่านค่าตัวเลขของชีต: ใช้ค่าที่คำนวณไว้ในไฟล์ถ้ามี ไม่มีก็คำนวณสูตรเอง
function dgMakeEvaluator(sheet, sheetName) {
  var memo = {}, stack = {};
  function num(addr) {
    if (addr in memo) return memo[addr];
    var c = sheet.cells[addr], v = 0;
    if (c) {
      if (c.f && !c.hasV) {
        if (stack[addr]) throw new Error('สูตรวนกลับ (' + sheetName + '!' + addr + ')');
        stack[addr] = 1;
        try { v = dgEval(c.f, num); }
        catch (e) { throw new Error('คำนวณสูตร ' + sheetName + '!' + addr + ' ไม่ได้ (' + e.message + ') — เปิดไฟล์ใน Excel แล้วกดบันทึก 1 ครั้งก่อนอัพโหลด'); }
        finally { delete stack[addr]; }
      } else if (typeof c.v === 'number') v = c.v;
      else if (typeof c.v === 'string' && /^\s*-?[\d,]+(\.\d+)?\s*$/.test(c.v)) v = parseFloat(c.v.replace(/,/g, ''));
    }
    memo[addr] = v;
    return v;
  }
  return num;
}

function dgText(sheet, addr) { var c = sheet.cells[addr]; return c && c.v != null ? String(c.v).replace(/\s+/g, ' ').trim() : ''; }
function dgNorm(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase(); }
// ปัดแบบ Excel (ครึ่งหนึ่งปัดออกจากศูนย์) กันเศษทศนิยมของเลขฐานสอง เช่น 1.005*100 = 100.49999…
function dgRoundHalfAway(x, d) { var k = Math.pow(10, d), y = Math.round(Number((Math.abs(x) * k).toPrecision(15))); return (x < 0 ? -y : y) / k; }
function dgRound2(n) { return dgRoundHalfAway(n, 2); }

var DG_MONTHS = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];

// ── อ่านไฟล์ Detail ทั้งไฟล์ ────────────────────────────────────────────────────────────────────
// คืน { sheets:[{name, people:[...], glCodes:[...], skipped}], people:[...], month:{m,y}|null, warnings }
async function parseDetailGL(buf, fileName) {
  var wb = await loadWorkbook(buf), sst = await getSharedStrings(wb);
  var out = { fileName: fileName, wb: wb, sheets: [], people: [], month: null, warnings: [] };
  var names = Object.keys(wb.sheets);
  for (var si = 0; si < names.length; si++) {
    var name = names[si], xml = await getSheetXml(wb, name), sh = dgReadSheet(xml, sst);
    var info = parseDetailSheet(sh, name, out);
    if (info) { out.sheets.push(info); out.people = out.people.concat(info.people); }
  }
  if (!out.sheets.length) throw new Error('ไม่พบชีตที่มีหัวตาราง "Alternate ID" และบล็อกสูตร GL (รหัส 4112xxxx) ในไฟล์ ' + fileName);
  if (!out.month) {
    var fm = /(january|february|march|april|may|june|july|august|september|october|november|december)\s*(\d{4})/i.exec(fileName);
    if (fm) out.month = { m: DG_MONTHS.indexOf(fm[1].toLowerCase()) + 1, y: +fm[2] };
  }
  return out;
}

function parseDetailSheet(sh, name, out) {
  // แถวหัวตาราง: แถวสุดท้ายใน 40 แถวแรกที่มี "Alternate ID"
  var hdr = 0, altCol = 0;
  for (var r = 1; r <= Math.min(40, sh.maxRow); r++) {
    for (var c = 1; c <= 30; c++) if (dgNorm(dgText(sh, dgColLet(c) + r)) === 'alternate id') { hdr = r; altCol = c; }
  }
  if (!hdr) return null;
  var H = {};                                   // ชื่อหัวคอลัมน์ (normalized) -> คอลัมน์แรกที่เจอ
  Object.keys(sh.cells).forEach(function (a) {
    var m = /^([A-Z]+)(\d+)$/.exec(a);
    if (+m[2] !== hdr) return;
    var k = dgNorm(sh.cells[a].v), ci = dgColIdx(m[1]);
    if (k && (!(k in H) || ci < H[k])) H[k] = ci;
  });
  function col(re) { var best = 0; Object.keys(H).forEach(function (k) { if (re.test(k) && (!best || H[k] < best)) best = H[k]; }); return best; }
  var C = {
    alt: altCol, name: H['name'] || 0, cc: H['cost center'] || 0, po: H['po'] || 0, lm: H['line manager'] || 0,
    proj: H['project code sap'] || 0, emp: H['emp id'] || 0,
    hc: col(/^total invoice.*before vat/), reimCol: col(/^total reimbursement$/), inv: H['invoice'] || 0, memo: H['memo'] || 0
  };
  // บล็อกสูตร GL
  // ปกติอยู่ใต้ตาราง (เช่น SIEMENS) แต่บางลูกค้าวางไว้เหนือหัวตาราง (เช่น NS BLUESCOPE แถว 20-21 อ้างแถวรวม 24)
  var gl = [], totRow = 0, reimF = null, fCol = 0, above = false;
  var rows = {}, rowsAbove = {};
  Object.keys(sh.cells).forEach(function (a) { var m = /^([A-Z]+)(\d+)$/.exec(a); var rr = +m[2]; var t = rr > hdr ? rows : (rr < hdr ? rowsAbove : null); if (t) (t[rr] = t[rr] || []).push(dgColIdx(m[1])); });
  function scanGL(rows) { Object.keys(rows).map(Number).sort(function (a, b) { return a - b; }).forEach(function (rr) {
    var cols = rows[rr].sort(function (a, b) { return a - b; });
    for (var i = 0; i < cols.length; i++) {
      var a = dgColLet(cols[i]) + rr, v = sh.cells[a].v;
      if (v != null && /^4112\d{4}$/.test(String(v).trim()) && !sh.cells[a].f) {
        for (var k = cols[i] + 1; k <= cols[i] + 6; k++) {
          var fc = sh.cells[dgColLet(k) + rr];
          if (fc && fc.f && fc.f.indexOf('!') < 0 && /[A-Z]+\d+/.test(fc.f)) {
            var rowsRef = {}; fc.f.replace(/\$?[A-Z]{1,3}\$?(\d+)/g, function (_, n) { rowsRef[n] = 1; });
            var rk = Object.keys(rowsRef);
            if (rk.length === 1) { gl.push({ code: String(v).trim(), f: fc.f }); totRow = +rk[0]; fCol = k; }
            break;
          }
        }
        return;
      }
    }
  }); }
  scanGL(rows);
  if (!gl.length) { scanGL(rowsAbove); if (gl.length) { above = true; rows = rowsAbove; } }
  if (!gl.length) { out.warnings.push('ชีต "' + name + '" ไม่มีบล็อกสูตร GL (รหัส 4112xxxx) — ข้ามชีตนี้'); return null; }
  // สูตรยอดเบิกคืน (แถวที่มีคำว่า Reim อยู่ในบล็อก GL)
  Object.keys(rows).forEach(function (rr) {
    if ((!above && +rr <= totRow) || (above && +rr === totRow) || reimF) return;
    var hasReim = rows[rr].some(function (ci) { var x = sh.cells[dgColLet(ci) + rr]; return x && typeof x.v === 'string' && /reim/i.test(x.v) && !x.f; });
    var fc = sh.cells[dgColLet(fCol) + rr];
    if (hasReim && fc && fc.f && fc.f.indexOf('!') < 0) reimF = fc.f;
  });
  var num = dgMakeEvaluator(sh, name);
  var reTot = new RegExp('(\\$?[A-Z]{1,3}\\$?)' + totRow + '(?!\\d)', 'g');
  function rowFormula(f, r) { return f.replace(reTot, '$1' + r); }
  // เดือนของไฟล์ เช่น ="Month: November 2026. PO."&K8
  if (!out.month) {
    Object.keys(sh.cells).some(function (a) {
      var c = sh.cells[a], s = String(c.f || '') + ' ' + String(c.v || '');
      var mm = /month\s*:\s*(january|february|march|april|may|june|july|august|september|october|november|december)\s+(\d{4})/i.exec(s);
      if (mm) { out.month = { m: DG_MONTHS.indexOf(mm[1].toLowerCase()) + 1, y: +mm[2] }; return true; }
      return false;
    });
  }
  var people = [];
  var lastRow = above ? sh.maxRow + 1 : totRow;
  for (var r2 = hdr + 1; r2 < lastRow; r2++) {
    var alt = dgText(sh, dgColLet(C.alt) + r2), nm = C.name ? dgText(sh, dgColLet(C.name) + r2) : alt;
    if (!alt) {
      var nm2 = C.name ? dgText(sh, dgColLet(C.name) + r2) : '';
      var amt2 = C.hc ? dgRound2(num(dgColLet(C.hc) + r2)) : 0;
      if (nm2 && amt2) out.warnings.push('ชีต "' + name + '" แถว ' + r2 + ' (' + nm2 + ') ไม่มี Alternate ID แต่มียอด ' + amt2.toLocaleString('en-US', { minimumFractionDigits: 2 }) + ' — ไม่ได้นำไปออกใบ กรุณาเติม Alternate ID ใน Detail');
      continue;
    }
    if (!nm) continue;
    var glAmt = {};
    gl.forEach(function (g) { glAmt[g.code] = dgRound2((glAmt[g.code] || 0) + dgEval(rowFormula(g.f, r2), num)); });
    var reim = reimF ? dgEval(rowFormula(reimF, r2), num) : (C.reimCol ? num(dgColLet(C.reimCol) + r2) : 0);
    people.push({
      sheet: name, row: r2, uid: out.fileName + '|' + name + '!' + r2, alt: alt, name: nm,
      empId: C.emp ? dgText(sh, dgColLet(C.emp) + r2) : '',
      costCenter: C.cc ? dgText(sh, dgColLet(C.cc) + r2) : '',
      po: C.po ? dgText(sh, dgColLet(C.po) + r2) : '',
      lineManager: C.lm ? dgText(sh, dgColLet(C.lm) + r2) : '',
      project: C.proj ? dgText(sh, dgColLet(C.proj) + r2) : '',
      invoiceNo: C.inv ? dgText(sh, dgColLet(C.inv) + r2) : '',
      memoNo: C.memo ? dgText(sh, dgColLet(C.memo) + r2) : '',
      gl: glAmt, glOrder: gl.map(function (g) { return g.code; }).filter(function (c, i, a) { return a.indexOf(c) === i; }), reim: dgRound2(reim),
      hc: C.hc ? dgRound2(num(dgColLet(C.hc) + r2)) : null
    });
  }
  return { name: name, header: hdr, totalRow: totRow, cols: C, glCodes: gl.map(function (g) { return g.code; }), people: people, hasReimFormula: !!reimF };
}
