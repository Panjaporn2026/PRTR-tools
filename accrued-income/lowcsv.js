// ══════════════════════════════════════════════════════
//  แท็บ 2: LOW accrued EXP -02 (CSV) — ไฟล์ journal lines (Lot) สำหรับนำเข้า SAP DTW
//  ทำตาม skill "accrued-income-low-csv" ของผู้ใช้: อ่าน ★★ Detail reconcile (ชีต PIC + ชีต Minus)
//  รวมแถวเป็น block ตาม Project + Code company แล้วแตกเป็น 31 บรรทัด (income) / 28 บรรทัด (minus)
//  ไฟล์ทั้งหมดอ่านในเบราว์เซอร์นี้เท่านั้น ไม่แก้ไฟล์ reconcile ต้นฉบับ
// ══════════════════════════════════════════════════════
(function () {
  'use strict';
  var $ = function (id) { return document.getElementById(id); };

  // 26 คอลัมน์ยอดเงิน (E:AD) ตามลำดับในชีต reconcile และในฟอร์ม — แถว 3 ของชีตมีรหัส GL เหล่านี้
  var CODES = ['41120102', '41120102A', '41120103', '41120104', '41120105', '41120106', '41120107', '41120108',
    '41120109', '41120110', '41120111', '41120112', '41120113', '41120114', '41120115', '41120116', '41120117',
    '41120118', '41120119', '41120120', '41120121', '41120122', '41120101', '21710101A', '21710103A', '21710102'];
  var IDX = {}; CODES.forEach(function (c, i) { IDX[c] = i; });
  var FEE = IDX['41120101'], SSF = IDX['41120103'], HEALTH = IDX['41120105'];
  var UNEARNED = [IDX['21710101A'], IDX['21710103A'], IDX['21710102']];
  var INSURANCE = 'Insurance new rate - pending reconcile';
  var CSV_HEAD = 'ParentKey,Line_ID,Account_Code,Debit,Credit,LineMemo,ProjectCode,CostingCode,AdditionalReference\r\n' +
    'BatchNum,Line_ID,Account,Debit,Credit,LineMemo,Project,ProjCode,Ref3Line\r\n';

  var state = { buf: null, fileName: '', sheets: {}, result: null };

  function esc(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function norm(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim(); }
  function num(v) {
    if (v == null || v === '') return 0;
    if (typeof v === 'number') return v;
    var n = parseFloat(String(v).replace(/,/g, ''));
    return isFinite(n) ? n : 0;
  }
  // ตัวเลขแบบ Excel General (10 หลักนัยสำคัญ ไม่มีศูนย์ท้าย ไม่มีตัวคั่นหลักพัน) — ล้าง float noise ไปด้วย
  function fmt(x) { var s = String(Number(x.toPrecision(10))); return s === '-0' ? '0' : s; }
  function money(x) { return x.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
  function csvField(s) { s = String(s); return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; }
  function msg(text, kind) { var el = $('lowMsg'); el.className = 'msg ' + (kind || 'ok'); el.style.display = text ? 'block' : 'none'; el.innerHTML = text || ''; }

  // SheetJS โหลดเฉพาะตอนใช้แท็บนี้ (แท็บ 1 ยังทำงานได้โดยไม่ต้องโหลด library จากอินเทอร์เน็ต)
  var xlsxPromise = null;
  function ensureXLSX() {
    if (window.XLSX) return Promise.resolve();
    if (!xlsxPromise) xlsxPromise = new Promise(function (resolve, reject) {
      var s = document.createElement('script');
      s.src = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
      s.onload = function () { resolve(); };
      s.onerror = function () { xlsxPromise = null; reject(new Error('โหลดตัวอ่านไฟล์ Excel ไม่สำเร็จ ตรวจการเชื่อมต่ออินเทอร์เน็ตแล้วลองใหม่')); };
      document.head.appendChild(s);
    });
    return xlsxPromise;
  }

  // ชีตที่ใช้ได้: แถว 2 = หัวคอลัมน์ (Project / Detail / PIC - OSInv / JE Accrue / Code company / LineMemo),
  // แถว 3 = รหัส GL ครบ 26 คอลัมน์ ชีต income มี 11510102 ในแถว 3, ชีต minus มี 21710106
  function analyseSheet(name, aoa) {
    var h = (aoa[1] || []).map(norm), g = (aoa[2] || []).map(norm);
    function col(label) { var t = label.toLowerCase(); for (var c = 0; c < h.length; c++) if (h[c].toLowerCase() === t) return c; return -1; }
    var info = { name: name, project: col('Project'), detail: col('Detail'), pic: col('PIC - OSInv'), je: col('JE Accrue'),
      code: col('Code company'), memo: col('LineMemo'), amt: [] };
    if (info.project < 0) return null;
    for (var i = 0; i < CODES.length; i++) { var c = g.indexOf(CODES[i]); if (c < 0) return null; info.amt.push(c); }
    if (g.indexOf('21710106') >= 0) info.kind = 'minus';
    else if (g.indexOf('11510102') >= 0) info.kind = 'income';
    else return null;
    if (info.je < 0 || info.code < 0 || info.memo < 0) return null;
    info.rows = [];
    for (var r = 3; r < aoa.length; r++) {
      var row = aoa[r] || [], proj = norm(row[info.project]);
      if (!proj) continue;
      info.rows.push({ sheet: name, kind: info.kind, rowNum: r + 1, project: proj, detail: info.detail >= 0 ? norm(row[info.detail]) : '',
        pic: info.pic >= 0 ? norm(row[info.pic]) : '', je: norm(row[info.je]), code: norm(row[info.code]), memo: norm(row[info.memo]),
        amts: info.amt.map(function (c) { return num(row[c]); }) });
    }
    return info;
  }

  async function loadWorkbook(file) {
    msg('⏳ กำลังอ่านไฟล์ ' + esc(file.name) + ' ...', 'ok');
    $('lowOpts').style.display = 'none'; $('lowResult').innerHTML = ''; $('lowDl').style.display = 'none'; state.result = null;
    try {
      await ensureXLSX();
      var buf = await file.arrayBuffer();
      var names = XLSX.read(buf, { type: 'array', bookSheets: true }).SheetNames;
      // อ่านทีละชีต: ไฟล์ reconcile จริงใหญ่ (20+ MB) — อ่านเฉพาะค่า (cached value) ไม่อ่านสูตร/สไตล์
      var sheets = {};
      for (var i = 0; i < names.length; i++) {
        var wb = XLSX.read(buf, { type: 'array', sheets: [names[i]], cellFormula: false, cellStyles: false, cellHTML: false, cellText: false });
        var ws = wb.Sheets[names[i]];
        if (!ws) continue;
        var info = analyseSheet(names[i], XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null }));
        if (info) sheets[names[i]] = info;
      }
      var inc = Object.keys(sheets).filter(function (n) { return sheets[n].kind === 'income'; });
      var minus = Object.keys(sheets).filter(function (n) { return sheets[n].kind === 'minus'; });
      if (!inc.length && !minus.length) throw new Error('ไม่พบชีตที่มีหัวตาราง Project / JE Accrue / Code company / LineMemo ในแถว 2 และรหัส GL ครบ 26 คอลัมน์ในแถว 3 — ตอนตัดไฟล์ ต้องคัดลอกหัวตารางแถว 1-3 มาด้วย');
      state.sheets = sheets; state.fileName = file.name;
      $('lowFileName').textContent = file.name; $('lowBox').classList.add('has-file');
      $('lowIncSheet').innerHTML = '<option value="">(ไม่ใช้)</option>' + inc.map(function (n) { return '<option>' + esc(n) + '</option>'; }).join('');
      $('lowMinusSheet').innerHTML = '<option value="">(ไม่ใช้)</option>' + minus.map(function (n) { return '<option>' + esc(n) + '</option>'; }).join('');
      if (inc.length) $('lowIncSheet').value = inc[0];
      if (minus.length) $('lowMinusSheet').value = minus.filter(function (n) { return /^minus$/i.test(n); })[0] || minus[0];
      refreshPics();
      $('lowOpts').style.display = '';
      msg('✅ อ่านไฟล์แล้ว — ชีต Accrued: ' + (inc.map(esc).join(', ') || '-') + ' · ชีต Minus: ' + (minus.map(esc).join(', ') || '-'), 'ok');
    } catch (e) {
      msg('❌ ' + esc(e.message), 'err');
    }
  }

  function selectedRows(kind) {
    var n = kind === 'income' ? $('lowIncSheet').value : $('lowMinusSheet').value;
    return n && state.sheets[n] ? state.sheets[n].rows : [];
  }
  function refreshPics() {
    var pics = {};
    selectedRows('income').concat(selectedRows('minus')).forEach(function (r) { if (r.pic) pics[r.pic] = true; });
    var list = Object.keys(pics).sort();
    var inc = $('lowIncSheet').value, sel = $('lowPic'), old = sel.value;
    sel.innerHTML = '<option value="">(ทุก PIC)</option>' + list.map(function (p) { return '<option>' + esc(p) + '</option>'; }).join('');
    // ชีต PIC ตั้งชื่อตามคน (เช่น Naam) — เลือก PIC เดียวกับชื่อชีตให้ก่อน
    if (list.indexOf(old) >= 0) sel.value = old; else if (list.indexOf(inc) >= 0) sel.value = inc;
  }

  // ---- สร้าง block + บรรทัด ----
  function buildLot() {
    var mode = document.querySelector('input[name="lowMode"]:checked').value;
    var je = norm($('lowJe').value), pic = $('lowPic').value;
    if (mode === 'je' && !je) throw new Error('กรุณาใส่เลข JE');
    var all = selectedRows('income').concat(selectedRows('minus'));
    var picked = [], skipped = [];
    all.forEach(function (r) {
      if (mode === 'je') { if (r.je === je) picked.push(r); return; }
      if (pic && r.pic !== pic) return;
      if (r.je) skipped.push(r); else picked.push(r);
    });
    if (!picked.length) throw new Error(mode === 'je' ? 'ไม่พบแถวที่ JE Accrue = ' + je : 'ไม่มีแถวที่ยังไม่มี JE Accrue' + (pic ? ' ของ PIC ' + pic : ''));
    var res = buildBlocks(picked);
    res.mode = mode; res.je = je; res.pic = pic; res.skipped = skipped;
    return res;
  }

  // rows: {kind:'income'|'minus', project, detail, code, memo, amts[26] ตามลำดับ CODES} — ใช้ร่วมกับแท็บ 0 (ครบ loop)
  function buildBlocks(picked) {
    // แยก block ตาม Project + Code company (ชนิด income/minus และ Insurance new rate แยกกันเสมอ) เรียงตามลำดับที่เจอก่อน
    var blocks = [], byKey = {};
    picked.forEach(function (r) {
      var ins = r.detail === INSURANCE;
      var key = [ins ? 1 : 0, r.kind, r.project, r.code].join('\u0001');
      var b = byKey[key];
      if (!b) { b = byKey[key] = { ins: ins, kind: r.kind, project: r.project, code: r.code, memo: r.memo, rows: [], amts: CODES.map(function () { return 0; }) }; blocks.push(b); }
      b.rows.push(r);
      r.amts.forEach(function (v, i) { b.amts[i] += v; });
    });
    // ลำดับใน Lot: income → minus → insurance income → insurance minus
    var rank = function (b) { return (b.ins ? 2 : 0) + (b.kind === 'minus' ? 1 : 0); };
    blocks = blocks.map(function (b, i) { b.order = i; return b; }).sort(function (a, b) { return rank(a) - rank(b) || a.order - b.order; });

    var lines = [], warnings = [], negatives = [];
    blocks.forEach(function (b) {
      var a = b.amts, memo = b.memo;
      if (!memo) warnings.push(b.project + ' (' + b.code + '): ไม่มี LineMemo');
      if (b.kind === 'minus') memo = memo.replace(/^Accrued Income/, 'Minus Income');
      if (b.ins && memo.indexOf(INSURANCE) < 0) memo += ' (' + INSURANCE + ')';
      if (!b.code) warnings.push(b.project + ': ไม่มี Code company');
      var L = [];
      if (b.kind === 'income') {
        // ฝั่ง Debit ตามสูตรในฟอร์ม; ฝั่ง Credit = 26 คอลัมน์ตามลำดับ (41120101 Fee เป็นบรรทัดที่ 28)
        var fee = a[FEE], ssf = a[SSF], hl = a[HEALTH], une = a[UNEARNED[0]] + a[UNEARNED[1]] + a[UNEARNED[2]];
        var total = a.reduce(function (s, v) { return s + v; }, 0);
        [['11510102', total - fee - une - ssf - hl], ['11510110', fee], ['11510111', ssf], ['11510112', hl], ['11510113', une]]
          .forEach(function (p) { L.push({ acc: p[0], side: 'D', v: p[1] }); });
        CODES.forEach(function (c, i) { L.push({ acc: c, side: 'C', v: a[i] }); });
        // ชีต Accrued: ยอดติดลบคงติดลบ อยู่ฝั่งเดิม (ไม่กลับ Debit/Credit)
      } else {
        // ชีต Minus: ทุกยอดเขียนเป็นบวก — ติดลบไป Debit, บวกไป Credit; 21710106 = -(E:AA), 21710114 = -(unearned)
        var side = function (acc, x) { return x >= 0 ? { acc: acc, side: 'C', v: x } : { acc: acc, side: 'D', v: -x }; };
        var s1 = 0; for (var i = 0; i <= FEE; i++) s1 += a[i];
        L.push(side('21710106', -s1));
        L.push(side('21710114', -(a[UNEARNED[0]] + a[UNEARNED[1]] + a[UNEARNED[2]])));
        CODES.forEach(function (c, i) { L.push(side(c, a[i])); });
      }
      var deb = 0, cre = 0, n = 0;
      L.forEach(function (l) {
        if (Math.abs(l.v) < 1e-6) return;
        var s = fmt(l.v);
        if (s === '0') return;
        var v = Number(s);
        if (l.side === 'D') deb += v; else cre += v;
        if (v < 0) negatives.push({ project: b.project, code: b.code, acc: l.acc, side: l.side === 'D' ? 'Debit' : 'Credit', v: v });
        lines.push({ acc: l.acc, debit: l.side === 'D' ? s : '', credit: l.side === 'C' ? s : '', memo: memo, project: b.project, code: b.code });
        n++;
      });
      b.lineCount = n; b.debit = deb; b.credit = cre; b.memoOut = memo;
      b.ok = Math.abs(deb - cre) < 0.005;
    });
    var csv = CSV_HEAD + lines.map(function (l, i) {
      return ['1', i + 1, l.acc, l.debit, l.credit, csvField(l.memo), csvField(l.project), '259', csvField(l.code)].join(',');
    }).join('\r\n') + '\r\n';
    return { blocks: blocks, lines: lines, csv: csv, skipped: [], warnings: warnings, negatives: negatives };
  }

  function fileNameFor(res) { return csvName(res, parseInt($('lowRunNo').value, 10) || 1, parseInt($('lowLotNo').value, 10) || 1); }
  function csvName(res, n, k) {
    var projects = []; res.blocks.forEach(function (b) { if (projects.indexOf(b.project) < 0) projects.push(b.project); });
    var tail = projects.length === 1 ? projects[0] : 'Lot ' + k;
    return (n + '.LOW accrued EXP -02_' + tail + '.csv').replace(/[\\/:*?"<>|]/g, '-');
  }

  function render(res) {
    var html = resultHtml(res);
    if (res.mode === 'pending' && res.skipped.length) {
      var sk = {}; res.skipped.forEach(function (r) { sk[r.project + ' (JE ' + r.je + ')'] = true; });
      html += '<div class="ss">ข้าม ' + res.skipped.length + ' แถวที่มี JE Accrue แล้ว: ' + Object.keys(sk).map(esc).join(', ') + '</div>';
    }
    $('lowResult').innerHTML = html;
    $('lowDl').style.display = res.blocks.some(function (b) { return !b.ok; }) ? 'none' : '';
    updateName();
  }
  function resultHtml(res) {
    var bad = res.blocks.filter(function (b) { return !b.ok; });
    var totD = 0, totC = 0; res.blocks.forEach(function (b) { totD += b.debit; totC += b.credit; });
    var typeName = function (b) { return (b.kind === 'minus' ? 'Minus' : 'Accrued') + (b.ins ? ' · Insurance new rate' : ''); };
    var html = '<div class="summary-grid" style="margin-top:12px">' +
      '<div class="sc"><div class="fn">Block (Project + Code company)</div><div class="sr"><span class="l">จำนวน</span><span class="v">' + res.blocks.length + '</span></div></div>' +
      '<div class="sc"><div class="fn">บรรทัดในไฟล์</div><div class="sr"><span class="l">จำนวน</span><span class="v">' + res.lines.length + '</span></div></div>' +
      '<div class="sc"><div class="fn">ยอดรวม</div><div class="sr"><span class="l">Debit</span><span class="v">' + money(totD) + '</span></div><div class="sr"><span class="l">Credit</span><span class="v">' + money(totC) + '</span></div></div>' +
      '</div>';
    html += '<div style="overflow-x:auto;margin-top:12px"><table><thead><tr><th>#</th><th>Project</th><th>Code company</th><th>ประเภท</th><th>แถวที่รวม</th><th>บรรทัด</th><th>Debit</th><th>Credit</th><th>ผลต่าง</th><th>LineMemo</th></tr></thead><tbody>' +
      res.blocks.map(function (b, i) {
        return '<tr><td class="n">' + (i + 1) + '</td><td>' + esc(b.project) + '</td><td>' + esc(b.code) + '</td><td>' + typeName(b) + '</td><td class="n">' + b.rows.length +
          '</td><td class="n">' + b.lineCount + '</td><td class="n">' + money(b.debit) + '</td><td class="n">' + money(b.credit) + '</td>' +
          (b.ok ? '<td class="ok">✓ 0</td>' : '<td class="w">' + money(b.debit - b.credit) + '</td>') + '<td>' + esc(b.memoOut) + '</td></tr>';
      }).join('') + '</tbody></table></div>';
    if (res.negatives.length) {
      html += '<div class="msg" style="display:block;background:var(--prtr-warning-bg);color:var(--prtr-warning-text);border:1px solid var(--prtr-warning)"><b>บรรทัดยอดติดลบ (' + res.negatives.length + ')</b> — ชีต Accrued คงเครื่องหมายลบและฝั่งเดิมไว้ ตรวจก่อนนำเข้า SAP<br>' +
        res.negatives.map(function (n) { return esc(n.project) + ' / ' + esc(n.code) + ': ' + n.acc + ' ' + n.side + ' ' + fmt(n.v); }).join('<br>') + '</div>';
    }
    if (res.warnings.length) html += '<div class="msg err" style="display:block">⚠ ' + res.warnings.map(esc).join('<br>⚠ ') + '</div>';
    if (bad.length) html = '<div class="msg err" style="display:block">❌ Debit ≠ Credit ใน ' + bad.length + ' block — ไม่สร้างไฟล์: ' + bad.map(function (b) { return esc(b.project); }).join(', ') + '</div>' + html;
    return html;
  }
  function updateName() { if (state.result) $('lowFname').textContent = fileNameFor(state.result); }

  function saveCsv(csv, name) {
    var blob = new Blob(['\ufeff' + csv], { type: 'text/csv;charset=utf-8' });
    var url = URL.createObjectURL(blob), a = document.createElement('a');
    a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 5000);
  }
  function download() {
    if (!state.result) return;
    var name = fileNameFor(state.result);
    saveCsv(state.result.csv, name);
    $('lowSaved').textContent = '✅ ดาวน์โหลด "' + name + '" แล้ว — บันทึกไว้ในโฟลเดอร์ 1.Accrue Done (ระวังอย่าทับไฟล์เดิม)';
  }

  // ---- wiring ----
  $('lowFile').addEventListener('change', function (e) { if (e.target.files[0]) loadWorkbook(e.target.files[0]); e.target.value = ''; });
  ['lowIncSheet', 'lowMinusSheet'].forEach(function (id) { $(id).addEventListener('change', refreshPics); });
  Array.prototype.forEach.call(document.querySelectorAll('input[name="lowMode"]'), function (r) {
    r.addEventListener('change', function () {
      $('lowJeWrap').style.display = document.querySelector('input[name="lowMode"]:checked').value === 'je' ? '' : 'none';
    });
  });
  $('lowBuild').addEventListener('click', function () {
    try { state.result = buildLot(); render(state.result); msg('', ''); }
    catch (e) { state.result = null; $('lowResult').innerHTML = ''; $('lowDl').style.display = 'none'; msg('❌ ' + esc(e.message), 'err'); }
  });
  ['lowRunNo', 'lowLotNo'].forEach(function (id) { $(id).addEventListener('input', updateName); });
  $('lowDlBtn').addEventListener('click', download);

  // แท็บบนหัวหน้า: 0 = ครบ loop (หน้าแท็บ 1 + การ์ด CSV), 1 = ฟอร์มเดิม, 2 = LOW CSV จากไฟล์ reconcile
  function showTab(tab) {
    Array.prototype.forEach.call(document.querySelectorAll('.aig-tab'), function (x) { x.classList.toggle('active', x.dataset.tab === tab); });
    $('tabForm').style.display = tab === 'form' || tab === 'loop' ? '' : 'none';
    $('tabLow').style.display = tab === 'low' ? '' : 'none';
    document.body.classList.toggle('loop-mode', tab === 'loop');
    if (window.renderLoop) window.renderLoop();
  }
  Array.prototype.forEach.call(document.querySelectorAll('.aig-tab'), function (t) {
    t.addEventListener('click', function () { showTab(t.dataset.tab); });
  });
  showTab((document.querySelector('.aig-tab.active') || {}).dataset ? document.querySelector('.aig-tab.active').dataset.tab : 'form');

  window.LowCSV = { CODES: CODES, build: buildBlocks, resultHtml: resultHtml, fileName: csvName, save: saveCsv, money: money };

})();
