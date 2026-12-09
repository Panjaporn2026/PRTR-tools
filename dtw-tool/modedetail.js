// ══════════════════════════════════════════════════════
//  UI: แท็บโหมด + โหมด "จาก Detail (สูตร GL)" + โหมด "เติมเลข invoice กลับ"
//  Client Profile (CardCode ของแต่ละ Cost Center, กลุ่มพิเศษ, Series) จำไว้ใน localStorage ของเบราว์เซอร์นี้
//  เท่านั้น — ไม่ฝังในเว็บ (ข้อมูลลูกค้า) ส่งออก/นำเข้าเป็นไฟล์ .json ได้
// ══════════════════════════════════════════════════════

(function () {
  function $(id) { return document.getElementById(id); }
  function h(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function money(n) { return (Number(n) || 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
  function status(el, html, cls) { el.className = 'mapping-status show' + (cls ? ' ' + cls : ''); el.innerHTML = html; }
  function ab(file) { return file.arrayBuffer(); }
  function wire(dropId, inputId, fn) {
    var d = $(dropId), inp = $(inputId);
    d.addEventListener('click', function () { inp.click(); });
    d.addEventListener('dragover', function (e) { e.preventDefault(); d.classList.add('dragover'); });
    d.addEventListener('dragleave', function () { d.classList.remove('dragover'); });
    d.addEventListener('drop', function (e) { e.preventDefault(); d.classList.remove('dragover'); fn(e.dataTransfer.files); });
    inp.addEventListener('change', function (e) { fn(e.target.files); e.target.value = ''; });
  }
  function dlLink(bytes, name, label, mime) {
    var url = URL.createObjectURL(new Blob([bytes], { type: mime || 'application/octet-stream' }));
    return '<a href="' + url + '" download="' + h(name) + '">⬇ ' + h(label || name) + '</a>';
  }
  var XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  var MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

  // ── แท็บ ──────────────────────────────────────────────────────────────────────────────────
  var MODES = { detail: 'modeDetail', gl: 'modeGL', fill: 'modeFill' };
  Array.prototype.forEach.call(document.querySelectorAll('.mode-tab'), function (b) {
    b.addEventListener('click', function () {
      Array.prototype.forEach.call(document.querySelectorAll('.mode-tab'), function (x) { x.classList.toggle('active', x === b); });
      Object.keys(MODES).forEach(function (k) { $(MODES[k]).style.display = k === b.dataset.mode ? '' : 'none'; });
      if (b.dataset.mode === 'fill') fillProfiles();
    });
  });

  // ── Profile ในเบราว์เซอร์ ─────────────────────────────────────────────────────────────────
  var PKEY = 'dtwDetailProfile:';
  function loadProfile(key) { try { return JSON.parse(localStorage.getItem(PKEY + key)) || null; } catch (e) { return null; } }
  function saveProfile(key, p) { try { p.updated = new Date().toISOString(); localStorage.setItem(PKEY + key, JSON.stringify(p)); } catch (e) {} }
  function profileKeys() { var k = []; for (var i = 0; i < localStorage.length; i++) { var n = localStorage.key(i); if (n.indexOf(PKEY) === 0) k.push(n.slice(PKEY.length)); } return k.sort(); }

  // ══════════ โหมด Detail ══════════
  var S = { tpl: null, det: null, key: '', profile: null, old: [], oldSel: {}, oldPO: {}, built: null };

  async function useTpl(buf, name, isUser, reload) {
    var t = await readDTWTemplate(buf, name, { remember: isUser });
    if (!isUser && !reload && S.tpl && S.tpl.isUser) return;        // ผู้ใช้อัปโหลดเองระหว่างโหลดแม่แบบ -> ใช้ของผู้ใช้
    t.isUser = reload && S.tpl ? S.tpl.isUser : isUser; S.tpl = t;
    if (isUser || !S.tplBuf || !S.tpl.isUser) { S.tplBuf = buf; S.tplName = name; }
    isUser = t.isUser;
    var d = S.tpl.d, cards = Object.keys(d.cards);
    var memNote = '<div style="font-size:12px;color:#666;margin-top:4px">' + h(dmStatusText()) + ' <a href="#" onclick="clearDtwMemory();return false" style="color:#999">ล้างข้อมูลที่จำไว้</a></div>';
    status($('dTplStatus'), (isUser ? '✅ ' + h(name) + ' — ใบในไฟล์ ' + S.tpl.fileHeads + ' ใบ' : '✅ ใช้แม่แบบในเว็บ + ข้อมูลลูกค้าที่จำไว้ (อัปโหลดไฟล์ DTW เดือนก่อนแทนได้ ไม่บังคับ)') +
      ', ลูกค้า ' + cards.length + ' ราย' + (cards.length <= 12 ? ' (' + cards.map(function (c) { return h(c + ' ' + d.cards[c].name); }).join(', ') + ')' : '') +
      '<br>Series Vat ' + h(d.seriesVat || '-') + ' · Memo ' + h(d.seriesMemo || '(ไม่มีใบ Memo)') + ' · บัญชี Memo ' + h(d.memoAccount || '-') +
      (S.tpl.remembered && (S.tpl.remembered.outsource || S.tpl.remembered.cards) ? '<br>💾 จำข้อมูลจากไฟล์นี้ไว้ในเบราว์เซอร์แล้ว — ครั้งหน้าไม่ต้องอัปโหลดอีก' : '') + memNote, 'ms-ok');
    $('dDetSection').classList.remove('disabled');
    afterLoad();
  }
  wire('dTplDrop', 'dTplInput', async function (files) {
    var f = files[0]; if (!f) return;
    try {
      status($('dTplStatus'), '⏳ กำลังอ่าน...', '');
      var buf = await ab(f), bp = dmTryRememberBP(buf, f.name);
      if (bp) {
        if (S.tplBuf) await useTpl(S.tplBuf, S.tplName, false, true); else await useTpl(await dmFetchTemplate(), '', false, true);
        $('dTplStatus').insertAdjacentHTML('afterbegin', '<div>' + bp.note + '</div>');
        return;
      }
      await useTpl(buf, f.name, true);
    } catch (e) { S.tpl = null; status($('dTplStatus'), '❌ ' + h(e.message), 'ms-err'); }
  });
  (async function () {   // แม่แบบในเว็บ + ข้อมูลลูกค้าที่จำไว้ -- โหลดอัตโนมัติ
    try { await dmReady; await useTpl(await dmFetchTemplate(), '', false); }
    catch (e) { if (!S.tpl) status($('dTplStatus'), 'ℹ️ ' + h(e.message), 'ms-warn'); }
  })();

  wire('dDetDrop', 'dDetInput', async function (files) {
    var f = files[0]; if (!f) return;
    try {
      status($('dDetStatus'), '⏳ กำลังอ่านและคำนวณสูตร...', '');
      S.det = await parseDetailGL(await ab(f), f.name);
      var det = S.det, pend = det.people.filter(function (p) { return dbIsPending(p.po); });
      var bad = det.people.filter(function (p) { return p.hc != null && Math.abs(Object.keys(p.gl).reduce(function (s, k) { return s + p.gl[k]; }, 0) - p.hc) > 0.005; });
      status($('dDetStatus'), (bad.length ? '⚠️ ' : '✅ ') + h(f.name) + ' — ' + det.sheets.map(function (s) { return h(s.name) + ' ' + s.people.length + ' คน'; }).join(', ') +
        (det.month ? ' · เดือน ' + MONTHS[det.month.m - 1] + ' ' + det.month.y : ' · ไม่พบเดือนในไฟล์ (เลือกเองในข้อ 3)') +
        (pend.length ? '<br>Pending PO ' + pend.length + ' คน (ไม่ใส่ใน DTW): ' + pend.map(function (p) { return h(p.alt); }).join(', ') : '') +
        (bad.length ? '<br>ผลรวมบัญชี GL ไม่เท่ายอดก่อน VAT ' + bad.length + ' คน: ' + bad.slice(0, 10).map(function (p) { return h(p.alt); }).join(', ') : '') +
        (det.warnings.length ? '<br>' + det.warnings.map(h).join('<br>') : ''), bad.length ? 'ms-warn' : 'ms-ok');
      afterLoad();
    } catch (e) { S.det = null; status($('dDetStatus'), '❌ ' + h(e.message), 'ms-err'); }
  });

  function customerKey() {
    var m = S.tpl && /DTW_(.+?)_[A-Za-z]+\d{4}/.exec(S.tpl.fileName);
    if (m) return m[1].toUpperCase();
    var p = S.det && S.det.people[0];
    return p && p.project ? p.project.toUpperCase() : 'DEFAULT';
  }

  function afterLoad() {
    if (!S.tpl || !S.det) return;
    S.key = customerKey();
    var d = S.tpl.d, saved = loadProfile(S.key) || {};
    var p = { cardCodes: saved.cardCodes || {}, groups: saved.groups || [], seriesVat: saved.seriesVat || d.seriesVat || '', seriesMemo: saved.seriesMemo || d.seriesMemo || '', memoAccount: saved.memoAccount || d.memoAccount || '' };
    ccList().forEach(function (cc) {
      if (p.cardCodes[cc] && !d.cards[p.cardCodes[cc]]) { var b0 = dmBPFind(p.cardCodes[cc]) || (dmProjMapRows() || []).filter(function (r) { return r[1] === p.cardCodes[cc]; }).map(function (r) { return dmProjToBP({ code: r[1], name: r[2], taxId: r[3], address: r[4] }); })[0]; if (b0) d.cards[b0['BP Code']] = dbCardFromBP(b0, S.tpl); }
      if (!p.cardCodes[cc] && String(cc || "").trim()) {   // ไฟล์ Project -> BP: BP ของโปรเจคที่คนใน Cost Center นี้สังกัด แล้วเทียบชื่อบริษัทกับ Cost Center
        var pm = projCandidates(cc), pk = pm.length === 1 ? pm[0] : null, ncc = dbNormName(cc);
        if (!pk && pm.length > 1 && ncc) {
          var eq = pm.filter(function (x) { return dbNormName(x.name) === ncc; });
          if (eq.length !== 1) eq = pm.filter(function (x) { var n = dbNormName(x.name); return n.indexOf(ncc) >= 0 || ncc.indexOf(n) >= 0; });
          if (eq.length === 1) pk = eq[0];
        }
        if (!pk && pm.length > 1) { var inMem = pm.filter(function (x) { return d.cards[x.code] && !d.cards[x.code].fromBP; }); if (inMem.length === 1) pk = inMem[0]; }
        pm.forEach(function (x) { if (!d.cards[x.code]) d.cards[x.code] = dbCardFromBP(dmProjToBP(x), S.tpl); });
        if (pk) p.cardCodes[cc] = pk.code;
      }
      if (!p.cardCodes[cc]) p.cardCodes[cc] = dbGuessCard(cc, d.cards);
      if (!p.cardCodes[cc]) { var b = dmBPFind(cc); if (b) { d.cards[b['BP Code']] = d.cards[b['BP Code']] || dbCardFromBP(b, S.tpl); p.cardCodes[cc] = b['BP Code']; } }
    });
    S.profile = p;
    $('dProfileNote').innerHTML = 'Profile <b>' + h(S.key) + '</b> ' + (saved.updated ? '(ใช้ค่าที่จำไว้เมื่อ ' + h(saved.updated.slice(0, 10)) + ')' : '(ครั้งแรก — ตรวจ CardCode และกลุ่มพิเศษให้ถูกก่อน)') + ' · จำไว้ในเบราว์เซอร์นี้เท่านั้น';
    var mo = S.det.month || nextMonth(d.lastBookM);
    $('dMonth').value = mo ? mo.y + '-' + dbPad2(mo.m) : '';
    $('dSerVat').value = p.seriesVat; $('dSerMemo').value = p.seriesMemo; $('dMemoAcct').value = p.memoAccount;
    renderCardMap(); renderGroups();
    ['dSetSection', 'dBackSection', 'dPrevSection'].forEach(function (id) { $(id).classList.remove('disabled'); });
    $('dPreview').innerHTML = '';
  }
  function nextMonth(mmyy) { var m = /^(\d{2})(\d{2})$/.exec(mmyy || ''); if (!m) return null; var mo = +m[1] + 1, y = 2000 + +m[2]; if (mo > 12) { mo = 1; y++; } return { m: mo, y: y }; }
  // BP ที่เป็นไปได้ของ Cost Center นี้ จากไฟล์ Project -> BP (ตาม Project ของคนใน Cost Center นั้น + ชื่อ Cost Center เอง)
  function projCandidates(cc) {
    if (typeof dmProjFind !== 'function') return [];
    var all = S.det.people.concat.apply(S.det.people, S.old.map(function (o) { return o.det.people; }));
    var keys = {}, out = [], seen = {};
    all.forEach(function (x) { if (x.costCenter === cc && x.project) keys[String(x.project).trim().toUpperCase()] = 1; });
    keys[String(cc || '').trim().toUpperCase()] = 1;
    Object.keys(keys).forEach(function (k) { dmProjFind(k).forEach(function (x) { if (!seen[x.code]) { seen[x.code] = 1; out.push(x); } }); });
    return out;
  }
  function ccList() {
    var all = S.det.people.concat.apply(S.det.people, S.old.map(function (o) { return o.det.people; }));
    var seen = {}, out = [];
    all.forEach(function (p) { if (!dbIsPending(p.po) || S.oldPO[p.uid]) { if (!(p.costCenter in seen)) { seen[p.costCenter] = 1; out.push(p.costCenter); } } });
    return out;
  }
  function persist() { if (S.key && S.profile) saveProfile(S.key, S.profile); }

  function renderCardMap() {
    var d = S.tpl.d, codes = Object.keys(d.cards);
    $('dCardMap').innerHTML = '<table class="preview-table"><thead><tr><th>Cost Center ใน Detail</th><th>CardCode</th></tr></thead><tbody>' +
      ccList().map(function (cc) {
        var cur = S.profile.cardCodes[cc] || '';
        return '<tr><td>' + (cc ? h(cc) : '<i>(ว่าง)</i>') + '</td><td><select data-cc="' + h(cc) + '"><option value="">— เลือก —</option>' +
          codes.map(function (c) { return '<option value="' + h(c) + '"' + (c === cur ? ' selected' : '') + '>' + h(c + ' — ' + d.cards[c].name) + '</option>'; }).join('') + '</select></td></tr>';
      }).join('') + '</tbody></table><div class="muted" style="margin-top:4px">Cost Center ว่างได้ถ้าคนนั้นอยู่ในกลุ่มพิเศษ (ใช้ CardCode ของคนอื่นในกลุ่ม)</div>';
    Array.prototype.forEach.call($('dCardMap').querySelectorAll('select'), function (sel) {
      sel.addEventListener('change', function () { S.profile.cardCodes[sel.dataset.cc] = sel.value; persist(); });
    });
  }

  function renderGroups() {
    var g = S.profile.groups;
    $('dGroups').innerHTML = g.length ? '<table class="preview-table"><thead><tr><th>เงื่อนไข</th><th>ค่า</th><th>Reference No. (NumAtCard)</th><th>คนในกลุ่ม</th><th></th></tr></thead><tbody>' +
      g.map(function (x, i) {
        var n = S.det.people.filter(function (p) { return dbGroupRule(p, [x]) === 0; }).length;
        return '<tr><td><select data-i="' + i + '" data-k="type"><option value="sheet"' + (x.type === 'sheet' ? ' selected' : '') + '>ชื่อชีตมีคำว่า</option><option value="prefix"' + (x.type === 'prefix' ? ' selected' : '') + '>Alternate ID ขึ้นต้นด้วย</option></select></td>' +
          '<td><input data-i="' + i + '" data-k="value" value="' + h(x.value) + '"></td><td><input data-i="' + i + '" data-k="ref" value="' + h(x.ref) + '"></td><td class="num">' + n + '</td>' +
          '<td><button class="btn-sm" data-del="' + i + '" type="button">ลบ</button></td></tr>';
      }).join('') + '</tbody></table>' : '<div class="muted">ไม่มี — ทุกคนแยกใบตามคน + PO + Line Manager</div>';
    Array.prototype.forEach.call($('dGroups').querySelectorAll('[data-k]'), function (el) {
      el.addEventListener('change', function () { S.profile.groups[+el.dataset.i][el.dataset.k] = el.value.trim(); persist(); setTimeout(renderGroups, 0); });
    });
    Array.prototype.forEach.call($('dGroups').querySelectorAll('[data-del]'), function (el) {
      el.addEventListener('click', function () { S.profile.groups.splice(+el.dataset.del, 1); persist(); renderGroups(); });
    });
  }
  $('dAddGroup').addEventListener('click', function () { if (!S.profile) return; S.profile.groups.push({ type: 'sheet', value: '', ref: '' }); renderGroups(); });
  [['dSerVat', 'seriesVat'], ['dSerMemo', 'seriesMemo'], ['dMemoAcct', 'memoAccount']].forEach(function (x) {
    $(x[0]).addEventListener('change', function () { if (S.profile) { S.profile[x[1]] = $(x[0]).value.trim(); persist(); } });
  });
  $('dProfExport').addEventListener('click', function () {
    if (!S.profile) return;
    var a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([JSON.stringify({ customer: S.key, profile: S.profile }, null, 2)], { type: 'application/json' }));
    a.download = 'DTW_PROFILE_' + S.key + '.json'; a.click();
  });
  $('dProfImportBtn').addEventListener('click', function () { $('dProfImport').click(); });
  $('dProfImport').addEventListener('change', async function (e) {
    var f = e.target.files[0]; e.target.value = ''; if (!f || !S.tpl || !S.det) return;
    try {
      var j = JSON.parse(await f.text()), p = j.profile || j;
      S.profile.cardCodes = Object.assign(S.profile.cardCodes, p.cardCodes || {});
      S.profile.groups = p.groups || S.profile.groups;
      ['seriesVat', 'seriesMemo', 'memoAccount'].forEach(function (k) { if (p[k]) S.profile[k] = p[k]; });
      persist(); afterLoad();
    } catch (err) { alert('อ่านไฟล์ profile ไม่ได้: ' + err.message); }
  });

  // ── ใบย้อนเดือน ──────────────────────────────────────────────────────────────────────────
  wire('dOldDrop', 'dOldInput', async function (files) {
    for (var i = 0; i < files.length; i++) {
      var f = files[i];
      try {
        var det = await parseDetailGL(await ab(f), f.name);
        if (!det.month) throw new Error('ไม่พบเดือนของไฟล์ (เช่น "Month: September 2026" หรือชื่อไฟล์ ...September 2026)');
        det.people.forEach(function (p) { p.month = det.month; });
        S.old = S.old.filter(function (o) { return o.name !== f.name; }).concat([{ name: f.name, det: det }]);
      } catch (e) { status($('dOldStatus'), '❌ ' + h(f.name) + ': ' + h(e.message), 'ms-err'); return; }
    }
    status($('dOldStatus'), '✅ ' + S.old.map(function (o) { return h(o.name) + ' (' + MONTHS[o.det.month.m - 1] + ' ' + o.det.month.y + ')'; }).join(', '), 'ms-ok');
    renderOld(); if (S.tpl && S.det) renderCardMap();
  });

  function oldCandidates() {
    var out = [];
    S.old.forEach(function (o) {
      o.det.people.forEach(function (p) {
        var amt = p.hc != null ? p.hc : Object.keys(p.gl).reduce(function (s, k) { return s + p.gl[k]; }, 0);
        if (p.invoiceNo || (Math.abs(amt) < 0.005 && Math.abs(p.reim) < 0.005)) return;
        out.push({ p: p, amt: amt, id: p.uid, file: o.name });
      });
    });
    return out;
  }
  function renderOld() {
    var c = oldCandidates();
    if (!S.old.length) { $('dOldBody').innerHTML = ''; return; }
    if (!c.length) { $('dOldBody').innerHTML = '<div class="ok-box">ไม่มีแถวที่ยังไม่ออก invoice ในไฟล์ที่อัพโหลด</div>'; return; }
    c.forEach(function (x) { if (!(x.id in S.oldSel)) S.oldSel[x.id] = !dbIsPending(x.p.po); });
    $('dOldBody').innerHTML = '<div class="scroll-box"><table class="preview-table"><thead><tr><th></th><th>เดือน</th><th>Alternate ID</th><th>ชื่อ</th><th>PO</th><th class="num">ยอดก่อน VAT</th><th class="num">เบิกคืน</th></tr></thead><tbody>' +
      c.map(function (x) {
        var pend = dbIsPending(x.p.po), po = S.oldPO[x.id] || '';
        return '<tr><td><input type="checkbox" data-sel="' + h(x.id) + '"' + (S.oldSel[x.id] ? ' checked' : '') + (pend && !po ? ' disabled' : '') + '></td><td>' + dbMMYY(x.p.month) + '</td><td>' + h(x.p.alt) + '</td><td>' + h(x.p.name) + '</td><td>' +
          (pend ? '<input data-po="' + h(x.id) + '" value="' + h(po) + '" placeholder="Pending PO — กรอกเลข PO">' : h(x.p.po)) + '</td><td class="num">' + money(x.amt) + '</td><td class="num">' + money(x.p.reim) + '</td></tr>';
      }).join('') + '</tbody></table></div>' +
      '<div class="sub-title">TaxDate ของใบย้อนเดือน (ต้องเลือก)</div><div class="radio-row"><label><input type="radio" name="dTaxDate" value="doc"> สิ้นเดือนปัจจุบัน (เท่า DocDate)</label><label><input type="radio" name="dTaxDate" value="book"> สิ้นเดือนของค่าใช้จ่าย</label></div>' +
      '<div class="sub-title">ไฟล์ของใบย้อนเดือน (ต้องเลือก)</div><div class="radio-row"><label><input type="radio" name="dBackMode" value="append"> ต่อท้ายใน DTW เดือนนี้</label><label><input type="radio" name="dBackMode" value="separate"> แยกไฟล์ _Pending (DocNum เริ่ม 1 ใหม่)</label></div>';
    Array.prototype.forEach.call($('dOldBody').querySelectorAll('[data-sel]'), function (el) { el.addEventListener('change', function () { S.oldSel[el.dataset.sel] = el.checked; }); });
    Array.prototype.forEach.call($('dOldBody').querySelectorAll('[data-po]'), function (el) {
      el.addEventListener('change', function () {
        var id = el.dataset.po, v = el.value.trim(); S.oldPO[id] = v; S.oldSel[id] = !!v;
        var cb = $('dOldBody').querySelector('[data-sel="' + id.replace(/"/g, '\\"') + '"]'); if (cb) { cb.disabled = !v; cb.checked = !!v; }
        if (S.tpl && S.det) renderCardMap();
      });
    });
  }
  function radio(name) { var el = document.querySelector('input[name="' + name + '"]:checked'); return el ? el.value : ''; }

  // ── สร้าง + ตรวจสอบ + ดาวน์โหลด ───────────────────────────────────────────────────────────
  $('dBtnPreview').addEventListener('click', async function () {
    var out = $('dPreview');
    try {
      if (!S.tpl || !S.det) throw new Error('อัพโหลดไฟล์ข้อ 1 และ 2 ก่อน');
      var mv = /^(\d{4})-(\d{2})$/.exec($('dMonth').value); if (!mv) throw new Error('เลือกเดือนของ DTW ในข้อ 3');
      var docMonth = { m: +mv[2], y: +mv[1] }, P = S.profile;
      if (!P.seriesVat) throw new Error('กรอก Series ใบกำกับภาษี (Vat) ในข้อ 3');
      var errors = [], warns = [];
      var g = groupDetailInvoices(S.det.people.map(function (p) { var q = Object.assign({}, p); delete q.month; return q; }), P);
      errors = errors.concat(g.errors); warns = warns.concat(g.warnings);
      // ใบย้อนเดือน
      var sel = oldCandidates().filter(function (x) { return S.oldSel[x.id] && (!dbIsPending(x.p.po) || S.oldPO[x.id]); });
      var gOld = null, taxMode = 'doc', backMode = '';
      if (sel.length) {
        taxMode = radio('dTaxDate'); backMode = radio('dBackMode');
        if (!taxMode) throw new Error('เลือก TaxDate ของใบย้อนเดือนในข้อ 4 ก่อน');
        if (!backMode) throw new Error('เลือกว่าจะต่อท้ายหรือแยกไฟล์ใบย้อนเดือนในข้อ 4 ก่อน');
        var po = {}; sel.forEach(function (x) { if (S.oldPO[x.id]) po[x.p.uid] = S.oldPO[x.id]; });
        gOld = groupDetailInvoices(sel.map(function (x) { return x.p; }), P, { poOverride: po });
        errors = errors.concat(gOld.errors.map(function (e) { return '[ย้อนเดือน] ' + e; })); warns = warns.concat(gOld.warnings);
      }
      if (P.seriesMemo === '' && g.invoices.concat(gOld ? gOld.invoices : []).some(function (i) { return Math.abs(i.reim) > 0.004; })) errors.push('มียอดเบิกคืนแต่ยังไม่ได้กรอก Series ใบ Memo ในข้อ 3');
      var set = { docMonth: docMonth, bookMonth: docMonth, taxDate: 'doc', seriesVat: P.seriesVat, seriesMemo: P.seriesMemo, memoAccount: P.memoAccount };
      var mainInv = g.invoices.concat(gOld && backMode === 'append' ? gOld.invoices : []);
      var b1 = buildDetailDTWRows(mainInv, S.tpl, Object.assign({}, set, { taxDate: 'doc' }));
      if (gOld && backMode === 'append' && taxMode === 'book') {   // ใบย้อนเดือนที่ต่อท้าย: TaxDate = สิ้นเดือนค่าใช้จ่าย
        var nMain = b1.heads.filter(function (x) { return g.invoices.indexOf(x.inv) >= 0; }).length;
        b1.heads.forEach(function (x, i) { if (i >= nMain) x.vals.TaxDate = dbYmd(dbMonthEnd(x.inv.month.m, x.inv.month.y)); });
      }
      var b2 = gOld && backMode === 'separate' ? buildDetailDTWRows(gOld.invoices, S.tpl, Object.assign({}, set, { taxDate: taxMode })) : null;
      warns = warns.concat(b1.warnings, b2 ? b2.warnings : []);
      out.innerHTML = renderCheck(g, b1, b2, errors, warns);
      if (errors.length) return;
      // ไฟล์
      var monthName = MONTHS[docMonth.m - 1] + docMonth.y, links = [];
      var x1 = await writeDetailDTWXlsx(S.tpl, b1), ht = buildDTWTxt(S.tpl.head, b1.heads), lt = buildDTWTxt(S.tpl.line, b1.lines);
      links.push(dlLink(x1, 'DTW_' + S.key + '_' + monthName + '.xlsx', null, XLSX_MIME), dlLink(ht.bytes, 'Head.txt'), dlLink(lt.bytes, 'Line.txt'));
      var repl = Object.assign({}, ht.replaced, lt.replaced);
      if (b2) {
        var months = []; gOld.invoices.forEach(function (i) { var t = MONTHS[i.month.m - 1].slice(0, 3); if (months.indexOf(t) < 0) months.push(t); });
        var nm = 'DTW_' + S.key + '_' + months.join('-') + gOld.invoices[0].month.y + '_Pending';
        var x2 = await writeDetailDTWXlsx(S.tpl, b2), ht2 = buildDTWTxt(S.tpl.head, b2.heads), lt2 = buildDTWTxt(S.tpl.line, b2.lines);
        links.push(dlLink(x2, nm + '.xlsx', null, XLSX_MIME), dlLink(ht2.bytes, 'Head_Pending.txt'), dlLink(lt2.bytes, 'Line_Pending.txt'));
        repl = Object.assign(repl, ht2.replaced, lt2.replaced);
      }
      var rk = Object.keys(repl);
      out.innerHTML += '<div class="dl-row">' + links.join('') + '</div>' +
        '<div class="muted" style="margin-top:6px">Head.txt / Line.txt: คั่นด้วย tab, encoding cp874 (ภาษาไทย Windows), หัวตาราง 2 แถว' +
        (b2 ? ' · ใบย้อนเดือนแยกไฟล์: เก็บไว้ในโฟลเดอร์ "DTW ย้อนเดือน" แล้วเปลี่ยนชื่อเป็น Head.txt / Line.txt ก่อน import' : '') + '</div>' +
        (rk.length ? '<div class="warn-box">ตัวอักษรที่ cp874 ไม่รองรับ ถอดเป็น ASCII แล้ว: ' + rk.map(function (c) { return h(c) + ' → ' + h(repl[c]); }).join(', ') + '</div>' : '');
    } catch (e) { out.innerHTML = '<div class="warn-box err">❌ ' + h(e.message) + '</div>'; }
  });

  function renderCheck(g, b1, b2, errors, warns) {
    var all = b1.heads.concat(b2 ? b2.heads : []);
    var vat = all.filter(function (x) { return x.kind === 'vat'; }), memo = all.filter(function (x) { return x.kind === 'memo'; });
    var preVat = vat.reduce(function (s, x) { return s + x.inv.totalBeforeVat; }, 0);
    // กระทบยอด: ยอดก่อน VAT ใน DTW เทียบ Detail (เฉพาะแถวที่ใส่ใน DTW)
    var inPeople = []; g.invoices.forEach(function (i) { inPeople = inPeople.concat(i.people); });
    var detTotal = inPeople.reduce(function (s, p) { return s + (p.hc != null ? p.hc : 0); }, 0);
    var mainPre = g.invoices.reduce(function (s, i) { return s + i.totalBeforeVat; }, 0);
    var badP = inPeople.filter(function (p) { return p.hc != null && Math.abs(Object.keys(p.gl).reduce(function (s, k) { return s + p.gl[k]; }, 0) - p.hc) > 0.005; });
    if (badP.length) errors.push('ยอดตามบัญชี GL ไม่เท่ายอดก่อน VAT ใน Detail: ' + badP.slice(0, 15).map(function (p) { return p.alt + ' (' + p.sheet + ' แถว ' + p.row + ')'; }).join(', '));
    var byGL = {}; b1.lines.concat(b2 ? b2.lines : []).forEach(function (l) { byGL[l.vals.AccountCode] = (byGL[l.vals.AccountCode] || 0) + l.vals.Price; });
    var html = '<div class="stat-row">' +
      '<div class="stat-card"><b>' + vat.length + '</b>ใบกำกับภาษี (Vat)</div><div class="stat-card"><b>' + memo.length + '</b>ใบ Memo</div>' +
      '<div class="stat-card"><b>' + money(preVat) + '</b>ยอดก่อน VAT</div><div class="stat-card"><b>' + money(memo.reduce(function (s, x) { return s + x.vals.DocTotal; }, 0)) + '</b>ยอด Memo</div>' +
      '<div class="stat-card"><b>' + g.pending.length + '</b>Pending PO (ข้าม)</div></div>';
    html += (Math.abs(mainPre - detTotal) < 0.005 && !badP.length
      ? '<div class="ok-box">✅ ยอดก่อน VAT เดือนนี้ ' + money(mainPre) + ' = ยอดใน Detail (ไม่รวม Pending) ' + money(detTotal) + ' ส่วนต่าง 0 · รายคนตรงทุกคน</div>'
      : '<div class="warn-box err">❌ ยอดก่อน VAT ใน DTW ' + money(mainPre) + ' ไม่เท่า Detail ' + money(detTotal) + '</div>');
    if (errors.length) html += '<div class="warn-box err">❌ ต้องแก้ก่อนดาวน์โหลด:<br>' + errors.map(h).join('<br>') + '</div>';
    if (warns.length) html += '<div class="warn-box">⚠️ ' + warns.map(h).join('<br>') + '</div>';
    if (g.pending.length) html += '<div class="warn-box">Pending PO ไม่ใส่ใน DTW (รอทำใบย้อนเดือน): ' + g.pending.map(function (p) { return h(p.alt + ' ' + p.name); }).join(', ') + '</div>';
    html += '<div class="sub-title">ยอดรวมต่อบัญชี</div><table class="preview-table"><thead><tr><th>AccountCode</th><th class="num">ยอด</th></tr></thead><tbody>' +
      Object.keys(byGL).sort().map(function (k) { return '<tr><td>' + h(k) + '</td><td class="num">' + money(byGL[k]) + '</td></tr>'; }).join('') + '</tbody></table>';
    html += '<div class="sub-title">รายการใบ</div><div class="scroll-box"><table class="preview-table"><thead><tr><th>ไฟล์</th><th>DocNum</th><th>ประเภท</th><th>CardCode</th><th>Ref</th><th>PO</th><th>ผู้ติดต่อ</th><th>BookM</th><th class="num">คน</th><th class="num">ยอดก่อน VAT</th><th class="num">DocTotal</th></tr></thead><tbody>' +
      [['DTW', b1], ['_Pending', b2]].filter(function (x) { return x[1]; }).map(function (x) {
        return x[1].heads.map(function (r) {
          var v = r.vals;
          return '<tr><td>' + x[0] + '</td><td>' + v.DocNum + '</td><td>' + (r.kind === 'memo' ? 'Memo' : 'Vat') + '</td><td>' + h(v.CardCode) + '</td><td>' + h(v.NumAtCard) + '</td><td>' + h(r.inv.po) + '</td><td>' + h(v.U_Contact || '') + '</td><td>' + h(v.U_BookM || '') +
            '</td><td class="num">' + r.inv.people.length + '</td><td class="num">' + money(r.kind === 'memo' ? v.DocTotal : r.inv.totalBeforeVat) + '</td><td class="num">' + money(v.DocTotal) + '</td></tr>';
        }).join('');
      }).join('') + '</tbody></table></div>';
    return html;
  }

  // ══════════ โหมด เติมเลข invoice กลับ ══════════
  var F = { det: null, sap: null, sapName: '' };
  function fillProfiles() {
    var keys = profileKeys(), sel = $('fProfile'), cur = sel.value;
    var guess = F.det && F.det.people[0] ? F.det.people[0].project.toUpperCase() : '';
    sel.innerHTML = '<option value="">(ไม่มีกลุ่มพิเศษ)</option>' + keys.map(function (k) { return '<option value="' + h(k) + '">' + h(k) + '</option>'; }).join('');
    sel.value = cur && keys.indexOf(cur) >= 0 ? cur : (keys.indexOf(guess) >= 0 ? guess : (keys.length === 1 ? keys[0] : ''));
  }
  wire('fDetDrop', 'fDetInput', async function (files) {
    var f = files[0]; if (!f) return;
    try {
      status($('fDetStatus'), '⏳ กำลังอ่าน...', '');
      F.det = await parseDetailGL(await ab(f), f.name);
      var blank = F.det.people.filter(function (p) { return !p.invoiceNo; }).length;
      var noCol = F.det.sheets.filter(function (s) { return !s.cols.inv; }).map(function (s) { return s.name; });
      status($('fDetStatus'), '✅ ' + h(f.name) + ' — ' + F.det.people.length + ' คน, INVOICE ว่าง ' + blank + ' คน' + (F.det.month ? ' · เดือน ' + MONTHS[F.det.month.m - 1] + ' ' + F.det.month.y : '') +
        (noCol.length ? '<br>⚠️ ชีตที่ไม่มีคอลัมน์ INVOICE: ' + noCol.map(h).join(', ') : ''), noCol.length ? 'ms-warn' : 'ms-ok');
      if (F.det.month) $('fBook').value = dbMMYY(F.det.month);
      $('fSapSection').classList.remove('disabled'); fillProfiles();
      if (F.sap) $('fRunSection').classList.remove('disabled');
    } catch (e) { F.det = null; status($('fDetStatus'), '❌ ' + h(e.message), 'ms-err'); }
  });
  wire('fSapDrop', 'fSapInput', async function (files) {
    var f = files[0]; if (!f) return;
    try {
      var wb = XLSX.read(await ab(f), { type: 'array', cellDates: true }), err = null;
      for (var i = 0; i < wb.SheetNames.length; i++) {
        try { F.sap = parseSapExport(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[i]], { header: 1, raw: true, defval: null })); err = null; break; }
        catch (e) { err = e; }
      }
      if (err) throw err;
      F.sapName = f.name;
      var c = F.sap.cols;
      status($('fSapStatus'), '✅ ' + h(f.name) + ' — ' + F.sap.rows.length + ' เอกสาร' + (c.book == null ? ' · ไม่มีคอลัมน์ Book Month' : '') + (c.type == null ? ' · ไม่มีคอลัมน์ Doc Type' : ''), 'ms-ok');
      if (F.det) $('fRunSection').classList.remove('disabled');
    } catch (e) { F.sap = null; status($('fSapStatus'), '❌ ' + h(e.message), 'ms-err'); }
  });

  $('fBtnMatch').addEventListener('click', async function () {
    var out = $('fResult');
    try {
      if (!F.det || !F.sap) throw new Error('อัพโหลดไฟล์ข้อ 1 และ 2 ก่อน');
      var prof = loadProfile($('fProfile').value) || { groups: [], cardCodes: {} };
      var book = fbMMYY($('fBook').value.trim()); if (!/^\d{4}$/.test(book)) throw new Error('กรอก Book Month เป็น MMYY เช่น 1126');
      var scope = radio('fScope');
      // แถว Pending PO: ในโหมดเดือนปกติไม่ได้ออก invoice → ข้าม ; โหมดย้อนเดือนนับรวม (จับคู่ด้วยยอด)
      var people = F.det.people.filter(function (p) { return scope === 'all' || !p.invoiceNo; });
      var po = {}; if (scope === 'blank') people.forEach(function (p) { if (dbIsPending(p.po)) po[p.uid] = 'NOPO-' + p.alt; });
      var g = groupDetailInvoices(people, { cardCodes: prof.cardCodes || {}, groups: prof.groups || [] }, { poOverride: po });
      var docs = [];
      g.invoices.forEach(function (inv) {
        if (inv.lines.length) docs.push({ kind: 'vat', amount: inv.totalBeforeVat, inv: inv, book: book });
        if (Math.abs(inv.reim) > 0.004) docs.push({ kind: 'memo', amount: inv.reim, inv: inv, book: book });
      });
      var m = matchSapNumbers(docs, F.sap), W = {}, ok = 0;
      m.result.forEach(function (r) {
        if (!r.no) return; ok++;
        r.doc.inv.people.forEach(function (p) {
          var sh = F.det.sheets.filter(function (s) { return s.name === p.sheet; })[0], c = r.doc.kind === 'memo' ? sh.cols.memo : sh.cols.inv;
          if (!c) return;
          (W[p.sheet] = W[p.sheet] || []).push({ addr: dgColLet(c) + p.row, value: r.no });
        });
      });
      var bad = m.result.filter(function (r) { return !r.no; });
      var html = '<div class="stat-row"><div class="stat-card"><b>' + docs.length + '</b>ใบที่คำนวณจาก Detail</div><div class="stat-card"><b>' + ok + '</b>จับคู่ได้</div><div class="stat-card"><b>' + bad.length + '</b>จับคู่ไม่ได้ (ไม่เติม)</div><div class="stat-card"><b>' + m.unusedSap.length + '</b>เลขใน SAP ที่ไม่ได้ใช้</div></div>';
      if (bad.length) html += '<div class="warn-box">⚠️ ใบที่ไม่เติมเลข (ตรวจเอง):<br>' + bad.map(function (r) { return h((r.doc.kind === 'memo' ? 'Memo ' : 'Vat ') + r.doc.inv.ref + ' ยอด ' + money(r.doc.amount) + ' — ' + r.status); }).join('<br>') + '</div>';
      if (m.unusedSap.length) html += '<div class="warn-box">เลขใน SAP ที่ไม่ตรงกับใบใดเลย: ' + m.unusedSap.slice(0, 30).map(function (s) { return h(s.no + ' (' + money(s.amount) + ')'); }).join(', ') + '</div>';
      html += '<div class="scroll-box"><table class="preview-table"><thead><tr><th>ประเภท</th><th>Ref</th><th>PO</th><th class="num">คน</th><th class="num">ยอดก่อน VAT</th><th>เลขเอกสาร</th><th>สถานะ</th></tr></thead><tbody>' +
        m.result.map(function (r) { return '<tr><td>' + (r.doc.kind === 'memo' ? 'Memo' : 'Vat') + '</td><td>' + h(r.doc.inv.ref) + '</td><td>' + h(/^NOPO-/.test(r.doc.inv.po) ? 'Pending PO' : r.doc.inv.po) + '</td><td class="num">' + r.doc.inv.people.length + '</td><td class="num">' + money(r.doc.amount) + '</td><td>' + h(r.no) + '</td><td>' + h(r.status) + '</td></tr>'; }).join('') + '</tbody></table></div>';
      var res = await writeFillBack(F.det, W);
      if (res.conflicts.length) html += '<div class="warn-box">⚠️ เซลล์ที่มีค่าอยู่แล้ว ไม่ทับ (' + res.conflicts.length + '):<br>' + res.conflicts.slice(0, 30).map(h).join('<br>') + '</div>';
      html += '<div class="ok-box">เติมเลข ' + res.written + ' เซลล์ (คอลัมน์ INVOICE / MEMO เท่านั้น ส่วนอื่นของไฟล์ไม่เปลี่ยน)' +
        (scope === 'blank' && Object.keys(po).length ? ' · แถว Pending PO ยังต้องแก้คอลัมน์ PO เป็นเลข PO จริงเอง' : '') + '</div>';
      html += '<div class="dl-row">' + dlLink(res.bytes, F.det.fileName, 'ดาวน์โหลด ' + F.det.fileName, XLSX_MIME) + '</div>';
      out.innerHTML = html;
    } catch (e) { out.innerHTML = '<div class="warn-box err">❌ ' + h(e.message) + '</div>'; }
  });
})();
