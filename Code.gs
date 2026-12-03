/**
 * ARRIVE — Fleet Validation Dashboard API (Google Apps Script)
 * الشيت الأساسي: "Validation Monthly Report - 8-9-10" + شيت إضافي (CFG.EXTRA_SPREADSHEET_IDS) "11- 12" بنفس الهيكل
 *
 * التصميم: التجميع يتم هنا (74 ألف صف + 5 آلاف) وليس في المتصفح.
 *   buildSnapshot()  -> يقرأ الأوراق الخام (قراءة فقط) ويكتب JSON مجمّع في ورقة DASH_SNAPSHOT
 *   doGet()          -> يرجّع آخر Snapshot فورًا (سريع) كـ JSON
 * الأوراق الخام لا يتم تعديلها نهائيًا. الورقة الوحيدة المضافة: DASH_SNAPSHOT.
 *
 * التشغيل لأول مرة:
 *   1) الصق الملف في Extensions > Apps Script.
 *   2) شغّل setupAll() مرة واحدة ووافق على الصلاحيات (تبني Snapshot وتنشئ تحديث تلقائي كل ساعة).
 *   3) Deploy > New deployment > Web app (Execute as: Me, Access: Anyone with the link) وانسخ الرابط للداشبورد.
 */

var CFG = {
  SHEETS: { delivery: 'مشاكل التسليم', unconfirmed: 'لم يتم التاكيد', rounds: 'round' },
  SNAPSHOT_SHEET: 'DASH_SNAPSHOT',
  // شيتات إضافية بنفس الهيكل (نفس أسماء الأوراق والأعمدة) — البيانات تُجمَّع مع الشيت الحالي.
  // الشيت الحالي (المربوط به السكريبت) = 8-9-10 ، والإضافي = 11-12
  EXTRA_SPREADSHEET_IDS: ['1Y4uZE2H483xO7TbqDeyom2feBrVV4uSSc0rpxK91A3Q'],
  CHUNK: 40000,              // حد الخلية 50,000 حرف
  VERSION: 1,
  // أسماء الأعمدة (تُقارن بعد تنظيف المسافات وتوحيد الألف/الياء/التاء المربوطة)
  DELIVERY_COLS: {
    date: ['تاريخ السحب'], awb: ['كود البوليصه'], courier: ['اسم المندوب'], branch: ['الفرع'],
    status: ['حاله الشحنه'], final: ['الحالة النهائية'], solve: ['نوع الحل'], emp: ['اسم الموظف'],
    round: ['Round'], cls: ['تصنيف'], note: ['ملاحظات'], inv: ['نتيجة التحقيق'], month: ['month', 'الشهر']
  },
  UNCONF_COLS: {
    date: ['تاريخ السحب'], awb: ['رقم البوليصة'], branch: ['فرع'], emp: ['اسم الموظف'],
    status: ['حالة الشحنة سيستم', 'حالة الشحنه تم سحبها'], review: ['المراجعه'], group: ['ابلاغ على جروب'], month: ['month']
  },
  // ---------- افتراضات غير مؤكدة (راجعها) ----------
  // A1: الإلغاءات = تصنيف يحتوي "الغاء"، مشاكل التسليم = تصنيف يحتوي "تسليم"
  CANCEL_CLASS_RE: /الغاء/, DELIVERY_CLASS_RE: /تسليم/,
  // A2: FAKE في الإلغاءات = ظهور الكلمة في (نتيجة التحقيق / نوع الحل / ملاحظات / حاله الشحنه)
  FAKE_RE: /fake|فيك|فايك/
};

/* ======================= دوال نقية (قابلة للاختبار خارج Apps Script) ======================= */

function normText_(s) {
  return String(s == null ? '' : s).replace(/[ً-ْـ]/g, '')
    .replace(/[أإآ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه')
    .replace(/\s+/g, ' ').trim().toLowerCase();
}
function clean_(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim(); }

function findCols_(headerRow, spec) {
  var norm = headerRow.map(normText_), idx = {}, missing = [];
  Object.keys(spec).forEach(function (k) {
    var found = -1;
    spec[k].forEach(function (a) { if (found < 0) found = norm.indexOf(normText_(a)); });
    if (found < 0) missing.push(k + ' (' + spec[k][0] + ')'); else idx[k] = found;
  });
  return { idx: idx, missing: missing };
}
/** تسمية الشهر: لو العمود نص نستخدمه، ولو تاريخ (قيمة الخلية Date) نستخدم شهر «تاريخ السحب» الفعلي yyyy-mm */
function monthKey_(raw, date) {
  if (Object.prototype.toString.call(raw) === '[object Date]') return date ? date.slice(0, 7) : 'غير محدد';
  return clean_(raw).toUpperCase() || (date ? date.slice(0, 7) : 'غير محدد');
}
function pad2_(n) { n = String(n); return n.length < 2 ? '0' + n : n; }

/** يرجّع yyyy-mm-dd أو '' — يقبل Date أو "2026/08/01" أو "7/29/2026" (M/D/Y) */
function dateKey_(v, fmtDate) {
  if (v == null || v === '') return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v.getTime()) ? '' : fmtDate(v);
  var s = String(v).trim(), m;
  if ((m = s.match(/^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})/))) return m[1] + '-' + pad2_(m[2]) + '-' + pad2_(m[3]);
  if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/))) return m[3] + '-' + pad2_(m[1]) + '-' + pad2_(m[2]);
  return '';
}
function truthy_(v) {
  if (v === true) return 1;
  var s = normText_(v);
  return (s && s !== 'false' && s !== '0' && s !== 'no' && s !== 'لا') ? 1 : 0;
}
function bump_(map, key, n) { map[key] = (map[key] || 0) + (n || 1); }
function addSet_(map, key, val) { (map[key] || (map[key] = {}))[val] = 1; }
function trackMonth_(mr, m, d) {
  if (!d) return;
  var o = mr[m] || (mr[m] = { from: d, to: d });
  if (d < o.from) o.from = d; if (d > o.to) o.to = d;
}

/** ورقة مشاكل التسليم + الإلغاءات (نفس الورقة، التمييز بعمود تصنيف) */
function opsNew_() {
  return { facts: {}, days: {}, uniq: {}, monthRange: {}, otherCls: {},
    q: { rows: 0, blankRows: 0, unclassified: 0, otherClass: 0, finalOther: 0, noDate: 0, roundFilled: 0, noBranch: 0, noEmp: 0 } };
}
function aggregateOps_(values, fmtDate) { var a = opsNew_(); opsAdd_(a, values, fmtDate); return opsFinish_(a); }
/** يضيف ورقة (مصفوفة صفوف بأول صف عناوين) إلى المُجمِّع — يمكن استدعاؤها لعدة شيتات */
function opsAdd_(acc, values, fmtDate) {
  var f = findCols_(values[0] || [], CFG.DELIVERY_COLS);
  var need = ['branch', 'emp', 'final', 'cls'].filter(function (k) { return f.idx[k] == null; });
  if (need.length || (f.idx.month == null && f.idx.date == null))
    throw new Error('Delivery sheet: missing columns -> ' + f.missing.join(', '));
  var c = f.idx, facts = acc.facts, days = acc.days, uniq = acc.uniq, monthRange = acc.monthRange, otherCls = acc.otherCls, q = acc.q;
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var branch = clean_(row[c.branch]), emp = clean_(row[c.emp]), clsRaw = clean_(row[c.cls]);
    var awb = c.awb != null ? clean_(row[c.awb]) : '';
    var date = c.date != null ? dateKey_(row[c.date], fmtDate) : '';
    if (!branch && !emp && !clsRaw && !awb && !date) { q.blankRows++; continue; }
    q.rows++;
    var m = monthKey_(c.month != null ? row[c.month] : '', date);
    if (!date) q.noDate++;
    var cls = normText_(clsRaw), sec;
    if (CFG.CANCEL_CLASS_RE.test(cls)) sec = 'cancel';
    else if (CFG.DELIVERY_CLASS_RE.test(cls)) sec = 'delivery';
    else if (!cls) { sec = 'other'; q.unclassified++; }
    else { sec = 'other'; q.otherClass++; bump_(otherCls, clsRaw, 1); }
    if (!branch) q.noBranch++; if (!emp) q.noEmp++;
    var fin = normText_(row[c.final]), fcode;
    if (/^لم يتم/.test(fin)) fcode = 'noresp'; else if (fin === 'تم الرد') fcode = 'responded'; else { fcode = 'other'; q.finalOther++; }
    var sol = c.solve != null ? clean_(row[c.solve]) : '';
    var ready = /جاهز للاستلام/.test(normText_(sol)) ? 1 : 0;
    var rnd = c.round != null ? clean_(row[c.round]) : '';
    if (rnd) q.roundFilled++;
    var hay = [c.inv, c.solve, c.note, c.status].map(function (i) { return i != null ? normText_(row[i]) : ''; }).join(' | ');
    var fake = CFG.FAKE_RE.test(hay) ? 1 : 0;
    var cr = (fake && c.courier != null) ? clean_(row[c.courier]) : '';
    var key = [m, sec, branch || 'غير محدد بالمصدر', emp || 'غير محدد بالمصدر', rnd, fcode, sol, ready, fake, cr].join('\u0001');
    bump_(facts, key, 1);
    var sk = sec + '|' + m;
    if (date) addSet_(days, sk, date);
    if (awb) addSet_(uniq, sk, awb);
    trackMonth_(monthRange, m, date);
  }
}
function opsFinish_(acc) {
  var facts = acc.facts, days = acc.days, uniq = acc.uniq, monthRange = acc.monthRange, otherCls = acc.otherCls, q = acc.q;
  var out = Object.keys(facts).map(function (k) { var p = k.split('\u0001'); return [p[0], p[1], p[2], p[3], p[4], p[5], p[6], +p[7], +p[8], p[9], facts[k]]; });
  var dayCnt = {}, uniqCnt = {};
  Object.keys(days).forEach(function (k) { dayCnt[k] = Object.keys(days[k]).length; });
  Object.keys(uniq).forEach(function (k) { uniqCnt[k] = Object.keys(uniq[k]).length; });
  return { facts: out, days: dayCnt, uniq: uniqCnt, monthRange: monthRange, otherClasses: otherCls, quality: q };
}

/** ورقة لم يتم التأكيد */
function uncNew_() {
  return { facts: {}, days: {}, uniq: {}, monthRange: {}, q: { rows: 0, blankRows: 0, reviewOther: 0, reviewBlank: 0, noDate: 0 } };
}
function aggregateUnconfirmed_(values, fmtDate) { var a = uncNew_(); uncAdd_(a, values, fmtDate); return uncFinish_(a); }
function uncAdd_(acc, values, fmtDate) {
  var f = findCols_(values[0] || [], CFG.UNCONF_COLS);
  var need = ['branch', 'status', 'review'].filter(function (k) { return f.idx[k] == null; });
  if (need.length || (f.idx.month == null && f.idx.date == null))
    throw new Error('Unconfirmed sheet: missing columns -> ' + f.missing.join(', '));
  var c = f.idx, facts = acc.facts, days = acc.days, uniq = acc.uniq, monthRange = acc.monthRange, q = acc.q;
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var branch = clean_(row[c.branch]), st = clean_(row[c.status]);
    var awb = c.awb != null ? clean_(row[c.awb]) : '';
    var date = c.date != null ? dateKey_(row[c.date], fmtDate) : '';
    if (!branch && !st && !awb && !date) { q.blankRows++; continue; }
    q.rows++;
    var m = monthKey_(c.month != null ? row[c.month] : '', date);
    if (!date) q.noDate++;
    var rv = row[c.review], rev;
    if (rv === true) rev = 'TRUE'; else if (rv === false) rev = 'FALSE';
    else { var t = clean_(rv).toUpperCase(); rev = t === 'TRUE' || t === 'FAKE' ? t : (t ? 'OTHER' : 'BLANK'); }
    if (rev === 'OTHER') q.reviewOther++; if (rev === 'BLANK') q.reviewBlank++;
    var grp = c.group != null ? truthy_(row[c.group]) : 0;
    var emp = c.emp != null ? clean_(row[c.emp]) : '';
    var key = [m, branch || 'غير محدد بالمصدر', emp || 'غير محدد بالمصدر', st || 'غير محدد بالمصدر', rev, grp].join('\u0001');
    bump_(facts, key, 1);
    if (date) addSet_(days, m, date);
    if (awb) addSet_(uniq, m, awb);
    trackMonth_(monthRange, m, date);
  }
}
function uncFinish_(acc) {
  var facts = acc.facts, days = acc.days, uniq = acc.uniq, monthRange = acc.monthRange, q = acc.q;
  var out = Object.keys(facts).map(function (k) { var p = k.split('\u0001'); return [p[0], p[1], p[2], p[3], p[4], +p[5], facts[k]]; });
  var dayCnt = {}, uniqCnt = {};
  Object.keys(days).forEach(function (k) { dayCnt[k] = Object.keys(days[k]).length; });
  Object.keys(uniq).forEach(function (k) { uniqCnt[k] = Object.keys(uniq[k]).length; });
  return { facts: out, days: dayCnt, uniq: uniqCnt, monthRange: monthRange, quality: q };
}

/** ورقة round: صف 1 = أوقات، صف 2 = Round 1..5 + Total، البيانات من الصف 3 */
function aggregateRounds_(values) {
  var hr = -1, i;
  for (i = 0; i < Math.min(values.length, 6); i++) {
    if (values[i].some(function (v) { return normText_(v) === 'round 1'; })) { hr = i; break; }
  }
  if (hr < 0) throw new Error('Rounds sheet: header row with "Round 1" not found');
  var h = values[hr].map(normText_);
  var rc = [1, 2, 3, 4, 5].map(function (n) { return h.indexOf('round ' + n); });
  var tc = h.indexOf('total'), mc = 0, dc = 1;
  var labels = rc.map(function (ci, k) { return ci >= 0 && hr > 0 ? clean_(values[hr - 1][ci]) || ('Round ' + (k + 1)) : 'Round ' + (k + 1); });
  var byM = {}, mismatch = 0;
  for (i = hr + 1; i < values.length; i++) {
    var row = values[i], m = clean_(row[mc]).toUpperCase();
    if (!m) continue;
    var o = byM[m] || (byM[m] = { m: m, r: [0, 0, 0, 0, 0], total: 0, days: 0 });
    var sum = 0;
    rc.forEach(function (ci, k) { var v = ci >= 0 ? Number(row[ci]) || 0 : 0; o.r[k] += v; sum += v; });
    var tot = tc >= 0 ? Number(row[tc]) || 0 : sum;
    if (tc >= 0 && tot !== sum) mismatch++;
    o.total += tot; if (sum > 0) o.days++;
  }
  return { labels: labels, byMonth: Object.keys(byM).map(function (k) { return byM[k]; }), totalMismatchRows: mismatch };
}

function buildSnapshotObject_(sheetValues, fmtDate, nowIso) {
  var ops = aggregateOps_(sheetValues.delivery, fmtDate);
  var unc = aggregateUnconfirmed_(sheetValues.unconfirmed, fmtDate);
  var rounds = sheetValues.rounds ? aggregateRounds_(sheetValues.rounds) : null;
  return snapshotFromAgg_(ops, unc, rounds, nowIso, null);
}
function snapshotFromAgg_(ops, unc, rounds, nowIso, sources) {
  var months = {};
  [ops.monthRange, unc.monthRange].forEach(function (mr) {
    Object.keys(mr).forEach(function (m) {
      var o = months[m] || (months[m] = { m: m, from: mr[m].from, to: mr[m].to });
      if (mr[m].from < o.from) o.from = mr[m].from; if (mr[m].to > o.to) o.to = mr[m].to;
    });
  });
  var monthList = Object.keys(months).map(function (k) { return months[k]; })
    .sort(function (a, b) { return a.from < b.from ? -1 : a.from > b.from ? 1 : 0; });
  return {
    version: CFG.VERSION, generatedAt: nowIso,
    months: monthList,
    opsCols: ['m', 'sec', 'br', 'emp', 'rnd', 'fin', 'sol', 'ready', 'fake', 'cr', 'n'],
    ops: ops.facts,
    uncCols: ['m', 'br', 'emp', 'st', 'rev', 'grp', 'n'],
    unc: unc.facts,
    days: { ops: ops.days, unc: unc.days },
    uniq: { ops: ops.uniq, unc: unc.uniq },
    rounds: rounds,
    sources: sources,
    quality: { ops: ops.quality, unc: unc.quality, otherClasses: ops.otherClasses },
    assumptions: {
      cancelClassRe: String(CFG.CANCEL_CLASS_RE), deliveryClassRe: String(CFG.DELIVERY_CLASS_RE), fakeRe: String(CFG.FAKE_RE)
    }
  };
}

/* ======================= طبقة Apps Script ======================= */

function findSheet_(ss, name) {
  var want = normText_(name), sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) if (normText_(sheets[i].getName()) === want) return sheets[i];
  return null;
}
/** قراءة على دفعات: قراءة الورقة كلها مرة واحدة تفشل (Requested data exceeds the maximum allowed size) */
function readAll_(sh) {
  var lr = sh.getLastRow(), lc = sh.getLastColumn(), STEP = 3000;
  if (lr < 1) return [];
  var out = [];
  for (var r = 1; r <= lr; r += STEP) {
    var n = Math.min(STEP, lr - r + 1);
    var part = sh.getRange(r, 1, n, lc).getValues();
    for (var i = 0; i < part.length; i++) out.push(part[i]);
  }
  return out;
}

/* ---------- تخزين JSON مقسّم على خلايا داخل ورقة ---------- */
function writeJsonSheet_(ss, name, json, hide) {
  var rows = [];
  for (var i = 0; i < json.length; i += CFG.CHUNK) rows.push([json.substr(i, CFG.CHUNK)]);
  var out = findSheet_(ss, name) || ss.insertSheet(name);
  out.clearContents();
  out.getRange(1, 1, 1, 3).setValues([[new Date().toISOString(), rows.length, json.length]]);
  if (rows.length) out.getRange(2, 1, rows.length, 1).setNumberFormat('@').setValues(rows);
  if (hide) { try { out.hideSheet(); } catch (e) {} }
  return rows.length;
}
function readJsonSheet_(ss, name) {
  var out = findSheet_(ss, name);
  if (!out || out.getLastRow() < 2) return null;
  var n = Number(out.getRange(1, 2).getValue());
  return out.getRange(2, 1, n, 1).getValues().map(function (r) { return r[0]; }).join('');
}

/* ---------- دمج نتائج الأجزاء (دالة نقية قابلة للاختبار) ---------- */
function sumInto_(dst, src) { Object.keys(src || {}).forEach(function (k) { dst[k] = (dst[k] || 0) + src[k]; }); }
/** parts: [{facts, days, uniq, monthRange, otherClasses?, quality}] — الأيام/البوالص تُجمع كأعداد؛ التداخل بين الأجزاء يُسجَّل في overlap */
function mergeAgg_(parts, keyLen) {
  var facts = {}, days = {}, uniq = {}, mr = {}, oc = {}, q = {}, overlap = [];
  parts.forEach(function (p) {
    p.facts.forEach(function (r) {
      var k = r.slice(0, keyLen).join('\u0001');
      facts[k] = (facts[k] || 0) + r[keyLen];
    });
    [['days', days], ['uniq', uniq]].forEach(function (pair) {
      Object.keys(p[pair[0]] || {}).forEach(function (k) {
        if (pair[1][k] != null) overlap.push(pair[0] + ':' + k);
        pair[1][k] = (pair[1][k] || 0) + p[pair[0]][k];
      });
    });
    Object.keys(p.monthRange || {}).forEach(function (m) {
      var o = mr[m] || (mr[m] = { from: p.monthRange[m].from, to: p.monthRange[m].to });
      if (p.monthRange[m].from < o.from) o.from = p.monthRange[m].from;
      if (p.monthRange[m].to > o.to) o.to = p.monthRange[m].to;
    });
    sumInto_(oc, p.otherClasses); sumInto_(q, p.quality);
  });
  var out = Object.keys(facts).map(function (k) { var a = k.split('\u0001'); return a.slice(0, keyLen).map(function (v, i) { return v; }).concat([facts[k]]); });
  return { facts: out, days: days, uniq: uniq, monthRange: mr, otherClasses: oc, quality: q, overlap: overlap };
}
/** facts تُخزَّن نصوصًا؛ نعيد الأعمدة الرقمية لأرقام بعد الدمج */
function mergeOps_(parts) { var m = mergeAgg_(parts, 10); m.facts.forEach(function (r) { r[7] = +r[7]; r[8] = +r[8]; }); return m; }
function mergeUnc_(parts) { var m = mergeAgg_(parts, 6); m.facts.forEach(function (r) { r[5] = +r[5]; }); return m; }

/* ---------- البناء على خطوات (كل خطوة تنتهي في أقل من 6 دقائق) ---------- */
function bookAt_(i) { return i === 0 ? SpreadsheetApp.getActiveSpreadsheet() : SpreadsheetApp.openById(CFG.EXTRA_SPREADSHEET_IDS[i - 1]); }
function buildSteps_() {
  var steps = [], n = 1 + (CFG.EXTRA_SPREADSHEET_IDS || []).length;
  for (var i = 0; i < n; i++) { steps.push({ t: 'part', book: i, kind: 'ops' }); steps.push({ t: 'part', book: i, kind: 'unc' }); }
  steps.push({ t: 'merge' });
  return steps;
}
function partName_(i, kind) { return 'DASH_PART_' + i + '_' + kind; }

function runPart_(step) {
  var book = bookAt_(step.book), tz = book.getSpreadsheetTimeZone();
  var fmt = function (d) { return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); };
  var sh = findSheet_(book, step.kind === 'ops' ? CFG.SHEETS.delivery : CFG.SHEETS.unconfirmed);
  if (!sh) throw new Error('Source sheet not found in: ' + book.getName() + ' (' + step.kind + ')');
  var res = step.kind === 'ops' ? aggregateOps_(readAll_(sh), fmt) : aggregateUnconfirmed_(readAll_(sh), fmt);
  res.source = book.getName();
  res.quality = res.quality || {};
  writeJsonSheet_(SpreadsheetApp.getActiveSpreadsheet(), partName_(step.book, step.kind), JSON.stringify(res), true);
}
function runMerge_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), steps = buildSteps_(), opsP = [], uncP = [], sources = {};
  steps.forEach(function (st) {
    if (st.t !== 'part') return;
    var js = readJsonSheet_(ss, partName_(st.book, st.kind));
    if (!js) throw new Error('Missing part: ' + partName_(st.book, st.kind) + ' — run buildSnapshot() again');
    var o = JSON.parse(js);
    (st.kind === 'ops' ? opsP : uncP).push(o);
    var s = sources[st.book] || (sources[st.book] = { name: o.source });
    s[st.kind === 'ops' ? 'opsRows' : 'uncRows'] = (o.quality && o.quality.rows) || 0;
  });
  var ops = mergeOps_(opsP), unc = mergeUnc_(uncP);
  var sr = findSheet_(ss, CFG.SHEETS.rounds), rounds = sr ? aggregateRounds_(readAll_(sr)) : null;
  var list = Object.keys(sources).map(function (k) { return sources[k]; });
  var snap = snapshotFromAgg_(ops, unc, rounds, new Date().toISOString(), list);
  snap.quality.overlap = ops.overlap.concat(unc.overlap);   // أيام/بوالص مكررة بين الشيتين (يجب أن تكون فارغة)
  var json = JSON.stringify(snap), chunks = writeJsonSheet_(ss, CFG.SNAPSHOT_SHEET, json, false);
  SpreadsheetApp.flush();
  return { ok: true, chunks: chunks, chars: json.length, sources: list, overlap: snap.quality.overlap.length };
}

var PROP_STEP = 'BUILD_STEP', PROP_TRY = 'BUILD_TRY', PROP_ERR = 'BUILD_ERROR';
/** ينفّذ الخطوات المتبقية؛ يتوقف قبل نفاد الوقت ويجدول نفسه للاستكمال بعد دقيقة.
 *  قبل كل خطوة تُجدول «شبكة أمان» بعد 7 دقائق، فلو انقطع التنفيذ (Timed Out) يستكمل تلقائيًا من آخر خطوة منتهية. */
function runSteps_() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) throw new Error('Another build is running');
  try {
    var props = PropertiesService.getScriptProperties(), steps = buildSteps_(), t0 = Date.now(), last = null;
    var cur = Number(props.getProperty(PROP_STEP) || 0);
    while (cur < steps.length) {
      // لا نبدأ خطوة جديدة بعد مرور 150 ثانية
      if (cur > 0 && Date.now() - t0 > 150000) break;
      var tries = (props.getProperty(PROP_TRY) || '').split(':'), n = tries[0] === String(cur) ? Number(tries[1]) + 1 : 1;
      if (n > 3) {
        props.setProperty(PROP_ERR, 'Step ' + cur + ' failed/timed out ' + (n - 1) + ' times');
        clearContinue_(); throw new Error('Build stopped: step ' + cur + ' did not finish after 3 attempts');
      }
      props.setProperty(PROP_TRY, cur + ':' + n);
      scheduleContinue_(7 * 60 * 1000);          // شبكة أمان
      var st = steps[cur];
      if (st.t === 'part') runPart_(st); else last = runMerge_();
      cur++; props.setProperty(PROP_STEP, String(cur));
    }
    if (cur >= steps.length) { props.deleteProperty(PROP_STEP); props.deleteProperty(PROP_TRY); props.deleteProperty(PROP_ERR); clearContinue_(); return last || { ok: true }; }
    scheduleContinue_(60 * 1000);
    return { ok: true, pending: true, step: cur, of: steps.length };
  } finally { lock.releaseLock(); }
}
function clearContinue_() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'buildContinue') ScriptApp.deleteTrigger(t); });
}
function scheduleContinue_(ms) { clearContinue_(); ScriptApp.newTrigger('buildContinue').timeBased().after(ms).create(); }
function buildContinue() {
  clearContinue_();
  try { return runSteps_(); }
  catch (err) {
    // القفل مشغول (تنفيذ آخر يعمل الآن): نعيد المحاولة بعد دقيقتين بدل أن تموت السلسلة
    if (String(err && err.message) === 'Another build is running') { scheduleContinue_(120 * 1000); return { ok: true, waiting: true }; }
    throw err;
  }
}
/** بناء جديد من الصفر (يدوي / كل ساعة) */
function buildSnapshot() {
  var props = PropertiesService.getScriptProperties();
  props.deleteProperty(PROP_STEP); props.deleteProperty(PROP_TRY); props.deleteProperty(PROP_ERR);
  return runSteps_();
}
/** من الداشبورد: يبدأ البناء في الخلفية ولا ينتظره */
function startBuildAsync_() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty(PROP_ERR)) { props.deleteProperty(PROP_STEP); props.deleteProperty(PROP_TRY); props.deleteProperty(PROP_ERR); }   // بناء سابق فشل: نبدأ من جديد
  if (props.getProperty(PROP_STEP) != null) return false;   // بناء جارٍ
  props.setProperty(PROP_STEP, '0');
  scheduleContinue_(5 * 1000);
  return true;
}

/** هل يوجد بناء جارٍ (خطوات متبقية)؟ */
function isBuilding_() {
  var p = PropertiesService.getScriptProperties();
  return p.getProperty(PROP_STEP) != null && !p.getProperty(PROP_ERR);
}
function readSnapshot_() { return readJsonSheet_(SpreadsheetApp.getActiveSpreadsheet(), CFG.SNAPSHOT_SHEET); }

function doGet(e) {
  var body, warn = '';
  try {
    // ?action=refresh -> يبدأ إعادة البناء في الخلفية (يستغرق عدة دقائق) ويرجّع آخر Snapshot متاح فورًا
    if (e && e.parameter && e.parameter.action === 'refresh') { warn = startBuildAsync_() ? 'build-started' : 'build-in-progress'; }
    var json = readSnapshot_();
    body = json
      ? '{"ok":true' + (warn ? ',"warn":"' + warn + '"' : '') + ',"building":' + (isBuilding_() ? 'true' : 'false') + ',"data":' + json + '}'
      : JSON.stringify({ ok: false, error: 'snapshot-missing: run setupAll() or buildSnapshot()' });
  } catch (err) { body = JSON.stringify({ ok: false, error: String(err && err.message || err) }); }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

function installHourlyTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'buildSnapshot') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('buildSnapshot').timeBased().everyHours(1).create();
}
function setupAll() { var r = buildSnapshot(); installHourlyTrigger(); return r; }
