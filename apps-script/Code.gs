/**
 * আমার ডায়েরি — গুগল শিট ব্যাকআপ ও পিন লক
 * গুগল শিট > Extensions > Apps Script এ পুরোটা পেস্ট করে setup চালান।
 */
var DATA = 'ডায়েরি';
var LOCK = 'তালা';
var COLS = [
  ['id','ID'], ['date','তারিখ ও সময়'], ['title','শিরোনাম'], ['mood','মনের অবস্থা'],
  ['highlight','উল্লেখযোগ্য ঘটনা'], ['happened','কী হলো'], ['happy','আনন্দের'], ['sad','দুঃখের'],
  ['death','কেউ মারা গেছেন?'], ['deathNote','মৃত্যুর বিবরণ'],
  ['breakfast','সকালের নাস্তা'], ['lunch','দুপুরের খাবার'], ['dinner','রাতের খাবার'], ['snacks','অন্যান্য খাবার'],
  ['weather','আবহাওয়া'], ['health','শরীর'], ['prayer','নামাজ/প্রার্থনা'],
  ['people','দেখা/কথা'], ['learned','শিখলাম'], ['thanks','কৃতজ্ঞতা'], ['tomorrow','আগামীকাল'],
  ['note','আরও কথা'], ['tags','ট্যাগ'], ['fav','প্রিয়'], ['deleted','মুছে ফেলা'],
  ['created','created'], ['updated','updated'], ['photo','photo'], ['saved','saved']
];

function props_() { return PropertiesService.getScriptProperties(); }

function setup() {
  var ss = SpreadsheetApp.getActive();
  if (!props_().getProperty('PIN')) props_().setProperty('PIN', '1964');
  props_().setProperty('SS', ss.getId());
  dataSheet_();
  var lock = ss.getSheetByName(LOCK) || ss.insertSheet(LOCK);
  lock.getRange('B2').setValue('🔒 ডায়েরি লক করা আছে').setFontSize(20);
  lock.getRange('B3').setValue('উপরের মেনু: 📔 ডায়েরি > পিন দিয়ে খুলুন');
  lock.setColumnWidth(2, 380);
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'lockOnOpen') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('lockOnOpen').forSpreadsheet(ss).onOpen().create();
  lockNow();
}

function dataSheet_() {
  var ss = SpreadsheetApp.openById(props_().getProperty('SS'));
  var sh = ss.getSheetByName(DATA) || ss.insertSheet(DATA, 0);
  // নতুন শিটে ২৬টি কলাম থাকে, তাই দরকার হলে বাড়িয়ে নিই
  var max = sh.getMaxColumns();
  if (max < COLS.length) sh.insertColumnsAfter(max, COLS.length - max);
  if (sh.getRange(1, COLS.length).getValue() !== COLS[COLS.length - 1][1]) {
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS.map(function (c) { return c[1]; })])
      .setFontWeight('bold').setBackground('#e9e5ff');
    sh.setFrozenRows(1);
    sh.hideColumns(1);
    sh.hideColumns(COLS.length - 3, 4);
  }
  return sh;
}

/* ---------- শিট লক ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('📔 ডায়েরি')
    .addItem('পিন দিয়ে খুলুন', 'showPinPad')
    .addItem('এখনই লক করুন', 'lockNow')
    .addToUi();
}

function lockOnOpen() { lockNow(); showPinPad(); }

function lockNow() {
  var ss = SpreadsheetApp.getActive();
  var lock = ss.getSheetByName(LOCK);
  if (!lock) return;
  lock.showSheet();
  ss.setActiveSheet(lock);
  ss.getSheetByName(DATA).hideSheet();
}

function showPinPad() {
  var html = '<style>body{font-family:sans-serif;text-align:center;margin:0}' +
    '#d{font-size:34px;letter-spacing:12px;height:46px}#g{display:grid;grid-template-columns:repeat(3,70px);gap:8px;justify-content:center}' +
    'button{height:56px;font-size:24px;border:0;border-radius:14px;background:#ece9ff;cursor:pointer}#m{color:#c00;height:22px}</style>' +
    '<div id="d">○○○○</div><div id="m"></div><div id="g"></div>' +
    '<script>var p="",busy=false;["1","2","3","4","5","6","7","8","9","C","0","⌫"].forEach(function(k){var b=document.createElement("button");b.textContent=k;b.onclick=function(){press(k)};g.appendChild(b)});' +
    'document.onkeydown=function(e){if(/^[0-9]$/.test(e.key))press(e.key);if(e.key==="Backspace")press("⌫")};' +
    'function draw(){d.textContent="●●●●".slice(0,p.length)+"○○○○".slice(p.length)}' +
    'function press(k){if(busy)return;m.textContent="";if(k==="C")p="";else if(k==="⌫")p=p.slice(0,-1);else if(p.length<4)p+=k;draw();' +
    'if(p.length===4){busy=true;google.script.run.withSuccessHandler(function(r){if(r==="ok"){google.script.host.close()}else{busy=false;p="";draw();m.textContent=r}})' +
    '.withFailureHandler(function(){busy=false;p="";draw();m.textContent="সমস্যা হয়েছে"}).unlockSheet(p)}}<\/script>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(280).setHeight(360), '🔒 পিন দিন');
}

function unlockSheet(pin) {
  var r = checkPin_(pin);
  if (r !== 'ok') return r === 'LOCKED' ? '১০ মিনিট পরে চেষ্টা করুন' : 'পিন মিলছে না';
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(DATA);
  sh.showSheet();
  ss.setActiveSheet(sh);
  ss.getSheetByName(LOCK).hideSheet();
  return 'ok';
}

/* ---------- পিন যাচাই: ১০ বার ভুল হলে ১০ মিনিট বন্ধ ---------- */
function checkPin_(pin) {
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('fails') || 0);
  if (fails >= 10) return 'LOCKED';
  if (String(pin) !== props_().getProperty('PIN')) {
    cache.put('fails', String(fails + 1), 600);
    return 'PIN';
  }
  cache.remove('fails');
  return 'ok';
}

/* ---------- অ্যাপের সাথে সিঙ্ক ---------- */
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() { return out_({ ok: true, app: 'amar-diary' }); }

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    var req = JSON.parse(e.postData.contents);
    var auth = checkPin_(req.pin);
    if (auth !== 'ok') return out_({ ok: false, error: auth });
    if (req.action === 'ping') return out_({ ok: true });
    if (req.action === 'changePin') {
      if (!/^\d{4}$/.test(req.newPin)) return out_({ ok: false, error: 'BAD_PIN' });
      props_().setProperty('PIN', req.newPin);
      return out_({ ok: true });
    }
    if (req.action === 'sync') return out_(sync_(req.entries || [], Number(req.since) || 0));
    return out_({ ok: false, error: 'UNKNOWN' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// শুরুতে ' দিলে শিট কোনো লেখাকে ফর্মুলা বা তারিখে বদলায় না
function cell_(v) {
  if (typeof v === 'string') return v ? "'" + v.slice(0, 49000) : '';
  return v === undefined || v === null ? '' : v;
}

function sync_(incoming, since) {
  var sh = dataSheet_();
  var now = Date.now();
  var last = sh.getLastRow();
  var rows = last > 1 ? sh.getRange(2, 1, last - 1, COLS.length).getValues() : [];
  var idx = {};
  COLS.forEach(function (c, i) { idx[c[0]] = i; });
  var at = {};
  rows.forEach(function (r, i) { at[r[idx.id]] = i; });

  incoming.forEach(function (en) {
    if (!en || !en.id) return;
    var i = at[en.id];
    if (i !== undefined && Number(rows[i][idx.updated]) >= Number(en.updated)) return;
    if (i === undefined) { i = rows.length; at[en.id] = i; }
    en.saved = now;
    var values = COLS.map(function (c) { return cell_(en[c[0]]); });
    if (i + 2 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 500);
    sh.getRange(i + 2, 1, 1, COLS.length).setValues([values]);
    rows[i] = COLS.map(function (c) { return en[c[0]] === undefined ? '' : en[c[0]]; });
  });

  var entries = rows.filter(function (r) { return r[idx.id] && Number(r[idx.saved]) > since; }).map(function (r) {
    var o = {};
    COLS.forEach(function (c, i) { if (c[0] !== 'saved') o[c[0]] = r[i]; });
    o.fav = o.fav === true;
    o.deleted = o.deleted === true;
    o.created = Number(o.created);
    o.updated = Number(o.updated);
    return o;
  });
  return { ok: true, entries: entries, now: now - 1 };
}
