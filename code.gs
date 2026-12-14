const SHEET_NAME = 'সদস্য নিবন্ধন';
const SETTINGS_SHEET = 'সেটিংস';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('এসএসসি ও সমমাননা ব্যাচ ৯৫')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['নিবন্ধন নম্বর','তারিখ','নাম','পিতার নাম','বিদ্যালয়','পাসের সাল','ঠিকানা','মোবাইল','ইমেইল','পেশা','অংশগ্রহণ','পেমেন্ট মাধ্যম','ট্রানজেকশন/জমার বিবরণ','ফি','পেমেন্ট অবস্থা']);
  }
  let cfg = ss.getSheetByName(SETTINGS_SHEET);
  if (!cfg) {
    cfg = ss.insertSheet(SETTINGS_SHEET);
    cfg.getRange('A1:B3').setValues([
      ['সেটিংস','মান'],
      ['নিবন্ধন ফি',1000],
      ['অ্যাডমিন পিন','123456']
    ]);
    cfg.getRange('A1:B1').setFontWeight('bold');
  }
  return 'সেটআপ সম্পন্ন। সেটিংস শিটে গিয়ে ডিফল্ট অ্যাডমিন PIN অবশ্যই পরিবর্তন করুন।';
}

function getPublicConfig() {
  const cfg = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETTINGS_SHEET);
  if (!cfg) throw new Error('প্রথমে setup() চালান।');
  return {fee: Number(cfg.getRange('B2').getValue()) || 1000};
}

function submitRegistration(form) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) throw new Error('প্রথমে setup() চালান।');
  if (!form || !form.name || !form.mobile || !form.school) throw new Error('নাম, মোবাইল ও বিদ্যালয়ের নাম আবশ্যক।');
  const fee = getPublicConfig().fee;
  const id = 'B95-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyMMdd-HHmmss') + '-' + Math.floor(100 + Math.random()*900);
  sh.appendRow([
    id, new Date(), clean_(form.name), clean_(form.father), clean_(form.school),
    clean_(form.year), clean_(form.address), clean_(form.mobile), clean_(form.email),
    clean_(form.profession), clean_(form.attend), clean_(form.method), clean_(form.paymentInfo),
    fee, 'যাচাই অপেক্ষমাণ'
  ]);
  return {id:id, fee:fee};
}

function adminLogin(pin) {
  const cfg = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETTINGS_SHEET);
  if (!cfg) throw new Error('প্রথমে setup() চালান।');
  const saved = String(cfg.getRange('B3').getValue());
  if (String(pin) !== saved) throw new Error('PIN সঠিক নয়।');
  return getAdminData();
}

function getAdminData() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const rows = sh.getDataRange().getValues();
  const data = rows.slice(1).map((r, i) => ({
    row: i + 2, id:r[0], date:r[1] ? Utilities.formatDate(new Date(r[1]), Session.getScriptTimeZone(), 'dd-MM-yyyy') : '',
    name:r[2], school:r[4], mobile:r[7], method:r[11], fee:r[13], status:r[14]
  }));
  return {members:data, total:data.length,
    paid:data.filter(x=>x.status==='অনুমোদিত').length,
    pending:data.filter(x=>x.status!=='অনুমোদিত').length,
    collected:data.filter(x=>x.status==='অনুমোদিত').reduce((s,x)=>s+(Number(x.fee)||0),0)};
}

function adminUpdate(pin, action, value) {
  const cfg = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETTINGS_SHEET);
  if (String(pin) !== String(cfg.getRange('B3').getValue())) throw new Error('অনুমতি নেই।');
  if (action === 'fee') {
    const amount = Number(value);
    if (!Number.isFinite(amount) || amount < 0) throw new Error('সঠিক ফি লিখুন।');
    cfg.getRange('B2').setValue(amount);
  } else if (action === 'approve') {
    const row = Number(value);
    if (row < 2) throw new Error('সঠিক সদস্য নির্বাচন করুন।');
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME).getRange(row,15).setValue('অনুমোদিত');
  } else if (action === 'pending') {
    const row = Number(value);
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME).getRange(row,15).setValue('যাচাই অপেক্ষমাণ');
  }
  return getAdminData();
}

function clean_(v) {
  return String(v || '').trim().replace(/[<>]/g, '');
}
