const CAPACITY = 150;
const START = new Date('2026-11-30T00:00:00+08:00');
const END = new Date('2026-12-30T00:00:00+08:00');
const RESPONSE_SHEET = '表單回覆 1';
const HEADERS = ['時間戳記','葷素','Call name','中文名','所屬社','所屬社（扶輪/扶青）','本年度最大職稱（您希望我們怎麼稱呼您）','關於您的身份','所屬地區','請提供您的匯款碼（匯款帳號後五碼）','第 9 欄','ACT009報名識別碼'];
const CLUBS = ['桃園扶青社','桃園東南扶青社','桃園福宏扶青社','桃園西門扶青社','航空城扶青社','八德陽德扶青社','桃園蘆竹扶青社','桃園自強扶青社','桃園 ROTEX 扶青社','桃園智德開南扶青社'];
function doGet() {
  const page = HtmlService.createTemplateFromFile('Registration');
  page.clubs = CLUBS;
  return page.evaluate().setTitle('ACT-009 線上報名')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function spreadsheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('未設定試算表');
  return SpreadsheetApp.openById(id);
}
function responseSheet_() {
  const sheet = spreadsheet_().getSheetByName(RESPONSE_SHEET);
  if (!sheet) throw new Error('找不到報名總表');
  return sheet;
}
function checkHeaders_(sheet) {
  const headers = sheet.getRange(1,1,1,HEADERS.length).getDisplayValues()[0];
  if (HEADERS.some((header,i) => header !== headers[i])) throw new Error('報名欄位尚未完成設定');
}
function activeRows_(sheet) {
  return sheet.getLastRow() < 2 ? [] : sheet.getRange(2,1,sheet.getLastRow()-1,HEADERS.length).getValues().filter(row => row[0] !== '');
}
function availability_(rows) {
  const remaining = Math.max(0,CAPACITY - rows.length);
  const now = new Date();
  return {count: rows.length, remaining, open: now >= START && now < END && remaining > 0};
}
function getAvailability() {
  const sheet = responseSheet_();
  checkHeaders_(sheet);
  return availability_(activeRows_(sheet));
}
function clean_(value, max, required) {
  const text = String(value == null ? '' : value).trim();
  if ((required && !text) || text.length > max || /[\r\n\u0000-\u001f]/.test(text)) throw new Error('請確認所有報名欄位');
  return text;
}
function choice_(value, options) {
  if (!options.includes(value)) throw new Error('請確認選項');
  return value;
}
function safeCell_(text) {
  return /^[=+\-@']/.test(text) ? "'" + text : text;
}
function validate_(data) {
  if (!data || data.website || data.consent !== true) throw new Error('請確認報名資料與個資告知');
  const token = clean_(data.token,36,true);
  if (!/^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(token)) throw new Error('報名識別碼無效，請重新整理');
  const region = choice_(data.region,['3501','3502','其他']);
  const member = choice_(data.identity,['扶青社友','扶輪社友','來賓']);
  const club = choice_(data.club,[...CLUBS,'其他']);
  const other = clean_(data.other,80,club === '其他' && member !== '來賓');
  if (club !== '其他' && region !== '3502') throw new Error('請確認所屬地區及社別');
  const remittance = clean_(data.remittance,5,true);
  if (!/^\d{5}$/.test(remittance)) throw new Error('匯款帳號後五碼必須為五位數字');
  return {token, region, member, club, other, remittance,
    diet:choice_(data.diet,['葷食','素食']), callName:clean_(data.callName,50,true),
    name:clean_(data.name,50,true), role:clean_(data.role,80,false)};
}
function submitRegistration(data) {
  const registration = validate_(data);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('目前報名較多，請稍後重試');
  try {
    const sheet = responseSheet_();
    checkHeaders_(sheet);
    const rows = activeRows_(sheet);
    const existing = rows.find(row => row[11] === registration.token);
    if (existing) return {ok:true, token:registration.token, ...availability_(rows)};
    if (!availability_(rows).open) throw new Error('報名已截止或額滿');
    const r = registration;
    const row = [new Date(),r.diet,r.callName,r.name,r.club,r.other,r.role,r.member,r.region,r.remittance,'',r.token];
    const next = sheet.getLastRow()+1;
    if (next > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(),1);
    sheet.getRange(next,2,1,HEADERS.length-1).setNumberFormat('@');
    sheet.getRange(next,1,1,HEADERS.length).setValues([row.map(value => typeof value === 'string' ? safeCell_(value) : value)]);
    SpreadsheetApp.flush();
    return {ok:true, token:r.token, ...availability_([...rows,row])};
  } finally { lock.releaseLock(); }
}
// Run only in the Apps Script editor, as the sheet owner. Private functions
// cannot be called by google.script.run.
function setupRegistration_() {
  const book = spreadsheet_();
  const sheet = responseSheet_();
  const headers = sheet.getRange(1,1,1,HEADERS.length).getDisplayValues()[0];
  if (HEADERS.slice(0,11).some((header,i) => header !== headers[i])) throw new Error('既有回覆欄位不符，停止設定');
  if (headers[11] !== HEADERS[11]) {
    if (headers[11] || sheet.getRange(2,12,Math.max(1,sheet.getMaxRows()-1),1).getDisplayValues().some(row => row[0])) throw new Error('L 欄已有資料，請先確認');
    sheet.getRange(1,12).setValue(HEADERS[11]);
  }
  checkHeaders_(sheet);
  const skipped = [];
  for (const club of CLUBS) {
    const target = book.getSheetByName(club);
    if (!target || target.getLastRow() !== 1 || target.getLastColumn() !== 7) { skipped.push(club); continue; }
    const expected = ['時間戳記','葷素','Call name','中文名','所屬社','若所屬社選「其他」，請填寫社名','本年度最大職稱'];
    if (target.getRange(1,1,1,7).getDisplayValues()[0].some((v,i)=>v!==expected[i])) { skipped.push(club); continue; }
    if (target.getMaxRows() < CAPACITY + 1) target.insertRowsAfter(target.getMaxRows(),CAPACITY+1-target.getMaxRows());
    target.getRange('A2').setFormula('=IFNA(FILTER(\'表單回覆 1\'!A2:G,\'表單回覆 1\'!E2:E="'+club+'"),"")');
  }
  SpreadsheetApp.flush();
  console.log('已設定；需人工確認的社別：' + skipped.join('、'));
}
