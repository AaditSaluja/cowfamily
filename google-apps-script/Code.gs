// Deploy as a web app running as the sheet owner. Use a dedicated spreadsheet.
const SPREADSHEET_ID = '1HqjM64ZzZLYXOf22fJSnOA5JsRZL_wBtZWrscSZNlv8';
const TAB_NAME = 'Website enquiries';
function doPost(e) {
  try {
    const data = e.parameter || {};
    const name = String(data.name || '').trim().slice(0, 100);
    const phone = String(data.phone || '').trim().slice(0, 30);
    const message = String(data.message || '').trim().slice(0, 1000);
    if (!name || !phone) throw new Error('Name and phone are required');
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const book = SpreadsheetApp.openById(SPREADSHEET_ID);
      let sheet = book.getSheetByName(TAB_NAME);
      if (!sheet) {
        sheet = book.insertSheet(TAB_NAME);
        sheet.appendRow(['Received at', 'Name', 'Phone', 'Message']);
      }
      // Prevent visitor-provided text from becoming spreadsheet formulas.
      const safe = value => /^[=+\-@\t\r]/.test(value) ? "'" + value : value;
      sheet.appendRow([new Date(), safe(name), safe(phone), safe(message)]);
    } finally { lock.releaseLock(); }
    return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ok:false})).setMimeType(ContentService.MimeType.JSON);
  }
}

// Public website data lives separately from enquiry rows.
const CONTENT_KEY = 'SITE_CONTENT_V1';
const DEFAULT_CONTENT = {
  testimonials: [
    {name: 'Gautam Ji', quote: 'A thoughtful way to make a small act of care part of the day.'},
    {name: 'Rajeev Ji', quote: 'It is lovely to be able to take part in this tradition as a family.'}
  ],
  patrons: [
    {name: 'Wah Ji Wah', image: 'assets/patron-wah-ji-wah.png'},
    {name: 'Neo Plast Chem Private Limited', image: 'assets/patron-neo.png'},
    {name: '24 x 7 Care Foundation', image: 'assets/patron-care-foundation.png', crop: true}
  ]
};

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.admin === '1') return HtmlService.createHtmlOutputFromFile('Admin').setTitle('Cow Family admin');
  // JSONP allows a static GitHub Pages site to read public content cross-origin.
  if (p.callback !== 'cowFamilyReceiveContent') return ContentService.createTextOutput('Not found');
  const json = JSON.stringify(readSiteContent_()).replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');
  return ContentService.createTextOutput('cowFamilyReceiveContent(' + json + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function readSiteContent_() {
  const raw = PropertiesService.getScriptProperties().getProperty(CONTENT_KEY);
  return raw ? JSON.parse(raw) : DEFAULT_CONTENT;
}

function authenticateAdmin_(username, password) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const props = PropertiesService.getScriptProperties();
    const savedUser = props.getProperty('ADMIN_USERNAME');
    const savedPass = props.getProperty('ADMIN_PASSWORD');
    if (!savedUser || !savedPass) throw new Error('Admin credentials have not been configured.');
    const until = Number(props.getProperty('ADMIN_LOCK_UNTIL') || 0);
    if (Date.now() < until) throw new Error('Too many attempts. Please try again later.');
    if (username !== savedUser || password !== savedPass) {
      const attempts = Number(props.getProperty('ADMIN_FAILURES') || 0) + 1;
      props.setProperty('ADMIN_FAILURES', String(attempts));
      if (attempts >= 5) { props.setProperty('ADMIN_LOCK_UNTIL', String(Date.now() + 15 * 60 * 1000)); props.deleteProperty('ADMIN_FAILURES'); }
      throw new Error('Incorrect username or password.');
    }
    props.deleteProperty('ADMIN_FAILURES'); props.deleteProperty('ADMIN_LOCK_UNTIL');
  } finally { lock.releaseLock(); }
}

function getAdminContent(username, password) {
  authenticateAdmin_(String(username || ''), String(password || ''));
  return readSiteContent_();
}

function saveAdminContent(username, password, content) {
  authenticateAdmin_(String(username || ''), String(password || ''));
  if (!content || !Array.isArray(content.testimonials) || !Array.isArray(content.patrons) || content.testimonials.length > 15 || content.patrons.length > 30) throw new Error('Invalid content.');
  const testimonials = content.testimonials.map(t => ({name: String(t.name || '').trim().slice(0, 100), quote: String(t.quote || '').trim().slice(0, 600)}));
  const patrons = content.patrons.map(p => ({name: String(p.name || '').trim().slice(0, 120), image: String(p.image || '').trim().slice(0, 1000), crop: p.crop === true}));
  if (testimonials.some(t => !t.name || !t.quote) || patrons.some(p => !p.name || !/^(https:\/\/|assets\/)[^\s]+$/i.test(p.image))) throw new Error('Complete each name and quote, and use HTTPS image URLs.');
  const json = JSON.stringify({testimonials, patrons});
  if (json.length > 8500) throw new Error('Content is too long.');
  PropertiesService.getScriptProperties().setProperty(CONTENT_KEY, json);
  return {ok: true};
}
