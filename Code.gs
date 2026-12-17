/**
 * Veda Vijnana Gurukulam - former students collection page.
 * Saves every entry to a Google Sheet and every file to Google Drive.
 * Run "setup" once, then Deploy > New deployment > Web app.
 */
const FOLDER_NAME = 'VVG Former Students';
const SHEET_NAME = 'VVG Former Students - Responses';
const MAX_FILE_MB = { video: 500, phd: 25 };

const HEADERS = [
  'Submitted on', 'Full name', 'Mobile / WhatsApp', 'Email', 'City',
  'Years at Gurukula', 'Present position', 'Achievements', 'PhD status',
  'PhD title', 'University', 'PhD year', 'PhD front page', 'Written testimonial',
  'Video testimonial', 'Instagram ID', 'Facebook ID', 'May publish', 'Folder', 'File status'
];
const COL = { phd: 13, video: 15, folder: 19, status: 20 };

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Former Students | Veda Vijnana Gurukulam')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Run once from the editor. Creates the Drive folder and the Sheet. */
function setup() {
  const store = getStore_();
  Logger.log('Drive folder: ' + store.folder.getUrl());
  Logger.log('Responses sheet: ' + store.book.getUrl());
}

function getStore_() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty('FOLDER_ID');
  let sheetId = props.getProperty('SHEET_ID');

  if (!folderId) {
    folderId = DriveApp.createFolder(FOLDER_NAME).getId();
    props.setProperty('FOLDER_ID', folderId);
  }
  if (!sheetId) {
    const book = SpreadsheetApp.create(SHEET_NAME);
    const sheet = book.getSheets()[0].setName('Responses');
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length)
      .setBackground('#5F6B2D').setFontColor('#FFFFFF').setFontWeight('bold');

    const summary = book.insertSheet('Summary');
    summary.getRange(1, 1, 8, 2).setValues([
      ['Total former students', '=COUNTIF(Responses!B2:B,"?*")'],
      ['Mobile numbers', '=COUNTIF(Responses!C2:C,"?*")'],
      ['PhD completed', '=COUNTIF(Responses!I2:I,"Completed")'],
      ['PhD pursuing', '=COUNTIF(Responses!I2:I,"Pursuing")'],
      ['Video testimonials', '=COUNTIF(Responses!O2:O,"http*")'],
      ['Written testimonials', '=COUNTIF(Responses!N2:N,"?*")'],
      ['Instagram IDs', '=COUNTIF(Responses!P2:P,"?*")'],
      ['Facebook IDs', '=COUNTIF(Responses!Q2:Q,"?*")']
    ]);
    summary.getRange('A1:A8').setFontWeight('bold');
    summary.setColumnWidth(1, 200);

    DriveApp.getFileById(book.getId()).moveTo(DriveApp.getFolderById(folderId));
    sheetId = book.getId();
    props.setProperty('SHEET_ID', sheetId);
  }
  return {
    folder: DriveApp.getFolderById(folderId),
    book: SpreadsheetApp.openById(sheetId)
  };
}

/** Trim, limit length and stop text being read as a spreadsheet formula. */
function clean_(value, max) {
  let text = String(value || '').trim().slice(0, max || 200);
  if (/^[=+\-@]/.test(text)) text = "'" + text;
  return text;
}

/** Step 1: save the written details at once, so they survive a failed upload. */
function startSubmission(d) {
  if (!clean_(d.name) || String(d.phone || '').replace(/\D/g, '').length < 8) {
    throw new Error('Name and mobile number are required.');
  }
  if (!d.consent) throw new Error('Consent is required.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const store = getStore_();
    const folderName = String(d.name).trim().slice(0, 80) + ' - ' +
      Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HHmm');
    const folder = store.folder.createFolder(folderName);
    const sheet = store.book.getSheetByName('Responses');
    sheet.appendRow([
      new Date(), clean_(d.name), "'" + clean_(d.phone, 30).replace(/^'/, ''), clean_(d.email), clean_(d.city),
      clean_(d.years, 60), clean_(d.position), clean_(d.achievements, 5000), clean_(d.phdStatus, 20),
      clean_(d.phdTitle, 500), clean_(d.university), clean_(d.phdYear, 10), '',
      clean_(d.testimonial, 5000), '', clean_(d.instagram, 100), clean_(d.facebook, 300),
      d.publish ? 'Yes' : 'No', folder.getUrl(), d.hasFiles ? 'Uploading / incomplete' : 'No files'
    ]);
    const token = Utilities.getUuid();
    CacheService.getScriptCache().put(token,
      JSON.stringify({ row: sheet.getLastRow(), folderId: folder.getId() }), 21600);
    return token;
  } finally {
    lock.releaseLock();
  }
}

function getSubmission_(token) {
  const raw = CacheService.getScriptCache().get(token);
  if (!raw) throw new Error('Session expired. Please reload the page.');
  return JSON.parse(raw);
}

/** Step 2: open a resumable upload in the person's folder. */
function startUpload(token, kind, fileName, mimeType, size) {
  const sub = getSubmission_(token);
  if (!MAX_FILE_MB[kind]) throw new Error('Unknown file type.');
  if (!(size > 0) || size > MAX_FILE_MB[kind] * 1048576) throw new Error('File is too large.');
  const type = String(mimeType || '');
  const allowed = kind === 'video' ? /^video\// : /^(image\/|application\/pdf$)/;
  if (!allowed.test(type)) throw new Error('This kind of file is not accepted.');

  const label = kind === 'video' ? 'Testimonial video' : 'PhD front page';
  const res = UrlFetchApp.fetch(
    'https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable', {
      method: 'post',
      contentType: 'application/json; charset=UTF-8',
      headers: {
        Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
        'X-Upload-Content-Type': type,
        'X-Upload-Content-Length': String(size)
      },
      payload: JSON.stringify({
        name: label + ' - ' + String(fileName).slice(-100),
        parents: [sub.folderId]
      }),
      muteHttpExceptions: true
    });
  if (res.getResponseCode() !== 200) {
    throw new Error('Drive refused the upload: ' + res.getContentText().slice(0, 200));
  }
  const headers = res.getAllHeaders();
  const key = Utilities.getUuid();
  CacheService.getScriptCache().put(key, JSON.stringify({
    url: headers.Location || headers.location,
    size: size, kind: kind, token: token
  }), 21600);
  return key;
}

/** Step 3: receive one piece of the file and pass it on to Drive. */
function uploadChunk(key, base64, start) {
  const up = getSubmission_(key);
  const bytes = Utilities.base64Decode(base64);
  const end = start + bytes.length - 1;
  const res = UrlFetchApp.fetch(up.url, {
    method: 'put',
    contentType: 'application/octet-stream',
    headers: { 'Content-Range': 'bytes ' + start + '-' + end + '/' + up.size },
    payload: bytes,
    followRedirects: false,
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();

  if (code === 308) {
    const headers = res.getAllHeaders();
    const range = headers.Range || headers.range;
    return { done: false, next: range ? Number(range.split('-')[1]) + 1 : 0 };
  }
  if (code === 200 || code === 201) {
    const sub = getSubmission_(up.token);
    const fileUrl = DriveApp.getFileById(JSON.parse(res.getContentText()).id).getUrl();
    getStore_().book.getSheetByName('Responses')
      .getRange(sub.row, COL[up.kind]).setValue(fileUrl);
    return { done: true };
  }
  throw new Error('Upload error ' + code);
}

/** Step 4: mark the entry complete. */
function finishSubmission(token) {
  const sub = getSubmission_(token);
  getStore_().book.getSheetByName('Responses')
    .getRange(sub.row, COL.status).setValue('Complete');
  return true;
}
