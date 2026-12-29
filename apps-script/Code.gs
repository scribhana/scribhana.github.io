const NOTIFY_EMAIL = 'scribhana@gmail.com';
const ROOT_FOLDER_NAME = 'Scribhana Submissions';
const MAX_FILE_BYTES = 10 * 1024 * 1024;
const SHEET_PROPERTY = 'SCRIBHANA_SUBMISSIONS_SHEET_ID';
const ADMIN_PASSWORD_PROPERTY = 'SCRIBHANA_ADMIN_PASSWORD';

function doGet(e) {
  if (e && e.parameter && e.parameter.view === 'admin') {
    return HtmlService.createHtmlOutputFromFile('Admin')
      .setTitle('Scribhana Admin')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Scribhana secure submission bridge')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents;
    if (!raw) throw new Error('Empty submission.');
    const data = JSON.parse(raw);
    const result = saveSubmission(data);
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      ok: false,
      error: err && err.message ? err.message : 'Submission failed.'
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function saveSubmission(data) {
  if (!data || typeof data !== 'object') throw new Error('Invalid submission.');
  if (String(data.website || '').trim()) throw new Error('Submission rejected.');
  const kind = data.kind === 'writer' ? 'writer' : data.kind === 'order' ? 'order' : '';
  if (!kind) throw new Error('Invalid submission type.');

  const name = clean(data.name, 120);
  const contact = clean(data.contact, 180);
  if (!name || !contact) throw new Error('Please provide your name and contact details.');

  let fileUrl = '';
  let fileName = '';
  if (data.file && data.file.data) {
    const originalName = clean(data.file.name, 180) || 'attachment';
    const mimeType = clean(data.file.type, 120) || 'application/octet-stream';
    const bytes = Utilities.base64Decode(String(data.file.data));
    if (bytes.length > MAX_FILE_BYTES) throw new Error('File is larger than 10 MB.');
    const ext = originalName.includes('.') ? originalName.split('.').pop().toLowerCase() : '';
    const allowed = ['pdf','png','jpg','jpeg','webp','doc','docx'];
    if (!allowed.includes(ext)) throw new Error('This file type is not supported.');
    if (kind === 'writer' && ext !== 'pdf') throw new Error('Writer samples must be PDF files.');
    const blob = Utilities.newBlob(bytes, mimeType, originalName);
    const root = getOrCreateFolder(ROOT_FOLDER_NAME);
    lockDownFolder_(root);
    const folder = getOrCreateChildFolder(root, kind === 'writer' ? 'Writer Applications' : 'Orders');
    lockDownFolder_(folder);
    const file = folder.createFile(blob);
    lockDownFile_(file);
    fileName = file.getName();
    fileUrl = file.getUrl();
  }

  const record = {
    id: Utilities.getUuid(),
    submittedAt: new Date(),
    type: kind,
    name: name,
    contact: contact,
    college: clean(data.college, 180),
    workType: clean(data.workType, 120),
    subject: clean(data.subject, 240),
    deadline: clean(data.deadline, 80),
    details: clean(data.details, 3000),
    fileName: fileName,
    fileUrl: fileUrl,
    status: 'Pending'
  };
  appendSubmission_(record);

  const subject = kind === 'writer' ? 'New Scribhana writer application' : 'New Scribhana order request';
  const lines = [
    'A new submission was received on Scribhana.',
    '',
    'Type: ' + (kind === 'writer' ? 'Writer application' : 'Order request'),
    'Name: ' + name,
    'Contact: ' + contact,
    ...(kind === 'writer'
      ? [
          'College: ' + record.college
        ]
      : [
          'Work type: ' + record.workType,
          'Subject/file name: ' + record.subject,
          'Deadline: ' + record.deadline,
          'Requirements: ' + record.details
        ]),
    'Uploaded file: ' + (fileName || 'No file attached'),
    'Private Drive file: ' + (fileUrl || 'N/A'),
    'Status: Pending'
  ];
  let emailSent = true;
  try {
    MailApp.sendEmail({to: NOTIFY_EMAIL, subject: subject, body: lines.join('\n')});
  } catch (err) {
    emailSent = false;
  }
  return {ok: true, fileUrl: fileUrl, emailSent: emailSent};
}

function appendSubmission_(r) {
  const sheet = getSubmissionsSheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    sheet.appendRow([
      r.id, r.submittedAt, r.type, r.name, r.contact, r.college,
      r.workType, r.subject, r.deadline, r.details, r.fileName,
      r.fileUrl, r.status
    ]);
  } finally {
    lock.releaseLock();
  }
}

function getSubmissionsSheet_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty(SHEET_PROPERTY);
  let ss;
  if (id) {
    try { ss = SpreadsheetApp.openById(id); } catch (err) { id = ''; }
  }
  if (!id) {
    ss = SpreadsheetApp.create('Scribhana Submissions');
    props.setProperty(SHEET_PROPERTY, ss.getId());
  }
  let sheet = ss.getSheetByName('Submissions');
  if (!sheet) sheet = ss.insertSheet('Submissions');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'Submission ID','Submitted At','Type','Name','Contact','College',
      'Work Type','Subject','Deadline','Requirements','File Name',
      'Drive File URL','Status'
    ]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, 13).setFontWeight('bold');
  }
  return sheet;
}

function adminLogin(password) {
  const expected = PropertiesService.getScriptProperties().getProperty(ADMIN_PASSWORD_PROPERTY);
  if (!expected) throw new Error('Admin password is not configured yet. Set SCRIBHANA_ADMIN_PASSWORD in Apps Script Project Settings > Script properties.');
  if (String(password || '') !== expected) throw new Error('Incorrect password.');
  const token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('scribhana_admin_' + token, 'valid', 21600);
  return {token: token};
}

function requireAdmin_(token) {
  if (!token || CacheService.getScriptCache().get('scribhana_admin_' + token) !== 'valid') {
    throw new Error('Your admin session has expired. Please log in again.');
  }
}

function adminListSubmissions(token) {
  requireAdmin_(token);
  const sheet = getSubmissionsSheet_();
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id: String(row[0]),
    submittedAt: row[1] instanceof Date ? row[1].toISOString() : String(row[1]),
    type: String(row[2] || ''),
    name: String(row[3] || ''),
    contact: String(row[4] || ''),
    college: String(row[5] || ''),
    workType: String(row[6] || ''),
    subject: String(row[7] || ''),
    deadline: String(row[8] || ''),
    details: String(row[9] || ''),
    fileName: String(row[10] || ''),
    fileUrl: String(row[11] || ''),
    status: String(row[12] || 'Pending')
  })).reverse();
}

function adminUpdateStatus(token, id, status) {
  requireAdmin_(token);
  if (!['Pending', 'Completed'].includes(status)) throw new Error('Invalid status.');
  const sheet = getSubmissionsSheet_();
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      const row = i + 1;
      const fileUrl = String(values[i][11] || '');

      // When marked Completed, move its uploaded file to Google Drive trash.
      // Keep the submission record, but remove the now-unneeded file link.
      if (status === 'Completed' && fileUrl) {
        const match = fileUrl.match(/[-\\w]{25,}/);
        if (!match) throw new Error('Could not identify the uploaded Drive file.');
        DriveApp.getFileById(match[0]).setTrashed(true);
        sheet.getRange(row, 11, 1, 2).clearContent();
      }

      sheet.getRange(row, 13).setValue(status);
      return {ok: true, fileDeleted: status === 'Completed' && !!fileUrl};
    }
  }
  throw new Error('Submission not found.');
}

function clean(value, max) {
  return String(value == null ? '' : value).replace(/[<>]/g, '').trim().slice(0, max);
}

function getOrCreateFolder(name) {
  const folders = DriveApp.getFoldersByName(name);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(name);
}

function getOrCreateChildFolder(parent, name) {
  const folders = parent.getFoldersByName(name);
  return folders.hasNext() ? folders.next() : parent.createFolder(name);
}


function lockDownFolder_(folder) {
  folder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  folder.getEditors().forEach(user => folder.removeEditor(user));
  folder.getViewers().forEach(user => folder.removeViewer(user));
}

function lockDownFile_(file) {
  file.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  file.setShareableByEditors(false);
  file.getEditors().forEach(user => file.removeEditor(user));
  file.getViewers().forEach(user => file.removeViewer(user));
}

// Run this once from the Apps Script editor to secure files already submitted.
function secureExistingSubmissionFiles() {
  const sheet = getSubmissionsSheet_();
  const values = sheet.getDataRange().getValues();
  let secured = 0;
  for (let i = 1; i < values.length; i++) {
    const fileUrl = String(values[i][11] || '');
    if (!fileUrl) continue;
    const match = fileUrl.match(/[-\\w]{25,}/);
    if (!match) continue;
    const file = DriveApp.getFileById(match[0]);
    lockDownFile_(file);
    secured++;
  }

  const root = getOrCreateFolder(ROOT_FOLDER_NAME);
  lockDownFolder_(root);
  ['Writer Applications', 'Orders'].forEach(name => {
    const folders = root.getFoldersByName(name);
    while (folders.hasNext()) lockDownFolder_(folders.next());
  });
  Logger.log('Secured ' + secured + ' existing submission files.');
  return secured;
}
