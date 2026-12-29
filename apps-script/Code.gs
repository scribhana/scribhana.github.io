const NOTIFY_EMAIL = 'scribhana@gmail.com';
const ROOT_FOLDER_NAME = 'Scribhana Submissions';
const MAX_FILE_BYTES = 10 * 1024 * 1024;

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

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Scribhana secure submission bridge')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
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
    const folder = getOrCreateChildFolder(root, kind === 'writer' ? 'Writer Applications' : 'Orders');
    const file = folder.createFile(blob);
    fileName = file.getName();
    fileUrl = file.getUrl();
  }

  const subject = kind === 'writer' ? 'New Scribhana writer application' : 'New Scribhana order request';
  const lines = [
    'A new submission was received on Scribhana.',
    '',
    'Type: ' + (kind === 'writer' ? 'Writer application' : 'Order request'),
    'Name: ' + name,
    'Contact: ' + contact,
    'College: ' + clean(data.college, 180),
    'Work type: ' + clean(data.workType, 120),
    'Subject/file name: ' + clean(data.subject, 240),
    'Deadline: ' + clean(data.deadline, 80),
    'Requirements: ' + clean(data.details, 3000),
    'Uploaded file: ' + (fileName || 'No file attached'),
    'Private Drive file: ' + (fileUrl || 'N/A')
  ];
  let emailSent = true;
  try {
    MailApp.sendEmail({to: NOTIFY_EMAIL, subject: subject, body: lines.join('\n')});
  } catch (err) {
    emailSent = false;
  }
  return {ok: true, fileUrl: fileUrl, emailSent: emailSent};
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
