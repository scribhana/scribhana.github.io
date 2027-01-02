const NOTIFY_EMAIL = 'scribhana@gmail.com';
const ROOT_FOLDER_NAME = 'Scribhana Submissions';
const MAX_FILE_BYTES = 10 * 1024 * 1024;
const SHEET_PROPERTY = 'SCRIBHANA_SUBMISSIONS_SHEET_ID';
const ADMIN_PASSWORD_PROPERTY = 'SCRIBHANA_ADMIN_PASSWORD';
const PYQ_FOLDER_NAME = 'Scribhana PYQs';
const PYQ_SHEET_PROPERTY = 'SCRIBHANA_PYQ_SHEET_ID';
const PYQ_MAX_FILE_BYTES = 8 * 1024 * 1024;

function doGet(e) {
  const params = e && e.parameter ? e.parameter : {};
  if (params.api === 'submission-status') return publicSubmissionStatus_(e);
  if (params.api === 'pyqs') return publicPyqFeed_(e);
  if (params.api === 'resources') return publicResourceFeed_(e);
  if (params.view === 'writer') return HtmlService.createHtmlOutputFromFile('WriterPortal').setTitle('Writer Sign In | Scribhana');
  const tabs = {'admin': 'admin', 'pyq-admin': 'pyq', 'resources-admin': 'resources'};
  if (Object.prototype.hasOwnProperty.call(tabs, params.view)) {
    const page = HtmlService.createTemplateFromFile('Workspace');
    page.tab = tabs[params.view];
    return page.evaluate().setTitle('Scribhana Admin Workspace');
  }
  return ContentService.createTextOutput('Scribhana').setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  let requestId = '';
  try {
    const raw = e && e.postData && e.postData.contents;
    if (!raw) throw new Error('Empty submission.');
    // Reject oversized bodies before JSON parsing or base64 decoding.
    if (raw.length > 15 * 1024 * 1024) throw new Error('Submission payload is too large.');
    const data = JSON.parse(raw);
    if (!data || typeof data !== 'object' || Array.isArray(data)) throw new Error('Invalid submission payload.');
    requestId = String(data.requestId || '').trim();
    const result = data.action === 'reportPyq' ? savePyqReport_(data) : data.action === 'reportResource' ? saveResourceReport_(data) : saveSubmission(data);
    if (/^[A-Za-z0-9_-]{12,100}$/.test(requestId)) {
      CacheService.getScriptCache().put('scribhana_submission_status_' + requestId, JSON.stringify({
        state: result && result.processing ? 'processing' : result && result.ok ? 'complete' : 'error',
        ok: !!(result && result.ok),
        error: result && result.error ? String(result.error) : ''
      }), 300);
    }
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    const message = err && err.message ? err.message : 'Submission failed.';
    if (/^[A-Za-z0-9_-]{12,100}$/.test(requestId)) {
      CacheService.getScriptCache().put('scribhana_submission_status_' + requestId, JSON.stringify({
        state: 'error', ok: false, error: message
      }), 300);
    }
    return ContentService.createTextOutput(JSON.stringify({
      ok: false,
      error: message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function publicSubmissionStatus_(e) {
  const params = e && e.parameter ? e.parameter : {};
  const callback = String(params.callback || '');
  const requestId = String(params.requestId || '').trim();
  if (!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback) ||
      !/^[A-Za-z0-9_-]{12,100}$/.test(requestId)) {
    return ContentService.createTextOutput('Invalid status request.')
      .setMimeType(ContentService.MimeType.TEXT);
  }
  const saved = CacheService.getScriptCache().get('scribhana_submission_status_' + requestId);
  let result = {state: 'pending'};
  if (saved) {
    try { result = JSON.parse(saved); } catch (err) {}
  }
  return ContentService.createTextOutput(callback + '(' + JSON.stringify(result) + ');')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

// Best-effort deployment-wide backstop for public POST traffic. Apps Script
// does not reliably expose visitor IPs, so this is shared by submissions/reports.
function enforceGlobalPublicRateLimit_() {
  const cache = CacheService.getScriptCache();
  const key = 'scribhana_public_post_count_v1';
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const count = Number(cache.get(key) || 0);
    if (count >= 60) {
      throw new Error('Scribhana is receiving too many requests right now. Please try again in a few minutes.');
    }
    cache.put(key, String(count + 1), 600);
  } finally {
    lock.releaseLock();
  }
}


function savePyqReport_(data) {
  enforceGlobalPublicRateLimit_();
  if (!data || typeof data !== 'object') throw new Error('Invalid report.');
  const requestId = String(data.requestId || '').trim();
  if (!/^[A-Za-z0-9_-]{12,100}$/.test(requestId)) throw new Error('Invalid report request. Please refresh and try again.');
  const previous = claimSubmissionRequest_(requestId);
  if (previous) return previous;

  const rawName = String(data.name || '').trim();
  if (!/^[A-Za-z ]{1,50}$/.test(rawName)) throw new Error('Enter your name using English letters and spaces (maximum 50 characters).');
  let contact = clean(data.contact, 254);
  if (/^\d{10}$/.test(contact)) contact = '+91' + contact;
  else if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(contact)) throw new Error('Enter a valid 10-digit Indian phone number or a valid email address.');

  const allowedIssues = ['Incorrect paper or subject','Unreadable or damaged PDF','Wrong semester or examination year','Duplicate paper','Other'];
  const issue = String(data.issue || '').trim();
  if (!allowedIssues.includes(issue)) throw new Error('Choose the problem you noticed.');
  const details = clean(data.details, 1200);
  const paperId = String(data.paperId || '').trim();
  if (!paperId) throw new Error('The question paper could not be identified.');

  enforceSubmissionRateLimit_(contact);
  const resources = getPyqResources_();
  const papers = resources.papers.getDataRange().getDisplayValues();
  const paper = papers.slice(1).find(row => String(row[0]) === paperId && String(row[8]) === 'Published');
  if (!paper) throw new Error('This paper is no longer available. Please refresh the PYQ page and try again.');

  const studentId = getOrCreateStudent_(rawName, contact);
  const reportId = 'RPT-' + Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  const sheet = resources.reports;
  sheet.appendRow([
    reportId, new Date(), paperId, String(paper[10] || 'Major'),
    String(paper[1] || ''), String(paper[2] || ''), String(paper[3] || ''),
    String(paper[4] || paper[15] || ''), String(paper[5] || ''),
    issue, sheetSafe_(details), sheetSafe_(rawName), sheetSafe_(contact), studentId, 'Received'
  ]);

  const lines = [
    'A question-paper issue was reported on Scribhana.',
    '',
    'Report ID: ' + reportId,
    'Student ID: ' + studentId,
    'Student: ' + rawName,
    'Contact: ' + contact,
    'Paper: ' + String(paper[4] || paper[15] || ''),
    'Section: ' + String(paper[10] || 'Major'),
    'Department / Programme: ' + String(paper[1] || paper[12] || ''),
    'Course: ' + String(paper[2] || ''),
    'Semester: ' + String(paper[3] || ''),
    'Examination year: ' + String(paper[5] || ''),
    'Issue: ' + issue,
    'Additional details: ' + (details || 'None')
  ];
  try {
    MailApp.sendEmail({to:NOTIFY_EMAIL,subject:'Scribhana PDF report · '+reportId,body:lines.join('\n')});
  } catch (err) {}
  const response = {ok:true,reportId:reportId};
  rememberSubmissionRequest_(requestId,response);
  return response;
}

function adminListPdfReports(token) {
  requireAdmin_(token);
  const sheet = getPyqResources_().reports;
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    reportId:String(row[0] || ''),
    submittedAt:row[1] instanceof Date ? row[1].toISOString() : String(row[1] || ''),
    paperId:String(row[2] || ''),
    section:String(row[3] || ''),
    department:String(row[4] || ''),
    course:String(row[5] || ''),
    semester:String(row[6] || ''),
    subject:String(row[7] || ''),
    year:String(row[8] || ''),
    issue:String(row[9] || ''),
    details:String(row[10] || ''),
    name:String(row[11] || ''),
    contact:String(row[12] || ''),
    studentId:String(row[13] || ''),
    status:String(row[14] || 'Received')
  })).reverse();
}


function adminDeletePdfReport(token, reportId) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getPyqResources_().reports, values=sheet.getDataRange().getDisplayValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(reportId)) { sheet.deleteRow(i+1); return {ok:true}; }
    throw new Error('PDF report not found.');
  } finally { lock.releaseLock(); }
}

function adminUpdatePdfReportStatus(token, reportId, status) {
  requireAdmin_(token);
  if (!['Received','Under Review','Resolved','Rejected'].includes(status)) throw new Error('Invalid report status.');
  const sheet = getPyqResources_().reports;
  const values = sheet.getDataRange().getDisplayValues();
  for (let i=1;i<values.length;i++) {
    if (String(values[i][0]) === String(reportId)) {
      sheet.getRange(i+1,15).setValue(status);
      return {ok:true};
    }
  }
  throw new Error('PDF report not found.');
}

function saveSubmission(data) {
  enforceGlobalPublicRateLimit_();
  if (!data || typeof data !== 'object') throw new Error('Invalid submission.');
  if (String(data.website || '').trim()) throw new Error('Submission rejected.');
  const kind = data.kind === 'writer' ? 'writer' : data.kind === 'order' ? 'order' : '';
  if (!kind) throw new Error('Invalid submission type.');
  const applicationRole = kind === 'writer' ? String(data.workType || '').trim() : '';
  if (kind === 'writer' && !['Writer','Tutor'].includes(applicationRole)) throw new Error('Choose whether you are applying as a writer or tutor.');
  if (kind === 'writer' && applicationRole === 'Writer' && !(data.file && data.file.data)) throw new Error('A handwriting sample is required for writer applications.');
  if (kind === 'writer' && applicationRole === 'Tutor' && !String(data.details || '').trim()) throw new Error('Please provide the subjects you can teach and your relevant tutoring or teaching experience.');
  const termsVersion = '2027-01-15';
  const privacyNoticeVersion = '2027-01-15';
  if (data.privacyConsent !== true || String(data.privacyNoticeVersion || '') !== privacyNoticeVersion) {
    throw new Error('Please provide consent to the current Scribhana Privacy Policy before submitting.');
  }
  if (kind === 'order' && (data.termsAccepted !== true || String(data.termsVersion || '') !== termsVersion)) {
    throw new Error('Please accept the current Scribhana Terms & Conditions before submitting an order request.');
  }
  const requestId = String(data.requestId || '').trim();
  if (!/^[A-Za-z0-9_-]{12,100}$/.test(requestId)) throw new Error('Invalid submission request. Please refresh and try again.');
  const previous = claimSubmissionRequest_(requestId);
  if (previous) return previous;

  const rawName = String(data.name || '').trim();
  if (rawName.length > 50) throw new Error('Name must be 50 characters or fewer.');
  const name = clean(rawName, 50);
  let contact = clean(data.contact, 254);
  if (!/^[A-Za-z ]{1,50}$/.test(name)) throw new Error('Name must contain English letters and spaces only (maximum 50 characters).');
  if (/^\d{10}$/.test(contact)) {
    contact = '+91' + contact;
  } else if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(contact)) {
    throw new Error('Enter a valid 10-digit Indian phone number or a valid email address.');
  }
  enforceSubmissionRateLimit_(contact);

  let fileUrl = '';
  let fileName = '';
  if (data.file && data.file.data) {
    if (String(data.file.name || '').length > 50) throw new Error('File name must be 50 characters or fewer.');
    const originalName = safeFileName_(clean(data.file.name, 50) || 'attachment', 50);
    const encoded = String(data.file.data || '');
    if (!encoded || encoded.length > Math.ceil(MAX_FILE_BYTES * 4 / 3) + 8) throw new Error('File is larger than 10 MB or invalid.');
    const ext = originalName.includes('.') ? originalName.split('.').pop().toLowerCase() : '';
    const allowed = ['pdf','doc','docx','png','jpg','jpeg','ppt','pptx'];
    if (!allowed.includes(ext)) throw new Error('Only PDF, DOC, DOCX, PNG, JPG, JPEG, PPT and PPTX files are allowed.');
    let bytes;
    try { bytes = Utilities.base64Decode(encoded); } catch (err) { throw new Error('The uploaded file is invalid.'); }
    if (!bytes.length || bytes.length > MAX_FILE_BYTES || !validFileSignature_(bytes, ext)) throw new Error('The file content does not match its file type, or it is larger than 10 MB.');
    const mimeTypes = {pdf:'application/pdf',png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg',doc:'application/msword',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',ppt:'application/vnd.ms-powerpoint',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation'};
    const blob = Utilities.newBlob(bytes, mimeTypes[ext], originalName);
    const root = getOrCreateFolder(ROOT_FOLDER_NAME);
    lockDownFolder_(root);
    const folder = getOrCreateChildFolder(root, kind === 'writer' ? 'Writer Applications' : 'Orders');
    lockDownFolder_(folder);
    const file = folder.createFile(blob);
    lockDownFile_(file);
    fileName = file.getName();
    fileUrl = file.getUrl();
  }

  // Writer applicants receive a separate Writer ID when an account is created.
  const studentId = kind === 'writer' ? '' : getOrCreateStudent_(name, contact);
  const record = {
    studentId: studentId,
    id: Utilities.getUuid(),
    submittedAt: new Date(),
    type: kind,
    name: name,
    contact: contact,
    college: clean(data.college, 180),
    location: kind === 'writer' ? clean(data.location, 180) : '',
    workType: kind === 'writer' ? applicationRole : clean(data.workType, 120),
    subject: clean(data.subject, 240),
    deadline: kind === 'order' ? validateDeadline_(data.deadline) : '',
    details: clean(data.details, 3000),
    fileName: fileName,
    fileUrl: fileUrl,
    status: 'Pending',
    termsVersion: kind === 'order' ? termsVersion : '',
    termsAcceptedAt: kind === 'order' ? new Date() : '',
    privacyNoticeVersion: privacyNoticeVersion,
    privacyConsentAt: new Date()
  };
  appendSubmission_(record);

  const subject = kind === 'writer' ? 'New Scribhana ' + applicationRole.toLowerCase() + ' application' : 'New Scribhana order request';
  const lines = [
    'A new submission was received on Scribhana.',
    '',
    'Type: ' + (kind === 'writer' ? applicationRole + ' application' : 'Order request'),
    'Scribhana Student ID: ' + studentId,
    'Name: ' + name,
    'Contact: ' + contact,
    ...(kind === 'writer'
      ? [
          'Application role: ' + record.workType,
          'College: ' + record.college,
          'Location: ' + record.location,
          ...(record.workType === 'Tutor' ? ['Subjects and experience: ' + record.details] : [])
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
  if (kind !== 'writer' && /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(contact)) {
    try {
      MailApp.sendEmail({to: contact, subject: 'Your Scribhana Student ID', body: 'Hello ' + name + ',\n\nYour Scribhana Student ID is: ' + studentId + '\n\nKeep this ID safe. Mention it when you contact us about your requests.\n\n— Scribhana'});
    } catch (err) {}
  }
  const response = {ok: true, emailSent: emailSent};
  rememberSubmissionRequest_(requestId, response);
  return response;
}

function submissionRequestCacheKey_(requestId) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(requestId));
  return 'scribhana_request_' + Utilities.base64EncodeWebSafe(digest).replace(/=+$/,'').slice(0,40);
}

function claimSubmissionRequest_(requestId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cache = CacheService.getScriptCache();
    const key = submissionRequestCacheKey_(requestId);
    const existing = cache.get(key);
    if (existing) {
      try {
        const parsed = JSON.parse(existing);
        return {ok:true, duplicate:true, fileUrl:'', emailSent:false};
      } catch (err) {
        return {ok:true, duplicate:true, processing:true, fileUrl:'', emailSent:false};
      }
    }
    cache.put(key, 'PROCESSING', 21600);
    return null;
  } finally {
    lock.releaseLock();
  }
}

function rememberSubmissionRequest_(requestId, response) {
  CacheService.getScriptCache().put(submissionRequestCacheKey_(requestId), JSON.stringify(response), 21600);
}

function appendSubmission_(r) {
  const sheet = getSubmissionsSheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    sheet.appendRow([
      r.id, r.submittedAt, r.type, sheetSafe_(r.name), sheetSafe_(r.contact), sheetSafe_(r.college),
      sheetSafe_(r.workType), sheetSafe_(r.subject), sheetSafe_(r.deadline), sheetSafe_(r.details), sheetSafe_(r.fileName),
      r.fileUrl, r.status, r.studentId, r.termsVersion || '', r.termsAcceptedAt || '', sheetSafe_(r.location || ''),
      r.privacyNoticeVersion || '', r.privacyConsentAt || ''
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
  if (sheet.getLastColumn() < 14 || String(sheet.getRange(1,14).getValue()) !== 'Scribhana Student ID') {
    sheet.getRange(1,14).setValue('Scribhana Student ID').setFontWeight('bold');
  }
  if (String(sheet.getRange(1,15).getValue()) !== 'Terms Version') sheet.getRange(1,15).setValue('Terms Version').setFontWeight('bold');
  if (String(sheet.getRange(1,16).getValue()) !== 'Terms Accepted At') sheet.getRange(1,16).setValue('Terms Accepted At').setFontWeight('bold');
  if (String(sheet.getRange(1,17).getValue()) !== 'Location') sheet.getRange(1,17).setValue('Location').setFontWeight('bold');
  if (String(sheet.getRange(1,18).getValue()) !== 'Privacy Notice Version') sheet.getRange(1,18).setValue('Privacy Notice Version').setFontWeight('bold');
  if (String(sheet.getRange(1,19).getValue()) !== 'Privacy Consent At') sheet.getRange(1,19).setValue('Privacy Consent At').setFontWeight('bold');
  return sheet;
}

// Password hashing and session controls shared by admin and writer authentication.
const SECURITY_PBKDF2_ITERATIONS_ = 10000;
const ADMIN_PASSWORD_HASH_PROPERTY_ = 'SCRIBHANA_ADMIN_PASSWORD_HASH';
const ADMIN_PASSWORD_SALT_PROPERTY_ = 'SCRIBHANA_ADMIN_PASSWORD_SALT';
const ADMIN_SESSION_VERSION_PROPERTY_ = 'SCRIBHANA_ADMIN_SESSION_VERSION';
const AUTH_SESSION_TTL_SECONDS_ = 7200;

function securityPbkdf2Hash_(password, salt, iterations) {
  const rounds = Number(iterations || SECURITY_PBKDF2_ITERATIONS_);
  if (!Number.isInteger(rounds) || rounds < 10000 || rounds > 600000) throw new Error('Unsupported password hash work factor.');
  const key = Utilities.newBlob(String(password)).getBytes();
  const block = Utilities.newBlob(String(salt)).getBytes().concat([0,0,0,1]);
  let u = Utilities.computeHmacSha256Signature(block,key);
  const derived = u.slice();
  for (let i=1;i<rounds;i++) {
    u = Utilities.computeHmacSha256Signature(u,key);
    for (let j=0;j<derived.length;j++) derived[j] = derived[j] ^ u[j];
  }
  return 'pbkdf2-sha256
function adminSessionVersion_() {
  const props=PropertiesService.getScriptProperties();
  let version=props.getProperty(ADMIN_SESSION_VERSION_PROPERTY_);
  if(!version){version=Utilities.getUuid();props.setProperty(ADMIN_SESSION_VERSION_PROPERTY_,version);}
  return version;
}
function adminPasswordMatches_(password) {
  const props=PropertiesService.getScriptProperties();
  const hash=props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_),salt=props.getProperty(ADMIN_PASSWORD_SALT_PROPERTY_);
  if(hash&&salt){
    const valid=securityVerifyPassword_(password,salt,hash);
    const storedRounds=Number(String(hash).split(String.fromCharCode(36))[1]);
    if(valid&&storedRounds>SECURITY_PBKDF2_ITERATIONS_){
      const newSalt=Utilities.getUuid()+Utilities.getUuid();
      const values={};
      values[ADMIN_PASSWORD_SALT_PROPERTY_]=newSalt;
      values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(password,newSalt);
      props.setProperties(values);
    }
    return valid;
  }
  const legacy=props.getProperty(ADMIN_PASSWORD_PROPERTY);
  if(!legacy||String(password||'')!==legacy)return false;
  const newSalt=Utilities.getUuid()+Utilities.getUuid(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=newSalt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(legacy,newSalt);
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  return true;
}
function adminLogin(password) {
  const props=PropertiesService.getScriptProperties();
  if(!props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_)&&!props.getProperty(ADMIN_PASSWORD_PROPERTY))throw new Error('Admin password is not configured. Set SCRIBHANA_ADMIN_PASSWORD in Apps Script Script properties.');
  const cache=CacheService.getScriptCache(),failureKey='scribhana_admin_login_failures_v2',lock=LockService.getScriptLock();
  lock.waitLock(10000);try{if(Number(cache.get(failureKey)||0)>=10)throw new Error('Too many failed login attempts. Please wait 15 minutes before trying again.');}finally{lock.releaseLock();}
  if(!adminPasswordMatches_(String(password||''))){
    lock.waitLock(10000);try{cache.put(failureKey,String(Number(cache.get(failureKey)||0)+1),900);}finally{lock.releaseLock();}
    throw new Error('Incorrect password.');
  }
  cache.remove(failureKey);
  const token=Utilities.getUuid()+Utilities.getUuid();
  cache.put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);
  return {token:token,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function adminChangePassword(token,currentPassword,newPassword) {
  requireAdmin_(token);
  const next=String(newPassword||'');
  if(next.length<14||next.length>128)throw new Error('Use a new admin password between 14 and 128 characters.');
  if(!adminPasswordMatches_(String(currentPassword||'')))throw new Error('Your current password is incorrect.');
  if(next===String(currentPassword||''))throw new Error('Choose a different password from your current one.');
  const salt=Utilities.getUuid()+Utilities.getUuid(),props=PropertiesService.getScriptProperties(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=salt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(next,salt);values[ADMIN_SESSION_VERSION_PROPERTY_]=Utilities.getUuid();
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  const newToken=Utilities.getUuid()+Utilities.getUuid();
  cacheAdminSession_(newToken);
  return {ok:true,token:newToken,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function cacheAdminSession_(token){CacheService.getScriptCache().put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);}
function adminLogout(token){requireAdmin_(token);CacheService.getScriptCache().remove('scribhana_admin_'+token);return {ok:true};}
function requireAdmin_(token){
  const stored=token?CacheService.getScriptCache().get('scribhana_admin_'+token):null;
  if(!stored||stored!==adminSessionVersion_())throw new Error('Your admin session has expired or been revoked. Please log in again.');
}

function adminListSubmissions(token) {
  requireAdmin_(token);
  const sheet = getSubmissionsSheet_();
  const existing = sheet.getDataRange().getValues();
  for (let i=1;i<existing.length;i++) {
    if (String(existing[i][2] || '') !== 'writer' && !String(existing[i][13] || '').trim() && String(existing[i][3] || '').trim() && String(existing[i][4] || '').trim()) {
      const sid = getOrCreateStudent_(String(existing[i][3]),String(existing[i][4]));
      sheet.getRange(i+1,14).setValue(sid);
    }
  }
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id: String(row[0]),
    submittedAt: row[1] instanceof Date ? row[1].toISOString() : String(row[1]),
    type: String(row[2] || ''),
    name: String(row[3] || ''),
    contact: String(row[4] || ''),
    college: String(row[5] || ''),
    location: String(row[16] || ''),
    workType: String(row[6] || ''),
    subject: String(row[7] || ''),
    deadline: String(row[8] || ''),
    details: String(row[9] || ''),
    fileName: String(row[10] || ''),
    fileUrl: String(row[11] || ''),
    status: String(row[12] || 'Pending'),
    studentId: String(row[13] || '')
  })).reverse();
}


function getStudentDirectorySheet_() {
  getSubmissionsSheet_();
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(SHEET_PROPERTY));
  let sheet = ss.getSheetByName('Students');
  if (!sheet) sheet = ss.insertSheet('Students');
  if (!sheet.getLastRow()) {
    sheet.appendRow(['Scribhana Student ID','Created At','Name','Contact','Normalised Contact']);
    sheet.setFrozenRows(1);
    sheet.getRange(1,1,1,5).setFontWeight('bold');
  }
  return sheet;
}

function normaliseStudentContact_(contact) {
  return String(contact || '').replace(/\s+/g,'').toLowerCase();
}

function getOrCreateStudent_(name, contact) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getStudentDirectorySheet_();
    const key = normaliseStudentContact_(contact);
    const rows = sheet.getDataRange().getDisplayValues();
    for (let i=1;i<rows.length;i++) {
      if (rows[i][4] === key) {
          return rows[i][0];
      }
    }
    const id = 'SCR-' + Utilities.getUuid().replace(/-/g,'').slice(0,8).toUpperCase();
    sheet.appendRow([id,new Date(),sheetSafe_(name),sheetSafe_(contact),key]);
    return id;
  } finally {
    lock.releaseLock();
  }
}

function adminSearchStudents(token, query, offset, contactType, sort) {
  requireAdmin_(token);
  const q = String(query || '').trim().toLowerCase();
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues().slice(1);
  const matches = rows.filter(r => {
    const contact = String(r[3] || '');
    const kind = contact.includes('@') ? 'email' : 'phone';
    return (!q || [r[0],r[2],r[3]].some(v => String(v).toLowerCase().includes(q))) &&
      (!contactType || contactType === 'all' || kind === contactType);
  });
  if (sort === 'name') matches.sort((a,b) => String(a[2]).localeCompare(String(b[2])));
  else matches.reverse();
  const start = Math.max(0, Math.floor(Number(offset) || 0));
  return matches.slice(start,start+30).map(r => ({studentId:r[0],createdAt:r[1],name:r[2],contact:r[3]}));
}

function adminGetStudentProfile(token, studentId) {
  requireAdmin_(token);
  const id = String(studentId || '').trim().toUpperCase();
  if (!/^SCR-[A-F0-9]{8}$/.test(id)) throw new Error('Enter a valid Scribhana Student ID.');
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues();
  const found = rows.slice(1).find(r => r[0] === id);
  if (!found) throw new Error('Student not found.');
  const submissions = adminListSubmissions(token).filter(r => r.studentId === id);
  const reports = adminListPdfReports(token).filter(r => r.studentId === id);
  return {studentId:id,createdAt:found[1],name:found[2],contact:found[3],submissions:submissions,reports:reports};
}


function adminDeleteSubmission(token, id) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getSubmissionsSheet_(), values=sheet.getDataRange().getValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
      const fileUrl=String(values[i][11]||'');
      if(fileUrl) { const match=fileUrl.match(/[-\w]{25,}/); if(match) DriveApp.getFileById(match[0]).setTrashed(true); }
      sheet.deleteRow(i+1); return {ok:true};
    }
    throw new Error('Submission not found.');
  } finally { lock.releaseLock(); }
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
        const match = fileUrl.match(/[-\w]{25,}/);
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


function validateDeadline_(value) {
  const deadline = String(value || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(deadline)) throw new Error('Choose a valid deadline.');
  const parts = deadline.split('-').map(Number);
  const chosen = new Date(parts[0], parts[1] - 1, parts[2]);
  if (chosen.getFullYear() !== parts[0] || chosen.getMonth() !== parts[1] - 1 || chosen.getDate() !== parts[2]) {
    throw new Error('Choose a valid deadline.');
  }
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const latest = new Date(today);
  latest.setFullYear(latest.getFullYear() + 1);
  if (chosen < today || chosen > latest) throw new Error('Deadline must be between today and one year from today.');
  return deadline;
}

function enforceSubmissionRateLimit_(contact) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(contact).toLowerCase());
  const key = 'scribhana_rate_' + Utilities.base64EncodeWebSafe(digest).slice(0, 32);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache();
    const count = Number(cache.get(key) || 0);
    if (count >= 5) throw new Error('Too many submissions from these contact details. Please try again later.');
    cache.put(key, String(count + 1), 600);
  } finally {
    lock.releaseLock();
  }
}

// Inspect Office Open XML ZIP metadata without decompressing its contents.
// This avoids ZIP-bomb style expansion during upload validation.
function safeOfficeZipContains_(bytes, requiredPart) {
  const b = bytes.map(value => value & 255);
  const read16 = offset => b[offset] | (b[offset + 1] << 8);
  const read32 = offset => (b[offset] | (b[offset + 1] << 8) |
    (b[offset + 2] << 16) | (b[offset + 3] << 24)) >>> 0;
  const min = Math.max(0, b.length - 65557);
  let end = -1;
  for (let i = b.length - 22; i >= min; i--) {
    if (read32(i) === 0x06054b50) { end = i; break; }
  }
  if (end < 0 || end + 22 > b.length) return false;

  // Reject multi-disk and ZIP64 archives; only ordinary ZIP files are accepted.
  if (read16(end + 4) !== 0 || read16(end + 6) !== 0 ||
      read16(end + 8) !== read16(end + 10) ||
      read16(end + 10) === 0 || read16(end + 10) > 500) return false;
  const commentLength = read16(end + 20);
  if (end + 22 + commentLength !== b.length) return false;

  const entryCount = read16(end + 10);
  const directorySize = read32(end + 12);
  const directoryOffset = read32(end + 16);
  if (directorySize === 0xffffffff || directoryOffset === 0xffffffff ||
      directoryOffset + directorySize > end || directorySize > 2 * 1024 * 1024) return false;

  let cursor = directoryOffset;
  const directoryEnd = directoryOffset + directorySize;
  let totalExpanded = 0;
  let foundRequiredPart = false;
  let foundContentTypes = false;

  for (let i = 0; i < entryCount; i++) {
    if (cursor + 46 > directoryEnd || read32(cursor) !== 0x02014b50) return false;
    const flags = read16(cursor + 8);
    const method = read16(cursor + 10);
    const compressedSize = read32(cursor + 20);
    const expandedSize = read32(cursor + 24);
    const nameLength = read16(cursor + 28);
    const extraLength = read16(cursor + 30);
    const entryCommentLength = read16(cursor + 32);
    const diskStart = read16(cursor + 34);
    const next = cursor + 46 + nameLength + extraLength + entryCommentLength;

    if (next > directoryEnd || diskStart !== 0 ||
        (flags & 1) !== 0 || (method !== 0 && method !== 8) ||
        compressedSize === 0xffffffff || expandedSize === 0xffffffff ||
        expandedSize > 25 * 1024 * 1024) return false;

    const nameBytes = b.slice(cursor + 46, cursor + 46 + nameLength);
    const name = Utilities.newBlob(nameBytes).getDataAsString('UTF-8');
    if (!name || name.charAt(0) === '/' || name.indexOf('\\') >= 0 ||
        name.split('/').some(part => part === '..')) return false;

    totalExpanded += expandedSize;
    if (totalExpanded > 50 * 1024 * 1024) return false;
    if (name === requiredPart) foundRequiredPart = true;
    if (name === '[Content_Types].xml') foundContentTypes = true;
    if (/vbaProject\.bin$/i.test(name)) return false;
    cursor = next;
  }

  return cursor === directoryEnd && foundRequiredPart && foundContentTypes;
}

function validFileSignature_(bytes, ext) {
  const b = bytes.map(value => value & 255);
  const starts = values => values.every((value, index) => b[index] === value);
  if (ext === 'pdf') return starts([37,80,68,70,45]);
  if (ext === 'png') return starts([137,80,78,71,13,10,26,10]);
  if (ext === 'jpg' || ext === 'jpeg') return starts([255,216,255]);
  if (ext === 'webp') return b.length >= 12 && starts([82,73,70,70]) && b.slice(8,12).join(',') === '87,69,66,80';
  if (ext === 'doc') return starts([208,207,17,224,161,177,26,225]);
  if (ext === 'docx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'word/document.xml');
  if (ext === 'pptx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'ppt/presentation.xml');
  if (ext === 'ppt') return starts([208,207,17,224,161,177,26,225]);
  return false;
}

function safeFileName_(name, maxLength) {
  return Array.from(String(name)).map(ch => {
    const n = ch.charCodeAt(0);
    return ch === '/' || ch === String.fromCharCode(92) || n < 32 ? '_' : ch;
  }).join('').slice(0, Number(maxLength) || 180);
}

function sheetSafe_(value) {
  const text = String(value == null ? '' : value);
  const first = text.trimStart().charAt(0);
  return '=+-@'.includes(first) ? "'" + text : text;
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

// Private maintenance helper: the trailing underscore stops web visitors calling it.
function secureExistingSubmissionFiles_() {
  const sheet = getSubmissionsSheet_();
  const values = sheet.getDataRange().getValues();
  let secured = 0;
  for (let i = 1; i < values.length; i++) {
    const fileUrl = String(values[i][11] || '');
    if (!fileUrl) continue;
    const match = fileUrl.match(/[-\w]{25,}/);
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


// PYQ library: all draft files and folders stay private. Only individually
// published PDFs receive link-view access.
function getPyqResources_() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty('SCRIBHANA_PYQ_FOLDER_ID');
  let folder;
  if (folderId) {
    try { folder = DriveApp.getFolderById(folderId); } catch (err) { folder = null; }
  }
  if (!folder) {
    folder = DriveApp.createFolder(PYQ_FOLDER_NAME);
    props.setProperty('SCRIBHANA_PYQ_FOLDER_ID', folder.getId());
  }
  folder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  let sheetId = props.getProperty(PYQ_SHEET_PROPERTY);
  let ss;
  if (sheetId) {
    try { ss = SpreadsheetApp.openById(sheetId); } catch (err) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('Scribhana PYQ Library');
    props.setProperty(PYQ_SHEET_PROPERTY, ss.getId());
  }
  let papers = ss.getSheetByName('Papers');
  if (!papers) papers = ss.insertSheet('Papers');
  if (!papers.getLastRow()) {
    papers.appendRow(['ID','Department','Course','Semester','Subject','Exam Year','File Name','Drive File ID','Status','Uploaded At']);
    papers.setFrozenRows(1);
  }
  let nep = ss.getSheetByName('NEP Subjects');
  if (!nep) nep = ss.insertSheet('NEP Subjects');
  if (!nep.getLastRow()) {
    nep.appendRow(['Catalogue ID','Session','Category','Program / Department','Minor Stream','Semester','Paper Code','Title','Prerequisite','Subject Type','Component','Max IA','Max UE','Total','Credit']);
    nep.setFrozenRows(1);
  }
  let reports = ss.getSheetByName('PDF Reports');
  if (!reports) reports = ss.insertSheet('PDF Reports');
  if (!reports.getLastRow()) {
    reports.appendRow(['Report ID','Submitted At','Paper ID','Section','Department / Programme','Course','Semester','Subject','Exam Year','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);
    reports.setFrozenRows(1);
    reports.getRange(1,1,1,15).setFontWeight('bold');
  }
  let categories = ss.getSheetByName('Categories');
  if (!categories) categories = ss.insertSheet('Categories');
  if (!categories.getLastRow()) {
    categories.appendRow(['Type','Value']);
    categories.setFrozenRows(1);
  }
  return {folder:folder,ss:ss,papers:papers,categories:categories,nep:nep,reports:reports};
}

function pyqAdminInit(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.categories.getDataRange().getDisplayValues().slice(1);
  const categories = {};
  values.forEach(row => {
    const type = String(row[0] || '');
    const value = String(row[1] || '').trim();
    if (type && value) (categories[type] || (categories[type] = [])).push(value);
  });
  const nr=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]);
  const nepSubjects=nr.map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  return {categories:categories,items:pyqAdminList(token),nepSubjects:nepSubjects};
}

function pyqAdminSeedCategories(token, entries) {
  requireAdmin_(token);
  if (!Array.isArray(entries)) throw new Error('Invalid category list.');
  const allowed = ['Department','Course','Semester','Subject'];
  const sheet = getPyqResources_().categories;
  const existing = sheet.getDataRange().getDisplayValues().slice(1);
  const seen = new Set(existing.map(r => String(r[0])+'|'+String(r[1]).toLowerCase()));
  const additions = [];
  entries.forEach(item => {
    const type = String(item && item.type || '').trim();
    const value = clean(item && item.value, 180);
    if (!allowed.includes(type) || !value) return;
    const key = type+'|'+value.toLowerCase();
    if (!seen.has(key)) { seen.add(key); additions.push([type,value]); }
  });
  if (additions.length) sheet.getRange(sheet.getLastRow()+1,1,additions.length,2).setValues(additions);
  return {added:additions.length};
}

function pyqAdminList(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.papers.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id:String(row[0]),department:String(row[1]),course:String(row[2]),
    semester:String(row[3]),subject:String(row[4]),year:String(row[5]),
    fileName:String(row[6]),fileId:String(row[7]),status:String(row[8] || 'Draft'),
    uploadedAt:row[9] instanceof Date ? row[9].toISOString() : String(row[9] || ''),
    section:String(row[10] || 'Major'),nepCategory:String(row[11] || ''),program:String(row[12] || ''),
    minorStream:String(row[13] || ''),paperCode:String(row[14] || ''),title:String(row[15] || '')
  })).reverse();
}

function pyqAdminAddCategory(token, type, value) {
  requireAdmin_(token);
  const allowed = ['Department','Course','Semester','Subject'];
  type = String(type || '').trim();
  value = clean(value, 160);
  if (!allowed.includes(type) || !value) throw new Error('Choose a category type and enter a value.');
  const sheet = getPyqResources_().categories;
  const rows = sheet.getDataRange().getDisplayValues();
  if (rows.slice(1).some(r => r[0] === type && r[1].toLowerCase() === value.toLowerCase())) throw new Error('That category already exists.');
  sheet.appendRow([type,value]);
  return {ok:true};
}

function pyqAdminUpload(token, payload) {
  requireAdmin_(token);
  if (!payload || !Array.isArray(payload.files) || !payload.files.length) throw new Error('Choose at least one PDF.');
  const meta=payload.metadata||{}, section=meta.section==='NEP'?'NEP':'Major';
  const year=clean(meta.year,12);
  if (!/^\d{4}$/.test(year)) throw new Error('Enter a four-digit examination year.');
  const r=getPyqResources_(), lock=LockService.getScriptLock(), created=[];
  let details;
  if(section==='NEP'){
    const rows=r.nep.getDataRange().getDisplayValues();
    const found=rows.slice(1).find(x=>String(x[0])===String(meta.nepId||''));
    if(!found) throw new Error('Choose a subject from the imported NEP catalogue.');
    details={department:found[3],course:'NEP',semester:'Semester '+found[5],subject:found[7],category:found[2],program:found[3],stream:found[4],code:found[6],title:found[7],prerequisite:found[8],subjectType:found[9],component:found[10],maxIA:found[11],maxUE:found[12],total:found[13],credit:found[14],session:found[1]};
  } else {
    details={department:clean(meta.department,160),course:clean(meta.course,180),semester:clean(meta.semester,80),subject:''};
    if(!details.department||!details.course||!details.semester) throw new Error('Choose a department, course and semester.');
  }
  lock.waitLock(20000);
  try {
    payload.files.forEach(item=>{
      const name=safeFileName_(clean(item.name,180)||'question-paper.pdf');
      if(!/\.pdf$/i.test(name)) throw new Error('Only PDF files are accepted: '+name);
      const encoded=String(item.data||'');
      if(!encoded||encoded.length>Math.ceil(PYQ_MAX_FILE_BYTES*4/3)+8) throw new Error(name+' exceeds the 8 MB limit.');
      const bytes=Utilities.base64Decode(encoded);
      if(!bytes.length||bytes.length>PYQ_MAX_FILE_BYTES||!validFileSignature_(bytes,'pdf')) throw new Error(name+' is not a valid PDF or exceeds 8 MB.');
      const file=r.folder.createFile(Utilities.newBlob(bytes,'application/pdf',name));lockDownFile_(file);
      const id=Utilities.getUuid();
      const row=[id,details.department,details.course,details.semester,details.subject,year,name,file.getId(),'Draft',new Date(),section,details.category||'',details.program||'',details.stream||'',details.code||'',details.title||'',details.prerequisite||'',details.subjectType||'',details.component||'',details.maxIA||'',details.maxUE||'',details.total||'',details.credit||'',details.session||''];
      r.papers.getRange(r.papers.getLastRow()+1,1,1,row.length).setValues([row]);
      created.push({id:id,name:name});
    });
  } finally { lock.releaseLock(); }
  return {ok:true,created:created};
}

// Imports Jamia's live NEP catalogue into the private library for searchable upload metadata.
function pyqAdminImportNepCatalogue(token) {
  requireAdmin_(token);
  const r=getPyqResources_(), types=['Minor','MDC','AEC','SEC','VAC'], session='2026-27';
  const existing=r.nep.getDataRange().getDisplayValues();
  const seen=new Set(existing.slice(1).map(x=>[x[2],x[3],x[5],x[6],x[7]].join('|').toLowerCase()));
  const additions=[];
  types.forEach(type=>{
    const response=UrlFetchApp.fetch('https://jmicoe.in/NEP.aspx?type='+type,{muteHttpExceptions:true,followRedirects:true});
    if(response.getResponseCode()!==200) throw new Error('Jamia catalogue could not be fetched for '+type+'.');
    const html=response.getContentText();
    const table=(html.match(/<table[\s\S]*?<\/table>/ig)||[]).find(t=>/Program\s*\/\s*Deptt/i.test(t)&&/Prerequisite/i.test(t));
    if(!table) throw new Error('Could not read the '+type+' subject table from Jamia. No data was imported for this category.');
    const rows=table.match(/<tr\b[\s\S]*?<\/tr>/ig)||[];
    rows.forEach(tr=>{
      const cells=(tr.match(/<t[dh]\b[\s\S]*?<\/t[dh]>/ig)||[]).map(cell=>htmlCellText_(cell));
      if(!cells.length||!/^\d+$/.test(cells[0])) return;
      const minor=type==='Minor', offset=minor?1:0;
      const program=cells[1]||'', stream=minor?(cells[2]||''):'', base=minor?3:2;
      const sem=cells[base]||'', code=cells[base+1]||'', title=cells[base+2]||'';
      const prerequisite=cells[base+3]||'', subjectType=cells[base+4]||'', component=cells[base+5]||'';
      const maxIA=cells[base+6]||'', maxUE=cells[base+7]||'', total=cells[base+8]||'', credit=cells[base+9]||'';
      if(!program||!title||!sem) return;
      const key=[type,program,sem,code,title].join('|').toLowerCase();
      if(seen.has(key)) return; seen.add(key);
      additions.push([Utilities.getUuid(),session,type,program,stream,sem,code,title,prerequisite,subjectType,component,maxIA,maxUE,total,credit]);
    });
  });
  if(additions.length) r.nep.getRange(r.nep.getLastRow()+1,1,additions.length,15).setValues(additions);
  return {ok:true,added:additions.length,total:r.nep.getLastRow()-1};
}

function htmlCellText_(html) {
  return String(html||'').replace(/<br\s*\/?\s*>/gi,' ').replace(/<[^>]*>/g,' ')
    .replace(/&nbsp;/gi,' ').replace(/&amp;/gi,'&').replace(/&quot;/gi,'"').replace(/&#39;/gi,"'")
    .replace(/&lt;/gi,'<').replace(/&gt;/gi,'>').replace(/&#(\d+);/g,(m,n)=>String.fromCharCode(Number(n)))
    .replace(/\s+/g,' ').trim();
}

function pyqAdminPublish(token, ids) {
  requireAdmin_(token);
  if (!Array.isArray(ids) || !ids.length) throw new Error('Select at least one draft paper.');
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), selected=new Set(ids.map(String));
  let count=0;
  for (let i=1;i<values.length;i++) {
    if (!selected.has(String(values[i][0]))) continue;
    const fileId=String(values[i][7] || '');
    const file=DriveApp.getFileById(fileId);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
    file.setShareableByEditors(false);
    r.papers.getRange(i+1,9).setValue('Published');
    count++;
  }
  return {ok:true,count:count};
}

function pyqAdminDelete(token, id) {
  requireAdmin_(token);
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues();
  for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
    const fileId=String(values[i][7] || '');
    if(fileId) DriveApp.getFileById(fileId).setTrashed(true);
    r.papers.deleteRow(i+1);
    return {ok:true};
  }
  throw new Error('Paper not found.');
}


function getResourceLibrary_() {
  const r=getPyqResources_();
  let sheet=r.ss.getSheetByName('Resources');
  if(!sheet){
    sheet=r.ss.insertSheet('Resources');
    sheet.appendRow(['Resource ID','Created At','Title','Description','Resource Type','Department','Course','Semester','Subject','File Name','Drive File ID','Status','Published At']);
    sheet.setFrozenRows(1);sheet.getRange(1,1,1,13).setFontWeight('bold');
  }
  let folder;
  const props=PropertiesService.getScriptProperties();
  const id=props.getProperty('SCRIBHANA_RESOURCES_FOLDER_ID');
  if(id){try{folder=DriveApp.getFolderById(id);}catch(e){}}
  if(!folder){folder=DriveApp.createFolder('Scribhana Study Resources');props.setProperty('SCRIBHANA_RESOURCES_FOLDER_ID',folder.getId());}
  folder.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  let reports=r.ss.getSheetByName('Resource Reports');
  if(!reports){reports=r.ss.insertSheet('Resource Reports');reports.appendRow(['Report ID','Submitted At','Resource ID','Resource Title','Resource Type','Department','Course','Semester','Subject','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);reports.setFrozenRows(1);reports.getRange(1,1,1,15).setFontWeight('bold');}
  return {sheet:sheet,folder:folder,reports:reports};
}


function saveResourceReport_(data) {
  enforceGlobalPublicRateLimit_();
  if (!data || typeof data !== 'object') throw new Error('Invalid report.');
  const requestId=String(data.requestId||'').trim();
  if(!/^[A-Za-z0-9_-]{12,100}$/.test(requestId))throw new Error('Invalid report request. Please refresh and try again.');
  const previous=claimSubmissionRequest_(requestId);if(previous)return previous;
  const name=String(data.name||'').trim();
  if(!/^[A-Za-z ]{1,50}$/.test(name))throw new Error('Enter your name using English letters and spaces (maximum 50 characters).');
  let contact=clean(data.contact,254);
  if(/^\d{10}$/.test(contact))contact='+91'+contact;
  else if(!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(contact))throw new Error('Enter a valid 10-digit Indian phone number or a valid email address.');
  const issues=['Incorrect or misleading content','Unreadable or damaged file','Wrong subject, course or semester','Duplicate resource','Other'];
  const issue=String(data.issue||'').trim();if(!issues.includes(issue))throw new Error('Choose the problem you noticed.');
  const resourceId=String(data.resourceId||'').trim();if(!resourceId)throw new Error('The resource could not be identified.');
  enforceSubmissionRateLimit_(contact);
  const lib=getResourceLibrary_(),values=lib.sheet.getDataRange().getDisplayValues();
  const resource=values.slice(1).find(row=>String(row[0])===resourceId&&String(row[11])==='Published');
  if(!resource)throw new Error('This resource is no longer available. Please refresh and try again.');
  const studentId=getOrCreateStudent_(name,contact);
  const reports=lib.reports;
  const reportId='RSR-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  reports.appendRow([reportId,new Date(),resourceId,resource[2],resource[4],resource[5],resource[6],resource[7],resource[8],issue,sheetSafe_(clean(data.details,1200)),sheetSafe_(name),sheetSafe_(contact),studentId,'Received']);
  try{MailApp.sendEmail({to:NOTIFY_EMAIL,subject:'Scribhana resource report · '+reportId,body:['A study resource problem was reported on Scribhana.','','Report ID: '+reportId,'Student ID: '+studentId,'Student: '+name,'Contact: '+contact,'Resource: '+resource[2],'Type: '+resource[4],'Department / Course: '+[resource[5],resource[6]].filter(Boolean).join(' · '),'Semester: '+resource[7],'Subject: '+resource[8],'Issue: '+issue,'Details: '+clean(data.details,1200)].join('\n')});}catch(err){}
  const response={ok:true,reportId};rememberSubmissionRequest_(requestId,response);return response;
}

function adminListResourceReports(token) {
  requireAdmin_(token);
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getValues();
  if(values.length<2)return [];
  return values.slice(1).map(row=>({reportId:String(row[0]||''),submittedAt:row[1] instanceof Date?row[1].toISOString():String(row[1]||''),resourceId:String(row[2]||''),title:String(row[3]||''),type:String(row[4]||''),department:String(row[5]||''),course:String(row[6]||''),semester:String(row[7]||''),subject:String(row[8]||''),issue:String(row[9]||''),details:String(row[10]||''),name:String(row[11]||''),contact:String(row[12]||''),studentId:String(row[13]||''),status:String(row[14]||'Received')})).reverse();
}


function adminDeleteResourceReport(token, reportId) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getResourceLibrary_().reports, values=sheet.getDataRange().getDisplayValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(reportId)) { sheet.deleteRow(i+1); return {ok:true}; }
    throw new Error('Resource report not found.');
  } finally { lock.releaseLock(); }
}

function adminUpdateResourceReportStatus(token,reportId,status) {
  requireAdmin_(token);
  if(!['Received','Under Review','Resolved','Rejected'].includes(status))throw new Error('Invalid report status.');
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getDisplayValues();
  for(let i=1;i<values.length;i++)if(String(values[i][0])===String(reportId)){sheet.getRange(i+1,15).setValue(status);return {ok:true};}
  throw new Error('Resource report not found.');
}

function resourceAdminInit(token){
  requireAdmin_(token);
  const r=getResourceLibrary_(),v=r.sheet.getDataRange().getValues();
  return {items:v.length<2?[]:v.slice(1).map(x=>({id:String(x[0]),createdAt:x[1] instanceof Date?x[1].toISOString():String(x[1]||''),title:String(x[2]||''),description:String(x[3]||''),type:String(x[4]||''),department:String(x[5]||''),course:String(x[6]||''),semester:String(x[7]||''),subject:String(x[8]||''),fileName:String(x[9]||''),fileId:String(x[10]||''),status:String(x[11]||'Draft')})).reverse()};
}

function resourceAdminUpload(token,payload){
  requireAdmin_(token);
  if(!payload||!payload.file||!payload.file.data)throw new Error('Choose a file to upload.');
  const title=clean(payload.title,140),description=clean(payload.description,1000);
  if(!title)throw new Error('Enter a resource title.');
  const type=clean(payload.type,50);
  const allowedTypes=['Notes','Study Guide','Syllabus','Reference Material','Other'];
  if(!allowedTypes.includes(type))throw new Error('Choose a resource type.');
  const name=safeFileName_(clean(payload.file.name,100)||'resource',100);
  const ext=name.includes('.')?name.split('.').pop().toLowerCase():'';
  const allowed=['pdf','doc','docx','ppt','pptx','png','jpg','jpeg'];
  if(!allowed.includes(ext))throw new Error('Use PDF, DOC, DOCX, PPT, PPTX, PNG or JPG files.');
  const encoded=String(payload.file.data);
  if(encoded.length>Math.ceil(8*1024*1024*4/3)+8)throw new Error('File must be 8 MB or smaller.');
  const bytes=Utilities.base64Decode(encoded);
  if(!bytes.length||bytes.length>8*1024*1024||!validFileSignature_(bytes,ext))throw new Error('The file content does not match its file type or exceeds 8 MB.');
  const mime={pdf:'application/pdf',doc:'application/msword',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',ppt:'application/vnd.ms-powerpoint',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation',png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg'}[ext];
  const lib=getResourceLibrary_(),file=lib.folder.createFile(Utilities.newBlob(bytes,mime,name));
  file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  const id='RES-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  lib.sheet.appendRow([id,new Date(),title,description,type,clean(payload.department,140),clean(payload.course,140),clean(payload.semester,50),clean(payload.subject,160),file.getName(),file.getId(),'Draft','']);
  return {ok:true,id:id};
}

function resourceAdminSetStatus(token,id,status){
  requireAdmin_(token);
  if(!['Draft','Published','Archived'].includes(status))throw new Error('Invalid resource status.');
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++){
    if(String(v[i][0])===String(id)){
      const file=DriveApp.getFileById(String(v[i][10]));
      if(status==='Published'){
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
        lib.sheet.getRange(i+1,13).setValue(v[i][12]||new Date());
      }else{
        file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
        if(status==='Draft')lib.sheet.getRange(i+1,13).clearContent();
      }
      lib.sheet.getRange(i+1,12).setValue(status);
      return {ok:true};
    }
  }
  throw new Error('Resource not found.');
}

function resourceAdminDelete(token,id){
  requireAdmin_(token);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++)if(String(v[i][0])===String(id)){
    const fileId=String(v[i][10]||'');
    if(fileId)DriveApp.getFileById(fileId).setTrashed(true);
    lib.sheet.deleteRow(i+1);return {ok:true};
  }
  throw new Error('Resource not found.');
}

function publicResourceFeed_(e){
  const callback=String(e.parameter.callback||'');
  if(!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback))return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getDisplayValues(),items=[];
  for(let i=1;i<v.length;i++){
    const x=v[i];if(x[11]!=='Published')continue;
    const fileId=String(x[10]||'');if(!fileId)continue;
    items.push({id:x[0],title:x[2],description:x[3],type:x[4],department:x[5],course:x[6],semester:x[7],subject:x[8],fileName:x[9],previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(fileId)+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(fileId)});
  }
  return ContentService.createTextOutput(callback+'('+JSON.stringify({resources:items})+');').setMimeType(ContentService.MimeType.JAVASCRIPT);
}


function publicPyqFeed_(e) {
  const callback=String(e.parameter.callback || '');
  if (!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback)) {
    return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  }
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), out=[];
  for(let i=1;i<values.length;i++) {
    const row=values[i];
    if(String(row[8])!=='Published') continue;
    out.push({id:String(row[0]),section:String(row[10]||'Major'),nepCategory:String(row[11]||''),program:String(row[12]||''),minorStream:String(row[13]||''),paperCode:String(row[14]||''),title:String(row[15]||''),prerequisite:String(row[16]||''),subjectType:String(row[17]||''),component:String(row[18]||''),maxIA:String(row[19]||''),maxUE:String(row[20]||''),total:String(row[21]||''),credit:String(row[22]||''),session:String(row[23]||''),department:String(row[1]),course:String(row[2]),semester:String(row[3]),subject:String(row[4]),year:String(row[5]),fileName:String(row[6]),previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(String(row[7]))+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(String(row[7]))});
  }
  const catalog=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]).map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  const body=callback+'('+JSON.stringify({papers:out,nepSubjects:catalog})+');';
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JAVASCRIPT);
}
 + rounds + '
function adminSessionVersion_() {
  const props=PropertiesService.getScriptProperties();
  let version=props.getProperty(ADMIN_SESSION_VERSION_PROPERTY_);
  if(!version){version=Utilities.getUuid();props.setProperty(ADMIN_SESSION_VERSION_PROPERTY_,version);}
  return version;
}
function adminPasswordMatches_(password) {
  const props=PropertiesService.getScriptProperties();
  const hash=props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_),salt=props.getProperty(ADMIN_PASSWORD_SALT_PROPERTY_);
  if(hash&&salt)return securityVerifyPassword_(password,salt,hash);
  const legacy=props.getProperty(ADMIN_PASSWORD_PROPERTY);
  if(!legacy||String(password||'')!==legacy)return false;
  const newSalt=Utilities.getUuid()+Utilities.getUuid(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=newSalt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(legacy,newSalt);
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  return true;
}
function adminLogin(password) {
  const props=PropertiesService.getScriptProperties();
  if(!props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_)&&!props.getProperty(ADMIN_PASSWORD_PROPERTY))throw new Error('Admin password is not configured. Set SCRIBHANA_ADMIN_PASSWORD in Apps Script Script properties.');
  const cache=CacheService.getScriptCache(),failureKey='scribhana_admin_login_failures_v2',lock=LockService.getScriptLock();
  lock.waitLock(10000);try{if(Number(cache.get(failureKey)||0)>=10)throw new Error('Too many failed login attempts. Please wait 15 minutes before trying again.');}finally{lock.releaseLock();}
  if(!adminPasswordMatches_(String(password||''))){
    lock.waitLock(10000);try{cache.put(failureKey,String(Number(cache.get(failureKey)||0)+1),900);}finally{lock.releaseLock();}
    throw new Error('Incorrect password.');
  }
  cache.remove(failureKey);
  const token=Utilities.getUuid()+Utilities.getUuid();
  cache.put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);
  return {token:token,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function adminChangePassword(token,currentPassword,newPassword) {
  requireAdmin_(token);
  const next=String(newPassword||'');
  if(next.length<14||next.length>128)throw new Error('Use a new admin password between 14 and 128 characters.');
  if(!adminPasswordMatches_(String(currentPassword||'')))throw new Error('Your current password is incorrect.');
  if(next===String(currentPassword||''))throw new Error('Choose a different password from your current one.');
  const salt=Utilities.getUuid()+Utilities.getUuid(),props=PropertiesService.getScriptProperties(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=salt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(next,salt);values[ADMIN_SESSION_VERSION_PROPERTY_]=Utilities.getUuid();
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  const newToken=Utilities.getUuid()+Utilities.getUuid();
  cacheAdminSession_(newToken);
  return {ok:true,token:newToken,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function cacheAdminSession_(token){CacheService.getScriptCache().put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);}
function adminLogout(token){requireAdmin_(token);CacheService.getScriptCache().remove('scribhana_admin_'+token);return {ok:true};}
function requireAdmin_(token){
  const stored=token?CacheService.getScriptCache().get('scribhana_admin_'+token):null;
  if(!stored||stored!==adminSessionVersion_())throw new Error('Your admin session has expired or been revoked. Please log in again.');
}

function adminListSubmissions(token) {
  requireAdmin_(token);
  const sheet = getSubmissionsSheet_();
  const existing = sheet.getDataRange().getValues();
  for (let i=1;i<existing.length;i++) {
    if (String(existing[i][2] || '') !== 'writer' && !String(existing[i][13] || '').trim() && String(existing[i][3] || '').trim() && String(existing[i][4] || '').trim()) {
      const sid = getOrCreateStudent_(String(existing[i][3]),String(existing[i][4]));
      sheet.getRange(i+1,14).setValue(sid);
    }
  }
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id: String(row[0]),
    submittedAt: row[1] instanceof Date ? row[1].toISOString() : String(row[1]),
    type: String(row[2] || ''),
    name: String(row[3] || ''),
    contact: String(row[4] || ''),
    college: String(row[5] || ''),
    location: String(row[16] || ''),
    workType: String(row[6] || ''),
    subject: String(row[7] || ''),
    deadline: String(row[8] || ''),
    details: String(row[9] || ''),
    fileName: String(row[10] || ''),
    fileUrl: String(row[11] || ''),
    status: String(row[12] || 'Pending'),
    studentId: String(row[13] || '')
  })).reverse();
}


function getStudentDirectorySheet_() {
  getSubmissionsSheet_();
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(SHEET_PROPERTY));
  let sheet = ss.getSheetByName('Students');
  if (!sheet) sheet = ss.insertSheet('Students');
  if (!sheet.getLastRow()) {
    sheet.appendRow(['Scribhana Student ID','Created At','Name','Contact','Normalised Contact']);
    sheet.setFrozenRows(1);
    sheet.getRange(1,1,1,5).setFontWeight('bold');
  }
  return sheet;
}

function normaliseStudentContact_(contact) {
  return String(contact || '').replace(/\s+/g,'').toLowerCase();
}

function getOrCreateStudent_(name, contact) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getStudentDirectorySheet_();
    const key = normaliseStudentContact_(contact);
    const rows = sheet.getDataRange().getDisplayValues();
    for (let i=1;i<rows.length;i++) {
      if (rows[i][4] === key) {
          return rows[i][0];
      }
    }
    const id = 'SCR-' + Utilities.getUuid().replace(/-/g,'').slice(0,8).toUpperCase();
    sheet.appendRow([id,new Date(),sheetSafe_(name),sheetSafe_(contact),key]);
    return id;
  } finally {
    lock.releaseLock();
  }
}

function adminSearchStudents(token, query, offset, contactType, sort) {
  requireAdmin_(token);
  const q = String(query || '').trim().toLowerCase();
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues().slice(1);
  const matches = rows.filter(r => {
    const contact = String(r[3] || '');
    const kind = contact.includes('@') ? 'email' : 'phone';
    return (!q || [r[0],r[2],r[3]].some(v => String(v).toLowerCase().includes(q))) &&
      (!contactType || contactType === 'all' || kind === contactType);
  });
  if (sort === 'name') matches.sort((a,b) => String(a[2]).localeCompare(String(b[2])));
  else matches.reverse();
  const start = Math.max(0, Math.floor(Number(offset) || 0));
  return matches.slice(start,start+30).map(r => ({studentId:r[0],createdAt:r[1],name:r[2],contact:r[3]}));
}

function adminGetStudentProfile(token, studentId) {
  requireAdmin_(token);
  const id = String(studentId || '').trim().toUpperCase();
  if (!/^SCR-[A-F0-9]{8}$/.test(id)) throw new Error('Enter a valid Scribhana Student ID.');
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues();
  const found = rows.slice(1).find(r => r[0] === id);
  if (!found) throw new Error('Student not found.');
  const submissions = adminListSubmissions(token).filter(r => r.studentId === id);
  const reports = adminListPdfReports(token).filter(r => r.studentId === id);
  return {studentId:id,createdAt:found[1],name:found[2],contact:found[3],submissions:submissions,reports:reports};
}


function adminDeleteSubmission(token, id) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getSubmissionsSheet_(), values=sheet.getDataRange().getValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
      const fileUrl=String(values[i][11]||'');
      if(fileUrl) { const match=fileUrl.match(/[-\w]{25,}/); if(match) DriveApp.getFileById(match[0]).setTrashed(true); }
      sheet.deleteRow(i+1); return {ok:true};
    }
    throw new Error('Submission not found.');
  } finally { lock.releaseLock(); }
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
        const match = fileUrl.match(/[-\w]{25,}/);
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


function validateDeadline_(value) {
  const deadline = String(value || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(deadline)) throw new Error('Choose a valid deadline.');
  const parts = deadline.split('-').map(Number);
  const chosen = new Date(parts[0], parts[1] - 1, parts[2]);
  if (chosen.getFullYear() !== parts[0] || chosen.getMonth() !== parts[1] - 1 || chosen.getDate() !== parts[2]) {
    throw new Error('Choose a valid deadline.');
  }
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const latest = new Date(today);
  latest.setFullYear(latest.getFullYear() + 1);
  if (chosen < today || chosen > latest) throw new Error('Deadline must be between today and one year from today.');
  return deadline;
}

function enforceSubmissionRateLimit_(contact) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(contact).toLowerCase());
  const key = 'scribhana_rate_' + Utilities.base64EncodeWebSafe(digest).slice(0, 32);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache();
    const count = Number(cache.get(key) || 0);
    if (count >= 5) throw new Error('Too many submissions from these contact details. Please try again later.');
    cache.put(key, String(count + 1), 600);
  } finally {
    lock.releaseLock();
  }
}

// Inspect Office Open XML ZIP metadata without decompressing its contents.
// This avoids ZIP-bomb style expansion during upload validation.
function safeOfficeZipContains_(bytes, requiredPart) {
  const b = bytes.map(value => value & 255);
  const read16 = offset => b[offset] | (b[offset + 1] << 8);
  const read32 = offset => (b[offset] | (b[offset + 1] << 8) |
    (b[offset + 2] << 16) | (b[offset + 3] << 24)) >>> 0;
  const min = Math.max(0, b.length - 65557);
  let end = -1;
  for (let i = b.length - 22; i >= min; i--) {
    if (read32(i) === 0x06054b50) { end = i; break; }
  }
  if (end < 0 || end + 22 > b.length) return false;

  // Reject multi-disk and ZIP64 archives; only ordinary ZIP files are accepted.
  if (read16(end + 4) !== 0 || read16(end + 6) !== 0 ||
      read16(end + 8) !== read16(end + 10) ||
      read16(end + 10) === 0 || read16(end + 10) > 500) return false;
  const commentLength = read16(end + 20);
  if (end + 22 + commentLength !== b.length) return false;

  const entryCount = read16(end + 10);
  const directorySize = read32(end + 12);
  const directoryOffset = read32(end + 16);
  if (directorySize === 0xffffffff || directoryOffset === 0xffffffff ||
      directoryOffset + directorySize > end || directorySize > 2 * 1024 * 1024) return false;

  let cursor = directoryOffset;
  const directoryEnd = directoryOffset + directorySize;
  let totalExpanded = 0;
  let foundRequiredPart = false;
  let foundContentTypes = false;

  for (let i = 0; i < entryCount; i++) {
    if (cursor + 46 > directoryEnd || read32(cursor) !== 0x02014b50) return false;
    const flags = read16(cursor + 8);
    const method = read16(cursor + 10);
    const compressedSize = read32(cursor + 20);
    const expandedSize = read32(cursor + 24);
    const nameLength = read16(cursor + 28);
    const extraLength = read16(cursor + 30);
    const entryCommentLength = read16(cursor + 32);
    const diskStart = read16(cursor + 34);
    const next = cursor + 46 + nameLength + extraLength + entryCommentLength;

    if (next > directoryEnd || diskStart !== 0 ||
        (flags & 1) !== 0 || (method !== 0 && method !== 8) ||
        compressedSize === 0xffffffff || expandedSize === 0xffffffff ||
        expandedSize > 25 * 1024 * 1024) return false;

    const nameBytes = b.slice(cursor + 46, cursor + 46 + nameLength);
    const name = Utilities.newBlob(nameBytes).getDataAsString('UTF-8');
    if (!name || name.charAt(0) === '/' || name.indexOf('\\') >= 0 ||
        name.split('/').some(part => part === '..')) return false;

    totalExpanded += expandedSize;
    if (totalExpanded > 50 * 1024 * 1024) return false;
    if (name === requiredPart) foundRequiredPart = true;
    if (name === '[Content_Types].xml') foundContentTypes = true;
    if (/vbaProject\.bin$/i.test(name)) return false;
    cursor = next;
  }

  return cursor === directoryEnd && foundRequiredPart && foundContentTypes;
}

function validFileSignature_(bytes, ext) {
  const b = bytes.map(value => value & 255);
  const starts = values => values.every((value, index) => b[index] === value);
  if (ext === 'pdf') return starts([37,80,68,70,45]);
  if (ext === 'png') return starts([137,80,78,71,13,10,26,10]);
  if (ext === 'jpg' || ext === 'jpeg') return starts([255,216,255]);
  if (ext === 'webp') return b.length >= 12 && starts([82,73,70,70]) && b.slice(8,12).join(',') === '87,69,66,80';
  if (ext === 'doc') return starts([208,207,17,224,161,177,26,225]);
  if (ext === 'docx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'word/document.xml');
  if (ext === 'pptx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'ppt/presentation.xml');
  if (ext === 'ppt') return starts([208,207,17,224,161,177,26,225]);
  return false;
}

function safeFileName_(name, maxLength) {
  return Array.from(String(name)).map(ch => {
    const n = ch.charCodeAt(0);
    return ch === '/' || ch === String.fromCharCode(92) || n < 32 ? '_' : ch;
  }).join('').slice(0, Number(maxLength) || 180);
}

function sheetSafe_(value) {
  const text = String(value == null ? '' : value);
  const first = text.trimStart().charAt(0);
  return '=+-@'.includes(first) ? "'" + text : text;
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

// Private maintenance helper: the trailing underscore stops web visitors calling it.
function secureExistingSubmissionFiles_() {
  const sheet = getSubmissionsSheet_();
  const values = sheet.getDataRange().getValues();
  let secured = 0;
  for (let i = 1; i < values.length; i++) {
    const fileUrl = String(values[i][11] || '');
    if (!fileUrl) continue;
    const match = fileUrl.match(/[-\w]{25,}/);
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


// PYQ library: all draft files and folders stay private. Only individually
// published PDFs receive link-view access.
function getPyqResources_() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty('SCRIBHANA_PYQ_FOLDER_ID');
  let folder;
  if (folderId) {
    try { folder = DriveApp.getFolderById(folderId); } catch (err) { folder = null; }
  }
  if (!folder) {
    folder = DriveApp.createFolder(PYQ_FOLDER_NAME);
    props.setProperty('SCRIBHANA_PYQ_FOLDER_ID', folder.getId());
  }
  folder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  let sheetId = props.getProperty(PYQ_SHEET_PROPERTY);
  let ss;
  if (sheetId) {
    try { ss = SpreadsheetApp.openById(sheetId); } catch (err) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('Scribhana PYQ Library');
    props.setProperty(PYQ_SHEET_PROPERTY, ss.getId());
  }
  let papers = ss.getSheetByName('Papers');
  if (!papers) papers = ss.insertSheet('Papers');
  if (!papers.getLastRow()) {
    papers.appendRow(['ID','Department','Course','Semester','Subject','Exam Year','File Name','Drive File ID','Status','Uploaded At']);
    papers.setFrozenRows(1);
  }
  let nep = ss.getSheetByName('NEP Subjects');
  if (!nep) nep = ss.insertSheet('NEP Subjects');
  if (!nep.getLastRow()) {
    nep.appendRow(['Catalogue ID','Session','Category','Program / Department','Minor Stream','Semester','Paper Code','Title','Prerequisite','Subject Type','Component','Max IA','Max UE','Total','Credit']);
    nep.setFrozenRows(1);
  }
  let reports = ss.getSheetByName('PDF Reports');
  if (!reports) reports = ss.insertSheet('PDF Reports');
  if (!reports.getLastRow()) {
    reports.appendRow(['Report ID','Submitted At','Paper ID','Section','Department / Programme','Course','Semester','Subject','Exam Year','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);
    reports.setFrozenRows(1);
    reports.getRange(1,1,1,15).setFontWeight('bold');
  }
  let categories = ss.getSheetByName('Categories');
  if (!categories) categories = ss.insertSheet('Categories');
  if (!categories.getLastRow()) {
    categories.appendRow(['Type','Value']);
    categories.setFrozenRows(1);
  }
  return {folder:folder,ss:ss,papers:papers,categories:categories,nep:nep,reports:reports};
}

function pyqAdminInit(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.categories.getDataRange().getDisplayValues().slice(1);
  const categories = {};
  values.forEach(row => {
    const type = String(row[0] || '');
    const value = String(row[1] || '').trim();
    if (type && value) (categories[type] || (categories[type] = [])).push(value);
  });
  const nr=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]);
  const nepSubjects=nr.map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  return {categories:categories,items:pyqAdminList(token),nepSubjects:nepSubjects};
}

function pyqAdminSeedCategories(token, entries) {
  requireAdmin_(token);
  if (!Array.isArray(entries)) throw new Error('Invalid category list.');
  const allowed = ['Department','Course','Semester','Subject'];
  const sheet = getPyqResources_().categories;
  const existing = sheet.getDataRange().getDisplayValues().slice(1);
  const seen = new Set(existing.map(r => String(r[0])+'|'+String(r[1]).toLowerCase()));
  const additions = [];
  entries.forEach(item => {
    const type = String(item && item.type || '').trim();
    const value = clean(item && item.value, 180);
    if (!allowed.includes(type) || !value) return;
    const key = type+'|'+value.toLowerCase();
    if (!seen.has(key)) { seen.add(key); additions.push([type,value]); }
  });
  if (additions.length) sheet.getRange(sheet.getLastRow()+1,1,additions.length,2).setValues(additions);
  return {added:additions.length};
}

function pyqAdminList(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.papers.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id:String(row[0]),department:String(row[1]),course:String(row[2]),
    semester:String(row[3]),subject:String(row[4]),year:String(row[5]),
    fileName:String(row[6]),fileId:String(row[7]),status:String(row[8] || 'Draft'),
    uploadedAt:row[9] instanceof Date ? row[9].toISOString() : String(row[9] || ''),
    section:String(row[10] || 'Major'),nepCategory:String(row[11] || ''),program:String(row[12] || ''),
    minorStream:String(row[13] || ''),paperCode:String(row[14] || ''),title:String(row[15] || '')
  })).reverse();
}

function pyqAdminAddCategory(token, type, value) {
  requireAdmin_(token);
  const allowed = ['Department','Course','Semester','Subject'];
  type = String(type || '').trim();
  value = clean(value, 160);
  if (!allowed.includes(type) || !value) throw new Error('Choose a category type and enter a value.');
  const sheet = getPyqResources_().categories;
  const rows = sheet.getDataRange().getDisplayValues();
  if (rows.slice(1).some(r => r[0] === type && r[1].toLowerCase() === value.toLowerCase())) throw new Error('That category already exists.');
  sheet.appendRow([type,value]);
  return {ok:true};
}

function pyqAdminUpload(token, payload) {
  requireAdmin_(token);
  if (!payload || !Array.isArray(payload.files) || !payload.files.length) throw new Error('Choose at least one PDF.');
  const meta=payload.metadata||{}, section=meta.section==='NEP'?'NEP':'Major';
  const year=clean(meta.year,12);
  if (!/^\d{4}$/.test(year)) throw new Error('Enter a four-digit examination year.');
  const r=getPyqResources_(), lock=LockService.getScriptLock(), created=[];
  let details;
  if(section==='NEP'){
    const rows=r.nep.getDataRange().getDisplayValues();
    const found=rows.slice(1).find(x=>String(x[0])===String(meta.nepId||''));
    if(!found) throw new Error('Choose a subject from the imported NEP catalogue.');
    details={department:found[3],course:'NEP',semester:'Semester '+found[5],subject:found[7],category:found[2],program:found[3],stream:found[4],code:found[6],title:found[7],prerequisite:found[8],subjectType:found[9],component:found[10],maxIA:found[11],maxUE:found[12],total:found[13],credit:found[14],session:found[1]};
  } else {
    details={department:clean(meta.department,160),course:clean(meta.course,180),semester:clean(meta.semester,80),subject:''};
    if(!details.department||!details.course||!details.semester) throw new Error('Choose a department, course and semester.');
  }
  lock.waitLock(20000);
  try {
    payload.files.forEach(item=>{
      const name=safeFileName_(clean(item.name,180)||'question-paper.pdf');
      if(!/\.pdf$/i.test(name)) throw new Error('Only PDF files are accepted: '+name);
      const encoded=String(item.data||'');
      if(!encoded||encoded.length>Math.ceil(PYQ_MAX_FILE_BYTES*4/3)+8) throw new Error(name+' exceeds the 8 MB limit.');
      const bytes=Utilities.base64Decode(encoded);
      if(!bytes.length||bytes.length>PYQ_MAX_FILE_BYTES||!validFileSignature_(bytes,'pdf')) throw new Error(name+' is not a valid PDF or exceeds 8 MB.');
      const file=r.folder.createFile(Utilities.newBlob(bytes,'application/pdf',name));lockDownFile_(file);
      const id=Utilities.getUuid();
      const row=[id,details.department,details.course,details.semester,details.subject,year,name,file.getId(),'Draft',new Date(),section,details.category||'',details.program||'',details.stream||'',details.code||'',details.title||'',details.prerequisite||'',details.subjectType||'',details.component||'',details.maxIA||'',details.maxUE||'',details.total||'',details.credit||'',details.session||''];
      r.papers.getRange(r.papers.getLastRow()+1,1,1,row.length).setValues([row]);
      created.push({id:id,name:name});
    });
  } finally { lock.releaseLock(); }
  return {ok:true,created:created};
}

// Imports Jamia's live NEP catalogue into the private library for searchable upload metadata.
function pyqAdminImportNepCatalogue(token) {
  requireAdmin_(token);
  const r=getPyqResources_(), types=['Minor','MDC','AEC','SEC','VAC'], session='2026-27';
  const existing=r.nep.getDataRange().getDisplayValues();
  const seen=new Set(existing.slice(1).map(x=>[x[2],x[3],x[5],x[6],x[7]].join('|').toLowerCase()));
  const additions=[];
  types.forEach(type=>{
    const response=UrlFetchApp.fetch('https://jmicoe.in/NEP.aspx?type='+type,{muteHttpExceptions:true,followRedirects:true});
    if(response.getResponseCode()!==200) throw new Error('Jamia catalogue could not be fetched for '+type+'.');
    const html=response.getContentText();
    const table=(html.match(/<table[\s\S]*?<\/table>/ig)||[]).find(t=>/Program\s*\/\s*Deptt/i.test(t)&&/Prerequisite/i.test(t));
    if(!table) throw new Error('Could not read the '+type+' subject table from Jamia. No data was imported for this category.');
    const rows=table.match(/<tr\b[\s\S]*?<\/tr>/ig)||[];
    rows.forEach(tr=>{
      const cells=(tr.match(/<t[dh]\b[\s\S]*?<\/t[dh]>/ig)||[]).map(cell=>htmlCellText_(cell));
      if(!cells.length||!/^\d+$/.test(cells[0])) return;
      const minor=type==='Minor', offset=minor?1:0;
      const program=cells[1]||'', stream=minor?(cells[2]||''):'', base=minor?3:2;
      const sem=cells[base]||'', code=cells[base+1]||'', title=cells[base+2]||'';
      const prerequisite=cells[base+3]||'', subjectType=cells[base+4]||'', component=cells[base+5]||'';
      const maxIA=cells[base+6]||'', maxUE=cells[base+7]||'', total=cells[base+8]||'', credit=cells[base+9]||'';
      if(!program||!title||!sem) return;
      const key=[type,program,sem,code,title].join('|').toLowerCase();
      if(seen.has(key)) return; seen.add(key);
      additions.push([Utilities.getUuid(),session,type,program,stream,sem,code,title,prerequisite,subjectType,component,maxIA,maxUE,total,credit]);
    });
  });
  if(additions.length) r.nep.getRange(r.nep.getLastRow()+1,1,additions.length,15).setValues(additions);
  return {ok:true,added:additions.length,total:r.nep.getLastRow()-1};
}

function htmlCellText_(html) {
  return String(html||'').replace(/<br\s*\/?\s*>/gi,' ').replace(/<[^>]*>/g,' ')
    .replace(/&nbsp;/gi,' ').replace(/&amp;/gi,'&').replace(/&quot;/gi,'"').replace(/&#39;/gi,"'")
    .replace(/&lt;/gi,'<').replace(/&gt;/gi,'>').replace(/&#(\d+);/g,(m,n)=>String.fromCharCode(Number(n)))
    .replace(/\s+/g,' ').trim();
}

function pyqAdminPublish(token, ids) {
  requireAdmin_(token);
  if (!Array.isArray(ids) || !ids.length) throw new Error('Select at least one draft paper.');
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), selected=new Set(ids.map(String));
  let count=0;
  for (let i=1;i<values.length;i++) {
    if (!selected.has(String(values[i][0]))) continue;
    const fileId=String(values[i][7] || '');
    const file=DriveApp.getFileById(fileId);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
    file.setShareableByEditors(false);
    r.papers.getRange(i+1,9).setValue('Published');
    count++;
  }
  return {ok:true,count:count};
}

function pyqAdminDelete(token, id) {
  requireAdmin_(token);
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues();
  for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
    const fileId=String(values[i][7] || '');
    if(fileId) DriveApp.getFileById(fileId).setTrashed(true);
    r.papers.deleteRow(i+1);
    return {ok:true};
  }
  throw new Error('Paper not found.');
}


function getResourceLibrary_() {
  const r=getPyqResources_();
  let sheet=r.ss.getSheetByName('Resources');
  if(!sheet){
    sheet=r.ss.insertSheet('Resources');
    sheet.appendRow(['Resource ID','Created At','Title','Description','Resource Type','Department','Course','Semester','Subject','File Name','Drive File ID','Status','Published At']);
    sheet.setFrozenRows(1);sheet.getRange(1,1,1,13).setFontWeight('bold');
  }
  let folder;
  const props=PropertiesService.getScriptProperties();
  const id=props.getProperty('SCRIBHANA_RESOURCES_FOLDER_ID');
  if(id){try{folder=DriveApp.getFolderById(id);}catch(e){}}
  if(!folder){folder=DriveApp.createFolder('Scribhana Study Resources');props.setProperty('SCRIBHANA_RESOURCES_FOLDER_ID',folder.getId());}
  folder.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  let reports=r.ss.getSheetByName('Resource Reports');
  if(!reports){reports=r.ss.insertSheet('Resource Reports');reports.appendRow(['Report ID','Submitted At','Resource ID','Resource Title','Resource Type','Department','Course','Semester','Subject','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);reports.setFrozenRows(1);reports.getRange(1,1,1,15).setFontWeight('bold');}
  return {sheet:sheet,folder:folder,reports:reports};
}


function saveResourceReport_(data) {
  enforceGlobalPublicRateLimit_();
  if (!data || typeof data !== 'object') throw new Error('Invalid report.');
  const requestId=String(data.requestId||'').trim();
  if(!/^[A-Za-z0-9_-]{12,100}$/.test(requestId))throw new Error('Invalid report request. Please refresh and try again.');
  const previous=claimSubmissionRequest_(requestId);if(previous)return previous;
  const name=String(data.name||'').trim();
  if(!/^[A-Za-z ]{1,50}$/.test(name))throw new Error('Enter your name using English letters and spaces (maximum 50 characters).');
  let contact=clean(data.contact,254);
  if(/^\d{10}$/.test(contact))contact='+91'+contact;
  else if(!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(contact))throw new Error('Enter a valid 10-digit Indian phone number or a valid email address.');
  const issues=['Incorrect or misleading content','Unreadable or damaged file','Wrong subject, course or semester','Duplicate resource','Other'];
  const issue=String(data.issue||'').trim();if(!issues.includes(issue))throw new Error('Choose the problem you noticed.');
  const resourceId=String(data.resourceId||'').trim();if(!resourceId)throw new Error('The resource could not be identified.');
  enforceSubmissionRateLimit_(contact);
  const lib=getResourceLibrary_(),values=lib.sheet.getDataRange().getDisplayValues();
  const resource=values.slice(1).find(row=>String(row[0])===resourceId&&String(row[11])==='Published');
  if(!resource)throw new Error('This resource is no longer available. Please refresh and try again.');
  const studentId=getOrCreateStudent_(name,contact);
  const reports=lib.reports;
  const reportId='RSR-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  reports.appendRow([reportId,new Date(),resourceId,resource[2],resource[4],resource[5],resource[6],resource[7],resource[8],issue,sheetSafe_(clean(data.details,1200)),sheetSafe_(name),sheetSafe_(contact),studentId,'Received']);
  try{MailApp.sendEmail({to:NOTIFY_EMAIL,subject:'Scribhana resource report · '+reportId,body:['A study resource problem was reported on Scribhana.','','Report ID: '+reportId,'Student ID: '+studentId,'Student: '+name,'Contact: '+contact,'Resource: '+resource[2],'Type: '+resource[4],'Department / Course: '+[resource[5],resource[6]].filter(Boolean).join(' · '),'Semester: '+resource[7],'Subject: '+resource[8],'Issue: '+issue,'Details: '+clean(data.details,1200)].join('\n')});}catch(err){}
  const response={ok:true,reportId};rememberSubmissionRequest_(requestId,response);return response;
}

function adminListResourceReports(token) {
  requireAdmin_(token);
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getValues();
  if(values.length<2)return [];
  return values.slice(1).map(row=>({reportId:String(row[0]||''),submittedAt:row[1] instanceof Date?row[1].toISOString():String(row[1]||''),resourceId:String(row[2]||''),title:String(row[3]||''),type:String(row[4]||''),department:String(row[5]||''),course:String(row[6]||''),semester:String(row[7]||''),subject:String(row[8]||''),issue:String(row[9]||''),details:String(row[10]||''),name:String(row[11]||''),contact:String(row[12]||''),studentId:String(row[13]||''),status:String(row[14]||'Received')})).reverse();
}


function adminDeleteResourceReport(token, reportId) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getResourceLibrary_().reports, values=sheet.getDataRange().getDisplayValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(reportId)) { sheet.deleteRow(i+1); return {ok:true}; }
    throw new Error('Resource report not found.');
  } finally { lock.releaseLock(); }
}

function adminUpdateResourceReportStatus(token,reportId,status) {
  requireAdmin_(token);
  if(!['Received','Under Review','Resolved','Rejected'].includes(status))throw new Error('Invalid report status.');
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getDisplayValues();
  for(let i=1;i<values.length;i++)if(String(values[i][0])===String(reportId)){sheet.getRange(i+1,15).setValue(status);return {ok:true};}
  throw new Error('Resource report not found.');
}

function resourceAdminInit(token){
  requireAdmin_(token);
  const r=getResourceLibrary_(),v=r.sheet.getDataRange().getValues();
  return {items:v.length<2?[]:v.slice(1).map(x=>({id:String(x[0]),createdAt:x[1] instanceof Date?x[1].toISOString():String(x[1]||''),title:String(x[2]||''),description:String(x[3]||''),type:String(x[4]||''),department:String(x[5]||''),course:String(x[6]||''),semester:String(x[7]||''),subject:String(x[8]||''),fileName:String(x[9]||''),fileId:String(x[10]||''),status:String(x[11]||'Draft')})).reverse()};
}

function resourceAdminUpload(token,payload){
  requireAdmin_(token);
  if(!payload||!payload.file||!payload.file.data)throw new Error('Choose a file to upload.');
  const title=clean(payload.title,140),description=clean(payload.description,1000);
  if(!title)throw new Error('Enter a resource title.');
  const type=clean(payload.type,50);
  const allowedTypes=['Notes','Study Guide','Syllabus','Reference Material','Other'];
  if(!allowedTypes.includes(type))throw new Error('Choose a resource type.');
  const name=safeFileName_(clean(payload.file.name,100)||'resource',100);
  const ext=name.includes('.')?name.split('.').pop().toLowerCase():'';
  const allowed=['pdf','doc','docx','ppt','pptx','png','jpg','jpeg'];
  if(!allowed.includes(ext))throw new Error('Use PDF, DOC, DOCX, PPT, PPTX, PNG or JPG files.');
  const encoded=String(payload.file.data);
  if(encoded.length>Math.ceil(8*1024*1024*4/3)+8)throw new Error('File must be 8 MB or smaller.');
  const bytes=Utilities.base64Decode(encoded);
  if(!bytes.length||bytes.length>8*1024*1024||!validFileSignature_(bytes,ext))throw new Error('The file content does not match its file type or exceeds 8 MB.');
  const mime={pdf:'application/pdf',doc:'application/msword',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',ppt:'application/vnd.ms-powerpoint',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation',png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg'}[ext];
  const lib=getResourceLibrary_(),file=lib.folder.createFile(Utilities.newBlob(bytes,mime,name));
  file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  const id='RES-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  lib.sheet.appendRow([id,new Date(),title,description,type,clean(payload.department,140),clean(payload.course,140),clean(payload.semester,50),clean(payload.subject,160),file.getName(),file.getId(),'Draft','']);
  return {ok:true,id:id};
}

function resourceAdminSetStatus(token,id,status){
  requireAdmin_(token);
  if(!['Draft','Published','Archived'].includes(status))throw new Error('Invalid resource status.');
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++){
    if(String(v[i][0])===String(id)){
      const file=DriveApp.getFileById(String(v[i][10]));
      if(status==='Published'){
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
        lib.sheet.getRange(i+1,13).setValue(v[i][12]||new Date());
      }else{
        file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
        if(status==='Draft')lib.sheet.getRange(i+1,13).clearContent();
      }
      lib.sheet.getRange(i+1,12).setValue(status);
      return {ok:true};
    }
  }
  throw new Error('Resource not found.');
}

function resourceAdminDelete(token,id){
  requireAdmin_(token);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++)if(String(v[i][0])===String(id)){
    const fileId=String(v[i][10]||'');
    if(fileId)DriveApp.getFileById(fileId).setTrashed(true);
    lib.sheet.deleteRow(i+1);return {ok:true};
  }
  throw new Error('Resource not found.');
}

function publicResourceFeed_(e){
  const callback=String(e.parameter.callback||'');
  if(!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback))return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getDisplayValues(),items=[];
  for(let i=1;i<v.length;i++){
    const x=v[i];if(x[11]!=='Published')continue;
    const fileId=String(x[10]||'');if(!fileId)continue;
    items.push({id:x[0],title:x[2],description:x[3],type:x[4],department:x[5],course:x[6],semester:x[7],subject:x[8],fileName:x[9],previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(fileId)+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(fileId)});
  }
  return ContentService.createTextOutput(callback+'('+JSON.stringify({resources:items})+');').setMimeType(ContentService.MimeType.JAVASCRIPT);
}


function publicPyqFeed_(e) {
  const callback=String(e.parameter.callback || '');
  if (!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback)) {
    return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  }
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), out=[];
  for(let i=1;i<values.length;i++) {
    const row=values[i];
    if(String(row[8])!=='Published') continue;
    out.push({id:String(row[0]),section:String(row[10]||'Major'),nepCategory:String(row[11]||''),program:String(row[12]||''),minorStream:String(row[13]||''),paperCode:String(row[14]||''),title:String(row[15]||''),prerequisite:String(row[16]||''),subjectType:String(row[17]||''),component:String(row[18]||''),maxIA:String(row[19]||''),maxUE:String(row[20]||''),total:String(row[21]||''),credit:String(row[22]||''),session:String(row[23]||''),department:String(row[1]),course:String(row[2]),semester:String(row[3]),subject:String(row[4]),year:String(row[5]),fileName:String(row[6]),previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(String(row[7]))+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(String(row[7]))});
  }
  const catalog=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]).map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  const body=callback+'('+JSON.stringify({papers:out,nepSubjects:catalog})+');';
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JAVASCRIPT);
}
 + Utilities.base64Encode(derived);
}
function securityVerifyPassword_(password,salt,storedHash) {
  const parts=String(storedHash||'').split('
function adminSessionVersion_() {
  const props=PropertiesService.getScriptProperties();
  let version=props.getProperty(ADMIN_SESSION_VERSION_PROPERTY_);
  if(!version){version=Utilities.getUuid();props.setProperty(ADMIN_SESSION_VERSION_PROPERTY_,version);}
  return version;
}
function adminPasswordMatches_(password) {
  const props=PropertiesService.getScriptProperties();
  const hash=props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_),salt=props.getProperty(ADMIN_PASSWORD_SALT_PROPERTY_);
  if(hash&&salt)return securityVerifyPassword_(password,salt,hash);
  const legacy=props.getProperty(ADMIN_PASSWORD_PROPERTY);
  if(!legacy||String(password||'')!==legacy)return false;
  const newSalt=Utilities.getUuid()+Utilities.getUuid(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=newSalt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(legacy,newSalt);
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  return true;
}
function adminLogin(password) {
  const props=PropertiesService.getScriptProperties();
  if(!props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_)&&!props.getProperty(ADMIN_PASSWORD_PROPERTY))throw new Error('Admin password is not configured. Set SCRIBHANA_ADMIN_PASSWORD in Apps Script Script properties.');
  const cache=CacheService.getScriptCache(),failureKey='scribhana_admin_login_failures_v2',lock=LockService.getScriptLock();
  lock.waitLock(10000);try{if(Number(cache.get(failureKey)||0)>=10)throw new Error('Too many failed login attempts. Please wait 15 minutes before trying again.');}finally{lock.releaseLock();}
  if(!adminPasswordMatches_(String(password||''))){
    lock.waitLock(10000);try{cache.put(failureKey,String(Number(cache.get(failureKey)||0)+1),900);}finally{lock.releaseLock();}
    throw new Error('Incorrect password.');
  }
  cache.remove(failureKey);
  const token=Utilities.getUuid()+Utilities.getUuid();
  cache.put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);
  return {token:token,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function adminChangePassword(token,currentPassword,newPassword) {
  requireAdmin_(token);
  const next=String(newPassword||'');
  if(next.length<14||next.length>128)throw new Error('Use a new admin password between 14 and 128 characters.');
  if(!adminPasswordMatches_(String(currentPassword||'')))throw new Error('Your current password is incorrect.');
  if(next===String(currentPassword||''))throw new Error('Choose a different password from your current one.');
  const salt=Utilities.getUuid()+Utilities.getUuid(),props=PropertiesService.getScriptProperties(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=salt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(next,salt);values[ADMIN_SESSION_VERSION_PROPERTY_]=Utilities.getUuid();
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  const newToken=Utilities.getUuid()+Utilities.getUuid();
  cacheAdminSession_(newToken);
  return {ok:true,token:newToken,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function cacheAdminSession_(token){CacheService.getScriptCache().put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);}
function adminLogout(token){requireAdmin_(token);CacheService.getScriptCache().remove('scribhana_admin_'+token);return {ok:true};}
function requireAdmin_(token){
  const stored=token?CacheService.getScriptCache().get('scribhana_admin_'+token):null;
  if(!stored||stored!==adminSessionVersion_())throw new Error('Your admin session has expired or been revoked. Please log in again.');
}

function adminListSubmissions(token) {
  requireAdmin_(token);
  const sheet = getSubmissionsSheet_();
  const existing = sheet.getDataRange().getValues();
  for (let i=1;i<existing.length;i++) {
    if (String(existing[i][2] || '') !== 'writer' && !String(existing[i][13] || '').trim() && String(existing[i][3] || '').trim() && String(existing[i][4] || '').trim()) {
      const sid = getOrCreateStudent_(String(existing[i][3]),String(existing[i][4]));
      sheet.getRange(i+1,14).setValue(sid);
    }
  }
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id: String(row[0]),
    submittedAt: row[1] instanceof Date ? row[1].toISOString() : String(row[1]),
    type: String(row[2] || ''),
    name: String(row[3] || ''),
    contact: String(row[4] || ''),
    college: String(row[5] || ''),
    location: String(row[16] || ''),
    workType: String(row[6] || ''),
    subject: String(row[7] || ''),
    deadline: String(row[8] || ''),
    details: String(row[9] || ''),
    fileName: String(row[10] || ''),
    fileUrl: String(row[11] || ''),
    status: String(row[12] || 'Pending'),
    studentId: String(row[13] || '')
  })).reverse();
}


function getStudentDirectorySheet_() {
  getSubmissionsSheet_();
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(SHEET_PROPERTY));
  let sheet = ss.getSheetByName('Students');
  if (!sheet) sheet = ss.insertSheet('Students');
  if (!sheet.getLastRow()) {
    sheet.appendRow(['Scribhana Student ID','Created At','Name','Contact','Normalised Contact']);
    sheet.setFrozenRows(1);
    sheet.getRange(1,1,1,5).setFontWeight('bold');
  }
  return sheet;
}

function normaliseStudentContact_(contact) {
  return String(contact || '').replace(/\s+/g,'').toLowerCase();
}

function getOrCreateStudent_(name, contact) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getStudentDirectorySheet_();
    const key = normaliseStudentContact_(contact);
    const rows = sheet.getDataRange().getDisplayValues();
    for (let i=1;i<rows.length;i++) {
      if (rows[i][4] === key) {
          return rows[i][0];
      }
    }
    const id = 'SCR-' + Utilities.getUuid().replace(/-/g,'').slice(0,8).toUpperCase();
    sheet.appendRow([id,new Date(),sheetSafe_(name),sheetSafe_(contact),key]);
    return id;
  } finally {
    lock.releaseLock();
  }
}

function adminSearchStudents(token, query, offset, contactType, sort) {
  requireAdmin_(token);
  const q = String(query || '').trim().toLowerCase();
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues().slice(1);
  const matches = rows.filter(r => {
    const contact = String(r[3] || '');
    const kind = contact.includes('@') ? 'email' : 'phone';
    return (!q || [r[0],r[2],r[3]].some(v => String(v).toLowerCase().includes(q))) &&
      (!contactType || contactType === 'all' || kind === contactType);
  });
  if (sort === 'name') matches.sort((a,b) => String(a[2]).localeCompare(String(b[2])));
  else matches.reverse();
  const start = Math.max(0, Math.floor(Number(offset) || 0));
  return matches.slice(start,start+30).map(r => ({studentId:r[0],createdAt:r[1],name:r[2],contact:r[3]}));
}

function adminGetStudentProfile(token, studentId) {
  requireAdmin_(token);
  const id = String(studentId || '').trim().toUpperCase();
  if (!/^SCR-[A-F0-9]{8}$/.test(id)) throw new Error('Enter a valid Scribhana Student ID.');
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues();
  const found = rows.slice(1).find(r => r[0] === id);
  if (!found) throw new Error('Student not found.');
  const submissions = adminListSubmissions(token).filter(r => r.studentId === id);
  const reports = adminListPdfReports(token).filter(r => r.studentId === id);
  return {studentId:id,createdAt:found[1],name:found[2],contact:found[3],submissions:submissions,reports:reports};
}


function adminDeleteSubmission(token, id) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getSubmissionsSheet_(), values=sheet.getDataRange().getValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
      const fileUrl=String(values[i][11]||'');
      if(fileUrl) { const match=fileUrl.match(/[-\w]{25,}/); if(match) DriveApp.getFileById(match[0]).setTrashed(true); }
      sheet.deleteRow(i+1); return {ok:true};
    }
    throw new Error('Submission not found.');
  } finally { lock.releaseLock(); }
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
        const match = fileUrl.match(/[-\w]{25,}/);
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


function validateDeadline_(value) {
  const deadline = String(value || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(deadline)) throw new Error('Choose a valid deadline.');
  const parts = deadline.split('-').map(Number);
  const chosen = new Date(parts[0], parts[1] - 1, parts[2]);
  if (chosen.getFullYear() !== parts[0] || chosen.getMonth() !== parts[1] - 1 || chosen.getDate() !== parts[2]) {
    throw new Error('Choose a valid deadline.');
  }
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const latest = new Date(today);
  latest.setFullYear(latest.getFullYear() + 1);
  if (chosen < today || chosen > latest) throw new Error('Deadline must be between today and one year from today.');
  return deadline;
}

function enforceSubmissionRateLimit_(contact) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(contact).toLowerCase());
  const key = 'scribhana_rate_' + Utilities.base64EncodeWebSafe(digest).slice(0, 32);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache();
    const count = Number(cache.get(key) || 0);
    if (count >= 5) throw new Error('Too many submissions from these contact details. Please try again later.');
    cache.put(key, String(count + 1), 600);
  } finally {
    lock.releaseLock();
  }
}

// Inspect Office Open XML ZIP metadata without decompressing its contents.
// This avoids ZIP-bomb style expansion during upload validation.
function safeOfficeZipContains_(bytes, requiredPart) {
  const b = bytes.map(value => value & 255);
  const read16 = offset => b[offset] | (b[offset + 1] << 8);
  const read32 = offset => (b[offset] | (b[offset + 1] << 8) |
    (b[offset + 2] << 16) | (b[offset + 3] << 24)) >>> 0;
  const min = Math.max(0, b.length - 65557);
  let end = -1;
  for (let i = b.length - 22; i >= min; i--) {
    if (read32(i) === 0x06054b50) { end = i; break; }
  }
  if (end < 0 || end + 22 > b.length) return false;

  // Reject multi-disk and ZIP64 archives; only ordinary ZIP files are accepted.
  if (read16(end + 4) !== 0 || read16(end + 6) !== 0 ||
      read16(end + 8) !== read16(end + 10) ||
      read16(end + 10) === 0 || read16(end + 10) > 500) return false;
  const commentLength = read16(end + 20);
  if (end + 22 + commentLength !== b.length) return false;

  const entryCount = read16(end + 10);
  const directorySize = read32(end + 12);
  const directoryOffset = read32(end + 16);
  if (directorySize === 0xffffffff || directoryOffset === 0xffffffff ||
      directoryOffset + directorySize > end || directorySize > 2 * 1024 * 1024) return false;

  let cursor = directoryOffset;
  const directoryEnd = directoryOffset + directorySize;
  let totalExpanded = 0;
  let foundRequiredPart = false;
  let foundContentTypes = false;

  for (let i = 0; i < entryCount; i++) {
    if (cursor + 46 > directoryEnd || read32(cursor) !== 0x02014b50) return false;
    const flags = read16(cursor + 8);
    const method = read16(cursor + 10);
    const compressedSize = read32(cursor + 20);
    const expandedSize = read32(cursor + 24);
    const nameLength = read16(cursor + 28);
    const extraLength = read16(cursor + 30);
    const entryCommentLength = read16(cursor + 32);
    const diskStart = read16(cursor + 34);
    const next = cursor + 46 + nameLength + extraLength + entryCommentLength;

    if (next > directoryEnd || diskStart !== 0 ||
        (flags & 1) !== 0 || (method !== 0 && method !== 8) ||
        compressedSize === 0xffffffff || expandedSize === 0xffffffff ||
        expandedSize > 25 * 1024 * 1024) return false;

    const nameBytes = b.slice(cursor + 46, cursor + 46 + nameLength);
    const name = Utilities.newBlob(nameBytes).getDataAsString('UTF-8');
    if (!name || name.charAt(0) === '/' || name.indexOf('\\') >= 0 ||
        name.split('/').some(part => part === '..')) return false;

    totalExpanded += expandedSize;
    if (totalExpanded > 50 * 1024 * 1024) return false;
    if (name === requiredPart) foundRequiredPart = true;
    if (name === '[Content_Types].xml') foundContentTypes = true;
    if (/vbaProject\.bin$/i.test(name)) return false;
    cursor = next;
  }

  return cursor === directoryEnd && foundRequiredPart && foundContentTypes;
}

function validFileSignature_(bytes, ext) {
  const b = bytes.map(value => value & 255);
  const starts = values => values.every((value, index) => b[index] === value);
  if (ext === 'pdf') return starts([37,80,68,70,45]);
  if (ext === 'png') return starts([137,80,78,71,13,10,26,10]);
  if (ext === 'jpg' || ext === 'jpeg') return starts([255,216,255]);
  if (ext === 'webp') return b.length >= 12 && starts([82,73,70,70]) && b.slice(8,12).join(',') === '87,69,66,80';
  if (ext === 'doc') return starts([208,207,17,224,161,177,26,225]);
  if (ext === 'docx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'word/document.xml');
  if (ext === 'pptx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'ppt/presentation.xml');
  if (ext === 'ppt') return starts([208,207,17,224,161,177,26,225]);
  return false;
}

function safeFileName_(name, maxLength) {
  return Array.from(String(name)).map(ch => {
    const n = ch.charCodeAt(0);
    return ch === '/' || ch === String.fromCharCode(92) || n < 32 ? '_' : ch;
  }).join('').slice(0, Number(maxLength) || 180);
}

function sheetSafe_(value) {
  const text = String(value == null ? '' : value);
  const first = text.trimStart().charAt(0);
  return '=+-@'.includes(first) ? "'" + text : text;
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

// Private maintenance helper: the trailing underscore stops web visitors calling it.
function secureExistingSubmissionFiles_() {
  const sheet = getSubmissionsSheet_();
  const values = sheet.getDataRange().getValues();
  let secured = 0;
  for (let i = 1; i < values.length; i++) {
    const fileUrl = String(values[i][11] || '');
    if (!fileUrl) continue;
    const match = fileUrl.match(/[-\w]{25,}/);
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


// PYQ library: all draft files and folders stay private. Only individually
// published PDFs receive link-view access.
function getPyqResources_() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty('SCRIBHANA_PYQ_FOLDER_ID');
  let folder;
  if (folderId) {
    try { folder = DriveApp.getFolderById(folderId); } catch (err) { folder = null; }
  }
  if (!folder) {
    folder = DriveApp.createFolder(PYQ_FOLDER_NAME);
    props.setProperty('SCRIBHANA_PYQ_FOLDER_ID', folder.getId());
  }
  folder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  let sheetId = props.getProperty(PYQ_SHEET_PROPERTY);
  let ss;
  if (sheetId) {
    try { ss = SpreadsheetApp.openById(sheetId); } catch (err) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('Scribhana PYQ Library');
    props.setProperty(PYQ_SHEET_PROPERTY, ss.getId());
  }
  let papers = ss.getSheetByName('Papers');
  if (!papers) papers = ss.insertSheet('Papers');
  if (!papers.getLastRow()) {
    papers.appendRow(['ID','Department','Course','Semester','Subject','Exam Year','File Name','Drive File ID','Status','Uploaded At']);
    papers.setFrozenRows(1);
  }
  let nep = ss.getSheetByName('NEP Subjects');
  if (!nep) nep = ss.insertSheet('NEP Subjects');
  if (!nep.getLastRow()) {
    nep.appendRow(['Catalogue ID','Session','Category','Program / Department','Minor Stream','Semester','Paper Code','Title','Prerequisite','Subject Type','Component','Max IA','Max UE','Total','Credit']);
    nep.setFrozenRows(1);
  }
  let reports = ss.getSheetByName('PDF Reports');
  if (!reports) reports = ss.insertSheet('PDF Reports');
  if (!reports.getLastRow()) {
    reports.appendRow(['Report ID','Submitted At','Paper ID','Section','Department / Programme','Course','Semester','Subject','Exam Year','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);
    reports.setFrozenRows(1);
    reports.getRange(1,1,1,15).setFontWeight('bold');
  }
  let categories = ss.getSheetByName('Categories');
  if (!categories) categories = ss.insertSheet('Categories');
  if (!categories.getLastRow()) {
    categories.appendRow(['Type','Value']);
    categories.setFrozenRows(1);
  }
  return {folder:folder,ss:ss,papers:papers,categories:categories,nep:nep,reports:reports};
}

function pyqAdminInit(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.categories.getDataRange().getDisplayValues().slice(1);
  const categories = {};
  values.forEach(row => {
    const type = String(row[0] || '');
    const value = String(row[1] || '').trim();
    if (type && value) (categories[type] || (categories[type] = [])).push(value);
  });
  const nr=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]);
  const nepSubjects=nr.map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  return {categories:categories,items:pyqAdminList(token),nepSubjects:nepSubjects};
}

function pyqAdminSeedCategories(token, entries) {
  requireAdmin_(token);
  if (!Array.isArray(entries)) throw new Error('Invalid category list.');
  const allowed = ['Department','Course','Semester','Subject'];
  const sheet = getPyqResources_().categories;
  const existing = sheet.getDataRange().getDisplayValues().slice(1);
  const seen = new Set(existing.map(r => String(r[0])+'|'+String(r[1]).toLowerCase()));
  const additions = [];
  entries.forEach(item => {
    const type = String(item && item.type || '').trim();
    const value = clean(item && item.value, 180);
    if (!allowed.includes(type) || !value) return;
    const key = type+'|'+value.toLowerCase();
    if (!seen.has(key)) { seen.add(key); additions.push([type,value]); }
  });
  if (additions.length) sheet.getRange(sheet.getLastRow()+1,1,additions.length,2).setValues(additions);
  return {added:additions.length};
}

function pyqAdminList(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.papers.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id:String(row[0]),department:String(row[1]),course:String(row[2]),
    semester:String(row[3]),subject:String(row[4]),year:String(row[5]),
    fileName:String(row[6]),fileId:String(row[7]),status:String(row[8] || 'Draft'),
    uploadedAt:row[9] instanceof Date ? row[9].toISOString() : String(row[9] || ''),
    section:String(row[10] || 'Major'),nepCategory:String(row[11] || ''),program:String(row[12] || ''),
    minorStream:String(row[13] || ''),paperCode:String(row[14] || ''),title:String(row[15] || '')
  })).reverse();
}

function pyqAdminAddCategory(token, type, value) {
  requireAdmin_(token);
  const allowed = ['Department','Course','Semester','Subject'];
  type = String(type || '').trim();
  value = clean(value, 160);
  if (!allowed.includes(type) || !value) throw new Error('Choose a category type and enter a value.');
  const sheet = getPyqResources_().categories;
  const rows = sheet.getDataRange().getDisplayValues();
  if (rows.slice(1).some(r => r[0] === type && r[1].toLowerCase() === value.toLowerCase())) throw new Error('That category already exists.');
  sheet.appendRow([type,value]);
  return {ok:true};
}

function pyqAdminUpload(token, payload) {
  requireAdmin_(token);
  if (!payload || !Array.isArray(payload.files) || !payload.files.length) throw new Error('Choose at least one PDF.');
  const meta=payload.metadata||{}, section=meta.section==='NEP'?'NEP':'Major';
  const year=clean(meta.year,12);
  if (!/^\d{4}$/.test(year)) throw new Error('Enter a four-digit examination year.');
  const r=getPyqResources_(), lock=LockService.getScriptLock(), created=[];
  let details;
  if(section==='NEP'){
    const rows=r.nep.getDataRange().getDisplayValues();
    const found=rows.slice(1).find(x=>String(x[0])===String(meta.nepId||''));
    if(!found) throw new Error('Choose a subject from the imported NEP catalogue.');
    details={department:found[3],course:'NEP',semester:'Semester '+found[5],subject:found[7],category:found[2],program:found[3],stream:found[4],code:found[6],title:found[7],prerequisite:found[8],subjectType:found[9],component:found[10],maxIA:found[11],maxUE:found[12],total:found[13],credit:found[14],session:found[1]};
  } else {
    details={department:clean(meta.department,160),course:clean(meta.course,180),semester:clean(meta.semester,80),subject:''};
    if(!details.department||!details.course||!details.semester) throw new Error('Choose a department, course and semester.');
  }
  lock.waitLock(20000);
  try {
    payload.files.forEach(item=>{
      const name=safeFileName_(clean(item.name,180)||'question-paper.pdf');
      if(!/\.pdf$/i.test(name)) throw new Error('Only PDF files are accepted: '+name);
      const encoded=String(item.data||'');
      if(!encoded||encoded.length>Math.ceil(PYQ_MAX_FILE_BYTES*4/3)+8) throw new Error(name+' exceeds the 8 MB limit.');
      const bytes=Utilities.base64Decode(encoded);
      if(!bytes.length||bytes.length>PYQ_MAX_FILE_BYTES||!validFileSignature_(bytes,'pdf')) throw new Error(name+' is not a valid PDF or exceeds 8 MB.');
      const file=r.folder.createFile(Utilities.newBlob(bytes,'application/pdf',name));lockDownFile_(file);
      const id=Utilities.getUuid();
      const row=[id,details.department,details.course,details.semester,details.subject,year,name,file.getId(),'Draft',new Date(),section,details.category||'',details.program||'',details.stream||'',details.code||'',details.title||'',details.prerequisite||'',details.subjectType||'',details.component||'',details.maxIA||'',details.maxUE||'',details.total||'',details.credit||'',details.session||''];
      r.papers.getRange(r.papers.getLastRow()+1,1,1,row.length).setValues([row]);
      created.push({id:id,name:name});
    });
  } finally { lock.releaseLock(); }
  return {ok:true,created:created};
}

// Imports Jamia's live NEP catalogue into the private library for searchable upload metadata.
function pyqAdminImportNepCatalogue(token) {
  requireAdmin_(token);
  const r=getPyqResources_(), types=['Minor','MDC','AEC','SEC','VAC'], session='2026-27';
  const existing=r.nep.getDataRange().getDisplayValues();
  const seen=new Set(existing.slice(1).map(x=>[x[2],x[3],x[5],x[6],x[7]].join('|').toLowerCase()));
  const additions=[];
  types.forEach(type=>{
    const response=UrlFetchApp.fetch('https://jmicoe.in/NEP.aspx?type='+type,{muteHttpExceptions:true,followRedirects:true});
    if(response.getResponseCode()!==200) throw new Error('Jamia catalogue could not be fetched for '+type+'.');
    const html=response.getContentText();
    const table=(html.match(/<table[\s\S]*?<\/table>/ig)||[]).find(t=>/Program\s*\/\s*Deptt/i.test(t)&&/Prerequisite/i.test(t));
    if(!table) throw new Error('Could not read the '+type+' subject table from Jamia. No data was imported for this category.');
    const rows=table.match(/<tr\b[\s\S]*?<\/tr>/ig)||[];
    rows.forEach(tr=>{
      const cells=(tr.match(/<t[dh]\b[\s\S]*?<\/t[dh]>/ig)||[]).map(cell=>htmlCellText_(cell));
      if(!cells.length||!/^\d+$/.test(cells[0])) return;
      const minor=type==='Minor', offset=minor?1:0;
      const program=cells[1]||'', stream=minor?(cells[2]||''):'', base=minor?3:2;
      const sem=cells[base]||'', code=cells[base+1]||'', title=cells[base+2]||'';
      const prerequisite=cells[base+3]||'', subjectType=cells[base+4]||'', component=cells[base+5]||'';
      const maxIA=cells[base+6]||'', maxUE=cells[base+7]||'', total=cells[base+8]||'', credit=cells[base+9]||'';
      if(!program||!title||!sem) return;
      const key=[type,program,sem,code,title].join('|').toLowerCase();
      if(seen.has(key)) return; seen.add(key);
      additions.push([Utilities.getUuid(),session,type,program,stream,sem,code,title,prerequisite,subjectType,component,maxIA,maxUE,total,credit]);
    });
  });
  if(additions.length) r.nep.getRange(r.nep.getLastRow()+1,1,additions.length,15).setValues(additions);
  return {ok:true,added:additions.length,total:r.nep.getLastRow()-1};
}

function htmlCellText_(html) {
  return String(html||'').replace(/<br\s*\/?\s*>/gi,' ').replace(/<[^>]*>/g,' ')
    .replace(/&nbsp;/gi,' ').replace(/&amp;/gi,'&').replace(/&quot;/gi,'"').replace(/&#39;/gi,"'")
    .replace(/&lt;/gi,'<').replace(/&gt;/gi,'>').replace(/&#(\d+);/g,(m,n)=>String.fromCharCode(Number(n)))
    .replace(/\s+/g,' ').trim();
}

function pyqAdminPublish(token, ids) {
  requireAdmin_(token);
  if (!Array.isArray(ids) || !ids.length) throw new Error('Select at least one draft paper.');
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), selected=new Set(ids.map(String));
  let count=0;
  for (let i=1;i<values.length;i++) {
    if (!selected.has(String(values[i][0]))) continue;
    const fileId=String(values[i][7] || '');
    const file=DriveApp.getFileById(fileId);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
    file.setShareableByEditors(false);
    r.papers.getRange(i+1,9).setValue('Published');
    count++;
  }
  return {ok:true,count:count};
}

function pyqAdminDelete(token, id) {
  requireAdmin_(token);
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues();
  for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
    const fileId=String(values[i][7] || '');
    if(fileId) DriveApp.getFileById(fileId).setTrashed(true);
    r.papers.deleteRow(i+1);
    return {ok:true};
  }
  throw new Error('Paper not found.');
}


function getResourceLibrary_() {
  const r=getPyqResources_();
  let sheet=r.ss.getSheetByName('Resources');
  if(!sheet){
    sheet=r.ss.insertSheet('Resources');
    sheet.appendRow(['Resource ID','Created At','Title','Description','Resource Type','Department','Course','Semester','Subject','File Name','Drive File ID','Status','Published At']);
    sheet.setFrozenRows(1);sheet.getRange(1,1,1,13).setFontWeight('bold');
  }
  let folder;
  const props=PropertiesService.getScriptProperties();
  const id=props.getProperty('SCRIBHANA_RESOURCES_FOLDER_ID');
  if(id){try{folder=DriveApp.getFolderById(id);}catch(e){}}
  if(!folder){folder=DriveApp.createFolder('Scribhana Study Resources');props.setProperty('SCRIBHANA_RESOURCES_FOLDER_ID',folder.getId());}
  folder.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  let reports=r.ss.getSheetByName('Resource Reports');
  if(!reports){reports=r.ss.insertSheet('Resource Reports');reports.appendRow(['Report ID','Submitted At','Resource ID','Resource Title','Resource Type','Department','Course','Semester','Subject','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);reports.setFrozenRows(1);reports.getRange(1,1,1,15).setFontWeight('bold');}
  return {sheet:sheet,folder:folder,reports:reports};
}


function saveResourceReport_(data) {
  enforceGlobalPublicRateLimit_();
  if (!data || typeof data !== 'object') throw new Error('Invalid report.');
  const requestId=String(data.requestId||'').trim();
  if(!/^[A-Za-z0-9_-]{12,100}$/.test(requestId))throw new Error('Invalid report request. Please refresh and try again.');
  const previous=claimSubmissionRequest_(requestId);if(previous)return previous;
  const name=String(data.name||'').trim();
  if(!/^[A-Za-z ]{1,50}$/.test(name))throw new Error('Enter your name using English letters and spaces (maximum 50 characters).');
  let contact=clean(data.contact,254);
  if(/^\d{10}$/.test(contact))contact='+91'+contact;
  else if(!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(contact))throw new Error('Enter a valid 10-digit Indian phone number or a valid email address.');
  const issues=['Incorrect or misleading content','Unreadable or damaged file','Wrong subject, course or semester','Duplicate resource','Other'];
  const issue=String(data.issue||'').trim();if(!issues.includes(issue))throw new Error('Choose the problem you noticed.');
  const resourceId=String(data.resourceId||'').trim();if(!resourceId)throw new Error('The resource could not be identified.');
  enforceSubmissionRateLimit_(contact);
  const lib=getResourceLibrary_(),values=lib.sheet.getDataRange().getDisplayValues();
  const resource=values.slice(1).find(row=>String(row[0])===resourceId&&String(row[11])==='Published');
  if(!resource)throw new Error('This resource is no longer available. Please refresh and try again.');
  const studentId=getOrCreateStudent_(name,contact);
  const reports=lib.reports;
  const reportId='RSR-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  reports.appendRow([reportId,new Date(),resourceId,resource[2],resource[4],resource[5],resource[6],resource[7],resource[8],issue,sheetSafe_(clean(data.details,1200)),sheetSafe_(name),sheetSafe_(contact),studentId,'Received']);
  try{MailApp.sendEmail({to:NOTIFY_EMAIL,subject:'Scribhana resource report · '+reportId,body:['A study resource problem was reported on Scribhana.','','Report ID: '+reportId,'Student ID: '+studentId,'Student: '+name,'Contact: '+contact,'Resource: '+resource[2],'Type: '+resource[4],'Department / Course: '+[resource[5],resource[6]].filter(Boolean).join(' · '),'Semester: '+resource[7],'Subject: '+resource[8],'Issue: '+issue,'Details: '+clean(data.details,1200)].join('\n')});}catch(err){}
  const response={ok:true,reportId};rememberSubmissionRequest_(requestId,response);return response;
}

function adminListResourceReports(token) {
  requireAdmin_(token);
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getValues();
  if(values.length<2)return [];
  return values.slice(1).map(row=>({reportId:String(row[0]||''),submittedAt:row[1] instanceof Date?row[1].toISOString():String(row[1]||''),resourceId:String(row[2]||''),title:String(row[3]||''),type:String(row[4]||''),department:String(row[5]||''),course:String(row[6]||''),semester:String(row[7]||''),subject:String(row[8]||''),issue:String(row[9]||''),details:String(row[10]||''),name:String(row[11]||''),contact:String(row[12]||''),studentId:String(row[13]||''),status:String(row[14]||'Received')})).reverse();
}


function adminDeleteResourceReport(token, reportId) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getResourceLibrary_().reports, values=sheet.getDataRange().getDisplayValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(reportId)) { sheet.deleteRow(i+1); return {ok:true}; }
    throw new Error('Resource report not found.');
  } finally { lock.releaseLock(); }
}

function adminUpdateResourceReportStatus(token,reportId,status) {
  requireAdmin_(token);
  if(!['Received','Under Review','Resolved','Rejected'].includes(status))throw new Error('Invalid report status.');
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getDisplayValues();
  for(let i=1;i<values.length;i++)if(String(values[i][0])===String(reportId)){sheet.getRange(i+1,15).setValue(status);return {ok:true};}
  throw new Error('Resource report not found.');
}

function resourceAdminInit(token){
  requireAdmin_(token);
  const r=getResourceLibrary_(),v=r.sheet.getDataRange().getValues();
  return {items:v.length<2?[]:v.slice(1).map(x=>({id:String(x[0]),createdAt:x[1] instanceof Date?x[1].toISOString():String(x[1]||''),title:String(x[2]||''),description:String(x[3]||''),type:String(x[4]||''),department:String(x[5]||''),course:String(x[6]||''),semester:String(x[7]||''),subject:String(x[8]||''),fileName:String(x[9]||''),fileId:String(x[10]||''),status:String(x[11]||'Draft')})).reverse()};
}

function resourceAdminUpload(token,payload){
  requireAdmin_(token);
  if(!payload||!payload.file||!payload.file.data)throw new Error('Choose a file to upload.');
  const title=clean(payload.title,140),description=clean(payload.description,1000);
  if(!title)throw new Error('Enter a resource title.');
  const type=clean(payload.type,50);
  const allowedTypes=['Notes','Study Guide','Syllabus','Reference Material','Other'];
  if(!allowedTypes.includes(type))throw new Error('Choose a resource type.');
  const name=safeFileName_(clean(payload.file.name,100)||'resource',100);
  const ext=name.includes('.')?name.split('.').pop().toLowerCase():'';
  const allowed=['pdf','doc','docx','ppt','pptx','png','jpg','jpeg'];
  if(!allowed.includes(ext))throw new Error('Use PDF, DOC, DOCX, PPT, PPTX, PNG or JPG files.');
  const encoded=String(payload.file.data);
  if(encoded.length>Math.ceil(8*1024*1024*4/3)+8)throw new Error('File must be 8 MB or smaller.');
  const bytes=Utilities.base64Decode(encoded);
  if(!bytes.length||bytes.length>8*1024*1024||!validFileSignature_(bytes,ext))throw new Error('The file content does not match its file type or exceeds 8 MB.');
  const mime={pdf:'application/pdf',doc:'application/msword',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',ppt:'application/vnd.ms-powerpoint',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation',png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg'}[ext];
  const lib=getResourceLibrary_(),file=lib.folder.createFile(Utilities.newBlob(bytes,mime,name));
  file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  const id='RES-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  lib.sheet.appendRow([id,new Date(),title,description,type,clean(payload.department,140),clean(payload.course,140),clean(payload.semester,50),clean(payload.subject,160),file.getName(),file.getId(),'Draft','']);
  return {ok:true,id:id};
}

function resourceAdminSetStatus(token,id,status){
  requireAdmin_(token);
  if(!['Draft','Published','Archived'].includes(status))throw new Error('Invalid resource status.');
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++){
    if(String(v[i][0])===String(id)){
      const file=DriveApp.getFileById(String(v[i][10]));
      if(status==='Published'){
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
        lib.sheet.getRange(i+1,13).setValue(v[i][12]||new Date());
      }else{
        file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
        if(status==='Draft')lib.sheet.getRange(i+1,13).clearContent();
      }
      lib.sheet.getRange(i+1,12).setValue(status);
      return {ok:true};
    }
  }
  throw new Error('Resource not found.');
}

function resourceAdminDelete(token,id){
  requireAdmin_(token);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++)if(String(v[i][0])===String(id)){
    const fileId=String(v[i][10]||'');
    if(fileId)DriveApp.getFileById(fileId).setTrashed(true);
    lib.sheet.deleteRow(i+1);return {ok:true};
  }
  throw new Error('Resource not found.');
}

function publicResourceFeed_(e){
  const callback=String(e.parameter.callback||'');
  if(!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback))return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getDisplayValues(),items=[];
  for(let i=1;i<v.length;i++){
    const x=v[i];if(x[11]!=='Published')continue;
    const fileId=String(x[10]||'');if(!fileId)continue;
    items.push({id:x[0],title:x[2],description:x[3],type:x[4],department:x[5],course:x[6],semester:x[7],subject:x[8],fileName:x[9],previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(fileId)+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(fileId)});
  }
  return ContentService.createTextOutput(callback+'('+JSON.stringify({resources:items})+');').setMimeType(ContentService.MimeType.JAVASCRIPT);
}


function publicPyqFeed_(e) {
  const callback=String(e.parameter.callback || '');
  if (!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback)) {
    return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  }
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), out=[];
  for(let i=1;i<values.length;i++) {
    const row=values[i];
    if(String(row[8])!=='Published') continue;
    out.push({id:String(row[0]),section:String(row[10]||'Major'),nepCategory:String(row[11]||''),program:String(row[12]||''),minorStream:String(row[13]||''),paperCode:String(row[14]||''),title:String(row[15]||''),prerequisite:String(row[16]||''),subjectType:String(row[17]||''),component:String(row[18]||''),maxIA:String(row[19]||''),maxUE:String(row[20]||''),total:String(row[21]||''),credit:String(row[22]||''),session:String(row[23]||''),department:String(row[1]),course:String(row[2]),semester:String(row[3]),subject:String(row[4]),year:String(row[5]),fileName:String(row[6]),previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(String(row[7]))+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(String(row[7]))});
  }
  const catalog=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]).map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  const body=callback+'('+JSON.stringify({papers:out,nepSubjects:catalog})+');';
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JAVASCRIPT);
}
);
  const rounds=Number(parts[1]);
  if(parts.length!==3||parts[0]!=='pbkdf2-sha256'||!Number.isInteger(rounds)||rounds<10000||rounds>600000)return false;
  const actual=securityPbkdf2Hash_(password,salt,rounds).split('
function adminSessionVersion_() {
  const props=PropertiesService.getScriptProperties();
  let version=props.getProperty(ADMIN_SESSION_VERSION_PROPERTY_);
  if(!version){version=Utilities.getUuid();props.setProperty(ADMIN_SESSION_VERSION_PROPERTY_,version);}
  return version;
}
function adminPasswordMatches_(password) {
  const props=PropertiesService.getScriptProperties();
  const hash=props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_),salt=props.getProperty(ADMIN_PASSWORD_SALT_PROPERTY_);
  if(hash&&salt)return securityVerifyPassword_(password,salt,hash);
  const legacy=props.getProperty(ADMIN_PASSWORD_PROPERTY);
  if(!legacy||String(password||'')!==legacy)return false;
  const newSalt=Utilities.getUuid()+Utilities.getUuid(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=newSalt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(legacy,newSalt);
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  return true;
}
function adminLogin(password) {
  const props=PropertiesService.getScriptProperties();
  if(!props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_)&&!props.getProperty(ADMIN_PASSWORD_PROPERTY))throw new Error('Admin password is not configured. Set SCRIBHANA_ADMIN_PASSWORD in Apps Script Script properties.');
  const cache=CacheService.getScriptCache(),failureKey='scribhana_admin_login_failures_v2',lock=LockService.getScriptLock();
  lock.waitLock(10000);try{if(Number(cache.get(failureKey)||0)>=10)throw new Error('Too many failed login attempts. Please wait 15 minutes before trying again.');}finally{lock.releaseLock();}
  if(!adminPasswordMatches_(String(password||''))){
    lock.waitLock(10000);try{cache.put(failureKey,String(Number(cache.get(failureKey)||0)+1),900);}finally{lock.releaseLock();}
    throw new Error('Incorrect password.');
  }
  cache.remove(failureKey);
  const token=Utilities.getUuid()+Utilities.getUuid();
  cache.put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);
  return {token:token,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function adminChangePassword(token,currentPassword,newPassword) {
  requireAdmin_(token);
  const next=String(newPassword||'');
  if(next.length<14||next.length>128)throw new Error('Use a new admin password between 14 and 128 characters.');
  if(!adminPasswordMatches_(String(currentPassword||'')))throw new Error('Your current password is incorrect.');
  if(next===String(currentPassword||''))throw new Error('Choose a different password from your current one.');
  const salt=Utilities.getUuid()+Utilities.getUuid(),props=PropertiesService.getScriptProperties(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=salt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(next,salt);values[ADMIN_SESSION_VERSION_PROPERTY_]=Utilities.getUuid();
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  const newToken=Utilities.getUuid()+Utilities.getUuid();
  cacheAdminSession_(newToken);
  return {ok:true,token:newToken,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function cacheAdminSession_(token){CacheService.getScriptCache().put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);}
function adminLogout(token){requireAdmin_(token);CacheService.getScriptCache().remove('scribhana_admin_'+token);return {ok:true};}
function requireAdmin_(token){
  const stored=token?CacheService.getScriptCache().get('scribhana_admin_'+token):null;
  if(!stored||stored!==adminSessionVersion_())throw new Error('Your admin session has expired or been revoked. Please log in again.');
}

function adminListSubmissions(token) {
  requireAdmin_(token);
  const sheet = getSubmissionsSheet_();
  const existing = sheet.getDataRange().getValues();
  for (let i=1;i<existing.length;i++) {
    if (String(existing[i][2] || '') !== 'writer' && !String(existing[i][13] || '').trim() && String(existing[i][3] || '').trim() && String(existing[i][4] || '').trim()) {
      const sid = getOrCreateStudent_(String(existing[i][3]),String(existing[i][4]));
      sheet.getRange(i+1,14).setValue(sid);
    }
  }
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id: String(row[0]),
    submittedAt: row[1] instanceof Date ? row[1].toISOString() : String(row[1]),
    type: String(row[2] || ''),
    name: String(row[3] || ''),
    contact: String(row[4] || ''),
    college: String(row[5] || ''),
    location: String(row[16] || ''),
    workType: String(row[6] || ''),
    subject: String(row[7] || ''),
    deadline: String(row[8] || ''),
    details: String(row[9] || ''),
    fileName: String(row[10] || ''),
    fileUrl: String(row[11] || ''),
    status: String(row[12] || 'Pending'),
    studentId: String(row[13] || '')
  })).reverse();
}


function getStudentDirectorySheet_() {
  getSubmissionsSheet_();
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(SHEET_PROPERTY));
  let sheet = ss.getSheetByName('Students');
  if (!sheet) sheet = ss.insertSheet('Students');
  if (!sheet.getLastRow()) {
    sheet.appendRow(['Scribhana Student ID','Created At','Name','Contact','Normalised Contact']);
    sheet.setFrozenRows(1);
    sheet.getRange(1,1,1,5).setFontWeight('bold');
  }
  return sheet;
}

function normaliseStudentContact_(contact) {
  return String(contact || '').replace(/\s+/g,'').toLowerCase();
}

function getOrCreateStudent_(name, contact) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getStudentDirectorySheet_();
    const key = normaliseStudentContact_(contact);
    const rows = sheet.getDataRange().getDisplayValues();
    for (let i=1;i<rows.length;i++) {
      if (rows[i][4] === key) {
          return rows[i][0];
      }
    }
    const id = 'SCR-' + Utilities.getUuid().replace(/-/g,'').slice(0,8).toUpperCase();
    sheet.appendRow([id,new Date(),sheetSafe_(name),sheetSafe_(contact),key]);
    return id;
  } finally {
    lock.releaseLock();
  }
}

function adminSearchStudents(token, query, offset, contactType, sort) {
  requireAdmin_(token);
  const q = String(query || '').trim().toLowerCase();
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues().slice(1);
  const matches = rows.filter(r => {
    const contact = String(r[3] || '');
    const kind = contact.includes('@') ? 'email' : 'phone';
    return (!q || [r[0],r[2],r[3]].some(v => String(v).toLowerCase().includes(q))) &&
      (!contactType || contactType === 'all' || kind === contactType);
  });
  if (sort === 'name') matches.sort((a,b) => String(a[2]).localeCompare(String(b[2])));
  else matches.reverse();
  const start = Math.max(0, Math.floor(Number(offset) || 0));
  return matches.slice(start,start+30).map(r => ({studentId:r[0],createdAt:r[1],name:r[2],contact:r[3]}));
}

function adminGetStudentProfile(token, studentId) {
  requireAdmin_(token);
  const id = String(studentId || '').trim().toUpperCase();
  if (!/^SCR-[A-F0-9]{8}$/.test(id)) throw new Error('Enter a valid Scribhana Student ID.');
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues();
  const found = rows.slice(1).find(r => r[0] === id);
  if (!found) throw new Error('Student not found.');
  const submissions = adminListSubmissions(token).filter(r => r.studentId === id);
  const reports = adminListPdfReports(token).filter(r => r.studentId === id);
  return {studentId:id,createdAt:found[1],name:found[2],contact:found[3],submissions:submissions,reports:reports};
}


function adminDeleteSubmission(token, id) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getSubmissionsSheet_(), values=sheet.getDataRange().getValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
      const fileUrl=String(values[i][11]||'');
      if(fileUrl) { const match=fileUrl.match(/[-\w]{25,}/); if(match) DriveApp.getFileById(match[0]).setTrashed(true); }
      sheet.deleteRow(i+1); return {ok:true};
    }
    throw new Error('Submission not found.');
  } finally { lock.releaseLock(); }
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
        const match = fileUrl.match(/[-\w]{25,}/);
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


function validateDeadline_(value) {
  const deadline = String(value || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(deadline)) throw new Error('Choose a valid deadline.');
  const parts = deadline.split('-').map(Number);
  const chosen = new Date(parts[0], parts[1] - 1, parts[2]);
  if (chosen.getFullYear() !== parts[0] || chosen.getMonth() !== parts[1] - 1 || chosen.getDate() !== parts[2]) {
    throw new Error('Choose a valid deadline.');
  }
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const latest = new Date(today);
  latest.setFullYear(latest.getFullYear() + 1);
  if (chosen < today || chosen > latest) throw new Error('Deadline must be between today and one year from today.');
  return deadline;
}

function enforceSubmissionRateLimit_(contact) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(contact).toLowerCase());
  const key = 'scribhana_rate_' + Utilities.base64EncodeWebSafe(digest).slice(0, 32);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache();
    const count = Number(cache.get(key) || 0);
    if (count >= 5) throw new Error('Too many submissions from these contact details. Please try again later.');
    cache.put(key, String(count + 1), 600);
  } finally {
    lock.releaseLock();
  }
}

// Inspect Office Open XML ZIP metadata without decompressing its contents.
// This avoids ZIP-bomb style expansion during upload validation.
function safeOfficeZipContains_(bytes, requiredPart) {
  const b = bytes.map(value => value & 255);
  const read16 = offset => b[offset] | (b[offset + 1] << 8);
  const read32 = offset => (b[offset] | (b[offset + 1] << 8) |
    (b[offset + 2] << 16) | (b[offset + 3] << 24)) >>> 0;
  const min = Math.max(0, b.length - 65557);
  let end = -1;
  for (let i = b.length - 22; i >= min; i--) {
    if (read32(i) === 0x06054b50) { end = i; break; }
  }
  if (end < 0 || end + 22 > b.length) return false;

  // Reject multi-disk and ZIP64 archives; only ordinary ZIP files are accepted.
  if (read16(end + 4) !== 0 || read16(end + 6) !== 0 ||
      read16(end + 8) !== read16(end + 10) ||
      read16(end + 10) === 0 || read16(end + 10) > 500) return false;
  const commentLength = read16(end + 20);
  if (end + 22 + commentLength !== b.length) return false;

  const entryCount = read16(end + 10);
  const directorySize = read32(end + 12);
  const directoryOffset = read32(end + 16);
  if (directorySize === 0xffffffff || directoryOffset === 0xffffffff ||
      directoryOffset + directorySize > end || directorySize > 2 * 1024 * 1024) return false;

  let cursor = directoryOffset;
  const directoryEnd = directoryOffset + directorySize;
  let totalExpanded = 0;
  let foundRequiredPart = false;
  let foundContentTypes = false;

  for (let i = 0; i < entryCount; i++) {
    if (cursor + 46 > directoryEnd || read32(cursor) !== 0x02014b50) return false;
    const flags = read16(cursor + 8);
    const method = read16(cursor + 10);
    const compressedSize = read32(cursor + 20);
    const expandedSize = read32(cursor + 24);
    const nameLength = read16(cursor + 28);
    const extraLength = read16(cursor + 30);
    const entryCommentLength = read16(cursor + 32);
    const diskStart = read16(cursor + 34);
    const next = cursor + 46 + nameLength + extraLength + entryCommentLength;

    if (next > directoryEnd || diskStart !== 0 ||
        (flags & 1) !== 0 || (method !== 0 && method !== 8) ||
        compressedSize === 0xffffffff || expandedSize === 0xffffffff ||
        expandedSize > 25 * 1024 * 1024) return false;

    const nameBytes = b.slice(cursor + 46, cursor + 46 + nameLength);
    const name = Utilities.newBlob(nameBytes).getDataAsString('UTF-8');
    if (!name || name.charAt(0) === '/' || name.indexOf('\\') >= 0 ||
        name.split('/').some(part => part === '..')) return false;

    totalExpanded += expandedSize;
    if (totalExpanded > 50 * 1024 * 1024) return false;
    if (name === requiredPart) foundRequiredPart = true;
    if (name === '[Content_Types].xml') foundContentTypes = true;
    if (/vbaProject\.bin$/i.test(name)) return false;
    cursor = next;
  }

  return cursor === directoryEnd && foundRequiredPart && foundContentTypes;
}

function validFileSignature_(bytes, ext) {
  const b = bytes.map(value => value & 255);
  const starts = values => values.every((value, index) => b[index] === value);
  if (ext === 'pdf') return starts([37,80,68,70,45]);
  if (ext === 'png') return starts([137,80,78,71,13,10,26,10]);
  if (ext === 'jpg' || ext === 'jpeg') return starts([255,216,255]);
  if (ext === 'webp') return b.length >= 12 && starts([82,73,70,70]) && b.slice(8,12).join(',') === '87,69,66,80';
  if (ext === 'doc') return starts([208,207,17,224,161,177,26,225]);
  if (ext === 'docx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'word/document.xml');
  if (ext === 'pptx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'ppt/presentation.xml');
  if (ext === 'ppt') return starts([208,207,17,224,161,177,26,225]);
  return false;
}

function safeFileName_(name, maxLength) {
  return Array.from(String(name)).map(ch => {
    const n = ch.charCodeAt(0);
    return ch === '/' || ch === String.fromCharCode(92) || n < 32 ? '_' : ch;
  }).join('').slice(0, Number(maxLength) || 180);
}

function sheetSafe_(value) {
  const text = String(value == null ? '' : value);
  const first = text.trimStart().charAt(0);
  return '=+-@'.includes(first) ? "'" + text : text;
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

// Private maintenance helper: the trailing underscore stops web visitors calling it.
function secureExistingSubmissionFiles_() {
  const sheet = getSubmissionsSheet_();
  const values = sheet.getDataRange().getValues();
  let secured = 0;
  for (let i = 1; i < values.length; i++) {
    const fileUrl = String(values[i][11] || '');
    if (!fileUrl) continue;
    const match = fileUrl.match(/[-\w]{25,}/);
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


// PYQ library: all draft files and folders stay private. Only individually
// published PDFs receive link-view access.
function getPyqResources_() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty('SCRIBHANA_PYQ_FOLDER_ID');
  let folder;
  if (folderId) {
    try { folder = DriveApp.getFolderById(folderId); } catch (err) { folder = null; }
  }
  if (!folder) {
    folder = DriveApp.createFolder(PYQ_FOLDER_NAME);
    props.setProperty('SCRIBHANA_PYQ_FOLDER_ID', folder.getId());
  }
  folder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  let sheetId = props.getProperty(PYQ_SHEET_PROPERTY);
  let ss;
  if (sheetId) {
    try { ss = SpreadsheetApp.openById(sheetId); } catch (err) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('Scribhana PYQ Library');
    props.setProperty(PYQ_SHEET_PROPERTY, ss.getId());
  }
  let papers = ss.getSheetByName('Papers');
  if (!papers) papers = ss.insertSheet('Papers');
  if (!papers.getLastRow()) {
    papers.appendRow(['ID','Department','Course','Semester','Subject','Exam Year','File Name','Drive File ID','Status','Uploaded At']);
    papers.setFrozenRows(1);
  }
  let nep = ss.getSheetByName('NEP Subjects');
  if (!nep) nep = ss.insertSheet('NEP Subjects');
  if (!nep.getLastRow()) {
    nep.appendRow(['Catalogue ID','Session','Category','Program / Department','Minor Stream','Semester','Paper Code','Title','Prerequisite','Subject Type','Component','Max IA','Max UE','Total','Credit']);
    nep.setFrozenRows(1);
  }
  let reports = ss.getSheetByName('PDF Reports');
  if (!reports) reports = ss.insertSheet('PDF Reports');
  if (!reports.getLastRow()) {
    reports.appendRow(['Report ID','Submitted At','Paper ID','Section','Department / Programme','Course','Semester','Subject','Exam Year','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);
    reports.setFrozenRows(1);
    reports.getRange(1,1,1,15).setFontWeight('bold');
  }
  let categories = ss.getSheetByName('Categories');
  if (!categories) categories = ss.insertSheet('Categories');
  if (!categories.getLastRow()) {
    categories.appendRow(['Type','Value']);
    categories.setFrozenRows(1);
  }
  return {folder:folder,ss:ss,papers:papers,categories:categories,nep:nep,reports:reports};
}

function pyqAdminInit(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.categories.getDataRange().getDisplayValues().slice(1);
  const categories = {};
  values.forEach(row => {
    const type = String(row[0] || '');
    const value = String(row[1] || '').trim();
    if (type && value) (categories[type] || (categories[type] = [])).push(value);
  });
  const nr=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]);
  const nepSubjects=nr.map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  return {categories:categories,items:pyqAdminList(token),nepSubjects:nepSubjects};
}

function pyqAdminSeedCategories(token, entries) {
  requireAdmin_(token);
  if (!Array.isArray(entries)) throw new Error('Invalid category list.');
  const allowed = ['Department','Course','Semester','Subject'];
  const sheet = getPyqResources_().categories;
  const existing = sheet.getDataRange().getDisplayValues().slice(1);
  const seen = new Set(existing.map(r => String(r[0])+'|'+String(r[1]).toLowerCase()));
  const additions = [];
  entries.forEach(item => {
    const type = String(item && item.type || '').trim();
    const value = clean(item && item.value, 180);
    if (!allowed.includes(type) || !value) return;
    const key = type+'|'+value.toLowerCase();
    if (!seen.has(key)) { seen.add(key); additions.push([type,value]); }
  });
  if (additions.length) sheet.getRange(sheet.getLastRow()+1,1,additions.length,2).setValues(additions);
  return {added:additions.length};
}

function pyqAdminList(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.papers.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id:String(row[0]),department:String(row[1]),course:String(row[2]),
    semester:String(row[3]),subject:String(row[4]),year:String(row[5]),
    fileName:String(row[6]),fileId:String(row[7]),status:String(row[8] || 'Draft'),
    uploadedAt:row[9] instanceof Date ? row[9].toISOString() : String(row[9] || ''),
    section:String(row[10] || 'Major'),nepCategory:String(row[11] || ''),program:String(row[12] || ''),
    minorStream:String(row[13] || ''),paperCode:String(row[14] || ''),title:String(row[15] || '')
  })).reverse();
}

function pyqAdminAddCategory(token, type, value) {
  requireAdmin_(token);
  const allowed = ['Department','Course','Semester','Subject'];
  type = String(type || '').trim();
  value = clean(value, 160);
  if (!allowed.includes(type) || !value) throw new Error('Choose a category type and enter a value.');
  const sheet = getPyqResources_().categories;
  const rows = sheet.getDataRange().getDisplayValues();
  if (rows.slice(1).some(r => r[0] === type && r[1].toLowerCase() === value.toLowerCase())) throw new Error('That category already exists.');
  sheet.appendRow([type,value]);
  return {ok:true};
}

function pyqAdminUpload(token, payload) {
  requireAdmin_(token);
  if (!payload || !Array.isArray(payload.files) || !payload.files.length) throw new Error('Choose at least one PDF.');
  const meta=payload.metadata||{}, section=meta.section==='NEP'?'NEP':'Major';
  const year=clean(meta.year,12);
  if (!/^\d{4}$/.test(year)) throw new Error('Enter a four-digit examination year.');
  const r=getPyqResources_(), lock=LockService.getScriptLock(), created=[];
  let details;
  if(section==='NEP'){
    const rows=r.nep.getDataRange().getDisplayValues();
    const found=rows.slice(1).find(x=>String(x[0])===String(meta.nepId||''));
    if(!found) throw new Error('Choose a subject from the imported NEP catalogue.');
    details={department:found[3],course:'NEP',semester:'Semester '+found[5],subject:found[7],category:found[2],program:found[3],stream:found[4],code:found[6],title:found[7],prerequisite:found[8],subjectType:found[9],component:found[10],maxIA:found[11],maxUE:found[12],total:found[13],credit:found[14],session:found[1]};
  } else {
    details={department:clean(meta.department,160),course:clean(meta.course,180),semester:clean(meta.semester,80),subject:''};
    if(!details.department||!details.course||!details.semester) throw new Error('Choose a department, course and semester.');
  }
  lock.waitLock(20000);
  try {
    payload.files.forEach(item=>{
      const name=safeFileName_(clean(item.name,180)||'question-paper.pdf');
      if(!/\.pdf$/i.test(name)) throw new Error('Only PDF files are accepted: '+name);
      const encoded=String(item.data||'');
      if(!encoded||encoded.length>Math.ceil(PYQ_MAX_FILE_BYTES*4/3)+8) throw new Error(name+' exceeds the 8 MB limit.');
      const bytes=Utilities.base64Decode(encoded);
      if(!bytes.length||bytes.length>PYQ_MAX_FILE_BYTES||!validFileSignature_(bytes,'pdf')) throw new Error(name+' is not a valid PDF or exceeds 8 MB.');
      const file=r.folder.createFile(Utilities.newBlob(bytes,'application/pdf',name));lockDownFile_(file);
      const id=Utilities.getUuid();
      const row=[id,details.department,details.course,details.semester,details.subject,year,name,file.getId(),'Draft',new Date(),section,details.category||'',details.program||'',details.stream||'',details.code||'',details.title||'',details.prerequisite||'',details.subjectType||'',details.component||'',details.maxIA||'',details.maxUE||'',details.total||'',details.credit||'',details.session||''];
      r.papers.getRange(r.papers.getLastRow()+1,1,1,row.length).setValues([row]);
      created.push({id:id,name:name});
    });
  } finally { lock.releaseLock(); }
  return {ok:true,created:created};
}

// Imports Jamia's live NEP catalogue into the private library for searchable upload metadata.
function pyqAdminImportNepCatalogue(token) {
  requireAdmin_(token);
  const r=getPyqResources_(), types=['Minor','MDC','AEC','SEC','VAC'], session='2026-27';
  const existing=r.nep.getDataRange().getDisplayValues();
  const seen=new Set(existing.slice(1).map(x=>[x[2],x[3],x[5],x[6],x[7]].join('|').toLowerCase()));
  const additions=[];
  types.forEach(type=>{
    const response=UrlFetchApp.fetch('https://jmicoe.in/NEP.aspx?type='+type,{muteHttpExceptions:true,followRedirects:true});
    if(response.getResponseCode()!==200) throw new Error('Jamia catalogue could not be fetched for '+type+'.');
    const html=response.getContentText();
    const table=(html.match(/<table[\s\S]*?<\/table>/ig)||[]).find(t=>/Program\s*\/\s*Deptt/i.test(t)&&/Prerequisite/i.test(t));
    if(!table) throw new Error('Could not read the '+type+' subject table from Jamia. No data was imported for this category.');
    const rows=table.match(/<tr\b[\s\S]*?<\/tr>/ig)||[];
    rows.forEach(tr=>{
      const cells=(tr.match(/<t[dh]\b[\s\S]*?<\/t[dh]>/ig)||[]).map(cell=>htmlCellText_(cell));
      if(!cells.length||!/^\d+$/.test(cells[0])) return;
      const minor=type==='Minor', offset=minor?1:0;
      const program=cells[1]||'', stream=minor?(cells[2]||''):'', base=minor?3:2;
      const sem=cells[base]||'', code=cells[base+1]||'', title=cells[base+2]||'';
      const prerequisite=cells[base+3]||'', subjectType=cells[base+4]||'', component=cells[base+5]||'';
      const maxIA=cells[base+6]||'', maxUE=cells[base+7]||'', total=cells[base+8]||'', credit=cells[base+9]||'';
      if(!program||!title||!sem) return;
      const key=[type,program,sem,code,title].join('|').toLowerCase();
      if(seen.has(key)) return; seen.add(key);
      additions.push([Utilities.getUuid(),session,type,program,stream,sem,code,title,prerequisite,subjectType,component,maxIA,maxUE,total,credit]);
    });
  });
  if(additions.length) r.nep.getRange(r.nep.getLastRow()+1,1,additions.length,15).setValues(additions);
  return {ok:true,added:additions.length,total:r.nep.getLastRow()-1};
}

function htmlCellText_(html) {
  return String(html||'').replace(/<br\s*\/?\s*>/gi,' ').replace(/<[^>]*>/g,' ')
    .replace(/&nbsp;/gi,' ').replace(/&amp;/gi,'&').replace(/&quot;/gi,'"').replace(/&#39;/gi,"'")
    .replace(/&lt;/gi,'<').replace(/&gt;/gi,'>').replace(/&#(\d+);/g,(m,n)=>String.fromCharCode(Number(n)))
    .replace(/\s+/g,' ').trim();
}

function pyqAdminPublish(token, ids) {
  requireAdmin_(token);
  if (!Array.isArray(ids) || !ids.length) throw new Error('Select at least one draft paper.');
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), selected=new Set(ids.map(String));
  let count=0;
  for (let i=1;i<values.length;i++) {
    if (!selected.has(String(values[i][0]))) continue;
    const fileId=String(values[i][7] || '');
    const file=DriveApp.getFileById(fileId);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
    file.setShareableByEditors(false);
    r.papers.getRange(i+1,9).setValue('Published');
    count++;
  }
  return {ok:true,count:count};
}

function pyqAdminDelete(token, id) {
  requireAdmin_(token);
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues();
  for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
    const fileId=String(values[i][7] || '');
    if(fileId) DriveApp.getFileById(fileId).setTrashed(true);
    r.papers.deleteRow(i+1);
    return {ok:true};
  }
  throw new Error('Paper not found.');
}


function getResourceLibrary_() {
  const r=getPyqResources_();
  let sheet=r.ss.getSheetByName('Resources');
  if(!sheet){
    sheet=r.ss.insertSheet('Resources');
    sheet.appendRow(['Resource ID','Created At','Title','Description','Resource Type','Department','Course','Semester','Subject','File Name','Drive File ID','Status','Published At']);
    sheet.setFrozenRows(1);sheet.getRange(1,1,1,13).setFontWeight('bold');
  }
  let folder;
  const props=PropertiesService.getScriptProperties();
  const id=props.getProperty('SCRIBHANA_RESOURCES_FOLDER_ID');
  if(id){try{folder=DriveApp.getFolderById(id);}catch(e){}}
  if(!folder){folder=DriveApp.createFolder('Scribhana Study Resources');props.setProperty('SCRIBHANA_RESOURCES_FOLDER_ID',folder.getId());}
  folder.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  let reports=r.ss.getSheetByName('Resource Reports');
  if(!reports){reports=r.ss.insertSheet('Resource Reports');reports.appendRow(['Report ID','Submitted At','Resource ID','Resource Title','Resource Type','Department','Course','Semester','Subject','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);reports.setFrozenRows(1);reports.getRange(1,1,1,15).setFontWeight('bold');}
  return {sheet:sheet,folder:folder,reports:reports};
}


function saveResourceReport_(data) {
  enforceGlobalPublicRateLimit_();
  if (!data || typeof data !== 'object') throw new Error('Invalid report.');
  const requestId=String(data.requestId||'').trim();
  if(!/^[A-Za-z0-9_-]{12,100}$/.test(requestId))throw new Error('Invalid report request. Please refresh and try again.');
  const previous=claimSubmissionRequest_(requestId);if(previous)return previous;
  const name=String(data.name||'').trim();
  if(!/^[A-Za-z ]{1,50}$/.test(name))throw new Error('Enter your name using English letters and spaces (maximum 50 characters).');
  let contact=clean(data.contact,254);
  if(/^\d{10}$/.test(contact))contact='+91'+contact;
  else if(!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(contact))throw new Error('Enter a valid 10-digit Indian phone number or a valid email address.');
  const issues=['Incorrect or misleading content','Unreadable or damaged file','Wrong subject, course or semester','Duplicate resource','Other'];
  const issue=String(data.issue||'').trim();if(!issues.includes(issue))throw new Error('Choose the problem you noticed.');
  const resourceId=String(data.resourceId||'').trim();if(!resourceId)throw new Error('The resource could not be identified.');
  enforceSubmissionRateLimit_(contact);
  const lib=getResourceLibrary_(),values=lib.sheet.getDataRange().getDisplayValues();
  const resource=values.slice(1).find(row=>String(row[0])===resourceId&&String(row[11])==='Published');
  if(!resource)throw new Error('This resource is no longer available. Please refresh and try again.');
  const studentId=getOrCreateStudent_(name,contact);
  const reports=lib.reports;
  const reportId='RSR-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  reports.appendRow([reportId,new Date(),resourceId,resource[2],resource[4],resource[5],resource[6],resource[7],resource[8],issue,sheetSafe_(clean(data.details,1200)),sheetSafe_(name),sheetSafe_(contact),studentId,'Received']);
  try{MailApp.sendEmail({to:NOTIFY_EMAIL,subject:'Scribhana resource report · '+reportId,body:['A study resource problem was reported on Scribhana.','','Report ID: '+reportId,'Student ID: '+studentId,'Student: '+name,'Contact: '+contact,'Resource: '+resource[2],'Type: '+resource[4],'Department / Course: '+[resource[5],resource[6]].filter(Boolean).join(' · '),'Semester: '+resource[7],'Subject: '+resource[8],'Issue: '+issue,'Details: '+clean(data.details,1200)].join('\n')});}catch(err){}
  const response={ok:true,reportId};rememberSubmissionRequest_(requestId,response);return response;
}

function adminListResourceReports(token) {
  requireAdmin_(token);
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getValues();
  if(values.length<2)return [];
  return values.slice(1).map(row=>({reportId:String(row[0]||''),submittedAt:row[1] instanceof Date?row[1].toISOString():String(row[1]||''),resourceId:String(row[2]||''),title:String(row[3]||''),type:String(row[4]||''),department:String(row[5]||''),course:String(row[6]||''),semester:String(row[7]||''),subject:String(row[8]||''),issue:String(row[9]||''),details:String(row[10]||''),name:String(row[11]||''),contact:String(row[12]||''),studentId:String(row[13]||''),status:String(row[14]||'Received')})).reverse();
}


function adminDeleteResourceReport(token, reportId) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getResourceLibrary_().reports, values=sheet.getDataRange().getDisplayValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(reportId)) { sheet.deleteRow(i+1); return {ok:true}; }
    throw new Error('Resource report not found.');
  } finally { lock.releaseLock(); }
}

function adminUpdateResourceReportStatus(token,reportId,status) {
  requireAdmin_(token);
  if(!['Received','Under Review','Resolved','Rejected'].includes(status))throw new Error('Invalid report status.');
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getDisplayValues();
  for(let i=1;i<values.length;i++)if(String(values[i][0])===String(reportId)){sheet.getRange(i+1,15).setValue(status);return {ok:true};}
  throw new Error('Resource report not found.');
}

function resourceAdminInit(token){
  requireAdmin_(token);
  const r=getResourceLibrary_(),v=r.sheet.getDataRange().getValues();
  return {items:v.length<2?[]:v.slice(1).map(x=>({id:String(x[0]),createdAt:x[1] instanceof Date?x[1].toISOString():String(x[1]||''),title:String(x[2]||''),description:String(x[3]||''),type:String(x[4]||''),department:String(x[5]||''),course:String(x[6]||''),semester:String(x[7]||''),subject:String(x[8]||''),fileName:String(x[9]||''),fileId:String(x[10]||''),status:String(x[11]||'Draft')})).reverse()};
}

function resourceAdminUpload(token,payload){
  requireAdmin_(token);
  if(!payload||!payload.file||!payload.file.data)throw new Error('Choose a file to upload.');
  const title=clean(payload.title,140),description=clean(payload.description,1000);
  if(!title)throw new Error('Enter a resource title.');
  const type=clean(payload.type,50);
  const allowedTypes=['Notes','Study Guide','Syllabus','Reference Material','Other'];
  if(!allowedTypes.includes(type))throw new Error('Choose a resource type.');
  const name=safeFileName_(clean(payload.file.name,100)||'resource',100);
  const ext=name.includes('.')?name.split('.').pop().toLowerCase():'';
  const allowed=['pdf','doc','docx','ppt','pptx','png','jpg','jpeg'];
  if(!allowed.includes(ext))throw new Error('Use PDF, DOC, DOCX, PPT, PPTX, PNG or JPG files.');
  const encoded=String(payload.file.data);
  if(encoded.length>Math.ceil(8*1024*1024*4/3)+8)throw new Error('File must be 8 MB or smaller.');
  const bytes=Utilities.base64Decode(encoded);
  if(!bytes.length||bytes.length>8*1024*1024||!validFileSignature_(bytes,ext))throw new Error('The file content does not match its file type or exceeds 8 MB.');
  const mime={pdf:'application/pdf',doc:'application/msword',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',ppt:'application/vnd.ms-powerpoint',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation',png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg'}[ext];
  const lib=getResourceLibrary_(),file=lib.folder.createFile(Utilities.newBlob(bytes,mime,name));
  file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  const id='RES-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  lib.sheet.appendRow([id,new Date(),title,description,type,clean(payload.department,140),clean(payload.course,140),clean(payload.semester,50),clean(payload.subject,160),file.getName(),file.getId(),'Draft','']);
  return {ok:true,id:id};
}

function resourceAdminSetStatus(token,id,status){
  requireAdmin_(token);
  if(!['Draft','Published','Archived'].includes(status))throw new Error('Invalid resource status.');
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++){
    if(String(v[i][0])===String(id)){
      const file=DriveApp.getFileById(String(v[i][10]));
      if(status==='Published'){
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
        lib.sheet.getRange(i+1,13).setValue(v[i][12]||new Date());
      }else{
        file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
        if(status==='Draft')lib.sheet.getRange(i+1,13).clearContent();
      }
      lib.sheet.getRange(i+1,12).setValue(status);
      return {ok:true};
    }
  }
  throw new Error('Resource not found.');
}

function resourceAdminDelete(token,id){
  requireAdmin_(token);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++)if(String(v[i][0])===String(id)){
    const fileId=String(v[i][10]||'');
    if(fileId)DriveApp.getFileById(fileId).setTrashed(true);
    lib.sheet.deleteRow(i+1);return {ok:true};
  }
  throw new Error('Resource not found.');
}

function publicResourceFeed_(e){
  const callback=String(e.parameter.callback||'');
  if(!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback))return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getDisplayValues(),items=[];
  for(let i=1;i<v.length;i++){
    const x=v[i];if(x[11]!=='Published')continue;
    const fileId=String(x[10]||'');if(!fileId)continue;
    items.push({id:x[0],title:x[2],description:x[3],type:x[4],department:x[5],course:x[6],semester:x[7],subject:x[8],fileName:x[9],previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(fileId)+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(fileId)});
  }
  return ContentService.createTextOutput(callback+'('+JSON.stringify({resources:items})+');').setMimeType(ContentService.MimeType.JAVASCRIPT);
}


function publicPyqFeed_(e) {
  const callback=String(e.parameter.callback || '');
  if (!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback)) {
    return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  }
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), out=[];
  for(let i=1;i<values.length;i++) {
    const row=values[i];
    if(String(row[8])!=='Published') continue;
    out.push({id:String(row[0]),section:String(row[10]||'Major'),nepCategory:String(row[11]||''),program:String(row[12]||''),minorStream:String(row[13]||''),paperCode:String(row[14]||''),title:String(row[15]||''),prerequisite:String(row[16]||''),subjectType:String(row[17]||''),component:String(row[18]||''),maxIA:String(row[19]||''),maxUE:String(row[20]||''),total:String(row[21]||''),credit:String(row[22]||''),session:String(row[23]||''),department:String(row[1]),course:String(row[2]),semester:String(row[3]),subject:String(row[4]),year:String(row[5]),fileName:String(row[6]),previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(String(row[7]))+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(String(row[7]))});
  }
  const catalog=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]).map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  const body=callback+'('+JSON.stringify({papers:out,nepSubjects:catalog})+');';
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JAVASCRIPT);
}
)[2],expected=parts[2];
  if(actual.length!==expected.length)return false;
  let mismatch=0;for(let i=0;i<actual.length;i++)mismatch|=actual.charCodeAt(i)^expected.charCodeAt(i);
  return mismatch===0;
}
function adminSessionVersion_() {
  const props=PropertiesService.getScriptProperties();
  let version=props.getProperty(ADMIN_SESSION_VERSION_PROPERTY_);
  if(!version){version=Utilities.getUuid();props.setProperty(ADMIN_SESSION_VERSION_PROPERTY_,version);}
  return version;
}
function adminPasswordMatches_(password) {
  const props=PropertiesService.getScriptProperties();
  const hash=props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_),salt=props.getProperty(ADMIN_PASSWORD_SALT_PROPERTY_);
  if(hash&&salt)return securityVerifyPassword_(password,salt,hash);
  const legacy=props.getProperty(ADMIN_PASSWORD_PROPERTY);
  if(!legacy||String(password||'')!==legacy)return false;
  const newSalt=Utilities.getUuid()+Utilities.getUuid(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=newSalt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(legacy,newSalt);
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  return true;
}
function adminLogin(password) {
  const props=PropertiesService.getScriptProperties();
  if(!props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_)&&!props.getProperty(ADMIN_PASSWORD_PROPERTY))throw new Error('Admin password is not configured. Set SCRIBHANA_ADMIN_PASSWORD in Apps Script Script properties.');
  const cache=CacheService.getScriptCache(),failureKey='scribhana_admin_login_failures_v2',lock=LockService.getScriptLock();
  lock.waitLock(10000);try{if(Number(cache.get(failureKey)||0)>=10)throw new Error('Too many failed login attempts. Please wait 15 minutes before trying again.');}finally{lock.releaseLock();}
  if(!adminPasswordMatches_(String(password||''))){
    lock.waitLock(10000);try{cache.put(failureKey,String(Number(cache.get(failureKey)||0)+1),900);}finally{lock.releaseLock();}
    throw new Error('Incorrect password.');
  }
  cache.remove(failureKey);
  const token=Utilities.getUuid()+Utilities.getUuid();
  cache.put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);
  return {token:token,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function adminChangePassword(token,currentPassword,newPassword) {
  requireAdmin_(token);
  const next=String(newPassword||'');
  if(next.length<14||next.length>128)throw new Error('Use a new admin password between 14 and 128 characters.');
  if(!adminPasswordMatches_(String(currentPassword||'')))throw new Error('Your current password is incorrect.');
  if(next===String(currentPassword||''))throw new Error('Choose a different password from your current one.');
  const salt=Utilities.getUuid()+Utilities.getUuid(),props=PropertiesService.getScriptProperties(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=salt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(next,salt);values[ADMIN_SESSION_VERSION_PROPERTY_]=Utilities.getUuid();
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  const newToken=Utilities.getUuid()+Utilities.getUuid();
  cacheAdminSession_(newToken);
  return {ok:true,token:newToken,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function cacheAdminSession_(token){CacheService.getScriptCache().put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);}
function adminLogout(token){requireAdmin_(token);CacheService.getScriptCache().remove('scribhana_admin_'+token);return {ok:true};}
function requireAdmin_(token){
  const stored=token?CacheService.getScriptCache().get('scribhana_admin_'+token):null;
  if(!stored||stored!==adminSessionVersion_())throw new Error('Your admin session has expired or been revoked. Please log in again.');
}

function adminListSubmissions(token) {
  requireAdmin_(token);
  const sheet = getSubmissionsSheet_();
  const existing = sheet.getDataRange().getValues();
  for (let i=1;i<existing.length;i++) {
    if (String(existing[i][2] || '') !== 'writer' && !String(existing[i][13] || '').trim() && String(existing[i][3] || '').trim() && String(existing[i][4] || '').trim()) {
      const sid = getOrCreateStudent_(String(existing[i][3]),String(existing[i][4]));
      sheet.getRange(i+1,14).setValue(sid);
    }
  }
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id: String(row[0]),
    submittedAt: row[1] instanceof Date ? row[1].toISOString() : String(row[1]),
    type: String(row[2] || ''),
    name: String(row[3] || ''),
    contact: String(row[4] || ''),
    college: String(row[5] || ''),
    location: String(row[16] || ''),
    workType: String(row[6] || ''),
    subject: String(row[7] || ''),
    deadline: String(row[8] || ''),
    details: String(row[9] || ''),
    fileName: String(row[10] || ''),
    fileUrl: String(row[11] || ''),
    status: String(row[12] || 'Pending'),
    studentId: String(row[13] || '')
  })).reverse();
}


function getStudentDirectorySheet_() {
  getSubmissionsSheet_();
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(SHEET_PROPERTY));
  let sheet = ss.getSheetByName('Students');
  if (!sheet) sheet = ss.insertSheet('Students');
  if (!sheet.getLastRow()) {
    sheet.appendRow(['Scribhana Student ID','Created At','Name','Contact','Normalised Contact']);
    sheet.setFrozenRows(1);
    sheet.getRange(1,1,1,5).setFontWeight('bold');
  }
  return sheet;
}

function normaliseStudentContact_(contact) {
  return String(contact || '').replace(/\s+/g,'').toLowerCase();
}

function getOrCreateStudent_(name, contact) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getStudentDirectorySheet_();
    const key = normaliseStudentContact_(contact);
    const rows = sheet.getDataRange().getDisplayValues();
    for (let i=1;i<rows.length;i++) {
      if (rows[i][4] === key) {
          return rows[i][0];
      }
    }
    const id = 'SCR-' + Utilities.getUuid().replace(/-/g,'').slice(0,8).toUpperCase();
    sheet.appendRow([id,new Date(),sheetSafe_(name),sheetSafe_(contact),key]);
    return id;
  } finally {
    lock.releaseLock();
  }
}

function adminSearchStudents(token, query, offset, contactType, sort) {
  requireAdmin_(token);
  const q = String(query || '').trim().toLowerCase();
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues().slice(1);
  const matches = rows.filter(r => {
    const contact = String(r[3] || '');
    const kind = contact.includes('@') ? 'email' : 'phone';
    return (!q || [r[0],r[2],r[3]].some(v => String(v).toLowerCase().includes(q))) &&
      (!contactType || contactType === 'all' || kind === contactType);
  });
  if (sort === 'name') matches.sort((a,b) => String(a[2]).localeCompare(String(b[2])));
  else matches.reverse();
  const start = Math.max(0, Math.floor(Number(offset) || 0));
  return matches.slice(start,start+30).map(r => ({studentId:r[0],createdAt:r[1],name:r[2],contact:r[3]}));
}

function adminGetStudentProfile(token, studentId) {
  requireAdmin_(token);
  const id = String(studentId || '').trim().toUpperCase();
  if (!/^SCR-[A-F0-9]{8}$/.test(id)) throw new Error('Enter a valid Scribhana Student ID.');
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues();
  const found = rows.slice(1).find(r => r[0] === id);
  if (!found) throw new Error('Student not found.');
  const submissions = adminListSubmissions(token).filter(r => r.studentId === id);
  const reports = adminListPdfReports(token).filter(r => r.studentId === id);
  return {studentId:id,createdAt:found[1],name:found[2],contact:found[3],submissions:submissions,reports:reports};
}


function adminDeleteSubmission(token, id) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getSubmissionsSheet_(), values=sheet.getDataRange().getValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
      const fileUrl=String(values[i][11]||'');
      if(fileUrl) { const match=fileUrl.match(/[-\w]{25,}/); if(match) DriveApp.getFileById(match[0]).setTrashed(true); }
      sheet.deleteRow(i+1); return {ok:true};
    }
    throw new Error('Submission not found.');
  } finally { lock.releaseLock(); }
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
        const match = fileUrl.match(/[-\w]{25,}/);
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


function validateDeadline_(value) {
  const deadline = String(value || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(deadline)) throw new Error('Choose a valid deadline.');
  const parts = deadline.split('-').map(Number);
  const chosen = new Date(parts[0], parts[1] - 1, parts[2]);
  if (chosen.getFullYear() !== parts[0] || chosen.getMonth() !== parts[1] - 1 || chosen.getDate() !== parts[2]) {
    throw new Error('Choose a valid deadline.');
  }
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const latest = new Date(today);
  latest.setFullYear(latest.getFullYear() + 1);
  if (chosen < today || chosen > latest) throw new Error('Deadline must be between today and one year from today.');
  return deadline;
}

function enforceSubmissionRateLimit_(contact) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(contact).toLowerCase());
  const key = 'scribhana_rate_' + Utilities.base64EncodeWebSafe(digest).slice(0, 32);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache();
    const count = Number(cache.get(key) || 0);
    if (count >= 5) throw new Error('Too many submissions from these contact details. Please try again later.');
    cache.put(key, String(count + 1), 600);
  } finally {
    lock.releaseLock();
  }
}

// Inspect Office Open XML ZIP metadata without decompressing its contents.
// This avoids ZIP-bomb style expansion during upload validation.
function safeOfficeZipContains_(bytes, requiredPart) {
  const b = bytes.map(value => value & 255);
  const read16 = offset => b[offset] | (b[offset + 1] << 8);
  const read32 = offset => (b[offset] | (b[offset + 1] << 8) |
    (b[offset + 2] << 16) | (b[offset + 3] << 24)) >>> 0;
  const min = Math.max(0, b.length - 65557);
  let end = -1;
  for (let i = b.length - 22; i >= min; i--) {
    if (read32(i) === 0x06054b50) { end = i; break; }
  }
  if (end < 0 || end + 22 > b.length) return false;

  // Reject multi-disk and ZIP64 archives; only ordinary ZIP files are accepted.
  if (read16(end + 4) !== 0 || read16(end + 6) !== 0 ||
      read16(end + 8) !== read16(end + 10) ||
      read16(end + 10) === 0 || read16(end + 10) > 500) return false;
  const commentLength = read16(end + 20);
  if (end + 22 + commentLength !== b.length) return false;

  const entryCount = read16(end + 10);
  const directorySize = read32(end + 12);
  const directoryOffset = read32(end + 16);
  if (directorySize === 0xffffffff || directoryOffset === 0xffffffff ||
      directoryOffset + directorySize > end || directorySize > 2 * 1024 * 1024) return false;

  let cursor = directoryOffset;
  const directoryEnd = directoryOffset + directorySize;
  let totalExpanded = 0;
  let foundRequiredPart = false;
  let foundContentTypes = false;

  for (let i = 0; i < entryCount; i++) {
    if (cursor + 46 > directoryEnd || read32(cursor) !== 0x02014b50) return false;
    const flags = read16(cursor + 8);
    const method = read16(cursor + 10);
    const compressedSize = read32(cursor + 20);
    const expandedSize = read32(cursor + 24);
    const nameLength = read16(cursor + 28);
    const extraLength = read16(cursor + 30);
    const entryCommentLength = read16(cursor + 32);
    const diskStart = read16(cursor + 34);
    const next = cursor + 46 + nameLength + extraLength + entryCommentLength;

    if (next > directoryEnd || diskStart !== 0 ||
        (flags & 1) !== 0 || (method !== 0 && method !== 8) ||
        compressedSize === 0xffffffff || expandedSize === 0xffffffff ||
        expandedSize > 25 * 1024 * 1024) return false;

    const nameBytes = b.slice(cursor + 46, cursor + 46 + nameLength);
    const name = Utilities.newBlob(nameBytes).getDataAsString('UTF-8');
    if (!name || name.charAt(0) === '/' || name.indexOf('\\') >= 0 ||
        name.split('/').some(part => part === '..')) return false;

    totalExpanded += expandedSize;
    if (totalExpanded > 50 * 1024 * 1024) return false;
    if (name === requiredPart) foundRequiredPart = true;
    if (name === '[Content_Types].xml') foundContentTypes = true;
    if (/vbaProject\.bin$/i.test(name)) return false;
    cursor = next;
  }

  return cursor === directoryEnd && foundRequiredPart && foundContentTypes;
}

function validFileSignature_(bytes, ext) {
  const b = bytes.map(value => value & 255);
  const starts = values => values.every((value, index) => b[index] === value);
  if (ext === 'pdf') return starts([37,80,68,70,45]);
  if (ext === 'png') return starts([137,80,78,71,13,10,26,10]);
  if (ext === 'jpg' || ext === 'jpeg') return starts([255,216,255]);
  if (ext === 'webp') return b.length >= 12 && starts([82,73,70,70]) && b.slice(8,12).join(',') === '87,69,66,80';
  if (ext === 'doc') return starts([208,207,17,224,161,177,26,225]);
  if (ext === 'docx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'word/document.xml');
  if (ext === 'pptx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'ppt/presentation.xml');
  if (ext === 'ppt') return starts([208,207,17,224,161,177,26,225]);
  return false;
}

function safeFileName_(name, maxLength) {
  return Array.from(String(name)).map(ch => {
    const n = ch.charCodeAt(0);
    return ch === '/' || ch === String.fromCharCode(92) || n < 32 ? '_' : ch;
  }).join('').slice(0, Number(maxLength) || 180);
}

function sheetSafe_(value) {
  const text = String(value == null ? '' : value);
  const first = text.trimStart().charAt(0);
  return '=+-@'.includes(first) ? "'" + text : text;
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

// Private maintenance helper: the trailing underscore stops web visitors calling it.
function secureExistingSubmissionFiles_() {
  const sheet = getSubmissionsSheet_();
  const values = sheet.getDataRange().getValues();
  let secured = 0;
  for (let i = 1; i < values.length; i++) {
    const fileUrl = String(values[i][11] || '');
    if (!fileUrl) continue;
    const match = fileUrl.match(/[-\w]{25,}/);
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


// PYQ library: all draft files and folders stay private. Only individually
// published PDFs receive link-view access.
function getPyqResources_() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty('SCRIBHANA_PYQ_FOLDER_ID');
  let folder;
  if (folderId) {
    try { folder = DriveApp.getFolderById(folderId); } catch (err) { folder = null; }
  }
  if (!folder) {
    folder = DriveApp.createFolder(PYQ_FOLDER_NAME);
    props.setProperty('SCRIBHANA_PYQ_FOLDER_ID', folder.getId());
  }
  folder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  let sheetId = props.getProperty(PYQ_SHEET_PROPERTY);
  let ss;
  if (sheetId) {
    try { ss = SpreadsheetApp.openById(sheetId); } catch (err) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('Scribhana PYQ Library');
    props.setProperty(PYQ_SHEET_PROPERTY, ss.getId());
  }
  let papers = ss.getSheetByName('Papers');
  if (!papers) papers = ss.insertSheet('Papers');
  if (!papers.getLastRow()) {
    papers.appendRow(['ID','Department','Course','Semester','Subject','Exam Year','File Name','Drive File ID','Status','Uploaded At']);
    papers.setFrozenRows(1);
  }
  let nep = ss.getSheetByName('NEP Subjects');
  if (!nep) nep = ss.insertSheet('NEP Subjects');
  if (!nep.getLastRow()) {
    nep.appendRow(['Catalogue ID','Session','Category','Program / Department','Minor Stream','Semester','Paper Code','Title','Prerequisite','Subject Type','Component','Max IA','Max UE','Total','Credit']);
    nep.setFrozenRows(1);
  }
  let reports = ss.getSheetByName('PDF Reports');
  if (!reports) reports = ss.insertSheet('PDF Reports');
  if (!reports.getLastRow()) {
    reports.appendRow(['Report ID','Submitted At','Paper ID','Section','Department / Programme','Course','Semester','Subject','Exam Year','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);
    reports.setFrozenRows(1);
    reports.getRange(1,1,1,15).setFontWeight('bold');
  }
  let categories = ss.getSheetByName('Categories');
  if (!categories) categories = ss.insertSheet('Categories');
  if (!categories.getLastRow()) {
    categories.appendRow(['Type','Value']);
    categories.setFrozenRows(1);
  }
  return {folder:folder,ss:ss,papers:papers,categories:categories,nep:nep,reports:reports};
}

function pyqAdminInit(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.categories.getDataRange().getDisplayValues().slice(1);
  const categories = {};
  values.forEach(row => {
    const type = String(row[0] || '');
    const value = String(row[1] || '').trim();
    if (type && value) (categories[type] || (categories[type] = [])).push(value);
  });
  const nr=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]);
  const nepSubjects=nr.map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  return {categories:categories,items:pyqAdminList(token),nepSubjects:nepSubjects};
}

function pyqAdminSeedCategories(token, entries) {
  requireAdmin_(token);
  if (!Array.isArray(entries)) throw new Error('Invalid category list.');
  const allowed = ['Department','Course','Semester','Subject'];
  const sheet = getPyqResources_().categories;
  const existing = sheet.getDataRange().getDisplayValues().slice(1);
  const seen = new Set(existing.map(r => String(r[0])+'|'+String(r[1]).toLowerCase()));
  const additions = [];
  entries.forEach(item => {
    const type = String(item && item.type || '').trim();
    const value = clean(item && item.value, 180);
    if (!allowed.includes(type) || !value) return;
    const key = type+'|'+value.toLowerCase();
    if (!seen.has(key)) { seen.add(key); additions.push([type,value]); }
  });
  if (additions.length) sheet.getRange(sheet.getLastRow()+1,1,additions.length,2).setValues(additions);
  return {added:additions.length};
}

function pyqAdminList(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.papers.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id:String(row[0]),department:String(row[1]),course:String(row[2]),
    semester:String(row[3]),subject:String(row[4]),year:String(row[5]),
    fileName:String(row[6]),fileId:String(row[7]),status:String(row[8] || 'Draft'),
    uploadedAt:row[9] instanceof Date ? row[9].toISOString() : String(row[9] || ''),
    section:String(row[10] || 'Major'),nepCategory:String(row[11] || ''),program:String(row[12] || ''),
    minorStream:String(row[13] || ''),paperCode:String(row[14] || ''),title:String(row[15] || '')
  })).reverse();
}

function pyqAdminAddCategory(token, type, value) {
  requireAdmin_(token);
  const allowed = ['Department','Course','Semester','Subject'];
  type = String(type || '').trim();
  value = clean(value, 160);
  if (!allowed.includes(type) || !value) throw new Error('Choose a category type and enter a value.');
  const sheet = getPyqResources_().categories;
  const rows = sheet.getDataRange().getDisplayValues();
  if (rows.slice(1).some(r => r[0] === type && r[1].toLowerCase() === value.toLowerCase())) throw new Error('That category already exists.');
  sheet.appendRow([type,value]);
  return {ok:true};
}

function pyqAdminUpload(token, payload) {
  requireAdmin_(token);
  if (!payload || !Array.isArray(payload.files) || !payload.files.length) throw new Error('Choose at least one PDF.');
  const meta=payload.metadata||{}, section=meta.section==='NEP'?'NEP':'Major';
  const year=clean(meta.year,12);
  if (!/^\d{4}$/.test(year)) throw new Error('Enter a four-digit examination year.');
  const r=getPyqResources_(), lock=LockService.getScriptLock(), created=[];
  let details;
  if(section==='NEP'){
    const rows=r.nep.getDataRange().getDisplayValues();
    const found=rows.slice(1).find(x=>String(x[0])===String(meta.nepId||''));
    if(!found) throw new Error('Choose a subject from the imported NEP catalogue.');
    details={department:found[3],course:'NEP',semester:'Semester '+found[5],subject:found[7],category:found[2],program:found[3],stream:found[4],code:found[6],title:found[7],prerequisite:found[8],subjectType:found[9],component:found[10],maxIA:found[11],maxUE:found[12],total:found[13],credit:found[14],session:found[1]};
  } else {
    details={department:clean(meta.department,160),course:clean(meta.course,180),semester:clean(meta.semester,80),subject:''};
    if(!details.department||!details.course||!details.semester) throw new Error('Choose a department, course and semester.');
  }
  lock.waitLock(20000);
  try {
    payload.files.forEach(item=>{
      const name=safeFileName_(clean(item.name,180)||'question-paper.pdf');
      if(!/\.pdf$/i.test(name)) throw new Error('Only PDF files are accepted: '+name);
      const encoded=String(item.data||'');
      if(!encoded||encoded.length>Math.ceil(PYQ_MAX_FILE_BYTES*4/3)+8) throw new Error(name+' exceeds the 8 MB limit.');
      const bytes=Utilities.base64Decode(encoded);
      if(!bytes.length||bytes.length>PYQ_MAX_FILE_BYTES||!validFileSignature_(bytes,'pdf')) throw new Error(name+' is not a valid PDF or exceeds 8 MB.');
      const file=r.folder.createFile(Utilities.newBlob(bytes,'application/pdf',name));lockDownFile_(file);
      const id=Utilities.getUuid();
      const row=[id,details.department,details.course,details.semester,details.subject,year,name,file.getId(),'Draft',new Date(),section,details.category||'',details.program||'',details.stream||'',details.code||'',details.title||'',details.prerequisite||'',details.subjectType||'',details.component||'',details.maxIA||'',details.maxUE||'',details.total||'',details.credit||'',details.session||''];
      r.papers.getRange(r.papers.getLastRow()+1,1,1,row.length).setValues([row]);
      created.push({id:id,name:name});
    });
  } finally { lock.releaseLock(); }
  return {ok:true,created:created};
}

// Imports Jamia's live NEP catalogue into the private library for searchable upload metadata.
function pyqAdminImportNepCatalogue(token) {
  requireAdmin_(token);
  const r=getPyqResources_(), types=['Minor','MDC','AEC','SEC','VAC'], session='2026-27';
  const existing=r.nep.getDataRange().getDisplayValues();
  const seen=new Set(existing.slice(1).map(x=>[x[2],x[3],x[5],x[6],x[7]].join('|').toLowerCase()));
  const additions=[];
  types.forEach(type=>{
    const response=UrlFetchApp.fetch('https://jmicoe.in/NEP.aspx?type='+type,{muteHttpExceptions:true,followRedirects:true});
    if(response.getResponseCode()!==200) throw new Error('Jamia catalogue could not be fetched for '+type+'.');
    const html=response.getContentText();
    const table=(html.match(/<table[\s\S]*?<\/table>/ig)||[]).find(t=>/Program\s*\/\s*Deptt/i.test(t)&&/Prerequisite/i.test(t));
    if(!table) throw new Error('Could not read the '+type+' subject table from Jamia. No data was imported for this category.');
    const rows=table.match(/<tr\b[\s\S]*?<\/tr>/ig)||[];
    rows.forEach(tr=>{
      const cells=(tr.match(/<t[dh]\b[\s\S]*?<\/t[dh]>/ig)||[]).map(cell=>htmlCellText_(cell));
      if(!cells.length||!/^\d+$/.test(cells[0])) return;
      const minor=type==='Minor', offset=minor?1:0;
      const program=cells[1]||'', stream=minor?(cells[2]||''):'', base=minor?3:2;
      const sem=cells[base]||'', code=cells[base+1]||'', title=cells[base+2]||'';
      const prerequisite=cells[base+3]||'', subjectType=cells[base+4]||'', component=cells[base+5]||'';
      const maxIA=cells[base+6]||'', maxUE=cells[base+7]||'', total=cells[base+8]||'', credit=cells[base+9]||'';
      if(!program||!title||!sem) return;
      const key=[type,program,sem,code,title].join('|').toLowerCase();
      if(seen.has(key)) return; seen.add(key);
      additions.push([Utilities.getUuid(),session,type,program,stream,sem,code,title,prerequisite,subjectType,component,maxIA,maxUE,total,credit]);
    });
  });
  if(additions.length) r.nep.getRange(r.nep.getLastRow()+1,1,additions.length,15).setValues(additions);
  return {ok:true,added:additions.length,total:r.nep.getLastRow()-1};
}

function htmlCellText_(html) {
  return String(html||'').replace(/<br\s*\/?\s*>/gi,' ').replace(/<[^>]*>/g,' ')
    .replace(/&nbsp;/gi,' ').replace(/&amp;/gi,'&').replace(/&quot;/gi,'"').replace(/&#39;/gi,"'")
    .replace(/&lt;/gi,'<').replace(/&gt;/gi,'>').replace(/&#(\d+);/g,(m,n)=>String.fromCharCode(Number(n)))
    .replace(/\s+/g,' ').trim();
}

function pyqAdminPublish(token, ids) {
  requireAdmin_(token);
  if (!Array.isArray(ids) || !ids.length) throw new Error('Select at least one draft paper.');
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), selected=new Set(ids.map(String));
  let count=0;
  for (let i=1;i<values.length;i++) {
    if (!selected.has(String(values[i][0]))) continue;
    const fileId=String(values[i][7] || '');
    const file=DriveApp.getFileById(fileId);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
    file.setShareableByEditors(false);
    r.papers.getRange(i+1,9).setValue('Published');
    count++;
  }
  return {ok:true,count:count};
}

function pyqAdminDelete(token, id) {
  requireAdmin_(token);
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues();
  for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
    const fileId=String(values[i][7] || '');
    if(fileId) DriveApp.getFileById(fileId).setTrashed(true);
    r.papers.deleteRow(i+1);
    return {ok:true};
  }
  throw new Error('Paper not found.');
}


function getResourceLibrary_() {
  const r=getPyqResources_();
  let sheet=r.ss.getSheetByName('Resources');
  if(!sheet){
    sheet=r.ss.insertSheet('Resources');
    sheet.appendRow(['Resource ID','Created At','Title','Description','Resource Type','Department','Course','Semester','Subject','File Name','Drive File ID','Status','Published At']);
    sheet.setFrozenRows(1);sheet.getRange(1,1,1,13).setFontWeight('bold');
  }
  let folder;
  const props=PropertiesService.getScriptProperties();
  const id=props.getProperty('SCRIBHANA_RESOURCES_FOLDER_ID');
  if(id){try{folder=DriveApp.getFolderById(id);}catch(e){}}
  if(!folder){folder=DriveApp.createFolder('Scribhana Study Resources');props.setProperty('SCRIBHANA_RESOURCES_FOLDER_ID',folder.getId());}
  folder.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  let reports=r.ss.getSheetByName('Resource Reports');
  if(!reports){reports=r.ss.insertSheet('Resource Reports');reports.appendRow(['Report ID','Submitted At','Resource ID','Resource Title','Resource Type','Department','Course','Semester','Subject','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);reports.setFrozenRows(1);reports.getRange(1,1,1,15).setFontWeight('bold');}
  return {sheet:sheet,folder:folder,reports:reports};
}


function saveResourceReport_(data) {
  enforceGlobalPublicRateLimit_();
  if (!data || typeof data !== 'object') throw new Error('Invalid report.');
  const requestId=String(data.requestId||'').trim();
  if(!/^[A-Za-z0-9_-]{12,100}$/.test(requestId))throw new Error('Invalid report request. Please refresh and try again.');
  const previous=claimSubmissionRequest_(requestId);if(previous)return previous;
  const name=String(data.name||'').trim();
  if(!/^[A-Za-z ]{1,50}$/.test(name))throw new Error('Enter your name using English letters and spaces (maximum 50 characters).');
  let contact=clean(data.contact,254);
  if(/^\d{10}$/.test(contact))contact='+91'+contact;
  else if(!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(contact))throw new Error('Enter a valid 10-digit Indian phone number or a valid email address.');
  const issues=['Incorrect or misleading content','Unreadable or damaged file','Wrong subject, course or semester','Duplicate resource','Other'];
  const issue=String(data.issue||'').trim();if(!issues.includes(issue))throw new Error('Choose the problem you noticed.');
  const resourceId=String(data.resourceId||'').trim();if(!resourceId)throw new Error('The resource could not be identified.');
  enforceSubmissionRateLimit_(contact);
  const lib=getResourceLibrary_(),values=lib.sheet.getDataRange().getDisplayValues();
  const resource=values.slice(1).find(row=>String(row[0])===resourceId&&String(row[11])==='Published');
  if(!resource)throw new Error('This resource is no longer available. Please refresh and try again.');
  const studentId=getOrCreateStudent_(name,contact);
  const reports=lib.reports;
  const reportId='RSR-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  reports.appendRow([reportId,new Date(),resourceId,resource[2],resource[4],resource[5],resource[6],resource[7],resource[8],issue,sheetSafe_(clean(data.details,1200)),sheetSafe_(name),sheetSafe_(contact),studentId,'Received']);
  try{MailApp.sendEmail({to:NOTIFY_EMAIL,subject:'Scribhana resource report · '+reportId,body:['A study resource problem was reported on Scribhana.','','Report ID: '+reportId,'Student ID: '+studentId,'Student: '+name,'Contact: '+contact,'Resource: '+resource[2],'Type: '+resource[4],'Department / Course: '+[resource[5],resource[6]].filter(Boolean).join(' · '),'Semester: '+resource[7],'Subject: '+resource[8],'Issue: '+issue,'Details: '+clean(data.details,1200)].join('\n')});}catch(err){}
  const response={ok:true,reportId};rememberSubmissionRequest_(requestId,response);return response;
}

function adminListResourceReports(token) {
  requireAdmin_(token);
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getValues();
  if(values.length<2)return [];
  return values.slice(1).map(row=>({reportId:String(row[0]||''),submittedAt:row[1] instanceof Date?row[1].toISOString():String(row[1]||''),resourceId:String(row[2]||''),title:String(row[3]||''),type:String(row[4]||''),department:String(row[5]||''),course:String(row[6]||''),semester:String(row[7]||''),subject:String(row[8]||''),issue:String(row[9]||''),details:String(row[10]||''),name:String(row[11]||''),contact:String(row[12]||''),studentId:String(row[13]||''),status:String(row[14]||'Received')})).reverse();
}


function adminDeleteResourceReport(token, reportId) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getResourceLibrary_().reports, values=sheet.getDataRange().getDisplayValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(reportId)) { sheet.deleteRow(i+1); return {ok:true}; }
    throw new Error('Resource report not found.');
  } finally { lock.releaseLock(); }
}

function adminUpdateResourceReportStatus(token,reportId,status) {
  requireAdmin_(token);
  if(!['Received','Under Review','Resolved','Rejected'].includes(status))throw new Error('Invalid report status.');
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getDisplayValues();
  for(let i=1;i<values.length;i++)if(String(values[i][0])===String(reportId)){sheet.getRange(i+1,15).setValue(status);return {ok:true};}
  throw new Error('Resource report not found.');
}

function resourceAdminInit(token){
  requireAdmin_(token);
  const r=getResourceLibrary_(),v=r.sheet.getDataRange().getValues();
  return {items:v.length<2?[]:v.slice(1).map(x=>({id:String(x[0]),createdAt:x[1] instanceof Date?x[1].toISOString():String(x[1]||''),title:String(x[2]||''),description:String(x[3]||''),type:String(x[4]||''),department:String(x[5]||''),course:String(x[6]||''),semester:String(x[7]||''),subject:String(x[8]||''),fileName:String(x[9]||''),fileId:String(x[10]||''),status:String(x[11]||'Draft')})).reverse()};
}

function resourceAdminUpload(token,payload){
  requireAdmin_(token);
  if(!payload||!payload.file||!payload.file.data)throw new Error('Choose a file to upload.');
  const title=clean(payload.title,140),description=clean(payload.description,1000);
  if(!title)throw new Error('Enter a resource title.');
  const type=clean(payload.type,50);
  const allowedTypes=['Notes','Study Guide','Syllabus','Reference Material','Other'];
  if(!allowedTypes.includes(type))throw new Error('Choose a resource type.');
  const name=safeFileName_(clean(payload.file.name,100)||'resource',100);
  const ext=name.includes('.')?name.split('.').pop().toLowerCase():'';
  const allowed=['pdf','doc','docx','ppt','pptx','png','jpg','jpeg'];
  if(!allowed.includes(ext))throw new Error('Use PDF, DOC, DOCX, PPT, PPTX, PNG or JPG files.');
  const encoded=String(payload.file.data);
  if(encoded.length>Math.ceil(8*1024*1024*4/3)+8)throw new Error('File must be 8 MB or smaller.');
  const bytes=Utilities.base64Decode(encoded);
  if(!bytes.length||bytes.length>8*1024*1024||!validFileSignature_(bytes,ext))throw new Error('The file content does not match its file type or exceeds 8 MB.');
  const mime={pdf:'application/pdf',doc:'application/msword',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',ppt:'application/vnd.ms-powerpoint',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation',png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg'}[ext];
  const lib=getResourceLibrary_(),file=lib.folder.createFile(Utilities.newBlob(bytes,mime,name));
  file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  const id='RES-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  lib.sheet.appendRow([id,new Date(),title,description,type,clean(payload.department,140),clean(payload.course,140),clean(payload.semester,50),clean(payload.subject,160),file.getName(),file.getId(),'Draft','']);
  return {ok:true,id:id};
}

function resourceAdminSetStatus(token,id,status){
  requireAdmin_(token);
  if(!['Draft','Published','Archived'].includes(status))throw new Error('Invalid resource status.');
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++){
    if(String(v[i][0])===String(id)){
      const file=DriveApp.getFileById(String(v[i][10]));
      if(status==='Published'){
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
        lib.sheet.getRange(i+1,13).setValue(v[i][12]||new Date());
      }else{
        file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
        if(status==='Draft')lib.sheet.getRange(i+1,13).clearContent();
      }
      lib.sheet.getRange(i+1,12).setValue(status);
      return {ok:true};
    }
  }
  throw new Error('Resource not found.');
}

function resourceAdminDelete(token,id){
  requireAdmin_(token);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++)if(String(v[i][0])===String(id)){
    const fileId=String(v[i][10]||'');
    if(fileId)DriveApp.getFileById(fileId).setTrashed(true);
    lib.sheet.deleteRow(i+1);return {ok:true};
  }
  throw new Error('Resource not found.');
}

function publicResourceFeed_(e){
  const callback=String(e.parameter.callback||'');
  if(!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback))return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getDisplayValues(),items=[];
  for(let i=1;i<v.length;i++){
    const x=v[i];if(x[11]!=='Published')continue;
    const fileId=String(x[10]||'');if(!fileId)continue;
    items.push({id:x[0],title:x[2],description:x[3],type:x[4],department:x[5],course:x[6],semester:x[7],subject:x[8],fileName:x[9],previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(fileId)+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(fileId)});
  }
  return ContentService.createTextOutput(callback+'('+JSON.stringify({resources:items})+');').setMimeType(ContentService.MimeType.JAVASCRIPT);
}


function publicPyqFeed_(e) {
  const callback=String(e.parameter.callback || '');
  if (!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback)) {
    return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  }
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), out=[];
  for(let i=1;i<values.length;i++) {
    const row=values[i];
    if(String(row[8])!=='Published') continue;
    out.push({id:String(row[0]),section:String(row[10]||'Major'),nepCategory:String(row[11]||''),program:String(row[12]||''),minorStream:String(row[13]||''),paperCode:String(row[14]||''),title:String(row[15]||''),prerequisite:String(row[16]||''),subjectType:String(row[17]||''),component:String(row[18]||''),maxIA:String(row[19]||''),maxUE:String(row[20]||''),total:String(row[21]||''),credit:String(row[22]||''),session:String(row[23]||''),department:String(row[1]),course:String(row[2]),semester:String(row[3]),subject:String(row[4]),year:String(row[5]),fileName:String(row[6]),previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(String(row[7]))+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(String(row[7]))});
  }
  const catalog=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]).map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  const body=callback+'('+JSON.stringify({papers:out,nepSubjects:catalog})+');';
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JAVASCRIPT);
}
)[1])>SECURITY_PBKDF2_ITERATIONS_){
      const newSalt=Utilities.getUuid()+Utilities.getUuid();
      props.setProperties({[ADMIN_PASSWORD_SALT_PROPERTY_]:newSalt,[ADMIN_PASSWORD_HASH_PROPERTY_]:securityPbkdf2Hash_(password,newSalt)});
    }
    return valid;
  }
  const legacy=props.getProperty(ADMIN_PASSWORD_PROPERTY);
  if(!legacy||String(password||'')!==legacy)return false;
  const newSalt=Utilities.getUuid()+Utilities.getUuid(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=newSalt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(legacy,newSalt);
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  return true;
}
function adminLogin(password) {
  const props=PropertiesService.getScriptProperties();
  if(!props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_)&&!props.getProperty(ADMIN_PASSWORD_PROPERTY))throw new Error('Admin password is not configured. Set SCRIBHANA_ADMIN_PASSWORD in Apps Script Script properties.');
  const cache=CacheService.getScriptCache(),failureKey='scribhana_admin_login_failures_v2',lock=LockService.getScriptLock();
  lock.waitLock(10000);try{if(Number(cache.get(failureKey)||0)>=10)throw new Error('Too many failed login attempts. Please wait 15 minutes before trying again.');}finally{lock.releaseLock();}
  if(!adminPasswordMatches_(String(password||''))){
    lock.waitLock(10000);try{cache.put(failureKey,String(Number(cache.get(failureKey)||0)+1),900);}finally{lock.releaseLock();}
    throw new Error('Incorrect password.');
  }
  cache.remove(failureKey);
  const token=Utilities.getUuid()+Utilities.getUuid();
  cache.put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);
  return {token:token,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function adminChangePassword(token,currentPassword,newPassword) {
  requireAdmin_(token);
  const next=String(newPassword||'');
  if(next.length<14||next.length>128)throw new Error('Use a new admin password between 14 and 128 characters.');
  if(!adminPasswordMatches_(String(currentPassword||'')))throw new Error('Your current password is incorrect.');
  if(next===String(currentPassword||''))throw new Error('Choose a different password from your current one.');
  const salt=Utilities.getUuid()+Utilities.getUuid(),props=PropertiesService.getScriptProperties(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=salt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(next,salt);values[ADMIN_SESSION_VERSION_PROPERTY_]=Utilities.getUuid();
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  const newToken=Utilities.getUuid()+Utilities.getUuid();
  cacheAdminSession_(newToken);
  return {ok:true,token:newToken,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function cacheAdminSession_(token){CacheService.getScriptCache().put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);}
function adminLogout(token){requireAdmin_(token);CacheService.getScriptCache().remove('scribhana_admin_'+token);return {ok:true};}
function requireAdmin_(token){
  const stored=token?CacheService.getScriptCache().get('scribhana_admin_'+token):null;
  if(!stored||stored!==adminSessionVersion_())throw new Error('Your admin session has expired or been revoked. Please log in again.');
}

function adminListSubmissions(token) {
  requireAdmin_(token);
  const sheet = getSubmissionsSheet_();
  const existing = sheet.getDataRange().getValues();
  for (let i=1;i<existing.length;i++) {
    if (String(existing[i][2] || '') !== 'writer' && !String(existing[i][13] || '').trim() && String(existing[i][3] || '').trim() && String(existing[i][4] || '').trim()) {
      const sid = getOrCreateStudent_(String(existing[i][3]),String(existing[i][4]));
      sheet.getRange(i+1,14).setValue(sid);
    }
  }
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id: String(row[0]),
    submittedAt: row[1] instanceof Date ? row[1].toISOString() : String(row[1]),
    type: String(row[2] || ''),
    name: String(row[3] || ''),
    contact: String(row[4] || ''),
    college: String(row[5] || ''),
    location: String(row[16] || ''),
    workType: String(row[6] || ''),
    subject: String(row[7] || ''),
    deadline: String(row[8] || ''),
    details: String(row[9] || ''),
    fileName: String(row[10] || ''),
    fileUrl: String(row[11] || ''),
    status: String(row[12] || 'Pending'),
    studentId: String(row[13] || '')
  })).reverse();
}


function getStudentDirectorySheet_() {
  getSubmissionsSheet_();
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(SHEET_PROPERTY));
  let sheet = ss.getSheetByName('Students');
  if (!sheet) sheet = ss.insertSheet('Students');
  if (!sheet.getLastRow()) {
    sheet.appendRow(['Scribhana Student ID','Created At','Name','Contact','Normalised Contact']);
    sheet.setFrozenRows(1);
    sheet.getRange(1,1,1,5).setFontWeight('bold');
  }
  return sheet;
}

function normaliseStudentContact_(contact) {
  return String(contact || '').replace(/\s+/g,'').toLowerCase();
}

function getOrCreateStudent_(name, contact) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getStudentDirectorySheet_();
    const key = normaliseStudentContact_(contact);
    const rows = sheet.getDataRange().getDisplayValues();
    for (let i=1;i<rows.length;i++) {
      if (rows[i][4] === key) {
          return rows[i][0];
      }
    }
    const id = 'SCR-' + Utilities.getUuid().replace(/-/g,'').slice(0,8).toUpperCase();
    sheet.appendRow([id,new Date(),sheetSafe_(name),sheetSafe_(contact),key]);
    return id;
  } finally {
    lock.releaseLock();
  }
}

function adminSearchStudents(token, query, offset, contactType, sort) {
  requireAdmin_(token);
  const q = String(query || '').trim().toLowerCase();
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues().slice(1);
  const matches = rows.filter(r => {
    const contact = String(r[3] || '');
    const kind = contact.includes('@') ? 'email' : 'phone';
    return (!q || [r[0],r[2],r[3]].some(v => String(v).toLowerCase().includes(q))) &&
      (!contactType || contactType === 'all' || kind === contactType);
  });
  if (sort === 'name') matches.sort((a,b) => String(a[2]).localeCompare(String(b[2])));
  else matches.reverse();
  const start = Math.max(0, Math.floor(Number(offset) || 0));
  return matches.slice(start,start+30).map(r => ({studentId:r[0],createdAt:r[1],name:r[2],contact:r[3]}));
}

function adminGetStudentProfile(token, studentId) {
  requireAdmin_(token);
  const id = String(studentId || '').trim().toUpperCase();
  if (!/^SCR-[A-F0-9]{8}$/.test(id)) throw new Error('Enter a valid Scribhana Student ID.');
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues();
  const found = rows.slice(1).find(r => r[0] === id);
  if (!found) throw new Error('Student not found.');
  const submissions = adminListSubmissions(token).filter(r => r.studentId === id);
  const reports = adminListPdfReports(token).filter(r => r.studentId === id);
  return {studentId:id,createdAt:found[1],name:found[2],contact:found[3],submissions:submissions,reports:reports};
}


function adminDeleteSubmission(token, id) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getSubmissionsSheet_(), values=sheet.getDataRange().getValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
      const fileUrl=String(values[i][11]||'');
      if(fileUrl) { const match=fileUrl.match(/[-\w]{25,}/); if(match) DriveApp.getFileById(match[0]).setTrashed(true); }
      sheet.deleteRow(i+1); return {ok:true};
    }
    throw new Error('Submission not found.');
  } finally { lock.releaseLock(); }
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
        const match = fileUrl.match(/[-\w]{25,}/);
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


function validateDeadline_(value) {
  const deadline = String(value || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(deadline)) throw new Error('Choose a valid deadline.');
  const parts = deadline.split('-').map(Number);
  const chosen = new Date(parts[0], parts[1] - 1, parts[2]);
  if (chosen.getFullYear() !== parts[0] || chosen.getMonth() !== parts[1] - 1 || chosen.getDate() !== parts[2]) {
    throw new Error('Choose a valid deadline.');
  }
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const latest = new Date(today);
  latest.setFullYear(latest.getFullYear() + 1);
  if (chosen < today || chosen > latest) throw new Error('Deadline must be between today and one year from today.');
  return deadline;
}

function enforceSubmissionRateLimit_(contact) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(contact).toLowerCase());
  const key = 'scribhana_rate_' + Utilities.base64EncodeWebSafe(digest).slice(0, 32);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache();
    const count = Number(cache.get(key) || 0);
    if (count >= 5) throw new Error('Too many submissions from these contact details. Please try again later.');
    cache.put(key, String(count + 1), 600);
  } finally {
    lock.releaseLock();
  }
}

// Inspect Office Open XML ZIP metadata without decompressing its contents.
// This avoids ZIP-bomb style expansion during upload validation.
function safeOfficeZipContains_(bytes, requiredPart) {
  const b = bytes.map(value => value & 255);
  const read16 = offset => b[offset] | (b[offset + 1] << 8);
  const read32 = offset => (b[offset] | (b[offset + 1] << 8) |
    (b[offset + 2] << 16) | (b[offset + 3] << 24)) >>> 0;
  const min = Math.max(0, b.length - 65557);
  let end = -1;
  for (let i = b.length - 22; i >= min; i--) {
    if (read32(i) === 0x06054b50) { end = i; break; }
  }
  if (end < 0 || end + 22 > b.length) return false;

  // Reject multi-disk and ZIP64 archives; only ordinary ZIP files are accepted.
  if (read16(end + 4) !== 0 || read16(end + 6) !== 0 ||
      read16(end + 8) !== read16(end + 10) ||
      read16(end + 10) === 0 || read16(end + 10) > 500) return false;
  const commentLength = read16(end + 20);
  if (end + 22 + commentLength !== b.length) return false;

  const entryCount = read16(end + 10);
  const directorySize = read32(end + 12);
  const directoryOffset = read32(end + 16);
  if (directorySize === 0xffffffff || directoryOffset === 0xffffffff ||
      directoryOffset + directorySize > end || directorySize > 2 * 1024 * 1024) return false;

  let cursor = directoryOffset;
  const directoryEnd = directoryOffset + directorySize;
  let totalExpanded = 0;
  let foundRequiredPart = false;
  let foundContentTypes = false;

  for (let i = 0; i < entryCount; i++) {
    if (cursor + 46 > directoryEnd || read32(cursor) !== 0x02014b50) return false;
    const flags = read16(cursor + 8);
    const method = read16(cursor + 10);
    const compressedSize = read32(cursor + 20);
    const expandedSize = read32(cursor + 24);
    const nameLength = read16(cursor + 28);
    const extraLength = read16(cursor + 30);
    const entryCommentLength = read16(cursor + 32);
    const diskStart = read16(cursor + 34);
    const next = cursor + 46 + nameLength + extraLength + entryCommentLength;

    if (next > directoryEnd || diskStart !== 0 ||
        (flags & 1) !== 0 || (method !== 0 && method !== 8) ||
        compressedSize === 0xffffffff || expandedSize === 0xffffffff ||
        expandedSize > 25 * 1024 * 1024) return false;

    const nameBytes = b.slice(cursor + 46, cursor + 46 + nameLength);
    const name = Utilities.newBlob(nameBytes).getDataAsString('UTF-8');
    if (!name || name.charAt(0) === '/' || name.indexOf('\\') >= 0 ||
        name.split('/').some(part => part === '..')) return false;

    totalExpanded += expandedSize;
    if (totalExpanded > 50 * 1024 * 1024) return false;
    if (name === requiredPart) foundRequiredPart = true;
    if (name === '[Content_Types].xml') foundContentTypes = true;
    if (/vbaProject\.bin$/i.test(name)) return false;
    cursor = next;
  }

  return cursor === directoryEnd && foundRequiredPart && foundContentTypes;
}

function validFileSignature_(bytes, ext) {
  const b = bytes.map(value => value & 255);
  const starts = values => values.every((value, index) => b[index] === value);
  if (ext === 'pdf') return starts([37,80,68,70,45]);
  if (ext === 'png') return starts([137,80,78,71,13,10,26,10]);
  if (ext === 'jpg' || ext === 'jpeg') return starts([255,216,255]);
  if (ext === 'webp') return b.length >= 12 && starts([82,73,70,70]) && b.slice(8,12).join(',') === '87,69,66,80';
  if (ext === 'doc') return starts([208,207,17,224,161,177,26,225]);
  if (ext === 'docx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'word/document.xml');
  if (ext === 'pptx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'ppt/presentation.xml');
  if (ext === 'ppt') return starts([208,207,17,224,161,177,26,225]);
  return false;
}

function safeFileName_(name, maxLength) {
  return Array.from(String(name)).map(ch => {
    const n = ch.charCodeAt(0);
    return ch === '/' || ch === String.fromCharCode(92) || n < 32 ? '_' : ch;
  }).join('').slice(0, Number(maxLength) || 180);
}

function sheetSafe_(value) {
  const text = String(value == null ? '' : value);
  const first = text.trimStart().charAt(0);
  return '=+-@'.includes(first) ? "'" + text : text;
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

// Private maintenance helper: the trailing underscore stops web visitors calling it.
function secureExistingSubmissionFiles_() {
  const sheet = getSubmissionsSheet_();
  const values = sheet.getDataRange().getValues();
  let secured = 0;
  for (let i = 1; i < values.length; i++) {
    const fileUrl = String(values[i][11] || '');
    if (!fileUrl) continue;
    const match = fileUrl.match(/[-\w]{25,}/);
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


// PYQ library: all draft files and folders stay private. Only individually
// published PDFs receive link-view access.
function getPyqResources_() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty('SCRIBHANA_PYQ_FOLDER_ID');
  let folder;
  if (folderId) {
    try { folder = DriveApp.getFolderById(folderId); } catch (err) { folder = null; }
  }
  if (!folder) {
    folder = DriveApp.createFolder(PYQ_FOLDER_NAME);
    props.setProperty('SCRIBHANA_PYQ_FOLDER_ID', folder.getId());
  }
  folder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  let sheetId = props.getProperty(PYQ_SHEET_PROPERTY);
  let ss;
  if (sheetId) {
    try { ss = SpreadsheetApp.openById(sheetId); } catch (err) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('Scribhana PYQ Library');
    props.setProperty(PYQ_SHEET_PROPERTY, ss.getId());
  }
  let papers = ss.getSheetByName('Papers');
  if (!papers) papers = ss.insertSheet('Papers');
  if (!papers.getLastRow()) {
    papers.appendRow(['ID','Department','Course','Semester','Subject','Exam Year','File Name','Drive File ID','Status','Uploaded At']);
    papers.setFrozenRows(1);
  }
  let nep = ss.getSheetByName('NEP Subjects');
  if (!nep) nep = ss.insertSheet('NEP Subjects');
  if (!nep.getLastRow()) {
    nep.appendRow(['Catalogue ID','Session','Category','Program / Department','Minor Stream','Semester','Paper Code','Title','Prerequisite','Subject Type','Component','Max IA','Max UE','Total','Credit']);
    nep.setFrozenRows(1);
  }
  let reports = ss.getSheetByName('PDF Reports');
  if (!reports) reports = ss.insertSheet('PDF Reports');
  if (!reports.getLastRow()) {
    reports.appendRow(['Report ID','Submitted At','Paper ID','Section','Department / Programme','Course','Semester','Subject','Exam Year','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);
    reports.setFrozenRows(1);
    reports.getRange(1,1,1,15).setFontWeight('bold');
  }
  let categories = ss.getSheetByName('Categories');
  if (!categories) categories = ss.insertSheet('Categories');
  if (!categories.getLastRow()) {
    categories.appendRow(['Type','Value']);
    categories.setFrozenRows(1);
  }
  return {folder:folder,ss:ss,papers:papers,categories:categories,nep:nep,reports:reports};
}

function pyqAdminInit(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.categories.getDataRange().getDisplayValues().slice(1);
  const categories = {};
  values.forEach(row => {
    const type = String(row[0] || '');
    const value = String(row[1] || '').trim();
    if (type && value) (categories[type] || (categories[type] = [])).push(value);
  });
  const nr=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]);
  const nepSubjects=nr.map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  return {categories:categories,items:pyqAdminList(token),nepSubjects:nepSubjects};
}

function pyqAdminSeedCategories(token, entries) {
  requireAdmin_(token);
  if (!Array.isArray(entries)) throw new Error('Invalid category list.');
  const allowed = ['Department','Course','Semester','Subject'];
  const sheet = getPyqResources_().categories;
  const existing = sheet.getDataRange().getDisplayValues().slice(1);
  const seen = new Set(existing.map(r => String(r[0])+'|'+String(r[1]).toLowerCase()));
  const additions = [];
  entries.forEach(item => {
    const type = String(item && item.type || '').trim();
    const value = clean(item && item.value, 180);
    if (!allowed.includes(type) || !value) return;
    const key = type+'|'+value.toLowerCase();
    if (!seen.has(key)) { seen.add(key); additions.push([type,value]); }
  });
  if (additions.length) sheet.getRange(sheet.getLastRow()+1,1,additions.length,2).setValues(additions);
  return {added:additions.length};
}

function pyqAdminList(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.papers.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id:String(row[0]),department:String(row[1]),course:String(row[2]),
    semester:String(row[3]),subject:String(row[4]),year:String(row[5]),
    fileName:String(row[6]),fileId:String(row[7]),status:String(row[8] || 'Draft'),
    uploadedAt:row[9] instanceof Date ? row[9].toISOString() : String(row[9] || ''),
    section:String(row[10] || 'Major'),nepCategory:String(row[11] || ''),program:String(row[12] || ''),
    minorStream:String(row[13] || ''),paperCode:String(row[14] || ''),title:String(row[15] || '')
  })).reverse();
}

function pyqAdminAddCategory(token, type, value) {
  requireAdmin_(token);
  const allowed = ['Department','Course','Semester','Subject'];
  type = String(type || '').trim();
  value = clean(value, 160);
  if (!allowed.includes(type) || !value) throw new Error('Choose a category type and enter a value.');
  const sheet = getPyqResources_().categories;
  const rows = sheet.getDataRange().getDisplayValues();
  if (rows.slice(1).some(r => r[0] === type && r[1].toLowerCase() === value.toLowerCase())) throw new Error('That category already exists.');
  sheet.appendRow([type,value]);
  return {ok:true};
}

function pyqAdminUpload(token, payload) {
  requireAdmin_(token);
  if (!payload || !Array.isArray(payload.files) || !payload.files.length) throw new Error('Choose at least one PDF.');
  const meta=payload.metadata||{}, section=meta.section==='NEP'?'NEP':'Major';
  const year=clean(meta.year,12);
  if (!/^\d{4}$/.test(year)) throw new Error('Enter a four-digit examination year.');
  const r=getPyqResources_(), lock=LockService.getScriptLock(), created=[];
  let details;
  if(section==='NEP'){
    const rows=r.nep.getDataRange().getDisplayValues();
    const found=rows.slice(1).find(x=>String(x[0])===String(meta.nepId||''));
    if(!found) throw new Error('Choose a subject from the imported NEP catalogue.');
    details={department:found[3],course:'NEP',semester:'Semester '+found[5],subject:found[7],category:found[2],program:found[3],stream:found[4],code:found[6],title:found[7],prerequisite:found[8],subjectType:found[9],component:found[10],maxIA:found[11],maxUE:found[12],total:found[13],credit:found[14],session:found[1]};
  } else {
    details={department:clean(meta.department,160),course:clean(meta.course,180),semester:clean(meta.semester,80),subject:''};
    if(!details.department||!details.course||!details.semester) throw new Error('Choose a department, course and semester.');
  }
  lock.waitLock(20000);
  try {
    payload.files.forEach(item=>{
      const name=safeFileName_(clean(item.name,180)||'question-paper.pdf');
      if(!/\.pdf$/i.test(name)) throw new Error('Only PDF files are accepted: '+name);
      const encoded=String(item.data||'');
      if(!encoded||encoded.length>Math.ceil(PYQ_MAX_FILE_BYTES*4/3)+8) throw new Error(name+' exceeds the 8 MB limit.');
      const bytes=Utilities.base64Decode(encoded);
      if(!bytes.length||bytes.length>PYQ_MAX_FILE_BYTES||!validFileSignature_(bytes,'pdf')) throw new Error(name+' is not a valid PDF or exceeds 8 MB.');
      const file=r.folder.createFile(Utilities.newBlob(bytes,'application/pdf',name));lockDownFile_(file);
      const id=Utilities.getUuid();
      const row=[id,details.department,details.course,details.semester,details.subject,year,name,file.getId(),'Draft',new Date(),section,details.category||'',details.program||'',details.stream||'',details.code||'',details.title||'',details.prerequisite||'',details.subjectType||'',details.component||'',details.maxIA||'',details.maxUE||'',details.total||'',details.credit||'',details.session||''];
      r.papers.getRange(r.papers.getLastRow()+1,1,1,row.length).setValues([row]);
      created.push({id:id,name:name});
    });
  } finally { lock.releaseLock(); }
  return {ok:true,created:created};
}

// Imports Jamia's live NEP catalogue into the private library for searchable upload metadata.
function pyqAdminImportNepCatalogue(token) {
  requireAdmin_(token);
  const r=getPyqResources_(), types=['Minor','MDC','AEC','SEC','VAC'], session='2026-27';
  const existing=r.nep.getDataRange().getDisplayValues();
  const seen=new Set(existing.slice(1).map(x=>[x[2],x[3],x[5],x[6],x[7]].join('|').toLowerCase()));
  const additions=[];
  types.forEach(type=>{
    const response=UrlFetchApp.fetch('https://jmicoe.in/NEP.aspx?type='+type,{muteHttpExceptions:true,followRedirects:true});
    if(response.getResponseCode()!==200) throw new Error('Jamia catalogue could not be fetched for '+type+'.');
    const html=response.getContentText();
    const table=(html.match(/<table[\s\S]*?<\/table>/ig)||[]).find(t=>/Program\s*\/\s*Deptt/i.test(t)&&/Prerequisite/i.test(t));
    if(!table) throw new Error('Could not read the '+type+' subject table from Jamia. No data was imported for this category.');
    const rows=table.match(/<tr\b[\s\S]*?<\/tr>/ig)||[];
    rows.forEach(tr=>{
      const cells=(tr.match(/<t[dh]\b[\s\S]*?<\/t[dh]>/ig)||[]).map(cell=>htmlCellText_(cell));
      if(!cells.length||!/^\d+$/.test(cells[0])) return;
      const minor=type==='Minor', offset=minor?1:0;
      const program=cells[1]||'', stream=minor?(cells[2]||''):'', base=minor?3:2;
      const sem=cells[base]||'', code=cells[base+1]||'', title=cells[base+2]||'';
      const prerequisite=cells[base+3]||'', subjectType=cells[base+4]||'', component=cells[base+5]||'';
      const maxIA=cells[base+6]||'', maxUE=cells[base+7]||'', total=cells[base+8]||'', credit=cells[base+9]||'';
      if(!program||!title||!sem) return;
      const key=[type,program,sem,code,title].join('|').toLowerCase();
      if(seen.has(key)) return; seen.add(key);
      additions.push([Utilities.getUuid(),session,type,program,stream,sem,code,title,prerequisite,subjectType,component,maxIA,maxUE,total,credit]);
    });
  });
  if(additions.length) r.nep.getRange(r.nep.getLastRow()+1,1,additions.length,15).setValues(additions);
  return {ok:true,added:additions.length,total:r.nep.getLastRow()-1};
}

function htmlCellText_(html) {
  return String(html||'').replace(/<br\s*\/?\s*>/gi,' ').replace(/<[^>]*>/g,' ')
    .replace(/&nbsp;/gi,' ').replace(/&amp;/gi,'&').replace(/&quot;/gi,'"').replace(/&#39;/gi,"'")
    .replace(/&lt;/gi,'<').replace(/&gt;/gi,'>').replace(/&#(\d+);/g,(m,n)=>String.fromCharCode(Number(n)))
    .replace(/\s+/g,' ').trim();
}

function pyqAdminPublish(token, ids) {
  requireAdmin_(token);
  if (!Array.isArray(ids) || !ids.length) throw new Error('Select at least one draft paper.');
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), selected=new Set(ids.map(String));
  let count=0;
  for (let i=1;i<values.length;i++) {
    if (!selected.has(String(values[i][0]))) continue;
    const fileId=String(values[i][7] || '');
    const file=DriveApp.getFileById(fileId);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
    file.setShareableByEditors(false);
    r.papers.getRange(i+1,9).setValue('Published');
    count++;
  }
  return {ok:true,count:count};
}

function pyqAdminDelete(token, id) {
  requireAdmin_(token);
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues();
  for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
    const fileId=String(values[i][7] || '');
    if(fileId) DriveApp.getFileById(fileId).setTrashed(true);
    r.papers.deleteRow(i+1);
    return {ok:true};
  }
  throw new Error('Paper not found.');
}


function getResourceLibrary_() {
  const r=getPyqResources_();
  let sheet=r.ss.getSheetByName('Resources');
  if(!sheet){
    sheet=r.ss.insertSheet('Resources');
    sheet.appendRow(['Resource ID','Created At','Title','Description','Resource Type','Department','Course','Semester','Subject','File Name','Drive File ID','Status','Published At']);
    sheet.setFrozenRows(1);sheet.getRange(1,1,1,13).setFontWeight('bold');
  }
  let folder;
  const props=PropertiesService.getScriptProperties();
  const id=props.getProperty('SCRIBHANA_RESOURCES_FOLDER_ID');
  if(id){try{folder=DriveApp.getFolderById(id);}catch(e){}}
  if(!folder){folder=DriveApp.createFolder('Scribhana Study Resources');props.setProperty('SCRIBHANA_RESOURCES_FOLDER_ID',folder.getId());}
  folder.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  let reports=r.ss.getSheetByName('Resource Reports');
  if(!reports){reports=r.ss.insertSheet('Resource Reports');reports.appendRow(['Report ID','Submitted At','Resource ID','Resource Title','Resource Type','Department','Course','Semester','Subject','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);reports.setFrozenRows(1);reports.getRange(1,1,1,15).setFontWeight('bold');}
  return {sheet:sheet,folder:folder,reports:reports};
}


function saveResourceReport_(data) {
  enforceGlobalPublicRateLimit_();
  if (!data || typeof data !== 'object') throw new Error('Invalid report.');
  const requestId=String(data.requestId||'').trim();
  if(!/^[A-Za-z0-9_-]{12,100}$/.test(requestId))throw new Error('Invalid report request. Please refresh and try again.');
  const previous=claimSubmissionRequest_(requestId);if(previous)return previous;
  const name=String(data.name||'').trim();
  if(!/^[A-Za-z ]{1,50}$/.test(name))throw new Error('Enter your name using English letters and spaces (maximum 50 characters).');
  let contact=clean(data.contact,254);
  if(/^\d{10}$/.test(contact))contact='+91'+contact;
  else if(!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(contact))throw new Error('Enter a valid 10-digit Indian phone number or a valid email address.');
  const issues=['Incorrect or misleading content','Unreadable or damaged file','Wrong subject, course or semester','Duplicate resource','Other'];
  const issue=String(data.issue||'').trim();if(!issues.includes(issue))throw new Error('Choose the problem you noticed.');
  const resourceId=String(data.resourceId||'').trim();if(!resourceId)throw new Error('The resource could not be identified.');
  enforceSubmissionRateLimit_(contact);
  const lib=getResourceLibrary_(),values=lib.sheet.getDataRange().getDisplayValues();
  const resource=values.slice(1).find(row=>String(row[0])===resourceId&&String(row[11])==='Published');
  if(!resource)throw new Error('This resource is no longer available. Please refresh and try again.');
  const studentId=getOrCreateStudent_(name,contact);
  const reports=lib.reports;
  const reportId='RSR-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  reports.appendRow([reportId,new Date(),resourceId,resource[2],resource[4],resource[5],resource[6],resource[7],resource[8],issue,sheetSafe_(clean(data.details,1200)),sheetSafe_(name),sheetSafe_(contact),studentId,'Received']);
  try{MailApp.sendEmail({to:NOTIFY_EMAIL,subject:'Scribhana resource report · '+reportId,body:['A study resource problem was reported on Scribhana.','','Report ID: '+reportId,'Student ID: '+studentId,'Student: '+name,'Contact: '+contact,'Resource: '+resource[2],'Type: '+resource[4],'Department / Course: '+[resource[5],resource[6]].filter(Boolean).join(' · '),'Semester: '+resource[7],'Subject: '+resource[8],'Issue: '+issue,'Details: '+clean(data.details,1200)].join('\n')});}catch(err){}
  const response={ok:true,reportId};rememberSubmissionRequest_(requestId,response);return response;
}

function adminListResourceReports(token) {
  requireAdmin_(token);
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getValues();
  if(values.length<2)return [];
  return values.slice(1).map(row=>({reportId:String(row[0]||''),submittedAt:row[1] instanceof Date?row[1].toISOString():String(row[1]||''),resourceId:String(row[2]||''),title:String(row[3]||''),type:String(row[4]||''),department:String(row[5]||''),course:String(row[6]||''),semester:String(row[7]||''),subject:String(row[8]||''),issue:String(row[9]||''),details:String(row[10]||''),name:String(row[11]||''),contact:String(row[12]||''),studentId:String(row[13]||''),status:String(row[14]||'Received')})).reverse();
}


function adminDeleteResourceReport(token, reportId) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getResourceLibrary_().reports, values=sheet.getDataRange().getDisplayValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(reportId)) { sheet.deleteRow(i+1); return {ok:true}; }
    throw new Error('Resource report not found.');
  } finally { lock.releaseLock(); }
}

function adminUpdateResourceReportStatus(token,reportId,status) {
  requireAdmin_(token);
  if(!['Received','Under Review','Resolved','Rejected'].includes(status))throw new Error('Invalid report status.');
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getDisplayValues();
  for(let i=1;i<values.length;i++)if(String(values[i][0])===String(reportId)){sheet.getRange(i+1,15).setValue(status);return {ok:true};}
  throw new Error('Resource report not found.');
}

function resourceAdminInit(token){
  requireAdmin_(token);
  const r=getResourceLibrary_(),v=r.sheet.getDataRange().getValues();
  return {items:v.length<2?[]:v.slice(1).map(x=>({id:String(x[0]),createdAt:x[1] instanceof Date?x[1].toISOString():String(x[1]||''),title:String(x[2]||''),description:String(x[3]||''),type:String(x[4]||''),department:String(x[5]||''),course:String(x[6]||''),semester:String(x[7]||''),subject:String(x[8]||''),fileName:String(x[9]||''),fileId:String(x[10]||''),status:String(x[11]||'Draft')})).reverse()};
}

function resourceAdminUpload(token,payload){
  requireAdmin_(token);
  if(!payload||!payload.file||!payload.file.data)throw new Error('Choose a file to upload.');
  const title=clean(payload.title,140),description=clean(payload.description,1000);
  if(!title)throw new Error('Enter a resource title.');
  const type=clean(payload.type,50);
  const allowedTypes=['Notes','Study Guide','Syllabus','Reference Material','Other'];
  if(!allowedTypes.includes(type))throw new Error('Choose a resource type.');
  const name=safeFileName_(clean(payload.file.name,100)||'resource',100);
  const ext=name.includes('.')?name.split('.').pop().toLowerCase():'';
  const allowed=['pdf','doc','docx','ppt','pptx','png','jpg','jpeg'];
  if(!allowed.includes(ext))throw new Error('Use PDF, DOC, DOCX, PPT, PPTX, PNG or JPG files.');
  const encoded=String(payload.file.data);
  if(encoded.length>Math.ceil(8*1024*1024*4/3)+8)throw new Error('File must be 8 MB or smaller.');
  const bytes=Utilities.base64Decode(encoded);
  if(!bytes.length||bytes.length>8*1024*1024||!validFileSignature_(bytes,ext))throw new Error('The file content does not match its file type or exceeds 8 MB.');
  const mime={pdf:'application/pdf',doc:'application/msword',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',ppt:'application/vnd.ms-powerpoint',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation',png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg'}[ext];
  const lib=getResourceLibrary_(),file=lib.folder.createFile(Utilities.newBlob(bytes,mime,name));
  file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  const id='RES-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  lib.sheet.appendRow([id,new Date(),title,description,type,clean(payload.department,140),clean(payload.course,140),clean(payload.semester,50),clean(payload.subject,160),file.getName(),file.getId(),'Draft','']);
  return {ok:true,id:id};
}

function resourceAdminSetStatus(token,id,status){
  requireAdmin_(token);
  if(!['Draft','Published','Archived'].includes(status))throw new Error('Invalid resource status.');
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++){
    if(String(v[i][0])===String(id)){
      const file=DriveApp.getFileById(String(v[i][10]));
      if(status==='Published'){
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
        lib.sheet.getRange(i+1,13).setValue(v[i][12]||new Date());
      }else{
        file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
        if(status==='Draft')lib.sheet.getRange(i+1,13).clearContent();
      }
      lib.sheet.getRange(i+1,12).setValue(status);
      return {ok:true};
    }
  }
  throw new Error('Resource not found.');
}

function resourceAdminDelete(token,id){
  requireAdmin_(token);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++)if(String(v[i][0])===String(id)){
    const fileId=String(v[i][10]||'');
    if(fileId)DriveApp.getFileById(fileId).setTrashed(true);
    lib.sheet.deleteRow(i+1);return {ok:true};
  }
  throw new Error('Resource not found.');
}

function publicResourceFeed_(e){
  const callback=String(e.parameter.callback||'');
  if(!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback))return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getDisplayValues(),items=[];
  for(let i=1;i<v.length;i++){
    const x=v[i];if(x[11]!=='Published')continue;
    const fileId=String(x[10]||'');if(!fileId)continue;
    items.push({id:x[0],title:x[2],description:x[3],type:x[4],department:x[5],course:x[6],semester:x[7],subject:x[8],fileName:x[9],previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(fileId)+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(fileId)});
  }
  return ContentService.createTextOutput(callback+'('+JSON.stringify({resources:items})+');').setMimeType(ContentService.MimeType.JAVASCRIPT);
}


function publicPyqFeed_(e) {
  const callback=String(e.parameter.callback || '');
  if (!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback)) {
    return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  }
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), out=[];
  for(let i=1;i<values.length;i++) {
    const row=values[i];
    if(String(row[8])!=='Published') continue;
    out.push({id:String(row[0]),section:String(row[10]||'Major'),nepCategory:String(row[11]||''),program:String(row[12]||''),minorStream:String(row[13]||''),paperCode:String(row[14]||''),title:String(row[15]||''),prerequisite:String(row[16]||''),subjectType:String(row[17]||''),component:String(row[18]||''),maxIA:String(row[19]||''),maxUE:String(row[20]||''),total:String(row[21]||''),credit:String(row[22]||''),session:String(row[23]||''),department:String(row[1]),course:String(row[2]),semester:String(row[3]),subject:String(row[4]),year:String(row[5]),fileName:String(row[6]),previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(String(row[7]))+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(String(row[7]))});
  }
  const catalog=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]).map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  const body=callback+'('+JSON.stringify({papers:out,nepSubjects:catalog})+');';
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JAVASCRIPT);
}
 + rounds + '
function adminSessionVersion_() {
  const props=PropertiesService.getScriptProperties();
  let version=props.getProperty(ADMIN_SESSION_VERSION_PROPERTY_);
  if(!version){version=Utilities.getUuid();props.setProperty(ADMIN_SESSION_VERSION_PROPERTY_,version);}
  return version;
}
function adminPasswordMatches_(password) {
  const props=PropertiesService.getScriptProperties();
  const hash=props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_),salt=props.getProperty(ADMIN_PASSWORD_SALT_PROPERTY_);
  if(hash&&salt)return securityVerifyPassword_(password,salt,hash);
  const legacy=props.getProperty(ADMIN_PASSWORD_PROPERTY);
  if(!legacy||String(password||'')!==legacy)return false;
  const newSalt=Utilities.getUuid()+Utilities.getUuid(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=newSalt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(legacy,newSalt);
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  return true;
}
function adminLogin(password) {
  const props=PropertiesService.getScriptProperties();
  if(!props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_)&&!props.getProperty(ADMIN_PASSWORD_PROPERTY))throw new Error('Admin password is not configured. Set SCRIBHANA_ADMIN_PASSWORD in Apps Script Script properties.');
  const cache=CacheService.getScriptCache(),failureKey='scribhana_admin_login_failures_v2',lock=LockService.getScriptLock();
  lock.waitLock(10000);try{if(Number(cache.get(failureKey)||0)>=10)throw new Error('Too many failed login attempts. Please wait 15 minutes before trying again.');}finally{lock.releaseLock();}
  if(!adminPasswordMatches_(String(password||''))){
    lock.waitLock(10000);try{cache.put(failureKey,String(Number(cache.get(failureKey)||0)+1),900);}finally{lock.releaseLock();}
    throw new Error('Incorrect password.');
  }
  cache.remove(failureKey);
  const token=Utilities.getUuid()+Utilities.getUuid();
  cache.put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);
  return {token:token,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function adminChangePassword(token,currentPassword,newPassword) {
  requireAdmin_(token);
  const next=String(newPassword||'');
  if(next.length<14||next.length>128)throw new Error('Use a new admin password between 14 and 128 characters.');
  if(!adminPasswordMatches_(String(currentPassword||'')))throw new Error('Your current password is incorrect.');
  if(next===String(currentPassword||''))throw new Error('Choose a different password from your current one.');
  const salt=Utilities.getUuid()+Utilities.getUuid(),props=PropertiesService.getScriptProperties(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=salt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(next,salt);values[ADMIN_SESSION_VERSION_PROPERTY_]=Utilities.getUuid();
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  const newToken=Utilities.getUuid()+Utilities.getUuid();
  cacheAdminSession_(newToken);
  return {ok:true,token:newToken,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function cacheAdminSession_(token){CacheService.getScriptCache().put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);}
function adminLogout(token){requireAdmin_(token);CacheService.getScriptCache().remove('scribhana_admin_'+token);return {ok:true};}
function requireAdmin_(token){
  const stored=token?CacheService.getScriptCache().get('scribhana_admin_'+token):null;
  if(!stored||stored!==adminSessionVersion_())throw new Error('Your admin session has expired or been revoked. Please log in again.');
}

function adminListSubmissions(token) {
  requireAdmin_(token);
  const sheet = getSubmissionsSheet_();
  const existing = sheet.getDataRange().getValues();
  for (let i=1;i<existing.length;i++) {
    if (String(existing[i][2] || '') !== 'writer' && !String(existing[i][13] || '').trim() && String(existing[i][3] || '').trim() && String(existing[i][4] || '').trim()) {
      const sid = getOrCreateStudent_(String(existing[i][3]),String(existing[i][4]));
      sheet.getRange(i+1,14).setValue(sid);
    }
  }
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id: String(row[0]),
    submittedAt: row[1] instanceof Date ? row[1].toISOString() : String(row[1]),
    type: String(row[2] || ''),
    name: String(row[3] || ''),
    contact: String(row[4] || ''),
    college: String(row[5] || ''),
    location: String(row[16] || ''),
    workType: String(row[6] || ''),
    subject: String(row[7] || ''),
    deadline: String(row[8] || ''),
    details: String(row[9] || ''),
    fileName: String(row[10] || ''),
    fileUrl: String(row[11] || ''),
    status: String(row[12] || 'Pending'),
    studentId: String(row[13] || '')
  })).reverse();
}


function getStudentDirectorySheet_() {
  getSubmissionsSheet_();
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(SHEET_PROPERTY));
  let sheet = ss.getSheetByName('Students');
  if (!sheet) sheet = ss.insertSheet('Students');
  if (!sheet.getLastRow()) {
    sheet.appendRow(['Scribhana Student ID','Created At','Name','Contact','Normalised Contact']);
    sheet.setFrozenRows(1);
    sheet.getRange(1,1,1,5).setFontWeight('bold');
  }
  return sheet;
}

function normaliseStudentContact_(contact) {
  return String(contact || '').replace(/\s+/g,'').toLowerCase();
}

function getOrCreateStudent_(name, contact) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getStudentDirectorySheet_();
    const key = normaliseStudentContact_(contact);
    const rows = sheet.getDataRange().getDisplayValues();
    for (let i=1;i<rows.length;i++) {
      if (rows[i][4] === key) {
          return rows[i][0];
      }
    }
    const id = 'SCR-' + Utilities.getUuid().replace(/-/g,'').slice(0,8).toUpperCase();
    sheet.appendRow([id,new Date(),sheetSafe_(name),sheetSafe_(contact),key]);
    return id;
  } finally {
    lock.releaseLock();
  }
}

function adminSearchStudents(token, query, offset, contactType, sort) {
  requireAdmin_(token);
  const q = String(query || '').trim().toLowerCase();
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues().slice(1);
  const matches = rows.filter(r => {
    const contact = String(r[3] || '');
    const kind = contact.includes('@') ? 'email' : 'phone';
    return (!q || [r[0],r[2],r[3]].some(v => String(v).toLowerCase().includes(q))) &&
      (!contactType || contactType === 'all' || kind === contactType);
  });
  if (sort === 'name') matches.sort((a,b) => String(a[2]).localeCompare(String(b[2])));
  else matches.reverse();
  const start = Math.max(0, Math.floor(Number(offset) || 0));
  return matches.slice(start,start+30).map(r => ({studentId:r[0],createdAt:r[1],name:r[2],contact:r[3]}));
}

function adminGetStudentProfile(token, studentId) {
  requireAdmin_(token);
  const id = String(studentId || '').trim().toUpperCase();
  if (!/^SCR-[A-F0-9]{8}$/.test(id)) throw new Error('Enter a valid Scribhana Student ID.');
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues();
  const found = rows.slice(1).find(r => r[0] === id);
  if (!found) throw new Error('Student not found.');
  const submissions = adminListSubmissions(token).filter(r => r.studentId === id);
  const reports = adminListPdfReports(token).filter(r => r.studentId === id);
  return {studentId:id,createdAt:found[1],name:found[2],contact:found[3],submissions:submissions,reports:reports};
}


function adminDeleteSubmission(token, id) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getSubmissionsSheet_(), values=sheet.getDataRange().getValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
      const fileUrl=String(values[i][11]||'');
      if(fileUrl) { const match=fileUrl.match(/[-\w]{25,}/); if(match) DriveApp.getFileById(match[0]).setTrashed(true); }
      sheet.deleteRow(i+1); return {ok:true};
    }
    throw new Error('Submission not found.');
  } finally { lock.releaseLock(); }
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
        const match = fileUrl.match(/[-\w]{25,}/);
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


function validateDeadline_(value) {
  const deadline = String(value || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(deadline)) throw new Error('Choose a valid deadline.');
  const parts = deadline.split('-').map(Number);
  const chosen = new Date(parts[0], parts[1] - 1, parts[2]);
  if (chosen.getFullYear() !== parts[0] || chosen.getMonth() !== parts[1] - 1 || chosen.getDate() !== parts[2]) {
    throw new Error('Choose a valid deadline.');
  }
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const latest = new Date(today);
  latest.setFullYear(latest.getFullYear() + 1);
  if (chosen < today || chosen > latest) throw new Error('Deadline must be between today and one year from today.');
  return deadline;
}

function enforceSubmissionRateLimit_(contact) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(contact).toLowerCase());
  const key = 'scribhana_rate_' + Utilities.base64EncodeWebSafe(digest).slice(0, 32);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache();
    const count = Number(cache.get(key) || 0);
    if (count >= 5) throw new Error('Too many submissions from these contact details. Please try again later.');
    cache.put(key, String(count + 1), 600);
  } finally {
    lock.releaseLock();
  }
}

// Inspect Office Open XML ZIP metadata without decompressing its contents.
// This avoids ZIP-bomb style expansion during upload validation.
function safeOfficeZipContains_(bytes, requiredPart) {
  const b = bytes.map(value => value & 255);
  const read16 = offset => b[offset] | (b[offset + 1] << 8);
  const read32 = offset => (b[offset] | (b[offset + 1] << 8) |
    (b[offset + 2] << 16) | (b[offset + 3] << 24)) >>> 0;
  const min = Math.max(0, b.length - 65557);
  let end = -1;
  for (let i = b.length - 22; i >= min; i--) {
    if (read32(i) === 0x06054b50) { end = i; break; }
  }
  if (end < 0 || end + 22 > b.length) return false;

  // Reject multi-disk and ZIP64 archives; only ordinary ZIP files are accepted.
  if (read16(end + 4) !== 0 || read16(end + 6) !== 0 ||
      read16(end + 8) !== read16(end + 10) ||
      read16(end + 10) === 0 || read16(end + 10) > 500) return false;
  const commentLength = read16(end + 20);
  if (end + 22 + commentLength !== b.length) return false;

  const entryCount = read16(end + 10);
  const directorySize = read32(end + 12);
  const directoryOffset = read32(end + 16);
  if (directorySize === 0xffffffff || directoryOffset === 0xffffffff ||
      directoryOffset + directorySize > end || directorySize > 2 * 1024 * 1024) return false;

  let cursor = directoryOffset;
  const directoryEnd = directoryOffset + directorySize;
  let totalExpanded = 0;
  let foundRequiredPart = false;
  let foundContentTypes = false;

  for (let i = 0; i < entryCount; i++) {
    if (cursor + 46 > directoryEnd || read32(cursor) !== 0x02014b50) return false;
    const flags = read16(cursor + 8);
    const method = read16(cursor + 10);
    const compressedSize = read32(cursor + 20);
    const expandedSize = read32(cursor + 24);
    const nameLength = read16(cursor + 28);
    const extraLength = read16(cursor + 30);
    const entryCommentLength = read16(cursor + 32);
    const diskStart = read16(cursor + 34);
    const next = cursor + 46 + nameLength + extraLength + entryCommentLength;

    if (next > directoryEnd || diskStart !== 0 ||
        (flags & 1) !== 0 || (method !== 0 && method !== 8) ||
        compressedSize === 0xffffffff || expandedSize === 0xffffffff ||
        expandedSize > 25 * 1024 * 1024) return false;

    const nameBytes = b.slice(cursor + 46, cursor + 46 + nameLength);
    const name = Utilities.newBlob(nameBytes).getDataAsString('UTF-8');
    if (!name || name.charAt(0) === '/' || name.indexOf('\\') >= 0 ||
        name.split('/').some(part => part === '..')) return false;

    totalExpanded += expandedSize;
    if (totalExpanded > 50 * 1024 * 1024) return false;
    if (name === requiredPart) foundRequiredPart = true;
    if (name === '[Content_Types].xml') foundContentTypes = true;
    if (/vbaProject\.bin$/i.test(name)) return false;
    cursor = next;
  }

  return cursor === directoryEnd && foundRequiredPart && foundContentTypes;
}

function validFileSignature_(bytes, ext) {
  const b = bytes.map(value => value & 255);
  const starts = values => values.every((value, index) => b[index] === value);
  if (ext === 'pdf') return starts([37,80,68,70,45]);
  if (ext === 'png') return starts([137,80,78,71,13,10,26,10]);
  if (ext === 'jpg' || ext === 'jpeg') return starts([255,216,255]);
  if (ext === 'webp') return b.length >= 12 && starts([82,73,70,70]) && b.slice(8,12).join(',') === '87,69,66,80';
  if (ext === 'doc') return starts([208,207,17,224,161,177,26,225]);
  if (ext === 'docx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'word/document.xml');
  if (ext === 'pptx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'ppt/presentation.xml');
  if (ext === 'ppt') return starts([208,207,17,224,161,177,26,225]);
  return false;
}

function safeFileName_(name, maxLength) {
  return Array.from(String(name)).map(ch => {
    const n = ch.charCodeAt(0);
    return ch === '/' || ch === String.fromCharCode(92) || n < 32 ? '_' : ch;
  }).join('').slice(0, Number(maxLength) || 180);
}

function sheetSafe_(value) {
  const text = String(value == null ? '' : value);
  const first = text.trimStart().charAt(0);
  return '=+-@'.includes(first) ? "'" + text : text;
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

// Private maintenance helper: the trailing underscore stops web visitors calling it.
function secureExistingSubmissionFiles_() {
  const sheet = getSubmissionsSheet_();
  const values = sheet.getDataRange().getValues();
  let secured = 0;
  for (let i = 1; i < values.length; i++) {
    const fileUrl = String(values[i][11] || '');
    if (!fileUrl) continue;
    const match = fileUrl.match(/[-\w]{25,}/);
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


// PYQ library: all draft files and folders stay private. Only individually
// published PDFs receive link-view access.
function getPyqResources_() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty('SCRIBHANA_PYQ_FOLDER_ID');
  let folder;
  if (folderId) {
    try { folder = DriveApp.getFolderById(folderId); } catch (err) { folder = null; }
  }
  if (!folder) {
    folder = DriveApp.createFolder(PYQ_FOLDER_NAME);
    props.setProperty('SCRIBHANA_PYQ_FOLDER_ID', folder.getId());
  }
  folder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  let sheetId = props.getProperty(PYQ_SHEET_PROPERTY);
  let ss;
  if (sheetId) {
    try { ss = SpreadsheetApp.openById(sheetId); } catch (err) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('Scribhana PYQ Library');
    props.setProperty(PYQ_SHEET_PROPERTY, ss.getId());
  }
  let papers = ss.getSheetByName('Papers');
  if (!papers) papers = ss.insertSheet('Papers');
  if (!papers.getLastRow()) {
    papers.appendRow(['ID','Department','Course','Semester','Subject','Exam Year','File Name','Drive File ID','Status','Uploaded At']);
    papers.setFrozenRows(1);
  }
  let nep = ss.getSheetByName('NEP Subjects');
  if (!nep) nep = ss.insertSheet('NEP Subjects');
  if (!nep.getLastRow()) {
    nep.appendRow(['Catalogue ID','Session','Category','Program / Department','Minor Stream','Semester','Paper Code','Title','Prerequisite','Subject Type','Component','Max IA','Max UE','Total','Credit']);
    nep.setFrozenRows(1);
  }
  let reports = ss.getSheetByName('PDF Reports');
  if (!reports) reports = ss.insertSheet('PDF Reports');
  if (!reports.getLastRow()) {
    reports.appendRow(['Report ID','Submitted At','Paper ID','Section','Department / Programme','Course','Semester','Subject','Exam Year','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);
    reports.setFrozenRows(1);
    reports.getRange(1,1,1,15).setFontWeight('bold');
  }
  let categories = ss.getSheetByName('Categories');
  if (!categories) categories = ss.insertSheet('Categories');
  if (!categories.getLastRow()) {
    categories.appendRow(['Type','Value']);
    categories.setFrozenRows(1);
  }
  return {folder:folder,ss:ss,papers:papers,categories:categories,nep:nep,reports:reports};
}

function pyqAdminInit(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.categories.getDataRange().getDisplayValues().slice(1);
  const categories = {};
  values.forEach(row => {
    const type = String(row[0] || '');
    const value = String(row[1] || '').trim();
    if (type && value) (categories[type] || (categories[type] = [])).push(value);
  });
  const nr=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]);
  const nepSubjects=nr.map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  return {categories:categories,items:pyqAdminList(token),nepSubjects:nepSubjects};
}

function pyqAdminSeedCategories(token, entries) {
  requireAdmin_(token);
  if (!Array.isArray(entries)) throw new Error('Invalid category list.');
  const allowed = ['Department','Course','Semester','Subject'];
  const sheet = getPyqResources_().categories;
  const existing = sheet.getDataRange().getDisplayValues().slice(1);
  const seen = new Set(existing.map(r => String(r[0])+'|'+String(r[1]).toLowerCase()));
  const additions = [];
  entries.forEach(item => {
    const type = String(item && item.type || '').trim();
    const value = clean(item && item.value, 180);
    if (!allowed.includes(type) || !value) return;
    const key = type+'|'+value.toLowerCase();
    if (!seen.has(key)) { seen.add(key); additions.push([type,value]); }
  });
  if (additions.length) sheet.getRange(sheet.getLastRow()+1,1,additions.length,2).setValues(additions);
  return {added:additions.length};
}

function pyqAdminList(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.papers.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id:String(row[0]),department:String(row[1]),course:String(row[2]),
    semester:String(row[3]),subject:String(row[4]),year:String(row[5]),
    fileName:String(row[6]),fileId:String(row[7]),status:String(row[8] || 'Draft'),
    uploadedAt:row[9] instanceof Date ? row[9].toISOString() : String(row[9] || ''),
    section:String(row[10] || 'Major'),nepCategory:String(row[11] || ''),program:String(row[12] || ''),
    minorStream:String(row[13] || ''),paperCode:String(row[14] || ''),title:String(row[15] || '')
  })).reverse();
}

function pyqAdminAddCategory(token, type, value) {
  requireAdmin_(token);
  const allowed = ['Department','Course','Semester','Subject'];
  type = String(type || '').trim();
  value = clean(value, 160);
  if (!allowed.includes(type) || !value) throw new Error('Choose a category type and enter a value.');
  const sheet = getPyqResources_().categories;
  const rows = sheet.getDataRange().getDisplayValues();
  if (rows.slice(1).some(r => r[0] === type && r[1].toLowerCase() === value.toLowerCase())) throw new Error('That category already exists.');
  sheet.appendRow([type,value]);
  return {ok:true};
}

function pyqAdminUpload(token, payload) {
  requireAdmin_(token);
  if (!payload || !Array.isArray(payload.files) || !payload.files.length) throw new Error('Choose at least one PDF.');
  const meta=payload.metadata||{}, section=meta.section==='NEP'?'NEP':'Major';
  const year=clean(meta.year,12);
  if (!/^\d{4}$/.test(year)) throw new Error('Enter a four-digit examination year.');
  const r=getPyqResources_(), lock=LockService.getScriptLock(), created=[];
  let details;
  if(section==='NEP'){
    const rows=r.nep.getDataRange().getDisplayValues();
    const found=rows.slice(1).find(x=>String(x[0])===String(meta.nepId||''));
    if(!found) throw new Error('Choose a subject from the imported NEP catalogue.');
    details={department:found[3],course:'NEP',semester:'Semester '+found[5],subject:found[7],category:found[2],program:found[3],stream:found[4],code:found[6],title:found[7],prerequisite:found[8],subjectType:found[9],component:found[10],maxIA:found[11],maxUE:found[12],total:found[13],credit:found[14],session:found[1]};
  } else {
    details={department:clean(meta.department,160),course:clean(meta.course,180),semester:clean(meta.semester,80),subject:''};
    if(!details.department||!details.course||!details.semester) throw new Error('Choose a department, course and semester.');
  }
  lock.waitLock(20000);
  try {
    payload.files.forEach(item=>{
      const name=safeFileName_(clean(item.name,180)||'question-paper.pdf');
      if(!/\.pdf$/i.test(name)) throw new Error('Only PDF files are accepted: '+name);
      const encoded=String(item.data||'');
      if(!encoded||encoded.length>Math.ceil(PYQ_MAX_FILE_BYTES*4/3)+8) throw new Error(name+' exceeds the 8 MB limit.');
      const bytes=Utilities.base64Decode(encoded);
      if(!bytes.length||bytes.length>PYQ_MAX_FILE_BYTES||!validFileSignature_(bytes,'pdf')) throw new Error(name+' is not a valid PDF or exceeds 8 MB.');
      const file=r.folder.createFile(Utilities.newBlob(bytes,'application/pdf',name));lockDownFile_(file);
      const id=Utilities.getUuid();
      const row=[id,details.department,details.course,details.semester,details.subject,year,name,file.getId(),'Draft',new Date(),section,details.category||'',details.program||'',details.stream||'',details.code||'',details.title||'',details.prerequisite||'',details.subjectType||'',details.component||'',details.maxIA||'',details.maxUE||'',details.total||'',details.credit||'',details.session||''];
      r.papers.getRange(r.papers.getLastRow()+1,1,1,row.length).setValues([row]);
      created.push({id:id,name:name});
    });
  } finally { lock.releaseLock(); }
  return {ok:true,created:created};
}

// Imports Jamia's live NEP catalogue into the private library for searchable upload metadata.
function pyqAdminImportNepCatalogue(token) {
  requireAdmin_(token);
  const r=getPyqResources_(), types=['Minor','MDC','AEC','SEC','VAC'], session='2026-27';
  const existing=r.nep.getDataRange().getDisplayValues();
  const seen=new Set(existing.slice(1).map(x=>[x[2],x[3],x[5],x[6],x[7]].join('|').toLowerCase()));
  const additions=[];
  types.forEach(type=>{
    const response=UrlFetchApp.fetch('https://jmicoe.in/NEP.aspx?type='+type,{muteHttpExceptions:true,followRedirects:true});
    if(response.getResponseCode()!==200) throw new Error('Jamia catalogue could not be fetched for '+type+'.');
    const html=response.getContentText();
    const table=(html.match(/<table[\s\S]*?<\/table>/ig)||[]).find(t=>/Program\s*\/\s*Deptt/i.test(t)&&/Prerequisite/i.test(t));
    if(!table) throw new Error('Could not read the '+type+' subject table from Jamia. No data was imported for this category.');
    const rows=table.match(/<tr\b[\s\S]*?<\/tr>/ig)||[];
    rows.forEach(tr=>{
      const cells=(tr.match(/<t[dh]\b[\s\S]*?<\/t[dh]>/ig)||[]).map(cell=>htmlCellText_(cell));
      if(!cells.length||!/^\d+$/.test(cells[0])) return;
      const minor=type==='Minor', offset=minor?1:0;
      const program=cells[1]||'', stream=minor?(cells[2]||''):'', base=minor?3:2;
      const sem=cells[base]||'', code=cells[base+1]||'', title=cells[base+2]||'';
      const prerequisite=cells[base+3]||'', subjectType=cells[base+4]||'', component=cells[base+5]||'';
      const maxIA=cells[base+6]||'', maxUE=cells[base+7]||'', total=cells[base+8]||'', credit=cells[base+9]||'';
      if(!program||!title||!sem) return;
      const key=[type,program,sem,code,title].join('|').toLowerCase();
      if(seen.has(key)) return; seen.add(key);
      additions.push([Utilities.getUuid(),session,type,program,stream,sem,code,title,prerequisite,subjectType,component,maxIA,maxUE,total,credit]);
    });
  });
  if(additions.length) r.nep.getRange(r.nep.getLastRow()+1,1,additions.length,15).setValues(additions);
  return {ok:true,added:additions.length,total:r.nep.getLastRow()-1};
}

function htmlCellText_(html) {
  return String(html||'').replace(/<br\s*\/?\s*>/gi,' ').replace(/<[^>]*>/g,' ')
    .replace(/&nbsp;/gi,' ').replace(/&amp;/gi,'&').replace(/&quot;/gi,'"').replace(/&#39;/gi,"'")
    .replace(/&lt;/gi,'<').replace(/&gt;/gi,'>').replace(/&#(\d+);/g,(m,n)=>String.fromCharCode(Number(n)))
    .replace(/\s+/g,' ').trim();
}

function pyqAdminPublish(token, ids) {
  requireAdmin_(token);
  if (!Array.isArray(ids) || !ids.length) throw new Error('Select at least one draft paper.');
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), selected=new Set(ids.map(String));
  let count=0;
  for (let i=1;i<values.length;i++) {
    if (!selected.has(String(values[i][0]))) continue;
    const fileId=String(values[i][7] || '');
    const file=DriveApp.getFileById(fileId);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
    file.setShareableByEditors(false);
    r.papers.getRange(i+1,9).setValue('Published');
    count++;
  }
  return {ok:true,count:count};
}

function pyqAdminDelete(token, id) {
  requireAdmin_(token);
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues();
  for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
    const fileId=String(values[i][7] || '');
    if(fileId) DriveApp.getFileById(fileId).setTrashed(true);
    r.papers.deleteRow(i+1);
    return {ok:true};
  }
  throw new Error('Paper not found.');
}


function getResourceLibrary_() {
  const r=getPyqResources_();
  let sheet=r.ss.getSheetByName('Resources');
  if(!sheet){
    sheet=r.ss.insertSheet('Resources');
    sheet.appendRow(['Resource ID','Created At','Title','Description','Resource Type','Department','Course','Semester','Subject','File Name','Drive File ID','Status','Published At']);
    sheet.setFrozenRows(1);sheet.getRange(1,1,1,13).setFontWeight('bold');
  }
  let folder;
  const props=PropertiesService.getScriptProperties();
  const id=props.getProperty('SCRIBHANA_RESOURCES_FOLDER_ID');
  if(id){try{folder=DriveApp.getFolderById(id);}catch(e){}}
  if(!folder){folder=DriveApp.createFolder('Scribhana Study Resources');props.setProperty('SCRIBHANA_RESOURCES_FOLDER_ID',folder.getId());}
  folder.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  let reports=r.ss.getSheetByName('Resource Reports');
  if(!reports){reports=r.ss.insertSheet('Resource Reports');reports.appendRow(['Report ID','Submitted At','Resource ID','Resource Title','Resource Type','Department','Course','Semester','Subject','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);reports.setFrozenRows(1);reports.getRange(1,1,1,15).setFontWeight('bold');}
  return {sheet:sheet,folder:folder,reports:reports};
}


function saveResourceReport_(data) {
  enforceGlobalPublicRateLimit_();
  if (!data || typeof data !== 'object') throw new Error('Invalid report.');
  const requestId=String(data.requestId||'').trim();
  if(!/^[A-Za-z0-9_-]{12,100}$/.test(requestId))throw new Error('Invalid report request. Please refresh and try again.');
  const previous=claimSubmissionRequest_(requestId);if(previous)return previous;
  const name=String(data.name||'').trim();
  if(!/^[A-Za-z ]{1,50}$/.test(name))throw new Error('Enter your name using English letters and spaces (maximum 50 characters).');
  let contact=clean(data.contact,254);
  if(/^\d{10}$/.test(contact))contact='+91'+contact;
  else if(!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(contact))throw new Error('Enter a valid 10-digit Indian phone number or a valid email address.');
  const issues=['Incorrect or misleading content','Unreadable or damaged file','Wrong subject, course or semester','Duplicate resource','Other'];
  const issue=String(data.issue||'').trim();if(!issues.includes(issue))throw new Error('Choose the problem you noticed.');
  const resourceId=String(data.resourceId||'').trim();if(!resourceId)throw new Error('The resource could not be identified.');
  enforceSubmissionRateLimit_(contact);
  const lib=getResourceLibrary_(),values=lib.sheet.getDataRange().getDisplayValues();
  const resource=values.slice(1).find(row=>String(row[0])===resourceId&&String(row[11])==='Published');
  if(!resource)throw new Error('This resource is no longer available. Please refresh and try again.');
  const studentId=getOrCreateStudent_(name,contact);
  const reports=lib.reports;
  const reportId='RSR-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  reports.appendRow([reportId,new Date(),resourceId,resource[2],resource[4],resource[5],resource[6],resource[7],resource[8],issue,sheetSafe_(clean(data.details,1200)),sheetSafe_(name),sheetSafe_(contact),studentId,'Received']);
  try{MailApp.sendEmail({to:NOTIFY_EMAIL,subject:'Scribhana resource report · '+reportId,body:['A study resource problem was reported on Scribhana.','','Report ID: '+reportId,'Student ID: '+studentId,'Student: '+name,'Contact: '+contact,'Resource: '+resource[2],'Type: '+resource[4],'Department / Course: '+[resource[5],resource[6]].filter(Boolean).join(' · '),'Semester: '+resource[7],'Subject: '+resource[8],'Issue: '+issue,'Details: '+clean(data.details,1200)].join('\n')});}catch(err){}
  const response={ok:true,reportId};rememberSubmissionRequest_(requestId,response);return response;
}

function adminListResourceReports(token) {
  requireAdmin_(token);
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getValues();
  if(values.length<2)return [];
  return values.slice(1).map(row=>({reportId:String(row[0]||''),submittedAt:row[1] instanceof Date?row[1].toISOString():String(row[1]||''),resourceId:String(row[2]||''),title:String(row[3]||''),type:String(row[4]||''),department:String(row[5]||''),course:String(row[6]||''),semester:String(row[7]||''),subject:String(row[8]||''),issue:String(row[9]||''),details:String(row[10]||''),name:String(row[11]||''),contact:String(row[12]||''),studentId:String(row[13]||''),status:String(row[14]||'Received')})).reverse();
}


function adminDeleteResourceReport(token, reportId) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getResourceLibrary_().reports, values=sheet.getDataRange().getDisplayValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(reportId)) { sheet.deleteRow(i+1); return {ok:true}; }
    throw new Error('Resource report not found.');
  } finally { lock.releaseLock(); }
}

function adminUpdateResourceReportStatus(token,reportId,status) {
  requireAdmin_(token);
  if(!['Received','Under Review','Resolved','Rejected'].includes(status))throw new Error('Invalid report status.');
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getDisplayValues();
  for(let i=1;i<values.length;i++)if(String(values[i][0])===String(reportId)){sheet.getRange(i+1,15).setValue(status);return {ok:true};}
  throw new Error('Resource report not found.');
}

function resourceAdminInit(token){
  requireAdmin_(token);
  const r=getResourceLibrary_(),v=r.sheet.getDataRange().getValues();
  return {items:v.length<2?[]:v.slice(1).map(x=>({id:String(x[0]),createdAt:x[1] instanceof Date?x[1].toISOString():String(x[1]||''),title:String(x[2]||''),description:String(x[3]||''),type:String(x[4]||''),department:String(x[5]||''),course:String(x[6]||''),semester:String(x[7]||''),subject:String(x[8]||''),fileName:String(x[9]||''),fileId:String(x[10]||''),status:String(x[11]||'Draft')})).reverse()};
}

function resourceAdminUpload(token,payload){
  requireAdmin_(token);
  if(!payload||!payload.file||!payload.file.data)throw new Error('Choose a file to upload.');
  const title=clean(payload.title,140),description=clean(payload.description,1000);
  if(!title)throw new Error('Enter a resource title.');
  const type=clean(payload.type,50);
  const allowedTypes=['Notes','Study Guide','Syllabus','Reference Material','Other'];
  if(!allowedTypes.includes(type))throw new Error('Choose a resource type.');
  const name=safeFileName_(clean(payload.file.name,100)||'resource',100);
  const ext=name.includes('.')?name.split('.').pop().toLowerCase():'';
  const allowed=['pdf','doc','docx','ppt','pptx','png','jpg','jpeg'];
  if(!allowed.includes(ext))throw new Error('Use PDF, DOC, DOCX, PPT, PPTX, PNG or JPG files.');
  const encoded=String(payload.file.data);
  if(encoded.length>Math.ceil(8*1024*1024*4/3)+8)throw new Error('File must be 8 MB or smaller.');
  const bytes=Utilities.base64Decode(encoded);
  if(!bytes.length||bytes.length>8*1024*1024||!validFileSignature_(bytes,ext))throw new Error('The file content does not match its file type or exceeds 8 MB.');
  const mime={pdf:'application/pdf',doc:'application/msword',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',ppt:'application/vnd.ms-powerpoint',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation',png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg'}[ext];
  const lib=getResourceLibrary_(),file=lib.folder.createFile(Utilities.newBlob(bytes,mime,name));
  file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  const id='RES-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  lib.sheet.appendRow([id,new Date(),title,description,type,clean(payload.department,140),clean(payload.course,140),clean(payload.semester,50),clean(payload.subject,160),file.getName(),file.getId(),'Draft','']);
  return {ok:true,id:id};
}

function resourceAdminSetStatus(token,id,status){
  requireAdmin_(token);
  if(!['Draft','Published','Archived'].includes(status))throw new Error('Invalid resource status.');
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++){
    if(String(v[i][0])===String(id)){
      const file=DriveApp.getFileById(String(v[i][10]));
      if(status==='Published'){
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
        lib.sheet.getRange(i+1,13).setValue(v[i][12]||new Date());
      }else{
        file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
        if(status==='Draft')lib.sheet.getRange(i+1,13).clearContent();
      }
      lib.sheet.getRange(i+1,12).setValue(status);
      return {ok:true};
    }
  }
  throw new Error('Resource not found.');
}

function resourceAdminDelete(token,id){
  requireAdmin_(token);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++)if(String(v[i][0])===String(id)){
    const fileId=String(v[i][10]||'');
    if(fileId)DriveApp.getFileById(fileId).setTrashed(true);
    lib.sheet.deleteRow(i+1);return {ok:true};
  }
  throw new Error('Resource not found.');
}

function publicResourceFeed_(e){
  const callback=String(e.parameter.callback||'');
  if(!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback))return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getDisplayValues(),items=[];
  for(let i=1;i<v.length;i++){
    const x=v[i];if(x[11]!=='Published')continue;
    const fileId=String(x[10]||'');if(!fileId)continue;
    items.push({id:x[0],title:x[2],description:x[3],type:x[4],department:x[5],course:x[6],semester:x[7],subject:x[8],fileName:x[9],previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(fileId)+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(fileId)});
  }
  return ContentService.createTextOutput(callback+'('+JSON.stringify({resources:items})+');').setMimeType(ContentService.MimeType.JAVASCRIPT);
}


function publicPyqFeed_(e) {
  const callback=String(e.parameter.callback || '');
  if (!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback)) {
    return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  }
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), out=[];
  for(let i=1;i<values.length;i++) {
    const row=values[i];
    if(String(row[8])!=='Published') continue;
    out.push({id:String(row[0]),section:String(row[10]||'Major'),nepCategory:String(row[11]||''),program:String(row[12]||''),minorStream:String(row[13]||''),paperCode:String(row[14]||''),title:String(row[15]||''),prerequisite:String(row[16]||''),subjectType:String(row[17]||''),component:String(row[18]||''),maxIA:String(row[19]||''),maxUE:String(row[20]||''),total:String(row[21]||''),credit:String(row[22]||''),session:String(row[23]||''),department:String(row[1]),course:String(row[2]),semester:String(row[3]),subject:String(row[4]),year:String(row[5]),fileName:String(row[6]),previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(String(row[7]))+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(String(row[7]))});
  }
  const catalog=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]).map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  const body=callback+'('+JSON.stringify({papers:out,nepSubjects:catalog})+');';
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JAVASCRIPT);
}
 + Utilities.base64Encode(derived);
}
function securityVerifyPassword_(password,salt,storedHash) {
  const parts=String(storedHash||'').split('
function adminSessionVersion_() {
  const props=PropertiesService.getScriptProperties();
  let version=props.getProperty(ADMIN_SESSION_VERSION_PROPERTY_);
  if(!version){version=Utilities.getUuid();props.setProperty(ADMIN_SESSION_VERSION_PROPERTY_,version);}
  return version;
}
function adminPasswordMatches_(password) {
  const props=PropertiesService.getScriptProperties();
  const hash=props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_),salt=props.getProperty(ADMIN_PASSWORD_SALT_PROPERTY_);
  if(hash&&salt)return securityVerifyPassword_(password,salt,hash);
  const legacy=props.getProperty(ADMIN_PASSWORD_PROPERTY);
  if(!legacy||String(password||'')!==legacy)return false;
  const newSalt=Utilities.getUuid()+Utilities.getUuid(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=newSalt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(legacy,newSalt);
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  return true;
}
function adminLogin(password) {
  const props=PropertiesService.getScriptProperties();
  if(!props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_)&&!props.getProperty(ADMIN_PASSWORD_PROPERTY))throw new Error('Admin password is not configured. Set SCRIBHANA_ADMIN_PASSWORD in Apps Script Script properties.');
  const cache=CacheService.getScriptCache(),failureKey='scribhana_admin_login_failures_v2',lock=LockService.getScriptLock();
  lock.waitLock(10000);try{if(Number(cache.get(failureKey)||0)>=10)throw new Error('Too many failed login attempts. Please wait 15 minutes before trying again.');}finally{lock.releaseLock();}
  if(!adminPasswordMatches_(String(password||''))){
    lock.waitLock(10000);try{cache.put(failureKey,String(Number(cache.get(failureKey)||0)+1),900);}finally{lock.releaseLock();}
    throw new Error('Incorrect password.');
  }
  cache.remove(failureKey);
  const token=Utilities.getUuid()+Utilities.getUuid();
  cache.put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);
  return {token:token,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function adminChangePassword(token,currentPassword,newPassword) {
  requireAdmin_(token);
  const next=String(newPassword||'');
  if(next.length<14||next.length>128)throw new Error('Use a new admin password between 14 and 128 characters.');
  if(!adminPasswordMatches_(String(currentPassword||'')))throw new Error('Your current password is incorrect.');
  if(next===String(currentPassword||''))throw new Error('Choose a different password from your current one.');
  const salt=Utilities.getUuid()+Utilities.getUuid(),props=PropertiesService.getScriptProperties(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=salt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(next,salt);values[ADMIN_SESSION_VERSION_PROPERTY_]=Utilities.getUuid();
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  const newToken=Utilities.getUuid()+Utilities.getUuid();
  cacheAdminSession_(newToken);
  return {ok:true,token:newToken,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function cacheAdminSession_(token){CacheService.getScriptCache().put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);}
function adminLogout(token){requireAdmin_(token);CacheService.getScriptCache().remove('scribhana_admin_'+token);return {ok:true};}
function requireAdmin_(token){
  const stored=token?CacheService.getScriptCache().get('scribhana_admin_'+token):null;
  if(!stored||stored!==adminSessionVersion_())throw new Error('Your admin session has expired or been revoked. Please log in again.');
}

function adminListSubmissions(token) {
  requireAdmin_(token);
  const sheet = getSubmissionsSheet_();
  const existing = sheet.getDataRange().getValues();
  for (let i=1;i<existing.length;i++) {
    if (String(existing[i][2] || '') !== 'writer' && !String(existing[i][13] || '').trim() && String(existing[i][3] || '').trim() && String(existing[i][4] || '').trim()) {
      const sid = getOrCreateStudent_(String(existing[i][3]),String(existing[i][4]));
      sheet.getRange(i+1,14).setValue(sid);
    }
  }
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id: String(row[0]),
    submittedAt: row[1] instanceof Date ? row[1].toISOString() : String(row[1]),
    type: String(row[2] || ''),
    name: String(row[3] || ''),
    contact: String(row[4] || ''),
    college: String(row[5] || ''),
    location: String(row[16] || ''),
    workType: String(row[6] || ''),
    subject: String(row[7] || ''),
    deadline: String(row[8] || ''),
    details: String(row[9] || ''),
    fileName: String(row[10] || ''),
    fileUrl: String(row[11] || ''),
    status: String(row[12] || 'Pending'),
    studentId: String(row[13] || '')
  })).reverse();
}


function getStudentDirectorySheet_() {
  getSubmissionsSheet_();
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(SHEET_PROPERTY));
  let sheet = ss.getSheetByName('Students');
  if (!sheet) sheet = ss.insertSheet('Students');
  if (!sheet.getLastRow()) {
    sheet.appendRow(['Scribhana Student ID','Created At','Name','Contact','Normalised Contact']);
    sheet.setFrozenRows(1);
    sheet.getRange(1,1,1,5).setFontWeight('bold');
  }
  return sheet;
}

function normaliseStudentContact_(contact) {
  return String(contact || '').replace(/\s+/g,'').toLowerCase();
}

function getOrCreateStudent_(name, contact) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getStudentDirectorySheet_();
    const key = normaliseStudentContact_(contact);
    const rows = sheet.getDataRange().getDisplayValues();
    for (let i=1;i<rows.length;i++) {
      if (rows[i][4] === key) {
          return rows[i][0];
      }
    }
    const id = 'SCR-' + Utilities.getUuid().replace(/-/g,'').slice(0,8).toUpperCase();
    sheet.appendRow([id,new Date(),sheetSafe_(name),sheetSafe_(contact),key]);
    return id;
  } finally {
    lock.releaseLock();
  }
}

function adminSearchStudents(token, query, offset, contactType, sort) {
  requireAdmin_(token);
  const q = String(query || '').trim().toLowerCase();
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues().slice(1);
  const matches = rows.filter(r => {
    const contact = String(r[3] || '');
    const kind = contact.includes('@') ? 'email' : 'phone';
    return (!q || [r[0],r[2],r[3]].some(v => String(v).toLowerCase().includes(q))) &&
      (!contactType || contactType === 'all' || kind === contactType);
  });
  if (sort === 'name') matches.sort((a,b) => String(a[2]).localeCompare(String(b[2])));
  else matches.reverse();
  const start = Math.max(0, Math.floor(Number(offset) || 0));
  return matches.slice(start,start+30).map(r => ({studentId:r[0],createdAt:r[1],name:r[2],contact:r[3]}));
}

function adminGetStudentProfile(token, studentId) {
  requireAdmin_(token);
  const id = String(studentId || '').trim().toUpperCase();
  if (!/^SCR-[A-F0-9]{8}$/.test(id)) throw new Error('Enter a valid Scribhana Student ID.');
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues();
  const found = rows.slice(1).find(r => r[0] === id);
  if (!found) throw new Error('Student not found.');
  const submissions = adminListSubmissions(token).filter(r => r.studentId === id);
  const reports = adminListPdfReports(token).filter(r => r.studentId === id);
  return {studentId:id,createdAt:found[1],name:found[2],contact:found[3],submissions:submissions,reports:reports};
}


function adminDeleteSubmission(token, id) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getSubmissionsSheet_(), values=sheet.getDataRange().getValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
      const fileUrl=String(values[i][11]||'');
      if(fileUrl) { const match=fileUrl.match(/[-\w]{25,}/); if(match) DriveApp.getFileById(match[0]).setTrashed(true); }
      sheet.deleteRow(i+1); return {ok:true};
    }
    throw new Error('Submission not found.');
  } finally { lock.releaseLock(); }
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
        const match = fileUrl.match(/[-\w]{25,}/);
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


function validateDeadline_(value) {
  const deadline = String(value || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(deadline)) throw new Error('Choose a valid deadline.');
  const parts = deadline.split('-').map(Number);
  const chosen = new Date(parts[0], parts[1] - 1, parts[2]);
  if (chosen.getFullYear() !== parts[0] || chosen.getMonth() !== parts[1] - 1 || chosen.getDate() !== parts[2]) {
    throw new Error('Choose a valid deadline.');
  }
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const latest = new Date(today);
  latest.setFullYear(latest.getFullYear() + 1);
  if (chosen < today || chosen > latest) throw new Error('Deadline must be between today and one year from today.');
  return deadline;
}

function enforceSubmissionRateLimit_(contact) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(contact).toLowerCase());
  const key = 'scribhana_rate_' + Utilities.base64EncodeWebSafe(digest).slice(0, 32);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache();
    const count = Number(cache.get(key) || 0);
    if (count >= 5) throw new Error('Too many submissions from these contact details. Please try again later.');
    cache.put(key, String(count + 1), 600);
  } finally {
    lock.releaseLock();
  }
}

// Inspect Office Open XML ZIP metadata without decompressing its contents.
// This avoids ZIP-bomb style expansion during upload validation.
function safeOfficeZipContains_(bytes, requiredPart) {
  const b = bytes.map(value => value & 255);
  const read16 = offset => b[offset] | (b[offset + 1] << 8);
  const read32 = offset => (b[offset] | (b[offset + 1] << 8) |
    (b[offset + 2] << 16) | (b[offset + 3] << 24)) >>> 0;
  const min = Math.max(0, b.length - 65557);
  let end = -1;
  for (let i = b.length - 22; i >= min; i--) {
    if (read32(i) === 0x06054b50) { end = i; break; }
  }
  if (end < 0 || end + 22 > b.length) return false;

  // Reject multi-disk and ZIP64 archives; only ordinary ZIP files are accepted.
  if (read16(end + 4) !== 0 || read16(end + 6) !== 0 ||
      read16(end + 8) !== read16(end + 10) ||
      read16(end + 10) === 0 || read16(end + 10) > 500) return false;
  const commentLength = read16(end + 20);
  if (end + 22 + commentLength !== b.length) return false;

  const entryCount = read16(end + 10);
  const directorySize = read32(end + 12);
  const directoryOffset = read32(end + 16);
  if (directorySize === 0xffffffff || directoryOffset === 0xffffffff ||
      directoryOffset + directorySize > end || directorySize > 2 * 1024 * 1024) return false;

  let cursor = directoryOffset;
  const directoryEnd = directoryOffset + directorySize;
  let totalExpanded = 0;
  let foundRequiredPart = false;
  let foundContentTypes = false;

  for (let i = 0; i < entryCount; i++) {
    if (cursor + 46 > directoryEnd || read32(cursor) !== 0x02014b50) return false;
    const flags = read16(cursor + 8);
    const method = read16(cursor + 10);
    const compressedSize = read32(cursor + 20);
    const expandedSize = read32(cursor + 24);
    const nameLength = read16(cursor + 28);
    const extraLength = read16(cursor + 30);
    const entryCommentLength = read16(cursor + 32);
    const diskStart = read16(cursor + 34);
    const next = cursor + 46 + nameLength + extraLength + entryCommentLength;

    if (next > directoryEnd || diskStart !== 0 ||
        (flags & 1) !== 0 || (method !== 0 && method !== 8) ||
        compressedSize === 0xffffffff || expandedSize === 0xffffffff ||
        expandedSize > 25 * 1024 * 1024) return false;

    const nameBytes = b.slice(cursor + 46, cursor + 46 + nameLength);
    const name = Utilities.newBlob(nameBytes).getDataAsString('UTF-8');
    if (!name || name.charAt(0) === '/' || name.indexOf('\\') >= 0 ||
        name.split('/').some(part => part === '..')) return false;

    totalExpanded += expandedSize;
    if (totalExpanded > 50 * 1024 * 1024) return false;
    if (name === requiredPart) foundRequiredPart = true;
    if (name === '[Content_Types].xml') foundContentTypes = true;
    if (/vbaProject\.bin$/i.test(name)) return false;
    cursor = next;
  }

  return cursor === directoryEnd && foundRequiredPart && foundContentTypes;
}

function validFileSignature_(bytes, ext) {
  const b = bytes.map(value => value & 255);
  const starts = values => values.every((value, index) => b[index] === value);
  if (ext === 'pdf') return starts([37,80,68,70,45]);
  if (ext === 'png') return starts([137,80,78,71,13,10,26,10]);
  if (ext === 'jpg' || ext === 'jpeg') return starts([255,216,255]);
  if (ext === 'webp') return b.length >= 12 && starts([82,73,70,70]) && b.slice(8,12).join(',') === '87,69,66,80';
  if (ext === 'doc') return starts([208,207,17,224,161,177,26,225]);
  if (ext === 'docx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'word/document.xml');
  if (ext === 'pptx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'ppt/presentation.xml');
  if (ext === 'ppt') return starts([208,207,17,224,161,177,26,225]);
  return false;
}

function safeFileName_(name, maxLength) {
  return Array.from(String(name)).map(ch => {
    const n = ch.charCodeAt(0);
    return ch === '/' || ch === String.fromCharCode(92) || n < 32 ? '_' : ch;
  }).join('').slice(0, Number(maxLength) || 180);
}

function sheetSafe_(value) {
  const text = String(value == null ? '' : value);
  const first = text.trimStart().charAt(0);
  return '=+-@'.includes(first) ? "'" + text : text;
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

// Private maintenance helper: the trailing underscore stops web visitors calling it.
function secureExistingSubmissionFiles_() {
  const sheet = getSubmissionsSheet_();
  const values = sheet.getDataRange().getValues();
  let secured = 0;
  for (let i = 1; i < values.length; i++) {
    const fileUrl = String(values[i][11] || '');
    if (!fileUrl) continue;
    const match = fileUrl.match(/[-\w]{25,}/);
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


// PYQ library: all draft files and folders stay private. Only individually
// published PDFs receive link-view access.
function getPyqResources_() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty('SCRIBHANA_PYQ_FOLDER_ID');
  let folder;
  if (folderId) {
    try { folder = DriveApp.getFolderById(folderId); } catch (err) { folder = null; }
  }
  if (!folder) {
    folder = DriveApp.createFolder(PYQ_FOLDER_NAME);
    props.setProperty('SCRIBHANA_PYQ_FOLDER_ID', folder.getId());
  }
  folder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  let sheetId = props.getProperty(PYQ_SHEET_PROPERTY);
  let ss;
  if (sheetId) {
    try { ss = SpreadsheetApp.openById(sheetId); } catch (err) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('Scribhana PYQ Library');
    props.setProperty(PYQ_SHEET_PROPERTY, ss.getId());
  }
  let papers = ss.getSheetByName('Papers');
  if (!papers) papers = ss.insertSheet('Papers');
  if (!papers.getLastRow()) {
    papers.appendRow(['ID','Department','Course','Semester','Subject','Exam Year','File Name','Drive File ID','Status','Uploaded At']);
    papers.setFrozenRows(1);
  }
  let nep = ss.getSheetByName('NEP Subjects');
  if (!nep) nep = ss.insertSheet('NEP Subjects');
  if (!nep.getLastRow()) {
    nep.appendRow(['Catalogue ID','Session','Category','Program / Department','Minor Stream','Semester','Paper Code','Title','Prerequisite','Subject Type','Component','Max IA','Max UE','Total','Credit']);
    nep.setFrozenRows(1);
  }
  let reports = ss.getSheetByName('PDF Reports');
  if (!reports) reports = ss.insertSheet('PDF Reports');
  if (!reports.getLastRow()) {
    reports.appendRow(['Report ID','Submitted At','Paper ID','Section','Department / Programme','Course','Semester','Subject','Exam Year','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);
    reports.setFrozenRows(1);
    reports.getRange(1,1,1,15).setFontWeight('bold');
  }
  let categories = ss.getSheetByName('Categories');
  if (!categories) categories = ss.insertSheet('Categories');
  if (!categories.getLastRow()) {
    categories.appendRow(['Type','Value']);
    categories.setFrozenRows(1);
  }
  return {folder:folder,ss:ss,papers:papers,categories:categories,nep:nep,reports:reports};
}

function pyqAdminInit(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.categories.getDataRange().getDisplayValues().slice(1);
  const categories = {};
  values.forEach(row => {
    const type = String(row[0] || '');
    const value = String(row[1] || '').trim();
    if (type && value) (categories[type] || (categories[type] = [])).push(value);
  });
  const nr=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]);
  const nepSubjects=nr.map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  return {categories:categories,items:pyqAdminList(token),nepSubjects:nepSubjects};
}

function pyqAdminSeedCategories(token, entries) {
  requireAdmin_(token);
  if (!Array.isArray(entries)) throw new Error('Invalid category list.');
  const allowed = ['Department','Course','Semester','Subject'];
  const sheet = getPyqResources_().categories;
  const existing = sheet.getDataRange().getDisplayValues().slice(1);
  const seen = new Set(existing.map(r => String(r[0])+'|'+String(r[1]).toLowerCase()));
  const additions = [];
  entries.forEach(item => {
    const type = String(item && item.type || '').trim();
    const value = clean(item && item.value, 180);
    if (!allowed.includes(type) || !value) return;
    const key = type+'|'+value.toLowerCase();
    if (!seen.has(key)) { seen.add(key); additions.push([type,value]); }
  });
  if (additions.length) sheet.getRange(sheet.getLastRow()+1,1,additions.length,2).setValues(additions);
  return {added:additions.length};
}

function pyqAdminList(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.papers.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id:String(row[0]),department:String(row[1]),course:String(row[2]),
    semester:String(row[3]),subject:String(row[4]),year:String(row[5]),
    fileName:String(row[6]),fileId:String(row[7]),status:String(row[8] || 'Draft'),
    uploadedAt:row[9] instanceof Date ? row[9].toISOString() : String(row[9] || ''),
    section:String(row[10] || 'Major'),nepCategory:String(row[11] || ''),program:String(row[12] || ''),
    minorStream:String(row[13] || ''),paperCode:String(row[14] || ''),title:String(row[15] || '')
  })).reverse();
}

function pyqAdminAddCategory(token, type, value) {
  requireAdmin_(token);
  const allowed = ['Department','Course','Semester','Subject'];
  type = String(type || '').trim();
  value = clean(value, 160);
  if (!allowed.includes(type) || !value) throw new Error('Choose a category type and enter a value.');
  const sheet = getPyqResources_().categories;
  const rows = sheet.getDataRange().getDisplayValues();
  if (rows.slice(1).some(r => r[0] === type && r[1].toLowerCase() === value.toLowerCase())) throw new Error('That category already exists.');
  sheet.appendRow([type,value]);
  return {ok:true};
}

function pyqAdminUpload(token, payload) {
  requireAdmin_(token);
  if (!payload || !Array.isArray(payload.files) || !payload.files.length) throw new Error('Choose at least one PDF.');
  const meta=payload.metadata||{}, section=meta.section==='NEP'?'NEP':'Major';
  const year=clean(meta.year,12);
  if (!/^\d{4}$/.test(year)) throw new Error('Enter a four-digit examination year.');
  const r=getPyqResources_(), lock=LockService.getScriptLock(), created=[];
  let details;
  if(section==='NEP'){
    const rows=r.nep.getDataRange().getDisplayValues();
    const found=rows.slice(1).find(x=>String(x[0])===String(meta.nepId||''));
    if(!found) throw new Error('Choose a subject from the imported NEP catalogue.');
    details={department:found[3],course:'NEP',semester:'Semester '+found[5],subject:found[7],category:found[2],program:found[3],stream:found[4],code:found[6],title:found[7],prerequisite:found[8],subjectType:found[9],component:found[10],maxIA:found[11],maxUE:found[12],total:found[13],credit:found[14],session:found[1]};
  } else {
    details={department:clean(meta.department,160),course:clean(meta.course,180),semester:clean(meta.semester,80),subject:''};
    if(!details.department||!details.course||!details.semester) throw new Error('Choose a department, course and semester.');
  }
  lock.waitLock(20000);
  try {
    payload.files.forEach(item=>{
      const name=safeFileName_(clean(item.name,180)||'question-paper.pdf');
      if(!/\.pdf$/i.test(name)) throw new Error('Only PDF files are accepted: '+name);
      const encoded=String(item.data||'');
      if(!encoded||encoded.length>Math.ceil(PYQ_MAX_FILE_BYTES*4/3)+8) throw new Error(name+' exceeds the 8 MB limit.');
      const bytes=Utilities.base64Decode(encoded);
      if(!bytes.length||bytes.length>PYQ_MAX_FILE_BYTES||!validFileSignature_(bytes,'pdf')) throw new Error(name+' is not a valid PDF or exceeds 8 MB.');
      const file=r.folder.createFile(Utilities.newBlob(bytes,'application/pdf',name));lockDownFile_(file);
      const id=Utilities.getUuid();
      const row=[id,details.department,details.course,details.semester,details.subject,year,name,file.getId(),'Draft',new Date(),section,details.category||'',details.program||'',details.stream||'',details.code||'',details.title||'',details.prerequisite||'',details.subjectType||'',details.component||'',details.maxIA||'',details.maxUE||'',details.total||'',details.credit||'',details.session||''];
      r.papers.getRange(r.papers.getLastRow()+1,1,1,row.length).setValues([row]);
      created.push({id:id,name:name});
    });
  } finally { lock.releaseLock(); }
  return {ok:true,created:created};
}

// Imports Jamia's live NEP catalogue into the private library for searchable upload metadata.
function pyqAdminImportNepCatalogue(token) {
  requireAdmin_(token);
  const r=getPyqResources_(), types=['Minor','MDC','AEC','SEC','VAC'], session='2026-27';
  const existing=r.nep.getDataRange().getDisplayValues();
  const seen=new Set(existing.slice(1).map(x=>[x[2],x[3],x[5],x[6],x[7]].join('|').toLowerCase()));
  const additions=[];
  types.forEach(type=>{
    const response=UrlFetchApp.fetch('https://jmicoe.in/NEP.aspx?type='+type,{muteHttpExceptions:true,followRedirects:true});
    if(response.getResponseCode()!==200) throw new Error('Jamia catalogue could not be fetched for '+type+'.');
    const html=response.getContentText();
    const table=(html.match(/<table[\s\S]*?<\/table>/ig)||[]).find(t=>/Program\s*\/\s*Deptt/i.test(t)&&/Prerequisite/i.test(t));
    if(!table) throw new Error('Could not read the '+type+' subject table from Jamia. No data was imported for this category.');
    const rows=table.match(/<tr\b[\s\S]*?<\/tr>/ig)||[];
    rows.forEach(tr=>{
      const cells=(tr.match(/<t[dh]\b[\s\S]*?<\/t[dh]>/ig)||[]).map(cell=>htmlCellText_(cell));
      if(!cells.length||!/^\d+$/.test(cells[0])) return;
      const minor=type==='Minor', offset=minor?1:0;
      const program=cells[1]||'', stream=minor?(cells[2]||''):'', base=minor?3:2;
      const sem=cells[base]||'', code=cells[base+1]||'', title=cells[base+2]||'';
      const prerequisite=cells[base+3]||'', subjectType=cells[base+4]||'', component=cells[base+5]||'';
      const maxIA=cells[base+6]||'', maxUE=cells[base+7]||'', total=cells[base+8]||'', credit=cells[base+9]||'';
      if(!program||!title||!sem) return;
      const key=[type,program,sem,code,title].join('|').toLowerCase();
      if(seen.has(key)) return; seen.add(key);
      additions.push([Utilities.getUuid(),session,type,program,stream,sem,code,title,prerequisite,subjectType,component,maxIA,maxUE,total,credit]);
    });
  });
  if(additions.length) r.nep.getRange(r.nep.getLastRow()+1,1,additions.length,15).setValues(additions);
  return {ok:true,added:additions.length,total:r.nep.getLastRow()-1};
}

function htmlCellText_(html) {
  return String(html||'').replace(/<br\s*\/?\s*>/gi,' ').replace(/<[^>]*>/g,' ')
    .replace(/&nbsp;/gi,' ').replace(/&amp;/gi,'&').replace(/&quot;/gi,'"').replace(/&#39;/gi,"'")
    .replace(/&lt;/gi,'<').replace(/&gt;/gi,'>').replace(/&#(\d+);/g,(m,n)=>String.fromCharCode(Number(n)))
    .replace(/\s+/g,' ').trim();
}

function pyqAdminPublish(token, ids) {
  requireAdmin_(token);
  if (!Array.isArray(ids) || !ids.length) throw new Error('Select at least one draft paper.');
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), selected=new Set(ids.map(String));
  let count=0;
  for (let i=1;i<values.length;i++) {
    if (!selected.has(String(values[i][0]))) continue;
    const fileId=String(values[i][7] || '');
    const file=DriveApp.getFileById(fileId);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
    file.setShareableByEditors(false);
    r.papers.getRange(i+1,9).setValue('Published');
    count++;
  }
  return {ok:true,count:count};
}

function pyqAdminDelete(token, id) {
  requireAdmin_(token);
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues();
  for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
    const fileId=String(values[i][7] || '');
    if(fileId) DriveApp.getFileById(fileId).setTrashed(true);
    r.papers.deleteRow(i+1);
    return {ok:true};
  }
  throw new Error('Paper not found.');
}


function getResourceLibrary_() {
  const r=getPyqResources_();
  let sheet=r.ss.getSheetByName('Resources');
  if(!sheet){
    sheet=r.ss.insertSheet('Resources');
    sheet.appendRow(['Resource ID','Created At','Title','Description','Resource Type','Department','Course','Semester','Subject','File Name','Drive File ID','Status','Published At']);
    sheet.setFrozenRows(1);sheet.getRange(1,1,1,13).setFontWeight('bold');
  }
  let folder;
  const props=PropertiesService.getScriptProperties();
  const id=props.getProperty('SCRIBHANA_RESOURCES_FOLDER_ID');
  if(id){try{folder=DriveApp.getFolderById(id);}catch(e){}}
  if(!folder){folder=DriveApp.createFolder('Scribhana Study Resources');props.setProperty('SCRIBHANA_RESOURCES_FOLDER_ID',folder.getId());}
  folder.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  let reports=r.ss.getSheetByName('Resource Reports');
  if(!reports){reports=r.ss.insertSheet('Resource Reports');reports.appendRow(['Report ID','Submitted At','Resource ID','Resource Title','Resource Type','Department','Course','Semester','Subject','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);reports.setFrozenRows(1);reports.getRange(1,1,1,15).setFontWeight('bold');}
  return {sheet:sheet,folder:folder,reports:reports};
}


function saveResourceReport_(data) {
  enforceGlobalPublicRateLimit_();
  if (!data || typeof data !== 'object') throw new Error('Invalid report.');
  const requestId=String(data.requestId||'').trim();
  if(!/^[A-Za-z0-9_-]{12,100}$/.test(requestId))throw new Error('Invalid report request. Please refresh and try again.');
  const previous=claimSubmissionRequest_(requestId);if(previous)return previous;
  const name=String(data.name||'').trim();
  if(!/^[A-Za-z ]{1,50}$/.test(name))throw new Error('Enter your name using English letters and spaces (maximum 50 characters).');
  let contact=clean(data.contact,254);
  if(/^\d{10}$/.test(contact))contact='+91'+contact;
  else if(!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(contact))throw new Error('Enter a valid 10-digit Indian phone number or a valid email address.');
  const issues=['Incorrect or misleading content','Unreadable or damaged file','Wrong subject, course or semester','Duplicate resource','Other'];
  const issue=String(data.issue||'').trim();if(!issues.includes(issue))throw new Error('Choose the problem you noticed.');
  const resourceId=String(data.resourceId||'').trim();if(!resourceId)throw new Error('The resource could not be identified.');
  enforceSubmissionRateLimit_(contact);
  const lib=getResourceLibrary_(),values=lib.sheet.getDataRange().getDisplayValues();
  const resource=values.slice(1).find(row=>String(row[0])===resourceId&&String(row[11])==='Published');
  if(!resource)throw new Error('This resource is no longer available. Please refresh and try again.');
  const studentId=getOrCreateStudent_(name,contact);
  const reports=lib.reports;
  const reportId='RSR-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  reports.appendRow([reportId,new Date(),resourceId,resource[2],resource[4],resource[5],resource[6],resource[7],resource[8],issue,sheetSafe_(clean(data.details,1200)),sheetSafe_(name),sheetSafe_(contact),studentId,'Received']);
  try{MailApp.sendEmail({to:NOTIFY_EMAIL,subject:'Scribhana resource report · '+reportId,body:['A study resource problem was reported on Scribhana.','','Report ID: '+reportId,'Student ID: '+studentId,'Student: '+name,'Contact: '+contact,'Resource: '+resource[2],'Type: '+resource[4],'Department / Course: '+[resource[5],resource[6]].filter(Boolean).join(' · '),'Semester: '+resource[7],'Subject: '+resource[8],'Issue: '+issue,'Details: '+clean(data.details,1200)].join('\n')});}catch(err){}
  const response={ok:true,reportId};rememberSubmissionRequest_(requestId,response);return response;
}

function adminListResourceReports(token) {
  requireAdmin_(token);
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getValues();
  if(values.length<2)return [];
  return values.slice(1).map(row=>({reportId:String(row[0]||''),submittedAt:row[1] instanceof Date?row[1].toISOString():String(row[1]||''),resourceId:String(row[2]||''),title:String(row[3]||''),type:String(row[4]||''),department:String(row[5]||''),course:String(row[6]||''),semester:String(row[7]||''),subject:String(row[8]||''),issue:String(row[9]||''),details:String(row[10]||''),name:String(row[11]||''),contact:String(row[12]||''),studentId:String(row[13]||''),status:String(row[14]||'Received')})).reverse();
}


function adminDeleteResourceReport(token, reportId) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getResourceLibrary_().reports, values=sheet.getDataRange().getDisplayValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(reportId)) { sheet.deleteRow(i+1); return {ok:true}; }
    throw new Error('Resource report not found.');
  } finally { lock.releaseLock(); }
}

function adminUpdateResourceReportStatus(token,reportId,status) {
  requireAdmin_(token);
  if(!['Received','Under Review','Resolved','Rejected'].includes(status))throw new Error('Invalid report status.');
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getDisplayValues();
  for(let i=1;i<values.length;i++)if(String(values[i][0])===String(reportId)){sheet.getRange(i+1,15).setValue(status);return {ok:true};}
  throw new Error('Resource report not found.');
}

function resourceAdminInit(token){
  requireAdmin_(token);
  const r=getResourceLibrary_(),v=r.sheet.getDataRange().getValues();
  return {items:v.length<2?[]:v.slice(1).map(x=>({id:String(x[0]),createdAt:x[1] instanceof Date?x[1].toISOString():String(x[1]||''),title:String(x[2]||''),description:String(x[3]||''),type:String(x[4]||''),department:String(x[5]||''),course:String(x[6]||''),semester:String(x[7]||''),subject:String(x[8]||''),fileName:String(x[9]||''),fileId:String(x[10]||''),status:String(x[11]||'Draft')})).reverse()};
}

function resourceAdminUpload(token,payload){
  requireAdmin_(token);
  if(!payload||!payload.file||!payload.file.data)throw new Error('Choose a file to upload.');
  const title=clean(payload.title,140),description=clean(payload.description,1000);
  if(!title)throw new Error('Enter a resource title.');
  const type=clean(payload.type,50);
  const allowedTypes=['Notes','Study Guide','Syllabus','Reference Material','Other'];
  if(!allowedTypes.includes(type))throw new Error('Choose a resource type.');
  const name=safeFileName_(clean(payload.file.name,100)||'resource',100);
  const ext=name.includes('.')?name.split('.').pop().toLowerCase():'';
  const allowed=['pdf','doc','docx','ppt','pptx','png','jpg','jpeg'];
  if(!allowed.includes(ext))throw new Error('Use PDF, DOC, DOCX, PPT, PPTX, PNG or JPG files.');
  const encoded=String(payload.file.data);
  if(encoded.length>Math.ceil(8*1024*1024*4/3)+8)throw new Error('File must be 8 MB or smaller.');
  const bytes=Utilities.base64Decode(encoded);
  if(!bytes.length||bytes.length>8*1024*1024||!validFileSignature_(bytes,ext))throw new Error('The file content does not match its file type or exceeds 8 MB.');
  const mime={pdf:'application/pdf',doc:'application/msword',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',ppt:'application/vnd.ms-powerpoint',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation',png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg'}[ext];
  const lib=getResourceLibrary_(),file=lib.folder.createFile(Utilities.newBlob(bytes,mime,name));
  file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  const id='RES-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  lib.sheet.appendRow([id,new Date(),title,description,type,clean(payload.department,140),clean(payload.course,140),clean(payload.semester,50),clean(payload.subject,160),file.getName(),file.getId(),'Draft','']);
  return {ok:true,id:id};
}

function resourceAdminSetStatus(token,id,status){
  requireAdmin_(token);
  if(!['Draft','Published','Archived'].includes(status))throw new Error('Invalid resource status.');
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++){
    if(String(v[i][0])===String(id)){
      const file=DriveApp.getFileById(String(v[i][10]));
      if(status==='Published'){
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
        lib.sheet.getRange(i+1,13).setValue(v[i][12]||new Date());
      }else{
        file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
        if(status==='Draft')lib.sheet.getRange(i+1,13).clearContent();
      }
      lib.sheet.getRange(i+1,12).setValue(status);
      return {ok:true};
    }
  }
  throw new Error('Resource not found.');
}

function resourceAdminDelete(token,id){
  requireAdmin_(token);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++)if(String(v[i][0])===String(id)){
    const fileId=String(v[i][10]||'');
    if(fileId)DriveApp.getFileById(fileId).setTrashed(true);
    lib.sheet.deleteRow(i+1);return {ok:true};
  }
  throw new Error('Resource not found.');
}

function publicResourceFeed_(e){
  const callback=String(e.parameter.callback||'');
  if(!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback))return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getDisplayValues(),items=[];
  for(let i=1;i<v.length;i++){
    const x=v[i];if(x[11]!=='Published')continue;
    const fileId=String(x[10]||'');if(!fileId)continue;
    items.push({id:x[0],title:x[2],description:x[3],type:x[4],department:x[5],course:x[6],semester:x[7],subject:x[8],fileName:x[9],previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(fileId)+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(fileId)});
  }
  return ContentService.createTextOutput(callback+'('+JSON.stringify({resources:items})+');').setMimeType(ContentService.MimeType.JAVASCRIPT);
}


function publicPyqFeed_(e) {
  const callback=String(e.parameter.callback || '');
  if (!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback)) {
    return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  }
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), out=[];
  for(let i=1;i<values.length;i++) {
    const row=values[i];
    if(String(row[8])!=='Published') continue;
    out.push({id:String(row[0]),section:String(row[10]||'Major'),nepCategory:String(row[11]||''),program:String(row[12]||''),minorStream:String(row[13]||''),paperCode:String(row[14]||''),title:String(row[15]||''),prerequisite:String(row[16]||''),subjectType:String(row[17]||''),component:String(row[18]||''),maxIA:String(row[19]||''),maxUE:String(row[20]||''),total:String(row[21]||''),credit:String(row[22]||''),session:String(row[23]||''),department:String(row[1]),course:String(row[2]),semester:String(row[3]),subject:String(row[4]),year:String(row[5]),fileName:String(row[6]),previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(String(row[7]))+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(String(row[7]))});
  }
  const catalog=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]).map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  const body=callback+'('+JSON.stringify({papers:out,nepSubjects:catalog})+');';
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JAVASCRIPT);
}
);
  const rounds=Number(parts[1]);
  if(parts.length!==3||parts[0]!=='pbkdf2-sha256'||!Number.isInteger(rounds)||rounds<10000||rounds>600000)return false;
  const actual=securityPbkdf2Hash_(password,salt,rounds).split('
function adminSessionVersion_() {
  const props=PropertiesService.getScriptProperties();
  let version=props.getProperty(ADMIN_SESSION_VERSION_PROPERTY_);
  if(!version){version=Utilities.getUuid();props.setProperty(ADMIN_SESSION_VERSION_PROPERTY_,version);}
  return version;
}
function adminPasswordMatches_(password) {
  const props=PropertiesService.getScriptProperties();
  const hash=props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_),salt=props.getProperty(ADMIN_PASSWORD_SALT_PROPERTY_);
  if(hash&&salt)return securityVerifyPassword_(password,salt,hash);
  const legacy=props.getProperty(ADMIN_PASSWORD_PROPERTY);
  if(!legacy||String(password||'')!==legacy)return false;
  const newSalt=Utilities.getUuid()+Utilities.getUuid(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=newSalt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(legacy,newSalt);
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  return true;
}
function adminLogin(password) {
  const props=PropertiesService.getScriptProperties();
  if(!props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_)&&!props.getProperty(ADMIN_PASSWORD_PROPERTY))throw new Error('Admin password is not configured. Set SCRIBHANA_ADMIN_PASSWORD in Apps Script Script properties.');
  const cache=CacheService.getScriptCache(),failureKey='scribhana_admin_login_failures_v2',lock=LockService.getScriptLock();
  lock.waitLock(10000);try{if(Number(cache.get(failureKey)||0)>=10)throw new Error('Too many failed login attempts. Please wait 15 minutes before trying again.');}finally{lock.releaseLock();}
  if(!adminPasswordMatches_(String(password||''))){
    lock.waitLock(10000);try{cache.put(failureKey,String(Number(cache.get(failureKey)||0)+1),900);}finally{lock.releaseLock();}
    throw new Error('Incorrect password.');
  }
  cache.remove(failureKey);
  const token=Utilities.getUuid()+Utilities.getUuid();
  cache.put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);
  return {token:token,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function adminChangePassword(token,currentPassword,newPassword) {
  requireAdmin_(token);
  const next=String(newPassword||'');
  if(next.length<14||next.length>128)throw new Error('Use a new admin password between 14 and 128 characters.');
  if(!adminPasswordMatches_(String(currentPassword||'')))throw new Error('Your current password is incorrect.');
  if(next===String(currentPassword||''))throw new Error('Choose a different password from your current one.');
  const salt=Utilities.getUuid()+Utilities.getUuid(),props=PropertiesService.getScriptProperties(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=salt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(next,salt);values[ADMIN_SESSION_VERSION_PROPERTY_]=Utilities.getUuid();
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  const newToken=Utilities.getUuid()+Utilities.getUuid();
  cacheAdminSession_(newToken);
  return {ok:true,token:newToken,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function cacheAdminSession_(token){CacheService.getScriptCache().put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);}
function adminLogout(token){requireAdmin_(token);CacheService.getScriptCache().remove('scribhana_admin_'+token);return {ok:true};}
function requireAdmin_(token){
  const stored=token?CacheService.getScriptCache().get('scribhana_admin_'+token):null;
  if(!stored||stored!==adminSessionVersion_())throw new Error('Your admin session has expired or been revoked. Please log in again.');
}

function adminListSubmissions(token) {
  requireAdmin_(token);
  const sheet = getSubmissionsSheet_();
  const existing = sheet.getDataRange().getValues();
  for (let i=1;i<existing.length;i++) {
    if (String(existing[i][2] || '') !== 'writer' && !String(existing[i][13] || '').trim() && String(existing[i][3] || '').trim() && String(existing[i][4] || '').trim()) {
      const sid = getOrCreateStudent_(String(existing[i][3]),String(existing[i][4]));
      sheet.getRange(i+1,14).setValue(sid);
    }
  }
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id: String(row[0]),
    submittedAt: row[1] instanceof Date ? row[1].toISOString() : String(row[1]),
    type: String(row[2] || ''),
    name: String(row[3] || ''),
    contact: String(row[4] || ''),
    college: String(row[5] || ''),
    location: String(row[16] || ''),
    workType: String(row[6] || ''),
    subject: String(row[7] || ''),
    deadline: String(row[8] || ''),
    details: String(row[9] || ''),
    fileName: String(row[10] || ''),
    fileUrl: String(row[11] || ''),
    status: String(row[12] || 'Pending'),
    studentId: String(row[13] || '')
  })).reverse();
}


function getStudentDirectorySheet_() {
  getSubmissionsSheet_();
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(SHEET_PROPERTY));
  let sheet = ss.getSheetByName('Students');
  if (!sheet) sheet = ss.insertSheet('Students');
  if (!sheet.getLastRow()) {
    sheet.appendRow(['Scribhana Student ID','Created At','Name','Contact','Normalised Contact']);
    sheet.setFrozenRows(1);
    sheet.getRange(1,1,1,5).setFontWeight('bold');
  }
  return sheet;
}

function normaliseStudentContact_(contact) {
  return String(contact || '').replace(/\s+/g,'').toLowerCase();
}

function getOrCreateStudent_(name, contact) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getStudentDirectorySheet_();
    const key = normaliseStudentContact_(contact);
    const rows = sheet.getDataRange().getDisplayValues();
    for (let i=1;i<rows.length;i++) {
      if (rows[i][4] === key) {
          return rows[i][0];
      }
    }
    const id = 'SCR-' + Utilities.getUuid().replace(/-/g,'').slice(0,8).toUpperCase();
    sheet.appendRow([id,new Date(),sheetSafe_(name),sheetSafe_(contact),key]);
    return id;
  } finally {
    lock.releaseLock();
  }
}

function adminSearchStudents(token, query, offset, contactType, sort) {
  requireAdmin_(token);
  const q = String(query || '').trim().toLowerCase();
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues().slice(1);
  const matches = rows.filter(r => {
    const contact = String(r[3] || '');
    const kind = contact.includes('@') ? 'email' : 'phone';
    return (!q || [r[0],r[2],r[3]].some(v => String(v).toLowerCase().includes(q))) &&
      (!contactType || contactType === 'all' || kind === contactType);
  });
  if (sort === 'name') matches.sort((a,b) => String(a[2]).localeCompare(String(b[2])));
  else matches.reverse();
  const start = Math.max(0, Math.floor(Number(offset) || 0));
  return matches.slice(start,start+30).map(r => ({studentId:r[0],createdAt:r[1],name:r[2],contact:r[3]}));
}

function adminGetStudentProfile(token, studentId) {
  requireAdmin_(token);
  const id = String(studentId || '').trim().toUpperCase();
  if (!/^SCR-[A-F0-9]{8}$/.test(id)) throw new Error('Enter a valid Scribhana Student ID.');
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues();
  const found = rows.slice(1).find(r => r[0] === id);
  if (!found) throw new Error('Student not found.');
  const submissions = adminListSubmissions(token).filter(r => r.studentId === id);
  const reports = adminListPdfReports(token).filter(r => r.studentId === id);
  return {studentId:id,createdAt:found[1],name:found[2],contact:found[3],submissions:submissions,reports:reports};
}


function adminDeleteSubmission(token, id) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getSubmissionsSheet_(), values=sheet.getDataRange().getValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
      const fileUrl=String(values[i][11]||'');
      if(fileUrl) { const match=fileUrl.match(/[-\w]{25,}/); if(match) DriveApp.getFileById(match[0]).setTrashed(true); }
      sheet.deleteRow(i+1); return {ok:true};
    }
    throw new Error('Submission not found.');
  } finally { lock.releaseLock(); }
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
        const match = fileUrl.match(/[-\w]{25,}/);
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


function validateDeadline_(value) {
  const deadline = String(value || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(deadline)) throw new Error('Choose a valid deadline.');
  const parts = deadline.split('-').map(Number);
  const chosen = new Date(parts[0], parts[1] - 1, parts[2]);
  if (chosen.getFullYear() !== parts[0] || chosen.getMonth() !== parts[1] - 1 || chosen.getDate() !== parts[2]) {
    throw new Error('Choose a valid deadline.');
  }
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const latest = new Date(today);
  latest.setFullYear(latest.getFullYear() + 1);
  if (chosen < today || chosen > latest) throw new Error('Deadline must be between today and one year from today.');
  return deadline;
}

function enforceSubmissionRateLimit_(contact) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(contact).toLowerCase());
  const key = 'scribhana_rate_' + Utilities.base64EncodeWebSafe(digest).slice(0, 32);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache();
    const count = Number(cache.get(key) || 0);
    if (count >= 5) throw new Error('Too many submissions from these contact details. Please try again later.');
    cache.put(key, String(count + 1), 600);
  } finally {
    lock.releaseLock();
  }
}

// Inspect Office Open XML ZIP metadata without decompressing its contents.
// This avoids ZIP-bomb style expansion during upload validation.
function safeOfficeZipContains_(bytes, requiredPart) {
  const b = bytes.map(value => value & 255);
  const read16 = offset => b[offset] | (b[offset + 1] << 8);
  const read32 = offset => (b[offset] | (b[offset + 1] << 8) |
    (b[offset + 2] << 16) | (b[offset + 3] << 24)) >>> 0;
  const min = Math.max(0, b.length - 65557);
  let end = -1;
  for (let i = b.length - 22; i >= min; i--) {
    if (read32(i) === 0x06054b50) { end = i; break; }
  }
  if (end < 0 || end + 22 > b.length) return false;

  // Reject multi-disk and ZIP64 archives; only ordinary ZIP files are accepted.
  if (read16(end + 4) !== 0 || read16(end + 6) !== 0 ||
      read16(end + 8) !== read16(end + 10) ||
      read16(end + 10) === 0 || read16(end + 10) > 500) return false;
  const commentLength = read16(end + 20);
  if (end + 22 + commentLength !== b.length) return false;

  const entryCount = read16(end + 10);
  const directorySize = read32(end + 12);
  const directoryOffset = read32(end + 16);
  if (directorySize === 0xffffffff || directoryOffset === 0xffffffff ||
      directoryOffset + directorySize > end || directorySize > 2 * 1024 * 1024) return false;

  let cursor = directoryOffset;
  const directoryEnd = directoryOffset + directorySize;
  let totalExpanded = 0;
  let foundRequiredPart = false;
  let foundContentTypes = false;

  for (let i = 0; i < entryCount; i++) {
    if (cursor + 46 > directoryEnd || read32(cursor) !== 0x02014b50) return false;
    const flags = read16(cursor + 8);
    const method = read16(cursor + 10);
    const compressedSize = read32(cursor + 20);
    const expandedSize = read32(cursor + 24);
    const nameLength = read16(cursor + 28);
    const extraLength = read16(cursor + 30);
    const entryCommentLength = read16(cursor + 32);
    const diskStart = read16(cursor + 34);
    const next = cursor + 46 + nameLength + extraLength + entryCommentLength;

    if (next > directoryEnd || diskStart !== 0 ||
        (flags & 1) !== 0 || (method !== 0 && method !== 8) ||
        compressedSize === 0xffffffff || expandedSize === 0xffffffff ||
        expandedSize > 25 * 1024 * 1024) return false;

    const nameBytes = b.slice(cursor + 46, cursor + 46 + nameLength);
    const name = Utilities.newBlob(nameBytes).getDataAsString('UTF-8');
    if (!name || name.charAt(0) === '/' || name.indexOf('\\') >= 0 ||
        name.split('/').some(part => part === '..')) return false;

    totalExpanded += expandedSize;
    if (totalExpanded > 50 * 1024 * 1024) return false;
    if (name === requiredPart) foundRequiredPart = true;
    if (name === '[Content_Types].xml') foundContentTypes = true;
    if (/vbaProject\.bin$/i.test(name)) return false;
    cursor = next;
  }

  return cursor === directoryEnd && foundRequiredPart && foundContentTypes;
}

function validFileSignature_(bytes, ext) {
  const b = bytes.map(value => value & 255);
  const starts = values => values.every((value, index) => b[index] === value);
  if (ext === 'pdf') return starts([37,80,68,70,45]);
  if (ext === 'png') return starts([137,80,78,71,13,10,26,10]);
  if (ext === 'jpg' || ext === 'jpeg') return starts([255,216,255]);
  if (ext === 'webp') return b.length >= 12 && starts([82,73,70,70]) && b.slice(8,12).join(',') === '87,69,66,80';
  if (ext === 'doc') return starts([208,207,17,224,161,177,26,225]);
  if (ext === 'docx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'word/document.xml');
  if (ext === 'pptx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'ppt/presentation.xml');
  if (ext === 'ppt') return starts([208,207,17,224,161,177,26,225]);
  return false;
}

function safeFileName_(name, maxLength) {
  return Array.from(String(name)).map(ch => {
    const n = ch.charCodeAt(0);
    return ch === '/' || ch === String.fromCharCode(92) || n < 32 ? '_' : ch;
  }).join('').slice(0, Number(maxLength) || 180);
}

function sheetSafe_(value) {
  const text = String(value == null ? '' : value);
  const first = text.trimStart().charAt(0);
  return '=+-@'.includes(first) ? "'" + text : text;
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

// Private maintenance helper: the trailing underscore stops web visitors calling it.
function secureExistingSubmissionFiles_() {
  const sheet = getSubmissionsSheet_();
  const values = sheet.getDataRange().getValues();
  let secured = 0;
  for (let i = 1; i < values.length; i++) {
    const fileUrl = String(values[i][11] || '');
    if (!fileUrl) continue;
    const match = fileUrl.match(/[-\w]{25,}/);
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


// PYQ library: all draft files and folders stay private. Only individually
// published PDFs receive link-view access.
function getPyqResources_() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty('SCRIBHANA_PYQ_FOLDER_ID');
  let folder;
  if (folderId) {
    try { folder = DriveApp.getFolderById(folderId); } catch (err) { folder = null; }
  }
  if (!folder) {
    folder = DriveApp.createFolder(PYQ_FOLDER_NAME);
    props.setProperty('SCRIBHANA_PYQ_FOLDER_ID', folder.getId());
  }
  folder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  let sheetId = props.getProperty(PYQ_SHEET_PROPERTY);
  let ss;
  if (sheetId) {
    try { ss = SpreadsheetApp.openById(sheetId); } catch (err) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('Scribhana PYQ Library');
    props.setProperty(PYQ_SHEET_PROPERTY, ss.getId());
  }
  let papers = ss.getSheetByName('Papers');
  if (!papers) papers = ss.insertSheet('Papers');
  if (!papers.getLastRow()) {
    papers.appendRow(['ID','Department','Course','Semester','Subject','Exam Year','File Name','Drive File ID','Status','Uploaded At']);
    papers.setFrozenRows(1);
  }
  let nep = ss.getSheetByName('NEP Subjects');
  if (!nep) nep = ss.insertSheet('NEP Subjects');
  if (!nep.getLastRow()) {
    nep.appendRow(['Catalogue ID','Session','Category','Program / Department','Minor Stream','Semester','Paper Code','Title','Prerequisite','Subject Type','Component','Max IA','Max UE','Total','Credit']);
    nep.setFrozenRows(1);
  }
  let reports = ss.getSheetByName('PDF Reports');
  if (!reports) reports = ss.insertSheet('PDF Reports');
  if (!reports.getLastRow()) {
    reports.appendRow(['Report ID','Submitted At','Paper ID','Section','Department / Programme','Course','Semester','Subject','Exam Year','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);
    reports.setFrozenRows(1);
    reports.getRange(1,1,1,15).setFontWeight('bold');
  }
  let categories = ss.getSheetByName('Categories');
  if (!categories) categories = ss.insertSheet('Categories');
  if (!categories.getLastRow()) {
    categories.appendRow(['Type','Value']);
    categories.setFrozenRows(1);
  }
  return {folder:folder,ss:ss,papers:papers,categories:categories,nep:nep,reports:reports};
}

function pyqAdminInit(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.categories.getDataRange().getDisplayValues().slice(1);
  const categories = {};
  values.forEach(row => {
    const type = String(row[0] || '');
    const value = String(row[1] || '').trim();
    if (type && value) (categories[type] || (categories[type] = [])).push(value);
  });
  const nr=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]);
  const nepSubjects=nr.map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  return {categories:categories,items:pyqAdminList(token),nepSubjects:nepSubjects};
}

function pyqAdminSeedCategories(token, entries) {
  requireAdmin_(token);
  if (!Array.isArray(entries)) throw new Error('Invalid category list.');
  const allowed = ['Department','Course','Semester','Subject'];
  const sheet = getPyqResources_().categories;
  const existing = sheet.getDataRange().getDisplayValues().slice(1);
  const seen = new Set(existing.map(r => String(r[0])+'|'+String(r[1]).toLowerCase()));
  const additions = [];
  entries.forEach(item => {
    const type = String(item && item.type || '').trim();
    const value = clean(item && item.value, 180);
    if (!allowed.includes(type) || !value) return;
    const key = type+'|'+value.toLowerCase();
    if (!seen.has(key)) { seen.add(key); additions.push([type,value]); }
  });
  if (additions.length) sheet.getRange(sheet.getLastRow()+1,1,additions.length,2).setValues(additions);
  return {added:additions.length};
}

function pyqAdminList(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.papers.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id:String(row[0]),department:String(row[1]),course:String(row[2]),
    semester:String(row[3]),subject:String(row[4]),year:String(row[5]),
    fileName:String(row[6]),fileId:String(row[7]),status:String(row[8] || 'Draft'),
    uploadedAt:row[9] instanceof Date ? row[9].toISOString() : String(row[9] || ''),
    section:String(row[10] || 'Major'),nepCategory:String(row[11] || ''),program:String(row[12] || ''),
    minorStream:String(row[13] || ''),paperCode:String(row[14] || ''),title:String(row[15] || '')
  })).reverse();
}

function pyqAdminAddCategory(token, type, value) {
  requireAdmin_(token);
  const allowed = ['Department','Course','Semester','Subject'];
  type = String(type || '').trim();
  value = clean(value, 160);
  if (!allowed.includes(type) || !value) throw new Error('Choose a category type and enter a value.');
  const sheet = getPyqResources_().categories;
  const rows = sheet.getDataRange().getDisplayValues();
  if (rows.slice(1).some(r => r[0] === type && r[1].toLowerCase() === value.toLowerCase())) throw new Error('That category already exists.');
  sheet.appendRow([type,value]);
  return {ok:true};
}

function pyqAdminUpload(token, payload) {
  requireAdmin_(token);
  if (!payload || !Array.isArray(payload.files) || !payload.files.length) throw new Error('Choose at least one PDF.');
  const meta=payload.metadata||{}, section=meta.section==='NEP'?'NEP':'Major';
  const year=clean(meta.year,12);
  if (!/^\d{4}$/.test(year)) throw new Error('Enter a four-digit examination year.');
  const r=getPyqResources_(), lock=LockService.getScriptLock(), created=[];
  let details;
  if(section==='NEP'){
    const rows=r.nep.getDataRange().getDisplayValues();
    const found=rows.slice(1).find(x=>String(x[0])===String(meta.nepId||''));
    if(!found) throw new Error('Choose a subject from the imported NEP catalogue.');
    details={department:found[3],course:'NEP',semester:'Semester '+found[5],subject:found[7],category:found[2],program:found[3],stream:found[4],code:found[6],title:found[7],prerequisite:found[8],subjectType:found[9],component:found[10],maxIA:found[11],maxUE:found[12],total:found[13],credit:found[14],session:found[1]};
  } else {
    details={department:clean(meta.department,160),course:clean(meta.course,180),semester:clean(meta.semester,80),subject:''};
    if(!details.department||!details.course||!details.semester) throw new Error('Choose a department, course and semester.');
  }
  lock.waitLock(20000);
  try {
    payload.files.forEach(item=>{
      const name=safeFileName_(clean(item.name,180)||'question-paper.pdf');
      if(!/\.pdf$/i.test(name)) throw new Error('Only PDF files are accepted: '+name);
      const encoded=String(item.data||'');
      if(!encoded||encoded.length>Math.ceil(PYQ_MAX_FILE_BYTES*4/3)+8) throw new Error(name+' exceeds the 8 MB limit.');
      const bytes=Utilities.base64Decode(encoded);
      if(!bytes.length||bytes.length>PYQ_MAX_FILE_BYTES||!validFileSignature_(bytes,'pdf')) throw new Error(name+' is not a valid PDF or exceeds 8 MB.');
      const file=r.folder.createFile(Utilities.newBlob(bytes,'application/pdf',name));lockDownFile_(file);
      const id=Utilities.getUuid();
      const row=[id,details.department,details.course,details.semester,details.subject,year,name,file.getId(),'Draft',new Date(),section,details.category||'',details.program||'',details.stream||'',details.code||'',details.title||'',details.prerequisite||'',details.subjectType||'',details.component||'',details.maxIA||'',details.maxUE||'',details.total||'',details.credit||'',details.session||''];
      r.papers.getRange(r.papers.getLastRow()+1,1,1,row.length).setValues([row]);
      created.push({id:id,name:name});
    });
  } finally { lock.releaseLock(); }
  return {ok:true,created:created};
}

// Imports Jamia's live NEP catalogue into the private library for searchable upload metadata.
function pyqAdminImportNepCatalogue(token) {
  requireAdmin_(token);
  const r=getPyqResources_(), types=['Minor','MDC','AEC','SEC','VAC'], session='2026-27';
  const existing=r.nep.getDataRange().getDisplayValues();
  const seen=new Set(existing.slice(1).map(x=>[x[2],x[3],x[5],x[6],x[7]].join('|').toLowerCase()));
  const additions=[];
  types.forEach(type=>{
    const response=UrlFetchApp.fetch('https://jmicoe.in/NEP.aspx?type='+type,{muteHttpExceptions:true,followRedirects:true});
    if(response.getResponseCode()!==200) throw new Error('Jamia catalogue could not be fetched for '+type+'.');
    const html=response.getContentText();
    const table=(html.match(/<table[\s\S]*?<\/table>/ig)||[]).find(t=>/Program\s*\/\s*Deptt/i.test(t)&&/Prerequisite/i.test(t));
    if(!table) throw new Error('Could not read the '+type+' subject table from Jamia. No data was imported for this category.');
    const rows=table.match(/<tr\b[\s\S]*?<\/tr>/ig)||[];
    rows.forEach(tr=>{
      const cells=(tr.match(/<t[dh]\b[\s\S]*?<\/t[dh]>/ig)||[]).map(cell=>htmlCellText_(cell));
      if(!cells.length||!/^\d+$/.test(cells[0])) return;
      const minor=type==='Minor', offset=minor?1:0;
      const program=cells[1]||'', stream=minor?(cells[2]||''):'', base=minor?3:2;
      const sem=cells[base]||'', code=cells[base+1]||'', title=cells[base+2]||'';
      const prerequisite=cells[base+3]||'', subjectType=cells[base+4]||'', component=cells[base+5]||'';
      const maxIA=cells[base+6]||'', maxUE=cells[base+7]||'', total=cells[base+8]||'', credit=cells[base+9]||'';
      if(!program||!title||!sem) return;
      const key=[type,program,sem,code,title].join('|').toLowerCase();
      if(seen.has(key)) return; seen.add(key);
      additions.push([Utilities.getUuid(),session,type,program,stream,sem,code,title,prerequisite,subjectType,component,maxIA,maxUE,total,credit]);
    });
  });
  if(additions.length) r.nep.getRange(r.nep.getLastRow()+1,1,additions.length,15).setValues(additions);
  return {ok:true,added:additions.length,total:r.nep.getLastRow()-1};
}

function htmlCellText_(html) {
  return String(html||'').replace(/<br\s*\/?\s*>/gi,' ').replace(/<[^>]*>/g,' ')
    .replace(/&nbsp;/gi,' ').replace(/&amp;/gi,'&').replace(/&quot;/gi,'"').replace(/&#39;/gi,"'")
    .replace(/&lt;/gi,'<').replace(/&gt;/gi,'>').replace(/&#(\d+);/g,(m,n)=>String.fromCharCode(Number(n)))
    .replace(/\s+/g,' ').trim();
}

function pyqAdminPublish(token, ids) {
  requireAdmin_(token);
  if (!Array.isArray(ids) || !ids.length) throw new Error('Select at least one draft paper.');
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), selected=new Set(ids.map(String));
  let count=0;
  for (let i=1;i<values.length;i++) {
    if (!selected.has(String(values[i][0]))) continue;
    const fileId=String(values[i][7] || '');
    const file=DriveApp.getFileById(fileId);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
    file.setShareableByEditors(false);
    r.papers.getRange(i+1,9).setValue('Published');
    count++;
  }
  return {ok:true,count:count};
}

function pyqAdminDelete(token, id) {
  requireAdmin_(token);
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues();
  for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
    const fileId=String(values[i][7] || '');
    if(fileId) DriveApp.getFileById(fileId).setTrashed(true);
    r.papers.deleteRow(i+1);
    return {ok:true};
  }
  throw new Error('Paper not found.');
}


function getResourceLibrary_() {
  const r=getPyqResources_();
  let sheet=r.ss.getSheetByName('Resources');
  if(!sheet){
    sheet=r.ss.insertSheet('Resources');
    sheet.appendRow(['Resource ID','Created At','Title','Description','Resource Type','Department','Course','Semester','Subject','File Name','Drive File ID','Status','Published At']);
    sheet.setFrozenRows(1);sheet.getRange(1,1,1,13).setFontWeight('bold');
  }
  let folder;
  const props=PropertiesService.getScriptProperties();
  const id=props.getProperty('SCRIBHANA_RESOURCES_FOLDER_ID');
  if(id){try{folder=DriveApp.getFolderById(id);}catch(e){}}
  if(!folder){folder=DriveApp.createFolder('Scribhana Study Resources');props.setProperty('SCRIBHANA_RESOURCES_FOLDER_ID',folder.getId());}
  folder.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  let reports=r.ss.getSheetByName('Resource Reports');
  if(!reports){reports=r.ss.insertSheet('Resource Reports');reports.appendRow(['Report ID','Submitted At','Resource ID','Resource Title','Resource Type','Department','Course','Semester','Subject','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);reports.setFrozenRows(1);reports.getRange(1,1,1,15).setFontWeight('bold');}
  return {sheet:sheet,folder:folder,reports:reports};
}


function saveResourceReport_(data) {
  enforceGlobalPublicRateLimit_();
  if (!data || typeof data !== 'object') throw new Error('Invalid report.');
  const requestId=String(data.requestId||'').trim();
  if(!/^[A-Za-z0-9_-]{12,100}$/.test(requestId))throw new Error('Invalid report request. Please refresh and try again.');
  const previous=claimSubmissionRequest_(requestId);if(previous)return previous;
  const name=String(data.name||'').trim();
  if(!/^[A-Za-z ]{1,50}$/.test(name))throw new Error('Enter your name using English letters and spaces (maximum 50 characters).');
  let contact=clean(data.contact,254);
  if(/^\d{10}$/.test(contact))contact='+91'+contact;
  else if(!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(contact))throw new Error('Enter a valid 10-digit Indian phone number or a valid email address.');
  const issues=['Incorrect or misleading content','Unreadable or damaged file','Wrong subject, course or semester','Duplicate resource','Other'];
  const issue=String(data.issue||'').trim();if(!issues.includes(issue))throw new Error('Choose the problem you noticed.');
  const resourceId=String(data.resourceId||'').trim();if(!resourceId)throw new Error('The resource could not be identified.');
  enforceSubmissionRateLimit_(contact);
  const lib=getResourceLibrary_(),values=lib.sheet.getDataRange().getDisplayValues();
  const resource=values.slice(1).find(row=>String(row[0])===resourceId&&String(row[11])==='Published');
  if(!resource)throw new Error('This resource is no longer available. Please refresh and try again.');
  const studentId=getOrCreateStudent_(name,contact);
  const reports=lib.reports;
  const reportId='RSR-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  reports.appendRow([reportId,new Date(),resourceId,resource[2],resource[4],resource[5],resource[6],resource[7],resource[8],issue,sheetSafe_(clean(data.details,1200)),sheetSafe_(name),sheetSafe_(contact),studentId,'Received']);
  try{MailApp.sendEmail({to:NOTIFY_EMAIL,subject:'Scribhana resource report · '+reportId,body:['A study resource problem was reported on Scribhana.','','Report ID: '+reportId,'Student ID: '+studentId,'Student: '+name,'Contact: '+contact,'Resource: '+resource[2],'Type: '+resource[4],'Department / Course: '+[resource[5],resource[6]].filter(Boolean).join(' · '),'Semester: '+resource[7],'Subject: '+resource[8],'Issue: '+issue,'Details: '+clean(data.details,1200)].join('\n')});}catch(err){}
  const response={ok:true,reportId};rememberSubmissionRequest_(requestId,response);return response;
}

function adminListResourceReports(token) {
  requireAdmin_(token);
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getValues();
  if(values.length<2)return [];
  return values.slice(1).map(row=>({reportId:String(row[0]||''),submittedAt:row[1] instanceof Date?row[1].toISOString():String(row[1]||''),resourceId:String(row[2]||''),title:String(row[3]||''),type:String(row[4]||''),department:String(row[5]||''),course:String(row[6]||''),semester:String(row[7]||''),subject:String(row[8]||''),issue:String(row[9]||''),details:String(row[10]||''),name:String(row[11]||''),contact:String(row[12]||''),studentId:String(row[13]||''),status:String(row[14]||'Received')})).reverse();
}


function adminDeleteResourceReport(token, reportId) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getResourceLibrary_().reports, values=sheet.getDataRange().getDisplayValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(reportId)) { sheet.deleteRow(i+1); return {ok:true}; }
    throw new Error('Resource report not found.');
  } finally { lock.releaseLock(); }
}

function adminUpdateResourceReportStatus(token,reportId,status) {
  requireAdmin_(token);
  if(!['Received','Under Review','Resolved','Rejected'].includes(status))throw new Error('Invalid report status.');
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getDisplayValues();
  for(let i=1;i<values.length;i++)if(String(values[i][0])===String(reportId)){sheet.getRange(i+1,15).setValue(status);return {ok:true};}
  throw new Error('Resource report not found.');
}

function resourceAdminInit(token){
  requireAdmin_(token);
  const r=getResourceLibrary_(),v=r.sheet.getDataRange().getValues();
  return {items:v.length<2?[]:v.slice(1).map(x=>({id:String(x[0]),createdAt:x[1] instanceof Date?x[1].toISOString():String(x[1]||''),title:String(x[2]||''),description:String(x[3]||''),type:String(x[4]||''),department:String(x[5]||''),course:String(x[6]||''),semester:String(x[7]||''),subject:String(x[8]||''),fileName:String(x[9]||''),fileId:String(x[10]||''),status:String(x[11]||'Draft')})).reverse()};
}

function resourceAdminUpload(token,payload){
  requireAdmin_(token);
  if(!payload||!payload.file||!payload.file.data)throw new Error('Choose a file to upload.');
  const title=clean(payload.title,140),description=clean(payload.description,1000);
  if(!title)throw new Error('Enter a resource title.');
  const type=clean(payload.type,50);
  const allowedTypes=['Notes','Study Guide','Syllabus','Reference Material','Other'];
  if(!allowedTypes.includes(type))throw new Error('Choose a resource type.');
  const name=safeFileName_(clean(payload.file.name,100)||'resource',100);
  const ext=name.includes('.')?name.split('.').pop().toLowerCase():'';
  const allowed=['pdf','doc','docx','ppt','pptx','png','jpg','jpeg'];
  if(!allowed.includes(ext))throw new Error('Use PDF, DOC, DOCX, PPT, PPTX, PNG or JPG files.');
  const encoded=String(payload.file.data);
  if(encoded.length>Math.ceil(8*1024*1024*4/3)+8)throw new Error('File must be 8 MB or smaller.');
  const bytes=Utilities.base64Decode(encoded);
  if(!bytes.length||bytes.length>8*1024*1024||!validFileSignature_(bytes,ext))throw new Error('The file content does not match its file type or exceeds 8 MB.');
  const mime={pdf:'application/pdf',doc:'application/msword',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',ppt:'application/vnd.ms-powerpoint',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation',png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg'}[ext];
  const lib=getResourceLibrary_(),file=lib.folder.createFile(Utilities.newBlob(bytes,mime,name));
  file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  const id='RES-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  lib.sheet.appendRow([id,new Date(),title,description,type,clean(payload.department,140),clean(payload.course,140),clean(payload.semester,50),clean(payload.subject,160),file.getName(),file.getId(),'Draft','']);
  return {ok:true,id:id};
}

function resourceAdminSetStatus(token,id,status){
  requireAdmin_(token);
  if(!['Draft','Published','Archived'].includes(status))throw new Error('Invalid resource status.');
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++){
    if(String(v[i][0])===String(id)){
      const file=DriveApp.getFileById(String(v[i][10]));
      if(status==='Published'){
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
        lib.sheet.getRange(i+1,13).setValue(v[i][12]||new Date());
      }else{
        file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
        if(status==='Draft')lib.sheet.getRange(i+1,13).clearContent();
      }
      lib.sheet.getRange(i+1,12).setValue(status);
      return {ok:true};
    }
  }
  throw new Error('Resource not found.');
}

function resourceAdminDelete(token,id){
  requireAdmin_(token);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++)if(String(v[i][0])===String(id)){
    const fileId=String(v[i][10]||'');
    if(fileId)DriveApp.getFileById(fileId).setTrashed(true);
    lib.sheet.deleteRow(i+1);return {ok:true};
  }
  throw new Error('Resource not found.');
}

function publicResourceFeed_(e){
  const callback=String(e.parameter.callback||'');
  if(!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback))return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getDisplayValues(),items=[];
  for(let i=1;i<v.length;i++){
    const x=v[i];if(x[11]!=='Published')continue;
    const fileId=String(x[10]||'');if(!fileId)continue;
    items.push({id:x[0],title:x[2],description:x[3],type:x[4],department:x[5],course:x[6],semester:x[7],subject:x[8],fileName:x[9],previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(fileId)+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(fileId)});
  }
  return ContentService.createTextOutput(callback+'('+JSON.stringify({resources:items})+');').setMimeType(ContentService.MimeType.JAVASCRIPT);
}


function publicPyqFeed_(e) {
  const callback=String(e.parameter.callback || '');
  if (!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback)) {
    return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  }
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), out=[];
  for(let i=1;i<values.length;i++) {
    const row=values[i];
    if(String(row[8])!=='Published') continue;
    out.push({id:String(row[0]),section:String(row[10]||'Major'),nepCategory:String(row[11]||''),program:String(row[12]||''),minorStream:String(row[13]||''),paperCode:String(row[14]||''),title:String(row[15]||''),prerequisite:String(row[16]||''),subjectType:String(row[17]||''),component:String(row[18]||''),maxIA:String(row[19]||''),maxUE:String(row[20]||''),total:String(row[21]||''),credit:String(row[22]||''),session:String(row[23]||''),department:String(row[1]),course:String(row[2]),semester:String(row[3]),subject:String(row[4]),year:String(row[5]),fileName:String(row[6]),previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(String(row[7]))+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(String(row[7]))});
  }
  const catalog=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]).map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  const body=callback+'('+JSON.stringify({papers:out,nepSubjects:catalog})+');';
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JAVASCRIPT);
}
)[2],expected=parts[2];
  if(actual.length!==expected.length)return false;
  let mismatch=0;for(let i=0;i<actual.length;i++)mismatch|=actual.charCodeAt(i)^expected.charCodeAt(i);
  return mismatch===0;
}
function adminSessionVersion_() {
  const props=PropertiesService.getScriptProperties();
  let version=props.getProperty(ADMIN_SESSION_VERSION_PROPERTY_);
  if(!version){version=Utilities.getUuid();props.setProperty(ADMIN_SESSION_VERSION_PROPERTY_,version);}
  return version;
}
function adminPasswordMatches_(password) {
  const props=PropertiesService.getScriptProperties();
  const hash=props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_),salt=props.getProperty(ADMIN_PASSWORD_SALT_PROPERTY_);
  if(hash&&salt)return securityVerifyPassword_(password,salt,hash);
  const legacy=props.getProperty(ADMIN_PASSWORD_PROPERTY);
  if(!legacy||String(password||'')!==legacy)return false;
  const newSalt=Utilities.getUuid()+Utilities.getUuid(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=newSalt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(legacy,newSalt);
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  return true;
}
function adminLogin(password) {
  const props=PropertiesService.getScriptProperties();
  if(!props.getProperty(ADMIN_PASSWORD_HASH_PROPERTY_)&&!props.getProperty(ADMIN_PASSWORD_PROPERTY))throw new Error('Admin password is not configured. Set SCRIBHANA_ADMIN_PASSWORD in Apps Script Script properties.');
  const cache=CacheService.getScriptCache(),failureKey='scribhana_admin_login_failures_v2',lock=LockService.getScriptLock();
  lock.waitLock(10000);try{if(Number(cache.get(failureKey)||0)>=10)throw new Error('Too many failed login attempts. Please wait 15 minutes before trying again.');}finally{lock.releaseLock();}
  if(!adminPasswordMatches_(String(password||''))){
    lock.waitLock(10000);try{cache.put(failureKey,String(Number(cache.get(failureKey)||0)+1),900);}finally{lock.releaseLock();}
    throw new Error('Incorrect password.');
  }
  cache.remove(failureKey);
  const token=Utilities.getUuid()+Utilities.getUuid();
  cache.put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);
  return {token:token,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function adminChangePassword(token,currentPassword,newPassword) {
  requireAdmin_(token);
  const next=String(newPassword||'');
  if(next.length<14||next.length>128)throw new Error('Use a new admin password between 14 and 128 characters.');
  if(!adminPasswordMatches_(String(currentPassword||'')))throw new Error('Your current password is incorrect.');
  if(next===String(currentPassword||''))throw new Error('Choose a different password from your current one.');
  const salt=Utilities.getUuid()+Utilities.getUuid(),props=PropertiesService.getScriptProperties(),values={};
  values[ADMIN_PASSWORD_SALT_PROPERTY_]=salt;values[ADMIN_PASSWORD_HASH_PROPERTY_]=securityPbkdf2Hash_(next,salt);values[ADMIN_SESSION_VERSION_PROPERTY_]=Utilities.getUuid();
  props.setProperties(values);props.deleteProperty(ADMIN_PASSWORD_PROPERTY);
  const newToken=Utilities.getUuid()+Utilities.getUuid();
  cacheAdminSession_(newToken);
  return {ok:true,token:newToken,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function cacheAdminSession_(token){CacheService.getScriptCache().put('scribhana_admin_'+token,adminSessionVersion_(),AUTH_SESSION_TTL_SECONDS_);}
function adminLogout(token){requireAdmin_(token);CacheService.getScriptCache().remove('scribhana_admin_'+token);return {ok:true};}
function requireAdmin_(token){
  const stored=token?CacheService.getScriptCache().get('scribhana_admin_'+token):null;
  if(!stored||stored!==adminSessionVersion_())throw new Error('Your admin session has expired or been revoked. Please log in again.');
}

function adminListSubmissions(token) {
  requireAdmin_(token);
  const sheet = getSubmissionsSheet_();
  const existing = sheet.getDataRange().getValues();
  for (let i=1;i<existing.length;i++) {
    if (String(existing[i][2] || '') !== 'writer' && !String(existing[i][13] || '').trim() && String(existing[i][3] || '').trim() && String(existing[i][4] || '').trim()) {
      const sid = getOrCreateStudent_(String(existing[i][3]),String(existing[i][4]));
      sheet.getRange(i+1,14).setValue(sid);
    }
  }
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id: String(row[0]),
    submittedAt: row[1] instanceof Date ? row[1].toISOString() : String(row[1]),
    type: String(row[2] || ''),
    name: String(row[3] || ''),
    contact: String(row[4] || ''),
    college: String(row[5] || ''),
    location: String(row[16] || ''),
    workType: String(row[6] || ''),
    subject: String(row[7] || ''),
    deadline: String(row[8] || ''),
    details: String(row[9] || ''),
    fileName: String(row[10] || ''),
    fileUrl: String(row[11] || ''),
    status: String(row[12] || 'Pending'),
    studentId: String(row[13] || '')
  })).reverse();
}


function getStudentDirectorySheet_() {
  getSubmissionsSheet_();
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(SHEET_PROPERTY));
  let sheet = ss.getSheetByName('Students');
  if (!sheet) sheet = ss.insertSheet('Students');
  if (!sheet.getLastRow()) {
    sheet.appendRow(['Scribhana Student ID','Created At','Name','Contact','Normalised Contact']);
    sheet.setFrozenRows(1);
    sheet.getRange(1,1,1,5).setFontWeight('bold');
  }
  return sheet;
}

function normaliseStudentContact_(contact) {
  return String(contact || '').replace(/\s+/g,'').toLowerCase();
}

function getOrCreateStudent_(name, contact) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getStudentDirectorySheet_();
    const key = normaliseStudentContact_(contact);
    const rows = sheet.getDataRange().getDisplayValues();
    for (let i=1;i<rows.length;i++) {
      if (rows[i][4] === key) {
          return rows[i][0];
      }
    }
    const id = 'SCR-' + Utilities.getUuid().replace(/-/g,'').slice(0,8).toUpperCase();
    sheet.appendRow([id,new Date(),sheetSafe_(name),sheetSafe_(contact),key]);
    return id;
  } finally {
    lock.releaseLock();
  }
}

function adminSearchStudents(token, query, offset, contactType, sort) {
  requireAdmin_(token);
  const q = String(query || '').trim().toLowerCase();
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues().slice(1);
  const matches = rows.filter(r => {
    const contact = String(r[3] || '');
    const kind = contact.includes('@') ? 'email' : 'phone';
    return (!q || [r[0],r[2],r[3]].some(v => String(v).toLowerCase().includes(q))) &&
      (!contactType || contactType === 'all' || kind === contactType);
  });
  if (sort === 'name') matches.sort((a,b) => String(a[2]).localeCompare(String(b[2])));
  else matches.reverse();
  const start = Math.max(0, Math.floor(Number(offset) || 0));
  return matches.slice(start,start+30).map(r => ({studentId:r[0],createdAt:r[1],name:r[2],contact:r[3]}));
}

function adminGetStudentProfile(token, studentId) {
  requireAdmin_(token);
  const id = String(studentId || '').trim().toUpperCase();
  if (!/^SCR-[A-F0-9]{8}$/.test(id)) throw new Error('Enter a valid Scribhana Student ID.');
  const sheet = getStudentDirectorySheet_();
  const rows = sheet.getDataRange().getDisplayValues();
  const found = rows.slice(1).find(r => r[0] === id);
  if (!found) throw new Error('Student not found.');
  const submissions = adminListSubmissions(token).filter(r => r.studentId === id);
  const reports = adminListPdfReports(token).filter(r => r.studentId === id);
  return {studentId:id,createdAt:found[1],name:found[2],contact:found[3],submissions:submissions,reports:reports};
}


function adminDeleteSubmission(token, id) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getSubmissionsSheet_(), values=sheet.getDataRange().getValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
      const fileUrl=String(values[i][11]||'');
      if(fileUrl) { const match=fileUrl.match(/[-\w]{25,}/); if(match) DriveApp.getFileById(match[0]).setTrashed(true); }
      sheet.deleteRow(i+1); return {ok:true};
    }
    throw new Error('Submission not found.');
  } finally { lock.releaseLock(); }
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
        const match = fileUrl.match(/[-\w]{25,}/);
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


function validateDeadline_(value) {
  const deadline = String(value || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(deadline)) throw new Error('Choose a valid deadline.');
  const parts = deadline.split('-').map(Number);
  const chosen = new Date(parts[0], parts[1] - 1, parts[2]);
  if (chosen.getFullYear() !== parts[0] || chosen.getMonth() !== parts[1] - 1 || chosen.getDate() !== parts[2]) {
    throw new Error('Choose a valid deadline.');
  }
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const latest = new Date(today);
  latest.setFullYear(latest.getFullYear() + 1);
  if (chosen < today || chosen > latest) throw new Error('Deadline must be between today and one year from today.');
  return deadline;
}

function enforceSubmissionRateLimit_(contact) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(contact).toLowerCase());
  const key = 'scribhana_rate_' + Utilities.base64EncodeWebSafe(digest).slice(0, 32);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache();
    const count = Number(cache.get(key) || 0);
    if (count >= 5) throw new Error('Too many submissions from these contact details. Please try again later.');
    cache.put(key, String(count + 1), 600);
  } finally {
    lock.releaseLock();
  }
}

// Inspect Office Open XML ZIP metadata without decompressing its contents.
// This avoids ZIP-bomb style expansion during upload validation.
function safeOfficeZipContains_(bytes, requiredPart) {
  const b = bytes.map(value => value & 255);
  const read16 = offset => b[offset] | (b[offset + 1] << 8);
  const read32 = offset => (b[offset] | (b[offset + 1] << 8) |
    (b[offset + 2] << 16) | (b[offset + 3] << 24)) >>> 0;
  const min = Math.max(0, b.length - 65557);
  let end = -1;
  for (let i = b.length - 22; i >= min; i--) {
    if (read32(i) === 0x06054b50) { end = i; break; }
  }
  if (end < 0 || end + 22 > b.length) return false;

  // Reject multi-disk and ZIP64 archives; only ordinary ZIP files are accepted.
  if (read16(end + 4) !== 0 || read16(end + 6) !== 0 ||
      read16(end + 8) !== read16(end + 10) ||
      read16(end + 10) === 0 || read16(end + 10) > 500) return false;
  const commentLength = read16(end + 20);
  if (end + 22 + commentLength !== b.length) return false;

  const entryCount = read16(end + 10);
  const directorySize = read32(end + 12);
  const directoryOffset = read32(end + 16);
  if (directorySize === 0xffffffff || directoryOffset === 0xffffffff ||
      directoryOffset + directorySize > end || directorySize > 2 * 1024 * 1024) return false;

  let cursor = directoryOffset;
  const directoryEnd = directoryOffset + directorySize;
  let totalExpanded = 0;
  let foundRequiredPart = false;
  let foundContentTypes = false;

  for (let i = 0; i < entryCount; i++) {
    if (cursor + 46 > directoryEnd || read32(cursor) !== 0x02014b50) return false;
    const flags = read16(cursor + 8);
    const method = read16(cursor + 10);
    const compressedSize = read32(cursor + 20);
    const expandedSize = read32(cursor + 24);
    const nameLength = read16(cursor + 28);
    const extraLength = read16(cursor + 30);
    const entryCommentLength = read16(cursor + 32);
    const diskStart = read16(cursor + 34);
    const next = cursor + 46 + nameLength + extraLength + entryCommentLength;

    if (next > directoryEnd || diskStart !== 0 ||
        (flags & 1) !== 0 || (method !== 0 && method !== 8) ||
        compressedSize === 0xffffffff || expandedSize === 0xffffffff ||
        expandedSize > 25 * 1024 * 1024) return false;

    const nameBytes = b.slice(cursor + 46, cursor + 46 + nameLength);
    const name = Utilities.newBlob(nameBytes).getDataAsString('UTF-8');
    if (!name || name.charAt(0) === '/' || name.indexOf('\\') >= 0 ||
        name.split('/').some(part => part === '..')) return false;

    totalExpanded += expandedSize;
    if (totalExpanded > 50 * 1024 * 1024) return false;
    if (name === requiredPart) foundRequiredPart = true;
    if (name === '[Content_Types].xml') foundContentTypes = true;
    if (/vbaProject\.bin$/i.test(name)) return false;
    cursor = next;
  }

  return cursor === directoryEnd && foundRequiredPart && foundContentTypes;
}

function validFileSignature_(bytes, ext) {
  const b = bytes.map(value => value & 255);
  const starts = values => values.every((value, index) => b[index] === value);
  if (ext === 'pdf') return starts([37,80,68,70,45]);
  if (ext === 'png') return starts([137,80,78,71,13,10,26,10]);
  if (ext === 'jpg' || ext === 'jpeg') return starts([255,216,255]);
  if (ext === 'webp') return b.length >= 12 && starts([82,73,70,70]) && b.slice(8,12).join(',') === '87,69,66,80';
  if (ext === 'doc') return starts([208,207,17,224,161,177,26,225]);
  if (ext === 'docx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'word/document.xml');
  if (ext === 'pptx') return starts([80,75,3,4]) && safeOfficeZipContains_(bytes, 'ppt/presentation.xml');
  if (ext === 'ppt') return starts([208,207,17,224,161,177,26,225]);
  return false;
}

function safeFileName_(name, maxLength) {
  return Array.from(String(name)).map(ch => {
    const n = ch.charCodeAt(0);
    return ch === '/' || ch === String.fromCharCode(92) || n < 32 ? '_' : ch;
  }).join('').slice(0, Number(maxLength) || 180);
}

function sheetSafe_(value) {
  const text = String(value == null ? '' : value);
  const first = text.trimStart().charAt(0);
  return '=+-@'.includes(first) ? "'" + text : text;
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

// Private maintenance helper: the trailing underscore stops web visitors calling it.
function secureExistingSubmissionFiles_() {
  const sheet = getSubmissionsSheet_();
  const values = sheet.getDataRange().getValues();
  let secured = 0;
  for (let i = 1; i < values.length; i++) {
    const fileUrl = String(values[i][11] || '');
    if (!fileUrl) continue;
    const match = fileUrl.match(/[-\w]{25,}/);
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


// PYQ library: all draft files and folders stay private. Only individually
// published PDFs receive link-view access.
function getPyqResources_() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty('SCRIBHANA_PYQ_FOLDER_ID');
  let folder;
  if (folderId) {
    try { folder = DriveApp.getFolderById(folderId); } catch (err) { folder = null; }
  }
  if (!folder) {
    folder = DriveApp.createFolder(PYQ_FOLDER_NAME);
    props.setProperty('SCRIBHANA_PYQ_FOLDER_ID', folder.getId());
  }
  folder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  let sheetId = props.getProperty(PYQ_SHEET_PROPERTY);
  let ss;
  if (sheetId) {
    try { ss = SpreadsheetApp.openById(sheetId); } catch (err) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('Scribhana PYQ Library');
    props.setProperty(PYQ_SHEET_PROPERTY, ss.getId());
  }
  let papers = ss.getSheetByName('Papers');
  if (!papers) papers = ss.insertSheet('Papers');
  if (!papers.getLastRow()) {
    papers.appendRow(['ID','Department','Course','Semester','Subject','Exam Year','File Name','Drive File ID','Status','Uploaded At']);
    papers.setFrozenRows(1);
  }
  let nep = ss.getSheetByName('NEP Subjects');
  if (!nep) nep = ss.insertSheet('NEP Subjects');
  if (!nep.getLastRow()) {
    nep.appendRow(['Catalogue ID','Session','Category','Program / Department','Minor Stream','Semester','Paper Code','Title','Prerequisite','Subject Type','Component','Max IA','Max UE','Total','Credit']);
    nep.setFrozenRows(1);
  }
  let reports = ss.getSheetByName('PDF Reports');
  if (!reports) reports = ss.insertSheet('PDF Reports');
  if (!reports.getLastRow()) {
    reports.appendRow(['Report ID','Submitted At','Paper ID','Section','Department / Programme','Course','Semester','Subject','Exam Year','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);
    reports.setFrozenRows(1);
    reports.getRange(1,1,1,15).setFontWeight('bold');
  }
  let categories = ss.getSheetByName('Categories');
  if (!categories) categories = ss.insertSheet('Categories');
  if (!categories.getLastRow()) {
    categories.appendRow(['Type','Value']);
    categories.setFrozenRows(1);
  }
  return {folder:folder,ss:ss,papers:papers,categories:categories,nep:nep,reports:reports};
}

function pyqAdminInit(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.categories.getDataRange().getDisplayValues().slice(1);
  const categories = {};
  values.forEach(row => {
    const type = String(row[0] || '');
    const value = String(row[1] || '').trim();
    if (type && value) (categories[type] || (categories[type] = [])).push(value);
  });
  const nr=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]);
  const nepSubjects=nr.map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  return {categories:categories,items:pyqAdminList(token),nepSubjects:nepSubjects};
}

function pyqAdminSeedCategories(token, entries) {
  requireAdmin_(token);
  if (!Array.isArray(entries)) throw new Error('Invalid category list.');
  const allowed = ['Department','Course','Semester','Subject'];
  const sheet = getPyqResources_().categories;
  const existing = sheet.getDataRange().getDisplayValues().slice(1);
  const seen = new Set(existing.map(r => String(r[0])+'|'+String(r[1]).toLowerCase()));
  const additions = [];
  entries.forEach(item => {
    const type = String(item && item.type || '').trim();
    const value = clean(item && item.value, 180);
    if (!allowed.includes(type) || !value) return;
    const key = type+'|'+value.toLowerCase();
    if (!seen.has(key)) { seen.add(key); additions.push([type,value]); }
  });
  if (additions.length) sheet.getRange(sheet.getLastRow()+1,1,additions.length,2).setValues(additions);
  return {added:additions.length};
}

function pyqAdminList(token) {
  requireAdmin_(token);
  const r = getPyqResources_();
  const values = r.papers.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map(row => ({
    id:String(row[0]),department:String(row[1]),course:String(row[2]),
    semester:String(row[3]),subject:String(row[4]),year:String(row[5]),
    fileName:String(row[6]),fileId:String(row[7]),status:String(row[8] || 'Draft'),
    uploadedAt:row[9] instanceof Date ? row[9].toISOString() : String(row[9] || ''),
    section:String(row[10] || 'Major'),nepCategory:String(row[11] || ''),program:String(row[12] || ''),
    minorStream:String(row[13] || ''),paperCode:String(row[14] || ''),title:String(row[15] || '')
  })).reverse();
}

function pyqAdminAddCategory(token, type, value) {
  requireAdmin_(token);
  const allowed = ['Department','Course','Semester','Subject'];
  type = String(type || '').trim();
  value = clean(value, 160);
  if (!allowed.includes(type) || !value) throw new Error('Choose a category type and enter a value.');
  const sheet = getPyqResources_().categories;
  const rows = sheet.getDataRange().getDisplayValues();
  if (rows.slice(1).some(r => r[0] === type && r[1].toLowerCase() === value.toLowerCase())) throw new Error('That category already exists.');
  sheet.appendRow([type,value]);
  return {ok:true};
}

function pyqAdminUpload(token, payload) {
  requireAdmin_(token);
  if (!payload || !Array.isArray(payload.files) || !payload.files.length) throw new Error('Choose at least one PDF.');
  const meta=payload.metadata||{}, section=meta.section==='NEP'?'NEP':'Major';
  const year=clean(meta.year,12);
  if (!/^\d{4}$/.test(year)) throw new Error('Enter a four-digit examination year.');
  const r=getPyqResources_(), lock=LockService.getScriptLock(), created=[];
  let details;
  if(section==='NEP'){
    const rows=r.nep.getDataRange().getDisplayValues();
    const found=rows.slice(1).find(x=>String(x[0])===String(meta.nepId||''));
    if(!found) throw new Error('Choose a subject from the imported NEP catalogue.');
    details={department:found[3],course:'NEP',semester:'Semester '+found[5],subject:found[7],category:found[2],program:found[3],stream:found[4],code:found[6],title:found[7],prerequisite:found[8],subjectType:found[9],component:found[10],maxIA:found[11],maxUE:found[12],total:found[13],credit:found[14],session:found[1]};
  } else {
    details={department:clean(meta.department,160),course:clean(meta.course,180),semester:clean(meta.semester,80),subject:''};
    if(!details.department||!details.course||!details.semester) throw new Error('Choose a department, course and semester.');
  }
  lock.waitLock(20000);
  try {
    payload.files.forEach(item=>{
      const name=safeFileName_(clean(item.name,180)||'question-paper.pdf');
      if(!/\.pdf$/i.test(name)) throw new Error('Only PDF files are accepted: '+name);
      const encoded=String(item.data||'');
      if(!encoded||encoded.length>Math.ceil(PYQ_MAX_FILE_BYTES*4/3)+8) throw new Error(name+' exceeds the 8 MB limit.');
      const bytes=Utilities.base64Decode(encoded);
      if(!bytes.length||bytes.length>PYQ_MAX_FILE_BYTES||!validFileSignature_(bytes,'pdf')) throw new Error(name+' is not a valid PDF or exceeds 8 MB.');
      const file=r.folder.createFile(Utilities.newBlob(bytes,'application/pdf',name));lockDownFile_(file);
      const id=Utilities.getUuid();
      const row=[id,details.department,details.course,details.semester,details.subject,year,name,file.getId(),'Draft',new Date(),section,details.category||'',details.program||'',details.stream||'',details.code||'',details.title||'',details.prerequisite||'',details.subjectType||'',details.component||'',details.maxIA||'',details.maxUE||'',details.total||'',details.credit||'',details.session||''];
      r.papers.getRange(r.papers.getLastRow()+1,1,1,row.length).setValues([row]);
      created.push({id:id,name:name});
    });
  } finally { lock.releaseLock(); }
  return {ok:true,created:created};
}

// Imports Jamia's live NEP catalogue into the private library for searchable upload metadata.
function pyqAdminImportNepCatalogue(token) {
  requireAdmin_(token);
  const r=getPyqResources_(), types=['Minor','MDC','AEC','SEC','VAC'], session='2026-27';
  const existing=r.nep.getDataRange().getDisplayValues();
  const seen=new Set(existing.slice(1).map(x=>[x[2],x[3],x[5],x[6],x[7]].join('|').toLowerCase()));
  const additions=[];
  types.forEach(type=>{
    const response=UrlFetchApp.fetch('https://jmicoe.in/NEP.aspx?type='+type,{muteHttpExceptions:true,followRedirects:true});
    if(response.getResponseCode()!==200) throw new Error('Jamia catalogue could not be fetched for '+type+'.');
    const html=response.getContentText();
    const table=(html.match(/<table[\s\S]*?<\/table>/ig)||[]).find(t=>/Program\s*\/\s*Deptt/i.test(t)&&/Prerequisite/i.test(t));
    if(!table) throw new Error('Could not read the '+type+' subject table from Jamia. No data was imported for this category.');
    const rows=table.match(/<tr\b[\s\S]*?<\/tr>/ig)||[];
    rows.forEach(tr=>{
      const cells=(tr.match(/<t[dh]\b[\s\S]*?<\/t[dh]>/ig)||[]).map(cell=>htmlCellText_(cell));
      if(!cells.length||!/^\d+$/.test(cells[0])) return;
      const minor=type==='Minor', offset=minor?1:0;
      const program=cells[1]||'', stream=minor?(cells[2]||''):'', base=minor?3:2;
      const sem=cells[base]||'', code=cells[base+1]||'', title=cells[base+2]||'';
      const prerequisite=cells[base+3]||'', subjectType=cells[base+4]||'', component=cells[base+5]||'';
      const maxIA=cells[base+6]||'', maxUE=cells[base+7]||'', total=cells[base+8]||'', credit=cells[base+9]||'';
      if(!program||!title||!sem) return;
      const key=[type,program,sem,code,title].join('|').toLowerCase();
      if(seen.has(key)) return; seen.add(key);
      additions.push([Utilities.getUuid(),session,type,program,stream,sem,code,title,prerequisite,subjectType,component,maxIA,maxUE,total,credit]);
    });
  });
  if(additions.length) r.nep.getRange(r.nep.getLastRow()+1,1,additions.length,15).setValues(additions);
  return {ok:true,added:additions.length,total:r.nep.getLastRow()-1};
}

function htmlCellText_(html) {
  return String(html||'').replace(/<br\s*\/?\s*>/gi,' ').replace(/<[^>]*>/g,' ')
    .replace(/&nbsp;/gi,' ').replace(/&amp;/gi,'&').replace(/&quot;/gi,'"').replace(/&#39;/gi,"'")
    .replace(/&lt;/gi,'<').replace(/&gt;/gi,'>').replace(/&#(\d+);/g,(m,n)=>String.fromCharCode(Number(n)))
    .replace(/\s+/g,' ').trim();
}

function pyqAdminPublish(token, ids) {
  requireAdmin_(token);
  if (!Array.isArray(ids) || !ids.length) throw new Error('Select at least one draft paper.');
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), selected=new Set(ids.map(String));
  let count=0;
  for (let i=1;i<values.length;i++) {
    if (!selected.has(String(values[i][0]))) continue;
    const fileId=String(values[i][7] || '');
    const file=DriveApp.getFileById(fileId);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
    file.setShareableByEditors(false);
    r.papers.getRange(i+1,9).setValue('Published');
    count++;
  }
  return {ok:true,count:count};
}

function pyqAdminDelete(token, id) {
  requireAdmin_(token);
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues();
  for(let i=1;i<values.length;i++) if(String(values[i][0])===String(id)) {
    const fileId=String(values[i][7] || '');
    if(fileId) DriveApp.getFileById(fileId).setTrashed(true);
    r.papers.deleteRow(i+1);
    return {ok:true};
  }
  throw new Error('Paper not found.');
}


function getResourceLibrary_() {
  const r=getPyqResources_();
  let sheet=r.ss.getSheetByName('Resources');
  if(!sheet){
    sheet=r.ss.insertSheet('Resources');
    sheet.appendRow(['Resource ID','Created At','Title','Description','Resource Type','Department','Course','Semester','Subject','File Name','Drive File ID','Status','Published At']);
    sheet.setFrozenRows(1);sheet.getRange(1,1,1,13).setFontWeight('bold');
  }
  let folder;
  const props=PropertiesService.getScriptProperties();
  const id=props.getProperty('SCRIBHANA_RESOURCES_FOLDER_ID');
  if(id){try{folder=DriveApp.getFolderById(id);}catch(e){}}
  if(!folder){folder=DriveApp.createFolder('Scribhana Study Resources');props.setProperty('SCRIBHANA_RESOURCES_FOLDER_ID',folder.getId());}
  folder.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  let reports=r.ss.getSheetByName('Resource Reports');
  if(!reports){reports=r.ss.insertSheet('Resource Reports');reports.appendRow(['Report ID','Submitted At','Resource ID','Resource Title','Resource Type','Department','Course','Semester','Subject','Issue','Details','Student Name','Contact','Scribhana Student ID','Status']);reports.setFrozenRows(1);reports.getRange(1,1,1,15).setFontWeight('bold');}
  return {sheet:sheet,folder:folder,reports:reports};
}


function saveResourceReport_(data) {
  enforceGlobalPublicRateLimit_();
  if (!data || typeof data !== 'object') throw new Error('Invalid report.');
  const requestId=String(data.requestId||'').trim();
  if(!/^[A-Za-z0-9_-]{12,100}$/.test(requestId))throw new Error('Invalid report request. Please refresh and try again.');
  const previous=claimSubmissionRequest_(requestId);if(previous)return previous;
  const name=String(data.name||'').trim();
  if(!/^[A-Za-z ]{1,50}$/.test(name))throw new Error('Enter your name using English letters and spaces (maximum 50 characters).');
  let contact=clean(data.contact,254);
  if(/^\d{10}$/.test(contact))contact='+91'+contact;
  else if(!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(contact))throw new Error('Enter a valid 10-digit Indian phone number or a valid email address.');
  const issues=['Incorrect or misleading content','Unreadable or damaged file','Wrong subject, course or semester','Duplicate resource','Other'];
  const issue=String(data.issue||'').trim();if(!issues.includes(issue))throw new Error('Choose the problem you noticed.');
  const resourceId=String(data.resourceId||'').trim();if(!resourceId)throw new Error('The resource could not be identified.');
  enforceSubmissionRateLimit_(contact);
  const lib=getResourceLibrary_(),values=lib.sheet.getDataRange().getDisplayValues();
  const resource=values.slice(1).find(row=>String(row[0])===resourceId&&String(row[11])==='Published');
  if(!resource)throw new Error('This resource is no longer available. Please refresh and try again.');
  const studentId=getOrCreateStudent_(name,contact);
  const reports=lib.reports;
  const reportId='RSR-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  reports.appendRow([reportId,new Date(),resourceId,resource[2],resource[4],resource[5],resource[6],resource[7],resource[8],issue,sheetSafe_(clean(data.details,1200)),sheetSafe_(name),sheetSafe_(contact),studentId,'Received']);
  try{MailApp.sendEmail({to:NOTIFY_EMAIL,subject:'Scribhana resource report · '+reportId,body:['A study resource problem was reported on Scribhana.','','Report ID: '+reportId,'Student ID: '+studentId,'Student: '+name,'Contact: '+contact,'Resource: '+resource[2],'Type: '+resource[4],'Department / Course: '+[resource[5],resource[6]].filter(Boolean).join(' · '),'Semester: '+resource[7],'Subject: '+resource[8],'Issue: '+issue,'Details: '+clean(data.details,1200)].join('\n')});}catch(err){}
  const response={ok:true,reportId};rememberSubmissionRequest_(requestId,response);return response;
}

function adminListResourceReports(token) {
  requireAdmin_(token);
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getValues();
  if(values.length<2)return [];
  return values.slice(1).map(row=>({reportId:String(row[0]||''),submittedAt:row[1] instanceof Date?row[1].toISOString():String(row[1]||''),resourceId:String(row[2]||''),title:String(row[3]||''),type:String(row[4]||''),department:String(row[5]||''),course:String(row[6]||''),semester:String(row[7]||''),subject:String(row[8]||''),issue:String(row[9]||''),details:String(row[10]||''),name:String(row[11]||''),contact:String(row[12]||''),studentId:String(row[13]||''),status:String(row[14]||'Received')})).reverse();
}


function adminDeleteResourceReport(token, reportId) {
  requireAdmin_(token);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sheet=getResourceLibrary_().reports, values=sheet.getDataRange().getDisplayValues();
    for(let i=1;i<values.length;i++) if(String(values[i][0])===String(reportId)) { sheet.deleteRow(i+1); return {ok:true}; }
    throw new Error('Resource report not found.');
  } finally { lock.releaseLock(); }
}

function adminUpdateResourceReportStatus(token,reportId,status) {
  requireAdmin_(token);
  if(!['Received','Under Review','Resolved','Rejected'].includes(status))throw new Error('Invalid report status.');
  const sheet=getResourceLibrary_().reports,values=sheet.getDataRange().getDisplayValues();
  for(let i=1;i<values.length;i++)if(String(values[i][0])===String(reportId)){sheet.getRange(i+1,15).setValue(status);return {ok:true};}
  throw new Error('Resource report not found.');
}

function resourceAdminInit(token){
  requireAdmin_(token);
  const r=getResourceLibrary_(),v=r.sheet.getDataRange().getValues();
  return {items:v.length<2?[]:v.slice(1).map(x=>({id:String(x[0]),createdAt:x[1] instanceof Date?x[1].toISOString():String(x[1]||''),title:String(x[2]||''),description:String(x[3]||''),type:String(x[4]||''),department:String(x[5]||''),course:String(x[6]||''),semester:String(x[7]||''),subject:String(x[8]||''),fileName:String(x[9]||''),fileId:String(x[10]||''),status:String(x[11]||'Draft')})).reverse()};
}

function resourceAdminUpload(token,payload){
  requireAdmin_(token);
  if(!payload||!payload.file||!payload.file.data)throw new Error('Choose a file to upload.');
  const title=clean(payload.title,140),description=clean(payload.description,1000);
  if(!title)throw new Error('Enter a resource title.');
  const type=clean(payload.type,50);
  const allowedTypes=['Notes','Study Guide','Syllabus','Reference Material','Other'];
  if(!allowedTypes.includes(type))throw new Error('Choose a resource type.');
  const name=safeFileName_(clean(payload.file.name,100)||'resource',100);
  const ext=name.includes('.')?name.split('.').pop().toLowerCase():'';
  const allowed=['pdf','doc','docx','ppt','pptx','png','jpg','jpeg'];
  if(!allowed.includes(ext))throw new Error('Use PDF, DOC, DOCX, PPT, PPTX, PNG or JPG files.');
  const encoded=String(payload.file.data);
  if(encoded.length>Math.ceil(8*1024*1024*4/3)+8)throw new Error('File must be 8 MB or smaller.');
  const bytes=Utilities.base64Decode(encoded);
  if(!bytes.length||bytes.length>8*1024*1024||!validFileSignature_(bytes,ext))throw new Error('The file content does not match its file type or exceeds 8 MB.');
  const mime={pdf:'application/pdf',doc:'application/msword',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',ppt:'application/vnd.ms-powerpoint',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation',png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg'}[ext];
  const lib=getResourceLibrary_(),file=lib.folder.createFile(Utilities.newBlob(bytes,mime,name));
  file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
  const id='RES-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  lib.sheet.appendRow([id,new Date(),title,description,type,clean(payload.department,140),clean(payload.course,140),clean(payload.semester,50),clean(payload.subject,160),file.getName(),file.getId(),'Draft','']);
  return {ok:true,id:id};
}

function resourceAdminSetStatus(token,id,status){
  requireAdmin_(token);
  if(!['Draft','Published','Archived'].includes(status))throw new Error('Invalid resource status.');
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++){
    if(String(v[i][0])===String(id)){
      const file=DriveApp.getFileById(String(v[i][10]));
      if(status==='Published'){
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
        lib.sheet.getRange(i+1,13).setValue(v[i][12]||new Date());
      }else{
        file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
        if(status==='Draft')lib.sheet.getRange(i+1,13).clearContent();
      }
      lib.sheet.getRange(i+1,12).setValue(status);
      return {ok:true};
    }
  }
  throw new Error('Resource not found.');
}

function resourceAdminDelete(token,id){
  requireAdmin_(token);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getValues();
  for(let i=1;i<v.length;i++)if(String(v[i][0])===String(id)){
    const fileId=String(v[i][10]||'');
    if(fileId)DriveApp.getFileById(fileId).setTrashed(true);
    lib.sheet.deleteRow(i+1);return {ok:true};
  }
  throw new Error('Resource not found.');
}

function publicResourceFeed_(e){
  const callback=String(e.parameter.callback||'');
  if(!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback))return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  const lib=getResourceLibrary_(),v=lib.sheet.getDataRange().getDisplayValues(),items=[];
  for(let i=1;i<v.length;i++){
    const x=v[i];if(x[11]!=='Published')continue;
    const fileId=String(x[10]||'');if(!fileId)continue;
    items.push({id:x[0],title:x[2],description:x[3],type:x[4],department:x[5],course:x[6],semester:x[7],subject:x[8],fileName:x[9],previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(fileId)+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(fileId)});
  }
  return ContentService.createTextOutput(callback+'('+JSON.stringify({resources:items})+');').setMimeType(ContentService.MimeType.JAVASCRIPT);
}


function publicPyqFeed_(e) {
  const callback=String(e.parameter.callback || '');
  if (!/^[A-Za-z_$][0-9A-Za-z_$]{0,50}$/.test(callback)) {
    return ContentService.createTextOutput('Invalid callback.').setMimeType(ContentService.MimeType.TEXT);
  }
  const r=getPyqResources_(), values=r.papers.getDataRange().getValues(), out=[];
  for(let i=1;i<values.length;i++) {
    const row=values[i];
    if(String(row[8])!=='Published') continue;
    out.push({id:String(row[0]),section:String(row[10]||'Major'),nepCategory:String(row[11]||''),program:String(row[12]||''),minorStream:String(row[13]||''),paperCode:String(row[14]||''),title:String(row[15]||''),prerequisite:String(row[16]||''),subjectType:String(row[17]||''),component:String(row[18]||''),maxIA:String(row[19]||''),maxUE:String(row[20]||''),total:String(row[21]||''),credit:String(row[22]||''),session:String(row[23]||''),department:String(row[1]),course:String(row[2]),semester:String(row[3]),subject:String(row[4]),year:String(row[5]),fileName:String(row[6]),previewUrl:'https://drive.google.com/file/d/'+encodeURIComponent(String(row[7]))+'/preview',downloadUrl:'https://drive.google.com/uc?export=download&id='+encodeURIComponent(String(row[7]))});
  }
  const catalog=r.nep.getDataRange().getDisplayValues().slice(1).filter(x=>x[0]).map(x=>({id:x[0],session:x[1],category:x[2],program:x[3],stream:x[4],semester:x[5],code:x[6],title:x[7],prerequisite:x[8],subjectType:x[9],component:x[10],maxIA:x[11],maxUE:x[12],total:x[13],credit:x[14]}));
  const body=callback+'('+JSON.stringify({papers:out,nepSubjects:catalog})+');';
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JAVASCRIPT);
}
