// Writer application review decisions. Original submissions and uploads remain unchanged.
function adminListWriterReviews(token) {
  const submissions = adminListSubmissions(token);
  const sheet = getSubmissionsSheet_().getParent().getSheetByName('Writer Reviews');
  const decisions = {};
  if (sheet && sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getDisplayValues()
      .forEach(row => { decisions[row[0]] = {decision: row[1], reviewedAt: row[2]}; });
  }
  return submissions.filter(item => item.type === 'writer').map(item => {
    const review = decisions[String(item.id)] || {};
    const account = getWriterAccountForApplication_(String(item.id));
    return Object.assign({}, item, {decision: review.decision || 'Pending', reviewedAt: review.reviewedAt || '', accountCreated: !!account, accountEmail: account ? account.email : '', writerId: account ? account.writerId : ''});
  });
}

function adminSetWriterReview(token, submissionId, decision) {
  const submissions = adminListSubmissions(token);
  const id = String(submissionId || '');
  if (!submissions.some(item => item.type === 'writer' && String(item.id) === id)) {
    throw new Error('Writer application not found.');
  }
  if (!['Pending', 'Under Review', 'Approved', 'Denied'].includes(decision)) {
    throw new Error('Invalid review decision.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const book = getSubmissionsSheet_().getParent();
    let sheet = book.getSheetByName('Writer Reviews');
    if (!sheet) sheet = book.insertSheet('Writer Reviews');
    if (!sheet.getLastRow()) {
      sheet.appendRow(['Submission ID', 'Decision', 'Reviewed At']);
      sheet.setFrozenRows(1);
    }
    const count = sheet.getLastRow() - 1;
    const ids = count ? sheet.getRange(2, 1, count, 1).getDisplayValues() : [];
    const index = ids.findIndex(row => row[0] === id);
    const values = [[id, decision, new Date().toISOString()]];
    if (index >= 0) sheet.getRange(index + 2, 1, 1, 3).setValues(values);
    else sheet.getRange(sheet.getLastRow() + 1, 1, 1, 3).setValues(values);
    return {ok: true};
  } finally {
    lock.releaseLock();
  }
}


// Writer accounts are separate from application contact details. The application
// can continue to use either a phone number or an email address.
function getWriterAccountsSheet_() {
  const submissions = getSubmissionsSheet_();
  const book = submissions.getParent();
  let sheet = book.getSheetByName('Writer Accounts');
  if (!sheet) {
    sheet = book.insertSheet('Writer Accounts');
    sheet.appendRow(['Application ID','Student ID','Name','Login Email','Password Salt','Password Hash','Must Change Password','Active','Created At']);
    sheet.setFrozenRows(1);
    sheet.getRange(1,1,1,9).setFontWeight('bold');
  }
  if (String(sheet.getRange(1,10).getValue()) !== 'Writer ID') sheet.getRange(1,10).setValue('Writer ID').setFontWeight('bold');
  // Backfill a Writer ID for accounts created before this column was introduced.
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    const ids = sheet.getRange(2,10,lastRow-1,1).getDisplayValues();
    for (let i=0;i<ids.length;i++) if (!String(ids[i][0] || '').trim()) sheet.getRange(i+2,10).setValue(newWriterId_());
  }
  return sheet;
}

function newWriterId_() {
  return 'WR-' + Utilities.getUuid().replace(/-/g,'').slice(0,8).toUpperCase();
}

function getWriterAccountForApplication_(applicationId) {
  const sheet = getWriterAccountsSheet_();
  const rows = sheet.getDataRange().getDisplayValues();
  for (let i=1;i<rows.length;i++) {
    if (String(rows[i][0]) === String(applicationId) && String(rows[i][7]) === 'TRUE') {
      return {email:String(rows[i][3] || ''), name:String(rows[i][2] || ''), writerId:String(rows[i][9] || '')};
    }
  }
  return null;
}

function writerPasswordHash_(password, salt) {
  let bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(salt) + ':' + String(password), Utilities.Charset.UTF_8);
  for (let i=0;i<12000;i++) bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes);
  return Utilities.base64Encode(bytes);
}

function adminCreateWriterAccount(token, applicationId, email, initialPassword) {
  requireAdmin_(token);
  const id = String(applicationId || '').trim();
  const address = String(email || '').trim().toLowerCase();
  const password = String(initialPassword || '');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(address)) throw new Error('Enter a valid writer login email address.');
  if (password.length < 10 || password.length > 128) throw new Error('Use an initial password between 10 and 128 characters.');
  const submissions = adminListSubmissions(token);
  const application = submissions.find(item => item.type === 'writer' && String(item.id) === id);
  if (!application) throw new Error('Writer application not found.');
  const reviews = getSubmissionsSheet_().getParent().getSheetByName('Writer Reviews');
  if (!reviews) throw new Error('Approve this application before creating an account.');
  const reviewRows = reviews.getDataRange().getDisplayValues();
  if (!reviewRows.slice(1).some(row => String(row[0]) === id && String(row[1]) === 'Approved')) {
    throw new Error('Only approved writer applications can receive an account.');
  }
  const sheet = getWriterAccountsSheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const rows = sheet.getDataRange().getDisplayValues();
    if (rows.slice(1).some(row => String(row[0]) === id && String(row[7]) === 'TRUE')) throw new Error('An account has already been created for this application.');
    if (rows.slice(1).some(row => String(row[3] || '').toLowerCase() === address && String(row[7]) === 'TRUE')) throw new Error('That email address is already used by another writer account.');
    const salt = Utilities.getUuid() + Utilities.getUuid();
    const hash = writerPasswordHash_(password, salt);
    const writerId = newWriterId_();
    sheet.appendRow([id, '', application.name || '', address, salt, hash, true, true, new Date(), writerId]);
    return {ok:true, email:address, writerId:writerId};
  } finally {
    lock.releaseLock();
  }
}

function writerLogin(email, password) {
  const address = String(email || '').trim().toLowerCase();
  const secret = String(password || '');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(address) || !secret) throw new Error('Enter your email and password.');
  const cache = CacheService.getScriptCache();
  const failureId = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, address, Utilities.Charset.UTF_8)).slice(0,24);
  const failureKey = 'scribhana_writer_login_failures_' + failureId;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const failures = Number(cache.get(failureKey) || 0);
    if (failures >= 10) throw new Error('Too many sign-in attempts. Please wait 15 minutes before trying again.');
    const sheet = getWriterAccountsSheet_();
    const rows = sheet.getDataRange().getDisplayValues();
    let account = null;
    for (let i=1;i<rows.length;i++) {
      if (String(rows[i][3] || '').toLowerCase() === address && String(rows[i][7]) === 'TRUE') {
        account = {row:i+1, name:String(rows[i][2] || ''), writerId:String(rows[i][9] || ''), salt:String(rows[i][4] || ''), hash:String(rows[i][5] || ''), mustChange:String(rows[i][6]).toUpperCase() === 'TRUE'};
        break;
      }
    }
    if (!account || writerPasswordHash_(secret, account.salt) !== account.hash) {
      cache.put(failureKey, String(failures + 1), 900);
      throw new Error('Incorrect email or password.');
    }
    cache.remove(failureKey);
    const session = Utilities.getUuid() + Utilities.getUuid();
    cache.put('scribhana_writer_' + session, String(account.row), 21600);
    return {token:session, name:account.name, writerId:account.writerId, mustChangePassword:account.mustChange};
  } finally {
    lock.releaseLock();
  }
}

function writerChangePassword(token, newPassword) {
  const sessionKey = 'scribhana_writer_' + String(token || '');
  const rowNumber = Number(CacheService.getScriptCache().get(sessionKey) || 0);
  if (!rowNumber) throw new Error('Your session has expired. Please sign in again.');
  const password = String(newPassword || '');
  if (password.length < 10 || password.length > 128) throw new Error('Your new password must be between 10 and 128 characters.');
  const sheet = getWriterAccountsSheet_();
  const row = sheet.getRange(rowNumber,1,1,9).getValues()[0];
  if (String(row[7]).toUpperCase() !== 'TRUE') throw new Error('This writer account is inactive.');
  if (String(row[6]).toUpperCase() !== 'TRUE') throw new Error('Your password has already been changed.');
  if (writerPasswordHash_(password, String(row[4])) === String(row[5])) throw new Error('Choose a password different from your initial password.');
  const salt = Utilities.getUuid() + Utilities.getUuid();
  const hash = writerPasswordHash_(password, salt);
  sheet.getRange(rowNumber,5,1,3).setValues([[salt,hash,false]]);
  return {ok:true};
}

function writerLogout(token) {
  CacheService.getScriptCache().remove('scribhana_writer_' + String(token || ''));
  return {ok:true};
}
