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
  if (String(sheet.getRange(1,11).getValue()) !== 'Session Version') sheet.getRange(1,11).setValue('Session Version').setFontWeight('bold');
  const accountLastRow=sheet.getLastRow();
  if(accountLastRow>1){
    const versions=sheet.getRange(2,11,accountLastRow-1,1).getValues();
    for(let i=0;i<versions.length;i++)if(!String(versions[i][0]||'').trim())sheet.getRange(i+2,11).setValue(1);
  }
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
  return securityPbkdf2Hash_(password,salt);
}
function writerLegacyPasswordHash_(password, salt) {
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
  if (password.length < 12 || password.length > 128) throw new Error('Use an initial password between 12 and 128 characters.');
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
  const address=String(email||'').trim().toLowerCase(),secret=String(password||'');
  if(!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(address)||!secret)throw new Error('Enter your email and password.');
  const cache=CacheService.getScriptCache();
  const failureId=Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,address,Utilities.Charset.UTF_8)).slice(0,24);
  const failureKey='scribhana_writer_login_failures_'+failureId,lock=LockService.getScriptLock();
  lock.waitLock(10000);
  let account=null;
  try{
    if(Number(cache.get(failureKey)||0)>=10)throw new Error('Too many sign-in attempts. Please wait 15 minutes before trying again.');
    const sheet=getWriterAccountsSheet_(),rows=sheet.getDataRange().getDisplayValues();
    for(let i=1;i<rows.length;i++){
      if(String(rows[i][3]||'').toLowerCase()===address&&String(rows[i][7]).toUpperCase()==='TRUE'){
        account={row:i+1,name:String(rows[i][2]||''),writerId:String(rows[i][9]||''),salt:String(rows[i][4]||''),hash:String(rows[i][5]||''),mustChange:String(rows[i][6]).toUpperCase()==='TRUE',version:Number(rows[i][10]||1)};
        break;
      }
    }
  }finally{lock.releaseLock();}
  let valid=false,needsUpgrade=false;
  if(account){
    if(String(account.hash).indexOf('pbkdf2-sha256' + String.fromCharCode(36))===0){
      valid=securityVerifyPassword_(secret,account.salt,account.hash);
      const storedRounds=Number(String(account.hash).split(String.fromCharCode(36))[1]);
      needsUpgrade=valid&&storedRounds>SECURITY_PBKDF2_ITERATIONS_;
    }else{valid=writerLegacyPasswordHash_(secret,account.salt)===account.hash;needsUpgrade=valid;}
  }
  if(!valid){
    lock.waitLock(10000);
    try{cache.put(failureKey,String(Number(cache.get(failureKey)||0)+1),900);}
    finally{lock.releaseLock();}
    throw new Error('Incorrect email or password.');
  }
  cache.remove(failureKey);
  if(needsUpgrade){
    const newSalt=Utilities.getUuid()+Utilities.getUuid(),newHash=writerPasswordHash_(secret,newSalt);
    account.version+=1;
    const sheet=getWriterAccountsSheet_();
    sheet.getRange(account.row,5,1,2).setValues([[newSalt,newHash]]);
    sheet.getRange(account.row,11).setValue(account.version);
  }
  const session=Utilities.getUuid()+Utilities.getUuid();
  cache.put('scribhana_writer_'+session,String(account.row)+'|'+String(account.version),AUTH_SESSION_TTL_SECONDS_);
  return {token:session,name:account.name,writerId:account.writerId,mustChangePassword:account.mustChange,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}

function writerChangePassword(token,newPassword){
  const account=writerSessionAccount_(token),password=String(newPassword||'');
  if(password.length<12||password.length>128)throw new Error('Your new password must be between 12 and 128 characters.');
  const sheet=getWriterAccountsSheet_(),row=sheet.getRange(account.row,1,1,11).getValues()[0];
  if(String(row[6]).toUpperCase()!=='TRUE')throw new Error('Your password has already been changed.');
  const sameAsInitial=String(row[5]).indexOf('pbkdf2-sha256$')===0?securityVerifyPassword_(password,String(row[4]),String(row[5])):writerLegacyPasswordHash_(password,String(row[4]))===String(row[5]);
  if(sameAsInitial)throw new Error('Choose a password different from your initial password.');
  const salt=Utilities.getUuid()+Utilities.getUuid(),hash=writerPasswordHash_(password,salt),nextVersion=Number(row[10]||1)+1;
  sheet.getRange(account.row,5,1,3).setValues([[salt,hash,false]]);
  sheet.getRange(account.row,11).setValue(nextVersion);
  CacheService.getScriptCache().remove('scribhana_writer_'+String(token||''));
  const nextToken=Utilities.getUuid()+Utilities.getUuid();
  CacheService.getScriptCache().put('scribhana_writer_'+nextToken,String(account.row)+'|'+String(nextVersion),AUTH_SESSION_TTL_SECONDS_);
  return {ok:true,token:nextToken,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function writerLogout(token){CacheService.getScriptCache().remove('scribhana_writer_'+String(token||''));return {ok:true};}


// ── Writer workspace: assignments, work uploads and feedback ──
function getWriterTasksSheet_() {
  const book=getSubmissionsSheet_().getParent();
  let sheet=book.getSheetByName('Writer Tasks');
  if(!sheet){sheet=book.insertSheet('Writer Tasks');sheet.appendRow(['Task ID','Writer ID','Writer Email','Title','Instructions','Due Date','Status','Created At']);sheet.setFrozenRows(1);}
  return sheet;
}
function getWriterWorkSheet_() {
  const book=getSubmissionsSheet_().getParent();
  let sheet=book.getSheetByName('Writer Work');
  if(!sheet){sheet=book.insertSheet('Writer Work');sheet.appendRow(['Submission ID','Task ID','Writer ID','Writer Email','Submitted At','Note','File Name','Drive File URL','Status','Feedback']);sheet.setFrozenRows(1);}
  return sheet;
}
function writerSessionAccount_(token){
  const value=CacheService.getScriptCache().get('scribhana_writer_'+String(token||''));
  if(!value)throw new Error('Your session has expired. Please sign in again.');
  const parts=String(value).split('|'),rowNumber=Number(parts[0]),version=Number(parts[1]||0),sheet=getWriterAccountsSheet_();
  if(rowNumber<2||rowNumber>sheet.getLastRow())throw new Error('Your session is no longer valid. Please sign in again.');
  const row=sheet.getRange(rowNumber,1,1,11).getValues()[0];
  if(String(row[7]).toUpperCase()!=='TRUE')throw new Error('This writer account is inactive.');
  if(version!==Number(row[10]||1))throw new Error('Your session has been revoked. Please sign in again.');
  return {row:rowNumber,version:version,writerId:String(row[9]||''),name:String(row[2]||''),email:String(row[3]||'')};
}
function writerGetWorkspace(token) {
  const account=writerSessionAccount_(token);
  const taskSheet=getWriterTasksSheet_(), workSheet=getWriterWorkSheet_();
  const tasks=taskSheet.getLastRow()>1?taskSheet.getRange(2,1,taskSheet.getLastRow()-1,8).getValues():[];
  const works=workSheet.getLastRow()>1?workSheet.getRange(2,1,workSheet.getLastRow()-1,10).getValues():[];
  const ownWorks=works.filter(r=>String(r[2])===account.writerId).map(r=>({
    submissionId:String(r[0]),taskId:String(r[1]),submittedAt:r[4] instanceof Date?r[4].toISOString():String(r[4]||''),
    note:String(r[5]||''),fileName:String(r[6]||''),fileUrl:String(r[7]||''),status:String(r[8]||'Submitted'),feedback:String(r[9]||'')
  })).reverse();
  const latest={};ownWorks.forEach(w=>{if(!latest[w.taskId])latest[w.taskId]=w;});
  const ownTasks=tasks.filter(r=>String(r[1])===account.writerId).map(r=>({
    taskId:String(r[0]),title:String(r[3]||''),instructions:String(r[4]||''),
    dueDate:r[5] instanceof Date?Utilities.formatDate(r[5],Session.getScriptTimeZone(),'yyyy-MM-dd'):String(r[5]||''),
    status:latest[String(r[0])]?latest[String(r[0])].status:String(r[6]||'Assigned'),
    feedback:latest[String(r[0])]?latest[String(r[0])].feedback:'',
    latestSubmission:latest[String(r[0])]||null
  })).reverse();
  return {writer:{writerId:account.writerId,name:account.name,email:account.email},tasks:ownTasks,submissions:ownWorks};
}
function adminCreateWriterTask(token,email,title,instructions,dueDate) {
  requireAdmin_(token);
  const address=String(email||'').trim().toLowerCase();
  const taskTitle=clean(title,120),brief=clean(instructions,4000),due=String(dueDate||'').trim();
  if(!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(address)) throw new Error('Choose a valid writer login email.');
  if(!taskTitle) throw new Error('Enter a task title.');
  if(!brief) throw new Error('Add the task instructions.');
  if(due&&!/^\d{4}-\d{2}-\d{2}$/.test(due)) throw new Error('Choose a valid due date.');
  const accounts=getWriterAccountsSheet_(),rows=accounts.getDataRange().getDisplayValues();
  const writer=rows.slice(1).find(r=>String(r[3]||'').toLowerCase()===address&&String(r[7]).toUpperCase()==='TRUE');
  if(!writer) throw new Error('No active writer account was found for that email.');
  const id='TSK-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  getWriterTasksSheet_().appendRow([id,String(writer[9]),address,taskTitle,brief,due,'Assigned',new Date()]);
  return {ok:true,taskId:id};
}
function writerSubmitWork(token,taskId,note,file) {
  const account=writerSessionAccount_(token),id=String(taskId||'').trim();
  const taskSheet=getWriterTasksSheet_(),taskRows=taskSheet.getDataRange().getDisplayValues();
  const index=taskRows.findIndex((r,i)=>i>0&&String(r[0])===id&&String(r[1])===account.writerId);
  if(index<1) throw new Error('That assignment was not found in your workspace.');
  if(!file||!file.data) throw new Error('Attach your completed work before submitting.');
  const name=safeFileName_(clean(file.name,100)||'writer-work',100);
  const ext=name.includes('.')?name.split('.').pop().toLowerCase():'';
  const allowed=['pdf','doc','docx','png','jpg','jpeg','ppt','pptx'];
  if(!allowed.includes(ext)) throw new Error('Upload a PDF, DOC, DOCX, PNG, JPG, JPEG, PPT or PPTX file.');
  const encoded=String(file.data||'');
  if(!encoded||encoded.length>Math.ceil(MAX_FILE_BYTES*4/3)+8) throw new Error('The file must be 10 MB or smaller.');
  let bytes;try{bytes=Utilities.base64Decode(encoded);}catch(err){throw new Error('The uploaded file is invalid.');}
  if(!bytes.length||bytes.length>MAX_FILE_BYTES||!validFileSignature_(bytes,ext)) throw new Error('The file content does not match its file type, or it exceeds 10 MB.');
  const mime={pdf:'application/pdf',png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg',doc:'application/msword',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',ppt:'application/vnd.ms-powerpoint',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation'};
  const root=getOrCreateFolder('Scribhana Writer Work');lockDownFolder_(root);
  const folder=getOrCreateChildFolder(root,account.writerId);lockDownFolder_(folder);
  const saved=folder.createFile(Utilities.newBlob(bytes,mime[ext],name));lockDownFile_(saved);
  const submissionId='WRS-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  getWriterWorkSheet_().appendRow([submissionId,id,account.writerId,account.email,new Date(),sheetSafe_(clean(note,1500)),name,saved.getUrl(),'Submitted','']);
  taskSheet.getRange(index+1,7).setValue('Submitted');
  return {ok:true,submissionId:submissionId};
}
function adminListWriterWorkSubmissions(token) {
  requireAdmin_(token);
  const sheet=getWriterWorkSheet_();
  if(sheet.getLastRow()<2) return [];
  return sheet.getRange(2,1,sheet.getLastRow()-1,10).getValues().map(r=>({
    submissionId:String(r[0]),taskId:String(r[1]),writerId:String(r[2]),email:String(r[3]),
    submittedAt:r[4] instanceof Date?r[4].toISOString():String(r[4]||''),note:String(r[5]||''),
    fileName:String(r[6]||''),fileUrl:String(r[7]||''),status:String(r[8]||'Submitted'),feedback:String(r[9]||'')
  })).reverse();
}
function adminSetWriterWorkFeedback(token,submissionId,feedback) {
  requireAdmin_(token);
  const sheet=getWriterWorkSheet_(),rows=sheet.getDataRange().getDisplayValues(),id=String(submissionId||'');
  const index=rows.findIndex((r,i)=>i>0&&String(r[0])===id);
  if(index<1) throw new Error('Writer submission not found.');
  sheet.getRange(index+1,9,1,2).setValues([['Reviewed',sheetSafe_(clean(feedback,2000))]]);
  const taskId=String(rows[index][1]||''),tasks=getWriterTasksSheet_(),taskRows=tasks.getDataRange().getDisplayValues();
  const taskIndex=taskRows.findIndex((r,i)=>i>0&&String(r[0])===taskId);
  if(taskIndex>0) tasks.getRange(taskIndex+1,7).setValue('Reviewed');
  return {ok:true};
}
)===0){
      valid=securityVerifyPassword_(secret,account.salt,account.hash);
      needsUpgrade=valid&&Number(String(account.hash).split('
  if(!valid){
    lock.waitLock(10000);
    try{cache.put(failureKey,String(Number(cache.get(failureKey)||0)+1),900);}
    finally{lock.releaseLock();}
    throw new Error('Incorrect email or password.');
  }
  cache.remove(failureKey);
  if(needsUpgrade){
    const newSalt=Utilities.getUuid()+Utilities.getUuid(),newHash=writerPasswordHash_(secret,newSalt);
    account.version+=1;
    const sheet=getWriterAccountsSheet_();
    sheet.getRange(account.row,5,1,2).setValues([[newSalt,newHash]]);
    sheet.getRange(account.row,11).setValue(account.version);
  }
  const session=Utilities.getUuid()+Utilities.getUuid();
  cache.put('scribhana_writer_'+session,String(account.row)+'|'+String(account.version),AUTH_SESSION_TTL_SECONDS_);
  return {token:session,name:account.name,writerId:account.writerId,mustChangePassword:account.mustChange,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}

function writerChangePassword(token,newPassword){
  const account=writerSessionAccount_(token),password=String(newPassword||'');
  if(password.length<12||password.length>128)throw new Error('Your new password must be between 12 and 128 characters.');
  const sheet=getWriterAccountsSheet_(),row=sheet.getRange(account.row,1,1,11).getValues()[0];
  if(String(row[6]).toUpperCase()!=='TRUE')throw new Error('Your password has already been changed.');
  const sameAsInitial=String(row[5]).indexOf('pbkdf2-sha256$')===0?securityVerifyPassword_(password,String(row[4]),String(row[5])):writerLegacyPasswordHash_(password,String(row[4]))===String(row[5]);
  if(sameAsInitial)throw new Error('Choose a password different from your initial password.');
  const salt=Utilities.getUuid()+Utilities.getUuid(),hash=writerPasswordHash_(password,salt),nextVersion=Number(row[10]||1)+1;
  sheet.getRange(account.row,5,1,3).setValues([[salt,hash,false]]);
  sheet.getRange(account.row,11).setValue(nextVersion);
  CacheService.getScriptCache().remove('scribhana_writer_'+String(token||''));
  const nextToken=Utilities.getUuid()+Utilities.getUuid();
  CacheService.getScriptCache().put('scribhana_writer_'+nextToken,String(account.row)+'|'+String(nextVersion),AUTH_SESSION_TTL_SECONDS_);
  return {ok:true,token:nextToken,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function writerLogout(token){CacheService.getScriptCache().remove('scribhana_writer_'+String(token||''));return {ok:true};}


// ── Writer workspace: assignments, work uploads and feedback ──
function getWriterTasksSheet_() {
  const book=getSubmissionsSheet_().getParent();
  let sheet=book.getSheetByName('Writer Tasks');
  if(!sheet){sheet=book.insertSheet('Writer Tasks');sheet.appendRow(['Task ID','Writer ID','Writer Email','Title','Instructions','Due Date','Status','Created At']);sheet.setFrozenRows(1);}
  return sheet;
}
function getWriterWorkSheet_() {
  const book=getSubmissionsSheet_().getParent();
  let sheet=book.getSheetByName('Writer Work');
  if(!sheet){sheet=book.insertSheet('Writer Work');sheet.appendRow(['Submission ID','Task ID','Writer ID','Writer Email','Submitted At','Note','File Name','Drive File URL','Status','Feedback']);sheet.setFrozenRows(1);}
  return sheet;
}
function writerSessionAccount_(token){
  const value=CacheService.getScriptCache().get('scribhana_writer_'+String(token||''));
  if(!value)throw new Error('Your session has expired. Please sign in again.');
  const parts=String(value).split('|'),rowNumber=Number(parts[0]),version=Number(parts[1]||0),sheet=getWriterAccountsSheet_();
  if(rowNumber<2||rowNumber>sheet.getLastRow())throw new Error('Your session is no longer valid. Please sign in again.');
  const row=sheet.getRange(rowNumber,1,1,11).getValues()[0];
  if(String(row[7]).toUpperCase()!=='TRUE')throw new Error('This writer account is inactive.');
  if(version!==Number(row[10]||1))throw new Error('Your session has been revoked. Please sign in again.');
  return {row:rowNumber,version:version,writerId:String(row[9]||''),name:String(row[2]||''),email:String(row[3]||'')};
}
function writerGetWorkspace(token) {
  const account=writerSessionAccount_(token);
  const taskSheet=getWriterTasksSheet_(), workSheet=getWriterWorkSheet_();
  const tasks=taskSheet.getLastRow()>1?taskSheet.getRange(2,1,taskSheet.getLastRow()-1,8).getValues():[];
  const works=workSheet.getLastRow()>1?workSheet.getRange(2,1,workSheet.getLastRow()-1,10).getValues():[];
  const ownWorks=works.filter(r=>String(r[2])===account.writerId).map(r=>({
    submissionId:String(r[0]),taskId:String(r[1]),submittedAt:r[4] instanceof Date?r[4].toISOString():String(r[4]||''),
    note:String(r[5]||''),fileName:String(r[6]||''),fileUrl:String(r[7]||''),status:String(r[8]||'Submitted'),feedback:String(r[9]||'')
  })).reverse();
  const latest={};ownWorks.forEach(w=>{if(!latest[w.taskId])latest[w.taskId]=w;});
  const ownTasks=tasks.filter(r=>String(r[1])===account.writerId).map(r=>({
    taskId:String(r[0]),title:String(r[3]||''),instructions:String(r[4]||''),
    dueDate:r[5] instanceof Date?Utilities.formatDate(r[5],Session.getScriptTimeZone(),'yyyy-MM-dd'):String(r[5]||''),
    status:latest[String(r[0])]?latest[String(r[0])].status:String(r[6]||'Assigned'),
    feedback:latest[String(r[0])]?latest[String(r[0])].feedback:'',
    latestSubmission:latest[String(r[0])]||null
  })).reverse();
  return {writer:{writerId:account.writerId,name:account.name,email:account.email},tasks:ownTasks,submissions:ownWorks};
}
function adminCreateWriterTask(token,email,title,instructions,dueDate) {
  requireAdmin_(token);
  const address=String(email||'').trim().toLowerCase();
  const taskTitle=clean(title,120),brief=clean(instructions,4000),due=String(dueDate||'').trim();
  if(!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(address)) throw new Error('Choose a valid writer login email.');
  if(!taskTitle) throw new Error('Enter a task title.');
  if(!brief) throw new Error('Add the task instructions.');
  if(due&&!/^\d{4}-\d{2}-\d{2}$/.test(due)) throw new Error('Choose a valid due date.');
  const accounts=getWriterAccountsSheet_(),rows=accounts.getDataRange().getDisplayValues();
  const writer=rows.slice(1).find(r=>String(r[3]||'').toLowerCase()===address&&String(r[7]).toUpperCase()==='TRUE');
  if(!writer) throw new Error('No active writer account was found for that email.');
  const id='TSK-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  getWriterTasksSheet_().appendRow([id,String(writer[9]),address,taskTitle,brief,due,'Assigned',new Date()]);
  return {ok:true,taskId:id};
}
function writerSubmitWork(token,taskId,note,file) {
  const account=writerSessionAccount_(token),id=String(taskId||'').trim();
  const taskSheet=getWriterTasksSheet_(),taskRows=taskSheet.getDataRange().getDisplayValues();
  const index=taskRows.findIndex((r,i)=>i>0&&String(r[0])===id&&String(r[1])===account.writerId);
  if(index<1) throw new Error('That assignment was not found in your workspace.');
  if(!file||!file.data) throw new Error('Attach your completed work before submitting.');
  const name=safeFileName_(clean(file.name,100)||'writer-work',100);
  const ext=name.includes('.')?name.split('.').pop().toLowerCase():'';
  const allowed=['pdf','doc','docx','png','jpg','jpeg','ppt','pptx'];
  if(!allowed.includes(ext)) throw new Error('Upload a PDF, DOC, DOCX, PNG, JPG, JPEG, PPT or PPTX file.');
  const encoded=String(file.data||'');
  if(!encoded||encoded.length>Math.ceil(MAX_FILE_BYTES*4/3)+8) throw new Error('The file must be 10 MB or smaller.');
  let bytes;try{bytes=Utilities.base64Decode(encoded);}catch(err){throw new Error('The uploaded file is invalid.');}
  if(!bytes.length||bytes.length>MAX_FILE_BYTES||!validFileSignature_(bytes,ext)) throw new Error('The file content does not match its file type, or it exceeds 10 MB.');
  const mime={pdf:'application/pdf',png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg',doc:'application/msword',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',ppt:'application/vnd.ms-powerpoint',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation'};
  const root=getOrCreateFolder('Scribhana Writer Work');lockDownFolder_(root);
  const folder=getOrCreateChildFolder(root,account.writerId);lockDownFolder_(folder);
  const saved=folder.createFile(Utilities.newBlob(bytes,mime[ext],name));lockDownFile_(saved);
  const submissionId='WRS-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  getWriterWorkSheet_().appendRow([submissionId,id,account.writerId,account.email,new Date(),sheetSafe_(clean(note,1500)),name,saved.getUrl(),'Submitted','']);
  taskSheet.getRange(index+1,7).setValue('Submitted');
  return {ok:true,submissionId:submissionId};
}
function adminListWriterWorkSubmissions(token) {
  requireAdmin_(token);
  const sheet=getWriterWorkSheet_();
  if(sheet.getLastRow()<2) return [];
  return sheet.getRange(2,1,sheet.getLastRow()-1,10).getValues().map(r=>({
    submissionId:String(r[0]),taskId:String(r[1]),writerId:String(r[2]),email:String(r[3]),
    submittedAt:r[4] instanceof Date?r[4].toISOString():String(r[4]||''),note:String(r[5]||''),
    fileName:String(r[6]||''),fileUrl:String(r[7]||''),status:String(r[8]||'Submitted'),feedback:String(r[9]||'')
  })).reverse();
}
function adminSetWriterWorkFeedback(token,submissionId,feedback) {
  requireAdmin_(token);
  const sheet=getWriterWorkSheet_(),rows=sheet.getDataRange().getDisplayValues(),id=String(submissionId||'');
  const index=rows.findIndex((r,i)=>i>0&&String(r[0])===id);
  if(index<1) throw new Error('Writer submission not found.');
  sheet.getRange(index+1,9,1,2).setValues([['Reviewed',sheetSafe_(clean(feedback,2000))]]);
  const taskId=String(rows[index][1]||''),tasks=getWriterTasksSheet_(),taskRows=tasks.getDataRange().getDisplayValues();
  const taskIndex=taskRows.findIndex((r,i)=>i>0&&String(r[0])===taskId);
  if(taskIndex>0) tasks.getRange(taskIndex+1,7).setValue('Reviewed');
  return {ok:true};
}
)[1])>SECURITY_PBKDF2_ITERATIONS_;
    }else{valid=writerLegacyPasswordHash_(secret,account.salt)===account.hash;needsUpgrade=valid;}
  }
  if(!valid){
    lock.waitLock(10000);
    try{cache.put(failureKey,String(Number(cache.get(failureKey)||0)+1),900);}
    finally{lock.releaseLock();}
    throw new Error('Incorrect email or password.');
  }
  cache.remove(failureKey);
  if(needsUpgrade){
    const newSalt=Utilities.getUuid()+Utilities.getUuid(),newHash=writerPasswordHash_(secret,newSalt);
    account.version+=1;
    const sheet=getWriterAccountsSheet_();
    sheet.getRange(account.row,5,1,2).setValues([[newSalt,newHash]]);
    sheet.getRange(account.row,11).setValue(account.version);
  }
  const session=Utilities.getUuid()+Utilities.getUuid();
  cache.put('scribhana_writer_'+session,String(account.row)+'|'+String(account.version),AUTH_SESSION_TTL_SECONDS_);
  return {token:session,name:account.name,writerId:account.writerId,mustChangePassword:account.mustChange,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}

function writerChangePassword(token,newPassword){
  const account=writerSessionAccount_(token),password=String(newPassword||'');
  if(password.length<12||password.length>128)throw new Error('Your new password must be between 12 and 128 characters.');
  const sheet=getWriterAccountsSheet_(),row=sheet.getRange(account.row,1,1,11).getValues()[0];
  if(String(row[6]).toUpperCase()!=='TRUE')throw new Error('Your password has already been changed.');
  const sameAsInitial=String(row[5]).indexOf('pbkdf2-sha256$')===0?securityVerifyPassword_(password,String(row[4]),String(row[5])):writerLegacyPasswordHash_(password,String(row[4]))===String(row[5]);
  if(sameAsInitial)throw new Error('Choose a password different from your initial password.');
  const salt=Utilities.getUuid()+Utilities.getUuid(),hash=writerPasswordHash_(password,salt),nextVersion=Number(row[10]||1)+1;
  sheet.getRange(account.row,5,1,3).setValues([[salt,hash,false]]);
  sheet.getRange(account.row,11).setValue(nextVersion);
  CacheService.getScriptCache().remove('scribhana_writer_'+String(token||''));
  const nextToken=Utilities.getUuid()+Utilities.getUuid();
  CacheService.getScriptCache().put('scribhana_writer_'+nextToken,String(account.row)+'|'+String(nextVersion),AUTH_SESSION_TTL_SECONDS_);
  return {ok:true,token:nextToken,expiresIn:AUTH_SESSION_TTL_SECONDS_};
}
function writerLogout(token){CacheService.getScriptCache().remove('scribhana_writer_'+String(token||''));return {ok:true};}


// ── Writer workspace: assignments, work uploads and feedback ──
function getWriterTasksSheet_() {
  const book=getSubmissionsSheet_().getParent();
  let sheet=book.getSheetByName('Writer Tasks');
  if(!sheet){sheet=book.insertSheet('Writer Tasks');sheet.appendRow(['Task ID','Writer ID','Writer Email','Title','Instructions','Due Date','Status','Created At']);sheet.setFrozenRows(1);}
  return sheet;
}
function getWriterWorkSheet_() {
  const book=getSubmissionsSheet_().getParent();
  let sheet=book.getSheetByName('Writer Work');
  if(!sheet){sheet=book.insertSheet('Writer Work');sheet.appendRow(['Submission ID','Task ID','Writer ID','Writer Email','Submitted At','Note','File Name','Drive File URL','Status','Feedback']);sheet.setFrozenRows(1);}
  return sheet;
}
function writerSessionAccount_(token){
  const value=CacheService.getScriptCache().get('scribhana_writer_'+String(token||''));
  if(!value)throw new Error('Your session has expired. Please sign in again.');
  const parts=String(value).split('|'),rowNumber=Number(parts[0]),version=Number(parts[1]||0),sheet=getWriterAccountsSheet_();
  if(rowNumber<2||rowNumber>sheet.getLastRow())throw new Error('Your session is no longer valid. Please sign in again.');
  const row=sheet.getRange(rowNumber,1,1,11).getValues()[0];
  if(String(row[7]).toUpperCase()!=='TRUE')throw new Error('This writer account is inactive.');
  if(version!==Number(row[10]||1))throw new Error('Your session has been revoked. Please sign in again.');
  return {row:rowNumber,version:version,writerId:String(row[9]||''),name:String(row[2]||''),email:String(row[3]||'')};
}
function writerGetWorkspace(token) {
  const account=writerSessionAccount_(token);
  const taskSheet=getWriterTasksSheet_(), workSheet=getWriterWorkSheet_();
  const tasks=taskSheet.getLastRow()>1?taskSheet.getRange(2,1,taskSheet.getLastRow()-1,8).getValues():[];
  const works=workSheet.getLastRow()>1?workSheet.getRange(2,1,workSheet.getLastRow()-1,10).getValues():[];
  const ownWorks=works.filter(r=>String(r[2])===account.writerId).map(r=>({
    submissionId:String(r[0]),taskId:String(r[1]),submittedAt:r[4] instanceof Date?r[4].toISOString():String(r[4]||''),
    note:String(r[5]||''),fileName:String(r[6]||''),fileUrl:String(r[7]||''),status:String(r[8]||'Submitted'),feedback:String(r[9]||'')
  })).reverse();
  const latest={};ownWorks.forEach(w=>{if(!latest[w.taskId])latest[w.taskId]=w;});
  const ownTasks=tasks.filter(r=>String(r[1])===account.writerId).map(r=>({
    taskId:String(r[0]),title:String(r[3]||''),instructions:String(r[4]||''),
    dueDate:r[5] instanceof Date?Utilities.formatDate(r[5],Session.getScriptTimeZone(),'yyyy-MM-dd'):String(r[5]||''),
    status:latest[String(r[0])]?latest[String(r[0])].status:String(r[6]||'Assigned'),
    feedback:latest[String(r[0])]?latest[String(r[0])].feedback:'',
    latestSubmission:latest[String(r[0])]||null
  })).reverse();
  return {writer:{writerId:account.writerId,name:account.name,email:account.email},tasks:ownTasks,submissions:ownWorks};
}
function adminCreateWriterTask(token,email,title,instructions,dueDate) {
  requireAdmin_(token);
  const address=String(email||'').trim().toLowerCase();
  const taskTitle=clean(title,120),brief=clean(instructions,4000),due=String(dueDate||'').trim();
  if(!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(address)) throw new Error('Choose a valid writer login email.');
  if(!taskTitle) throw new Error('Enter a task title.');
  if(!brief) throw new Error('Add the task instructions.');
  if(due&&!/^\d{4}-\d{2}-\d{2}$/.test(due)) throw new Error('Choose a valid due date.');
  const accounts=getWriterAccountsSheet_(),rows=accounts.getDataRange().getDisplayValues();
  const writer=rows.slice(1).find(r=>String(r[3]||'').toLowerCase()===address&&String(r[7]).toUpperCase()==='TRUE');
  if(!writer) throw new Error('No active writer account was found for that email.');
  const id='TSK-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  getWriterTasksSheet_().appendRow([id,String(writer[9]),address,taskTitle,brief,due,'Assigned',new Date()]);
  return {ok:true,taskId:id};
}
function writerSubmitWork(token,taskId,note,file) {
  const account=writerSessionAccount_(token),id=String(taskId||'').trim();
  const taskSheet=getWriterTasksSheet_(),taskRows=taskSheet.getDataRange().getDisplayValues();
  const index=taskRows.findIndex((r,i)=>i>0&&String(r[0])===id&&String(r[1])===account.writerId);
  if(index<1) throw new Error('That assignment was not found in your workspace.');
  if(!file||!file.data) throw new Error('Attach your completed work before submitting.');
  const name=safeFileName_(clean(file.name,100)||'writer-work',100);
  const ext=name.includes('.')?name.split('.').pop().toLowerCase():'';
  const allowed=['pdf','doc','docx','png','jpg','jpeg','ppt','pptx'];
  if(!allowed.includes(ext)) throw new Error('Upload a PDF, DOC, DOCX, PNG, JPG, JPEG, PPT or PPTX file.');
  const encoded=String(file.data||'');
  if(!encoded||encoded.length>Math.ceil(MAX_FILE_BYTES*4/3)+8) throw new Error('The file must be 10 MB or smaller.');
  let bytes;try{bytes=Utilities.base64Decode(encoded);}catch(err){throw new Error('The uploaded file is invalid.');}
  if(!bytes.length||bytes.length>MAX_FILE_BYTES||!validFileSignature_(bytes,ext)) throw new Error('The file content does not match its file type, or it exceeds 10 MB.');
  const mime={pdf:'application/pdf',png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg',doc:'application/msword',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',ppt:'application/vnd.ms-powerpoint',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation'};
  const root=getOrCreateFolder('Scribhana Writer Work');lockDownFolder_(root);
  const folder=getOrCreateChildFolder(root,account.writerId);lockDownFolder_(folder);
  const saved=folder.createFile(Utilities.newBlob(bytes,mime[ext],name));lockDownFile_(saved);
  const submissionId='WRS-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  getWriterWorkSheet_().appendRow([submissionId,id,account.writerId,account.email,new Date(),sheetSafe_(clean(note,1500)),name,saved.getUrl(),'Submitted','']);
  taskSheet.getRange(index+1,7).setValue('Submitted');
  return {ok:true,submissionId:submissionId};
}
function adminListWriterWorkSubmissions(token) {
  requireAdmin_(token);
  const sheet=getWriterWorkSheet_();
  if(sheet.getLastRow()<2) return [];
  return sheet.getRange(2,1,sheet.getLastRow()-1,10).getValues().map(r=>({
    submissionId:String(r[0]),taskId:String(r[1]),writerId:String(r[2]),email:String(r[3]),
    submittedAt:r[4] instanceof Date?r[4].toISOString():String(r[4]||''),note:String(r[5]||''),
    fileName:String(r[6]||''),fileUrl:String(r[7]||''),status:String(r[8]||'Submitted'),feedback:String(r[9]||'')
  })).reverse();
}
function adminSetWriterWorkFeedback(token,submissionId,feedback) {
  requireAdmin_(token);
  const sheet=getWriterWorkSheet_(),rows=sheet.getDataRange().getDisplayValues(),id=String(submissionId||'');
  const index=rows.findIndex((r,i)=>i>0&&String(r[0])===id);
  if(index<1) throw new Error('Writer submission not found.');
  sheet.getRange(index+1,9,1,2).setValues([['Reviewed',sheetSafe_(clean(feedback,2000))]]);
  const taskId=String(rows[index][1]||''),tasks=getWriterTasksSheet_(),taskRows=tasks.getDataRange().getDisplayValues();
  const taskIndex=taskRows.findIndex((r,i)=>i>0&&String(r[0])===taskId);
  if(taskIndex>0) tasks.getRange(taskIndex+1,7).setValue('Reviewed');
  return {ok:true};
}
