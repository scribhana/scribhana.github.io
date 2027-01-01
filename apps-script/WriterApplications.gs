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
    return Object.assign({}, item, {decision: review.decision || 'Pending', reviewedAt: review.reviewedAt || ''});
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
