const SECTIONS = {
  music: 'Music', art: 'Art style', menu: 'Main menu', settings: 'Settings & navigation',
  cars: 'Cars / characters', tracks: 'Tracks', difficulty_fairness: 'Difficulty fairness',
  controls: 'Controls & handling', racing: 'Race experience', performance: 'Technical experience',
  intuitive: 'Intuitiveness'
};
const FIELDS = {
  player: 'Player', minutes: 'Minutes played', build: 'Build', score: 'Score / 100',
  difficulty: 'Difficulty selected', input: 'Input', modes: 'Modes',
  ...Object.fromEntries(Object.entries(SECTIONS).flatMap(([key, label]) =>
    [[key, label + ' / 5'], [key + '_comment', label + ' comments']])),
  replay: 'Would play again', fun: 'Most fun', not_fun: 'Least fun', stop_reason: 'Reason for stopping',
  changes: 'Suggested changes', secrets: 'Secrets found', secret_notes: 'Secret notes',
  raw_notes: 'Session notes', score_reason: 'Score explanation', other: 'Other feedback'
};
const ISSUE_FIELDS = ['type', 'category', 'severity', 'description'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Super Street Racer 2 Playtest');
}

function sheet_(book, name, headers) {
  const existing = book.getSheetByName(name);
  if (existing) return existing;
  const sheet = book.insertSheet(name);
  if (sheet.getMaxColumns() < headers.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), headers.length - sheet.getMaxColumns());
  }
  sheet.appendRow(headers);
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, headers.length).setBackground('#18212d').setFontColor('#ffffff').setFontWeight('bold');
  return sheet;
}

function cell_(value) {
  return typeof value === 'string' && /^[\s\uFEFF]*[=+@-]/.test(value) ? "'" + value : value;
}

function csv_(rows, name) {
  const content = rows.map(row => row.map(value =>
    '"' + String(cell_(value)).replace(/"/g, '""') + '"').join(',')).join('\r\n');
  return Utilities.newBlob('\uFEFF' + content, 'text/csv', name);
}

function submitQuestionnaire(data) {
  if (!data || !/^[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}$/i.test(data.submission_id || '')) {
    return {ok: false, error: 'Invalid response ID. Save a copy and reload the questionnaire.'};
  }
  const id = data.submission_id.toLowerCase();
  const answers = Object.keys(FIELDS).map(key => String(data[key] ?? '').trim().slice(0, 20000));
  const [player, minutes, build, score] = answers;
  if (!player || !build || !/^\d+$/.test(minutes) || +minutes < 1 || +minutes > 100000 ||
      !/^\d+$/.test(score) || +score > 100) {
    return {ok: false, error: 'Check your name, build, minutes played and score.'};
  }
  answers[1] = +minutes;
  answers[3] = +score;
  const issues = (Array.isArray(data.issues) ? data.issues.slice(0, 40) : [])
    .map(issue => ISSUE_FIELDS.map(key => String(issue?.[key] ?? '').trim().slice(0, key === 'description' ? 4000 : 120)))
    .filter(issue => issue[3]);
  const props = PropertiesService.getScriptProperties();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const book = SpreadsheetApp.openById(props.getProperty('SPREADSHEET_ID'));
    const responses = sheet_(book, 'Responses', ['Response ID', 'Submitted UTC', 'Email status', ...Object.values(FIELDS)]);
    const issueSheet = sheet_(book, 'Issues', ['Response ID', 'Issue #', 'Type', 'Category', 'Impact', 'Description']);
    const existing = responses.getRange(1, 1, responses.getLastRow()).createTextFinder(id).matchEntireCell(true).findNext();
    if (!existing) {
      const orphanedIssues = issueSheet.getRange(1, 1, issueSheet.getLastRow())
        .createTextFinder(id).matchEntireCell(true).findAll();
      orphanedIssues.sort((a, b) => b.getRow() - a.getRow())
        .forEach(cell => issueSheet.deleteRow(cell.getRow()));
    }
    if (!existing && issues.length) {
      const rows = issues.map((issue, i) => [id, i + 1, ...issue.map(cell_)]);
      const first = issueSheet.getLastRow() + 1;
      const overflow = first + rows.length - 1 - issueSheet.getMaxRows();
      if (overflow > 0) issueSheet.insertRowsAfter(issueSheet.getMaxRows(), overflow);
      issueSheet.getRange(first, 1, rows.length, rows[0].length).setValues(rows);
    }
    if (!existing) responses.appendRow([id, new Date().toISOString(), 'Pending', ...answers.map(cell_)]);
    SpreadsheetApp.flush();
    const row = existing ? existing.getRow() : responses.getLastRow();
    if (responses.getRange(row, 3).getValue() === 'Sent') return {ok: true, id};
    const sent = sendResponse_(responses, issueSheet, row);
    return {ok: true, id, pending: !sent};
  } finally {
    lock.releaseLock();
  }
}

function sendResponse_(responses, issues, row) {
  const status = responses.getRange(row, 3);
  try {
    const responseRows = responses.getDataRange().getDisplayValues();
    const issueRows = issues.getDataRange().getDisplayValues();
    const [id, submitted, , ...answers] = responseRows[row - 1];
    const summary = answers.flatMap((value, index) =>
      value ? [Object.values(FIELDS)[index] + ': ' + value] : []).join('\n\n');
    const reportedIssues = issueRows.slice(1).filter(issue => issue[0] === id)
      .map(([, number, type, category, severity, description]) =>
        number + '. ' + category + ' | ' + severity + ' | ' + type + '\n' + description).join('\n\n');
    const body = 'Response: ' + id + '\nSubmitted UTC: ' + submitted + '\n\n' + summary +
      '\n\nReported issues\n' + (reportedIssues || 'None entered.');
    MailApp.sendEmail({
      to: PropertiesService.getScriptProperties().getProperty('RECIPIENT'),
      subject: 'SSR2 playtest response ' + id.slice(0, 8),
      body: body.slice(0, 100000),
      attachments: [
        csv_(responseRows.map(([key, time, , ...values]) => [key, time, ...values]), 'SSR2-All-Responses.csv'),
        csv_(issueRows, 'SSR2-All-Issues.csv')
      ]
    });
    status.setValue('Sent');
    SpreadsheetApp.flush();
    return true;
  } catch (error) {
    console.error('Email delivery failed for response row ' + row, error.message);
    return false;
  }
}

function retryPendingEmails_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  try {
    const book = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID'));
    const responses = book.getSheetByName('Responses');
    const issues = book.getSheetByName('Issues');
    if (!responses || !issues || responses.getLastRow() < 2) return;
    const pending = responses.getRange(2, 3, responses.getLastRow() - 1, 1)
      .createTextFinder('Pending').matchEntireCell(true).findAll();
    for (const cell of pending.slice(0, 10)) {
      if (MailApp.getRemainingDailyQuota() < 1 || !sendResponse_(responses, issues, cell.getRow())) break;
    }
  } finally {
    lock.releaseLock();
  }
}

function installEmailRetry_() {
  if (!ScriptApp.getProjectTriggers().some(trigger => trigger.getHandlerFunction() === 'retryPendingEmails_')) {
    ScriptApp.newTrigger('retryPendingEmails_').timeBased().everyHours(1).create();
  }
}

function configureQuestionnaire() {
  const book = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID'));
  sheet_(book, 'Responses', ['Response ID', 'Submitted UTC', 'Email status', ...Object.values(FIELDS)]);
  sheet_(book, 'Issues', ['Response ID', 'Issue #', 'Type', 'Category', 'Impact', 'Description']);
  installEmailRetry_();
  console.log('Spreadsheet ready. Remaining daily email quota: ' + MailApp.getRemainingDailyQuota());
}
