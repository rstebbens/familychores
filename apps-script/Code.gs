/**
 * Family Chores backend.
 * Runs as a Google Apps Script web application bound to the family spreadsheet.
 * Parent PIN is stored as a salted hash in Script Properties.
 */

const SHEET_ID = '1zKPw9gjkloEmlNGhQlxpZAlA3Wy5_FA7qw8JiNNfbxk';
const SHEETS = {
  log: 'Daily Log',
  chores: 'Chore Settings',
  leave: 'Leave Days',
  bonuses: 'Bonus Tasks'
};
const ZONE = 'Europe/London';

function tab(name) {
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(name);
  if (!sheet) throw Error('Missing tab: ' + name);
  return sheet;
}

function digest(value) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, value)
    .map(byte => ('0' + (byte & 255).toString(16)).slice(-2))
    .join('');
}

function setParentPin() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    'Parent PIN',
    'Enter a new 6-8 digit PIN',
    ui.ButtonSet.OK_CANCEL
  );

  if (response.getSelectedButton() !== ui.Button.OK) return;

  const pin = response.getResponseText().trim();
  if (!/^\d{6,8}$/.test(pin)) {
    ui.alert('Use 6-8 digits');
    return;
  }

  const salt = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperties({
    PIN_SALT: salt,
    PIN_HASH: digest(salt + ':' + pin)
  });

  ui.alert('PIN saved.');
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Family Chores')
    .addItem('Set/change parent PIN', 'setParentPin')
    .addToUi();
}

function auth(pin) {
  const properties = PropertiesService.getScriptProperties();
  const salt = properties.getProperty('PIN_SALT');
  const expectedHash = properties.getProperty('PIN_HASH');

  if (!expectedHash || digest(salt + ':' + String(pin)) !== expectedHash) {
    throw Error('Incorrect PIN');
  }
}

function today() {
  return Utilities.formatDate(new Date(), ZONE, 'yyyy-MM-dd');
}

function dateOk(value) {
  if (
    !/^\d{4}-\d{2}-\d{2}$/.test(value) ||
    isNaN(Date.parse(value)) ||
    new Date(value + 'T12:00:00Z').toISOString().slice(0, 10) !== value
  ) {
    throw Error('Invalid date');
  }

  return value;
}

function chores() {
  return tab(SHEETS.chores)
    .getDataRange()
    .getValues()
    .slice(1)
    .filter(row =>
      row[0] &&
      (row[4] === true || String(row[4]).toLowerCase() === 'true')
    )
    .map(row => ({
      id: String(row[0]),
      name: String(row[1]),
      weight: Number(row[3])
    }));
}

function entries() {
  return tab(SHEETS.log)
    .getDataRange()
    .getValues()
    .slice(1)
    .filter(row => row[0])
    .map((row, index) => ({
      row: index + 2,
      id: String(row[0]),
      date: row[1] instanceof Date
        ? Utilities.formatDate(row[1], ZONE, 'yyyy-MM-dd')
        : String(row[1]),
      child: String(row[2]),
      choreId: String(row[3]),
      chore: String(row[4]),
      status: String(row[5]),
      submittedAt: String(row[6] || ''),
      reviewedAt: String(row[7] || '')
    }));
}


function optionalTab(name, headers) {
  const book = SpreadsheetApp.openById(SHEET_ID);
  let sheet = book.getSheetByName(name);
  if (!sheet) {
    sheet = book.insertSheet(name);
    sheet.appendRow(headers);
  }
  return sheet;
}
function leaveSheet() { return optionalTab(SHEETS.leave, ['Date', 'Child', 'Created At']); }
function bonusSheet() { return optionalTab(SHEETS.bonuses, ['ID', 'Child', 'Task', 'Amount', 'Status', 'Destination', 'Created At', 'Submitted At', 'Reviewed At']); }
function englandWalesBankHolidays(year) {
  // Calculated locally: no external-request permission required.
  function iso(d) { return Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd'); }
  function utc(m, day) { return new Date(Date.UTC(year, m - 1, day)); }
  function observed(d) {
    const day = d.getUTCDay();
    if (day === 6) d.setUTCDate(d.getUTCDate() + 2);
    if (day === 0) d.setUTCDate(d.getUTCDate() + 1);
    return d;
  }
  function firstMonday(month) {
    const d = utc(month, 1);
    d.setUTCDate(1 + (8 - d.getUTCDay()) % 7);
    return d;
  }
  function lastMonday(month) {
    const d = utc(month + 1, 0);
    d.setUTCDate(d.getUTCDate() - (d.getUTCDay() + 6) % 7);
    return d;
  }
  // Gregorian computus for Easter Sunday.
  const a = year % 19, b = Math.floor(year / 100), c = year % 100;
  const d = Math.floor(b / 4), e = b % 4;
  const f = Math.floor((b + 8) / 25), g = Math.floor((b - f + 1) / 3);
  const h = (19 * a + b - d - g + 15) % 30;
  const i = Math.floor(c / 4), k = c % 4;
  const l = (32 + 2 * e + 2 * i - h - k) % 7;
  const m = Math.floor((a + 11 * h + 22 * l) / 451);
  const easterMonth = Math.floor((h + l - 7 * m + 114) / 31);
  const easterDay = ((h + l - 7 * m + 114) % 31) + 1;
  const easter = utc(easterMonth, easterDay);
  const goodFriday = new Date(easter.getTime() - 2 * 86400000);
  const easterMonday = new Date(easter.getTime() + 86400000);
  const christmas = observed(utc(12, 25));
  const boxing = utc(12, 26);
  // If Boxing Day falls on a weekend or the observed Christmas day,
  // use the next available weekday.
  while (boxing.getUTCDay() === 0 || boxing.getUTCDay() === 6 || iso(boxing) === iso(christmas)) {
    boxing.setUTCDate(boxing.getUTCDate() + 1);
  }
  return [observed(utc(1, 1)), goodFriday, easterMonday,
    firstMonday(5), lastMonday(5), lastMonday(8), christmas, boxing].map(iso).sort();
}
function annualLeaveDates(year) {
  return leaveSheet().getDataRange().getValues().slice(1)
    .filter(row => String(row[1]) === 'James')
    .map(row => row[0] instanceof Date ? Utilities.formatDate(row[0], ZONE, 'yyyy-MM-dd') : String(row[0]))
    .filter(date => date.startsWith(String(year) + '-'));
}
function leaveDates(month) {
  const year = Number(month.slice(0, 4));
  return Array.from(new Set(annualLeaveDates(year).filter(date => date.startsWith(month))
    .concat(englandWalesBankHolidays(year).filter(date => date.startsWith(month))))).sort();
}
function leaveAllowance(year) {
  const holidays = englandWalesBankHolidays(year);
  const used = annualLeaveDates(year).filter(date => !holidays.includes(date)).length;
  return {year:year, allowance:25, used:used, remaining:Math.max(0,25-used), bankHolidays:holidays};
}
function bonusTasks(month) {
  return bonusSheet().getDataRange().getValues().slice(1).filter(row => row[0] && String(row[1]) === 'James')
    .map(row => ({id:String(row[0]), name:String(row[2]), amount:Number(row[3]), status:String(row[4]), destination:String(row[5] || ''), created:String(row[6] || '')}))
    .filter(task => task.created.slice(0, 7) === month);
}
function apiSetLeave(pin, date, enabled) {
  auth(pin);
  dateOk(date);
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const year = Number(date.slice(0, 4));
    if (englandWalesBankHolidays(year).includes(date)) throw Error('Already a bank holiday');
    const sheet = leaveSheet();
    const rows = sheet.getDataRange().getValues();
    const matches = [];
    for (let i = 1; i < rows.length; i++) {
      const d = rows[i][0] instanceof Date ? Utilities.formatDate(rows[i][0], ZONE, 'yyyy-MM-dd') : String(rows[i][0]);
      if (d === date && String(rows[i][1]) === 'James') matches.push(i + 1);
    }
    if (enabled && !matches.length) {
      if (annualLeaveDates(year).length >= 25) throw Error('Annual leave allowance exhausted (25 days)');
      sheet.appendRow([date, 'James', new Date().toISOString()]);
    }
    if (!enabled) for (const row of matches.reverse()) sheet.deleteRow(row);
    return {success:true};
  } finally { lock.releaseLock(); }
}
function apiCreateBonus(pin, name, amount) {
  auth(pin);
  name = String(name || '').trim();
  amount = Number(amount);
  if (!name || name.length > 120 || !Number.isFinite(amount) || amount <= 0 || amount > 100) throw Error('Enter a task and an amount between £0.01 and £100.');
  bonusSheet().appendRow([Utilities.getUuid(), 'James', name, Math.round(amount * 100) / 100, 'Open', '', new Date().toISOString(), '', '']);
  return {success:true};
}
function apiSubmitBonus(id, destination) {
  if (!['Cash','Savings'].includes(destination)) throw Error('Choose cash or savings');
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sheet = bonusSheet(), rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id) && String(rows[i][1]) === 'James') {
        if (String(rows[i][4]) !== 'Open') throw Error('Already submitted');
        sheet.getRange(i + 1, 5, 1, 4).setValues([['Pending', destination, rows[i][6], new Date().toISOString()]]);
        return {success:true};
      }
    }
    throw Error('Bonus task not found');
  } finally { lock.releaseLock(); }
}
function apiReviewBonus(pin, id, approved) {
  auth(pin);
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sheet = bonusSheet(), rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id) && String(rows[i][1]) === 'James') {
        if (String(rows[i][4]) !== 'Pending') throw Error('Bonus is not pending');
        sheet.getRange(i + 1, 5).setValue(approved ? 'Approved' : 'Rejected');
        sheet.getRange(i + 1, 9).setValue(new Date().toISOString());
        return {success:true};
      }
    }
    throw Error('Bonus not found');
  } finally { lock.releaseLock(); }
}

function monthData(month, privileged) {
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month)) {
    throw Error('Invalid month');
  }

  const monthlyEntries = entries().filter(entry =>
    entry.child === 'James' && entry.date.startsWith(month)
  );
  const activeChores = chores();
  const leave = leaveDates(month);
  const extras = bonusTasks(month);
  const [year, monthNumber] = month.split('-').map(Number);
  const lastDay = new Date(year, monthNumber, 0).getDate();
  const currentDate = today();

  let points = 0;
  let possible = 0;
  let pending = 0;

  for (const chore of activeChores) {
    let applicable = 0;
    let approved = 0;

    for (let day = 1; day <= lastDay; day++) {
      const date = month + '-' + String(day).padStart(2, '0');
      // Future dates still count towards the full month's possible chores.
      const entry = monthlyEntries.find(item =>
        item.date === date && item.choreId === chore.id
      );

      if (leave.includes(date) || (entry && entry.status === 'Not Needed')) continue;

      applicable++;
      if (entry && entry.status === 'Approved') approved++;
      if (entry && entry.status === 'Pending') pending++;
    }

    if (applicable) {
      points += chore.weight * approved / applicable;
      possible += chore.weight;
    }
  }

  const percentage = possible
    ? Math.round(10000 * points / possible) / 100
    : 0;
  // Only award the monthly bonus once the entire month has finished.
  const monthFinished = currentDate > month + '-' + String(lastDay).padStart(2, '0');
  const bonus = monthFinished && percentage >= 85 && pending === 0 ? 20 : 0;

  return {
    month,
    child: 'James',
    chores: activeChores,
    leaveDays: leave,
    leaveAllowance: leaveAllowance(year),
    bonusTasks: extras,
    entries: monthlyEntries.map(entry =>
      privileged
        ? entry
        : {
            date: entry.date,
            choreId: entry.choreId,
            status: entry.status
          }
    ),
    totals: {
      completionPercent: percentage,
      pocketMoney: Math.round(percentage * 20) / 100,
      bonusCash: extras.filter(t => t.status === 'Approved' && t.destination === 'Cash').reduce((n,t) => n + t.amount, 0),
      bonusSavings: extras.filter(t => t.status === 'Approved' && t.destination === 'Savings').reduce((n,t) => n + t.amount, 0),
      savingsBonus: bonus,
      guaranteedSavings: 50,
      totalSavings: 50 + bonus + extras.filter(t => t.status === 'Approved' && t.destination === 'Savings').reduce((n,t) => n + t.amount, 0),
      pendingApprovals: pending
    }
  };
}

function submit(date, choreId) {
  dateOk(date);
  if (date > today()) throw Error('Future date');

  if (leaveDates(date.slice(0, 7)).includes(date)) throw Error('This is an approved leave day');
  const chore = chores().find(item => item.id === choreId);
  if (!chore) throw Error('Unknown chore');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const alreadySubmitted = entries().some(entry =>
      entry.date === date &&
      entry.choreId === choreId &&
      entry.child === 'James'
    );
    if (alreadySubmitted) throw Error('Already submitted');

    tab(SHEETS.log).appendRow([
      Utilities.getUuid(),
      date,
      'James',
      chore.id,
      chore.name,
      'Pending',
      new Date().toISOString(),
      '',
      '',
      ''
    ]);

    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

function review(pin, decisions) {
  auth(pin);

  if (
    !Array.isArray(decisions) ||
    !decisions.length ||
    decisions.length > 200
  ) {
    throw Error('Invalid decisions');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const allEntries = entries();
    const seenIds = new Set();

    for (const decision of decisions) {
      if (
        !['Approved', 'Rejected', 'Not Needed'].includes(decision.status) ||
        seenIds.has(decision.id)
      ) {
        throw Error('Invalid decision');
      }

      seenIds.add(decision.id);
      const entry = allEntries.find(item => item.id === decision.id);
      if (!entry || entry.status !== 'Pending') {
        throw Error('Already reviewed or missing');
      }
    }

    const logSheet = tab(SHEETS.log);

    for (const decision of decisions) {
      const entry = allEntries.find(item => item.id === decision.id);

      // Columns F-J: status, submitted, reviewed, reviewer, notes.
      logSheet.getRange(entry.row, 6, 1, 5).setValues([[
        decision.status,
        entry.submittedAt,
        new Date().toISOString(),
        'Parent',
        String(decision.notes || '').slice(0, 250)
      ]]);
    }

    return { reviewed: decisions.length };
  } finally {
    lock.releaseLock();
  }
}

function doGet(event) {
  const params = event.parameter || {};

  if (params.page === 'summary') {
    return publicDashboardResponse(params.callback);
  }

  if (params.page === 'dashboard') {
    return HtmlService.createHtmlOutputFromFile('Dashboard')
      .setTitle('Family Chores · Dashboard')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (params.page === 'parent') {
    return HtmlService.createHtmlOutputFromFile('Parent')
      .setTitle('Family Chores · Parent');
  }

  if (params.page === 'child') {
    return HtmlService.createHtmlOutputFromFile('Child')
      .setTitle('Family Chores · James');
  }

  return HtmlService.createHtmlOutput(
    '<p>Open <a href="?page=child">James’s chores</a> ' +
    'or <a href="?page=parent">Parent sign-off</a>.</p>'
  );
}

// Functions called by google.script.run in the hosted HTML pages.
function apiMonth(month) {
  return monthData(month, false);
}

function apiSubmit(date, choreId) {
  return submit(date, choreId);
}

function apiParentMonth(pin, month) {
  auth(pin);
  return monthData(month, true);
}

function apiReview(pin, decisions) {
  return review(pin, decisions);
}

/**
 * Read-only overview for the public family dashboard.
 * Only returns counts, chore names and totals, never PINs or log IDs.
 */
function apiDashboard() {
  const date = today();
  const month = date.slice(0, 7);
  const data = monthData(month, false);
  const outstanding = data.leaveDays.includes(date) ? [] : data.chores.filter(chore =>
    !data.entries.some(entry =>
      entry.date === date && entry.choreId === chore.id
    )
  );

  return {
    completionPercent: data.totals.completionPercent,
    pocketMoney: data.totals.pocketMoney,
    bonusCash: data.totals.bonusCash,
    bonusSavings: data.totals.bonusSavings,
    leaveToday: data.leaveDays.includes(date),
    pendingApprovals: data.totals.pendingApprovals,
    totalSavings: data.totals.totalSavings,
    savingsBonus: data.totals.savingsBonus,
    outstanding: outstanding.map(chore => ({ name: chore.name })),
    bonusTasks: data.bonusTasks.filter(task => task.status === 'Open').map(task => ({name:task.name, amount:task.amount}))
  };
}

/**
 * Public, read-only JSONP endpoint for the GitHub Pages dashboard.
 *
 * Apps Script web apps redirect ContentService output to googleusercontent.com,
 * so ordinary cross-origin fetch() is unreliable without CORS headers.
 * A script tag can load JSONP without needing CORS or third-party cookies.
 *
 * Only the limited apiDashboard() summary is published. Never add PINs,
 * log identifiers, review notes or other private records to this response.
 */
function publicDashboardResponse(callback) {
  if (!/^[A-Za-z_$][\w$]{0,63}$/.test(String(callback || ''))) {
    return ContentService.createTextOutput('Invalid callback')
      .setMimeType(ContentService.MimeType.TEXT);
  }

  const summary = apiDashboard();
  const payload = JSON.stringify(summary)
    .replace(/</g, '\\u003c')
    .replace(/>/g, '\\u003e')
    .replace(/&/g, '\\u0026');

  return ContentService.createTextOutput(callback + '(' + payload + ');')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function paymentSheet_() {
  return optionalTab('Monthly Payments', ['Month','Type','Amount','Recorded At']);
}
function statement_(month) {
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month) || month < '2026-11' || month >= today().slice(0,7)) throw Error('Select a completed month from November 2026 onwards');
  const data = monthData(month,true), t = data.totals;
  const round = n => Math.round(n*100)/100;
  const cash = round(t.pocketMoney+t.bonusCash), savings = round(t.totalSavings);
  const rows = paymentSheet_().getDataRange().getValues().slice(1).filter(r => (r[0] instanceof Date ? Utilities.formatDate(r[0],ZONE,'yyyy-MM') : String(r[0])) === month);
  const paid = type => round(rows.filter(r=>r[1]===type).reduce((n,r)=>n+Number(r[2]),0));
  const cashPaid=paid('Cash'), savingsPaid=paid('Savings');
  return {month, totals:t, cash,savings,cashPaid,savingsPaid,cashDue:round(Math.max(0,cash-cashPaid)),savingsDue:round(Math.max(0,savings-savingsPaid)),pending:data.entries.filter(e=>e.status==='Pending').length+data.bonusTasks.filter(e=>e.status==='Pending').length};
}
function apiStatements(pin) {
  auth(pin);
  const result=[], current=today().slice(0,7);
  let year=2026, month=11;
  while (true) {
    const key=year+'-'+String(month).padStart(2,'0');
    if(key>=current) break;
    result.push(statement_(key));
    if(++month===13){month=1;year++;}
  }
  return result.reverse();
}
function apiRecordPayment(pin,month,type) {
  auth(pin);
  if(!['Cash','Savings'].includes(type)) throw Error('Invalid payment type');
  const lock=LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const s=statement_(month);
    if(s.pending) throw Error('Resolve pending approvals first');
    const amount=type==='Cash'?s.cashDue:s.savingsDue;
    if(amount<=0) throw Error('Nothing outstanding');
    paymentSheet_().appendRow([month,type,amount,new Date().toISOString()]);
    return {success:true};
  } finally {lock.releaseLock();}
}
