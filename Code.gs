const DB_PROPERTY = 'RPF_KGP_SPREADSHEET_ID';
const TZ = 'Asia/Kolkata';
const LINES = ['CTC Line', 'NWL Line', 'MDN Line', 'DLS'];
const CHECKS = ['Battery Box Closed', 'ABC OK', 'DV OK', 'Visible OK'];

// ★ Change this password any time you want
const EDIT_PASSWORD = 'RPF@KGP2026'; 

const SHEETS = {
  current: { name: 'Current_Stabled', headers: ['CoachNo','Category','SubCategory','CurrentLine','CurrentSince','FromStation','ArrivalTrainNo','ArrivalDateTime','LatestChecks','LatestRemarks','LastCheckedBy','CreatedAt','UpdatedAt'] },
  incoming: { name: 'Incoming_Log', headers: ['EventId','CoachNo','Category','SubCategory','Line','DateTime','FromStation','TrainLocoNo','Staff','ChecksJSON','Remarks','RecordedAt'] },
  outgoing: { name: 'Outgoing_Log', headers: ['EventId','CoachNo','Category','SubCategory','Line','DateTime','ToStation','TrainLocoNo','Staff','Remarks','RecordedAt'] },
  restabling: { name: 'Restabling_Log', headers: ['EventId','CoachNo','FromLine','ToLine','DateTime','Staff','ChecksJSON','Remarks','RecordedAt'] },
  inspections: { name: 'Inspection_Log', headers: ['InspectionId','CoachNo','EventType','Line','DateTime','Staff','BatteryBoxClosed','ABC','DV','Visible','ChecksJSON','Remarks','RecordedAt'] }
};

function doGet() {
  ensureDatabase_();
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('RPF Kharagpur – Coach Monitoring')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function setupSheets() {
  const ss = ensureDatabase_();
  return { ok: true, spreadsheetId: ss.getId(), spreadsheetUrl: ss.getUrl(), message: 'Database is ready.' };
}

function apiRequest(action, payload) {
  ensureDatabase_();
  payload = payload || {};
  if (action === 'init') return getInitData_();
  if (action === 'coachDetails') return getCoachDetails_(payload.coachNo);
  if (action === 'history') return getHistory_(payload);
  if (action === 'incoming') return withLock_(() => saveIncoming_(payload));
  if (action === 'restabling') return withLock_(() => saveRestabling_(payload));
  if (action === 'outgoing') return withLock_(() => saveOutgoing_(payload));
  if (action === 'edit') return withLock_(() => saveEdit_(payload));
  throw new Error('Unsupported operation.');
}

function ensureDatabase_() {
  // YOUR spreadsheet ID
  const FIXED_ID = '1kY11jNoWQuWQDym9oxS6WHG1qhxoCM_kjkNxNOdHtvI';
  const props = PropertiesService.getScriptProperties();
  props.setProperty(DB_PROPERTY, FIXED_ID);

  let ss;
  try {
    ss = SpreadsheetApp.openById(FIXED_ID);
  } catch (e) {
    throw new Error('Cannot open spreadsheet. Share the sheet with Edit access to the Google account that owns this Apps Script project.');
  }

  Object.keys(SHEETS).forEach(key => {
    const def = SHEETS[key];
    let sh = ss.getSheetByName(def.name);
    if (!sh) sh = ss.insertSheet(def.name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, def.headers.length).setValues([def.headers]);
    } else {
      const existing = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), def.headers.length)).getDisplayValues()[0];
      if (existing.slice(0, def.headers.length).join('|') !== def.headers.join('|')) {
        throw new Error('Header structure in sheet "' + def.name + '" does not match. Do not rename or reorder columns.');
      }
    }
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, def.headers.length)
      .setFontWeight('bold').setBackground('#142b46').setFontColor('#ffffff');
  });

  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) {
    ss.deleteSheet(defaultSheet);
  }
  return ss;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function getSheet_(key) {
  const id = PropertiesService.getScriptProperties().getProperty(DB_PROPERTY);
  return SpreadsheetApp.openById(id).getSheetByName(SHEETS[key].name);
}

function readObjects_(key) {
  const sh = getSheet_(key);
  const values = sh.getDataRange().getDisplayValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1).filter(r => r.some(v => v !== '')).map(r => {
    const o = {};
    headers.forEach((h, i) => o[h] = r[i] || '');
    return o;
  });
}

function appendObject_(key, obj) {
  const headers = SHEETS[key].headers;
  getSheet_(key).appendRow(headers.map(h => obj[h] !== undefined ? obj[h] : ''));
}

function findCurrentRow_(coachNo) {
  const sh = getSheet_('current');
  const values = sh.getDataRange().getDisplayValues();
  const target = normalizeCoach_(coachNo);
  for (let i = 1; i < values.length; i++) {
    if (normalizeCoach_(values[i][0]) === target) return i + 1;
  }
  return -1;
}

function normalizeCoach_(s) { return String(s || '').trim().toUpperCase(); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function checksJson_(arr) {
  return JSON.stringify((arr || []).map(name => ({ name: name, ok: true })));
}
function required_(v, name) {
  if (!v || String(v).trim() === '') throw new Error(name + ' is required.');
}
function validateCommon_(p) {
  required_(p.coachNo, 'Coach number');
  required_(p.category, 'Category');
  required_(p.subCategory, 'Sub-category');
  required_(p.line, 'Line');
  required_(p.dateTime, 'Date & time');
  required_(p.staff, 'Staff name');
  if (LINES.indexOf(p.line) < 0) throw new Error('Invalid line.');
}

function getInitData_() {
  const current = readObjects_('current').map(r => ({
    coachNo: r.CoachNo,
    category: r.Category,
    subCategory: r.SubCategory,
    line: r.CurrentLine,
    currentSince: r.CurrentSince,
    fromStation: r.FromStation,
    trainLocoNo: r.ArrivalTrainNo,
    dateTime: r.ArrivalDateTime,
    checks: parseChecks_(r.LatestChecks),
    remarks: r.LatestRemarks,
    staff: r.LastCheckedBy
  }));

  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const incoming = readObjects_('incoming');
  const outgoing = readObjects_('outgoing');
  const restabling = readObjects_('restabling');
  const inspections = readObjects_('inspections');

  const lines = {};
  LINES.forEach(l => lines[l] = 0);
  current.forEach(c => { if (lines[c.line] !== undefined) lines[c.line]++; });

  return {
    current, incoming, outgoing, restabling, inspections,
    stats: {
      total: current.length,
      incomingToday: incoming.filter(r => String(r.DateTime || '').startsWith(today)).length,
      outgoingToday: outgoing.filter(r => String(r.DateTime || '').startsWith(today)).length,
      deficiency: current.filter(c => (c.checks || []).length < 4).length,
      lines
    },
    spreadsheetUrl: SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(DB_PROPERTY)).getUrl()
  };
}

function parseChecks_(json) {
  try { return JSON.parse(json || '[]').filter(x => x.ok).map(x => x.name); }
  catch (e) { return []; }
}

function getCoachDetails_(coachNo) {
  coachNo = normalizeCoach_(coachNo);
  return {
    current: readObjects_('current').find(r => normalizeCoach_(r.CoachNo) === coachNo) || null,
    incoming: readObjects_('incoming').filter(r => normalizeCoach_(r.CoachNo) === coachNo),
    outgoing: readObjects_('outgoing').filter(r => normalizeCoach_(r.CoachNo) === coachNo),
    restabling: readObjects_('restabling').filter(r => normalizeCoach_(r.CoachNo) === coachNo),
    inspections: readObjects_('inspections').filter(r => normalizeCoach_(r.CoachNo) === coachNo)
  };
}

function getHistory_() { return getInitData_(); }

function saveIncoming_(p) {
  p.coachNo = normalizeCoach_(p.coachNo);
  validateCommon_(p);
  required_(p.fromStation, 'From station');
  required_(p.trainLocoNo, 'Train / Loco number');
  if (findCurrentRow_(p.coachNo) >= 0) throw new Error('Coach is already stabled. Use Restabling or Outgoing.');

  const checks = p.checks || [];
  const now = now_();
  appendObject_('incoming', {
    EventId: makeId_('IN'), CoachNo: p.coachNo, Category: p.category, SubCategory: p.subCategory,
    Line: p.line, DateTime: p.dateTime, FromStation: p.fromStation, TrainLocoNo: p.trainLocoNo,
    Staff: p.staff, ChecksJSON: checksJson_(checks), Remarks: p.remarks || '', RecordedAt: now
  });
  appendObject_('current', {
    CoachNo: p.coachNo, Category: p.category, SubCategory: p.subCategory, CurrentLine: p.line,
    CurrentSince: p.dateTime, FromStation: p.fromStation, ArrivalTrainNo: p.trainLocoNo,
    ArrivalDateTime: p.dateTime, LatestChecks: checksJson_(checks), LatestRemarks: p.remarks || '',
    LastCheckedBy: p.staff, CreatedAt: now, UpdatedAt: now
  });
  inspectionRow_(p.coachNo, 'Incoming', p.line, p.dateTime, p.staff, checks, p.remarks);
  return { ok: true, message: p.coachNo + ' registered at ' + p.line + '.', data: getInitData_() };
}

function saveRestabling_(p) {
  p.coachNo = normalizeCoach_(p.coachNo);
  required_(p.fromLine, 'Current line');
  required_(p.toLine, 'New line');
  p.line = p.toLine;
  validateCommon_(p);
  if (p.fromLine === p.toLine) throw new Error('New line must be different from current line.');

  const row = findCurrentRow_(p.coachNo);
  if (row < 0) throw new Error('Coach is not currently stabled.');
  const sh = getSheet_('current');
  const current = sh.getRange(row, 1, 1, SHEETS.current.headers.length).getDisplayValues()[0];
  if (current[3] !== p.fromLine) throw new Error('Coach location has changed. Refresh and try again.');

  const checks = p.checks || [];
  const now = now_();
  appendObject_('restabling', {
    EventId: makeId_('RST'), CoachNo: p.coachNo, FromLine: p.fromLine, ToLine: p.toLine,
    DateTime: p.dateTime, Staff: p.staff, ChecksJSON: checksJson_(checks), Remarks: p.remarks || '', RecordedAt: now
  });
  sh.getRange(row, 4).setValue(p.toLine);
  sh.getRange(row, 5).setValue(p.dateTime);
  sh.getRange(row, 9).setValue(checksJson_(checks));
  sh.getRange(row, 10).setValue(p.remarks || '');
  sh.getRange(row, 11).setValue(p.staff);
  sh.getRange(row, 13).setValue(now);
  inspectionRow_(p.coachNo, 'Restabling', p.toLine, p.dateTime, p.staff, checks, p.remarks);
  return { ok: true, message: p.coachNo + ' restabled to ' + p.toLine + '.', data: getInitData_() };
}

function saveOutgoing_(p) {
  p.coachNo = normalizeCoach_(p.coachNo);
  required_(p.toStation, 'Destination');
  required_(p.trainLocoNo, 'Train / Loco');
  required_(p.dateTime, 'Date & time');
  required_(p.staff, 'Staff name');

  const row = findCurrentRow_(p.coachNo);
  if (row < 0) throw new Error('Coach is not currently stabled.');

  const sh = getSheet_('current');
  const current = sh.getRange(row, 1, 1, SHEETS.current.headers.length).getDisplayValues()[0];
  const now = now_();

  appendObject_('outgoing', {
    EventId: makeId_('OUT'), CoachNo: p.coachNo, Category: current[1], SubCategory: current[2],
    Line: current[3], DateTime: p.dateTime, ToStation: p.toStation, TrainLocoNo: p.trainLocoNo,
    Staff: p.staff, Remarks: p.remarks || '', RecordedAt: now
  });
  sh.deleteRow(row);
  return { ok: true, message: p.coachNo + ' marked outgoing.', data: getInitData_() };
}

function saveEdit_(p) {
  if (String(p.password || '') !== EDIT_PASSWORD) {
    throw new Error('Incorrect password. Edit cancelled.');
  }
  p.coachNo = normalizeCoach_(p.coachNo);
  const row = findCurrentRow_(p.coachNo);
  if (row < 0) throw new Error('Coach is not currently stabled.');

  required_(p.category, 'Category');
  required_(p.subCategory, 'Sub-category');
  required_(p.line, 'Line');
  if (LINES.indexOf(p.line) < 0) throw new Error('Invalid line.');
  required_(p.staff, 'Staff name');

  const checks = p.checks || [];
  const sh = getSheet_('current');
  const now = now_();

  sh.getRange(row, 2).setValue(p.category);
  sh.getRange(row, 3).setValue(p.subCategory);
  sh.getRange(row, 4).setValue(p.line);
  if (p.dateTime) sh.getRange(row, 5).setValue(p.dateTime);
  if (p.fromStation) sh.getRange(row, 6).setValue(p.fromStation);
  if (p.trainLocoNo) sh.getRange(row, 7).setValue(p.trainLocoNo);
  if (p.dateTime) sh.getRange(row, 8).setValue(p.dateTime);
  sh.getRange(row, 9).setValue(checksJson_(checks));
  sh.getRange(row, 10).setValue(p.remarks || '');
  sh.getRange(row, 11).setValue(p.staff);
  sh.getRange(row, 13).setValue(now);

  return { ok: true, message: p.coachNo + ' updated successfully.', data: getInitData_() };
}

function makeId_(prefix) {
  return prefix + '_' + Utilities.getUuid().slice(0, 8).toUpperCase();
}

function inspectionRow_(coachNo, eventType, line, dateTime, staff, checks, remarks) {
  const now = now_();
  const ok = (name) => (checks || []).indexOf(name) >= 0 ? 'OK' : 'NOT OK';
  appendObject_('inspections', {
    InspectionId: makeId_('INS'), CoachNo: coachNo, EventType: eventType, Line: line,
    DateTime: dateTime, Staff: staff,
    BatteryBoxClosed: ok('Battery Box Closed'),
    ABC: ok('ABC OK'),
    DV: ok('DV OK'),
    Visible: ok('Visible OK'),
    ChecksJSON: checksJson_(checks),
    Remarks: remarks || '',
    RecordedAt: now
  });
}
