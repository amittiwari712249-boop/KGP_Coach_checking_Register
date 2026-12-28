const DB_PROPERTY = 'RPF_KGP_SPREADSHEET_ID';
const TZ = 'Asia/Kolkata';
const LINES = ['CTC Line', 'NWL Line', 'MDN Line', 'DLS'];
const CHECKS = ['Battery Box Closed', 'ABC OK', 'DV OK', 'Visible OK'];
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

function include(filename) { return HtmlService.createHtmlOutputFromFile(filename).getContent(); }

function setupSheets() {
  const ss = ensureDatabase_();
  return { ok: true, spreadsheetId: ss.getId(), spreadsheetUrl: ss.getUrl(), message: 'Database is ready.' };
}

function getDatabaseInfo() {
  const ss = ensureDatabase_();
  return { spreadsheetUrl: ss.getUrl(), spreadsheetName: ss.getName() };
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
  throw new Error('Unsupported operation.');
}

function ensureDatabase_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty(DB_PROPERTY);
  let ss;
  if (id) {
    try { ss = SpreadsheetApp.openById(id); } catch (e) { props.deleteProperty(DB_PROPERTY); }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('RPF Kharagpur – Coach Monitoring Database');
    props.setProperty(DB_PROPERTY, ss.getId());
  }
  Object.keys(SHEETS).forEach(key => {
    const def = SHEETS[key];
    let sh = ss.getSheetByName(def.name);
    if (!sh) sh = ss.insertSheet(def.name);
    if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, def.headers.length).setValues([def.headers]);
    else {
      const existing = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), def.headers.length)).getDisplayValues()[0];
      if (existing.slice(0, def.headers.length).join('|') !== def.headers.join('|')) {
        throw new Error('The header structure in ' + def.name + ' does not match the expected schema. Please do not rename or reorder its columns.');
      }
    }
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, def.headers.length).setFontWeight('bold').setBackground('#142b46').setFontColor('#ffffff');
  });
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) ss.deleteSheet(defaultSheet);
  return ss;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function getSheet_(key) {
  const id = PropertiesService.getScriptProperties().getProperty(DB_PROPERTY);
  if (!id) throw new Error('Database has not been initialized. Run setupSheets first.');
  return SpreadsheetApp.openById(id).getSheetByName(SHEETS[key].name);
}
function readObjects_(key) {
  const sh = getSheet_(key), values = sh.getDataRange().getDisplayValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1).filter(r => r.some(v => v !== '')).map(r => {
    const o = {}; headers.forEach((h, i) => o[h] = r[i] || ''); return o;
  });
}
function appendObject_(key, obj) {
  const headers = SHEETS[key].headers;
  getSheet_(key).appendRow(headers.map(h => obj[h] !== undefined ? obj[h] : ''));
}
function findCurrentRow_(coachNo) {
  const sh = getSheet_('current'), values = sh.getDataRange().getDisplayValues();
  const target = normalizeCoach_(coachNo);
  for (let i = 1; i < values.length; i++) if (normalizeCoach_(values[i][0]) === target) return i + 1;
  return -1;
}
function normalizeCoach_(s) { return String(s || '').toUpperCase().replace(/\s+/g, ' ').trim(); }
function required_(value, label) { if (!String(value || '').trim()) throw new Error(label + ' is required.'); }
function validateCommon_(p) {
  required_(p.coachNo, 'Coach number'); required_(p.line, 'Yard line'); required_(p.dateTime, 'Date and time'); required_(p.staff, 'Staff name');
  if (LINES.indexOf(p.line) < 0) throw new Error('Select a valid yard line.');
  if (!Array.isArray(p.checks)) p.checks = [];
  p.checks = CHECKS.filter(c => p.checks.indexOf(c) >= 0);
  p.coachNo = normalizeCoach_(p.coachNo);
}
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function makeId_(prefix) { return prefix + '-' + Utilities.getUuid(); }
function checksJson_(checks) { return JSON.stringify(CHECKS.map(c => ({ name: c, ok: checks.indexOf(c) >= 0 }))); }
function inspectionRow_(coachNo, type, line, dateTime, staff, checks, remarks) {
  const flags = CHECKS.map(c => checks.indexOf(c) >= 0 ? 'Yes' : 'No');
  appendObject_('inspections', { InspectionId: makeId_('INSP'), CoachNo: coachNo, EventType: type, Line: line, DateTime: dateTime, Staff: staff, BatteryBoxClosed: flags[0], ABC: flags[1], DV: flags[2], Visible: flags[3], ChecksJSON: checksJson_(checks), Remarks: remarks || '', RecordedAt: now_() });
}
function saveIncoming_(p) {
  validateCommon_(p); required_(p.fromStation, 'From station / yard'); required_(p.trainLocoNo, 'Loco / train number'); required_(p.category, 'Coach category'); required_(p.subCategory, 'Sub-category');
  if (findCurrentRow_(p.coachNo) > 0) throw new Error('This coach is already stabled in Kharagpur Yard. Use Restabling if it is moving to another line.');
  const now = now_(), checks = p.checks;
  appendObject_('incoming', { EventId: makeId_('IN'), CoachNo: p.coachNo, Category: p.category, SubCategory: p.subCategory, Line: p.line, DateTime: p.dateTime, FromStation: p.fromStation, TrainLocoNo: p.trainLocoNo, Staff: p.staff, ChecksJSON: checksJson_(checks), Remarks: p.remarks || '', RecordedAt: now });
  appendObject_('current', { CoachNo: p.coachNo, Category: p.category, SubCategory: p.subCategory, CurrentLine: p.line, CurrentSince: p.dateTime, FromStation: p.fromStation, ArrivalTrainNo: p.trainLocoNo, ArrivalDateTime: p.dateTime, LatestChecks: checksJson_(checks), LatestRemarks: p.remarks || '', LastCheckedBy: p.staff, CreatedAt: now, UpdatedAt: now });
  inspectionRow_(p.coachNo, 'Incoming', p.line, p.dateTime, p.staff, checks, p.remarks);
  return { ok: true, message: p.coachNo + ' registered at ' + p.line + '.', data: getInitData_() };
}
function saveRestabling_(p) {
  required_(p.coachNo, 'Coach number'); required_(p.fromLine, 'Current line'); required_(p.toLine, 'New line');
  p.line = p.toLine; validateCommon_(p); if (LINES.indexOf(p.toLine) < 0) throw new Error('Select a valid destination line.');
  if (p.fromLine === p.toLine) throw new Error('The new line must be different from the current line.');
  const row = findCurrentRow_(p.coachNo); if (row < 0) throw new Error('This coach is not currently stabled. Refresh the list and try again.');
  const sh = getSheet_('current'), current = sh.getRange(row, 1, 1, SHEETS.current.headers.length).getDisplayValues()[0];
  if (current[3] !== p.fromLine) throw new Error('The coach current location has changed. Refresh the page before restabling.');
  const checks = p.checks, now = now_();
  appendObject_('restabling', { EventId: makeId_('RST'), CoachNo: p.coachNo, FromLine: p.fromLine, ToLine: p.toLine, DateTime: p.dateTime, Staff: p.staff, ChecksJSON: checksJson_(checks), Remarks: p.remarks || '', RecordedAt: now });
  sh.getRange(row, 4, 1, 1).setValue(p.toLine);
  sh.getRange(row, 5, 1, 1).setValue(p.dateTime);
  sh.getRange(row, 9, 1, 1).setValue(checksJson_(checks));
  sh.getRange(row, 10, 1, 1).setValue(p.remarks || '');
  sh.getRange(row, 11, 1, 1).setValue(p.staff);
  sh.getRange(row, 13, 1, 1).setValue(now);
  inspectionRow_(p.coachNo, 'Restabling', p.toLine, p.dateTime, p.staff, checks, p.remarks);
  return { ok: true, message: p.coachNo + ' restabled from ' + p.fromLine + ' to ' + p.toLine + '.', data: getInitData_() };
}
function saveOutgoing_(p) {
  required_(p.coachNo, 'Coach number'); required_(p.toStation, 'Destination station / yard'); required_(p.trainLocoNo, 'Loco / train number'); required_(p.dateTime, 'Date and time'); required_(p.staff, 'Staff name');
  p.coachNo = normalizeCoach_(p.coachNo);
  const row = findCurrentRow_(p.coachNo); if (row < 0) throw new Error('This coach is not currently stabled. Select a coach from the current stabled list.');
  const sh = getSheet_('current'), current = sh.getRange(row, 1, 1, SHEETS.current.headers.length).getDisplayValues()[0];
  if (p.line && p.line !== current[3]) throw new Error('Selected line does not match the coach current location. Refresh and try again.');
  const now = now_();
  appendObject_('outgoing', { EventId: makeId_('OUT'), CoachNo: p.coachNo, Category: current[1], SubCategory: current[2], Line: current[3], DateTime: p.dateTime, ToStation: p.toStation, TrainLocoNo: p.trainLocoNo, Staff: p.staff, Remarks: p.remarks || '', RecordedAt: now });
  sh.deleteRow(row);
  return { ok: true, message: p.coachNo + ' recorded as outgoing from Kharagpur Yard.', data: getInitData_() };
}
function parseChecks_(json) { try { const a = JSON.parse(json || '[]'); return Array.isArray(a) ? a.filter(x => x.ok).map(x => x.name) : []; } catch (e) { return []; } }
function getInitData_() {
  const current = readObjects_('current').map(r => ({ coachNo:r.CoachNo, category:r.Category, subCategory:r.SubCategory, line:r.CurrentLine, currentSince:r.CurrentSince, fromStation:r.FromStation, trainLocoNo:r.ArrivalTrainNo, arrivalDateTime:r.ArrivalDateTime, checks:parseChecks_(r.LatestChecks), remarks:r.LatestRemarks, staff:r.LastCheckedBy }));
  const incoming = readObjects_('incoming').map(r => ({ coachNo:r.CoachNo, category:r.Category, subCategory:r.SubCategory, line:r.Line, dateTime:r.DateTime, fromStation:r.FromStation, trainLocoNo:r.TrainLocoNo, staff:r.Staff, checks:parseChecks_(r.ChecksJSON), remarks:r.Remarks }));
  const outgoing = readObjects_('outgoing');
  const restabling = readObjects_('restabling');
  const inspections = readObjects_('inspections');
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const countToday = rows => rows.filter(r => String(r.dateTime || r.DateTime || '').slice(0,10) === today).length;
  return { ok:true, today, spreadsheetUrl:ensureDatabase_().getUrl(), current, incoming, outgoing, restabling, inspections, stats:{ total:current.length, incomingToday:countToday(incoming), outgoingToday:countToday(outgoing), deficiency:current.filter(c => c.checks.length < CHECKS.length).length, lines:LINES.reduce((o,l) => (o[l]=current.filter(c=>c.line===l).length,o),{}) } };
}
function getCoachDetails_(coachNo) {
  required_(coachNo, 'Coach number'); const key = normalizeCoach_(coachNo);
  const data = getInitData_();
  const current = data.current.find(c => normalizeCoach_(c.coachNo) === key) || null;
  const incoming = data.incoming.filter(r => normalizeCoach_(r.coachNo) === key).map(r => Object.assign({ type:'Incoming' }, r));
  const outgoing = data.outgoing.filter(r => normalizeCoach_(r.CoachNo) === key).map(r => ({ type:'Outgoing', dateTime:r.DateTime, line:r.Line, staff:r.Staff, remarks:r.Remarks, toStation:r.ToStation, trainLocoNo:r.TrainLocoNo }));
  const restabling = data.restabling.filter(r => normalizeCoach_(r.CoachNo) === key).map(r => ({ type:'Restabling', dateTime:r.DateTime, line:r.ToLine, fromLine:r.FromLine, staff:r.Staff, remarks:r.Remarks, checks:parseChecks_(r.ChecksJSON) }));
  const inspections = data.inspections.filter(r => normalizeCoach_(r.CoachNo) === key).map(r => ({ type:r.EventType, dateTime:r.DateTime, line:r.Line, staff:r.Staff, remarks:r.Remarks, checks:parseChecks_(r.ChecksJSON) }));
  const history = incoming.concat(restabling, outgoing).sort((a,b) => String(a.dateTime).localeCompare(String(b.dateTime)));
  return { ok:true, coachNo:key, current, history, inspections };
}
function getHistory_(p) {
  const d = getInitData_();
  return { ok:true, incoming:d.incoming, outgoing:d.outgoing, restabling:d.restabling, inspections:d.inspections };
}
