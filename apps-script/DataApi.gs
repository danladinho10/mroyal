/**
 * M Royal Apartments: data link, access checks and saving.
 * The figures live in a separate file, Figures.gs, which must never go on GitHub.
 *
 * Set up once: choose makeOwnerKey in the editor and press Run, then copy the key from the log.
 * It also creates a Google Sheet called "M Royal Staff" for the daily reports, power and maintenance logs.
 * Only a hashed copy of each key is kept, in Script Properties.
 */
const ROLES = ['Owner', 'Manager', 'Front desk', 'Housekeeping'];
const TABS = {
  Power: ['Power ID', 'Light went', 'Light came back', 'Generator on', 'Generator off', 'Litres used', 'Reason',
          'Rooms that asked', 'Notes', 'Recorded by', 'Recorded at', 'Status', 'Request ID'],
  Issues: ['Issue ID', 'Reported at', 'Room or area', 'Problem', 'Priority', 'Room can\'t be sold from',
           'Room can\'t be sold until', 'Assigned to', 'Cost', 'Status', 'Reported by', 'Last response',
           'Last response at', 'Last response by', 'Fixed at', 'Request ID'],
  'Change log': ['When', 'Who', 'Role', 'What', 'Record', 'Details'],
  'Daily report': ['Date', 'Rooms sold', 'Room income', 'Drinks', 'Spirits and shisha', 'Kitchen', 'Cash', 'POS', 'Transfer',
                   'Cash short', 'Expenses total', 'Notes', 'Recorded by', 'Recorded at', 'Last changed by', 'Last changed at',
                   'Changes', 'Status', 'Checked by', 'Checked at', 'Request ID'],
  'Room nights': ['Night ID', 'Date', 'Room', 'Price', 'Recorded by', 'Recorded at', 'Status'],
  Expenses: ['Expense ID', 'Date', 'Type', 'What for', 'Amount', 'Recorded by', 'Recorded at', 'Status', 'Approved by', 'Approved at']
};
const EXPENSE_TYPES = ['Diesel', 'Food and kitchen', 'Repairs and maintenance', 'Cleaning', 'Fuel', 'Transport', 'Levies and manifests', 'Other'];
const STAFF_DAYS = 14; // how far back the manager and front desk can enter a report

function makeOwnerKey() { makeKey_('CEO', 'Owner'); }
function makeManagerKey() { makeKey_('Manager', 'Manager'); }
function makeFrontDeskKey() { makeKey_('Front desk', 'Front desk'); }
function makeHousekeepingKey() { makeKey_('Housekeeping', 'Housekeeping'); }

/** Making a new key for the same name cancels the old one. */
function makeKey_(name, role) {
  if (ROLES.indexOf(role) < 0) throw new Error('Unknown role');
  book_();
  const key = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40);
  const props = PropertiesService.getScriptProperties(), all = props.getProperties();
  Object.keys(all).forEach(k => {
    if (k.indexOf('key_') === 0 && JSON.parse(all[k]).name === name) props.deleteProperty(k);
  });
  props.setProperty('key_' + hash_(key), JSON.stringify({ name: name, role: role }));
  Logger.log(name + ' access key (shown once, keep it private): ' + key);
}

function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}

function doGet() { return reply_({ ok: false, error: 'Open the M Royal app instead.' }); }

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const key = String(body.key || '');
    if (!/^[0-9a-f]{40}$/.test(key)) return reply_({ ok: false, error: 'key' });
    const saved = PropertiesService.getScriptProperties().getProperty('key_' + hash_(key));
    if (!saved) return reply_({ ok: false, error: 'key' });
    const who = JSON.parse(saved);
    if (body.action) {
      const lock = LockService.getScriptLock(); // two people saving together can't overwrite each other
      lock.waitLock(20000);
      try {
        const problem = save_(who, body);
        SpreadsheetApp.flush();
        if (problem) return reply_({ ok: false, error: 'save', message: problem });
      } finally { lock.releaseLock(); }
    }
    return reply_(viewFor_(who, FIGURES, hotelToday_()));
  } catch (err) {
    console.error(err);
    return reply_({ ok: false, error: 'server' });
  }
}

// ---------- the staff sheet

function book_() {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty('STAFF_SHEET');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create('M Royal Staff');
  Object.keys(TABS).forEach((name, i) => tab_(i ? ss.insertSheet(name) : ss.getSheets()[0].setName(name), name));
  props.setProperty('STAFF_SHEET', ss.getId());
  return ss;
}
function tab_(sh, name) {
  sh.getRange(1, 1, sh.getMaxRows(), TABS[name].length).setNumberFormat('@');
  sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold');
  sh.setFrozenRows(1);
  return sh;
}
function read_(tab) {
  const sh = book_().getSheetByName(tab);
  if (!sh) return []; // a new tab is made the first time something is saved in it
  const v = sh.getDataRange().getDisplayValues(), h = v[0];
  return v.slice(1).map((r, i) => { const o = { _row: i + 2 }; h.forEach((k, j) => o[k] = r[j]); return o; })
    .filter(o => o[h[0]]);
}
/** Text that starts like a formula is saved as plain text. */
function plain_(v) { const s = String(v === null || v === undefined ? '' : v); return /^[=+\-@']/.test(s) ? "'" + s : s; }
function write_(tab, o, row) { writeAll_(tab, [o], row); }
function writeAll_(tab, list, row) {
  if (!list.length) return;
  const ss = book_(), sh = ss.getSheetByName(tab) || tab_(ss.insertSheet(tab), tab);
  const lines = list.map(o => TABS[tab].map(k => plain_(o[k])));
  sh.getRange(row || sh.getLastRow() + 1, 1, lines.length, lines[0].length).setNumberFormat('@').setValues(lines);
}
function log_(who, what, id, details) {
  write_('Change log', { When: now_(), Who: who.name, Role: who.role, What: what, Record: id, Details: details || '' });
}
function now_() { return Utilities.formatDate(new Date(), 'Africa/Lagos', "yyyy-MM-dd'T'HH:mm"); }
function newId_(tab, letter) {
  const col = TABS[tab][0];
  return letter + (read_(tab).reduce((m, o) => Math.max(m, Number(o[col].slice(1)) || 0), 0) + 1);
}

// ---------- saving

function save_(who, b) {
  const txt = (v, n) => String(v || '').trim().slice(0, n);
  const time = v => /^\d{4}-\d\d-\d\dT\d\d:\d\d$/.test(v || '') ? v : '';
  const amount = (v, max) => v === '' || v === undefined || v === null ? '' : (Number(v) >= 0 && Number(v) <= max ? String(Number(v)) : null);
  const r = b.rec || {}, rid = txt(b.rid, 60), boss = who.role === 'Owner' || who.role === 'Manager', now = now_();
  if (!rid) return 'Please try again.';

  if (b.action === 'power') {
    if (who.role === 'Housekeeping') return 'Your access key can\'t record power.';
    const rows = read_('Power');
    if (rows.some(o => o['Request ID'] === rid)) return ''; // same tap sent twice
    const old = r.id ? rows.find(o => o['Power ID'] === r.id) : null;
    if (r.id && !old) return 'That record was not found.';
    if (!old && rows.some(o => o.Status === 'Open')) return 'There is already a power cut open. Finish that one first.';
    const off = time(r.off), back = time(r.back), on = time(r.genOn), stop = time(r.genOff), litres = amount(r.litres, 2000);
    if (!off) return 'Enter the time the light went.';
    if ([off, back, on, stop].some(t => t && t > now)) return 'A time can\'t be in the future.';
    if (back && back <= off) return 'The light must come back after it went.';
    if (on && on < off) return 'The generator can\'t go on before the light went.';
    if (stop && (!on || stop <= on)) return 'The generator must go off after it went on.';
    if (litres === null) return 'Check the litres.';
    const o = old || { 'Power ID': newId_('Power', 'P'), 'Recorded by': who.name, 'Recorded at': now };
    Object.assign(o, { 'Light went': off, 'Light came back': back, 'Generator on': on, 'Generator off': stop,
      'Litres used': litres, Reason: txt(r.reason, 60), 'Rooms that asked': txt(r.rooms, 200), Notes: txt(r.notes, 400),
      Status: back && !(on && !stop) ? 'Closed' : 'Open', 'Request ID': rid });
    write_('Power', o, old && old._row);
    log_(who, old ? 'Updated power record' : 'Added power record', o['Power ID'], JSON.stringify(r).slice(0, 500));
    return '';
  }

  if (b.action === 'issue') {
    const rows = read_('Issues');
    if (rows.some(o => o['Request ID'] === rid)) return '';
    if (!txt(r.area, 60) || !txt(r.problem, 400)) return 'Enter the place and the problem.';
    const o = { 'Issue ID': newId_('Issues', 'M'), 'Reported at': now, 'Room or area': txt(r.area, 60), Problem: txt(r.problem, 400),
      Priority: r.priority === 'Urgent' ? 'Urgent' : 'Normal', Status: 'Open', 'Reported by': who.name, 'Request ID': rid };
    if (r.blocked) o['Room can\'t be sold from'] = hotelToday_();
    write_('Issues', o);
    log_(who, 'Reported a problem', o['Issue ID'], o['Room or area'] + ': ' + o.Problem);
    return '';
  }

  if (b.action === 'respond') {
    if (!boss) return 'Only the manager or the CEO can respond.';
    const rows = read_('Issues'), o = rows.find(x => x['Issue ID'] === r.id);
    if (!o) return 'That problem was not found.';
    if (o['Request ID'] === rid) return '';
    const cost = amount(r.cost, 100000000);
    if (cost === null) return 'Check the cost.';
    if (txt(r.response, 400).length < 3) return 'Write what is being done.';
    o['Last response'] = txt(r.response, 400); o['Last response at'] = now; o['Last response by'] = who.name;
    if (r.assigned !== undefined) o['Assigned to'] = txt(r.assigned, 60);
    if (cost !== '') o.Cost = cost;
    o.Status = r.fixed ? 'Fixed' : 'Being fixed'; o['Fixed at'] = r.fixed ? now : '';
    if (r.fixed && o['Room can\'t be sold from']) o['Room can\'t be sold until'] = hotelToday_();
    if (!r.fixed) o['Room can\'t be sold until'] = ''; // reopened, so the room is off sale again
    o['Request ID'] = rid;
    write_('Issues', o, o._row);
    log_(who, r.fixed ? 'Marked fixed' : 'Responded', o['Issue ID'], o['Last response']);
    return '';
  }

  if (b.action === 'report') return saveReport_(who, r, rid, now, txt, amount);

  if (b.action === 'check') {
    if (who.role !== 'Owner') return 'Only the CEO can approve a report.';
    const o = read_('Daily report').find(x => x.Date === r.d);
    if (!o) return 'That report was not found.';
    if (o['Request ID'] === rid) return '';
    if (o.Changes !== String(r.rev)) return 'This report was changed after you opened it. Close it, press Refresh and look again.';
    read_('Expenses').filter(e => e.Date === r.d && e.Status === 'Waiting').forEach(e =>
      write_('Expenses', Object.assign(e, { Status: 'Approved', 'Approved by': who.name, 'Approved at': now }), e._row));
    write_('Daily report', Object.assign(o, { Status: 'Checked', 'Checked by': who.name, 'Checked at': now, 'Request ID': rid }), o._row);
    log_(who, 'Approved daily report', r.d, '');
    return '';
  }
  return 'Unknown action.';
}

/** The day after the last day in the old records. Days before this can't be entered or changed here. */
function reportFrom_(f) {
  const last = f.days.reduce((m, o) => o.d > m ? o.d : m, '');
  return shift_(last, 1);
}
function shift_(d, n) { return new Date(Date.parse(d + 'T12:00:00Z') + n * 86400000).toISOString().slice(0, 10); }

/** One report for each hotel day. Blank means not known. Nothing is deleted: a changed line is marked Void and a new one is added. */
function saveReport_(who, r, rid, now, txt, amount) {
  if (who.role === 'Housekeeping') return 'Your access key can\'t enter the daily report.';
  const today = hotelToday_(), owner = who.role === 'Owner', d = txt(r.d, 10);
  if (!/^\d{4}-\d\d-\d\d$/.test(d) || isNaN(Date.parse(d)) || shift_(d, 0) !== d) return 'Choose the day.';
  if (d > today) return 'That day has not come yet.';
  if (d < reportFrom_(FIGURES)) return 'That day is already in the old records.';
  if (!owner && d < shift_(today, -STAFF_DAYS)) return 'That day is too far back. Ask the CEO to enter it.';

  const old = read_('Daily report').find(o => o.Date === d);
  if (old && old['Request ID'] === rid) return ''; // same tap sent twice
  if (old && old.Status === 'Checked' && !owner) return 'The CEO has approved this report. Ask the CEO to change it.';
  if ((old ? old.Changes : '0') !== String(r.rev || 0)) return 'Someone else saved this report after you opened it. Close it, press Refresh and look again.';

  const names = FIGURES.rooms.map(x => x.name), seen = {}, rooms = [], costs = [];
  const roomsIn = Array.isArray(r.rooms) ? r.rooms.slice(0, 60) : [], costsIn = Array.isArray(r.costs) ? r.costs.slice(0, 80) : [];
  for (const x of roomsIn) {
    const name = txt(x.room, 40).toLowerCase(), price = amount(x.price, 1000000);
    if (names.indexOf(name) < 0) return 'Check the rooms.';
    if (seen[name]) return 'A room is there twice.';
    if (price === '' || price === null) return 'Check the price for ' + name.charAt(0).toUpperCase() + name.slice(1) + '. Enter 0 if it was free.';
    seen[name] = 1; rooms.push({ room: name, price: price });
  }
  for (const x of costsIn) {
    const what = txt(x.what, 200), sum = amount(x.amount, 100000000);
    if (EXPENSE_TYPES.indexOf(x.type) < 0) return 'Choose the type of each expense.';
    if (what.length < 2) return 'Write what each expense was for.';
    if (!sum || Number(sum) <= 0) return 'Check the amount for ' + what + '.';
    costs.push({ type: x.type, what: what, amount: sum });
  }
  if (rooms.length && r.noRooms) return 'You ticked rooms and also "No rooms were sold".';
  if (costs.length && r.noCosts) return 'You added expenses and also ticked "Nothing was spent".';
  const f = {};
  for (const k of ['drinks', 'spirits', 'kitchen', 'cash', 'pos', 'transfer', 'short']) {
    f[k] = amount(r[k], 100000000);
    if (f[k] === null) return 'Check the amounts. Use numbers only.';
  }
  const notes = txt(r.notes, 600), knowRooms = rooms.length > 0 || !!r.noRooms, knowCosts = costs.length > 0 || !!r.noCosts;
  if (!knowRooms && !knowCosts && !notes && Object.keys(f).every(k => f[k] === '')) return 'The report is empty.';
  const total = (l, k) => String(l.reduce((a, x) => a + Number(x[k]), 0));

  keepSame_('Room nights', 'Night ID', 'N', d, rooms.map(x => ({ Room: x.room, Price: x.price })), ['Room', 'Price'],
    { 'Recorded by': who.name, 'Recorded at': now, Status: 'Current' });
  keepSame_('Expenses', 'Expense ID', 'E', d, costs.map(x => ({ Type: x.type, 'What for': x.what, Amount: x.amount })), ['Type', 'What for', 'Amount'],
    Object.assign({ 'Recorded by': who.name, 'Recorded at': now, Status: 'Waiting' },
      owner ? { Status: 'Approved', 'Approved by': who.name, 'Approved at': now } : {}));
  if (owner) read_('Expenses').filter(e => e.Date === d && e.Status === 'Waiting').forEach(e =>
    write_('Expenses', Object.assign(e, { Status: 'Approved', 'Approved by': who.name, 'Approved at': now }), e._row));

  const o = old || { Date: d, 'Recorded by': who.name, 'Recorded at': now };
  const was = old ? 'Before: rooms ' + (old['Room income'] || 'not known') + ', drinks ' + (old.Drinks || 'not known') + ', spirits ' + (old['Spirits and shisha'] || 'not known') +
    ', kitchen ' + (old.Kitchen || 'not known') + ', cash ' + (old.Cash || 'not known') + ', POS ' + (old.POS || 'not known') + ', transfer ' + (old.Transfer || 'not known') +
    ', short ' + (old['Cash short'] || 'not known') + ', expenses ' + (old['Expenses total'] || 'not known') : '';
  Object.assign(o, { 'Rooms sold': knowRooms ? String(rooms.length) : '', 'Room income': knowRooms ? total(rooms, 'price') : '',
    Drinks: f.drinks, 'Spirits and shisha': f.spirits, Kitchen: f.kitchen, Cash: f.cash, POS: f.pos, Transfer: f.transfer, 'Cash short': f.short,
    'Expenses total': knowCosts ? total(costs, 'amount') : '', Notes: notes, 'Last changed by': who.name, 'Last changed at': now,
    Changes: String(Number(old ? old.Changes : 0) + 1), Status: owner ? 'Checked' : 'Waiting',
    'Checked by': owner ? who.name : '', 'Checked at': owner ? now : '', 'Request ID': rid });
  write_('Daily report', o, old && old._row);
  log_(who, old ? 'Changed daily report' : 'Added daily report', d, was);
  return '';
}

/** Leaves matching lines alone, marks the others for that day Void and adds the new ones. */
function keepSame_(tab, idCol, letter, d, want, cols, extra) {
  const all = read_(tab), left = want.slice(), same = (a, b) => cols.every(c => String(a[c]) === String(b[c]));
  all.filter(o => o.Date === d && o.Status !== 'Void').forEach(o => {
    const i = left.findIndex(w => same(w, o));
    if (i >= 0) left.splice(i, 1); else write_(tab, Object.assign(o, { Status: 'Void' }), o._row);
  });
  let n = all.reduce((m, o) => Math.max(m, Number(o[idCol].slice(1)) || 0), 0);
  writeAll_(tab, left.map(w => { const o = Object.assign({ Date: d }, w, extra); o[idCol] = letter + (++n); return o; }));
}

// ---------- reading

/** The hotel day starts at 6:00 am, so 1:00 am still belongs to the day before. */
function hotelToday_() {
  return Utilities.formatDate(new Date(Date.now() - 6 * 3600000), 'Africa/Lagos', 'yyyy-MM-dd');
}

/** Daily reports entered in the app, newest last. */
function reports_() {
  const by = {}, v = x => x === '' || x === undefined ? null : Number(x);
  const list = read_('Daily report').map(o => by[o.Date] = { d: o.Date, rev: Number(o.Changes), status: o.Status, by: o['Recorded by'], at: o['Recorded at'],
    last: o['Last changed by'], lastAt: o['Last changed at'], n: v(o['Rooms sold']), v: v(o['Room income']), drinks: v(o.Drinks), spirits: v(o['Spirits and shisha']),
    kitchen: v(o.Kitchen), cash: v(o.Cash), pos: v(o.POS), transfer: v(o.Transfer), short: v(o['Cash short']), e: v(o['Expenses total']), notes: o.Notes, rooms: [], costs: [] });
  read_('Room nights').forEach(o => { if (o.Status !== 'Void' && by[o.Date]) by[o.Date].rooms.push({ room: o.Room, price: Number(o.Price) }); });
  read_('Expenses').forEach(o => { if (o.Status !== 'Void' && by[o.Date]) by[o.Date].costs.push({ type: o.Type, what: o['What for'], amount: Number(o.Amount) }); });
  return list.sort((a, b) => a.d < b.d ? -1 : 1);
}
/** The same shape as a day in the old records, so every screen can use it. app: 1 means real room prices were entered. */
function asDay_(p) {
  return { d: p.d, n: p.n, v: p.v, k: p.kitchen, b: p.drinks === null && p.spirits === null ? null : (p.drinks || 0) + (p.spirits || 0), e: p.e,
    x: p.costs.map(c => [c.what, c.amount, c.type]), r: p.rooms.map(x => x.room).sort(), sh: p.short || 0, app: 1 };
}

/** Each role is sent only what it may see. Hiding things in the app alone is not enough. */
function viewFor_(who, f, today) {
  const owner = who.role === 'Owner', boss = owner || who.role === 'Manager', house = who.role === 'Housekeeping';
  const out = { ok: true, name: who.name, role: who.role, today: today, now: now_(), rooms: f.rooms };
  out.issues = read_('Issues').map(o => {
    const i = { id: o['Issue ID'], at: o['Reported at'], area: o['Room or area'], problem: o.Problem, priority: o.Priority,
      blocked: !!o['Room can\'t be sold from'] && !o['Room can\'t be sold until'], assigned: o['Assigned to'], status: o.Status,
      by: o['Reported by'], response: o['Last response'], respAt: o['Last response at'], respBy: o['Last response by'], fixedAt: o['Fixed at'] };
    if (boss) i.cost = o.Cost;
    return i;
  });
  const from = reportFrom_(f), reports = reports_().filter(p => p.d >= from), days = f.days.concat(reports.map(asDay_));
  if (!house) {
    out.reportFrom = owner || from > shift_(today, -STAFF_DAYS) ? from : shift_(today, -STAFF_DAYS);
    out.costTypes = EXPENSE_TYPES;
    // staff see the money in a report only until the CEO approves it
    out.reports = reports.filter(p => p.d >= (owner ? shift_(today, -60) : out.reportFrom))
      .map(p => owner || p.status !== 'Checked' ? p : { d: p.d, rev: p.rev, status: p.status, by: p.by });
  }
  out.unsure = f.unsure;
  out.repairs = owner ? f.repairs : f.repairs.map(r => ({ d: r.d, area: r.area, t: r.t }));
  if (!house) out.power = read_('Power').map(o => ({ id: o['Power ID'], off: o['Light went'], back: o['Light came back'],
    genOn: o['Generator on'], genOff: o['Generator off'], litres: o['Litres used'], reason: o.Reason,
    rooms: o['Rooms that asked'], notes: o.Notes, by: o['Recorded by'], status: o.Status }));
  if (owner) {
    out.days = days; out.bookings = f.bookings; out.checks = f.checks; out.missing = f.missing;
    out.costsFrom = f.costsFrom; out.dieselLitre = f.dieselLitre;
    return out;
  }
  out.days = days.map(d => ({ d: d.d, n: d.n, r: d.r }));
  if (house) {
    out.rooms = f.rooms.map(r => ({ name: r.name, type: r.type }));
    out.bookings = f.bookings.map(b => ({ rooms: b.rooms, label: b.label, in: b.in, out: b.out }));
  } else {
    out.bookings = f.bookings;
  }
  return out;
}

function reply_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
