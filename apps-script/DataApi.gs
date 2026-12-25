/**
 * M Royal Apartments: data link, access checks and saving.
 * The figures live in a separate file, Figures.gs, which must never go on GitHub.
 *
 * Set up once: choose makeOwnerKey in the editor and press Run, then copy the key from the log.
 * It also creates a Google Sheet called "M Royal Staff" for the power and maintenance logs.
 * Only a hashed copy of each key is kept, in Script Properties.
 */
const ROLES = ['Owner', 'Manager', 'Front desk', 'Housekeeping'];
const TABS = {
  Power: ['Power ID', 'Light went', 'Light came back', 'Generator on', 'Generator off', 'Litres used', 'Reason',
          'Rooms that asked', 'Notes', 'Recorded by', 'Recorded at', 'Status', 'Request ID'],
  Issues: ['Issue ID', 'Reported at', 'Room or area', 'Problem', 'Priority', 'Room can\'t be sold from',
           'Room can\'t be sold until', 'Assigned to', 'Cost', 'Status', 'Reported by', 'Last response',
           'Last response at', 'Last response by', 'Fixed at', 'Request ID'],
  'Change log': ['When', 'Who', 'Role', 'What', 'Record', 'Details']
};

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
  Object.keys(TABS).forEach((name, i) => {
    const sh = i ? ss.insertSheet(name) : ss.getSheets()[0].setName(name);
    sh.getRange(1, 1, sh.getMaxRows(), TABS[name].length).setNumberFormat('@');
    sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  props.setProperty('STAFF_SHEET', ss.getId());
  return ss;
}
function read_(tab) {
  const v = book_().getSheetByName(tab).getDataRange().getDisplayValues(), h = v[0];
  return v.slice(1).map((r, i) => { const o = { _row: i + 2 }; h.forEach((k, j) => o[k] = r[j]); return o; })
    .filter(o => o[h[0]]);
}
/** Text that starts like a formula is saved as plain text. */
function plain_(v) { const s = String(v === null || v === undefined ? '' : v); return /^[=+\-@']/.test(s) ? "'" + s : s; }
function write_(tab, o, row) {
  const sh = book_().getSheetByName(tab), line = TABS[tab].map(k => plain_(o[k]));
  sh.getRange(row || sh.getLastRow() + 1, 1, 1, line.length).setNumberFormat('@').setValues([line]);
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
  return 'Unknown action.';
}

// ---------- reading

/** The hotel day starts at 6:00 am, so 1:00 am still belongs to the day before. */
function hotelToday_() {
  return Utilities.formatDate(new Date(Date.now() - 6 * 3600000), 'Africa/Lagos', 'yyyy-MM-dd');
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
  out.unsure = f.unsure;
  out.repairs = owner ? f.repairs : f.repairs.map(r => ({ d: r.d, area: r.area, t: r.t }));
  if (!house) out.power = read_('Power').map(o => ({ id: o['Power ID'], off: o['Light went'], back: o['Light came back'],
    genOn: o['Generator on'], genOff: o['Generator off'], litres: o['Litres used'], reason: o.Reason,
    rooms: o['Rooms that asked'], notes: o.Notes, by: o['Recorded by'], status: o.Status }));
  if (owner) {
    out.days = f.days; out.bookings = f.bookings; out.checks = f.checks; out.missing = f.missing;
    out.costsFrom = f.costsFrom; out.dieselLitre = f.dieselLitre;
    return out;
  }
  out.days = f.days.map(d => ({ d: d.d, n: d.n, r: d.r }));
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
