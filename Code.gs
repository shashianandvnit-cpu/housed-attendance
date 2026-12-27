// Housed attendance. Apps Script bound to a Google Sheet. Adapted from vangavamshi8500/field-attendance-gps-selfie (MIT).
// Run setup() once from the editor, fill Roster and Sites, then Deploy > Web app (Execute as: Me, Who has access: Anyone).
// A problem with place or day code is recorded and flagged, never refused. Nothing here decides pay.
const TZ = 'Asia/Kolkata';
const TABS = {
  Roster: ['Code', 'Name', 'Device', 'Active', 'Times', 'Weekend'],  // Times like 09:00,15:00. Weekend blank = same as Times.
     // Code: 8 random characters given to one person. Blank Device = next phone that punches is bound.
  Sites: ['Site', 'Lat', 'Lng', 'Metres'],
  Codes: ['Date', 'Site', 'DayCode'],             // the number written on the board at each site that day
  Attendance: ['Date', 'Code', 'Name', 'Site', 'Kind', 'Time', 'Lat', 'Lng', 'Accuracy', 'Metres', 'Flags', 'Selfie'],
};
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const ds = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v).trim();
const tab = n => SpreadsheetApp.getActive().getSheetByName(n);
function read(n) { // rows as objects by header name; _row is the sheet row
  const v = tab(n).getDataRange().getValues(), h = v.shift();
  return v.map((r, i) => Object.assign({ _row: i + 2, _col: k => h.indexOf(k) + 1 }, Object.fromEntries(h.map((k, j) => [k, r[j]]))));
}
const hash = s => Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
function metres(a, b, c, d) {
  const r = x => x * Math.PI / 180, h = Math.sin(r(c - a) / 2) ** 2 + Math.cos(r(a)) * Math.cos(r(c)) * Math.sin(r(d - b) / 2) ** 2;
  return Math.round(12742000 * Math.asin(Math.sqrt(h)));
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(TABS).forEach(n => {
    if (tab(n)) {
      // A tab made by an older version gets the new columns.
      if (n === 'Roster') {
        const head = tab(n).getDataRange().getValues()[0];
        TABS[n].slice(head.length).forEach((h, i) => tab(n).getRange(1, head.length + i + 1).setValue(h));
        tab(n).getRange('E:F').setNumberFormat('@');
      }
      return;
    }
    const s = ss.insertSheet(n);
    s.appendRow(TABS[n]);
    s.getRange('A:A').setNumberFormat('@');
    if (n === 'Attendance') s.getRange('B:B').setNumberFormat('@');
    if (n === 'Attendance') s.getRange('F:F').setNumberFormat('@');
    if (n === 'Roster') s.getRange('E:F').setNumberFormat('@');
    if (n === 'Codes') s.getRange('C:C').setNumberFormat('@');
  });
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('FOLDER')) props.setProperty('FOLDER', Drive.Files.create({ name: 'Housed attendance selfies', mimeType: 'application/vnd.google-apps.folder' }).id);
}

function doGet() { return out({ ok: true }); }   // no staff list is ever served

function doPost(e) {
  try { return handle(JSON.parse(e.postData.contents)); }
  catch (err) { console.error(err); return out({ err: 'Server error. Try again.' }); }
}

function handle(d) {
  const num = (v, max) => typeof v === 'number' && isFinite(v) && Math.abs(v) <= max;
  if (!num(d.lat, 90) || !num(d.lng, 180)) return out({ err: 'Location is required.' });
  if (typeof d.device !== 'string' || d.device.length < 32 || d.device.length > 100) return out({ err: 'Reload the page and try again.' });
  if (typeof d.selfie !== 'string' || !d.selfie.startsWith('/9j/') || d.selfie.length > 2000000) return out({ err: 'Take the selfie again.' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const now = new Date(), day = Utilities.formatDate(now, TZ, 'yyyy-MM-dd'), time = Utilities.formatDate(now, TZ, 'HH:mm');
    const code = String(d.code || '').trim().toUpperCase(), roster = read('Roster');
    const me = roster.find(r => code.length >= 8 && String(r.Code).trim().toUpperCase() === code && String(r.Active).trim().toLowerCase() === 'yes');
    if (!me) return out({ err: 'Code not known.' });
    const dev = hash(d.device);
    if (me.Device && me.Device !== dev) return out({ err: 'This code is tied to another phone. Ask Shashi to reset it.' });
    if (roster.some(r => r._row !== me._row && r.Device === dev)) return out({ err: 'This phone is already used by another person.' });

    const mine = read('Attendance').filter(r => ds(r.Date) === day && String(r.Code) === String(me.Code));
    // A punch belongs to the person's nearest set time within 30 minutes. Anything else is kept as Extra.
    const mins = v => { const s = v instanceof Date ? Utilities.formatDate(v, TZ, 'HH:mm') : String(v).trim(); const m = s.match(/^(\d{1,2}):(\d{2})$/); return m ? +m[1] * 60 + +m[2] : NaN; };
    const weekend = new Date(day + 'T00:00:00Z').getUTCDay() % 6 === 0;
    const cell = (weekend && me.Weekend) || me.Times || '';
    const times = (cell instanceof Date ? Utilities.formatDate(cell, TZ, 'HH:mm') : String(cell)).split(/[,;]/).map(t => t.trim()).filter(t => !isNaN(mins(t)));
    const gap = t => Math.abs(mins(time) - mins(t));
    const slot = times.filter(t => gap(t) <= 30).sort((a, b) => gap(a) - gap(b))[0];
    const kind = slot ? slot + ' slot' : 'Extra';
    // A lost reply or a second tap returns the row already saved.
    // A slot saved with FAR or DAYCODE can be done again after 2 minutes.
    const clean = r => !/FAR|DAYCODE/.test(String(r.Flags));
    const same = mine.filter(r => String(r.Kind) === kind && (mins(time) - mins(r.Time) < (slot ? 2 : 10) || (slot && clean(r))))[0];
    if (same) return out({ ok: true, type: kind, time: String(same.Time), name: me.Name, flags: String(same.Flags || '').split(' ').filter(String) });
    if (!same && mine.length >= 12) return out({ err: 'Too many punches today.' });
    if (!slot && mine.filter(r => String(r.Kind) === 'Extra').length >= 8) return out({ err: 'Too many extra punches today.' });

    const near = read('Sites').filter(s => [s.Lat, s.Lng, s.Metres].every(v => v !== '' && isFinite(+v)))
      .map(s => ({ site: String(s.Site), m: metres(d.lat, d.lng, +s.Lat, +s.Lng), limit: +s.Metres }))
      .sort((a, b) => a.m - b.m)[0];
    const flags = [];
    if (!slot && times.length) flags.push('OFFTIME');
    if (!near) flags.push('NO_SITE');
    else {
      if (near.m > near.limit) flags.push('FAR');
      const want = read('Codes').find(c => ds(c.Date) === day && String(c.Site) === near.site);
      if (!want || String(want.DayCode).trim() !== String(d.day || '').trim()) flags.push('DAYCODE');
    }
    if (!num(d.acc, 100000) || d.acc > 200) flags.push('WEAK_GPS');

    const blob = Utilities.newBlob(Utilities.base64Decode(d.selfie), 'image/jpeg', day + '_' + time.replace(':', '') + '_' + me._row + '_' + kind + '.jpg');
    const file = Drive.Files.create({ name: blob.getName(), parents: [PropertiesService.getScriptProperties().getProperty('FOLDER')] }, blob);
    if (!me.Device) tab('Roster').getRange(me._row, me._col('Device')).setValue(dev);
    tab('Attendance').appendRow([day, me.Code, me.Name, near ? near.site : '', kind, time, d.lat, d.lng, num(d.acc, 100000) ? Math.round(d.acc) : '', near ? near.m : '', flags.join(' '), 'https://drive.google.com/file/d/' + file.id + '/view']);
    SpreadsheetApp.flush();
    return out({ ok: true, type: kind, time: time, name: me.Name, flags: flags });
  } finally { lock.releaseLock(); }
}
