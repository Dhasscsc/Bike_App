// வாகன மைலேஜ் - Google Apps Script
// புதிய Google Sheet → Extensions > Apps Script → paste → Deploy > Web app (Anyone)

const FUEL = 'Fuel', VEH = 'Vehicles';
const FH = ['ID', 'வாகனம் ID', 'வாகனம்', 'தேதி', 'நேரம்', 'பங்க்', 'தொகை', 'லிட்டர்', 'விலை/லி', 'ரீடிங்', 'ஃபுல்', 'குறிப்பு'];
const VH = ['ID', 'பெயர்', 'ஐகான்'];

function sheet_(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(head);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#ccfbf1');
    sh.setFrozenRows(1);
  }
  return sh;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet() {
  try {
    const fv = sheet_(FUEL, FH).getDataRange().getValues();
    const vv = sheet_(VEH, VH).getDataRange().getValues();
    const recs = [], vehicles = [];
    for (let i = 1; i < fv.length; i++) {
      const r = fv[i]; if (!r[0]) continue;
      recs.push({ id: String(r[0]), vid: String(r[1]), date: String(r[3]), time: String(r[4]), pump: r[5],
        amt: Number(r[6]), ltr: Number(r[7]), rate: Number(r[8]), odo: Number(r[9]), full: r[10] === 'ஆம்', note: r[11] });
    }
    for (let i = 1; i < vv.length; i++) {
      const r = vv[i]; if (!r[0]) continue;
      vehicles.push({ id: String(r[0]), name: r[1], ic: r[2] });
    }
    return out_({ ok: true, recs: recs, vehicles: vehicles });
  } catch (err) { return out_({ ok: false, error: String(err) }); }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents);
    if (d.action !== 'save') return out_({ ok: false, error: 'unknown action' });
    const vehicles = d.vehicles || [];
    const names = {}; vehicles.forEach(v => names[v.id] = v.ic + ' ' + v.name);

    const vs = sheet_(VEH, VH);
    if (vs.getLastRow() > 1) vs.getRange(2, 1, vs.getLastRow() - 1, VH.length).clearContent();
    if (vehicles.length) vs.getRange(2, 1, vehicles.length, VH.length).setValues(vehicles.map(v => [v.id, v.name, v.ic]));

    const fs = sheet_(FUEL, FH);
    if (fs.getLastRow() > 1) fs.getRange(2, 1, fs.getLastRow() - 1, FH.length).clearContent();
    const rows = (d.recs || []).map(r => [r.id, r.vid, names[r.vid] || '', r.date, r.time, r.pump, r.amt, r.ltr, r.rate, r.odo, r.full ? 'ஆம்' : 'இல்லை', r.note || '']);
    if (rows.length) {
      fs.getRange(2, 4, rows.length, 2).setNumberFormat('@');
      fs.getRange(2, 1, rows.length, FH.length).setValues(rows);
    }
    return out_({ ok: true, count: rows.length });
  } catch (err) { return out_({ ok: false, error: String(err) }); }
  finally { try { lock.releaseLock(); } catch (x) {} }
}
