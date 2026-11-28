/**
 * Travel Personality Passport — stamp wall backend.
 * 1. Works from a Google Sheet (Extensions → Apps Script) or standalone at script.google.com.
 * 2. Replace everything in Code.gs with this file and click Save.
 * 3. Deploy → New deployment → Web app. Execute as: Me. Who has access: Anyone.
 * 4. Copy the web app URL (ends in /exec) and paste it into API in index.html.
 */
const SHEET = 'wall';
const COLS = ['id','name','type','second','group','tier','len','dist','sc','createdAt','token'];

function book_() {
  const active = SpreadsheetApp.getActive();
  if (active) return active;
  // Standalone script: create (once) and reuse a sheet called "Travel Passport Wall" in your Drive.
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const ss = SpreadsheetApp.create('Travel Passport Wall');
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

function sheet_() {
  const ss = book_();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) { sh = ss.insertSheet(SHEET); sh.appendRow(COLS); sh.setFrozenRows(1); }
  return sh;
}
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
const clean_ = (v, n) => { const s = String(v == null ? '' : v).slice(0, n); return /^[=+\-@]/.test(s) ? "'" + s : s; };
const idx_ = (v, max) => { const x = Number(v); return Number.isInteger(x) && x >= 0 && x <= max ? x : 0; };
const TYPES = ['E','C','B','L','F','U','N','M'];

function doGet() {
  const values = sheet_().getDataRange().getValues();
  const rows = values.slice(1).filter(r => r[0]).map(r => {
    let sc = {}; try { sc = JSON.parse(r[8]); } catch (e) {}
    return { id: r[0], name: r[1], type: r[2], second: r[3], group: r[4], tier: r[5], len: r[6], dist: r[7], sc: sc, createdAt: Number(r[9]) };
  }); // token (column 11) is never sent back
  return out_({ ok: true, rows: rows.slice(-300) });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents);
    const sh = sheet_();
    if (body.action === 'add') {
      const d = body.doc || {};
      if (TYPES.indexOf(d.type) < 0) return out_({ ok: false });
      const sc = {};
      TYPES.forEach(k => { sc[k] = Math.max(0, Math.min(99, Number((d.sc || {})[k]) || 0)); });
      sh.appendRow([
        clean_(d.id, 40), clean_(d.name, 30), d.type,
        TYPES.indexOf(d.second) >= 0 ? d.second : d.type,
        idx_(d.group, 3), idx_(d.tier, 3), idx_(d.len, 3), idx_(d.dist, 3),
        JSON.stringify(sc), Date.now(), clean_(d.token, 60)
      ]);
      return out_({ ok: true });
    }
    if (body.action === 'delete') {
      const values = sh.getDataRange().getValues();
      for (let i = values.length - 1; i >= 1; i--) {
        if (values[i][0] === body.id && values[i][10] && values[i][10] === body.token) {
          sh.deleteRow(i + 1);
          return out_({ ok: true });
        }
      }
      return out_({ ok: false });
    }
    return out_({ ok: false });
  } catch (err) {
    return out_({ ok: false });
  } finally {
    lock.releaseLock();
  }
}
