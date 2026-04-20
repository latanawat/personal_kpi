// ════════════════════════════════════════════════════════════
// KPI Tracker — Google Apps Script Backend
// สำหรับใช้คู่กับ index.html
//
// Sheet structure (ถ้ายังไม่มี script จะสร้างให้อัตโนมัติ):
//   Sheet "Projects"  — KPI 1 & 2 (โครงการ)
//   Sheet "Issues"    — KPI 3 (tickets)
//   Sheet "Portfolio" — ผลงานเก่า
// ════════════════════════════════════════════════════════════

const SHEETS = ['Projects', 'Issues', 'Portfolio'];

// Columns ของแต่ละ sheet: A=id, B=json_blob, C+ readable fields
const SCHEMA = {
  Projects:  ['id','json_blob','name','year','status','planned_date','actual_delivery_date','on_time','related_teams','owner','doc_link','updated_at','category','size'],
  Issues:    ['id','json_blob','ticket_no','title','status','reported_date','resolved_date','sla_days','severity','assignee','doc_link','updated_at'],
  Portfolio: ['id','json_blob','name','year','tags','related_teams','doc_link','updated_at'],
};

// ─── doGet: Handle GET (JSONP supported) ────────────────────
function doGet(e) {
  const params = (e && e.parameter) || {};
  const action = params.action || 'pullAll';
  const cb = params.callback || '';

  let result;
  try {
    if (action === 'ping') {
      result = { ok: true, timestamp: new Date().toISOString() };
    } else if (action === 'pullAll') {
      result = pullAll();
    } else if (action === 'pull') {
      result = { ok: true, records: pullSheet(params.sheet) };
    } else {
      result = { ok: false, error: 'Unknown action: ' + action };
    }
  } catch (err) {
    result = { ok: false, error: err.message };
  }

  const body = JSON.stringify(result);
  if (cb) {
    return ContentService.createTextOutput(cb + '(' + body + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

// ─── doPost: Handle POST ─────────────────────────────────────
function doPost(e) {
  let result;
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action;
    const sheet = body.sheet;

    if (!SHEETS.includes(sheet)) {
      result = { ok: false, error: 'Invalid sheet: ' + sheet };
    } else if (action === 'save') {
      result = saveRecord(sheet, body.record);
    } else if (action === 'delete') {
      result = deleteRecord(sheet, body.id);
    } else {
      result = { ok: false, error: 'Unknown action: ' + action };
    }
  } catch (err) {
    result = { ok: false, error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// ─── Pull all 3 sheets ──────────────────────────────────────
function pullAll() {
  return {
    ok: true,
    projects:  pullSheet('Projects'),
    issues:    pullSheet('Issues'),
    portfolio: pullSheet('Portfolio'),
  };
}

function pullSheet(name) {
  if (!SHEETS.includes(name)) return [];
  const sh = getOrCreateSheet(name);
  const data = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;
    try { out.push(JSON.parse(row[1] || '{}')); } catch (e) {}
  }
  return out;
}

// ─── Save / Upsert ──────────────────────────────────────────
function saveRecord(name, record) {
  if (!record || !record.id) return { ok: false, error: 'Missing record.id' };
  const sh = getOrCreateSheet(name);
  const data = sh.getDataRange().getValues();
  const id = String(record.id);

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === id) {
      sh.getRange(i + 1, 1, 1, SCHEMA[name].length).setValues([buildRow(name, record)]);
      return { ok: true, action: 'updated' };
    }
  }
  sh.appendRow(buildRow(name, record));
  return { ok: true, action: 'inserted' };
}

// ─── Delete ──────────────────────────────────────────────────
function deleteRecord(name, id) {
  if (!id) return { ok: false, error: 'Missing id' };
  const sh = getOrCreateSheet(name);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      sh.deleteRow(i + 1);
      return { ok: true };
    }
  }
  return { ok: false, error: 'Not found' };
}

// ─── Helpers ────────────────────────────────────────────────
function getOrCreateSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(SCHEMA[name]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function buildRow(name, r) {
  const blob = JSON.stringify(r);
  if (name === 'Projects') {
    return [
      r.id || '', blob,
      r.name || '', r.year || '', r.status || '',
      r.planned_date || '', r.actual_delivery_date || '',
      r.on_time === true ? 'Yes' : r.on_time === false ? 'No' : '',
      r.related_teams || '', r.owner || '', r.doc_link || '',
      r.updated_at || '',
      r.category || 'Committed', r.size || 'M'
    ];
  }
  if (name === 'Issues') {
    return [
      r.id || '', blob,
      r.ticket_no || '', r.title || '', r.status || '',
      r.reported_date || '', r.resolved_date || '',
      r.sla_days != null ? r.sla_days : '',
      r.severity || '', r.assignee || '', r.doc_link || '',
      r.updated_at || ''
    ];
  }
  if (name === 'Portfolio') {
    return [
      r.id || '', blob,
      r.name || '', r.year || '', r.tags || '',
      r.related_teams || '', r.doc_link || '',
      r.updated_at || ''
    ];
  }
  return [r.id || '', blob];
}
