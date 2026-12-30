// Paste into Extensions > Apps Script in your Google Sheet, then Deploy > Manage deployments > edit > New version.
// Execute as: Me. Who has access: Anyone. Copy the web app URL into the Stock Book app on every phone.
function put_(name, rows) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const s = ss.getSheetByName(name) || ss.insertSheet(name);
  s.clear();
  if (rows.length) s.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
}
function read_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Data');
  const t = s ? s.getDataRange().getValues().map(r => r[0]).join('') : '';
  return t ? JSON.parse(t) : { log: [], del: [] };
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents), cur = read_();
    const del = {};
    (cur.del || []).concat(d.state.del || []).forEach(x => del[String(x)] = 1);
    const map = {};
    (cur.log || []).concat(d.state.log || []).forEach(x => { if (!del[String(x.id)]) map[String(x.id)] = x; });
    const log = Object.keys(map).map(k => map[k]).sort((a, b) => a.ts < b.ts ? 1 : a.ts > b.ts ? -1 : 0);
    const dels = Object.keys(del);
    const pad = {}; d.paddocks.forEach(p => pad[p.id] = p);
    const nm = id => pad[id] ? pad[id].name : id;
    const stock = {};
    const add = (p, c, n) => { const k = p + '|' + c, v = (stock[k] || 0) + n; if (v > 0) stock[k] = v; else delete stock[k]; };
    log.slice().reverse().forEach(x => {
      if (x.t === 'move') { add(x.from, x.cls, -x.n); add(x.to, x.cls, x.n); }
      else if (x.t !== 'treat') add(x.p, x.cls, x.n);
    });
    const rows = [['Property', 'Paddock', 'Class', 'Head']];
    Object.keys(stock).forEach(k => { const [p, c] = k.split('|'); if (pad[p]) rows.push([pad[p].prop, pad[p].name, c, stock[k]]); });
    const lrows = [['Date', 'Type', 'From', 'To', 'Class', 'Head', 'Note', 'By']];
    log.forEach(x => {
      const tr = x.t === 'treat' ? [x.kind, x.product, x.whp > 0 ? 'WHP ' + x.whp + 'd' : '', x.esi > 0 ? 'ESI ' + x.esi + 'd' : ''].filter(String).join(', ') : '';
      lrows.push([x.date, x.t === 'move' ? 'Move' : x.t === 'treat' ? 'Treatment' : 'Adjust',
        nm(x.t === 'move' ? x.from : x.p), x.t === 'move' ? nm(x.to) : '', x.cls, x.n,
        [tr, x.note].filter(String).join(' · '), x.by || '']);
    });
    put_('Stock', rows);
    put_('Log', lrows);
    const txt = JSON.stringify({ log: log, del: dels }), chunks = [];
    for (let i = 0; i < txt.length; i += 40000) chunks.push([txt.slice(i, i + 40000)]);
    put_('Data', chunks);
    return json_({ ok: true, log: log, del: dels });
  } finally {
    lock.releaseLock();
  }
}
function doGet() {
  return json_(read_());
}
