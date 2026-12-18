function setup() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const p = PropertiesService.getScriptProperties();
  const key = p.getProperty('key') || Utilities.getUuid() + Utilities.getUuid();
  p.setProperties({book: book.getId(), key: key});
  if (!book.getSheetByName('SplitLog_v2')) {
    book.insertSheet('SplitLog_v2').appendRow(['Record','Revision','JSON']);
  }
  SpreadsheetApp.getUi().alert('Private sync key (copy into SplitLog)\n' + key);
}

function doPost(e) {
  const reply = x => ContentService.createTextOutput(JSON.stringify(x))
    .setMimeType(ContentService.MimeType.JSON);
  const p = PropertiesService.getScriptProperties();
  const q = JSON.parse(e.postData.contents);
  if (!q.key || q.key !== p.getProperty('key')) return reply({error:'Wrong key'});
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const s = SpreadsheetApp.openById(p.getProperty('book')).getSheetByName('SplitLog_v2');
    const rows = s.getDataRange().getValues();
    const index = new Map(rows.map((r,i) => [r[0],i]));
    const conflicts = [];
    for (const [id,v] of Object.entries(q.changes)) {
      const data = JSON.stringify(v.data);
      if (!/^(plan|w-[a-zA-Z0-9-]+)$/.test(id) || !data.startsWith('{') || data.length > 48000)
        return reply({error:'Invalid or oversized record'});
      const i = index.get(id);
      const rev = i ? rows[i][1] : 0;
      if (i && rows[i][2] === data) continue;
      if (v.rev !== rev) { conflicts.push(id); continue; }
      const row = [id, rev+1, data];
      if (i) rows[i] = row;
      else rows.push(row);
      s.getRange(i ? i+1 : rows.length,1,1,3).setValues([row]);
    }
    SpreadsheetApp.flush();
    return reply({conflicts, records: rows.slice(1)
      .filter(r => r[1] !== q.known[r[0]])
      .map(([id,rev,json]) => [id,rev,JSON.parse(json)])});
  } finally { lock.releaseLock(); }
}
