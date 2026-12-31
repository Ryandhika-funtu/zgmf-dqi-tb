/**
 * Backend DQI TB (hanya membaca). Sheet diisi langsung oleh task harian.
 * Terbuka tanpa PIN. Kolom email dan nama lengkap tidak dikirim.
 * Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 */
var SHEET_ID = '1m4IrHkT5Ezctq5UN_LNCqQjUNktvzoaTWbkLfd0MGPY';
var REPORTS = ['WTU WTC', 'WFR', 'In Transit', 'Open Order', 'Closing Revision', 'Robbing',
  'WTU WTC Will', 'WFR Will', 'Not Overdue', 'Closing 7 Days'];

var PLANTS = ['GAH1', 'GAH3', 'WSBS'];
var PLANT_COLS = { 'In Transit': ['Rec.Plant', 'Supp.Plant'], 'Open Order': ['PlntWkCnt'], 'Not Overdue': ['PlntWkCnt'], 'Robbing': ['Station Donor'] };

function doPost(e) {
  try {
    var fresh = e && e.postData && /"fresh":true/.test(e.postData.contents);
    var cache = CacheService.getScriptCache(), text = fresh ? null : readCache(cache);
    if (!text) {
      text = JSON.stringify(build());
      writeCache(cache, text);
    }
    return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return json({ error: String(err.message || err) });
  }
}

function build() {
  var book = SpreadsheetApp.openById(SHEET_ID), reports = {};
  REPORTS.forEach(function (name) {
    var sh = book.getSheetByName(name);
    if (!sh || sh.getLastRow() < 1) return;
    var v = sh.getDataRange().getDisplayValues(), head = v[0];
    var cols = (PLANT_COLS[name] || ['Plant']).map(function (c) { return head.indexOf(c); });
    var st = head.indexOf('Status'), os = head.indexOf('Order Status');
    // hanya baris yang ditampilkan web, supaya kiriman kecil dan cepat
    var rows = v.slice(1).filter(function (row) {
      if (!cols.some(function (i) { return PLANTS.indexOf(row[i]) >= 0; })) return false;
      return name !== 'Closing Revision' || row[st].toLowerCase() !== 'closed' || row[os].toUpperCase() !== 'OK';
    });
    var keep = head.map(function (h, i) { return /mail|full name/i.test(h) ? -1 : i; }).filter(function (i) { return i >= 0; });
    var cut = function (row) { return keep.map(function (i) { return row[i]; }); };
    reports[name] = { header: cut(head), rows: rows.map(cut) };
  });
  var top = book.getSheetByName('Summary').getRange('A1:A2').getDisplayValues();
  return { title: top[0][0], note: top[1][0], reports: reports };
}

/* Cache Apps Script maksimal 100 KB per kunci, jadi dipecah. */
function writeCache(cache, text) {
  var parts = {}, n = Math.ceil(text.length / 30000);
  for (var i = 0; i < n; i++) parts['d' + i] = text.substr(i * 30000, 30000);
  parts.n = String(n);
  cache.putAll(parts, 21600);
}

function readCache(cache) {
  var n = Number(cache.get('n'));
  if (!n) return null;
  var keys = [];
  for (var i = 0; i < n; i++) keys.push('d' + i);
  var parts = cache.getAll(keys);
  var text = keys.map(function (k) { return parts[k] || ''; }).join('');
  return keys.every(function (k) { return parts[k]; }) ? text : null;
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
