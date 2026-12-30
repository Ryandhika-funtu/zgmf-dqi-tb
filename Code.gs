/**
 * Backend DQI TB (hanya membaca). Sheet diisi langsung oleh task harian.
 * Terbuka tanpa PIN. Kolom email dan nama lengkap tidak dikirim.
 * Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 */
var SHEET_ID = '1m4IrHkT5Ezctq5UN_LNCqQjUNktvzoaTWbkLfd0MGPY';
var REPORTS = ['WTU WTC', 'WFR', 'In Transit', 'Open Order', 'Not Overdue',
  'Closing Revision', 'Closing 7 Days', 'Robbing'];

function doPost() {
  try {
    var book = SpreadsheetApp.openById(SHEET_ID), reports = {};
    REPORTS.forEach(function (name) {
      var sh = book.getSheetByName(name);
      if (!sh || sh.getLastRow() < 1) return;
      var v = sh.getDataRange().getDisplayValues();
      var keep = v[0].map(function (h, i) { return /mail|full name/i.test(h) ? -1 : i; }).filter(function (i) { return i >= 0; });
      var cut = v.map(function (row) { return keep.map(function (i) { return row[i]; }); });
      reports[name] = { header: cut[0], rows: cut.slice(1) };
    });
    var top = book.getSheetByName('Summary').getRange('A1:A2').getDisplayValues();
    return json({ title: top[0][0], note: top[1][0], reports: reports });
  } catch (err) {
    return json({ error: String(err.message || err) });
  }
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
