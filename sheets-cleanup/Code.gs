/**
 * Orders cleanup for Google Sheets (Apps Script).
 * Reads the sheet "Raw" (text export), writes "Clean" and "Summary".
 * Demo data is FICTIONAL. The pure functions at the top have no Google dependency and were tested in Node;
 * the part that reads and writes the sheet (cleanOrders) was NOT run in a real Google Sheet.
 */

function parseDate_(s) {
  s = String(s).trim();
  var m = s.indexOf('-') >= 0 ? s.match(/^(\d{4})-(\d{2})-(\d{2})$/) : s.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (!m) return null;
  return s.indexOf('-') >= 0 ? [+m[1], +m[2], +m[3]] : [+m[3], +m[2], +m[1]];
}
function parsePrice_(s) {
  var t = String(s).toUpperCase().replace('€', '').replace('EUR', '').trim().replace(',', '.');
  var n = Number(t);
  return isNaN(n) || t === '' ? null : n;
}
function parseQty_(s) {
  var n = parseInt(String(s).trim().split(' ')[0], 10);
  return isNaN(n) ? null : n;
}
function properCase_(s) {
  return String(s).trim().replace(/\s+/g, ' ').toLowerCase().replace(/(^|[\s'-])([a-z\u00e0-\u00ff])/g, function (_, a, b) { return a + b.toUpperCase(); });
}
function normStatus_(s) {
  var t = String(s).trim();
  return t.toUpperCase().slice(0, 3) === 'CAN' ? 'Cancelled' : properCase_(t);
}
function normCountry_(s) {
  var t = String(s).trim().toUpperCase();
  if (t === 'NL' || t === 'NETHERLANDS') return 'NL';
  if (t === 'DE' || t === 'GERMANY') return 'DE';
  return 'BE';
}

/** rows: array of [id, customer, email, date, product, qty, price, status, country] as text. */
function cleanRows_(rows) {
  var seen = {}, clean = [], stats = { raw: rows.length, blank: 0, duplicates: 0, unique: 0, cancelled: 0, valid: 0, revenue: 0, byMonth: {}, byProduct: {}, byCustomer: {}, problems: [] };
  rows.forEach(function (r, i) {
    if (!String(r[0]).trim()) { stats.blank++; return; }
    var id = String(r[0]).replace(/ /g, '').toUpperCase();
    if (seen[id]) { stats.duplicates++; return; }
    seen[id] = true; stats.unique++;
    var d = parseDate_(r[3]), price = parsePrice_(r[6]), qty = parseQty_(r[5]);
    if (!d || price === null || qty === null) { stats.problems.push('row ' + (i + 2) + ': ' + id); return; }
    var status = normStatus_(r[7]), customer = properCase_(r[1]);
    var month = d[0] * 100 + d[1], total = status === 'Cancelled' ? 0 : Math.round(qty * price * 100) / 100;
    clean.push([id, customer, String(r[2]).trim().toLowerCase(), d[0] + '-' + ('0' + d[1]).slice(-2) + '-' + ('0' + d[2]).slice(-2), month, String(r[4]).trim(), qty, price, status, normCountry_(r[8]), total]);
    if (status === 'Cancelled') { stats.cancelled++; return; }
    stats.valid++; stats.revenue += total;
    stats.byMonth[month] = (stats.byMonth[month] || 0) + total;
    stats.byProduct[String(r[4]).trim()] = (stats.byProduct[String(r[4]).trim()] || 0) + total;
    stats.byCustomer[customer] = (stats.byCustomer[customer] || 0) + total;
  });
  stats.revenue = Math.round(stats.revenue * 100) / 100;
  return { clean: clean, stats: stats };
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Orders cleanup').addItem('Clean and summarise', 'cleanOrders').addToUi();
}

function cleanOrders() {
  var ss = SpreadsheetApp.getActive(), raw = ss.getSheetByName('Raw');
  var last = raw.getLastRow();
  if (last < 2) { SpreadsheetApp.getUi().alert('Sheet "Raw" has no data rows.'); return; }
  var rows = raw.getRange(2, 1, last - 1, 9).getDisplayValues();
  var res = cleanRows_(rows), st = res.stats;
  var out = ss.getSheetByName('Clean_script') || ss.insertSheet('Clean_script'); out.clear();
  out.getRange(1, 1, 1, 11).setValues([['Order ID', 'Customer', 'Email', 'Order date', 'Month', 'Product', 'Qty', 'Unit price EUR', 'Status', 'Country', 'Line total EUR']]).setFontWeight('bold');
  if (res.clean.length) out.getRange(2, 1, res.clean.length, 11).setValues(res.clean);
  var sm = ss.getSheetByName('Summary_script') || ss.insertSheet('Summary_script'); sm.clear();
  var lines = [['Raw rows (incl. blank)', st.raw], ['Blank rows removed', st.blank], ['Duplicate orders removed', st.duplicates], ['Unique orders', st.unique],
    ['Cancelled orders (unique)', st.cancelled], ['Valid orders', st.valid], ['Revenue EUR', st.revenue], ['Rows that could not be parsed', st.problems.length]];
  sm.getRange(1, 1, lines.length, 2).setValues(lines);
  var m = Object.keys(st.byMonth).sort().map(function (k) { return [Number(k), Math.round(st.byMonth[k] * 100) / 100]; });
  if (m.length) sm.getRange(1, 4, m.length, 2).setValues(m);
  var p = Object.keys(st.byProduct).sort().map(function (k) { return [k, Math.round(st.byProduct[k] * 100) / 100]; });
  if (p.length) sm.getRange(12, 1, p.length, 2).setValues(p);
}

if (typeof module !== 'undefined') module.exports = { cleanRows_: cleanRows_ };
