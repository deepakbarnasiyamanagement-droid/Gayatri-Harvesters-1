// ServiceCode.gs - सर्विस (v2, तेज़: शीट एक बार खुलती है)
const SERVICE_SHEET = 'Service';
const SERVICE_HEADERS = ['Date & Time', 'Parts', 'Parts Price (₹)', 'Labor (₹)', 'Total (₹)', 'By', 'Season'];

function getServiceSheet_() {
  const ss = gss_();
  let sh = ss.getSheetByName(SERVICE_SHEET);
  if (!sh) {
    sh = ss.insertSheet(SERVICE_SHEET);
    sh.appendRow(SERVICE_HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

// चुने हुए सीज़न की सर्विस एंट्री (नई पहले) और कुल खर्च
function getServiceState(season) {
  const tz = Session.getScriptTimeZone();
  const sel = season || getActiveSeason_();
  const rows = seasonRows_(getServiceSheet_(), sel).filter(r => r[0] !== '');
  const entries = rows
    .map(r => ({
      time: Utilities.formatDate(new Date(r[0]), tz, 'dd MMM yyyy, h:mm a'),
      parts: String(r[1]),
      partsPrice: Number(r[2]),
      labor: Number(r[3]),
      total: Number(r[4])
    }))
    .reverse();
  const total = entries.reduce((sum, e) => sum + e.total, 0);
  return { entries: entries, total: total };
}

// parts = [{name: 'Oil', price: 500}, ...]
function addService(parts, labor) {
  if (!parts || !parts.length) throw new Error('Add at least one part name');
  const lab = Number(labor) || 0;
  const partsPrice = parts.reduce((sum, p) => sum + (Number(p.price) || 0), 0);
  const partsText = parts.map(p => p.name + ' (' + (Number(p.price) || 0) + ')').join(', ');
  appendSeasonRow_(getServiceSheet_(), [new Date(), partsText, partsPrice, lab, partsPrice + lab, '']);
  SpreadsheetApp.flush();
  return getServiceState();
}
