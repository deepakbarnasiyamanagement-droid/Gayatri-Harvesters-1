// EmiCode.gs - EMI और अन्य खर्च (v2, तेज़: शीट एक बार खुलती है)
const EMI_SHEET = 'EMI';
const EMI_HEADERS = ['Date & Time', 'Amount (₹)', 'Note', 'Season'];

function emiSheet_() {
  const ss = gss_();
  let sh = ss.getSheetByName(EMI_SHEET);
  if (!sh) {
    sh = ss.insertSheet(EMI_SHEET);
    sh.appendRow(EMI_HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getEmiData(season) {
  const tz = Session.getScriptTimeZone();
  const sel = season || getActiveSeason_();
  const rows = seasonRows_(emiSheet_(), sel).filter(function (r) { return r[0] !== ''; });
  const entries = rows.map(function (r) {
    return {
      time: Utilities.formatDate(new Date(r[0]), tz, 'dd MMM yyyy, h:mm a'),
      amount: Number(r[1]) || 0,
      note: String(r[2] || '')
    };
  }).reverse();
  const total = entries.reduce(function (s, e) { return s + e.amount; }, 0);
  return { entries: entries.slice(0, 300), total: total };
}

function addEmi(amount, note) {
  const a = Number(amount);
  if (!(a > 0)) throw new Error('Amount sahi se daalein');
  appendSeasonRow_(emiSheet_(), [new Date(), a, String(note || '').trim()]);
  SpreadsheetApp.flush();
  return getEmiData();
}
