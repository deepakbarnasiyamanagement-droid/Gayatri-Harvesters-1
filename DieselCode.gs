// DieselCode.gs - डीजल (v2, तेज़: शीट एक बार खुलती है)
const DIESEL_SHEET = 'Diesel';
const DIESEL_DEFAULT_RATE = 101;

function getDieselSheet_() {
  const ss = gss_();
  let sh = ss.getSheetByName(DIESEL_SHEET);
  if (!sh) {
    sh = ss.insertSheet(DIESEL_SHEET);
    sh.appendRow(['Date & Time', 'Name', 'Amount (₹)', 'Litres', 'Rate (₹/L)', 'Season']);
    sh.setFrozenRows(1);
  }
  return sh;
}

// आख़िरी इस्तेमाल किया हुआ रेट (अगली एंट्री का डिफ़ॉल्ट)
function getDieselRate_() {
  const v = PropertiesService.getScriptProperties().getProperty('dieselRate');
  return v ? Number(v) : DIESEL_DEFAULT_RATE;
}

// रेट, चुने हुए सीज़न की हिस्ट्री (नई पहले) और कुल रकम
function getDieselState(season) {
  const tz = Session.getScriptTimeZone();
  const sel = season || getActiveSeason_();
  const rows = seasonRows_(getDieselSheet_(), sel).filter(r => r[0] !== '');
  const entries = rows
    .map(r => ({
      time: Utilities.formatDate(new Date(r[0]), tz, 'dd MMM yyyy, h:mm a'),
      amount: Number(r[2]),
      litres: Number(r[3]),
      rate: Number(r[4])
    }))
    .reverse();
  const total = entries.reduce((sum, e) => sum + e.amount, 0);
  return { rate: getDieselRate_(), entries: entries, total: total };
}

// एंट्री जोड़ता है। रेट वही जो फ़ॉर्म में है, और वही आगे का डिफ़ॉल्ट बन जाता है।
function addDieselEntry(amount, rate) {
  const a = Number(amount);
  const r = Number(rate);
  if (!(a > 0)) throw new Error('Enter a valid amount');
  if (!(r > 0)) throw new Error('Enter a valid rate');
  const litres = Math.round((a / r) * 100) / 100;
  appendSeasonRow_(getDieselSheet_(), [new Date(), '', a, litres, r]);
  PropertiesService.getScriptProperties().setProperty('dieselRate', String(r));
  SpreadsheetApp.flush();
  return getDieselState();
}
