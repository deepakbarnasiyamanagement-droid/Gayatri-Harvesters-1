// SeasonCode.gs - सीज़न: 1 जनवरी से 30 जून = Wheat, 1 जुलाई से 31 दिसंबर = Soyabean
// हर एंट्री की Season शीट में सेव होती है। तारीख आज की रहती है।
// सूची: पहले सीज़न से चालू सीज़न तक, और उसके आगे के 2 सीज़न (उनमें भी एंट्री हो सकती है)
const SEASON_FIRST_BASE = 'Wheat';
const SEASON_FIRST_YEAR = 2026;
const SEASON_FUTURE_COUNT = 1;

function seasonFromDate_(d) {
  const tz = Session.getScriptTimeZone();
  const month = Number(Utilities.formatDate(d, tz, 'M'));
  const year = Number(Utilities.formatDate(d, tz, 'yyyy'));
  const base = month <= 6 ? 'Wheat' : 'Soyabean';
  return { base: base, year: year, label: base + ' ' + year };
}

// कैलेंडर के हिसाब से आज का सीज़न
function currentSeason_() {
  return seasonFromDate_(new Date()).label;
}

// ड्रॉपडाउन में चुना हुआ सीज़न। नया सीज़न शुरू होते ही अपने-आप आज वाला सीज़न बन जाता है।
function getActiveSeason_() {
  const props = PropertiesService.getScriptProperties();
  const cur = currentSeason_();
  if (props.getProperty('activeCur') !== cur) return cur;
  return props.getProperty('activeSeason') || cur;
}

function setActiveSeason(label) {
  const ok = listSeasons_().some(function (s) { return s.label === label; });
  if (!ok) throw new Error('Season sahi nahi hai');
  const props = PropertiesService.getScriptProperties();
  props.setProperty('activeSeason', label);
  props.setProperty('activeCur', currentSeason_());
  return getSeasonList();
}

function seasonIndex_(base, year) {
  return year * 2 + (base === 'Soyabean' ? 1 : 0);
}

// पहले सीज़न से चालू सीज़न + आगे के सीज़न, सबसे पुराना पहले
function listSeasons_() {
  const cur = seasonFromDate_(new Date());
  const from = seasonIndex_(SEASON_FIRST_BASE, SEASON_FIRST_YEAR);
  const to = seasonIndex_(cur.base, cur.year) + SEASON_FUTURE_COUNT;
  const out = [];
  for (let i = from; i <= to; i++) {
    const year = Math.floor(i / 2);
    const base = i % 2 === 0 ? 'Wheat' : 'Soyabean';
    out.push({ base: base, year: year, label: base + ' ' + year });
  }
  return out;
}

// ड्रॉपडाउन के लिए: सबसे नया ऊपर, चुना हुआ सीज़न, और हर सीज़न का बिल टोटल
function getSeasonList() {
  const totals = {};
  getSheet_(BILL_SHEET, BILL_HEADERS).getDataRange().getValues().slice(1).forEach(function (r) {
    if (String(r[0]).trim() === '') return;
    const k = String(r[2]).trim();
    totals[k] = (totals[k] || 0) + (Number(r[9]) || 0);
  });
  return {
    live: currentSeason_(),
    active: getActiveSeason_(),
    seasons: listSeasons_().reverse().map(function (s) {
      return { base: s.base, label: s.label, billTotal: totals[s.label] || 0 };
    })
  };
}

// शीट में "Season" कॉलम ढूँढता है, न हो तो आख़िर में जोड़ता है। 0-based index लौटाता है।
function seasonCol_(sh) {
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const hdr = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (v) { return String(v).trim(); });
  let idx = hdr.indexOf('Season');
  if (idx < 0) {
    sh.getRange(1, lastCol + 1).setValue('Season');
    idx = lastCol;
  }
  return idx;
}

// सीज़न के हिसाब की पंक्तियाँ (हेडर छोड़कर)
function seasonRows_(sh, sel) {
  const idx = seasonCol_(sh);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, idx + 1).getValues()
    .filter(function (r) { return String(r[idx]).trim() === sel; });
}

// नई एंट्री: तारीख आज की, सीज़न = ड्रॉपडाउन में चुना हुआ
function appendSeasonRow_(sh, values) {
  const idx = seasonCol_(sh);
  const row = values.slice();
  while (row.length < idx) row.push('');
  row[idx] = getActiveSeason_();
  sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
}

// चुने हुए सीज़न का पूरा हिसाब
function getSeasonView(label) {
  const sel = label || getActiveSeason_();
  const bills = billEntries_(sel);
  const dsl = getDieselState(sel);
  const svc = getServiceState(sel);
  const emi = getEmiData(sel);
  const logs = creditLogRows_(sel);
  const tr = getTractorState(sel);

  const billTotal = bills.reduce(function (s, b) { return s + b.total; }, 0);
  const billReceived = bills.reduce(function (s, b) { return s + b.cash + b.online; }, 0);
  const recovered = logs.reduce(function (s, l) { return s + l.amount; }, 0);

  // इस सीज़न के बिलों की खुली उधारी
  const estSet = {};
  bills.forEach(function (b) { estSet[b.no] = true; });
  const outstanding = creditRows_().rows
    .filter(function (x) { return String(x.v[9]).trim() === 'Open' && estSet[String(x.v[5])]; })
    .reduce(function (s, x) { return s + (Number(x.v[7]) || 0); }, 0);

  const tractorExp = tr.total;
  const expenses = dsl.total + svc.total + tractorExp + emi.total;
  const income = billReceived + recovered;

  return {
    label: sel,
    live: sel === currentSeason_(),
    billTotal: billTotal,
    income: income,
    billReceived: billReceived,
    recovered: recovered,
    outstanding: outstanding,
    dieselTotal: dsl.total,
    serviceTotal: svc.total,
    tractorExp: tractorExp,
    emiTotal: emi.total,
    expenses: expenses,
    profit: income - expenses,
    bills: bills.slice(0, 300),
    diesel: dsl.entries.slice(0, 300),
    service: svc.entries.slice(0, 300),
    emi: emi.entries.slice(0, 300),
    credit: logs.slice().reverse().slice(0, 300)
  };
}
function getHomeAll() {
  return {
    summary: getHomeSummary(),
    emi: getEmiData().total,
    seasons: getSeasonList()
  };
}
