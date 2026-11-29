// AccountsCode.gs - Accounts और History: चुने हुए सीज़न का हिसाब (डिफ़ॉल्ट: ड्रॉपडाउन वाला सीज़न)
// v2: Accounts में टोटल बीघा (सीज़न के सारे बिलों का जोड़) जुड़ा

// इस सीज़न में जुड़ी उधारी की वापसी
function creditLogRows_(season) {
  const sel = season || getActiveSeason_();
  const sh = getSheet_(CREDIT_LOG_SHEET, CREDIT_LOG_HEADERS);
  const tz = Session.getScriptTimeZone();
  return seasonRows_(sh, sel)
    .filter(function (r) { return r[0] !== ''; })
    .map(function (r) {
      return {
        time: Utilities.formatDate(new Date(r[0]), tz, 'dd MMM yyyy, h:mm a'),
        id: String(r[1]),
        customer: String(r[2]),
        type: String(r[3]),
        amount: Number(r[4]) || 0,
        after: Number(r[5]) || 0
      };
    });
}

// Accounts पेज: सिर्फ़ कुल
function getAccounts(season) {
  const v = getSeasonView(season);
  const deleted = getDeletedCredits(season);
  // टोटल बीघा: सारे बिल (300 की सीमा के बिना)
  const bigha = billEntries_(v.label).reduce(function (s, b) { return s + (Number(b.bigha) || 0); }, 0);
  return {
    label: v.label,
    live: v.live,
    bigha: bigha,
    billTotal: v.billTotal,
    income: v.income,
    billReceived: v.billReceived,
    recovered: v.recovered,
    outstanding: v.outstanding,
    dieselTotal: v.dieselTotal,
    serviceTotal: v.serviceTotal,
    tractorExp: v.tractorExp,
    emiTotal: v.emiTotal,
    expenses: v.expenses,
    profit: v.profit,
    writtenOff: deleted.reduce(function (s, d) { return s + d.lost; }, 0)
  };
}

// History पेज: सारी एंट्री एक जगह
function getHistory(season) {
  const v = getSeasonView(season);
  return {
    bills: v.bills,
    diesel: v.diesel,
    service: v.service,
    emi: v.emi,
    credit: v.credit,
    deleted: getDeletedCredits(season),
    tractor: tractorEntries_(season)
  };
}
