const BILL_SHEET = 'Bills';
const CREDIT_SHEET = 'Credits';
const CREDIT_LOG_SHEET = 'CreditLog';
const BILL_DEFAULT_RATE = 1100;
// Bills शीट: H कॉलम (index 7) "Discount (₹)" है। पुरानी शीट में H1 का नाम बदल दें।
const BILL_HEADERS = ['Est No', 'Date & Time', 'Season', 'Customer', 'Mobile', 'Village', 'Bigha', 'Discount (₹)', 'Rate (₹)', 'Total (₹)', 'Cash (₹)', 'Online (₹)', 'Credit (₹)', 'Due Date'];
const CREDIT_HEADERS = ['ID', 'Created', 'Customer', 'Mobile', 'Village', 'Est No', 'Original (₹)', 'Balance (₹)', 'Due Date', 'Status', 'Paid At'];
const CREDIT_LOG_HEADERS = ['Date & Time', 'Credit ID', 'Customer', 'Type', 'Amount (₹)', 'Balance After (₹)'];

// v2 (तेज़): एक बार खुली शीट इस्तेमाल होती है (Code.gs का gss_())
function ss_() {
  return gss_();
}

function getSheet_(name, headers) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function nowParts_() {
  const tz = Session.getScriptTimeZone();
  const now = new Date();
  return {
    time: Utilities.formatDate(now, tz, 'dd MMM yyyy, h:mm a'),
    year: Utilities.formatDate(now, tz, 'yyyy'),
    day: Utilities.formatDate(now, tz, 'yyyy-MM-dd')
  };
}

function addDaysText_(days) {
  return Utilities.formatDate(new Date(Date.now() + days * 86400000), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function withBillLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

// डिफ़ॉल्ट रेट: बिल पेज के ऊपर वाले बॉक्स से सेट होता है, हर नए बिल में वही चलता है
function getDefaultBillRate_() {
  const v = PropertiesService.getScriptProperties().getProperty('billDefaultRate');
  return v ? Number(v) : BILL_DEFAULT_RATE;
}

function setBillDefaultRate(rate) {
  const r = Number(rate);
  if (!(r > 0)) throw new Error('Rate sahi se daalein');
  PropertiesService.getScriptProperties().setProperty('billDefaultRate', String(r));
  return { defaultRate: r };
}

// चुने हुए सीज़न के बिल (नए पहले)
function billEntries_(season) {
  const sel = season || getActiveSeason_();
  const sh = getSheet_(BILL_SHEET, BILL_HEADERS);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, BILL_HEADERS.length).getValues()
    .filter(function (r) { return String(r[0]).trim() !== '' && String(r[2]).trim() === sel; })
    .map(function (r) {
      return {
        no: String(r[0]), time: String(r[1]), season: String(r[2]), customer: String(r[3]),
        mobile: String(r[4]), village: String(r[5]), bigha: Number(r[6]),
        discount: Number(r[7]) || 0, rate: Number(r[8]), total: Number(r[9]),
        cash: Number(r[10]), online: Number(r[11]), credit: Number(r[12]), due: String(r[13] || '')
      };
    })
    .reverse();
}

// सबसे बड़ा EST नंबर + 1 (हटे हुए बिल का नंबर दोबारा नहीं आता)
function nextEstNo_() {
  const sh = getSheet_(BILL_SHEET, BILL_HEADERS);
  const last = sh.getLastRow();
  let max = 0;
  if (last >= 2) {
    sh.getRange(2, 1, last - 1, 1).getValues().forEach(function (r) {
      const n = parseInt(String(r[0]).replace(/\D/g, ''), 10) || 0;
      if (n > max) max = n;
    });
  }
  return 'EST-' + String(max + 1).padStart(4, '0');
}

function getBillData() {
  const bills = billEntries_();
  return {
    estNo: nextEstNo_(),
    defaultRate: getDefaultBillRate_(),
    season: getActiveSeason_(),
    bills: bills.slice(0, 300),
    billTotal: bills.reduce(function (s, b) { return s + b.total; }, 0)
  };
}

// फ़ॉर्म की जाँच और हिसाब (सेव और एडिट दोनों के लिए)
function billRecord_(p) {
  const customer = String(p.customer || '').trim();
  const rawMobile = String(p.mobile || '').trim();
  const mobile = rawMobile.replace(/\D/g, '').slice(-10);
  const village = String(p.village || '').trim();
  const bigha = Number(p.bigha);
  const rate = Number(p.rate);
  const discount = Number(p.discount) || 0;
  const cash = Number(p.cash) || 0;
  const online = Number(p.online) || 0;
  const days = parseInt(p.days, 10) || 0;

  if (!customer) throw new Error('Customer ka naam likhein');
  if (rawMobile !== '' && mobile.length !== 10) throw new Error('Mobile 10 digit ka hona chahiye');
  if (!(bigha > 0)) throw new Error('Bigha sahi se daalein');
  if (!(rate > 0)) throw new Error('Rate sahi se daalein');
  if (discount < 0 || cash < 0 || online < 0) throw new Error('Amount negative nahi ho sakta');
  const total = Math.round(bigha * rate) - discount;
  if (total < 0) throw new Error('Discount total se zyada hai');
  const credit = total - cash - online;
  if (credit < 0) throw new Error('Cash + online, total se zyada hai');
  if (credit > 0 && days < 1) throw new Error('Credit ke liye due days daalein');
  return {
    customer: customer, mobile: mobile, village: village, bigha: bigha, rate: rate,
    discount: discount, cash: cash, online: online, total: total, credit: credit, days: days
  };
}

function billObj_(no, time, season, rec, dueText) {
  return {
    no: no, time: time, season: season, customer: rec.customer, mobile: rec.mobile, village: rec.village,
    bigha: rec.bigha, discount: rec.discount, rate: rec.rate, total: rec.total, cash: rec.cash,
    online: rec.online, credit: rec.credit, due: dueText
  };
}

function writeCredit_(est, rec, dueText, timeText) {
  const cs = getSheet_(CREDIT_SHEET, CREDIT_HEADERS);
  const cr = cs.getLastRow() + 1;
  cs.getRange(cr, 4).setNumberFormat('@');
  cs.getRange(cr, 9).setNumberFormat('@');
  cs.getRange(cr, 1, 1, CREDIT_HEADERS.length).setValues([[
    Utilities.getUuid().slice(0, 8), timeText, rec.customer, rec.mobile, rec.village, est, rec.credit, rec.credit, dueText, 'Open', ''
  ]]);
}

// नया बिल सेव
function saveBill(p) {
  return withBillLock_(function () {
    const rec = billRecord_(p);
    const np = nowParts_();
    const est = nextEstNo_();
    const season = getActiveSeason_();
    const dueText = rec.credit > 0 ? addDaysText_(rec.days) : '';
    const sh = getSheet_(BILL_SHEET, BILL_HEADERS);
    const br = sh.getLastRow() + 1;
    sh.getRange(br, 5).setNumberFormat('@');
    sh.getRange(br, 14).setNumberFormat('@');
    sh.getRange(br, 1, 1, BILL_HEADERS.length).setValues([[
      est, np.time, season, rec.customer, rec.mobile, rec.village, rec.bigha, rec.discount, rec.rate,
      rec.total, rec.cash, rec.online, rec.credit, dueText
    ]]);
    if (rec.credit > 0) writeCredit_(est, rec, dueText, np.time);
    SpreadsheetApp.flush();
    return { ok: true, bill: billObj_(est, np.time, season, rec, dueText) };
  });
}

function findBillRow_(no) {
  const sh = getSheet_(BILL_SHEET, BILL_HEADERS);
  const last = sh.getLastRow();
  if (last < 2) return null;
  const vals = sh.getRange(2, 1, last - 1, BILL_HEADERS.length).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0]) === String(no)) return { sh: sh, row: i + 2, v: vals[i] };
  }
  return null;
}

// इस उधारी पर अब तक मिली रकम
function creditRecovered_(id) {
  const ls = getSheet_(CREDIT_LOG_SHEET, CREDIT_LOG_HEADERS);
  const ll = ls.getLastRow();
  if (ll < 2) return 0;
  return ls.getRange(2, 1, ll - 1, CREDIT_LOG_HEADERS.length).getValues()
    .filter(function (r) { return String(r[1]) === String(id); })
    .reduce(function (s, r) { return s + (Number(r[4]) || 0); }, 0);
}

// एडिट: बिल की लाइन और उससे जुड़ी उधारी दोनों बदलते हैं
function updateBill(no, p) {
  return withBillLock_(function () {
    const f = findBillRow_(no);
    if (!f) throw new Error('Bill nahi mila');
    const rec = billRecord_(p);
    const time = String(f.v[1]);
    const season = String(f.v[2]);
    const dueText = rec.credit > 0 ? addDaysText_(rec.days) : '';

    const cs = getSheet_(CREDIT_SHEET, CREDIT_HEADERS);
    const cl = cs.getLastRow();
    const cvals = cl < 2 ? [] : cs.getRange(2, 1, cl - 1, CREDIT_HEADERS.length).getValues();
    let cf = null;
    for (let i = cvals.length - 1; i >= 0; i--) {
      if (String(cvals[i][5]) === String(no) && String(cvals[i][9]).trim() !== 'Deleted') {
        cf = { row: i + 2, v: cvals[i] };
        break;
      }
    }
    if (cf) {
      const bal = rec.credit - creditRecovered_(String(cf.v[0]));
      if (bal < 0) throw new Error('Ab tak ki vasooli se credit kam nahi ho sakta');
      cs.getRange(cf.row, 4).setNumberFormat('@');
      cs.getRange(cf.row, 9).setNumberFormat('@');
      cs.getRange(cf.row, 3, 1, 9).setValues([[
        rec.customer, rec.mobile, rec.village, no, rec.credit, bal, dueText,
        bal > 0 ? 'Open' : 'Paid', bal > 0 ? '' : nowParts_().time
      ]]);
    } else if (rec.credit > 0) {
      writeCredit_(no, rec, dueText, time);
    }

    f.sh.getRange(f.row, 5).setNumberFormat('@');
    f.sh.getRange(f.row, 14).setNumberFormat('@');
    f.sh.getRange(f.row, 1, 1, BILL_HEADERS.length).setValues([[
      no, time, season, rec.customer, rec.mobile, rec.village, rec.bigha, rec.discount, rec.rate,
      rec.total, rec.cash, rec.online, rec.credit, dueText
    ]]);
    SpreadsheetApp.flush();
    return { ok: true, bill: billObj_(no, time, season, rec, dueText) };
  });
}

// डिलीट: बिल, उसकी उधारी और उधारी की वसूली की लाइनें, सब हटती हैं
function deleteBill(no) {
  return withBillLock_(function () {
    const f = findBillRow_(no);
    if (!f) throw new Error('Bill nahi mila');
    f.sh.deleteRow(f.row);

    const cs = getSheet_(CREDIT_SHEET, CREDIT_HEADERS);
    const cl = cs.getLastRow();
    const ids = {};
    if (cl >= 2) {
      const cvals = cs.getRange(2, 1, cl - 1, CREDIT_HEADERS.length).getValues();
      for (let i = cvals.length - 1; i >= 0; i--) {
        if (String(cvals[i][5]) === String(no)) {
          ids[String(cvals[i][0])] = true;
          cs.deleteRow(i + 2);
        }
      }
    }

    const ls = getSheet_(CREDIT_LOG_SHEET, CREDIT_LOG_HEADERS);
    const ll = ls.getLastRow();
    if (ll >= 2) {
      const lvals = ls.getRange(2, 1, ll - 1, CREDIT_LOG_HEADERS.length).getValues();
      for (let i = lvals.length - 1; i >= 0; i--) {
        if (ids[String(lvals[i][1])]) ls.deleteRow(i + 2);
      }
    }
    SpreadsheetApp.flush();
    return { ok: true };
  });
}
