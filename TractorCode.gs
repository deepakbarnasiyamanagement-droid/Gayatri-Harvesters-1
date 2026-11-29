// TractorCode.gs - ट्रैक्टर का अलग हिसाब: ट्रैक्टर डीजल और ट्रैक्टर सर्विस (शीट "Tractor")
const TRACTOR_SHEET = 'Tractor';
const TRACTOR_HEADERS = ['Date & Time', 'Season', 'Type', 'Tractor', 'Litres', 'Rate (₹)', 'Amount (₹)', 'Parts', 'Labour (₹)', 'Total (₹)'];

function tractorSheet_() {
  return getSheet_(TRACTOR_SHEET, TRACTOR_HEADERS);
}

function withTractorLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

// डिफ़ॉल्ट डीजल रेट (फ़ॉर्म और पेज दोनों से बदल सकते हैं)
function tractorRate_() {
  const v = PropertiesService.getScriptProperties().getProperty('tractorDieselRate');
  return v ? Number(v) : 0;
}

function setTractorRate(rate) {
  const r = Number(rate);
  if (!(r > 0)) throw new Error('Rate sahi se daalein');
  PropertiesService.getScriptProperties().setProperty('tractorDieselRate', String(r));
  return { rate: r };
}

// चुने हुए सीज़न की ट्रैक्टर एंट्री (नई पहले)
function tractorEntries_(season) {
  const sel = season || getActiveSeason_();
  const sh = tractorSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, TRACTOR_HEADERS.length).getValues()
    .filter(function (r) { return String(r[1]).trim() === sel && String(r[2]).trim() !== ''; })
    .map(function (r) {
      return {
        time: String(r[0]),
        type: String(r[2]),
        litres: Number(r[4]) || 0,
        rate: Number(r[5]) || 0,
        amount: Number(r[6]) || 0,
        parts: String(r[7] || ''),
        labour: Number(r[8]) || 0,
        total: Number(r[9]) || 0
      };
    })
    .reverse();
}

// ट्रैक्टर पेज और होम कार्ड के लिए: कुल + पिछली 8 एंट्री
function getTractorState(season) {
  const sel = season || getActiveSeason_();
  const all = tractorEntries_(sel);
  const dieselTotal = all.filter(function (e) { return e.type === 'Diesel'; })
    .reduce(function (s, e) { return s + e.total; }, 0);
  const serviceTotal = all.filter(function (e) { return e.type === 'Service'; })
    .reduce(function (s, e) { return s + e.total; }, 0);
  return {
    season: sel,
    rate: tractorRate_(),
    recent: all.slice(0, 8),
    dieselTotal: dieselTotal,
    serviceTotal: serviceTotal,
    total: dieselTotal + serviceTotal
  };
}

// ट्रैक्टर डीजल सेव: रुपए और रेट से लीटर अपने-आप
function addTractorDiesel(p) {
  return withTractorLock_(function () {
    const amount = Number(p.amount);
    const rate = Number(p.rate);
    if (!(amount > 0)) throw new Error('Rupaye sahi se daalein');
    if (!(rate > 0)) throw new Error('Rate sahi se daalein');
    const litres = Math.round((amount / rate) * 100) / 100;
    const sh = tractorSheet_();
    sh.getRange(sh.getLastRow() + 1, 1, 1, TRACTOR_HEADERS.length).setValues([[
      nowParts_().time, getActiveSeason_(), 'Diesel', '',
      litres, rate, amount, '', 0, amount
    ]]);
    PropertiesService.getScriptProperties().setProperty('tractorDieselRate', String(rate));
    SpreadsheetApp.flush();
    return { ok: true, state: getTractorState() };
  });
}

// ट्रैक्टर सर्विस सेव (पार्ट्स की सूची + लेबर)
function addTractorService(p) {
  return withTractorLock_(function () {
    const list = (Array.isArray(p.parts) ? p.parts : [])
      .map(function (x) { return { name: String(x.name || '').trim(), price: Number(x.price) || 0 }; })
      .filter(function (x) { return x.name !== '' || x.price > 0; });
    const partsSum = list.reduce(function (s, x) { return s + x.price; }, 0);
    const labour = Math.max(0, Number(p.labour) || 0);
    const total = partsSum + labour;
    if (!(total > 0)) throw new Error('Parts ya labour ki rakam daalein');
    const partsText = list
      .filter(function (x) { return x.name !== ''; })
      .map(function (x) { return x.name + ' ₹' + x.price; })
      .join('; ');
    const sh = tractorSheet_();
    sh.getRange(sh.getLastRow() + 1, 1, 1, TRACTOR_HEADERS.length).setValues([[
      nowParts_().time, getActiveSeason_(), 'Service', '',
      '', '', '', partsText, labour, total
    ]]);
    SpreadsheetApp.flush();
    return { ok: true, state: getTractorState() };
  });
}
