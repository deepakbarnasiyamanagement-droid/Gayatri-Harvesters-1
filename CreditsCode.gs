function creditRows_() {
  const sh = getSheet_(CREDIT_SHEET, CREDIT_HEADERS);
  const last = sh.getLastRow();
  const vals = last < 2 ? [] : sh.getRange(2, 1, last - 1, CREDIT_HEADERS.length).getValues();
  return { sh: sh, rows: vals.map(function (v, i) { return { row: i + 2, v: v }; }) };
}

// खुली उधारी, तारीख के हिसाब से (पुरानी पहले)
function getCredits() {
  const today = nowParts_().day;
  const items = creditRows_().rows
    .filter(function (x) { return String(x.v[9]).trim() === 'Open' && String(x.v[0]).trim() !== ''; })
    .map(function (x) {
      return {
        id: String(x.v[0]), customer: String(x.v[2]), mobile: String(x.v[3]), village: String(x.v[4]),
        est: String(x.v[5]), original: Number(x.v[6]), balance: Number(x.v[7]), due: String(x.v[8])
      };
    })
    .sort(function (a, b) { return a.due < b.due ? -1 : (a.due > b.due ? 1 : 0); });
  const due = items.filter(function (i) { return i.due <= today; });
  return {
    today: today,
    items: items,
    outstanding: items.reduce(function (s, i) { return s + i.balance; }, 0),
    dueToday: due.length,
    dueAmount: due.reduce(function (s, i) { return s + i.balance; }, 0)
  };
}

function findCredit_(id) {
  const c = creditRows_();
  for (let i = c.rows.length - 1; i >= 0; i--) {
    const x = c.rows[i];
    if (String(x.v[0]) === String(id) && String(x.v[9]).trim() === 'Open') {
      return { sh: c.sh, row: x.row, v: x.v };
    }
  }
  return null;
}

function logCredit_(id, customer, type, amount, after) {
  appendSeasonRow_(getSheet_(CREDIT_LOG_SHEET, CREDIT_LOG_HEADERS), [new Date(), id, customer, type, amount, after]);
}

function withCreditLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function creditReply_(msg) {
  SpreadsheetApp.flush();
  return { ok: true, msg: msg, data: getCredits() };
}

// पैसा मिला: कैश और ऑनलाइन दोनों। बाकी हो तो उसकी अगली तारीख।
function creditReceive(id, cash, online, days) {
  return withCreditLock_(function () {
    const f = findCredit_(id);
    if (!f) throw new Error('Credit nahi mila');
    const c = Math.max(0, Number(cash) || 0);
    const o = Math.max(0, Number(online) || 0);
    const amt = c + o;
    if (!(amt > 0)) throw new Error('Received amount daalein');
    const bal = Number(f.v[7]) || 0;
    const rem = bal - amt;
    if (rem < 0) throw new Error('Amount pending se zyada hai');
    const d = parseInt(days, 10) || 0;
    if (rem > 0 && d < 1) throw new Error('Baki rakam ke liye next date ke din daalein');

    const name = String(f.v[2]);
    if (c > 0) logCredit_(f.v[0], name, 'Cash', c, rem);
    if (o > 0) logCredit_(f.v[0], name, 'Online', o, rem);

    f.sh.getRange(f.row, 8).setValue(rem);
    if (rem === 0) {
      f.sh.getRange(f.row, 10, 1, 2).setValues([['Paid', new Date()]]);
    } else {
      f.sh.getRange(f.row, 9).setNumberFormat('@').setValue(addDaysText_(d));
    }
    return creditReply_(rem === 0 ? 'Credit clear ho gaya' : 'Saved. Baki ka next date set ho gaya');
  });
}

// सिर्फ अगली तारीख बदलना (आज से कितने दिन बाद)
function creditNext(id, days) {
  return withCreditLock_(function () {
    const f = findCredit_(id);
    if (!f) throw new Error('Credit nahi mila');
    const d = parseInt(days, 10) || 0;
    if (d < 1) throw new Error('Din daalein (1 ya usse zyada)');
    f.sh.getRange(f.row, 9).setNumberFormat('@').setValue(addDaysText_(d));
    return creditReply_('Next date saved');
  });
}

function creditDelete(id) {
  return withCreditLock_(function () {
    const f = findCredit_(id);
    if (!f) throw new Error('Credit nahi mila');
        f.sh.getRange(f.row, 10, 1, 2).setValues([['Deleted', nowParts_().time]]);
    return creditReply_('Credit deleted');
  });
}

// Home कार्ड के लिए: उधारी का कुल, आज ड्यू गिनती, और इस सीज़न का बिल
function getHomeSummary() {
  const c = getCredits();
  const v = getSeasonView();
  return {
    creditOutstanding: v.outstanding,
    dueToday: c.dueToday,
    billTotal: v.billTotal,
    tractorTotal: v.tractorExp
  };
}
// Accounts के लिए: इस सीज़न की डिलीट हुई उधारी (जो बिल इस सीज़न का है)
function getDeletedCredits(season) {
  const sel = season || getActiveSeason_();
  const estSet = {};
  billEntries_(sel).forEach(function (b) { estSet[b.no] = true; });
  return creditRows_().rows
    .filter(function (x) { return String(x.v[9]).trim() === 'Deleted' && estSet[String(x.v[5])]; })
    .map(function (x) {
      return {
        id: String(x.v[0]),
        customer: String(x.v[2]),
        mobile: String(x.v[3]),
        village: String(x.v[4]),
        est: String(x.v[5]),
        original: Number(x.v[6]) || 0,
        lost: Number(x.v[7]) || 0,
        deletedAt: String(x.v[10] || '')
      };
    })
    .reverse();
}
