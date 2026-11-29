// AppDataCode.gs - चुने हुए सीज़न का पूरा डेटा एक ही कॉल में (season नहीं दिया तो चालू सीज़न)
// v3: सीज़न का नाम ले सकता है (पीछे से सारे सीज़न लोड करने के लिए)। हर हिस्सा एक बार पढ़ा जाता है।
function getAppData(season) {
  const sel = season || getActiveSeason_();
  const v = getSeasonView(sel);                 // बिल, डीजल, सर्विस, EMI, उधारी-वसूली, ट्रैक्टर, कुल (एक बार)
  const cr = getCredits();                      // खुली उधारी (एक बार)
  const deleted = getDeletedCredits(sel);       // डिलीट हुई उधारी (एक बार)
  const tr = getTractorState(sel);              // ट्रैक्टर कुल + पिछली 8 (एक बार)
  const trAll = tractorEntries_(sel);           // ट्रैक्टर की सारी एंट्री (एक बार)
  const writtenOff = deleted.reduce(function (s, d) { return s + d.lost; }, 0);

  return {
    syncTime: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, h:mm a'),
    active: sel,
    live: v.live,
    today: cr.today,
    summary: {
      creditOutstanding: v.outstanding,
      dueToday: cr.dueToday,
      billTotal: v.billTotal,
      tractorTotal: v.tractorExp,
      emiTotal: v.emiTotal
    },
    view: {
      billTotal: v.billTotal,
      billReceived: v.billReceived,
      recovered: v.recovered,
      income: v.income,
      outstanding: v.outstanding,
      dieselTotal: v.dieselTotal,
      serviceTotal: v.serviceTotal,
      tractorExp: v.tractorExp,
      emiTotal: v.emiTotal,
      expenses: v.expenses,
      profit: v.profit,
      writtenOff: writtenOff
    },
    bills: v.bills,
    billDefault: {
      estNo: nextEstNo_(),
      defaultRate: getDefaultBillRate_()
    },
    credits: {
      today: cr.today,
      items: cr.items,
      outstanding: cr.outstanding,
      dueToday: cr.dueToday,
      dueAmount: cr.dueAmount
    },
    creditLog: v.credit,
    deleted: deleted,
    diesel: {
      rate: getDieselRate_(),
      entries: v.diesel,
      total: v.dieselTotal
    },
    service: {
      entries: v.service,
      total: v.serviceTotal
    },
    emi: {
      entries: v.emi,
      total: v.emiTotal
    },
    tractor: {
      rate: tr.rate,
      recent: tr.recent,
      dieselTotal: tr.dieselTotal,
      serviceTotal: tr.serviceTotal,
      total: tr.total,
      entries: trAll
    }
  };
}
