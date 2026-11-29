// Code.gs - मुख्य (v2, तेज़)
// एक बार खुली हुई शीट: हर फ़ंक्शन में फिर से openById नहीं होता (यही सबसे धीमा हिस्सा था)
const SHEET_ID = SpreadsheetApp.getActiveSpreadsheet().getId();
var SS_OPEN_ = null;
function gss_() {
  if (!SS_OPEN_) SS_OPEN_ = SpreadsheetApp.openById(SHEET_ID);
  return SS_OPEN_;
}

function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Gayatri Harvesters')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

// index.html में <?!= include('DieselPage'); ?> से यह फ़ाइल जुड़ती है
function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

function syncNow() {
  const now = new Date();
  return {
    ok: true,
    time: Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd MMM yyyy, h:mm a')
  };
}
