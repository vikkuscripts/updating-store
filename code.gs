function doGet(e) {
  var page = e.parameter.page || 'index'; // default to 'index'
  return HtmlService.createHtmlOutputFromFile(page)
    .setTitle('Enquiry Capture')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


function submitForm(data) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sheet1');
  sheet.appendRow([
    new Date(),
    data.enquiryNumber,
    data.source,
    data.clientName,
    data.architectName,
    data.clientContact,
    data.architectContact,
    data.clientMail,
    data.clientCompany,
    data.refName,
    data.refNumber,
    data.salesPerson,
    data.projectType,
    data.leadTime,
    data.leadStatus,
    data.notes
  ]);
  return 'Success';
}


function submitTableRowToSheet(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sheet2');
  if (!sheet) {
    throw new Error('Sheet2 does not exist');
  }

  sheet.appendRow(data);
  return 'Row submitted';
}
function submitTableRowToSheet(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sheet2');
  if (!sheet) {
    throw new Error('Sheet2 does not exist');
  }
