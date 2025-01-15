// Constants for sheet names
const MEMBERSHIP_SHEET = 'membership';
const MERCH_SHEET = 'merch';

// Setup custom menu based on active sheet
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  const activeSheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getName();
  
  // Create different menus for each sheet
  if (activeSheet === MEMBERSHIP_SHEET) {
    ui.createMenu('Membership Actions')
      .addItem('Generate Membership Receipts', 'generateMembershipReceipts')
      .addItem('Send Membership Emails', 'sendMembershipEmails')
      .addToUi();
  } else if (activeSheet === MERCH_SHEET) {
    ui.createMenu('Merch Actions')
      .addItem('Generate Merch Receipts', 'generateMerchReceipts')
      .addItem('Send Merch Emails', 'sendMerchEmails')
      .addToUi();
  }
}