const MEMBERSHIP_ROW_START = 4;  // start row for data

// Constants for column indices
const MEMBERSHIP_COL_NO = 0;
const MEMBERSHIP_COL_RECEIVED = 1;
const MEMBERSHIP_COL_EMAIL_SENT = 2;
const MEMBERSHIP_COL_FULL_NAME = 3;
const MEMBERSHIP_COL_PLM_EMAIL = 5;
const MEMBERSHIP_COL_FEE = 6;
const MEMBERSHIP_COL_EXCESS_DEFICIT = 7;
const MEMBERSHIP_COL_TIMESTAMP = 8;
const MEMBERSHIP_COL_MOP = 10;
const MEMBERSHIP_COL_SIGNATURE = 13;
const MEMBERSHIP_COL_DOC_LINK = 14;

// IDs and settings (NOTE: This should be OWNED by the target account)
const MEMBERSHIP_TEMPLATE_DOC_ID = '1XJVz4tfFighY8AWwP-2jMzDcWNNqByfXX8RxSJkI5Wk'; // Google Docs template ID
const MEMBERSHIP_TARGET_FOLDER_ID = '1DD7AwzKBD_oe4YZRMIuZ0KwxzwHIZ6CY'; // Target Google Drive folder ID
const MEMBERSHIP_SHEET_NAME = 'membership'; // Sheet name

// Function to Generate Receipts: Copy template doc to target Gdrive folder -> Replace details 
function generateMembershipReceipts() {
  // Check if the sheet is accessible
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MEMBERSHIP_SHEET_NAME);
  if (!sheet) {
    Logger.log(`Error: Sheet with name "${MEMBERSHIP_SHEET_NAME}" not found or inaccessible.`);
    return;
  }
  
  // Check if the template document is accessible
  let templateDoc;
  try {
    templateDoc = DriveApp.getFileById(MEMBERSHIP_TEMPLATE_DOC_ID);
  } catch (e) {
    Logger.log(`Error: Template document with ID "${MEMBERSHIP_TEMPLATE_DOC_ID}" is not accessible.`);
    return;
  }

  // Check if the target folder is accessible
  let targetFolder;
  try {
    targetFolder = DriveApp.getFolderById(MEMBERSHIP_TARGET_FOLDER_ID);
  } catch (e) {
    Logger.log(`Error: Target folder with ID "${MEMBERSHIP_TARGET_FOLDER_ID}" is not accessible.`);
    return;
  }

  // Loop through each row of data, starting from the specified row
  const data = sheet.getDataRange().getValues();
  for (let i = MEMBERSHIP_ROW_START; i < data.length; i++) {
    const row = data[i];
    const received = row[MEMBERSHIP_COL_RECEIVED];
    const emailSent = row[MEMBERSHIP_COL_EMAIL_SENT];

    if (received && !emailSent) { // Only generate receipts if it is verified (received column checked) and if email is not sent yet
      const fullName = row[MEMBERSHIP_COL_FULL_NAME];
      const receiptNumber = `1-${String(row[MEMBERSHIP_COL_NO]).padStart(5, '0')}-2024`;     // Format: MembershipReceiptID-UniqueCustID-Year
      const datePaid = Utilities.formatDate(new Date(row[MEMBERSHIP_COL_TIMESTAMP]), Session.getScriptTimeZone(), "MM/dd/yyyy");     // Get only MM/dd/yyyy
      const amountPaid = parseFloat(row[MEMBERSHIP_COL_FEE]).toFixed(2); // Parse amount paid as a float and format to two decimal places
      const modeOfPayment = row[MEMBERSHIP_COL_MOP]; 
      const excessDefValue = parseFloat(row[MEMBERSHIP_COL_EXCESS_DEFICIT]).toFixed(2); 
      const signatureUrl = row[MEMBERSHIP_COL_SIGNATURE]; // Get the signature link
      const targetFileName = `Receipt_${receiptNumber}`;

      // Check for existing files with the same name and delete them if they exist
      const existingFiles = targetFolder.getFilesByName(targetFileName);
      while (existingFiles.hasNext()) {
        const existingFile = existingFiles.next();
        Logger.log(`Deleting existing receipt: ${existingFile.getName()}`);
        existingFile.setTrashed(true);
      }

      // Make a copy of the template document in the target folder
      const docCopy = templateDoc.makeCopy(targetFileName, targetFolder);
      // Grant "anyone with the link" edit access
      docCopy.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);
      const docCopyId = docCopy.getId();

      try {
        const doc = DocumentApp.openById(docCopyId);
        const body = doc.getBody();
        
        // Replace placeholders in the document
        body.replaceText("{{PayorName}}", fullName);
        body.replaceText("{{ReceiptNumber}}", receiptNumber);
        body.replaceText("{{DatePaid}}", datePaid);
        body.replaceText("{{AmountPaid}}", amountPaid);
        body.replaceText("{{ModeOfPayment}}", modeOfPayment);
        body.replaceText("{{PayorNameFooter}}", fullName.toUpperCase());

        // Add an "Excess" or "Deficiency" label and the excess/deficit value, else it should be an empty string
        if(excessDefValue > 0){
          body.replaceText("{{ExcessDeficiencyLabel}}", "Excess:");
          body.replaceText("{{ExDefValue}}", "Php " + excessDefValue);
        } else if (excessDefValue < 0){
          body.replaceText("{{ExcessDeficiencyLabel}}", "Deficiency:");
          body.replaceText("{{ExDefValue}}", "Php " + excessDefValue);
        } else {
          body.replaceText("{{ExcessDeficiencyLabel}}", "");
          body.replaceText("{{ExDefValue}}", "");
        }

        // Add the signature picture to the {{PayorSignature}} placeholder
        if (signatureUrl) {
          const imageId = signatureUrl.match(/[-\w]{25,}/);
          if (imageId) {
            const signatureFile = DriveApp.getFileById(imageId[0]);
            const signatureBlob = signatureFile.getBlob();

            const tables = body.getTables();
            for (let table of tables) {
              const numRows = table.getNumRows();
              for (let row = 0; row < numRows; row++) {
                const numCells = table.getRow(row).getNumCells();
                for (let col = 0; col < numCells; col++) {
                  const cell = table.getRow(row).getCell(col);
                  if (cell.getText().includes("{{PayorSignature}}")) {
                    cell.clear();

                    // Insert the image and resize keeping aspect ratio
                    const image = cell.appendImage(signatureBlob);

                    // Set new height and calculate width to maintain aspect ratio
                    const newHeight = 85;
                    const newWidth = 105;

                    image.setHeight(newHeight).setWidth(newWidth);

                    // Center the image by clearing the cell and re-adding with centered paragraph
                    cell.clear(); 
                    const paragraph = cell.appendParagraph('');
                    paragraph.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
                    paragraph.appendInlineImage(image);
                  }
                }
              }
            }
          }
        }


        // Save and close the document
        doc.saveAndClose();

        // Log that the receipt has been generated successfully
        Logger.log(`Finished generating receipt for: ${receiptNumber}`);
        
        // Store the document link in the corresponding row
        const docLink = docCopy.getUrl();
        sheet.getRange(i + 1, MEMBERSHIP_COL_DOC_LINK + 1).setValue(docLink);
      } catch (e) {
        Logger.log(e.message);
      }
    }
  }
}



// Function to send emails to customers/members
function sendMembershipEmails() {
  sendEmails(MEMBERSHIP_SHEET_NAME, MEMBERSHIP_TARGET_FOLDER_ID, MEMBERSHIP_ROW_START, MEMBERSHIP_COL_RECEIVED,
              MEMBERSHIP_COL_EMAIL_SENT, MEMBERSHIP_COL_PLM_EMAIL, MEMBERSHIP_COL_NO);
}



