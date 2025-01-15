const MERCH_ROW_START = 6;  // start row for data

const MERCH_VALID_SIGNATURE = 40;

// Constants for column indices
const MERCH_COL_NO = 0;
const MERCH_COL_RECEIVED = 1;
const MERCH_COL_EMAIL_SENT = 2;
const MERCH_COL_FULL_NAME = 3;
const MERCH_COL_PLM_EMAIL = 5;

const MERCH_COL_TOTAL_AMOUNT = 30;
const MERCH_COL_AMOUNT_PAID = 31;
const MERCH_COL_EXCESS_DEFICIT = 32;
const MERCH_COL_TIMESTAMP = 33;
const MERCH_COL_MOP = 35;
const MERCH_COL_SIGNATURE = 38;
const MERCH_COL_DOC_LINK = 39;

// Column indices for orders
// BUNDLES
const MERCH_COL_BUNDLE_QTY = 6;
const MERCH_COL_BUNDLE_ORDER = 7;
const MERCH_COL_BUNDLE_UNITPRICE = 8;
const MERCH_COL_BUNDLE_TOTAL = 9;

// SHIRT
const MERCH_COL_SHIRT_QTY = 10;
const MERCH_COL_SHIRT_ORDER = 11;
const MERCH_COL_SHIRT_UNITPRICE = 12;
const MERCH_COL_SHIRT_TOTAL = 13;

// LANYARD
const MERCH_COL_LANYARD_QTY = 14;
const MERCH_COL_LANYARD_ORDER = 15;
const MERCH_COL_LANYARD_UNITPRICE = 16;
const MERCH_COL_LANYARD_TOTAL = 17;

// BUTTON PIN
const MERCH_COL_PIN_QTY = 18;
const MERCH_COL_PIN_ORDER = 19;
const MERCH_COL_PIN_UNITPRICE = 20;
const MERCH_COL_PIN_TOTAL = 21;

// ENAMEL PIN
const MERCH_COL_ENAMEL_QTY = 22;
const MERCH_COL_ENAMEL_ORDER = 23;
const MERCH_COL_ENAMEL_UNITPRICE = 24;
const MERCH_COL_ENAMEL_TOTAL = 25;

// STICKERS
const MERCH_COL_STICKERS_QTY = 26;
const MERCH_COL_STICKERS_ORDER = 27;
const MERCH_COL_STICKERS_UNITPRICE = 28;
const MERCH_COL_STICKERS_TOTAL = 29;

// IDs and settings (NOTE: This should be OWNED by the target account)
const MERCH_TEMPLATE_DOC_ID = '1v2NwS-N1EORTGVjplOXGUJVFbLfVlEC5VbjMYrhYd7o'; // Google Docs template ID
const MERCH_TARGET_FOLDER_ID = '1TBwidMvC2osdzos-7ElTR2-XIR8Dd79a'; // Target Google Drive folder ID
const MERCH_SHEET_NAME = 'merch'; // Sheet name


// Function to Generate Receipts: Copy template doc to target Gdrive folder -> Replace details 
function generateMerchReceipts() {
  // Check if the sheet is accessible
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MERCH_SHEET_NAME);
  if (!sheet) {
    Logger.log(`Error: Sheet with name "${MERCH_SHEET_NAME}" not found or inaccessible.`);
    return;
  }
  
  // Check if the template document is accessible
  let templateDoc;
  try {
    templateDoc = DriveApp.getFileById(MERCH_TEMPLATE_DOC_ID);
  } catch (e) {
    Logger.log(`Error: Template document with ID "${MERCH_TEMPLATE_DOC_ID}" is not accessible.`);
    return;
  }

  // Check if the target folder is accessible
  let targetFolder;
  try {
    targetFolder = DriveApp.getFolderById(MERCH_TARGET_FOLDER_ID);
  } catch (e) {
    Logger.log(`Error: Target folder with ID "${MERCH_TARGET_FOLDER_ID}" is not accessible.`);
    return;
  }

  // Loop through each row of data, starting from the specified row
  const data = sheet.getDataRange().getValues();
  for (let i = MERCH_ROW_START; i < data.length; i++) {
    const row = data[i];
    const received = row[MERCH_COL_RECEIVED];
    const emailSent = row[MERCH_COL_EMAIL_SENT];

    if (received && !emailSent) { // Only generate receipts if it is verified (received column checked) and if email is not sent yet
      const fullName = row[MERCH_COL_FULL_NAME];
      const receiptNumber = `2-${String(row[MERCH_COL_NO]).padStart(5, '0')}-2024`;     // Format: MerchReceiptID-UniqueCustID-Year
      const datePaid = Utilities.formatDate(new Date(row[MERCH_COL_TIMESTAMP]), Session.getScriptTimeZone(), "MM/dd/yyyy");     // Get only MM/dd/yyyy
      const amountPaid = parseFloat(row[MERCH_COL_AMOUNT_PAID]).toFixed(2); // Parse amount paid as a float and format to two decimal places
      const modeOfPayment = row[MERCH_COL_MOP]; 
      const excessDefValue = parseFloat(row[MERCH_COL_EXCESS_DEFICIT]).toFixed(2); 
      const grandTotal = parseFloat(row[MERCH_COL_TOTAL_AMOUNT]).toFixed(2); 
      const signatureUrl = row[MERCH_COL_SIGNATURE]; // Get the signature link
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
        const footer = doc.getFooter();
        
        // Replace placeholders in the document
        body.replaceText("{{PayorName}}", fullName);
        body.replaceText("{{ReceiptNumber}}", receiptNumber);
        body.replaceText("{{DatePaid}}", datePaid);
        body.replaceText("{{AmountPaid}}", amountPaid);
        body.replaceText("{{ModeOfPayment}}", modeOfPayment);
        body.replaceText("{{GrandTotal}}", grandTotal);
        footer.replaceText("{{PayorNameFooter}}", fullName.toUpperCase());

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

        // Populate the receipt table
        populateMerchReceipt(body, row);

        try {
          if (signatureUrl) {
            // Improved regex to capture file ID from multiple URL formats
            const imageIdMatch = signatureUrl.match(/(?:id=|\/d\/)([-\w]{25,})/);
            if (imageIdMatch) {
              const imageId = imageIdMatch[1]; // Extract the file ID
              const signatureFile = DriveApp.getFileById(imageId); // Attempt to access the file
              const signatureBlob = signatureFile.getBlob();

              const tables = footer.getTables();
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
            } else {
              Logger.log(`Invalid URL format. Could not extract file ID: ${signatureUrl}`);
            }
          }
        } catch (e) {
          Logger.log(`Error processing image: ${e.message}`);
          sheet.getRange(i + 1, MERCH_VALID_SIGNATURE + 1).setValue('FALSE'); // Mark invalid image
        }

        
        // Save and close the document
        doc.saveAndClose();

        // Log that the receipt has been generated successfully
        Logger.log(`Finished generating receipt for: ${receiptNumber}`);
        
        // Store the document link in the corresponding row
        const docLink = docCopy.getUrl();
        sheet.getRange(i + 1, MERCH_COL_DOC_LINK + 1).setValue(docLink);
      } catch (e) {
        Logger.log(e.message);
      }
    }
  }
}

// Function to send emails to customers/members
function sendMerchEmails() {
  sendEmails(MERCH_SHEET_NAME, MERCH_TARGET_FOLDER_ID, MERCH_ROW_START, MERCH_COL_RECEIVED,
              MERCH_COL_EMAIL_SENT, MERCH_COL_PLM_EMAIL, MERCH_COL_NO);
}


