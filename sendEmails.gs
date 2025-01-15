function sendEmails(sheetName1, targetFolderID1, rowStart1, colReceived1, colEmailSent1, colEmail1, colNo1) {
  // Constants for common values
  const HEADER_IMAGE_URL = "https://drive.google.com/uc?id=1o4pK2SGf9Gc9reK0sDb6oRsLziQbaYQl";
  const FOOTER_IMAGE_URL = "https://drive.google.com/uc?id=1PBitmudd_yjKnCVSlfUeSTKyMEuLaDBJ";
  const GUIDELINES_LINK = "https://docs.google.com/document/d/1dZWnxhsixEmWbP7ovRHS65CBW2xVGbwv/edit";

  // Sheet and folder details
  const sheetName = sheetName1;
  const targetFolderID = targetFolderID1;
  const rowStart = rowStart1;
  const colReceived = colReceived1;
  const colEmailSent = colEmailSent1;
  const colEmail = colEmail1;
  const colNo = colNo1;

  // Email details based on the sheet name
  const emailDetails = {
    membership: {
      receiptID: 1,
      subject: `Receipt for GDGC PLM Noogler Application '24 - '25 Voluntary Membership Fee`,
      bodyContent: `
        <p style="font-size: 30px; font-weight: bold;">Welcome aboard, Noogler!</p>
        <p style="font-size: 15px; font-style: italic;">Good day!</p>
        <p style="font-size: 15px;">Thank you for joining us! This email confirms your voluntary payment of Php 25.00 as the membership fee.<br><br>
        We’re thrilled to have you on board and can’t wait to see you grow and contribute to the community. If you have any questions or need assistance, feel free to reach out.<br><br>
        Thank you for your support, and through this community may we all develop each and everyone’s purpose!<br><br>
        </p>
        <p style="font-size: 15px; font-weight: bold;">Kindly refer to the attached receipt below regarding your transaction.</p>
        <p style="font-size: 15px;"><br><br>Cheers,</p>
        <p style="font-size: 15px; font-weight: bold;">GDSC PLM Finance Team Department</p>`
    },
    merch: {
      receiptID: 2,
      subject: `Receipt for GDGC PLM Merch Sale '24 - '25`,
      bodyContent: `
        <p style="font-size: 30px; font-weight: bold;">Ok Google, Gear Up!</p>
        <p style="font-size: 15px; font-style: italic;">Good day!</p>
        <p style="font-size: 15px;">This email confirms your order, and we’re excited to let you know that you can claim it on November 19, 2024 (Tuesday) at the Justo Alberto Auditorium (JAA), PLM.<br><br>
        To ensure a smooth claiming process, please review the <a href="${GUIDELINES_LINK}" style="color: #4285F4; text-decoration: none;">GDSC PLM Merch Distribution Guidelines</a> ahead of time. Also, should you have any concerns, feel free to reach out anytime. <br><br>
        Thank you for your support, and we look forward to seeing you there!<br><br>
        </p>
        <p style="font-size: 15px; font-weight: bold;">Kindly refer to the attached receipt below regarding your transaction.</p>
        <p style="font-size: 15px;"><br><br>Cheers,</p>
        <p style="font-size: 15px; font-weight: bold;">GDSC PLM Finance Team Department</p>`
    }
  };

  const details = emailDetails[sheetName];
  if (!details) {
    Logger.log(`Error: Invalid sheetName "${sheetName}".`);
    return;
  }

  const emailBodyTemplate = (bodyContent) => `
    <div style="font-family: 'Google Sans', Arial, sans-serif; color: #333;">
      <div style="margin-bottom: 20px;">
        <img src="${HEADER_IMAGE_URL}" alt="Header Image" style="width: 100%; max-width: 1000px; display: block; margin-left: 0;">
      </div>
      ${bodyContent}
      <div style="margin-top: 20px;">
        <img src="${FOOTER_IMAGE_URL}" alt="Footer Image" style="width: 100%; max-width: 1000px; display: block; margin-left: 0;">
      </div>
    </div>`;

  const emailBody = emailBodyTemplate(details.bodyContent);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) {
    Logger.log(`Error: Sheet with name "${sheetName}" not found or inaccessible.`);
    return;
  }

  const targetFolder = DriveApp.getFolderById(targetFolderID);
  if (!targetFolder) {
    Logger.log(`Error: Target folder with ID "${targetFolderID}" is not accessible.`);
    return;
  }

  const data = sheet.getDataRange().getValues();

  for (let i = rowStart; i < data.length; i++) {
    const row = data[i];
    const received = row[colReceived];
    const emailSent = row[colEmailSent];

    if (received && !emailSent) {
      const email = row[colEmail];
      const receiptNumber = `${details.receiptID}-${String(row[colNo]).padStart(5, '0')}-2024`;

      Logger.log(`Attempting to send email to: ${email} for receipt: ${receiptNumber}`);

      const files = targetFolder.getFilesByName(`Receipt_${receiptNumber}`);
      if (files.hasNext()) {
        const pdf = files.next().getAs("application/pdf");

        try {
          GmailApp.sendEmail(email, details.subject, '', {
            htmlBody: emailBody,
            attachments: [pdf],
          });

          Logger.log(`Email sent to: ${email} with receipt: ${receiptNumber}`);
          sheet.getRange(i + 1, colEmailSent + 1).setValue(true);
        } catch (e) {
          Logger.log(`Error sending email to ${email}: ${e.message}`);
        }
      } else {
        Logger.log(`No receipt found for: ${receiptNumber}`);
      }
    }
  }
}
