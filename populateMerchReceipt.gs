// Function to Populate Data Table with Merchandise Orders
function populateMerchReceipt(body, row) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MERCH_SHEET_NAME);
  if (!sheet) {
    Logger.log(`Error: Sheet with name "${MERCH_SHEET_NAME}" not found or inaccessible.`);
    return;
  }

  // Retrieve all data from the sheet
  const data = sheet.getDataRange().getValues();
   
  // Retrieve individual data for each merchandise type
  const bundleQty = row[MERCH_COL_BUNDLE_QTY];
  const bundleOrder = row[MERCH_COL_BUNDLE_ORDER];
  const bundleUnitPrice = row[MERCH_COL_BUNDLE_UNITPRICE];
  const bundleTotal = row[MERCH_COL_BUNDLE_TOTAL];

  const shirtQty = row[MERCH_COL_SHIRT_QTY];
  const shirtOrder = row[MERCH_COL_SHIRT_ORDER];
  const shirtUnitPrice = row[MERCH_COL_SHIRT_UNITPRICE];
  const shirtTotal = row[MERCH_COL_SHIRT_TOTAL];

  const lanyardQty = row[MERCH_COL_LANYARD_QTY];
  const lanyardOrder = row[MERCH_COL_LANYARD_ORDER];
  const lanyardUnitPrice = row[MERCH_COL_LANYARD_UNITPRICE];
  const lanyardTotal = row[MERCH_COL_LANYARD_TOTAL];

  const pinQty = row[MERCH_COL_PIN_QTY];
  const pinOrder = row[MERCH_COL_PIN_ORDER];
  const pinUnitPrice = row[MERCH_COL_PIN_UNITPRICE];
  const pinTotal = row[MERCH_COL_PIN_TOTAL];

  const enamelQty = row[MERCH_COL_ENAMEL_QTY];
  const enamelOrder = row[MERCH_COL_ENAMEL_ORDER];
  const enamelUnitPrice = row[MERCH_COL_ENAMEL_UNITPRICE];
  const enamelTotal = row[MERCH_COL_ENAMEL_TOTAL];

  const stickersQty = row[MERCH_COL_STICKERS_QTY];
  const stickersOrder = row[MERCH_COL_STICKERS_ORDER];
  const stickersUnitPrice = row[MERCH_COL_STICKERS_UNITPRICE];
  const stickersTotal = row[MERCH_COL_STICKERS_TOTAL];

  // Find the table with placeholders in the Google Docs template
  const tables = body.getTables();
  let table;
  for (let tbl of tables) {
    if (tbl.getText().includes("{{ItemQty}}")) {
      table = tbl;
      break;
    }
  }

  // Get the first row of the table (template row)
  const templateRow = table.getRow(1); // Assuming row 0 is the header
  const numCols = templateRow.getNumCells();

  // Clear existing rows except for the header
  while (table.getNumRows() > 1) {
    table.removeRow(1);
  }

  // Add rows for each item with quantity > 0
  const items = [
    { qty: bundleQty, name: bundleOrder, unitPrice: bundleUnitPrice, total: bundleTotal },
    { qty: shirtQty, name: shirtOrder, unitPrice: shirtUnitPrice, total: shirtTotal },
    { qty: lanyardQty, name: lanyardOrder, unitPrice: lanyardUnitPrice, total: lanyardTotal },
    { qty: pinQty, name: pinOrder, unitPrice: pinUnitPrice, total: pinTotal },
    { qty: enamelQty, name: enamelOrder, unitPrice: enamelUnitPrice, total: enamelTotal },
    { qty: stickersQty, name: stickersOrder, unitPrice: stickersUnitPrice, total: stickersTotal }
  ];

  // Loop through all items and add rows for items with qty > 0
  items.forEach((item) => {
    if (item.qty) {
      const newRow = table.appendTableRow();
      for (let col = 0; col < numCols; col++) {
        const cell = newRow.appendTableCell();
        switch (col) {
          case 0:
            cell.setText(item.qty.toString()); // Item Qty
            break;
          case 1:
            cell.setText(item.name); // Item Name
            break;
          case 2:
            cell.setText(`Php ${item.unitPrice}`); // Unit Price
            break;
          case 3:
            cell.setText(`Php ${parseFloat(item.total).toFixed(2)}`); // Total Amount
            break;
          default:
            cell.setText(""); // Blank cell for other columns if any
        }

        // Loop through all children of the cell
        const numChildren = cell.getNumChildren();
        for (let i = 0; i < numChildren; i++) {
          const child = cell.getChild(i); // Get each child element
          if (child.getType() === DocumentApp.ElementType.PARAGRAPH) {
            const paragraph = child.asParagraph();

            // Apply styles only if the column is not 1 (Item Name column)
            if (col !== 1) {
              paragraph.setAlignment(DocumentApp.HorizontalAlignment.CENTER); // Center-align the text
            }

            // Remove bold styling for all paragraphs
            paragraph.setBold(false);
          }
        }
      }
    }
  });
  

  Logger.log("Table rows populated successfully.");
}

