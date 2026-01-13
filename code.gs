/**
 * Serves the HTML file
 */
function doGet() {
  const output = HtmlService.createHtmlOutputFromFile("index");
  output.addMetaTag('viewport', 'width=device-width, initial-scale=1');
  output.setTitle("B4 Clothset");
  return output;
}

/**
 * Returns list of products from the "products" sheet
 */
function getProductList() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("products");
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 14).getValues(); // Columns A to N

  const result = data.map(row => {
    const [name, price, category, description, size, colors, , , , , id1, id2, id3, id4] = row;
    const imageUrls = [id1, id2, id3, id4].map(id =>
      id && id !== "NOT FOUND"
        ? `https://drive.google.com/thumbnail?id=${id}&sz=s4000`
        : ""
    );
    return [name, price, category, description, size, colors, ...imageUrls];
  });

  return result;
}

/**
 * Appends order data to the "orders" sheet
 */
function submitOrderToSheet(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("orders");
  sheet.appendRow([
    data.itemName,
    data.address,
    new Date(), // Auto-filled date
    data.phone,
    data.name,
    data.size,
    data.color
  ]);
  return { message: "Order submitted successfully!" };
}

function onChange(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("products");
  const lastRow = sheet.getLastRow();

  const imageCols = [7, 8, 9, 10]; // Columns G to J (Image paths)
  const fileIdCols = [11, 12, 13, 14]; // Columns K to N (File IDs)

  for (let i = 0; i < imageCols.length; i++) {
    const imageNames = sheet.getRange(2, imageCols[i], lastRow - 1, 1).getValues();

    imageNames.forEach((row, rIndex) => {
      const fileName = row[0];
      const rowIndex = rIndex + 2;
      const idCell = sheet.getRange(rowIndex, fileIdCols[i]);

      if (fileName && idCell.getValue() === "") {
        const nameOnly = fileName.split("/").pop();
        const files = DriveApp.getFilesByName(nameOnly);
        if (files.hasNext()) {
          idCell.setValue(files.next().getId());
        } else {
          idCell.setValue("NOT FOUND");
        }
      }
    });
  }
}



