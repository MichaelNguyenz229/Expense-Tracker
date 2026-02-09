const FOLDER_ID = '1e7vK-dFOTkwsGxmLnT5xzv5H_QOhq3PP'; 

function processNewStatements() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Transactions"); 

  if (!sheet) {
    SpreadsheetApp.getUi().alert("Error: Could not find a sheet named 'Transactions'.");
    return;
  }

  const folder = DriveApp.getFolderById(FOLDER_ID);
  const files = folder.getFilesByType(MimeType.PDF);

  while (files.hasNext()) {
    const file = files.next();
    Logger.log("Processing File: " + file.getName());
    
    const fullText = extractTextFromPDF(file.getId());
    const startPhrase = "Purchases, Balance Transfers & Other Charges";
    
    // Split text by the phrase to find the 3rd instance (Page 3)
    const parts = fullText.split(startPhrase);
    Logger.log("Total sections found: " + parts.length);

    if (parts.length < 3) {
      Logger.log("Could not find enough sections. Skipping file.");
      continue;
    }

    // Join everything from the 3rd instance onwards
    const relevantText = parts.slice(2).join(startPhrase); 
    const lines = relevantText.split('\n');
    let dataToPush = [];
    // 1. Target that massive line of text
    const longText = relevantText; 

    // 2. Split the text whenever we see your card number "4618" 
    // This effectively turns that one giant line back into individual rows.
    const transactionRows = longText.split("4618");

    // Use a standard for loop so we can 'break' (stop) when we hit the end
    for (let i = 0; i < transactionRows.length; i++) {
      let row = transactionRows[i].trim();
      
      // NEW: Clean up the row text by removing everything from the "TOTAL" phrase onwards
      // This ensures that even on the last line, only the transaction data is kept.
      const stopPhrase = "TOTAL PURCHASES, BALANCE TRANSFERS & OTHER CHARGES FOR THIS PERIOD";
      if (row.includes(stopPhrase)) {
        row = row.split(stopPhrase)[0].trim();
      }

      // Check if the remaining text is a valid transaction
      if (row.match(/^\d{2}\/\d{2}/) && row.includes(".")) {
        Logger.log("Match Found! -> 4618 " + row);
        
        let finalRow = cleanTransactionRow(row);

        // Ensure every row has exactly 3 columns (Date, Description, Amount)
        while (finalRow.length < 3) finalRow.push(""); 
        finalRow = finalRow.slice(0, 3);

        dataToPush.push(finalRow);
      }

      // Stop loop if we just processed that last section containing the stop phrase
      if (transactionRows[i].includes(stopPhrase)) {
        Logger.log("End of transactions reached. Stopping.");
        break; 
      }
    }

    // 3. Import to Sheet
    if (dataToPush.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, dataToPush.length, dataToPush[0].length).setValues(dataToPush);
      Logger.log("Successfully added " + dataToPush.length + " transactions!");
    }

    if (dataToPush.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, dataToPush.length, dataToPush[0].length).setValues(dataToPush);
      Logger.log("Successfully added " + dataToPush.length + " rows.");
    }
  }
}

/**
 * OCR extraction function
 */
function extractTextFromPDF(fileId) {
  const blob = DriveApp.getFileById(fileId).getBlob();
  const resource = {
    name: 'Temp_OCR_Doc',
    mimeType: 'application/vnd.google-apps.document'
  };
  
  const tempFile = Drive.Files.create(resource, blob, { ocr: true });
  const doc = DocumentApp.openById(tempFile.id);
  const text = doc.getBody().getText();
  
  // Cleanup the temporary Google Doc
  DriveApp.getFileById(tempFile.id).setTrashed(true);
  
  return text;
}

/**
 * Advanced Cleaning: Now specifically returns only 3 columns: Date, Description, Amount.
 */
function cleanTransactionRow(rowText) {
  // Regex pattern to capture: [Date] [Description] [Amount]
  // Note: We are now ignoring the leading 4618 and the long reference number
  const regex = /^(\d{2}\/\d{2})\s+\d{2}\/\d{2}\s+\w{15,}\s+(.*?)\s+(\d+\.\d{2})$/;
  const match = rowText.match(regex);

  if (match) {
    const date = match[1];
    const description = match[2];
    const amount = match[3];
    
    // We return only the 3 columns you want
    return [date, description, amount]; 
  }

  // Fallback if the line is formatted strangely
  return ["Check PDF", rowText, ""];
}