function Format() {

    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

    var lastColumn = sheet.getMaxColumns();
    var lastRow = sheet.getMaxRows(); 

    //Static Variables
    var white = "#FFFFFF"
    var black = "#28282B"

    //Clear all formatting
    var fullRange = sheet.getRange(1, 1, lastRow, lastColumn);
    fullRange.setBackground(null);  // Reset all highlights
    fullRange.setFontWeight("normal"); // Remove bold
    fullRange.setFontColor(black); // Reset font color
  
    //Set Bolds
    sheet.getRange("L9").setFontWeight('bold');
    sheet.getRange("L2:L7").setFontWeight("bold"); // Bold rows 2 to 7 in column H
    sheet.getRange("K9").setFontWeight('bold');


    //Theme
    var BarrierColor = "#214D6D";  // police blue
    var subheaderColor = "#6E9BCF";  //blue gray 
    var rowColor1 = "#DBDDE7"; //gainsboro   
    var rowColor2 = "#F1F3FF";  //alice blue

    fullRange.setBackground(rowColor1);
    // Format Header Row
    var headerRange = sheet.getRange(1, 1, 1, lastColumn);
    headerRange.setBackground(BarrierColor);
    //headerRange.setFontColor(black);
    headerRange.setFontColor(white);
    headerRange.setFontWeight("bold");
    headerRange.setHorizontalAlignment("center");

    // Format Sub Header Rows for spending
    var subheaderRange = sheet.getRange(2, 2, 1, 4);
    subheaderRange.setBackground(subheaderColor);
    //subheaderRange.setFontColor(black);
    subheaderRange.setFontColor(white);
    subheaderRange.setFontWeight("bold");
    subheaderRange.setHorizontalAlignment("center");

    // Format Sub Header Rows income
    var subheaderRange2 = sheet.getRange(2, 16, 1, 3);
    subheaderRange2.setBackground(subheaderColor);
    //subheaderRange2.setFontColor(black);
    subheaderRange2.setFontColor(white);
    subheaderRange2.setFontWeight("bold");
    subheaderRange2.setHorizontalAlignment("center");

    // Apply alternating row colors for spending
    for (var i = 3; i <= lastRow; i++) {
      var rowRange = sheet.getRange(i, 2, 1, 4);
      rowRange.setBackground(i % 2 == 0 ? rowColor1 : rowColor2);
    }

    // Apply alternating row colors for income
    for (var i = 3; i <= lastRow; i++) {
      var rowRange = sheet.getRange(i, 16, 1, 3);
      rowRange.setBackground(i % 2 == 0 ? rowColor1 : rowColor2);
    }

    // Format Last Row (Assuming Total Row is at the bottom)
    var totalRow = sheet.getRange("L9:N9");
    totalRow.setFontWeight("bold");

    // Highlight Specific Categories (Assuming Categories are in Column A)
    var categoryColumn = sheet.getRange("L2:L7").getValues();
    for (var j = 0; j < categoryColumn.length; j++) {
      var category = categoryColumn[j][0];
      if (["Groceries", "Gas", "Eating Out", "Leisure", "Subscriptions", "Misc"].includes(category)) {
        sheet.getRange("L" + (j+2)).setBackground(subheaderColor);
        sheet.getRange("L" + (j+2)).setFontColor(white);
        sheet.getRange("L" + (j+2)).setFontWeight("bold");
      }
    }
    
    //Create Column Barriers
    var Barrier1Range = sheet.getRange(1, 1, lastRow, 1);
    Barrier1Range.setBackground(BarrierColor);
    var Barrier2Range = sheet.getRange(1, 15, lastRow, 1);
    Barrier2Range.setBackground(BarrierColor);
    var Barrier3Range = sheet.getRange(1, 22, lastRow, 1);
    Barrier3Range.setBackground(BarrierColor);

    //Autofit
    if (lastColumn > 0) {sheet.autoResizeColumns(1, lastColumn)}
    if (lastRow > 0) {sheet.autoResizeRows(1, lastRow);} 

    sheet.setColumnWidth(5,130);
  
}
