function CalculateTotals() {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var lastRow = sheet.getLastRow();

    //Only looking at first 4 columns, puts into a 2d matrix
    var dataRange = sheet.getRange(2, 2, lastRow, 4).getValues(); // Columns C, D, and E
    //Logger.log(dataRange);

    //Check to make sure everything has been catagorized
    var count_A = 0;
    var count_D = 0;
    for (var i = 0; i < dataRange.length; i++) {
        if (dataRange[i][0] !== "") { count_A++;}
        if (dataRange[i][3] !== "") { count_D++;}
    }

    //Establish dictionary with categories and totals
    var categoryTotals = {
        "Groceries": 0,
        "Gas": 0,
        "Eating Out": 0,
        "Leisure": 0,
        "Subscriptions": 0,
        "Misc": 0
        };


    Logger.log(count_A);
    Logger.log(count_D);
    //make a 2d array with each row as a subgroup
    if(count_A == 1){
      var values = sheet.getRange(3, 3, 1, 3).getValues();
    }
    else{
      var values = sheet.getRange(3, 3, count_A-1, 3).getValues();
    }
  
    Logger.log(values)
    Logger.log(values.length)
    
    //If there are not entries
    if(count_A != 1){
      for (var i = 0; i < values.length; i++) {
        var curr_category = values[i][2]; // Column D (category)
        var amount = parseFloat(values[i][1]); // Column C (amount)
        categoryTotals[curr_category] += amount;
      }
    }


    //Write out results
    var outputColumn = 12; // Column L 
    //sheet.getRange(1, outputColumn).setValue("Category Totals").setFontWeight("bold");

    var row = 2; // Start writing totals from row 2
    var grand_total = 0;

    for (var category in categoryTotals) {
        sheet.getRange(row, outputColumn).setValue(category);
        sheet.getRange(row, outputColumn + 1).setValue("$" + categoryTotals[category]); // Total in next column
        grand_total = grand_total + categoryTotals[category];
        row++;
    }

    sheet.getRange(9, outputColumn).setValue("Total:");
    sheet.getRange(9, outputColumn+1).setValue("$" + grand_total);
    Logger.log(categoryTotals);
}
