//Refresh
function Refresh() {
  //ExtractBankStatements
  //ManualClassify();
  CalculateTotals();
  //ADD RESIZE
  //GenerateCharts();
  //Format();
}



//Add Entry Spendings
function AddEntry() {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var ui = SpreadsheetApp.getUi();
    var title = "Spending"

    //find row number to add to
    var row = sheet.getLastRow() + 1;
    //store spot
    var dataRange = sheet.getRange(3, 2, row, 4).getValues(); // Columns B, C, and D
    Logger.log(dataRange)
    var count = 1
    for (var i = 0; i < dataRange.length; i++) {
      if(dataRange[i][0] != ''){
        count += 1;
      }
    }

    var row_pos = count + 1 + 1;
    Logger.log(row_pos)
    //ask for user inputs
    var dateResponse = ui.prompt(title, "What date was your transaction?", ui.ButtonSet.OK_CANCEL);
    var descResponse = ui.prompt(title, "Describe your transaction?", ui.ButtonSet.OK_CANCEL);
    var priceResponse = ui.prompt(title, "What was the price of your transaction?", ui.ButtonSet.OK_CANCEL);

    //fill in spots
    sheet.getRange(row_pos,2).setValue(dateResponse.getResponseText());
    sheet.getRange(row_pos,3).setValue(descResponse.getResponseText());
    sheet.getRange(row_pos,4).setValue(priceResponse.getResponseText());
    sheet.autoResizeColumns(2, 2);

}

//Add Entry Income
function AddEntryIncome() {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var ui = SpreadsheetApp.getUi();
    var title = "Income"

    //find row number to add to
    var row = sheet.getLastRow() + 1;
    //store spot
    var dataRange = sheet.getRange(3, 16, row, 4).getValues(); // Columns B, C, and D
 
    var count = 1
    for (var i = 0; i < dataRange.length; i++) {
      if(dataRange[i][0] != ''){
        count += 1;
      }
    }

    var row_pos = count + 1 + 1;
    //ask for user inputs
    var dateResponse = ui.prompt(title, "What date was money received", ui.ButtonSet.OK_CANCEL);
    var descResponse = ui.prompt(title, "Describe Income", ui.ButtonSet.OK_CANCEL);
    var priceResponse = ui.prompt(title, "Enter Amount", ui.ButtonSet.OK_CANCEL);

    //fill in spots
    sheet.getRange(row_pos,16).setValue(dateResponse.getResponseText());
    sheet.getRange(row_pos,17).setValue(descResponse.getResponseText());
    sheet.getRange(row_pos,18).setValue(priceResponse.getResponseText());

    //Recalculate and update
    
}

//Copy
function duplicateSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sourceSheet = ss.getActiveSheet();
  
  var ui = SpreadsheetApp.getUi();
  
  // Ask user for the row number
  var response = ui.prompt("Enter the month", "Which month is it?", ui.ButtonSet.OK_CANCEL);
  
  // If user cancels, exit function
  if (response.getSelectedButton() == ui.Button.CANCEL) {
    ui.alert("Operation canceled.");
    return;
  }

  //Ask user which month to pull previous data from(usually prev month)
  var response2 = ui.prompt("Previous month", "What was the sheet name of the previous month?", ui.ButtonSet.OK_CANCEL);

    // If user cancels, exit function
  if (response2.getSelectedButton() == ui.Button.CANCEL) {
    ui.alert("Operation canceled.");
    return;
  }
  
  var current_month_name = response.getResponseText();
  var previous_month_name = response2.getResponseText();


  var newSheet = sourceSheet.copyTo(ss).setName(current_month_name);

  var current_month = ss.getSheetByName(current_month_name);
  var previous_month = ss.getSheetByName(previous_month_name);
  Logger.log(current_month);
  Logger.log(previous_month);

  // Get values from previous month (Column L, Rows 2-7)
  var values = previous_month.getRange(2, 13, 8, 1).getValues(); // Column L = 12th column
  Logger.log(values);

  // Paste values into Sheet2 (Column M, Rows 2-7)
  current_month.getRange(2, 14, 8, 1).setValues(values); // !!! CHNAGE TO 14 SOON COLUMN N
}

//Fix
function FixClassification() {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var ui = SpreadsheetApp.getUi();

    var categories = ["Groceries","Gas","Eating out","Partying","Subscriptions","Misc"]

    // Ask user for the row number
    var rowResponse = ui.prompt("Fix Catagory", "Which row needs to be fixed?:", ui.ButtonSet.OK_CANCEL);
    
    // If user cancels, exit function
    if (rowResponse.getSelectedButton() == ui.Button.CANCEL) {
        ui.alert("Operation canceled.");
        return;
    }
    
    var rowNumber = parseInt(rowResponse.getResponseText());
    
    // Validate input (check if it's a number and within range)
    if (isNaN(rowNumber) || rowNumber < 1 || rowNumber > sheet.getLastRow()) {
        ui.alert("Invalid row number. Please enter a valid row.");
        return;
    }

    // Ask for new value
    var valueResponse = ui.prompt("Classification Needed", 
            "How would you classify: '" + sheet.getRange("B"+rowNumber).getValue() + "'?\nChoose a number:\n" +
            categories.map((cat, index) => (index + 1) + ". " + cat).join("\n"), 
            ui.ButtonSet.OK_CANCEL);

    if (valueResponse.getSelectedButton() == ui.Button.CANCEL) {
            ui.alert("Catagory fixing process stopped.");
            return;
        }

    var userChoice = valueResponse.getResponseText();
    var categoryIndex = parseInt(userChoice) - 1;

    // Check if the user selected a valid category
    if (categoryIndex >= 0 && categoryIndex < categories.length) {
      var chosenCategory = categories[categoryIndex];

      // Store new category in column D
      sheet.getRange(rowNumber, 4).setValue(chosenCategory);

    } else {
        ui.alert("Invalid selection. Skipping this entry.");
      }
    
    ui.alert(sheet.getRange("B"+rowNumber).getValue() + " has been updated to: " + chosenCategory);

    //Recalculate and update
    Refresh();
}

function toggleColumnVisibility() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var column = 14; // Change this to the column number you want to toggle (e.g., Column C = 3)

  var isHidden = sheet.isColumnHiddenByUser(column);
  
  if (isHidden) {
    sheet.showColumns(column);
  } else {
    sheet.hideColumns(column);
  }
}

