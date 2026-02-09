//Makes you manually classify rows that are not already catagorized
//At the end adds up the totals

function ManualClassify() {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var lastRow = sheet.getLastRow();

    // Read data from columns C (descriptions), D (amounts), and E (categories)
    var dataRange = sheet.getRange(3, 3, lastRow - 1, 3); // Columns B, C, and D
    var values = dataRange.getValues();


    var categories = ["Groceries","Gas","Eating out","Partying","Subscriptions","Misc"];

    var ui = SpreadsheetApp.getUi();

    for (var i = 0; i < values.length; i++) {
        var cellValue = values[i][0]; // Column B (description)
        var existingCategory = values[i][2]; // Column D (category)

        // Skip empty descriptions or invalid amounts
        if (cellValue === "") {
            continue;
        }

          // If a category already exists in column D, skip user input & add to total
        if (existingCategory && categories.includes(existingCategory)) {
            continue;
        }

        // Prompt user with a drop-down list for classification
        var response = ui.prompt(
            "Classification Needed", 
            "How would you classify: '" + cellValue + "'?\nChoose a number:\n" +
            categories.map((cat, index) => (index + 1) + ". " + cat).join("\n"), 
            ui.ButtonSet.OK_CANCEL
        );

        if (response.getSelectedButton() == ui.Button.CANCEL) {
            ui.alert("Classification process stopped.");
            return;
        }

        var userChoice = response.getResponseText();
        var categoryIndex = parseInt(userChoice) - 1;

        // Check if the user selected a valid category
        if (categoryIndex >= 0 && categoryIndex < categories.length) {
            var chosenCategory = categories[categoryIndex];

            // Store new category in column D
            sheet.getRange(i + 3, 5).setValue(chosenCategory);

        } else {
            ui.alert("Invalid selection. Skipping this entry.");
        }
    }

     /*   // Apply the drop-down to the column
    var rule = SpreadsheetApp.newDataValidation()
        .requireValueInList(categories)
        .setAllowInvalid(false) // Prevent invalid inputs
        .build();

    dataRangeDropDown = sheet.getRange(3, 5, lastRow - 1);
    dataRangeDropDown.setDataValidation(rule);
*/
    ui.alert("Classification complete! Totals are updated on the sheet.");
}


