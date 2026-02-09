

function GenerateCharts() {
    var colors = ['#29AAF2', '#214D6D', '#DBDDE7', '#F1F3FF', '#8BD9F8','#6E9BCF']
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    // Define the data range (Categories in Column A, Values in Column B)
    //DOUGHTNUT CHART
    var dataRange_dn = sheet.getRange("L2:N7"); // Adjust this range if needed
    
    // Insert a Pie Chart
    var chart_dn = sheet.newChart()
        .setChartType(Charts.ChartType.PIE) // Set chart type to Pie
        .addRange(dataRange_dn) // Use data range
        .setPosition(2, 6, 0, 0) // Position at row 2, column 5 (Adjust as needed)
        .setOption("titleTextStyle", { bold: true }) // Make title bold
        .setOption("title", "Spending Breakdown") // Add a title
        .setOption('pieHole',0.5)
        .setOption('is3D',true)
        .setOption('colors', colors)
        .build();
    
    sheet.insertChart(chart_dn);

    // Define Data Range (Assuming Data is in Columns A, B, and C)
    //DOUBLE BAR CHART
    var dataRange_double_bar = sheet.getRange("L2:N7"); 

  // Insert Chart
  var chart_double_bar = sheet.newChart()
    .setChartType(Charts.ChartType.COLUMN) // Use "COLUMN" for vertical bars
    .addRange(dataRange_double_bar)
    .setPosition(19, 6, 0, 0) // Place chart in column E (adjust as needed)
    .setOption("titleTextStyle", { bold: true }) // Make title bold
    .setOption('title', 'Current Month vs Previous Month')
    .setOption('legend', { position: 'top' }) // Show legend
    .setOption('series', {
      0: { color: colors[0] },  // First bar color (Curr)
      1: { color: colors[2] }   // Second bar color (Prev)
    })
    .setOption('hAxis', { title: 'Amount Spent ($)', minValue: 0 })
    .setOption('vAxis', { title: 'Categories' })
    .setOption('is3D',true)
    .setOption('isCompareMode',true)
    .build();

  sheet.insertChart(chart_double_bar);
}

