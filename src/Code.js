/**
 * @module RadarDataCollection
 * @description Google Apps Script for a behavior data collection spreadsheet.
 * Designed to track student behaviors across class periods on a weekly basis.
 * Generates weekly data collection sheets from a template, links them to a
 * Summary sheet, builds behavior trend charts, and emails daily behavior summaries.
 *
 * Originally created for a school district. Generalized for public use.
 *
 * Required sheet names in the bound spreadsheet:
 *   - Week_Template — the template sheet that gets duplicated each week
 *   - Summary       — the sheet where weekly data is aggregated
 *
 * Required Script Property:
 *   - RECEIVER_EMAIL — email address for daily behavior summary reports
 */

/**
 * Duplicates the Week_Template sheet for each week of data collection.
 * Prompts the user for a start date and the number of weeks to create.
 * Each new sheet is named "Week N" and has its Monday–Friday dates filled in.
 * The Summary sheet is populated with formulas that pull data from each week sheet.
 *
 * If weekly sheets already exist, the user is prompted to either delete them
 * and start over, or continue adding weeks from where they left off.
 *
 * @return {void}
 */
function setupWeeklyBehaviorSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const templateSheet = ss.getSheetByName("Week_Template");
  const summarySheet = ss.getSheetByName("Summary");

  const weekSheets = ss.getSheets().filter(sheet => /^Week \d+$/.test(sheet.getName()));
  let startingWeekNumber = 1;
  let colIndex = 2; // default starting column for summary formulas
  let clearSummary = true;

  if (weekSheets.length > 0) {
    const choice = ui.prompt(
      "Weekly Sheets Detected",
      "⚠️ This spreadsheet already has weekly sheets built in it.\n\nWhat do you want to do?\n\n" +
      "Type DELETE to remove all existing weekly sheets.\n" +
      "Type CONTINUE to keep them and start with the next available week number.\n" +
      "Type CANCEL to abort the setup.",
      ui.ButtonSet.OK_CANCEL
    );

    if (choice.getSelectedButton() !== ui.Button.OK) return;

    const input = choice.getResponseText().trim().toUpperCase();

    if (input === "DELETE") {
      weekSheets.forEach(sheet => ss.deleteSheet(sheet));
    } else if (input === "CONTINUE") {
      const weekNumbers = weekSheets
        .map(sheet => parseInt(sheet.getName().match(/\d+/)[0]))
        .filter(num => !isNaN(num));
      startingWeekNumber = Math.max(...weekNumbers) + 1;
      clearSummary = false;

      // Find the last used column in row 2, starting at B (col 2)
      const row2 = summarySheet.getRange(2, 2, 1, summarySheet.getMaxColumns() - 1).getValues()[0];
      const lastColUsed = row2.reduceRight((acc, val, idx) => (acc === null && val !== "" ? idx + 2 : acc), null);
      colIndex = lastColUsed ? lastColUsed + 1 : 2;
    } else {
      ui.alert("Setup cancelled.");
      return;
    }
  }

  // Ask for start date
  const dateResponse = ui.prompt("Start Date", "What day will you start collecting data? (MM/DD/YYYY)", ui.ButtonSet.OK_CANCEL);
  if (dateResponse.getSelectedButton() !== ui.Button.OK) return;

  let startDate = new Date(dateResponse.getResponseText());
  if (isNaN(startDate)) {
    ui.alert("Invalid date. Please enter in MM/DD/YYYY format.");
    return;
  }

  // Backtrack to Monday if not already Monday
  const day = startDate.getDay(); // Sunday = 0, Monday = 1, ...
  if (day !== 1) {
    const diff = (day === 0) ? 6 : day - 1; // go back to previous Monday
    startDate.setDate(startDate.getDate() - diff);
  }

  // Ask how many weeks
  const weekResponse = ui.prompt("Number of Weeks", "How many weeks would you like to create?", ui.ButtonSet.OK_CANCEL);
  if (weekResponse.getSelectedButton() !== ui.Button.OK) return;

  const numWeeks = parseInt(weekResponse.getResponseText());
  if (isNaN(numWeeks) || numWeeks <= 0) {
    ui.alert("Please enter a valid number of weeks.");
    return;
  }

  // Clear and setup summary sheet headers
  if (clearSummary) {
    summarySheet.getRange("A1:BD9").clearContent();
    const rowLabels = [
      "=Week_Template!N9",
      "=Week_Template!N10",
      "=Week_Template!N11",
      "=Week_Template!N12",
      "=Week_Template!N13",
      "=Week_Template!N14",
      "=Week_Template!N15",
    ];
    summarySheet.getRange("A3:A9").setValues(rowLabels.map((label) => [label]));
    colIndex = 2;
  }

  // Generate weekly sheets
  const sheetNames = [];
  let currentMonday = new Date(startDate);

  for (let i = 0; i < numWeeks; i++) {
    const sheetName = `Week ${startingWeekNumber + i}`;
    const newSheet = templateSheet.copyTo(ss).setName(sheetName);
    sheetNames.push(sheetName);

    // Set the weekly dates in the new sheet: C2, E2, G2, I2, K2
    const dateCells = ["C2", "E2", "G2", "I2", "K2"];
    const dateValues = getWeekDates(currentMonday);
    for (let j = 0; j < 5; j++) {
      newSheet.getRange(dateCells[j]).setValue(dateValues[j]);
    }

    currentMonday.setDate(currentMonday.getDate() + 7);
  }

  // Build date formulas in the Summary sheet (row 2)
  for (const sheetName of sheetNames) {
    const dateCells = ["C2", "E2", "G2", "I2", "K2"];
    for (let i = 0; i < 5; i++) {
      summarySheet.getRange(2, colIndex).setFormula(`='${sheetName}'!${dateCells[i]}`);
      colIndex++;
    }
  }

  // Reset column pointer for behavior formulas
  let behaviorCol = clearSummary ? 2 : colIndex - 5 * sheetNames.length;

  // Build behavior count formulas in Summary rows 3–9
  for (let behaviorRow = 9; behaviorRow <= 15; behaviorRow++) {
    let col = behaviorCol;
    for (const sheetName of sheetNames) {
      const behaviorCols = ["O", "Q", "S", "U", "W"];
      for (let i = 0; i < 5; i++) {
        const cell = `${behaviorCols[i]}${behaviorRow}`;
        summarySheet.getRange(behaviorRow - 6, col).setFormula(`='${sheetName}'!${cell}`);
        col++;
      }
    }
  }

  // Clear emoji summary only if starting from scratch
  if (clearSummary) {
    summarySheet.getRange("E13:G19").clearContent();
  }

  // Emoji color columns in the Summary sheet
  const emojis = [
    { symbol: "🟦", col: "E" },  // Blue
    { symbol: "🟧", col: "F" },  // Orange
    { symbol: "🟥", col: "G" },  // Red
  ];

  // Row mappings for behavior rows P9–P15
  const startRow = 13; // Summary sheet starting row
  const behaviorRowIndexes = [9, 10, 11, 12, 13, 14, 15]; // Source rows in week sheets
  const columnLetters = ["P", "R", "T", "V", "X"]; // Mon–Fri

  for (let i = 0; i < behaviorRowIndexes.length; i++) {
    const weekRow = behaviorRowIndexes[i];
    const summaryRow = startRow + i;

    for (const emoji of emojis) {
      const formulaParts = [];

      for (const sheetName of sheetNames) {
        const refs = columnLetters.map(col => `'${sheetName}'!${col}${weekRow}`).join(" & ");
        const part = `(LEN(${refs}) - LEN(SUBSTITUTE(${refs}, "${emoji.symbol}", ""))) / 2`;
        formulaParts.push(part);
      }

      const fullFormula = `=${formulaParts.join(" + ")}`;
      summarySheet.getRange(`${emoji.col}${summaryRow}`).setFormula(fullFormula);
    }
  }

  ss.toast(`${numWeeks} weekly sheets created starting with Week ${startingWeekNumber} and the summary sheet was also populated.`, "Setup Completed", 8);
}

/**
 * Inserts a line chart on the Summary sheet visualizing behavior trends over time.
 * Removes any existing charts on the Summary sheet before inserting the new one.
 * The chart spans all data columns currently in use.
 *
 * @return {void}
 */
function insertBehaviorTrendChart() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const summarySheet = ss.getSheetByName("Summary");

  // Remove existing charts
  summarySheet.getCharts().forEach(chart => summarySheet.removeChart(chart));

  const lastCol = summarySheet.getLastColumn();
  const chartRange = summarySheet.getRange(2, 1, 8, lastCol);

  const chart = summarySheet.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(chartRange)
    .setTransposeRowsAndColumns(true)
    .setOption("title", "Behavior Trends Over Time")
    .setOption("legend", { position: "right" })
    .setOption("hAxis", {
      title: "Date",
      baselineColor: '#000000',
      textPosition: 'out',
      gridlines: { color: 'none' },
      ticks: []
    })
    .setOption("vAxis", {
      title: "Count",
      minValue: 0,
      baselineColor: '#000000',
      textPosition: 'out',
      gridlines: { color: 'none' },
      ticks: []
    })
    .setPosition(11, 9, 0, 0);

  summarySheet.insertChart(chart.build());
}

/**
 * Opens the Help dialog as a modal window in the spreadsheet UI.
 * Renders the Help.html file included in the script project.
 *
 * @return {void}
 */
function helpInformation() {
  const html = HtmlService.createHtmlOutputFromFile("Help")
    .setWidth(1000)
    .setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, "Radar Data Collection Spreadsheet");
}

/**
 * Emails an HTML-formatted summary of behaviors rated 2 or 3 for today's date.
 * Searches all weekly sheets (named "Week N") for a column matching today's date,
 * collects rows where the rating is 2 (Warning) or 3 (Concern), groups them by
 * class period, and sends the results to the configured recipient.
 *
 * Intended to be run manually or via a time-based trigger each school day.
 *
 * @requires Script Property RECEIVER_EMAIL — the recipient email address.
 *           Set via Apps Script editor: Project Settings → Script Properties.
 * @return {void}
 */
function emailBehaviorSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fileName = ss.getName();
  const today = new Date();
  const todayFormatted = formatDate(today);

  // Get all Week sheets
  const weekSheets = ss.getSheets().filter(sheet => /^Week \d+$/.test(sheet.getName()));

  if (weekSheets.length === 0) {
    SpreadsheetApp.getUi().alert("No weekly sheets found in this spreadsheet.");
    return;
  }

  // Data collection array
  const behaviorsData = [];

  // Column indices for dates and data (0-indexed for arrays)
  const dateColumns = [2, 4, 6, 8, 10]; // C, E, G, I, K
  const dataColumnPairs = [
    [2, 3],   // Monday   — occurrences col C, ratings col D
    [4, 5],   // Tuesday  — E, F
    [6, 7],   // Wednesday — G, H
    [8, 9],   // Thursday — I, J
    [10, 11]  // Friday   — K, L
  ];

  // Search through all weekly sheets for today's date
  for (const sheet of weekSheets) {
    const datesRow = sheet.getRange("C2:L2").getValues()[0];

    let matchedDateIndex = -1;
    for (let i = 0; i < dateColumns.length; i++) {
      const dateValue = datesRow[dateColumns[i] - 2]; // offset: C is index 0 in datesRow

      let dateString = "";
      if (dateValue instanceof Date) {
        dateString = formatDate(dateValue);
      } else if (typeof dateValue === "string") {
        dateString = dateValue.trim();
      }

      if (dateString === todayFormatted) {
        matchedDateIndex = i;
        break;
      }
    }

    if (matchedDateIndex !== -1) {
      const lastRow = sheet.getLastRow();

      if (lastRow >= 3) {
        const occurrenceColIndex = dataColumnPairs[matchedDateIndex][0];
        const ratingColIndex = dataColumnPairs[matchedDateIndex][1];

        const occurrenceCol = String.fromCharCode(65 + occurrenceColIndex);
        const ratingCol = String.fromCharCode(65 + ratingColIndex);

        const periodBehaviorData = sheet.getRange(`A3:B${lastRow}`).getValues();
        const occurrencesData = sheet.getRange(`${occurrenceCol}3:${occurrenceCol}${lastRow}`).getValues();
        const ratingsData = sheet.getRange(`${ratingCol}3:${ratingCol}${lastRow}`).getValues();

        for (let row = 0; row < ratingsData.length; row++) {
          const rating = ratingsData[row][0];

          if (rating === 2 || rating === 3) {
            const period = periodBehaviorData[row][0];
            const behavior = periodBehaviorData[row][1];
            const occurrences = occurrencesData[row][0];

            if (period && behavior) {
              behaviorsData.push({
                period: period,
                behavior: behavior,
                occurrences: occurrences || 0,
                rating: rating
              });
            }
          }
        }
      }

      break; // today's date found — no need to check other sheets
    }
  }

  if (behaviorsData.length === 0) {
    SpreadsheetApp.getUi().alert("No behaviors rated 2 or 3 found for today (" + todayFormatted + ").");
    return;
  }

  // Group data by period
  const groupedByPeriod = {};
  behaviorsData.forEach(item => {
    const periodKey = item.period.toString();
    if (!groupedByPeriod[periodKey]) {
      groupedByPeriod[periodKey] = [];
    }
    groupedByPeriod[periodKey].push(item);
  });

  // Sort periods numerically when possible, otherwise alphabetically
  const sortedPeriods = Object.keys(groupedByPeriod).sort((a, b) => {
    const numA = parseInt(a);
    const numB = parseInt(b);
    if (!isNaN(numA) && !isNaN(numB)) return numA - numB;
    return a.localeCompare(b);
  });

  // Build HTML table
  let htmlTable = '<table border="1" cellpadding="5" cellspacing="0" style="border-collapse: collapse; font-family: Arial, sans-serif;">';
  htmlTable += '<thead><tr style="background-color: #4CAF50; color: white;">';
  htmlTable += '<th>Period</th><th>Behavior</th><th>Occurrences</th><th>Rating</th>';
  htmlTable += '</tr></thead><tbody>';

  sortedPeriods.forEach(period => {
    groupedByPeriod[period].forEach(item => {
      const rowColor = item.rating === 3 ? '#ffcccc' : '#ffffcc'; // red for 3, yellow for 2
      htmlTable += `<tr style="background-color: ${rowColor};">`;
      htmlTable += `<td>${item.period}</td>`;
      htmlTable += `<td>${item.behavior}</td>`;
      htmlTable += `<td>${item.occurrences}</td>`;
      htmlTable += `<td>${item.rating}</td>`;
      htmlTable += '</tr>';
    });
  });

  htmlTable += '</tbody></table>';

  const emailBody = `
    <html>
      <body>
        <h2>Behavior Summary for ${todayFormatted}</h2>
        <p><strong>Spreadsheet:</strong> ${fileName}</p>
        <p>The following behaviors were rated with a 2 or 3 today:</p>
        ${htmlTable}
        <br>
        <p style="font-size: 12px; color: #666;">
          <strong>Rating Legend:</strong><br>
          2 = <span style="background-color: #ffffcc; padding: 2px 5px;">Warning</span><br>
          3 = <span style="background-color: #ffcccc; padding: 2px 5px;">Concern</span>
        </p>
      </body>
    </html>
  `;

  const receiverEmail = PropertiesService.getScriptProperties().getProperty('RECEIVER_EMAIL');

  MailApp.sendEmail({
    to: receiverEmail,
    subject: `Behavior Summary - ${fileName} - ${todayFormatted}`,
    htmlBody: emailBody
  });

  SpreadsheetApp.getUi().alert("Behavior summary email sent to " + receiverEmail);
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

/**
 * Returns an array of five formatted date strings (Mon–Fri) starting from the given Monday.
 * @param {Date} monday - The Monday that starts the week.
 * @return {string[]} Array of five date strings in MM/DD/YYYY format.
 */
function getWeekDates(monday) {
  const weekDates = [];
  for (let i = 0; i < 5; i++) {
    const d = new Date(monday);
    d.setDate(d.getDate() + i);
    weekDates.push(formatDate(d));
  }
  return weekDates;
}

/**
 * Formats a Date object as MM/DD/YYYY.
 * @param {Date} date - The date to format.
 * @return {string} The formatted date string.
 */
function formatDate(date) {
  const mm = (date.getMonth() + 1).toString().padStart(2, '0');
  const dd = date.getDate().toString().padStart(2, '0');
  const yyyy = date.getFullYear();
  return `${mm}/${dd}/${yyyy}`;
}
