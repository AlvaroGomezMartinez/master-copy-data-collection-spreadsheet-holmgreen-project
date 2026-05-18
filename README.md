# Radar Data Collection Spreadsheet

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

A Google Apps Script bound to a Google Spreadsheet that automates weekly behavior data collection for individual students. Teachers enter a start date and number of weeks, and the script generates weekly sheets, links them to a Summary sheet, and can email a daily behavior summary report.

Originally created for Northside ISD. Generalized for public use.

---

## What It Does

- **Generates weekly data collection sheets** from a `Week_Template` sheet, named `Week 1`, `Week 2`, etc., with Monday–Friday dates filled in automatically
- **Populates a Summary sheet** with formulas that pull behavior counts and emoji ratings from each weekly sheet
- **Builds a behavior trend line chart** on the Summary sheet across all weeks
- **Emails a daily behavior summary** listing any behaviors rated 2 (Warning) or 3 (Concern) for the current day, grouped by class period

---

## Setup

### 1. Make a copy of the spreadsheet

Make a copy of the Google Spreadsheet this script is bound to. Each student on the radar should have their own copy.

### 2. Configure the Week_Template sheet

In the `Week_Template` sheet, enter the student's class periods in the yellow-colored cells (`O2` through `X2`). Up to 10 periods are supported. Leave unused cells blank — the class names will carry over automatically to column A of each weekly sheet.

### 3. Set Script Properties

In the Apps Script editor, go to **Project Settings → Script Properties** and add the following:

| Key | Description |
|---|---|
| `RECEIVER_EMAIL` | The email address that receives the daily behavior summary |

### 4. Create weekly sheets

Open the spreadsheet and run `setupWeeklyBehaviorSheets()` from the Apps Script editor, or add a custom menu by restoring the `onOpen()` function in `Code.js`. When prompted:

1. Enter the date you want to start collecting data (MM/DD/YYYY)
2. Enter the number of weekly sheets to create

The script will backtrack to the Monday of the week containing your start date, then generate one sheet per week.

### 5. Set up the daily email trigger (optional)

To receive automatic daily behavior summaries, set a time-based trigger for `emailBehaviorSummary()`:

1. In the Apps Script editor, go to **Triggers** (clock icon)
2. Add a trigger for `emailBehaviorSummary`
3. Set it to **Time-driven → Day timer** at your preferred time (e.g., 3:00–4:00 PM on school days)

---

## Required Script Properties

| Key | Description |
|---|---|
| `RECEIVER_EMAIL` | Recipient email address for daily behavior summary emails |

---

## Triggers

| Function | Trigger Type | Notes |
|---|---|---|
| `emailBehaviorSummary` | Time-based (daily) | Must be set manually in the Apps Script editor |

No other triggers are required. `setupWeeklyBehaviorSheets()` and `insertBehaviorTrendChart()` are run on demand.

---

## Functions

| Function | Description |
|---|---|
| `setupWeeklyBehaviorSheets()` | Creates weekly data collection sheets and populates the Summary sheet |
| `insertBehaviorTrendChart()` | Inserts a behavior trend line chart on the Summary sheet |
| `helpInformation()` | Opens the Help dialog in the spreadsheet UI |
| `emailBehaviorSummary()` | Emails a summary of behaviors rated 2 or 3 for today |

---

## Rating Scale

| Rating | Meaning |
|---|---|
| 1 | No concern |
| 2 | Warning |
| 3 | Concern |

Behaviors rated 2 or 3 are included in the daily email summary.

---

## Attribution

Originally created for Northside Independent School District (NISD). Generalized and released for public use upon retirement.

---

## License

[MIT](LICENSE) © 2026 Alvaro Gomez
