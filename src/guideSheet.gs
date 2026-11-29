/**
 * Creates and formats the "Start Here" landing tab in the bound Google Sheet
 * so club officers and developers know what every button, tab, and workflow does.
 */

/**
 * Ensures the "Start Here" tab exists without disrupting the user's current view.
 * Safe to call from onOpen() simple trigger (uses SpreadsheetApp only).
 */
function ensureGuideSheet_() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      return;
    }
    const name = CONFIG.GUIDE_SHEET_NAME || 'Start Here';
    if (ss.getSheetByName(name)) {
      return;
    }
    buildGuideSheet_(ss, name, false);
  } catch (err) {
    Logger.log('ensureGuideSheet_ skipped: %s', err);
  }
}

/**
 * Menu entry point: creates or refreshes the "Start Here" landing tab and opens it.
 */
function setupGuideSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Must be run from a bound Google Sheet.');
  }
  const name = CONFIG.GUIDE_SHEET_NAME || 'Start Here';
  buildGuideSheet_(ss, name, true);
}

/**
 * Populates and styles the landing guide sheet.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} sheetName
 * @param {boolean} activateSheet
 */
function buildGuideSheet_(ss, sheetName, activateSheet) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName, 0);
  } else {
    sheet.clear();
    sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).breakApart();
  }

  sheet.setHiddenGridlines(true);
  sheet.setFrozenRows(2);

  // Column widths (A: Item/Button, B: Who/Scope, C: Description, D: Notes/Commands)
  sheet.setColumnWidth(1, 250);
  sheet.setColumnWidth(2, 185);
  sheet.setColumnWidth(3, 420);
  sheet.setColumnWidth(4, 360);

  const formEditUrl = CONFIG.FORM_ID
    ? 'https://docs.google.com/forms/d/' + CONFIG.FORM_ID + '/edit'
    : 'Not set in src/config.gs';

  const savedDocId = (CONFIG.OUTPUT_DOC_ID || '').trim();
  const liveDocUrl = savedDocId
    ? 'https://docs.google.com/document/d/' + savedDocId + '/edit'
    : 'Not set yet (paste OUTPUT_DOC_ID in src/config.gs)';

  let row = 1;

  // --- Title Banner ---
  sheet
    .getRange(row, 1, 1, 4)
    .merge()
    .setValue('NEMO Networking Directory — Start Here & Control Guide')
    .setBackground('#4E2A84')
    .setFontColor('#FFFFFF')
    .setFontFamily('Arial')
    .setFontSize(15)
    .setFontWeight('bold')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(row, 42);
  row++;

  // --- Environment & Pipeline Summary ---
  sheet
    .getRange(row, 1, 1, 4)
    .merge()
    .setValue(
      'Environment: ' +
        CONFIG.ENV +
        '   |   Linked Form: ' +
        formEditUrl +
        '\nDirectory Doc: ' +
        liveDocUrl
    )
    .setBackground('#EFEAF6')
    .setFontColor('#2D1A4A')
    .setFontFamily('Arial')
    .setFontSize(10)
    .setFontWeight('bold')
    .setWrap(true)
    .setVerticalAlignment('middle');
  sheet.setRowHeight(row, 40);
  row += 2;

  // --- Section 1: Menu Buttons ---
  row = writeSectionHeading_(sheet, row, '1. "NEMO Directory" Menu Buttons (Top Toolbar)');
  const menuRows = [
    ['Menu Button', 'Who Uses It', 'What It Does', 'Notes & Warnings'],
    [
      'Sync Approved Sheet',
      'Club Officers',
      'Copies, deduplicates, and masks anonymous submissions from "' +
        CONFIG.RAW_SHEET_NAME +
        '" into "' +
        CONFIG.APPROVED_SHEET_NAME +
        '" for review.',
      'New/edited entries default to "Pending Review". Preserves existing approvals, notes, and officer edits.',
    ],
    [
      'Enable Auto-Sync on Form Submit',
      'Club Officers',
      'Automatically runs Sync Approved Sheet every time someone submits the Form.',
      'Safe to enable alongside the manual Sync Approved Sheet backup button.',
    ],
    [
      'Disable Auto-Sync on Form Submit',
      'Club Officers',
      'Turns off automatic form-submit syncing into "' + CONFIG.APPROVED_SHEET_NAME + '".',
      'Manual "Sync Approved Sheet" still works anytime.',
    ],
    [
      'Generate Directory Doc',
      'Club Officers',
      'Reads "Approved" entries from "' +
        CONFIG.APPROVED_SHEET_NAME +
        '", computes company averages/ranges, and updates the target Google Doc in place.',
      'Requires OUTPUT_DOC_ID to be set in src/config.gs (updates that Doc without changing its shareable URL).',
    ],
    [
      'Refresh Start Here Guide',
      'Anyone',
      'Rebuilds and updates this "' + sheetName + '" tab to match the latest scripts.',
      'Safe to run anytime; only resets this guide tab.',
    ],
    [
      'Refresh SOS Recovery Guide',
      'Anyone',
      'Rebuilds and updates the "' + (CONFIG.SOS_SHEET_NAME || 'SOS Recovery') + '" emergency playbook tab.',
      'Safe to run anytime; contains step-by-step rollback and recovery instructions.',
    ],
    [
      '[DEV] Rebuild Form from Schema',
      'Code Maintainers',
      'Replaces all questions on the linked Google Form using src/formSchema.gs and resets "' +
        CONFIG.RAW_SHEET_NAME +
        '".',
      'DEV ONLY (blocked on PROD). Deletes existing Form items & test responses, and overwrites un-synced UI edits.',
    ],
    [
      '[DEV] Seed Sample Responses (On)',
      'Code Maintainers',
      'Idempotently inserts 9 sample test rows (8 unique entries across 5 orgs, including 2 entries each for MedEx, NM, and St. Francis) into "' +
        CONFIG.RAW_SHEET_NAME +
        '" and syncs "' +
        CONFIG.APPROVED_SHEET_NAME +
        '".',
      'DEV ONLY (blocked on PROD). Safe to run multiple times without creating duplicate seed rows.',
    ],
    [
      '[DEV] Clear Sample Responses (Off)',
      'Code Maintainers',
      'Removes ONLY the seeded sample rows from "' +
        CONFIG.RAW_SHEET_NAME +
        '" and refreshes "' +
        CONFIG.APPROVED_SHEET_NAME +
        '".',
      'DEV ONLY (blocked on PROD). Preserves any real/manual submissions.',
    ],
    [
      '[DEV] Sync Form UI -> GitHub Schema',
      'Form Editors',
      'Reads the current Google Form questions & section skips and commits src/formSchema.gs to GitHub.',
      'Requires GITHUB_TOKEN, GITHUB_OWNER, and GITHUB_REPO in Apps Script Project Settings -> Script Properties.',
    ],
    [
      '[DEV] Enable 15m Form Auto-Sync',
      'Code Maintainers',
      'Turns on a background timer that checks the Form every 15 minutes and commits changes to GitHub.',
      'Only pushes to GitHub when a change is detected (SHA-256 hash check).',
    ],
    [
      '[DEV] Disable Form Auto-Sync',
      'Code Maintainers',
      'Removes the 15-minute background Form -> GitHub sync timer.',
      'Run this before doing heavy code-side schema edits or moving to PROD.',
    ],
  ];
  row = writeStyledTable_(sheet, row, menuRows, [7]);
  row++;

  // --- Section 2: Spreadsheet Tabs ---
  row = writeSectionHeading_(sheet, row, '2. Tabs in This Spreadsheet');
  const tabRows = [
    ['Tab Name', 'Can I Edit It?', 'Purpose', 'Notes'],
    [
      sheetName,
      'Auto-generated',
      'Landing guide explaining buttons, tabs, and the collaboration workflow.',
      'Click "NEMO Directory -> Refresh Start Here Guide" to update after code pulls.',
    ],
    [
      CONFIG.SOS_SHEET_NAME || 'SOS Recovery',
      'Auto-generated',
      'Emergency recovery playbook for rolling back Form changes, fixing clasp/GitHub sync, and restoring wiped data.',
      'Click "NEMO Directory -> Refresh SOS Recovery Guide" to update after code pulls.',
    ],
    [
      CONFIG.RAW_SHEET_NAME,
      'Do NOT edit',
      'Raw submissions sent automatically from the Google Form.',
      'Managed by Google Forms. Automatically reset when "[DEV] Rebuild Form from Schema" runs.',
    ],
    [
      CONFIG.APPROVED_SHEET_NAME,
      'Yes (Officers)',
      'Clean table where officers review, approve, and add notes before generating the Google Doc.',
      'Populated by "Sync Approved Sheet" (src/data.gs).',
    ],
  ];
  row = writeStyledTable_(sheet, row, tabRows, []);
  row++;

  // --- Section 3: Editing & Collaboration Rules ---
  row = writeSectionHeading_(sheet, row, '3. Rules for Editing the Form Without Losing Work');
  const ruleRows = [
    ['Scenario', 'Recommended Workflow', 'Step-by-Step', 'Watch Out For'],
    [
      'Editing questions in Google Forms UI',
      'UI -> GitHub -> Local',
      '1. Edit questions directly in the Google Form.\n2. Click "[DEV] Sync Form UI -> GitHub Schema" (or wait 15m if auto-sync is on).\n3. Locally run: git pull',
      'Always sync UI edits to GitHub BEFORE running "[DEV] Rebuild Form from Schema", or your UI edits will be overwritten.',
    ],
    [
      'Editing questions in code (formSchema.gs)',
      'Local -> Apps Script -> Form',
      '1. Edit src/formSchema.gs and commit/push to GitHub.\n2. Run: npm run push\n3. In this Sheet, click "[DEV] Rebuild Form from Schema".',
      'Rebuilding recreates Form questions with new IDs and clears test rows in "' +
        CONFIG.RAW_SHEET_NAME +
        '".',
    ],
    [
      'Going live (DEV -> PROD)',
      'Lock PROD from resets',
      '1. Duplicate the Form/Sheet for PROD or use createNewFormFromSchema().\n2. Set ENV: "PROD" and the PROD FORM_ID in src/config.gs.\n3. Disable Form Auto-Sync and push with clasp.',
      'Once live members submit responses on PROD, make minor wording edits in the Forms UI only—never rebuild a live PROD form.',
    ],
  ];
  row = writeStyledTable_(sheet, row, ruleRows, []);
  row++;

  // --- Section 4: Local Developer Setup ---
  row = writeSectionHeading_(sheet, row, '4. Local Code Setup (GitHub + clasp)');
  const devRows = [
    ['Step', 'Command / Location', 'What It Does', 'Tip'],
    [
      '1. Install tools',
      'brew install node\nnpm install',
      'Installs Node.js and project dependencies (@google/clasp).',
      'Run inside the cloned GitHub repo folder.',
    ],
    [
      '2. Link Script ID',
      'Copy .clasp.json.example -> .clasp.json',
      'Tells clasp which Apps Script project to push code to.',
      'Get the Script ID from Extensions -> Apps Script -> Project Settings. (.clasp.json is gitignored.)',
    ],
    [
      '3. Log in & push',
      'npx clasp login\nnpm run push',
      'Authenticates your Google account and uploads src/ files to Apps Script.',
      'Ensure Google Apps Script API is enabled at script.google.com/home/usersettings.',
    ],
    [
      '4. Pull remote changes',
      'git pull\nnpm run pull',
      'git pull gets repo commits (including Form syncs); npm run pull gets Apps Script edits.',
      'Refresh this Google Sheet tab after npm run push to load updated menu buttons.',
    ],
  ];
  writeStyledTable_(sheet, row, devRows, []);

  if (activateSheet) {
    sheet.activate();
  }
}

/**
 * Writes a styled section heading row and returns the next row index.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} row
 * @param {string} title
 * @param {Object=} theme Optional color overrides ({ headingBg, headingFg })
 * @return {number}
 */
function writeSectionHeading_(sheet, row, title, theme) {
  const colors = theme || {};
  sheet
    .getRange(row, 1, 1, 4)
    .merge()
    .setValue(title)
    .setBackground(colors.headingBg || '#F4F1F8')
    .setFontColor(colors.headingFg || '#4E2A84')
    .setFontFamily('Arial')
    .setFontSize(12)
    .setFontWeight('bold')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(row, 28);
  return row + 1;
}

/**
 * Writes a formatted table (row 0 = header) and returns the next row index after the table.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} startRow
 * @param {Array<Array<string>>} rows
 * @param {Array<number>} warningRowIndices 1-based indices inside `rows` to highlight as warnings
 * @param {Object=} theme Optional color overrides ({ headerBg, headerFg, borderColor, stripeBg, warningBg, warningFg })
 * @return {number}
 */
function writeStyledTable_(sheet, startRow, rows, warningRowIndices, theme) {
  const colors = theme || {};
  const numRows = rows.length;
  const numCols = rows[0].length;
  const range = sheet.getRange(startRow, 1, numRows, numCols);

  range
    .setValues(rows)
    .setFontFamily('Arial')
    .setFontSize(10)
    .setWrap(true)
    .setVerticalAlignment('top')
    .setBorder(
      true,
      true,
      true,
      true,
      true,
      true,
      colors.borderColor || '#D9D4E3',
      SpreadsheetApp.BorderStyle.SOLID
    );

  // Header row styling
  sheet
    .getRange(startRow, 1, 1, numCols)
    .setBackground(colors.headerBg || '#E5DFF0')
    .setFontColor(colors.headerFg || '#2D1A4A')
    .setFontWeight('bold')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(startRow, 26);

  // Data row styling
  for (let i = 1; i < numRows; i++) {
    const r = startRow + i;
    const isWarning = warningRowIndices.indexOf(i) !== -1;
    const rowRange = sheet.getRange(r, 1, 1, numCols);
    rowRange.setBackground(i % 2 === 0 ? colors.stripeBg || '#FAF9FC' : '#FFFFFF');
    sheet.getRange(r, 1, 1, 1).setFontWeight('bold');

    if (isWarning) {
      sheet
        .getRange(r, 4, 1, 1)
        .setBackground(colors.warningBg || '#FFF3CD')
        .setFontColor(colors.warningFg || '#7A4F01');
    }
  }

  return startRow + numRows;
}
