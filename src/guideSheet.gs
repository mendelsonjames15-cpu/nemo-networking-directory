/**
 * Creates and formats the "Start Here" landing tab in the bound Google Sheet
 * so NEMO exec members and code maintainers know how to review submissions,
 * publish the Pageless Google Doc, and safely maintain the project.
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

  // Column widths (A: Item/Step, B: Who/Scope, C: Plain-English Guide, D: Warnings & Tips)
  sheet.setColumnWidth(1, 250);
  sheet.setColumnWidth(2, 185);
  sheet.setColumnWidth(3, 440);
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
    .setValue('NEMO Networking Directory — Start Here & Exec Control Guide')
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
        '\nDirectory Doc (Pageless): ' +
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

  // --- Section 1: Exec Member Quick-Start (Day-to-Day Workflow) ---
  row = writeSectionHeading_(
    sheet,
    row,
    '1. Exec Member Quick-Start (Weekly Review & Publish — No Coding Needed)'
  );
  const quickStartRows = [
    ['Step', 'Where to Look', 'What to Do', 'Good to Know'],
    [
      '1. Member submits Form',
      '"' + CONFIG.APPROVED_SHEET_NAME + '" tab',
      'If Auto-Sync on Form Submit is enabled, new responses appear in "' +
        CONFIG.APPROVED_SHEET_NAME +
        '" automatically within seconds. If anything looks missing, click NEMO Directory -> Sync Approved Sheet.',
      'Never edit "' +
        CONFIG.RAW_SHEET_NAME +
        '"—that tab is the untouched raw backup from Google Forms.',
    ],
    [
      '2. Review new yellow rows',
      'Column A (Review Status)',
      'Every new or student-edited response starts as yellow "Pending Review". Read the answers to check formatting and appropriateness.',
      'Anonymous submissions automatically clear Email & Contact Info and display as "Anonymous NEMO Member".',
    ],
    [
      '3. Fix typos & add notes',
      '"' + CONFIG.APPROVED_SHEET_NAME + '" cells & Col B',
      'You can fix minor typos (capitalization, spelling) directly inside "' +
        CONFIG.APPROVED_SHEET_NAME +
        '". Use Column B ("Officer Notes") for private internal comments.',
      'Re-syncing preserves your manual typo edits and notes unless the student re-submits or edits their Form entry.',
    ],
    [
      '4. Approve or Exclude',
      'Column A Dropdown',
      'Change Column A from "Pending Review" to:\n• "Approved" (green) = include in Google Doc\n• "Excluded" (red) = hide spam/bad/withdrawn entries',
      'Only green "Approved" rows are included when you generate the Google Doc.',
    ],
    [
      '5. Update the Google Doc',
      'NEMO Directory -> Generate Directory Doc',
      'Click "Generate Directory Doc" in the top menu. It updates your single permanent Pageless Google Doc in place and shows the link.',
      'The shareable @u.northwestern.edu Doc URL never changes when you add new entries.',
    ],
  ];
  row = writeStyledTable_(sheet, row, quickStartRows, [1]);
  row++;

  // --- Section 2: Understanding Directory_Data Columns ---
  row = writeSectionHeading_(
    sheet,
    row,
    '2. How "' + CONFIG.APPROVED_SHEET_NAME + '" Works (Columns, Duplicates & Privacy)'
  );
  const dataGuideRows = [
    ['Column / Feature', 'Values / Behavior', 'Purpose', 'Important Rule'],
    [
      'Col A: Review Status',
      'Pending Review (Yellow)\nApproved (Green)\nExcluded (Red)',
      'Controls whether the row is published in the Google Doc.',
      'If a student edits their original Form response, status automatically resets to "Pending Review" for re-checking.',
    ],
    [
      'Col B: Officer Notes',
      'Free text (private)',
      'Internal space for exec members to leave follow-up reminders.',
      'Never exported or shown anywhere in the Google Doc.',
    ],
    [
      'Col C: Sync Status',
      'New / Synced / Updated (re-check)',
      'Shows whether a row was just added or updated by a student.',
      'Auto-managed by Sync Approved Sheet.',
    ],
    [
      'Col D: Entry Key (Hidden)',
      '16-char hash | fingerprint',
      'Matches repeat submissions by (Email + Employer + Role) and detects edits.',
      'Hashed with SHA-256 so anonymous student emails stay hidden even if unhidden. Do not edit.',
    ],
    [
      'Multiple entries per student',
      'Supported automatically',
      'One student can submit separate entries for different employers or roles (e.g., MedEx + Northwestern Medicine).',
      'Submitting twice for the EXACT same Email + Employer + Role keeps only the newest submission.',
    ],
  ];
  row = writeStyledTable_(sheet, row, dataGuideRows, [4]);
  row++;

  // --- Section 3: Menu Buttons ---
  row = writeSectionHeading_(sheet, row, '3. "NEMO Directory" Menu Buttons (Top Toolbar)');
  const menuRows = [
    ['Menu Button', 'Who Uses It', 'What It Does', 'Notes & Warnings'],
    [
      'Sync Approved Sheet',
      'NEMO Exec',
      'Copies, deduplicates, and masks anonymous submissions from "' +
        CONFIG.RAW_SHEET_NAME +
        '" into "' +
        CONFIG.APPROVED_SHEET_NAME +
        '" for review.',
      'Safe to run anytime. Preserves existing approvals, notes, and exec typo edits.',
    ],
    [
      'Enable Auto-Sync on Form Submit',
      'NEMO Exec',
      'Automatically runs Sync Approved Sheet every time someone submits the Google Form.',
      'Run once after setup/handoff from the shared club Google account. Works alongside manual sync.',
    ],
    [
      'Disable Auto-Sync on Form Submit',
      'NEMO Exec',
      'Turns off automatic form-submit syncing into "' + CONFIG.APPROVED_SHEET_NAME + '".',
      'Manual "Sync Approved Sheet" still works anytime.',
    ],
    [
      'Generate Directory Doc',
      'NEMO Exec',
      'Reads "Approved" rows from "' +
        CONFIG.APPROVED_SHEET_NAME +
        '", computes averages/ranges, and updates the Pageless Google Doc in place.',
      'Requires OUTPUT_DOC_ID in src/config.gs and one-time Google Docs API permission approval.',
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
      'Safe to run anytime; contains step-by-step rollback and troubleshooting instructions.',
    ],
    [
      '[DEV] Rebuild Form from Schema',
      'Code Maintainers',
      'Replaces all questions on the linked Google Form using src/formSchema.gs and resets "' +
        CONFIG.RAW_SHEET_NAME +
        '".',
      'DEV ONLY (blocked on PROD). Deletes Form items & test responses, and overwrites un-synced UI edits.',
    ],
    [
      '[DEV] Seed Sample Responses (On)',
      'Code Maintainers',
      'Idempotently inserts 9 sample test rows (8 unique entries across 6 orgs) into "' +
        CONFIG.RAW_SHEET_NAME +
        '" and syncs "' +
        CONFIG.APPROVED_SHEET_NAME +
        '".',
      'DEV ONLY (blocked on PROD). Safe to run twice; keeps any real/manual test rows.',
    ],
    [
      '[DEV] Clear Sample Responses (Off)',
      'Code Maintainers',
      'Removes ONLY the seeded sample rows from "' +
        CONFIG.RAW_SHEET_NAME +
        '" and refreshes "' +
        CONFIG.APPROVED_SHEET_NAME +
        '".',
      'DEV ONLY (blocked on PROD). Preserves real/manual test submissions.',
    ],
    [
      '[DEV] Sync Form UI -> GitHub Schema',
      'Form Editors',
      'Reads the current Google Form questions & section skips and commits src/formSchema.gs to GitHub.',
      'DEV ONLY. Requires GITHUB_TOKEN, GITHUB_OWNER, and GITHUB_REPO in Apps Script Script Properties.',
    ],
    [
      '[DEV] Enable 15m Form Auto-Sync',
      'Code Maintainers',
      'Turns on a background timer that checks the DEV Form every 15 minutes and commits changes to GitHub.',
      'DEV ONLY. Only pushes to GitHub when a change is detected (SHA-256 hash check).',
    ],
    [
      '[DEV] Disable Form Auto-Sync',
      'Code Maintainers',
      'Removes the 15-minute background Form -> GitHub sync timer.',
      'Run before heavy code-side schema edits or moving to PROD.',
    ],
  ];
  row = writeStyledTable_(sheet, row, menuRows, [7]);
  row++;

  // --- Section 4: Spreadsheet Tabs ---
  row = writeSectionHeading_(sheet, row, '4. Tabs in This Spreadsheet');
  const tabRows = [
    ['Tab Name', 'Can I Edit It?', 'Purpose', 'Notes'],
    [
      sheetName,
      'Auto-generated',
      'Exec and maintainer handbook explaining workflows, buttons, and setup.',
      'Click "NEMO Directory -> Refresh Start Here Guide" to update after code pushes.',
    ],
    [
      CONFIG.SOS_SHEET_NAME || 'SOS Recovery',
      'Auto-generated',
      'Emergency troubleshooting playbook for Form mistakes, Doc errors, clasp/GitHub sync, and wiped data.',
      'Click "NEMO Directory -> Refresh SOS Recovery Guide" to update after code pushes.',
    ],
    [
      CONFIG.RAW_SHEET_NAME,
      'Do NOT edit',
      'Raw submissions sent automatically from the Google Form.',
      'Protected with an edit warning. Automatically reset only when "[DEV] Rebuild Form from Schema" runs.',
    ],
    [
      CONFIG.APPROVED_SHEET_NAME,
      'Yes (NEMO Exec)',
      'Clean review table where exec members approve entries, fix minor typos, and add notes.',
      'Populated by "Sync Approved Sheet" / Auto-Sync (src/data.gs).',
    ],
  ];
  row = writeStyledTable_(sheet, row, tabRows, [3]);
  row++;

  // --- Section 5: Editing & Collaboration Rules ---
  row = writeSectionHeading_(
    sheet,
    row,
    '5. Rules for Editing Form Questions Without Breaking Data'
  );
  const ruleRows = [
    ['Scenario', 'Recommended Workflow', 'Step-by-Step', 'Watch Out For'],
    [
      'Editing questions on DEV (Forms UI)',
      'UI -> GitHub -> Local',
      '1. Edit questions directly in the DEV Google Form.\n2. Click "[DEV] Sync Form UI -> GitHub Schema" (or wait 15m if auto-sync is on).\n3. Locally run: git pull',
      'Always sync UI edits to GitHub BEFORE running "[DEV] Rebuild Form from Schema", or your UI edits will be overwritten.',
    ],
    [
      'Editing questions on DEV (in code)',
      'Local -> Apps Script -> Form',
      '1. Edit src/formSchema.gs locally and test via: npm run push\n2. Click "[DEV] Rebuild Form from Schema" in this Sheet.\n3. Commit & push to GitHub: git add -A && git commit && git push',
      'Rebuilding recreates Form questions with new IDs and clears test rows in "' +
        CONFIG.RAW_SHEET_NAME +
        '".',
    ],
    [
      'Editing questions on LIVE [PROD]',
      'In-Place UI Edits Only',
      '1. Edit choices, helpText, or add new questions directly in the PROD Google Form UI.\n2. Mirror the edits in src/formSchema.gs locally for next year.\n3. Never delete & recreate an existing question (splits columns in "' +
        CONFIG.RAW_SHEET_NAME +
        '").',
      'NEVER run "[DEV] Rebuild Form from Schema" or change ENV to "DEV" on PROD. If a question title start changes, update prefixes in data.gs & docBuilder.gs.',
    ],
    [
      'Launching [PROD] or Handing Off',
      'Follow TRANSFER.md',
      '1. Create blank PROD Doc & copy PROD Form/Sheet under the shared club account.\n2. Set ENV: "PROD", PROD FORM_ID, and PROD OUTPUT_DOC_ID in src/config.gs.\n3. Push code, enable Form Submit Auto-Sync, and test 2–3 entries.',
      'Full checklist lives in TRANSFER.md on GitHub (includes token rotation & Form restriction checks).',
    ],
  ];
  row = writeStyledTable_(sheet, row, ruleRows, [2, 3]);
  row++;

  // --- Section 6: Local Developer Setup ---
  row = writeSectionHeading_(
    sheet,
    row,
    '6. Local Code Setup (Beginner Mac Guide for GitHub + clasp)'
  );
  const devRows = [
    ['Step', 'Command / Location', 'What It Does', 'Tip'],
    [
      '1. Install tools (1-time)',
      'xcode-select --install\nInstall Homebrew (brew.sh)\nbrew install node',
      'Installs Git, Homebrew package manager, and Node.js on your Mac Terminal.',
      'Skip steps already installed on your Mac.',
    ],
    [
      '2. Clone & install clasp',
      'git clone <REPO_URL>\ncd "nemo-networking-directory"\nnpm install',
      'Downloads the project folder from GitHub and installs @google/clasp.',
      'You can open this folder in VS Code to edit files visually.',
    ],
    [
      '3. Link Script ID',
      'Copy .clasp.json.example -> .clasp.json',
      'Tells clasp which Google Sheet Apps Script project to upload code to.',
      'Find Script ID in Extensions -> Apps Script -> Project Settings. (.clasp.json stays local/gitignored.)',
    ],
    [
      '4. Log in & push to Apps Script',
      'npx clasp login\nnpm run push',
      'Signs into your Google account and uploads src/ files to Apps Script.',
      'First turn ON "Google Apps Script API" at script.google.com/home/usersettings. Refresh this Sheet after pushing.',
    ],
    [
      '5. Sync with GitHub',
      'git pull\ngit add -A && git commit -m "msg" && git push',
      'git pull downloads teammates\' commits (and Form auto-syncs); git push saves verified code to GitHub.',
      'Only run npm run pull if someone edited code directly in the Apps Script web editor (overwrites local src/).',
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
