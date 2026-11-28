/**
 * Creates and formats the "SOS Recovery" emergency playbook tab in the bound
 * Google Sheet so anyone on the team can recover if the Form, Sheet, clasp,
 * or GitHub sync breaks.
 *
 * Reuses writeSectionHeading_() and writeStyledTable_() from guideSheet.gs.
 */

const SOS_THEME = {
  headingBg: '#FEF2F2',
  headingFg: '#991B1B',
  headerBg: '#FEE2E2',
  headerFg: '#7F1D1D',
  borderColor: '#FECACA',
  stripeBg: '#FFFBFB',
  warningBg: '#FFFBEB',
  warningFg: '#92400E',
};

/**
 * Ensures the "SOS Recovery" tab exists without disrupting the user's current view.
 * Safe to call from onOpen() simple trigger (uses SpreadsheetApp only).
 */
function ensureSosSheet_() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      return;
    }
    const name = CONFIG.SOS_SHEET_NAME || 'SOS Recovery';
    if (ss.getSheetByName(name)) {
      return;
    }
    buildSosSheet_(ss, name, false);
  } catch (err) {
    Logger.log('ensureSosSheet_ skipped: %s', err);
  }
}

/**
 * Menu entry point: creates or refreshes the "SOS Recovery" tab and opens it.
 */
function setupSosSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Must be run from a bound Google Sheet.');
  }
  const name = CONFIG.SOS_SHEET_NAME || 'SOS Recovery';
  buildSosSheet_(ss, name, true);
}

/**
 * Populates and styles the SOS emergency recovery playbook sheet.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} sheetName
 * @param {boolean} activateSheet
 */
function buildSosSheet_(ss, sheetName, activateSheet) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    const targetIndex = Math.min(1, ss.getSheets().length);
    sheet = ss.insertSheet(sheetName, targetIndex);
  } else {
    sheet.clear();
    sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).breakApart();
  }

  sheet.setTabColor('#B91C1C');
  sheet.setHiddenGridlines(true);
  sheet.setFrozenRows(2);

  // Column widths (A: Emergency/Symptom, B: Scope/Cause, C: Exact Recovery Steps, D: Critical Warnings)
  sheet.setColumnWidth(1, 250);
  sheet.setColumnWidth(2, 185);
  sheet.setColumnWidth(3, 440);
  sheet.setColumnWidth(4, 340);

  const formEditUrl = CONFIG.FORM_ID
    ? 'https://docs.google.com/forms/d/' + CONFIG.FORM_ID + '/edit'
    : 'Not set in src/config.gs';

  let row = 1;

  // --- Title Banner ---
  sheet
    .getRange(row, 1, 1, 4)
    .merge()
    .setValue('SOS RECOVERY PLAYBOOK — Read Before Panicking If Something Breaks')
    .setBackground('#991B1B')
    .setFontColor('#FFFFFF')
    .setFontFamily('Arial')
    .setFontSize(15)
    .setFontWeight('bold')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(row, 42);
  row++;

  // --- First-Response Banner ---
  sheet
    .getRange(row, 1, 1, 4)
    .merge()
    .setValue(
      'FIRST RULE: Do NOT delete the Sheet or unlink the Form right away. Google Sheets Version History + Google Forms Responses CSV still hold your backups.   |   Environment: ' +
        CONFIG.ENV +
        '   |   Linked Form: ' +
        formEditUrl
    )
    .setBackground('#FEE2E2')
    .setFontColor('#7F1D1D')
    .setFontFamily('Arial')
    .setFontSize(10)
    .setFontWeight('bold')
    .setWrap(true)
    .setVerticalAlignment('middle');
  sheet.setRowHeight(row, 36);
  row += 2;

  // --- Section 1: Form & Schema Rollbacks ---
  row = writeSectionHeading_(
    sheet,
    row,
    '1. Google Form Emergencies (Rolling Back Bad Edits)',
    SOS_THEME
  );
  const formRows = [
    ['What Happened?', 'Why / Scope', 'Exact Recovery Steps', 'Watch Out For'],
    [
      'Bad Form edit — want an older version back (DEV)',
      'Restore src/formSchema.gs from Git and rebuild Form',
      '1. Pause auto-sync first: NEMO Directory -> [DEV] Disable Form Auto-Sync.\n' +
        '2. Find good commit: git log --oneline src/formSchema.gs\n' +
        '3. Restore ONLY the schema file:\n   git checkout <commit-hash> -- src/formSchema.gs\n' +
        '4. Push to Apps Script: npm run push\n' +
        '5. Immediately click: NEMO Directory -> [DEV] Rebuild Form from Schema\n' +
        '6. Commit & push the restored schema to GitHub:\n   git add src/formSchema.gs && git commit -m "revert: restore form schema" && git push',
      'Do Step 5 right after npm run push! If 15m auto-sync is still on, it can re-push the broken live Form back to GitHub before you rebuild.\nAlso do NOT checkout the whole commit, or you will downgrade newer scripts.',
    ],
    [
      'Manual Form UI edits were overwritten by a Rebuild',
      'rebuildExistingForm() ran before syncing UI -> GitHub',
      '1. Check if the Google Form editor tab is still open and press Cmd+Z (Undo).\n' +
        '2. Otherwise check if 15m auto-sync saved an earlier commit:\n   git log -p -n 5 src/formSchema.gs\n' +
        '3. If a good commit exists, follow the rollback steps in Row 1 above.',
      'Running "[DEV] Rebuild Form from Schema" wipes Form items and replaces them with src/formSchema.gs. Always sync UI edits first.',
    ],
    [
      'Bad Form edit on LIVE [PROD] form',
      'PROD has real club member submissions',
      '1. Fix the wording/option directly inside the Google Forms editor (or press Cmd+Z if tab is open).\n' +
        '2. Update src/formSchema.gs locally by hand to match and commit to GitHub.',
      'NEVER change CONFIG.ENV to "DEV" on PROD to force a rebuild! Rebuilding creates new question IDs, scrambles Sheet columns, and wipes "' +
        CONFIG.RAW_SHEET_NAME +
        '".',
    ],
  ];
  row = writeStyledTable_(sheet, row, formRows, [1, 3], SOS_THEME);
  row++;

  // --- Section 2: Google Sheet & Data Emergencies ---
  row = writeSectionHeading_(
    sheet,
    row,
    '2. Google Sheet & Response Data Emergencies',
    SOS_THEME
  );
  const sheetRows = [
    ['What Happened?', 'Why / Scope', 'Exact Recovery Steps', 'Watch Out For'],
    [
      'Extra / duplicate columns in "' + CONFIG.RAW_SHEET_NAME + '" (DEV)',
      'Happens when Form questions are deleted & re-added',
      '1. Click: NEMO Directory -> [DEV] Rebuild Form from Schema.\n' +
        '2. resetDevResponseSheet_() automatically unlinks the old tab, creates a clean tab with only current columns, and deletes stale test rows.',
      'DEV ONLY (blocked when CONFIG.ENV !== "DEV"). All test responses in "' +
        CONFIG.RAW_SHEET_NAME +
        '" will be cleared.',
    ],
    [
      'Someone deleted rows/tabs or broke the Spreadsheet',
      'Accidental edit or bad script run',
      '1. In Google Sheets, open: File -> Version history -> See version history.\n' +
        '2. Preview the snapshot from before the mistake and click "Restore this version".\n' +
        '3. Missing responses? Open the Google Form -> Responses -> 3-dots menu -> "Download responses (.csv)" or re-link to a fresh Sheet.',
      'Google Forms keeps its own permanent copy of every submitted response even if "' +
        CONFIG.RAW_SHEET_NAME +
        '" is completely deleted.',
    ],
    [
      'Need to reset "' + CONFIG.GUIDE_SHEET_NAME + '" or "' + sheetName + '"',
      'Guide tab was edited or accidentally deleted',
      '1. Click: NEMO Directory -> Refresh Start Here Guide (or Refresh SOS Recovery Guide).\n' +
        '2. Or simply reload the spreadsheet tab—onOpen() auto-creates missing guide sheets.',
      'Refreshing guide tabs never touches "' +
        CONFIG.RAW_SHEET_NAME +
        '" or "' +
        CONFIG.APPROVED_SHEET_NAME +
        '".',
    ],
  ];
  row = writeStyledTable_(sheet, row, sheetRows, [1], SOS_THEME);
  row++;

  // --- Section 3: Apps Script, clasp & GitHub Sync Failures ---
  row = writeSectionHeading_(
    sheet,
    row,
    '3. Code, clasp & GitHub Auto-Sync Emergencies',
    SOS_THEME
  );
  const devRows = [
    ['What Happened?', 'Likely Cause', 'Exact Recovery Steps', 'Watch Out For'],
    [
      '"NEMO Directory" menu disappeared or throws an error on open',
      'Syntax/runtime bug in a pushed .gs file',
      '1. Open Extensions -> Apps Script -> Executions (left sidebar) to read the error.\n' +
        '2. Locally find the last working commit: git log --oneline -n 10\n' +
        '3. Revert the bad commit: git revert <bad-commit-hash>\n' +
        '4. Push working code: npm run push\n' +
        '5. Refresh this Google Sheet browser tab.',
      'Simple triggers (onOpen) cannot call FormApp/UrlFetchApp directly; keep heavy actions inside menu-click functions.',
    ],
    [
      'npm run push fails with "reading access_token" or auth error',
      'Stale ~/.clasprc.json or Apps Script API disabled',
      '1. Reset local clasp credentials and re-login:\n   rm -f ~/.clasprc.json && npx clasp login\n' +
        '2. Verify Google Apps Script API is ON at:\n   https://script.google.com/home/usersettings\n' +
        '3. Retry: npm run push',
      'Make sure .clasp.json exists locally and has the Sheet-bound Script ID (not the Form Script ID).',
    ],
    [
      'Form -> GitHub sync fails (401 / 403 / 404) or loops',
      'Missing/expired GITHUB_TOKEN or wrong repo properties',
      '1. Stop background runs: NEMO Directory -> [DEV] Disable Form Auto-Sync.\n' +
        '2. Open Extensions -> Apps Script -> Project Settings -> Script Properties.\n' +
        '3. Verify GITHUB_TOKEN (Contents Read & Write), GITHUB_OWNER, GITHUB_REPO, GITHUB_BRANCH (main), GITHUB_PATH (src/formSchema.gs).\n' +
        '4. If stuck, delete LAST_FORM_SCHEMA_HASH property and click [DEV] Sync Form UI -> GitHub Schema.',
      'NEVER paste GITHUB_TOKEN into src/config.gs or commit it to GitHub—keep it only in Apps Script Project Settings -> Script Properties.',
    ],
    [
      'Local folder & GitHub are out of sync',
      'Auto-sync committed to GitHub, or someone edited Apps Script web UI',
      '1. Pull GitHub commits (including Form auto-syncs):\n   git pull\n' +
        '2. If someone edited code directly in the Apps Script web editor:\n   npm run pull\n' +
        '3. Review diff (git status / git diff), then commit & push to GitHub.',
      'Running npm run pull overwrites local src/ files with Apps Script contents—check git status before running it so you do not lose local edits.',
    ],
  ];
  row = writeStyledTable_(sheet, row, devRows, [3, 4], SOS_THEME);
  row++;

  // --- Section 4: Critical Safeguards ---
  row = writeSectionHeading_(
    sheet,
    row,
    '4. Non-Negotiable Safeguards (Preventing Disasters)',
    SOS_THEME
  );
  const safeguardRows = [
    ['Safeguard', 'Rule', 'Why It Matters', 'Where Backups Live'],
    [
      'Separate DEV & PROD',
      'Keep CONFIG.ENV = "PROD" on the live Sheet and never test there.',
      'Destructive resets (rebuildExistingForm, resetDevResponseSheet_, auto-sync) are hard-blocked when ENV !== "DEV".',
      'GitHub repo (all code & schema history).',
    ],
    [
      'Secrets stay out of Git',
      'Store GITHUB_TOKEN in Apps Script Script Properties only.',
      'Committed tokens get automatically revoked by GitHub and expose repo write access.',
      'Apps Script -> Project Settings -> Script Properties.',
    ],
    [
      'Before major changes',
      'Commit & push local code (git push) before running rebuilds.',
      'Gives you an instant restore point for both code and formSchema.gs.',
      'Google Sheets Version History + Google Forms Responses tab.',
    ],
  ];
  writeStyledTable_(sheet, row, safeguardRows, [], SOS_THEME);

  if (activateSheet) {
    sheet.activate();
  }
}
