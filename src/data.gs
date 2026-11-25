/**
 * Data loading, cleaning, deduplication, and grouping for NEMO Directory entries.
 */

/**
 * Placeholder: syncs new rows from Form Responses 1 into Directory_Data,
 * preserving officer approval flags and notes.
 */
function syncApprovedEntries() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSheet = ss.getSheetByName(CONFIG.RAW_SHEET_NAME);
  if (!rawSheet) {
    throw new Error('Raw sheet not found: ' + CONFIG.RAW_SHEET_NAME);
  }
  // TODO: Implement row sync, email deduplication, and anonymity masking.
  SpreadsheetApp.getUi().alert('Sync scaffold ready — implement syncApprovedEntries() in src/data.gs.');
}

/**
 * Returns approved directory entries formatted for docBuilder.gs.
 * @return {Array<Object>}
 */
function getApprovedEntries_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.APPROVED_SHEET_NAME) || ss.getSheetByName(CONFIG.RAW_SHEET_NAME);
  if (!sheet) {
    throw new Error('No source sheet found.');
  }

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) {
    return [];
  }

  const headers = values[0];
  return values.slice(1).map((row) => {
    const entry = {};
    headers.forEach((header, idx) => {
      entry[header] = row[idx];
    });
    return entry;
  });
}
