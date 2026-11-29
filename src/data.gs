/**
 * Data syncing, deduplication, anonymity masking, and officer review workflow
 * between Form Responses 1 and Directory_Data.
 */

const REVIEW_STATUS = {
  PENDING: 'Pending Review',
  APPROVED: 'Approved',
  EXCLUDED: 'Excluded',
};

const REVIEW_STATUS_OPTIONS = [
  REVIEW_STATUS.PENDING,
  REVIEW_STATUS.APPROVED,
  REVIEW_STATUS.EXCLUDED,
];

const META_HEADERS = ['Review Status', 'Officer Notes', 'Sync Status', 'Entry Key'];
const FORM_SUBMIT_SYNC_HANDLER = 'onFormSubmitSync';

/**
 * Installable trigger handler fired automatically on Google Form submission.
 * @param {GoogleAppsScript.Events.SheetsOnFormSubmit} e
 */
function onFormSubmitSync(e) {
  syncApprovedEntries(e || { triggerUid: 'onFormSubmit' });
}

/**
 * Installs an idempotent spreadsheet onFormSubmit trigger for onFormSubmitSync.
 */
function installFormSubmitSyncTrigger() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Must be run from a bound Google Sheet.');
  }
  removeFormSubmitSyncTriggers_(true);
  ScriptApp.newTrigger(FORM_SUBMIT_SYNC_HANDLER)
    .forSpreadsheet(ss)
    .onFormSubmit()
    .create();

  showAlertIfInteractive_(
    false,
    'Enabled automatic sync to "' + CONFIG.APPROVED_SHEET_NAME + '" whenever the Form is submitted.'
  );
}

/**
 * Removes any existing onFormSubmitSync triggers on this project.
 */
function removeFormSubmitSyncTriggers() {
  const removed = removeFormSubmitSyncTriggers_(false);
  showAlertIfInteractive_(false, 'Removed ' + removed + ' Form-submit sync trigger(s).');
}

/**
 * @param {boolean} silent
 * @return {number}
 */
function removeFormSubmitSyncTriggers_(silent) {
  let count = 0;
  for (const trigger of ScriptApp.getProjectTriggers()) {
    if (trigger.getHandlerFunction() === FORM_SUBMIT_SYNC_HANDLER) {
      ScriptApp.deleteTrigger(trigger);
      count++;
    }
  }
  if (!silent) {
    Logger.log('Removed %s trigger(s) for %s.', count, FORM_SUBMIT_SYNC_HANDLER);
  }
  return count;
}

/**
 * Syncs rows from Form Responses 1 into Directory_Data:
 * - Preserves Review Status, Officer Notes, and manual officer typo edits on unchanged rows
 * - Deduplicates on hashed (Email + Employer + Role), allowing multiple experiences per student
 * - Masks Email, Preferred Name, and Contact Blurb for anonymous submissions
 * - Defaults new or user-edited submissions to "Pending Review"
 *
 * @param {Object=} e Optional event object when called from an installable trigger
 */
function syncApprovedEntries(e) {
  const isTrigger = Boolean(e && (e.triggerUid || e.namedValues || e.values));
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Must be run from a bound Google Sheet.');
  }

  const rawSheet = ss.getSheetByName(CONFIG.RAW_SHEET_NAME);
  if (!rawSheet) {
    throw new Error('Raw sheet not found: ' + CONFIG.RAW_SHEET_NAME);
  }

  const lock = LockService.getDocumentLock();
  lock.waitLock(15000);

  try {
    const rawValues = rawSheet.getDataRange().getValues();
    if (rawValues.length === 0) {
      showAlertIfInteractive_(isTrigger, 'No headers found in "' + CONFIG.RAW_SHEET_NAME + '".');
      return;
    }

    const rawHeaders = rawValues[0].map((h) => String(h).trim());
    const targetHeaders = META_HEADERS.concat(rawHeaders);

    let approvedSheet = ss.getSheetByName(CONFIG.APPROVED_SHEET_NAME);
    if (!approvedSheet) {
      approvedSheet = ss.insertSheet(CONFIG.APPROVED_SHEET_NAME);
    }

    const existingByKey = readExistingApprovedRows_(approvedSheet);
    const colIdx = resolveColumnIndices_(rawHeaders);

    // Build latest-wins map keyed by hashed (Email + Employer + Role)
    const latestByKey = new Map();
    for (let r = 1; r < rawValues.length; r++) {
      const rawRow = rawValues[r];
      if (isRowEmpty_(rawRow)) {
        continue;
      }

      const rawFingerprint = computeRawFingerprint_(rawRow);
      const entryKey = computeEntryKey_(rawRow, colIdx, r);
      const cleanedRow = cleanRawRow_(rawRow, colIdx);

      latestByKey.set(entryKey, {
        entryKey: entryKey,
        rawFingerprint: rawFingerprint,
        cleanedRow: cleanedRow,
      });
    }

    // Preserve existing row order first, then append newly submitted entries
    const orderedKeys = [];
    const seenKeys = new Set();
    for (const key of existingByKey.keys()) {
      if (latestByKey.has(key)) {
        orderedKeys.push(key);
        seenKeys.add(key);
      }
    }
    for (const key of latestByKey.keys()) {
      if (!seenKeys.has(key)) {
        orderedKeys.push(key);
      }
    }

    let addedCount = 0;
    let updatedCount = 0;
    let unchangedCount = 0;

    const outputRows = [targetHeaders];
    for (const key of orderedKeys) {
      const incoming = latestByKey.get(key);
      const existing = existingByKey.get(key);
      const packedKey = incoming.entryKey + '|' + incoming.rawFingerprint;

      if (!existing) {
        addedCount++;
        outputRows.push(
          [REVIEW_STATUS.PENDING, '', 'New', packedKey].concat(incoming.cleanedRow)
        );
        continue;
      }

      if (existing.rawFingerprint === incoming.rawFingerprint) {
        unchangedCount++;
        const preservedFormCols = rawHeaders.map((header, idx) =>
          Object.prototype.hasOwnProperty.call(existing.valuesByHeader, header)
            ? existing.valuesByHeader[header]
            : incoming.cleanedRow[idx]
        );
        outputRows.push(
          [
            existing.reviewStatus || REVIEW_STATUS.PENDING,
            existing.officerNotes || '',
            existing.syncStatus || 'Synced',
            packedKey,
          ].concat(preservedFormCols)
        );
      } else {
        updatedCount++;
        outputRows.push(
          [
            REVIEW_STATUS.PENDING,
            existing.officerNotes || '',
            'Updated (re-check)',
            packedKey,
          ].concat(incoming.cleanedRow)
        );
      }
    }

    // Rewrite Directory_Data cleanly
    approvedSheet.clear();
    approvedSheet
      .getRange(1, 1, approvedSheet.getMaxRows(), approvedSheet.getMaxColumns())
      .clearDataValidations();
    approvedSheet
      .getRange(1, 1, outputRows.length, targetHeaders.length)
      .setValues(outputRows);

    const payColNumber = colIdx.pay >= 0 ? META_HEADERS.length + colIdx.pay + 1 : -1;
    styleApprovedSheet_(approvedSheet, targetHeaders.length, outputRows.length - 1, payColNumber);

    const summary =
      'Synced "' +
      CONFIG.APPROVED_SHEET_NAME +
      '": ' +
      addedCount +
      ' new, ' +
      updatedCount +
      ' updated, ' +
      unchangedCount +
      ' unchanged.';
    Logger.log(summary);
    showAlertIfInteractive_(isTrigger, summary);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Returns ONLY entries marked "Approved" in Directory_Data, ready for docBuilder.gs.
 * @return {Array<Object>}
 */
function getApprovedEntries_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Must be run from a bound Google Sheet.');
  }
  const sheet = ss.getSheetByName(CONFIG.APPROVED_SHEET_NAME);
  if (!sheet) {
    return [];
  }

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) {
    return [];
  }

  const headers = values[0].map((h) => String(h).trim());
  const statusIdx = headers.indexOf('Review Status');
  if (statusIdx === -1) {
    return [];
  }

  const metaSet = new Set(META_HEADERS);
  const approved = [];

  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    if (String(row[statusIdx]).trim() !== REVIEW_STATUS.APPROVED) {
      continue;
    }

    const entry = {};
    headers.forEach((header, idx) => {
      if (!metaSet.has(header)) {
        entry[header] = row[idx];
      }
    });
    approved.push(entry);
  }
  return approved;
}

/**
 * Reads existing Directory_Data rows indexed by entryKey, preserving officer edits.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @return {Map<string, Object>}
 */
function readExistingApprovedRows_(sheet) {
  const map = new Map();
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) {
    return map;
  }

  const headers = values[0].map((h) => String(h).trim());
  const statusIdx = headers.indexOf('Review Status');
  const notesIdx = headers.indexOf('Officer Notes');
  const syncIdx = headers.indexOf('Sync Status');
  const keyIdx = headers.indexOf('Entry Key');

  if (keyIdx === -1) {
    return map;
  }

  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const packedKey = String(row[keyIdx] || '').trim();
    if (!packedKey) {
      continue;
    }

    const parts = packedKey.split('|');
    const entryKey = parts[0];
    const rawFingerprint = parts[1] || '';

    const valuesByHeader = {};
    headers.forEach((header, idx) => {
      if (META_HEADERS.indexOf(header) === -1) {
        valuesByHeader[header] = row[idx];
      }
    });

    map.set(entryKey, {
      entryKey: entryKey,
      rawFingerprint: rawFingerprint,
      reviewStatus: statusIdx >= 0 ? String(row[statusIdx] || '').trim() : REVIEW_STATUS.PENDING,
      officerNotes: notesIdx >= 0 ? row[notesIdx] : '',
      syncStatus: syncIdx >= 0 ? String(row[syncIdx] || '').trim() : '',
      valuesByHeader: valuesByHeader,
    });
  }
  return map;
}

/**
 * Resolves important form column indices from raw headers.
 * @param {Array<string>} headers
 * @return {Object}
 */
function resolveColumnIndices_(headers) {
  return {
    timestamp: findHeaderIndex_(headers, ['Timestamp']),
    email: findHeaderIndex_(headers, ['Email Address', 'Email']),
    contactOptIn: findHeaderIndex_(headers, ['Would you be open to being contacted']),
    preferredName: findHeaderIndex_(headers, ['Preferred Name']),
    contactBlurb: findHeaderIndex_(headers, ['Preferred Contact Information']),
    employer: findHeaderIndex_(headers, ['Employer / Organization Name']),
    role: findHeaderIndex_(headers, ['Role / Position Title']),
    empStatus: findHeaderIndex_(headers, ['Employment Status']),
    pay: findHeaderIndex_(headers, ['Starting Base Pay']),
  };
}

/**
 * Finds the first header matching an exact string or prefix (case-insensitive).
 * @param {Array<string>} headers
 * @param {Array<string>} prefixes
 * @return {number}
 */
function findHeaderIndex_(headers, prefixes) {
  const lowerHeaders = headers.map((h) => h.toLowerCase());
  for (const prefix of prefixes) {
    const target = prefix.toLowerCase();
    const idx = lowerHeaders.findIndex((h) => h === target || h.startsWith(target));
    if (idx !== -1) {
      return idx;
    }
  }
  return -1;
}

/**
 * Cleans a raw row: trims strings, masks anonymous submissions, and formats volunteer pay.
 * @param {Array<*>} rawRow
 * @param {Object} colIdx
 * @return {Array<*>}
 */
function cleanRawRow_(rawRow, colIdx) {
  const row = rawRow.map((val) => (typeof val === 'string' ? val.trim() : val));

  // Mask identifying info when respondent opts out of networking
  if (colIdx.contactOptIn >= 0) {
    const optIn = String(row[colIdx.contactOptIn] || '').toLowerCase();
    if (optIn.startsWith('no')) {
      if (colIdx.email >= 0) {
        row[colIdx.email] = '';
      }
      if (colIdx.preferredName >= 0) {
        row[colIdx.preferredName] = 'Anonymous NEMO Member';
      }
      if (colIdx.contactBlurb >= 0) {
        row[colIdx.contactBlurb] = '';
      }
    }
  }

  // Format Starting Base Pay cleanly for volunteers vs paid roles
  if (colIdx.pay >= 0) {
    const empStatus =
      colIdx.empStatus >= 0 ? String(row[colIdx.empStatus] || '').toLowerCase() : '';
    const rawPay = row[colIdx.pay];

    if (empStatus.includes('volunteer') || empStatus.includes('unpaid')) {
      if (rawPay === '' || rawPay === null || Number(rawPay) === 0) {
        row[colIdx.pay] = 'Unpaid / Volunteer';
      }
    } else if (rawPay !== '' && rawPay !== null && !isNaN(Number(rawPay))) {
      row[colIdx.pay] = Number(rawPay);
    }
  }

  return row;
}

/**
 * Computes a hashed deduplication key from Email + Employer + Role.
 * Hashing prevents leaking anonymous respondent emails in the hidden Entry Key column.
 * @param {Array<*>} rawRow
 * @param {Object} colIdx
 * @param {number} rowIndex
 * @return {string}
 */
function computeEntryKey_(rawRow, colIdx, rowIndex) {
  const email = colIdx.email >= 0 ? String(rawRow[colIdx.email] || '').trim().toLowerCase() : '';
  const employer =
    colIdx.employer >= 0 ? String(rawRow[colIdx.employer] || '').trim().toLowerCase() : '';
  const role = colIdx.role >= 0 ? String(rawRow[colIdx.role] || '').trim().toLowerCase() : '';

  const seed = email
    ? [email, employer, role].join('||')
    : ['row', String(rowIndex), employer, role].join('||');
  return shortSha256_(seed);
}

/**
 * Computes a short SHA-256 fingerprint of the raw form row so officer edits
 * in Directory_Data are preserved unless the respondent updates their Form submission.
 * @param {Array<*>} rawRow
 * @return {string}
 */
function computeRawFingerprint_(rawRow) {
  const normalized = rawRow.map((val) => {
    if (val instanceof Date) {
      return String(val.getTime());
    }
    return String(val === null || val === undefined ? '' : val).trim();
  });
  return shortSha256_(normalized.join('\u001f'));
}

/**
 * @param {string} text
 * @return {string} 16-char lowercase hex digest
 */
function shortSha256_(text) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    text,
    Utilities.Charset.UTF_8
  );
  return bytes
    .slice(0, 8)
    .map((b) => ('0' + ((b + 256) % 256).toString(16)).slice(-2))
    .join('');
}

/**
 * @param {Array<*>} row
 * @return {boolean}
 */
function isRowEmpty_(row) {
  return row.every((cell) => String(cell === null || cell === undefined ? '' : cell).trim() === '');
}

/**
 * Applies header styling, Review Status dropdowns, conditional colors, and hidden key column.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} numCols
 * @param {number} numDataRows
 * @param {number} payColNumber 1-based column index for Starting Base Pay, or -1
 */
function styleApprovedSheet_(sheet, numCols, numDataRows, payColNumber) {
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(1);
  sheet.hideColumns(4); // Hide internal Entry Key column

  const headerRange = sheet.getRange(1, 1, 1, numCols);
  headerRange
    .setBackground('#4E2A84')
    .setFontColor('#FFFFFF')
    .setFontFamily('Arial')
    .setFontSize(10)
    .setFontWeight('bold')
    .setWrap(true)
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 34);

  sheet.setColumnWidth(1, 140); // Review Status
  sheet.setColumnWidth(2, 200); // Officer Notes
  sheet.setColumnWidth(3, 130); // Sync Status

  const totalRows = Math.max(numDataRows, 1);
  const statusRange = sheet.getRange(2, 1, totalRows, 1);

  const dropdownRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(REVIEW_STATUS_OPTIONS, true)
    .setAllowInvalid(false)
    .build();
  statusRange.setDataValidation(dropdownRule);

  const bodyRange = sheet.getRange(2, 1, totalRows, numCols);
  bodyRange.setVerticalAlignment('top').setWrap(true);

  if (payColNumber > 0) {
    sheet.getRange(2, payColNumber, totalRows, 1).setNumberFormat('$#,##0.00');
  }

  // Color-coded Review Status rules
  const rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(REVIEW_STATUS.APPROVED)
      .setBackground('#D1FAE5')
      .setFontColor('#065F46')
      .setBold(true)
      .setRanges([statusRange])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(REVIEW_STATUS.PENDING)
      .setBackground('#FEF3C7')
      .setFontColor('#92400E')
      .setBold(true)
      .setRanges([statusRange])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(REVIEW_STATUS.EXCLUDED)
      .setBackground('#FEE2E2')
      .setFontColor('#991B1B')
      .setBold(true)
      .setRanges([statusRange])
      .build(),
  ];
  sheet.setConditionalFormatRules(rules);
}

/**
 * Alerts the user only when executed interactively from the Sheet UI.
 * @param {boolean} isTrigger
 * @param {string} message
 */
function showAlertIfInteractive_(isTrigger, message) {
  if (isTrigger) {
    return;
  }
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (err) {
    // Headless context (Apps Script editor or trigger) — skip modal alert
  }
}
