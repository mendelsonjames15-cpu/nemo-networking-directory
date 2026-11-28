/**
 * Generates the formatted NEMO Networking Directory booklet in Google Docs.
 */

/**
 * Generates a new Google Doc booklet from approved entries.
 */
function generateDirectoryDoc() {
  if (!CONFIG.TEMPLATE_DOC_ID || !CONFIG.OUTPUT_FOLDER_ID) {
    throw new Error('Set CONFIG.TEMPLATE_DOC_ID and CONFIG.OUTPUT_FOLDER_ID in src/config.gs first.');
  }

  const entries = getApprovedEntries_();
  if (entries.length === 0) {
    SpreadsheetApp.getUi().alert('No entries found to generate the directory.');
    return;
  }

  // TODO: Copy template doc, group entries (e.g. by Employer or Role),
  // clone entry blocks, replace {{Placeholders}}, and apply keepWithNext.
  Logger.log('Loaded %s entries ready for Doc generation.', entries.length);
  SpreadsheetApp.getUi().alert('Loaded ' + entries.length + ' entries. Implement template population in src/docBuilder.gs.');
}
