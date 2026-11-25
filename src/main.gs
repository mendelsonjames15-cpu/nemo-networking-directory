/**
 * Entry points and custom Google Sheets menu for the NEMO Networking Directory.
 */

/**
 * Runs automatically when the bound Google Sheet is opened.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('NEMO Directory')
    .addItem('Sync Approved Sheet', 'syncApprovedEntries')
    .addItem('Generate Directory Doc', 'generateDirectoryDoc')
    .addItem('Export Latest Doc to PDF', 'exportLatestDirectoryPdf')
    .addSeparator()
    .addItem('[DEV] Rebuild Form from Schema', 'rebuildExistingForm')
    .addToUi();
}
