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
    .addItem('Enable Auto-Sync on Form Submit', 'installFormSubmitSyncTrigger')
    .addItem('Disable Auto-Sync on Form Submit', 'removeFormSubmitSyncTriggers')
    .addSeparator()
    .addItem('Generate Directory Doc', 'generateDirectoryDoc')
    .addSeparator()
    .addItem('Refresh Start Here Guide', 'setupGuideSheet')
    .addItem('Refresh SOS Recovery Guide', 'setupSosSheet')
    .addSeparator()
    .addItem('[DEV] Rebuild Form from Schema', 'rebuildExistingForm')
    .addItem('[DEV] Seed Sample Responses (On)', 'seedDevTestResponses')
    .addItem('[DEV] Clear Sample Responses (Off)', 'clearDevTestResponses')
    .addItem('[DEV] Sync Form UI -> GitHub Schema', 'syncFormToGitHub')
    .addItem('[DEV] Enable 15m Form Auto-Sync', 'installFormSyncTrigger')
    .addItem('[DEV] Disable Form Auto-Sync', 'removeFormSyncTriggers')
    .addToUi();

  ensureGuideSheet_();
  ensureSosSheet_();
}
