/**
 * Central configuration for the NEMO Networking Directory Apps Script project.
 * Update these IDs when switching between DEV and PROD environments.
 */
const CONFIG = {
  ENV: 'DEV', // 'DEV' | 'PROD'

  // Google Form ID (currently pointing to [DEV] Nemo Networking Directory Input Form)
  FORM_ID: '1KfPDWU_5u4AopRJJ253eA8F23it5RuMDWm8f6tQO3uY',

  // Google Sheet tab names
  GUIDE_SHEET_NAME: 'Start Here',
  SOS_SHEET_NAME: 'SOS Recovery',
  RAW_SHEET_NAME: 'Raw Responses',
  APPROVED_SHEET_NAME: 'Directory_Data',

  // Target Google Doc ID (create a blank Doc in your shared Drive/account and paste its ID here)
  OUTPUT_DOC_ID: '1H0mUlx3VIh22_ULZYOK06hOqGbHNWr_nzN1idMaKGT8',
};
