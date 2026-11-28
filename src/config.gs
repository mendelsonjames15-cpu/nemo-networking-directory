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
  RAW_SHEET_NAME: 'Form Responses 1',
  APPROVED_SHEET_NAME: 'Directory_Data',

  // Google Docs & Drive IDs (fill in when ready to generate the booklet)
  TEMPLATE_DOC_ID: '',
  OUTPUT_FOLDER_ID: '',
  OUTPUT_DOC_NAME_PREFIX: 'NEMO EMS Networking Directory',
};
