/**
 * Builds or rebuilds a Google Form from FORM_SCHEMA (defined in formSchema.gs).
 *
 * IMPORTANT:
 * - Rebuilding clears all existing items and recreates them, which generates new
 *   item IDs and creates new columns in any linked Google Sheet.
 * - Use rebuildExistingForm() freely on [DEV] or use createNewFormFromSchema()
 *   when spinning up a fresh [PROD] form. Once [PROD] is collecting live
 *   responses, prefer making minor edits directly in the Forms UI.
 */

/**
 * Creates a brand-new Google Form from FORM_SCHEMA and logs its Edit & Published URLs.
 * @return {GoogleAppsScript.Forms.Form}
 */
function createNewFormFromSchema() {
  const form = FormApp.create(FORM_SCHEMA.title);
  applySchemaToForm_(form, FORM_SCHEMA);
  Logger.log('Created Form ID: %s', form.getId());
  Logger.log('Edit URL: %s', form.getEditUrl());
  Logger.log('Published URL: %s', form.getPublishedUrl());
  return form;
}

/**
 * Clears and rebuilds the existing form specified in CONFIG.FORM_ID,
 * then resets the linked [DEV] response tab so stale columns/rows are removed.
 * Guarded to DEV only so live PROD responses cannot be wiped accidentally.
 */
function rebuildExistingForm() {
  if (CONFIG.ENV !== 'DEV') {
    throw new Error('rebuildExistingForm() can only be run when CONFIG.ENV is "DEV".');
  }
  if (!CONFIG.FORM_ID) {
    throw new Error('CONFIG.FORM_ID is not set.');
  }
  const form = FormApp.openById(CONFIG.FORM_ID);
  clearFormItems_(form);
  applySchemaToForm_(form, FORM_SCHEMA);
  resetDevResponseSheet_(form);
  Logger.log('Rebuilt Form ID: %s (%s)', form.getId(), form.getEditUrl());
}

/**
 * Unlinks and re-links the bound spreadsheet on DEV so the response tab
 * starts fresh with only the current form's columns.
 * @param {GoogleAppsScript.Forms.Form} form
 */
function resetDevResponseSheet_(form) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    return;
  }

  const existingIds = new Set(ss.getSheets().map((s) => s.getSheetId()));
  const oldRawSheet = ss.getSheetByName(CONFIG.RAW_SHEET_NAME);

  if (form.getDestinationId()) {
    form.removeDestination();
  }
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  SpreadsheetApp.flush();

  const newSheet = ss.getSheets().find((s) => !existingIds.has(s.getSheetId()));
  if (oldRawSheet) {
    ss.deleteSheet(oldRawSheet);
  }
  if (newSheet) {
    newSheet.setName(CONFIG.RAW_SHEET_NAME);
  }
}

/**
 * Deletes all items from a Google Form.
 * @param {GoogleAppsScript.Forms.Form} form
 */
function clearFormItems_(form) {
  const items = form.getItems();
  // Delete in reverse order to avoid index-shift issues
  for (let i = items.length - 1; i >= 0; i--) {
    form.deleteItem(items[i]);
  }
}

/**
 * Applies title, description, settings, and all items from schema to a Form.
 * @param {GoogleAppsScript.Forms.Form} form
 * @param {Object} schema
 */
function applySchemaToForm_(form, schema) {
  form.setTitle(schema.title);
  form.setDescription(schema.description || '');

  if (schema.settings) {
    if (typeof schema.settings.collectEmail === 'boolean') {
      form.setCollectEmail(schema.settings.collectEmail);
    }
    if (typeof schema.settings.allowResponseEdits === 'boolean') {
      form.setAllowResponseEdits(schema.settings.allowResponseEdits);
    }
    if (typeof schema.settings.requireLogin === 'boolean') {
      form.setRequireLogin(schema.settings.requireLogin);
    }
    if (typeof schema.settings.showProgressBar === 'boolean') {
      form.setProgressBar(schema.settings.showProgressBar);
    }
  }

  const created = [];
  const pageBreakByTitle = {};

  // Pass 1: create all items and index page breaks by title
  for (const spec of schema.items) {
    const item = addItemFromSpec_(form, spec);
    created.push({ item, spec });
    if (spec.type === 'PAGE_BREAK') {
      pageBreakByTitle[spec.title] = item.asPageBreakItem();
    }
  }

  // Pass 2: wire up any choice-based section routing now that all page breaks exist
  for (const { item, spec } of created) {
    if (!spec.choiceRoutes) {
      continue;
    }
    const typed =
      spec.type === 'MULTIPLE_CHOICE'
        ? item.asMultipleChoiceItem()
        : spec.type === 'LIST'
          ? item.asListItem()
          : null;
    if (!typed) {
      continue;
    }

    const choices = (spec.choices || []).map((value) => {
      const targetTitle = spec.choiceRoutes[value];
      if (!targetTitle) {
        return typed.createChoice(value);
      }
      const targetPage = pageBreakByTitle[targetTitle];
      if (!targetPage) {
        throw new Error(
          'Unknown choiceRoutes target "' + targetTitle + '" on question "' + spec.title + '"'
        );
      }
      return typed.createChoice(value, targetPage);
    });
    typed.setChoices(choices);
    if (spec.showOtherOption && spec.type === 'MULTIPLE_CHOICE') {
      typed.showOtherOption(true);
    }
  }
}

/**
 * Adds a single form item based on its declarative spec.
 * @param {GoogleAppsScript.Forms.Form} form
 * @param {Object} spec
 * @return {GoogleAppsScript.Forms.Item}
 */
function addItemFromSpec_(form, spec) {
  let item;

  switch (spec.type) {
    case 'TEXT': {
      item = form.addTextItem();
      if (spec.validation && spec.validation.kind === 'NUMBER') {
        const validation = FormApp.createTextValidation()
          .setHelpText(spec.validation.helpText || 'Please enter a number.')
          .requireNumber()
          .build();
        item.setValidation(validation);
      }
      break;
    }

    case 'PARAGRAPH': {
      item = form.addParagraphTextItem();
      break;
    }

    case 'MULTIPLE_CHOICE': {
      item = form.addMultipleChoiceItem();
      item.setChoiceValues(spec.choices || []);
      if (spec.showOtherOption) {
        item.showOtherOption(true);
      }
      break;
    }

    case 'CHECKBOX': {
      item = form.addCheckboxItem();
      item.setChoiceValues(spec.choices || []);
      if (spec.showOtherOption) {
        item.showOtherOption(true);
      }
      break;
    }

    case 'LIST': {
      item = form.addListItem();
      item.setChoiceValues(spec.choices || []);
      break;
    }

    case 'SCALE': {
      item = form.addScaleItem();
      item.setBounds(spec.lowerBound ?? 1, spec.upperBound ?? 5);
      if (spec.leftLabel || spec.rightLabel) {
        item.setLabels(spec.leftLabel || '', spec.rightLabel || '');
      }
      break;
    }

    case 'PAGE_BREAK': {
      item = form.addPageBreakItem();
      break;
    }

    default:
      throw new Error('Unsupported item type: ' + spec.type);
  }

  item.setTitle(spec.title);
  if (spec.helpText) {
    item.setHelpText(spec.helpText);
  }
  if (typeof spec.required === 'boolean' && typeof item.setRequired === 'function') {
    item.setRequired(spec.required);
  }
  return item;
}
