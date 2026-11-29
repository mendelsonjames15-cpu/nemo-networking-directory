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

  try {
    const existingIds = new Set(ss.getSheets().map((s) => s.getSheetId()));
    const oldRawSheet =
      ss.getSheetByName(CONFIG.RAW_SHEET_NAME) ||
      ss.getSheetByName('Form Responses 1') ||
      ss.getSheetByName('Raw_Responses');

    try {
      if (form.getDestinationId()) {
        form.removeDestination();
      }
    } catch (e) {
      // Form has no destination linked yet; safe to ignore
    }

    form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    SpreadsheetApp.flush();

    const newSheet = ss.getSheets().find((s) => !existingIds.has(s.getSheetId()));
    if (oldRawSheet) {
      ss.deleteSheet(oldRawSheet);
    }
    if (newSheet) {
      newSheet.setName(CONFIG.RAW_SHEET_NAME);
      protectRawSheet_(newSheet);
    }
  } catch (err) {
    throw new Error('Failed in resetDevResponseSheet_: ' + err.message);
  }
}

/**
 * Adds a whole-sheet edit warning to the raw responses tab (idempotent).
 * Google Forms can still append submissions while warning humans before manual edits.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function protectRawSheet_(sheet) {
  const existing = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
  const protection = existing.length > 0 ? existing[0] : sheet.protect();
  protection
    .setDescription(
      'Raw Google Form responses — do not edit manually. Edit "' +
        CONFIG.APPROVED_SHEET_NAME +
        '" instead.'
    )
    .setWarningOnly(true);
}

/**
 * Deletes all items from a Google Form.
 * Deletes non-page-break items first to avoid dangling navigation references.
 * @param {GoogleAppsScript.Forms.Form} form
 */
function clearFormItems_(form) {
  const items = form.getItems();
  const nonBreaks = [];
  const breaks = [];
  for (const item of items) {
    if (item.getType() === FormApp.ItemType.PAGE_BREAK) {
      breaks.push(item);
    } else {
      nonBreaks.push(item);
    }
  }

  for (let i = nonBreaks.length - 1; i >= 0; i--) {
    try {
      form.deleteItem(nonBreaks[i]);
    } catch (err) {
      throw new Error('Failed deleting item "' + nonBreaks[i].getTitle() + '": ' + err.message);
    }
  }
  for (let i = breaks.length - 1; i >= 0; i--) {
    try {
      form.deleteItem(breaks[i]);
    } catch (err) {
      throw new Error('Failed deleting section "' + breaks[i].getTitle() + '": ' + err.message);
    }
  }
}

/**
 * Applies title, description, settings, and all items from schema to a Form.
 * @param {GoogleAppsScript.Forms.Form} form
 * @param {Object} schema
 */
function applySchemaToForm_(form, schema) {
  try {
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
      if (typeof schema.settings.showLinkToRespondAgain === 'boolean') {
        form.setShowLinkToRespondAgain(schema.settings.showLinkToRespondAgain);
      }
      if (typeof schema.settings.confirmationMessage === 'string') {
        form.setConfirmationMessage(schema.settings.confirmationMessage);
      }
    }
  } catch (err) {
    throw new Error('Failed updating form metadata/settings: ' + err.message);
  }

  const created = [];

  // Pass 1: create all items
  for (let i = 0; i < schema.items.length; i++) {
    const spec = schema.items[i];
    try {
      const item = addItemFromSpec_(form, spec);
      created.push({ item, spec });
    } catch (err) {
      throw new Error(
        'Failed adding item #' + i + ' ("' + spec.title + '", ' + spec.type + '): ' + err.message
      );
    }
  }

  // Index fresh PageBreakItem handles from the form before wiring choiceRoutes
  const pageBreakByTitle = {};
  for (const pbItem of form.getItems(FormApp.ItemType.PAGE_BREAK)) {
    pageBreakByTitle[pbItem.getTitle()] = pbItem.asPageBreakItem();
  }

  // Pass 2: wire up any choice-based section routing now that all page breaks exist
  for (const { item, spec } of created) {
    if (!spec.choiceRoutes) {
      continue;
    }
    if (spec.type !== 'MULTIPLE_CHOICE' && spec.type !== 'LIST') {
      continue;
    }

    try {
      const freshItem = form.getItemById(item.getId());
      const typed =
        spec.type === 'MULTIPLE_CHOICE'
          ? freshItem.asMultipleChoiceItem()
          : freshItem.asListItem();

      const choices = (spec.choices || []).map((value) => {
        const targetTitle = spec.choiceRoutes[value];
        if (!targetTitle) {
          return typed.createChoice(value, FormApp.PageNavigationType.CONTINUE);
        }
        const targetPage = pageBreakByTitle[targetTitle];
        if (!targetPage) {
          throw new Error('Unknown choiceRoutes target "' + targetTitle + '"');
        }
        return typed.createChoice(value, targetPage);
      });
      typed.setChoices(choices);
      if (spec.showOtherOption && spec.type === 'MULTIPLE_CHOICE') {
        typed.showOtherOption(true);
      }
    } catch (err) {
      throw new Error('Failed setting choiceRoutes on "' + spec.title + '": ' + err.message);
    }
  }

  // Apply progress bar after sections exist
  if (schema.settings && typeof schema.settings.showProgressBar === 'boolean') {
    try {
      form.setProgressBar(schema.settings.showProgressBar);
    } catch (err) {
      throw new Error('Failed setting progress bar: ' + err.message);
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
