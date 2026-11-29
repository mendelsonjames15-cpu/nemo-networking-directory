/**
 * Syncs manual Google Form UI edits back to src/formSchema.gs in GitHub.
 *
 * Quota-safe design:
 * - Runs on a 15-minute time-based trigger (96 runs/day, well under the 90 min/day limit).
 * - Computes a SHA-256 hash of the generated schema and exits immediately if unchanged.
 * - Only calls the GitHub API when an actual form change is detected.
 *
 * Required Script Properties (Apps Script -> Project Settings -> Script Properties):
 * - GITHUB_TOKEN  : Fine-grained PAT with Contents (Read & Write) on the repo
 * - GITHUB_OWNER  : GitHub username or org (e.g. "jamesmendelson")
 * - GITHUB_REPO   : Repository name (e.g. "nemo-networking-directory")
 * - GITHUB_BRANCH : Optional, defaults to "main"
 * - GITHUB_PATH   : Optional, defaults to "src/formSchema.gs"
 */

const FORM_SYNC_HANDLER = 'syncFormToGitHub';
const FORM_SYNC_INTERVAL_MINUTES = 15;
const HASH_PROPERTY_KEY = 'LAST_FORM_SCHEMA_HASH';

/**
 * Extracts the current DEV Google Form and pushes src/formSchema.gs to GitHub
 * if the form has changed since the last sync.
 */
function syncFormToGitHub() {
  if (CONFIG.ENV !== 'DEV') {
    Logger.log('Skipping form sync: CONFIG.ENV is %s (DEV only).', CONFIG.ENV);
    return;
  }
  if (!CONFIG.FORM_ID) {
    throw new Error('CONFIG.FORM_ID is not set.');
  }

  const form = FormApp.openById(CONFIG.FORM_ID);
  const schema = extractFormSchema_(form);
  const content = formatSchemaFile_(schema);
  const hash = computeSha256Hex_(content);

  const props = PropertiesService.getScriptProperties();
  const lastHash = props.getProperty(HASH_PROPERTY_KEY);
  if (lastHash === hash) {
    Logger.log('No form changes detected; skipping GitHub push.');
    return;
  }

  pushFileToGitHub_(content, props);
  props.setProperty(HASH_PROPERTY_KEY, hash);
  Logger.log('Synced updated formSchema.gs to GitHub (sha256=%s).', hash);
}

/**
 * Installs a 15-minute time-based trigger for syncFormToGitHub (idempotent).
 */
function installFormSyncTrigger() {
  if (CONFIG.ENV !== 'DEV') {
    throw new Error('Auto-sync trigger can only be enabled when CONFIG.ENV is "DEV".');
  }
  removeFormSyncTriggers_(true);
  ScriptApp.newTrigger(FORM_SYNC_HANDLER)
    .timeBased()
    .everyMinutes(FORM_SYNC_INTERVAL_MINUTES)
    .create();

  SpreadsheetApp.getUi().alert(
    'Enabled Form -> GitHub auto-sync every ' + FORM_SYNC_INTERVAL_MINUTES + ' minutes.'
  );
}

/**
 * Removes all time-based triggers for syncFormToGitHub.
 */
function removeFormSyncTriggers() {
  const removed = removeFormSyncTriggers_(false);
  SpreadsheetApp.getUi().alert('Removed ' + removed + ' Form auto-sync trigger(s).');
}

/**
 * @param {boolean} silent
 * @return {number}
 */
function removeFormSyncTriggers_(silent) {
  let count = 0;
  for (const trigger of ScriptApp.getProjectTriggers()) {
    if (trigger.getHandlerFunction() === FORM_SYNC_HANDLER) {
      ScriptApp.deleteTrigger(trigger);
      count++;
    }
  }
  if (!silent) {
    Logger.log('Removed %s trigger(s) for %s.', count, FORM_SYNC_HANDLER);
  }
  return count;
}

/**
 * Reads a Google Form into the declarative FORM_SCHEMA structure.
 * @param {GoogleAppsScript.Forms.Form} form
 * @return {Object}
 */
function extractFormSchema_(form) {
  const validationByTitle = getExistingValidationsByTitle_();
  const schema = {
    title: form.getTitle(),
    description: form.getDescription(),
    settings: {
      collectEmail: form.collectsEmail(),
      allowResponseEdits: form.canEditResponse(),
      showProgressBar: form.hasProgressBar(),
      showLinkToRespondAgain: form.hasRespondAgainLink(),
      confirmationMessage: form.getConfirmationMessage(),
    },
    items: [],
  };

  for (const item of form.getItems()) {
    schema.items.push(extractItemSpec_(item, validationByTitle));
  }
  return schema;
}

/**
 * Indexes any TEXT validation specs in the current FORM_SCHEMA by title
 * since FormApp.TextItem does not expose a getValidation() reader.
 * @return {Object<string, Object>}
 */
function getExistingValidationsByTitle_() {
  const map = {};
  if (typeof FORM_SCHEMA === 'undefined' || !Array.isArray(FORM_SCHEMA.items)) {
    return map;
  }
  for (const item of FORM_SCHEMA.items) {
    if (item.type === 'TEXT' && item.validation && item.title) {
      map[item.title] = item.validation;
    }
  }
  return map;
}

/**
 * Converts a single FormApp Item into a FORM_SCHEMA item spec.
 * @param {GoogleAppsScript.Forms.Item} item
 * @param {Object<string, Object>} validationByTitle
 * @return {Object}
 */
function extractItemSpec_(item, validationByTitle) {
  const spec = {
    type: '',
    title: item.getTitle(),
  };

  const helpText = item.getHelpText();
  if (helpText) {
    spec.helpText = helpText;
  }

  switch (item.getType()) {
    case FormApp.ItemType.TEXT: {
      const typed = item.asTextItem();
      spec.type = 'TEXT';
      spec.required = typed.isRequired();
      if (validationByTitle && validationByTitle[spec.title]) {
        spec.validation = validationByTitle[spec.title];
      }
      break;
    }
    case FormApp.ItemType.PARAGRAPH_TEXT: {
      const typed = item.asParagraphTextItem();
      spec.type = 'PARAGRAPH';
      spec.required = typed.isRequired();
      break;
    }
    case FormApp.ItemType.MULTIPLE_CHOICE: {
      const typed = item.asMultipleChoiceItem();
      spec.type = 'MULTIPLE_CHOICE';
      spec.required = typed.isRequired();
      if (typed.hasOtherOption()) {
        spec.showOtherOption = true;
      }
      const mcChoices = typed.getChoices();
      spec.choices = mcChoices.map((c) => c.getValue());
      const mcRoutes = extractChoiceRoutes_(mcChoices);
      if (mcRoutes) {
        spec.choiceRoutes = mcRoutes;
      }
      break;
    }
    case FormApp.ItemType.CHECKBOX: {
      const typed = item.asCheckboxItem();
      spec.type = 'CHECKBOX';
      spec.required = typed.isRequired();
      if (typed.hasOtherOption()) {
        spec.showOtherOption = true;
      }
      spec.choices = typed.getChoices().map((c) => c.getValue());
      break;
    }
    case FormApp.ItemType.LIST: {
      const typed = item.asListItem();
      spec.type = 'LIST';
      spec.required = typed.isRequired();
      const listChoices = typed.getChoices();
      spec.choices = listChoices.map((c) => c.getValue());
      const listRoutes = extractChoiceRoutes_(listChoices);
      if (listRoutes) {
        spec.choiceRoutes = listRoutes;
      }
      break;
    }
    case FormApp.ItemType.SCALE: {
      const typed = item.asScaleItem();
      spec.type = 'SCALE';
      spec.required = typed.isRequired();
      spec.lowerBound = typed.getLowerBound();
      spec.upperBound = typed.getUpperBound();
      if (typed.getLeftLabel()) {
        spec.leftLabel = typed.getLeftLabel();
      }
      if (typed.getRightLabel()) {
        spec.rightLabel = typed.getRightLabel();
      }
      break;
    }
    case FormApp.ItemType.PAGE_BREAK: {
      spec.type = 'PAGE_BREAK';
      break;
    }
    default:
      throw new Error('Unsupported FormApp.ItemType: ' + item.getType());
  }

  return spec;
}

/**
 * Extracts choice -> target page title routes when a choice jumps to a specific section.
 * @param {Array<GoogleAppsScript.Forms.Choice>} choices
 * @return {?Object<string, string>}
 */
function extractChoiceRoutes_(choices) {
  const routes = {};
  for (const choice of choices) {
    if (
      choice.getPageNavigationType() === FormApp.PageNavigationType.GO_TO_PAGE &&
      choice.getGotoPage()
    ) {
      routes[choice.getValue()] = choice.getGotoPage().getTitle();
    }
  }
  return Object.keys(routes).length > 0 ? routes : null;
}

/**
 * Formats the extracted schema as src/formSchema.gs source code.
 * @param {Object} schema
 * @return {string}
 */
function formatSchemaFile_(schema) {
  return [
    '/**',
    ' * Declarative schema for the NEMO Networking Directory Input Form.',
    ' * Auto-synced from the DEV Google Form by formSync.gs.',
    ' */',
    'const FORM_SCHEMA = ' + JSON.stringify(schema, null, 2) + ';',
    '',
  ].join('\n');
}

/**
 * Computes a lowercase hex SHA-256 digest of a UTF-8 string.
 * @param {string} text
 * @return {string}
 */
function computeSha256Hex_(text) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    text,
    Utilities.Charset.UTF_8
  );
  return bytes
    .map((b) => ('0' + ((b + 256) % 256).toString(16)).slice(-2))
    .join('');
}

/**
 * Commits the updated formSchema.gs file to GitHub via the Contents API.
 * @param {string} content
 * @param {GoogleAppsScript.Properties.Properties} props
 */
function pushFileToGitHub_(content, props) {
  const token = props.getProperty('GITHUB_TOKEN');
  const owner = props.getProperty('GITHUB_OWNER');
  const repo = props.getProperty('GITHUB_REPO');
  const branch = props.getProperty('GITHUB_BRANCH') || 'main';
  const filePath = props.getProperty('GITHUB_PATH') || 'src/formSchema.gs';

  if (!token || !owner || !repo) {
    throw new Error(
      'Missing GitHub Script Properties. Set GITHUB_TOKEN, GITHUB_OWNER, and GITHUB_REPO in Project Settings.'
    );
  }

  const apiUrl =
    'https://api.github.com/repos/' +
    encodeURIComponent(owner) +
    '/' +
    encodeURIComponent(repo) +
    '/contents/' +
    filePath;

  const headers = {
    Authorization: 'Bearer ' + token,
    Accept: 'application/vnd.github+json',
    'X-GitHub-Api-Version': '2022-11-28',
  };

  let existingSha = null;
  const getResp = UrlFetchApp.fetch(apiUrl + '?ref=' + encodeURIComponent(branch), {
    method: 'get',
    headers: headers,
    muteHttpExceptions: true,
  });

  if (getResp.getResponseCode() === 200) {
    existingSha = JSON.parse(getResp.getContentText()).sha;
  } else if (getResp.getResponseCode() !== 404) {
    throw new Error(
      'GitHub GET failed (' + getResp.getResponseCode() + '): ' + getResp.getContentText()
    );
  }

  const payload = {
    message: 'chore: sync formSchema.gs from DEV Google Form',
    content: Utilities.base64Encode(content, Utilities.Charset.UTF_8),
    branch: branch,
  };
  if (existingSha) {
    payload.sha = existingSha;
  }

  const putResp = UrlFetchApp.fetch(apiUrl, {
    method: 'put',
    contentType: 'application/json',
    headers: headers,
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });

  const code = putResp.getResponseCode();
  if (code !== 200 && code !== 201) {
    throw new Error('GitHub PUT failed (' + code + '): ' + putResp.getContentText());
  }
}
