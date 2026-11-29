# NEMO EMS Networking Directory

Automated Google Workspace pipeline for the Northwestern University **NEMO** EMS club: members submit EMS and medical volunteering experiences through a **Google Form**, **NEMO Exec members** review and approve entries inside a **Google Sheet**, and one click updates a permanent, shareable **Pageless Google Doc** directory (complete with overall averages, company comparison tables, and individual experience cards).

---

## How the System Works (Plain English)

```
[Google Form]  ──(saves raw answers)──▶  ["Raw Responses" tab]  ──(auto/manual sync)──▶  ["Directory_Data" tab]  ──(Generate Doc)──▶  [Pageless Google Doc]
```

1. **Collection (`Google Form`):** Members fill out the Form (including automatic skips so anonymous responders skip contact info, volunteers skip pay questions, and out-of-state EMTs select their licensed states).
2. **Raw Backup (`Raw Responses` tab):** Google Forms writes every raw response here automatically. **Exec members should never edit this tab manually.**
3. **Exec Review (`Directory_Data` tab):** New responses sync automatically (if auto-sync is on) or when an exec member clicks **NEMO Directory → Sync Approved Sheet**. Each row starts as **`Pending Review`**, has anonymous identifying info masked automatically, and waits for an exec member to switch its dropdown to **`Approved`** or **`Excluded`**.
4. **Live Directory (`Google Doc`):** Clicking **NEMO Directory → Generate Directory Doc** rewrites your single permanent Pageless Google Doc in place—so the `@u.northwestern.edu` shareable link **never changes** when new submissions are approved.

---

## Part 1: Day-to-Day Exec Member Guide (No Coding Required)

You do **not** need Terminal, GitHub, or coding tools to run the directory week-to-week—everything happens inside the Google Sheet's **`NEMO Directory`** top menu.

### Weekly Review & Publish Workflow
1. **Check for new submissions:** Open the Google Sheet and go to the **`Directory_Data`** tab.
   * If **Auto-Sync on Form Submit** is enabled, new responses appear within seconds of submission.
   * If a response is missing (or you want to force a refresh), click **NEMO Directory → Sync Approved Sheet** in the top toolbar.
2. **Review `Pending Review` rows (yellow):**
   * Read through each yellow row in **`Directory_Data`**.
   * **Fix typos safely:** If a student made an obvious typo (e.g., `"medex"` instead of `"MedEx"` or minor grammar fixes), you can edit the cell directly in `Directory_Data`. Future syncs **preserve your edits** unless that student resubmits or edits their original Google Form response.
   * **Add internal notes:** Column B (**`Officer Notes`**) is private for exec members—nothing written there is ever added to the Google Doc.
3. **Set `Review Status` (Column A dropdown):**
   * **`Approved` (Green):** Ready to publish—will be included the next time you generate the Google Doc.
   * **`Pending Review` (Yellow):** Default for new or user-edited responses—held back until reviewed.
   * **`Excluded` (Red):** Spam, off-topic, duplicate, or withdrawn entries—hidden from the Google Doc without deleting the raw Form record.
4. **Publish the updated Google Doc:**
   * Click **NEMO Directory → Generate Directory Doc**.
   * A popup confirms how many approved entries and organizations were included and displays the Google Doc link. Your shared `@u.northwestern.edu` Google Doc is now live with the latest entries!

### How Privacy, Duplicates & Multiple Experiences Work
* **Anonymous submissions:** If a student chooses *"No - prefer to keep my submission informational only and remain anonymous"*, the sync script automatically clears their `Email Address` and `Preferred Contact Information / Blurb`, sets `Preferred Name` to **`Anonymous NEMO Member`**, and hashes the hidden `Entry Key` (Column D) with SHA-256 so personal emails cannot leak even inside the Spreadsheet.
* **Multiple jobs per student:** Students are encouraged on the confirmation page to submit the Form once per experience. Submissions are matched by **`Email + Employer + Role`**:
  * Submitting two *different* jobs (e.g., *MedEx Ambulance* and *Northwestern Medicine*) creates **two separate cards** in the directory.
  * Submitting twice for the *same* company and role supersedes the older draft with the newer one and resets `Review Status` to `Pending Review`.

### Every `NEMO Directory` Menu Button Explained

| Menu Button | Who Uses It | What It Does | Safe on `[PROD]`? |
| :--- | :--- | :--- | :--- |
| **Sync Approved Sheet** | Exec Members | Pulls new/edited rows from `Raw Responses` into `Directory_Data`, masks anonymous PII, and deduplicates without overwriting existing approvals or exec typo fixes. | **Yes** (backup sync) |
| **Enable Auto-Sync on Form Submit** | Exec Members | Runs `Sync Approved Sheet` automatically every time someone submits the Google Form. | **Yes** (run once on setup) |
| **Disable Auto-Sync on Form Submit** | Exec Members | Turns off automatic syncing on Form submit (manual **Sync Approved Sheet** still works). | **Yes** |
| **Generate Directory Doc** | Exec Members | Reads only **`Approved`** rows from `Directory_Data`, calculates overall and per-company averages/ranges, and updates the Pageless Google Doc (`CONFIG.OUTPUT_DOC_ID`) in place. | **Yes** |
| **Refresh Start Here Guide** | Anyone | Rebuilds the `Start Here` tab in the Sheet to match the latest scripts. | **Yes** |
| **Refresh SOS Recovery Guide** | Anyone | Rebuilds the `SOS Recovery` emergency troubleshooting tab in the Sheet. | **Yes** |
| **[DEV] Rebuild Form from Schema** | Code Maintainers | **Destructive on `[DEV]`:** Deletes all Form questions, recreates them from `src/formSchema.gs`, and resets `Raw Responses`. | **Blocked on `[PROD]`** |
| **[DEV] Seed Sample Responses (On)** | Code Maintainers | Inserts 9 sample test entries (8 unique across 6 orgs) into `Raw Responses` and syncs `Directory_Data` for testing. | **Blocked on `[PROD]`** |
| **[DEV] Clear Sample Responses (Off)** | Code Maintainers | Removes **only** seeded sample rows while preserving real/manual submissions. | **Blocked on `[PROD]`** |
| **[DEV] Sync Form UI -> GitHub Schema** | Form Editors | Reads the live `[DEV]` Google Form and commits `src/formSchema.gs` to GitHub. | **Blocked on `[PROD]`** |
| **[DEV] Enable / Disable 15m Form Auto-Sync** | Code Maintainers | Turns on/off a 15-minute background timer that syncs `[DEV]` Form UI edits to GitHub. | **Blocked on `[PROD]`** |

### Safely Editing Questions on a Live `[PROD]` Form
Once `[PROD]` is live and collecting real student submissions:
* **NEVER** run `[DEV] Rebuild Form from Schema` or switch `ENV` back to `'DEV'` on `[PROD]`. Rebuilding recreates questions with new internal IDs, creating duplicate columns in `Raw Responses` and wiping test rows.
* **Safe to do directly in the Google Forms editor UI:**
  * Add or edit answer choices on existing Multiple Choice, Checkbox, or Dropdown questions.
  * Edit help text / example formatting underneath any question.
  * Fix typos in the middle/end of a question title.
  * Add a brand-new question (it appends cleanly as a new column on the right; update `src/docBuilder.gs` if you want that new field rendered in the Google Doc).
* **Avoid deleting and re-creating questions:** Deleting a question in Google Forms and creating a replacement leaves the old answers stranded in an old column and creates a split column for new answers. If a question title's *beginning* must change or split, add the new and old prefixes as fallbacks in `resolveColumnIndices_()` ([src/data.gs](src/data.gs)) and `normalizeEntryForDoc_()` ([src/docBuilder.gs](src/docBuilder.gs))—for example, `pick(['New Question Prefix', 'Old Question Prefix'])`.
* **Keep `src/formSchema.gs` up to date:** Whenever you tweak the live `[PROD]` Form UI, mirror the change in `src/formSchema.gs` on GitHub so next year's form starts from the latest version.

---

## Part 2: Project Structure & Configuration Reference

### File Map

```
.
├── .clasp.json.example       # Template linking local folder to Apps Script (copy to .clasp.json)
├── .gitignore                # Excludes .clasp.json (your local Script ID) and node_modules/
├── package.json              # Convenience commands (npm run push, pull, open, logs)
├── package-lock.json         # Exact @google/clasp version lockfile for all maintainers
├── README.md                 # This handbook (exec workflow, architecture, and local setup)
├── TRANSFER.md               # Step-by-step [DEV] -> [PROD] launch & annual handoff checklist
└── src/
    ├── appsscript.json       # Apps Script manifest (V8 runtime, America/Chicago, Docs API v1)
    ├── config.gs             # Environment toggle (DEV/PROD), Form ID, Doc ID, and Sheet tab names
    ├── main.gs               # Builds the "NEMO Directory" menu and guide tabs on Sheet open
    ├── formSchema.gs         # Blueprint of all Form sections, questions, skips, and validation
    ├── formBuilder.gs        # Rebuilds [DEV] Form (and resets Raw Responses) or creates new Form
    ├── formSync.gs           # Pushes manual [DEV] Form UI edits to src/formSchema.gs on GitHub
    ├── data.gs               # Syncs Raw Responses -> Directory_Data, masks PII, deduplicates, filters
    ├── docBuilder.gs         # Generates the Pageless Google Doc (KPI strips, averages, member cards)
    ├── guideSheet.gs         # Creates and refreshes the in-Sheet "Start Here" tab
    ├── sosSheet.gs           # Creates and refreshes the in-Sheet "SOS Recovery" tab
    └── testSeed.gs           # [DEV]-only toggleable sample submissions for testing Doc layout
```

### Configuration (`src/config.gs`)

| Setting | What It Controls | `[DEV]` vs `[PROD]` Notes |
| :--- | :--- | :--- |
| `ENV` | `'DEV'` or `'PROD'` | **Must be `'PROD'`** on the live Sheet. Hard-blocks destructive resets, seeders, and GitHub auto-sync. |
| `FORM_ID` | ID from the Form's `/d/<ID>/edit` URL | `[DEV]` Form ID vs. `[PROD]` Form ID. |
| `OUTPUT_DOC_ID` | ID from the target Google Doc's `/d/<ID>/edit` URL | Must be an existing Google Doc owned/editable by the club account. Updated in place. |
| `RAW_SHEET_NAME` | Name of the Form-linked response tab | Currently `'Raw Responses'`. *(Google Forms defaults new links to `'Form Responses 1'`—rename the tab or match this setting.)* |
| `APPROVED_SHEET_NAME` | Name of the exec review tab | `'Directory_Data'` |
| `GUIDE_SHEET_NAME` / `SOS_SHEET_NAME` | Names of the in-Sheet documentation tabs | `'Start Here'` and `'SOS Recovery'` |

### Apps Script **Script Properties** (Only Needed for `[DEV]` Form → GitHub Sync)
Secrets are **never** stored in code or GitHub. They live only inside **Google Sheet → Extensions → Apps Script → Project Settings → Script Properties**:

| Property | Required For | Value |
| :--- | :--- | :--- |
| `GITHUB_TOKEN` | `[DEV]` Form → GitHub Sync | Fine-grained GitHub Personal Access Token scoped **only** to this repo (`Contents: Read and write`). |
| `GITHUB_OWNER` | `[DEV]` Form → GitHub Sync | GitHub username or organization owning the repo. |
| `GITHUB_REPO` | `[DEV]` Form → GitHub Sync | Repository name (e.g., `nemo-networking-directory`). |
| `GITHUB_BRANCH` | Optional | Target branch (defaults to `main`). |
| `GITHUB_PATH` | Optional | Target file path (defaults to `src/formSchema.gs`). |
| `LAST_FORM_SCHEMA_HASH` | Auto-managed | SHA-256 hash stored automatically by `formSync.gs` to skip empty syncs. |

---

## Part 3: Step-by-Step Laptop Setup (For Code Maintainers)

If you have never used Terminal, Git, or `clasp` before, follow these exact steps on a Mac:

### Step 1: Install One-Time Developer Tools
Open the **Terminal** app (or VS Code's integrated terminal) and run:

1. **Install Git** (if prompted by macOS, click **Install** in the popup):
   ```bash
   xcode-select --install
   ```
2. **Install Homebrew** (if `brew --version` says command not found, see [brew.sh](https://brew.sh)):
   ```bash
   /bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
   ```
3. **Install Node.js** (gives you `node` and `npm`):
   ```bash
   brew install node
   ```

### Step 2: Download the Project & Link Apps Script (`clasp`)
1. **Clone the repository** from GitHub and enter the folder:
   ```bash
   git clone https://github.com/YOUR_GITHUB_ORG_OR_USER/nemo-networking-directory.git
   cd nemo-networking-directory
   ```
2. **Install project dependencies** (`@google/clasp`):
   ```bash
   npm install
   ```
3. **Enable the Google Apps Script API:**
   Visit [script.google.com/home/usersettings](https://script.google.com/home/usersettings) while signed into the Google account with Editor access to the Sheet and toggle **Google Apps Script API** to **On**.
4. **Log in to `clasp`:**
   ```bash
   npx clasp login
   ```
   A browser tab opens—sign in and grant permissions.
5. **Create your local `.clasp.json`:**
   * Copy `.clasp.json.example` to `.clasp.json`.
   * Open your `[DEV]` Google Sheet → **Extensions → Apps Script → Project Settings** (gear icon) and copy the **Script ID**.
   * Paste that ID into `.clasp.json` (`.clasp.json` is gitignored so your personal/DEV ID stays local).
6. **Test pushing code:**
   ```bash
   npm run push
   ```
   Refresh the Google Sheet tab in your browser to see updated scripts and menu items.

### Step 3: Safe Daily Coding Workflow
**Golden rule:** `npm run push` is for testing on `[DEV]`; `git push` is for saving working code to GitHub.

1. Before editing code, always pull the latest changes from GitHub (especially if `[DEV]` Form Auto-Sync made a commit):
   ```bash
   git pull
   ```
2. Make edits inside `src/`, then upload to `[DEV]` Apps Script and test in the `[DEV]` Sheet:
   ```bash
   npm run push
   ```
3. Once your changes work cleanly in `[DEV]`, commit and push to GitHub:
   ```bash
   git add -A
   git commit -m "Describe your change"
   git push
   ```
   *(If `git push` warns that GitHub has a newer commit from `formSync.gs`, run `git pull --rebase` and then `git push`.)*

### Quick Troubleshooting
* **`clasp push` fails with `Cannot read properties of undefined (reading 'access_token')`:** Reset your local login cache and re-authenticate:
  ```bash
  rm -f ~/.clasprc.json && npx clasp login && npm run push
  ```
* **`Docs is not defined` when generating the Doc:** Make sure `src/appsscript.json` (which enables `"docs"` v1) was pushed via `npm run push`, then re-run **Generate Directory Doc** to accept the Google Docs API permission prompt.
* **Anything else broke?** Check the **`SOS Recovery`** tab inside the Google Sheet or follow [TRANSFER.md](TRANSFER.md).
