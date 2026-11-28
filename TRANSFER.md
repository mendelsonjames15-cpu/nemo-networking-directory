# Project Transfer & Handoff Guide

Use this checklist when transferring the **NEMO Networking Directory** from a personal account (or `[DEV]`) to the official club GitHub and Google accounts (or `[PROD]`).

---

## 1. Transfer the GitHub Repository

1. Open the repository on GitHub and go to **Settings → General**.
2. Scroll down to the **Danger Zone** and click **Transfer**.
3. Enter the club's GitHub username or organization name and confirm.
   * If transferring to another personal account, the club account must accept the transfer via email/notification.
   * All commits, branches, issues, and Pull Requests are preserved automatically.
4. Update your local clone's remote URL:
   ```bash
   git remote set-url origin https://github.com/CLUB_USERNAME/nemo-networking-directory.git
   ```

---

## 2. Rotate the GitHub Token & Update Apps Script Properties

If the `[DEV]` Form → GitHub auto-sync (`src/formSync.gs`) was enabled:

1. **Revoke the old personal token** in your personal GitHub **Settings → Developer settings → Personal access tokens**.
2. **Create a new fine-grained token** on the club GitHub account scoped **only** to this repository with **Contents: Read and write**.
3. Open the Google Sheet → **Extensions → Apps Script → Project Settings → Script Properties** and update:
   * `GITHUB_TOKEN`: the new club token
   * `GITHUB_OWNER`: the club GitHub username or org
   * `GITHUB_REPO`: repository name (if renamed)
   * `GITHUB_BRANCH`: branch name (default `main`)

*(Note: For `[PROD]`, you will typically disable the Form auto-sync trigger via **NEMO Directory → [DEV] Disable Form Auto-Sync** once the form is finalized.)*

---

## 3. Transfer Google Drive Ownership (Form, Sheet, Docs)

To prevent files from breaking when officers graduate, store everything in a **Google Shared Drive** or the **official club Google account**:

1. Move or share with **Editor / Owner** permissions:
   * Input Google Form
   * Linked Google Sheet (with the bound Apps Script)
   * Template Google Doc
   * Output Google Drive Folder (for generated directories)
2. If moving to a new `[PROD]` Sheet and Form:
   * Open the `[PROD]` Sheet → **Extensions → Apps Script → Project Settings** and copy its **Script ID**.
   * Update your local `.clasp.json` with the new Script ID (do **not** commit `.clasp.json`).

---

## 4. Update `src/config.gs` for `[PROD]`

Before pushing to `[PROD]`, update [src/config.gs](src/config.gs):

* `ENV`: change `'DEV'` → `'PROD'`
  *(This disables `[DEV]`-only destructive actions like `rebuildExistingForm()` and `resetDevResponseSheet_()`.)*
* `FORM_ID`: set to your `[PROD]` Google Form ID
* `TEMPLATE_DOC_ID`: set to your `[PROD]` Template Google Doc ID
* `OUTPUT_FOLDER_ID`: set to your `[PROD]` Output Drive Folder ID

Then push the updated code:
```bash
npm run push
```

---

## 5. Post-Transfer Verification Checklist

- [ ] Open the `[PROD]` Google Sheet and refresh; confirm the **NEMO Directory** menu appears.
- [ ] Run a menu item once from the club Google account to complete the one-time Apps Script authorization prompt.
- [ ] Submit a test entry on the `[PROD]` Form and confirm it lands in `Form Responses 1`.
- [ ] Run **NEMO Directory → Sync Approved Sheet** and **Generate Directory Doc** to verify end-to-end generation.
- [ ] Confirm sharing permissions on the generated Google Doc (e.g., view-only for `@u.northwestern.edu`).
