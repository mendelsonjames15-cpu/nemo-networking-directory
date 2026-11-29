# Project Transfer, `[PROD]` Launch & Handoff Guide

Use this step-by-step checklist when:
1. Launching **`[PROD]`** (the live club directory) from a verified **`[DEV]`** setup, **or**
2. Handing off ownership from graduating **NEMO Exec members** to the incoming exec board / shared club Google account.

*(If you are brand new to Terminal, Git, or `clasp`, read **Part 3** of [README.md](README.md) first.)*

---

## 1. Transfer or Share the GitHub Repository

1. Open the repository on GitHub and go to **Settings → General**.
   * **To transfer ownership to a club GitHub account/org:** Scroll to **Danger Zone → Transfer**, enter the club's GitHub username or organization name, and accept the confirmation email on the club account.
   * **To add incoming exec members without transferring:** Go to **Settings → Collaborators** and invite them with **Write** (or **Admin**) access.
2. If the repository URL changed after a transfer, update any existing local clone:
   ```bash
   git remote set-url origin https://github.com/CLUB_USERNAME/nemo-networking-directory.git
   ```
3. Incoming exec members clone the repo and run `npm install` on their laptop (see [README.md](README.md#part-3-step-by-step-laptop-setup-for-code-maintainers)).

---

## 2. Rotate the GitHub Token & Script Properties (`[DEV]` Auto-Sync Only)

If `[DEV]` Form → GitHub auto-sync (`src/formSync.gs`) is enabled, rotate the token so it isn't tied to a graduated member's personal GitHub account:

1. **Revoke the old personal token:** On the previous maintainer's GitHub account, go to **Settings → Developer settings → Personal access tokens** and delete the old token.
2. **Create a new fine-grained token** on the club/new maintainer's GitHub account scoped **only** to this repository with permission **Contents: Read and write**.
3. Open the `[DEV]` Google Sheet → **Extensions → Apps Script → Project Settings → Script Properties** and update:
   * `GITHUB_TOKEN`: the new fine-grained token
   * `GITHUB_OWNER`: the GitHub username or org owning the repo
   * `GITHUB_REPO`: repository name (if renamed)
   * `GITHUB_BRANCH`: branch name (default `main`)
   * `GITHUB_PATH`: `src/formSchema.gs`

> **Never** paste `GITHUB_TOKEN` into `src/config.gs` or commit it to GitHub—keep it strictly inside Apps Script **Script Properties**. For `[PROD]`, leave Form → GitHub auto-sync **disabled**.

---

## 3. Set Up Shared Google Drive Ownership (Club Account / Shared Drive)

To guarantee nothing breaks when exec members graduate, create and store all `[PROD]` files inside your **shared club Google account** (or a **Google Shared Drive**):

1. **Create the `[PROD]` Target Google Doc:**
   * Create a blank Google Doc (e.g., `NEMO EMS Networking Directory`).
   * Keep sharing restricted to exec members during your dry run; switch to **Northwestern University (`@u.northwestern.edu`) — Viewer** right before announcing to the club.
   * Copy its **Document ID** (the string between `/d/` and `/edit` in the URL).
2. **Create the `[PROD]` Google Form:**
   * Make a copy of your finalized `[DEV]` Google Form inside the club account/Shared Drive (or run `createNewFormFromSchema()` once from Apps Script).
   * Open the `[PROD]` Form's **Settings** tab in the browser and verify:
     * **Responses → Collect email addresses:** **Verified** (or Responder input)
     * **Responses → Restrict to users in Northwestern University:** **ON** *(ensures only `@u.northwestern.edu` students can submit)*
     * **Responses → Allow response editing:** **ON**
   * Copy its **Form ID** (from `/d/<FORM_ID>/edit`).
   * *(Optional)* Paste your `[PROD]` Google Doc link into the Form description if you want members to preview the live directory.
3. **Create & Link the `[PROD]` Google Sheet:**
   * Open the `[PROD]` Form → **Responses** tab → **Link to Sheets → Create a new spreadsheet** (e.g., `[PROD] NEMO Networking Directory Database`).
   * **Important tab-name check:** Google Forms names the newly linked tab `Form Responses 1`. Either **rename that tab to `Raw Responses`** (recommended—matches `CONFIG.RAW_SHEET_NAME` and the in-Sheet guides) or update `RAW_SHEET_NAME` in `src/config.gs`.
   * Open the `[PROD]` Sheet → **Extensions → Apps Script → Project Settings** (gear icon) and copy the **`[PROD]` Sheet's Script ID**.

---

## 4. Deploy Code to `[PROD]` Safely

> **Critical Safety Rule:** Never leave `ENV: 'DEV'` pointed at `[PROD]`—`ENV: 'PROD'` hard-blocks destructive form rebuilds, response wipes, and sample data seeding.

1. Temporarily point your local `.clasp.json` to the **`[PROD]` Sheet's Script ID** (remember `.clasp.json` is gitignored).
2. Update `src/config.gs` with your `[PROD]` settings:
   * `ENV`: `'PROD'`
   * `FORM_ID`: your `[PROD]` Google Form ID
   * `OUTPUT_DOC_ID`: your `[PROD]` Google Doc ID
   * `RAW_SHEET_NAME`: `'Raw Responses'` (matching the Sheet tab you linked in Step 3)
3. Push the manifest (`src/appsscript.json` with `Docs` v1) and all `.gs` files to `[PROD]`:
   ```bash
   npm run push
   ```
4. **Immediately restore your local working copy back to `[DEV]`** (change `.clasp.json` back to the `[DEV]` Script ID and `src/config.gs` back to `[DEV]` IDs—or maintain `[PROD]` config on a dedicated `prod` Git branch) so future `[DEV]` pushes cannot accidentally overwrite `[PROD]`.

---

## 5. `[PROD]` Initialization & Exec Dry-Run Checklist

Run these steps directly inside the **`[PROD]` Google Sheet** while signed into the shared club Google account:

- [ ] Refresh the `[PROD]` Google Sheet and confirm the **`NEMO Directory`** menu appears in the top toolbar.
- [ ] Click **NEMO Directory → Refresh Start Here Guide** and **Refresh SOS Recovery Guide** (accept the one-time Sheets authorization prompt).
- [ ] Click **NEMO Directory → Enable Auto-Sync on Form Submit** (enables live syncing to `Directory_Data` whenever a member submits the Form).
- [ ] Confirm **Form → GitHub Auto-Sync is NOT enabled** on `[PROD]` (and all `[DEV]`-only buttons throw a safe `"DEV only"` error if clicked).
- [ ] Submit **2–3 exec test responses** on the `[PROD]` Form (covering Paid, Volunteer, Anonymous, and Out-of-State branches) and verify they automatically appear in `Directory_Data` as **`Pending Review`** (with anonymous contact info masked).
- [ ] Switch those test rows to **`Approved`** in Column A (`Review Status`) and click **NEMO Directory → Generate Directory Doc** (accept the one-time **Google Docs API** authorization prompt).
- [ ] Open the `[PROD]` Google Doc and verify **Pageless mode** is active, averages/ranges look accurate, and cards render cleanly.
- [ ] Remove throwaway dry-run entries from both the Google Form (**Responses → Delete individual response**) and `Raw Responses`, then click **NEMO Directory → Sync Approved Sheet** (or leave real exec-member examples in place to seed the directory!).
- [ ] Set the `[PROD]` Google Doc sharing to **Northwestern University (`@u.northwestern.edu`) — Viewer**, and send the `[PROD]` Form link out!

---

## 6. Annual Exec Board Graduation Handoff (Quick Checklist)

When a new exec board takes over at the end of the school year:

- [ ] Confirm incoming exec members can sign into the **shared club Google account** (or have Editor access via the Shared Drive) and can open the `[PROD]` Form, Sheet, and Doc.
- [ ] Confirm incoming technical maintainers have **GitHub Write/Admin access**, cloned the repo, and tested `npx clasp login` on `[DEV]` (not `[PROD]`).
- [ ] Re-run **NEMO Directory → Enable Auto-Sync on Form Submit** from the shared club Google account if trigger ownership belonged to a graduating member's personal account.
- [ ] Review the Form's `Please give feedback...` responses from the prior year, apply any v2 question improvements in `[DEV]` first, and launch a clean new year's copy if needed.
