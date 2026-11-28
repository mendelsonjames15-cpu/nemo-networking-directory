# NEMO EMS Networking Directory

Google Apps Script project for collecting NEMO member EMS/medical volunteer experiences via Google Forms, curating them in Google Sheets, and generating a shareable Google Docs directory booklet.

## Project Structure

```
.
├── .clasp.json.example       # Copy to .clasp.json with your Apps Script project ID
├── .gitignore
├── package.json              # Convenience npm scripts for clasp
└── src/
    ├── appsscript.json       # Apps Script manifest (V8, America/Chicago)
    ├── config.gs             # Environment IDs (DEV vs PROD)
    ├── formSchema.gs         # Declarative schema of the Input Form
    ├── formBuilder.gs        # Builds/rebuilds the Google Form from formSchema.gs
    ├── main.gs               # Custom Google Sheet menu (onOpen)
    ├── guideSheet.gs         # Builds/refreshes the "Start Here" landing tab in the Sheet
    ├── data.gs               # Reads, deduplicates, and filters Sheet responses
    └── docBuilder.gs         # Populates the Google Doc booklet template
```

## Setup & Collaboration Workflow

### 1. Shared Drive & Environments
Keep two copies in a **Google Shared Drive** (or club Google account):
- **`[DEV]`** — Safe sandbox for testing form rebuilds, sheet syncs, and doc generation.
- **`[PROD]`** — Live form, live responses sheet, and published directory.

### 2. Local Setup with `clasp`
1. Install Node.js (v18+) and `clasp`:
   ```bash
   npm install -g @google/clasp
   clasp login
   ```
2. Copy `.clasp.json.example` to `.clasp.json` and paste your **DEV** Apps Script Project ID (`Extensions → Apps Script → Project Settings → Script ID`).
3. Push local code to Apps Script:
   ```bash
   npm run push
   ```

### 3. GitHub Collaboration (For Club Members)
1. Clone this repository.
2. Create a feature branch for your task (e.g., `git checkout -b feature/doc-template-layout`).
3. Edit files in `src/` and test against `[DEV]` using `clasp push`.
4. Open a Pull Request into `main` for review before merging and deploying to `[PROD]`.

## Iterating on the Google Form
- **Pre-launch (`[DEV]`):** Edit `src/formSchema.gs`, run `npm run push`, then run `rebuildExistingForm()` in Apps Script (or via the **NEMO Directory → [DEV] Rebuild Form from Schema** menu).
- **Post-launch (`[PROD]`):** Avoid running `rebuildExistingForm()` on a live form that already has responses—rebuilding deletes and recreates items with new internal IDs, which creates duplicate columns in the linked Google Sheet. Make minor post-launch wording/option tweaks directly in the Google Forms UI and mirror them in `src/formSchema.gs` for documentation.
