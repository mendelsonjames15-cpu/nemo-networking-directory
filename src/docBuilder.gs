/**
 * Generates and updates the shareable NEMO Networking Directory Google Doc
 * from Approved entries in Directory_Data.
 *
 * Design:
 * - Updates the existing Google Doc specified by CONFIG.OUTPUT_DOC_ID in place
 *   so ownership stays with your shared club account and the shareable link never changes.
 * - Uses the Google Docs Advanced Service (Docs v1) after rendering to set Pageless mode
 *   (documentMode = 'PAGELESS') and prevent table rows from splitting in PDF/print exports.
 * - Highlights directory-wide and per-company averages & ranges in scannable KPI strips
 *   and an overview table linked via internal bookmarks.
 */

const DOC_THEME = {
  primaryPurple: '#4E2A84',
  softLavender: '#F3EEF9',
  tintLavender: '#F8F5FC',
  subtleLavenderText: '#E9E2F5',
  borderColor: '#D8D2E3',
  lightBorder: '#E5E7EB',
  labelBg: '#F9FAFB',
  calloutBg: '#EEF7F2',
  calloutBorder: '#B7DFC7',
  darkText: '#1F2937',
  mutedText: '#4B5563',
  labelText: '#5B6472',
  fontFamily: 'Arial',
  // US Letter print fallback (612pt - 2*36pt margins = 540pt) + clean width in Pageless view
  pageWidth: 612,
  pageHeight: 792,
  margin: 36,
  contentWidth: 540,
};

/**
 * Menu entry point: reads Approved entries from Directory_Data, rewrites
 * the target Google Doc (CONFIG.OUTPUT_DOC_ID) in place, and applies Pageless mode.
 */
function generateDirectoryDoc() {
  const docId = (CONFIG.OUTPUT_DOC_ID || '').trim();
  if (!docId) {
    throw new Error(
      'CONFIG.OUTPUT_DOC_ID is blank in src/config.gs. Create a Google Doc in your shared account/Drive and paste its Document ID into CONFIG.OUTPUT_DOC_ID.'
    );
  }

  const entries = getApprovedEntries_();
  if (entries.length === 0) {
    showAlertIfInteractive_(
      false,
      'No "Approved" entries found in "' +
        CONFIG.APPROVED_SHEET_NAME +
        '". Set at least one row\'s Review Status to "Approved" first.'
    );
    return;
  }

  const doc = DocumentApp.openById(docId);
  const docUrl = doc.getUrl();

  const normalized = entries.map(normalizeEntryForDoc_);
  const orgGroups = groupEntriesByOrg_(normalized);

  renderDirectoryDocument_(doc, normalized, orgGroups);
  doc.saveAndClose();

  applyPagelessAndTableStyles_(docId);

  Logger.log(
    'Updated Pageless Directory Doc (%s orgs, %s entries): %s',
    orgGroups.length,
    normalized.length,
    docUrl
  );
  showAlertIfInteractive_(
    false,
    'Updated NEMO Networking Directory Doc (Pageless)!\n\n' +
      'Included: ' +
      normalized.length +
      ' approved ' +
      (normalized.length === 1 ? 'entry' : 'entries') +
      ' across ' +
      orgGroups.length +
      ' ' +
      (orgGroups.length === 1 ? 'organization' : 'organizations') +
      '.\n\nDoc URL:\n' +
      docUrl
  );
}

/**
 * Applies Pageless document mode and prevents table rows from overflowing across
 * page boundaries when exported to PDF or printed.
 * @param {string} docId
 */
function applyPagelessAndTableStyles_(docId) {
  if (typeof Docs === 'undefined' || !Docs.Documents) {
    throw new Error(
      'Google Docs Advanced Service ("Docs") is not enabled. Run npm run push to sync src/appsscript.json.'
    );
  }

  const requests = [
    {
      updateDocumentStyle: {
        documentStyle: {
          documentFormat: {
            documentMode: 'PAGELESS',
          },
        },
        fields: 'documentFormat.documentMode',
      },
    },
  ];

  const docResource = Docs.Documents.get(docId);
  const content = (docResource && docResource.body && docResource.body.content) || [];
  for (const element of content) {
    if (element.table && element.table.tableRows && element.table.tableRows.length > 0) {
      const rowIndices = element.table.tableRows.map((_, idx) => idx);
      requests.push({
        updateTableRowStyle: {
          tableStartLocation: { index: element.startIndex },
          rowIndices: rowIndices,
          tableRowStyle: { preventOverflow: true },
          fields: 'preventOverflow',
        },
      });
    }
  }

  Docs.Documents.batchUpdate({ requests: requests }, docId);
}

/**
 * Converts a raw row-object from getApprovedEntries_() into clean display & numeric fields.
 * @param {Object} raw
 * @return {Object}
 */
function normalizeEntryForDoc_(raw) {
  const pick = (prefixes) => pickEntryField_(raw, prefixes);

  const contactOptIn = pick(['Would you be open to being contacted']);
  const isAnonymous = contactOptIn.toLowerCase().startsWith('no');

  const rawName = pick(['Preferred Name']);
  const displayName = isAnonymous ? 'Anonymous NEMO Member' : rawName || 'NEMO Member';

  const gradYear = pick(['Northwestern Class / Graduation Year']);
  const employer = pick(['Employer / Organization Name']) || 'Other / Unspecified Organization';
  const role = pick(['Role / Position Title']) || 'EMS / Medical Role';
  const empStatus = pick(['Employment Status']);
  const rawPay = pickRawEntryField_(raw, ['Starting Base Pay']);
  const differentials = pick(['Pay Differentials & Bonuses']);

  let payDisplay = '';
  let payNumeric = null;
  if (empStatus.toLowerCase().includes('volunteer') || empStatus.toLowerCase().includes('unpaid')) {
    payDisplay = 'Volunteer / Unpaid';
  } else {
    const parsedPay = parseNumericField_(rawPay);
    if (parsedPay !== null) {
      payNumeric = parsedPay;
      payDisplay = '$' + payNumeric.toFixed(2) + '/hr';
    } else if (String(rawPay || '').trim()) {
      payDisplay = String(rawPay).trim();
    }
  }

  const adminRatingNum = parseNumericField_(
    pickRawEntryField_(raw, ['Administrative & Recruiter Responsiveness'])
  );
  const acuityRatingNum = parseNumericField_(pickRawEntryField_(raw, ['Clinical Acuity']));

  const outOfStateFlag = pick(['Do you hold an Out-of-State EMT License']);
  const outOfStateList = pick(['Which Out-of-State EMT License']);

  return {
    isAnonymous: isAnonymous,
    displayName: displayName,
    gradYear: gradYear,
    contactBlurb: isAnonymous ? '' : pick(['Preferred Contact Information']),
    credentials: pick(['Credentials Currently Held']),
    outOfStateStates: outOfStateFlag.toLowerCase() === 'yes' ? outOfStateList : '',
    role: role,
    employer: employer,
    callTypes: pick(['Primary Type of Calls / Work Handled']),
    site: pick(['Primary Station, Garage, or Hospital Site']),
    emsRegion: pick(['EMS System / Region Entry Required']),
    dates: pick(['Dates of Employment / Volunteer Service']),
    seasonType: pick(['Type of Employment / Experience']),
    empStatus: empStatus,
    payDisplay: payDisplay,
    payNumeric: payNumeric,
    differentials: differentials,
    flexibility: pick(['Scheduling Flexibility for Students']),
    commute: pick(['Transportation / Commute from Northwestern Campus']),
    shiftLengths: pick(['Typical Shift Lengths']),
    appliedVia: pick(['How did you apply']),
    interviewStages: pick(['Interview & Hiring Stages']),
    adminRating: adminRatingNum !== null ? String(adminRatingNum) : '',
    adminRatingNum: adminRatingNum,
    orientation: pick(['Orientation Duration and Scheduling']),
    skills: pick(['Skills Regularly Performed']),
    acuityRating: acuityRatingNum !== null ? String(acuityRatingNum) : '',
    acuityRatingNum: acuityRatingNum,
    culture: pick(['Company Culture & Management']),
    preHealthValue: pick(['Value for Pre-Health / Professional Goals']),
    insiderAdvice: pick(['Insider Advice & Warnings for Applicants']),
  };
}

/**
 * Parses a finite number from a cell value, returning null if blank/non-numeric.
 * @param {*} val
 * @return {?number}
 */
function parseNumericField_(val) {
  if (val === '' || val === null || val === undefined) {
    return null;
  }
  const num = Number(val);
  return isFinite(num) ? num : null;
}

/**
 * Looks up a string-trimmed field value by header prefix (case-insensitive).
 * @param {Object} entry
 * @param {Array<string>} prefixes
 * @return {string}
 */
function pickEntryField_(entry, prefixes) {
  const val = pickRawEntryField_(entry, prefixes);
  if (val === null || val === undefined) {
    return '';
  }
  return String(val).trim();
}

/**
 * Looks up a raw field value by header prefix (case-insensitive).
 * @param {Object} entry
 * @param {Array<string>} prefixes
 * @return {*}
 */
function pickRawEntryField_(entry, prefixes) {
  const keys = Object.keys(entry);
  for (const prefix of prefixes) {
    const target = prefix.toLowerCase();
    const hit = keys.find(
      (k) => k.toLowerCase() === target || k.toLowerCase().startsWith(target)
    );
    if (hit !== undefined) {
      return entry[hit];
    }
  }
  return '';
}

/**
 * Groups normalized entries alphabetically by Employer / Organization Name
 * and precomputes summary statistics per organization.
 * @param {Array<Object>} entries
 * @return {Array<Object>}
 */
function groupEntriesByOrg_(entries) {
  const byOrg = new Map();
  for (const entry of entries) {
    if (!byOrg.has(entry.employer)) {
      byOrg.set(entry.employer, []);
    }
    byOrg.get(entry.employer).push(entry);
  }

  const sortedOrgNames = Array.from(byOrg.keys()).sort((a, b) =>
    a.toLowerCase().localeCompare(b.toLowerCase())
  );

  return sortedOrgNames.map((orgName) => {
    const list = byOrg.get(orgName).slice().sort((a, b) => {
      if (a.isAnonymous !== b.isAnonymous) {
        return a.isAnonymous ? 1 : -1;
      }
      return a.displayName.toLowerCase().localeCompare(b.displayName.toLowerCase());
    });

    const payNums = list.map((e) => e.payNumeric).filter((n) => typeof n === 'number');
    const adminNums = list.map((e) => e.adminRatingNum).filter((n) => typeof n === 'number');
    const acuityNums = list.map((e) => e.acuityRatingNum).filter((n) => typeof n === 'number');
    const hasVolunteer = list.some((e) => e.payDisplay === 'Volunteer / Unpaid');

    return {
      orgName: orgName,
      entries: list,
      stats: {
        payCard: computePayParts_(payNums, hasVolunteer),
        adminCard: computeScaleParts_(adminNums, list.length),
        acuityCard: computeScaleParts_(acuityNums, list.length),
        paySummary: formatPayStats_(payNums, hasVolunteer, false),
        adminSummary: formatScaleStats_(adminNums, false),
        acuitySummary: formatScaleStats_(acuityNums, false),
      },
    };
  });
}

/**
 * Helper to apply consistent non-cascading text formatting.
 * Always resets italic explicitly so formatting never bleeds across paragraphs/tables.
 * @param {GoogleAppsScript.Document.Text} textObj
 * @param {number} fontSize
 * @param {boolean} bold
 * @param {string} color
 * @param {boolean=} italic
 * @return {GoogleAppsScript.Document.Text}
 */
function styleTextBase_(textObj, fontSize, bold, color, italic) {
  return textObj
    .setFontFamily(DOC_THEME.fontFamily)
    .setFontSize(fontSize)
    .setBold(Boolean(bold))
    .setItalic(Boolean(italic))
    .setForegroundColor(color);
}

/**
 * Clears and writes the complete Google Doc content.
 * @param {GoogleAppsScript.Document.Document} doc
 * @param {Array<Object>} allEntries
 * @param {Array<Object>} orgGroups
 */
function renderDirectoryDocument_(doc, allEntries, orgGroups) {
  for (const bookmark of doc.getBookmarks()) {
    bookmark.remove();
  }

  // Clear any legacy footer so Pageless / PDF exports rely solely on the clean bottom note
  const existingFooter = doc.getFooter();
  if (existingFooter) {
    existingFooter.clear();
  }

  const body = doc.getBody();
  body.clear();
  body.setPageWidth(DOC_THEME.pageWidth);
  body.setPageHeight(DOC_THEME.pageHeight);
  body.setMarginTop(DOC_THEME.margin);
  body.setMarginBottom(DOC_THEME.margin);
  body.setMarginLeft(DOC_THEME.margin);
  body.setMarginRight(DOC_THEME.margin);

  const initialEmptyPara = body.getNumChildren() > 0 ? body.getChild(0) : null;

  // --- Cover Header Banner ---
  const updatedStr = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone() || 'America/Chicago',
    'MMMM d, yyyy'
  );
  const bannerTable = body.appendTable([['']]);
  bannerTable.setBorderColor(DOC_THEME.primaryPurple).setBorderWidth(1);
  bannerTable.setColumnWidth(0, DOC_THEME.contentWidth);
  const bannerCell = bannerTable.getCell(0, 0);
  bannerCell
    .setBackgroundColor(DOC_THEME.primaryPurple)
    .setPaddingTop(14)
    .setPaddingBottom(14)
    .setPaddingLeft(16)
    .setPaddingRight(16);

  const bannerTitle = bannerCell.getChild(0).asParagraph();
  bannerTitle.setSpacingBefore(0).setSpacingAfter(4);
  bannerTitle.setText('NEMO EMS & Medical Volunteering Directory');
  styleTextBase_(bannerTitle.editAsText(), 16, true, '#FFFFFF', false);

  const bannerSub = bannerCell.appendParagraph(
    'Northwestern University  •  Updated ' +
      updatedStr +
      '  •  ' +
      allEntries.length +
      (allEntries.length === 1 ? ' Approved Experience' : ' Approved Experiences') +
      ' across ' +
      orgGroups.length +
      (orgGroups.length === 1 ? ' Organization' : ' Organizations')
  );
  bannerSub.setSpacingBefore(0).setSpacingAfter(0);
  styleTextBase_(bannerSub.editAsText(), 9.5, false, DOC_THEME.subtleLavenderText, false);

  if (initialEmptyPara) {
    try {
      initialEmptyPara.removeFromParent();
    } catch (e) {
      // Safe to ignore
    }
  }

  // --- Landing Page Header (registers Page 1 in Google Docs Document Outline) ---
  const landingHeading = body.appendParagraph('Directory Overview');
  landingHeading
    .setHeading(DocumentApp.ParagraphHeading.HEADING1)
    .setSpacingBefore(12)
    .setSpacingAfter(4);
  styleTextBase_(landingHeading.editAsText(), 14.5, true, DOC_THEME.primaryPurple, false);

  // --- Overall Directory Averages KPI Strip ---
  const summaryHeading = body.appendParagraph(
    'All-Responses Summary (' +
      allEntries.length +
      (allEntries.length === 1 ? ' Approved Submission' : ' Approved Submissions') +
      ' across ' +
      orgGroups.length +
      (orgGroups.length === 1 ? ' Organization)' : ' Organizations)')
  );
  summaryHeading
    .setHeading(DocumentApp.ParagraphHeading.HEADING2)
    .setSpacingBefore(4)
    .setSpacingAfter(6);
  styleTextBase_(summaryHeading.editAsText(), 11, true, DOC_THEME.primaryPurple, false);

  const overallPayNums = allEntries.map((e) => e.payNumeric).filter((n) => typeof n === 'number');
  const overallAdminNums = allEntries
    .map((e) => e.adminRatingNum)
    .filter((n) => typeof n === 'number');
  const overallAcuityNums = allEntries
    .map((e) => e.acuityRatingNum)
    .filter((n) => typeof n === 'number');
  const overallHasVolunteer = allEntries.some((e) => e.payDisplay === 'Volunteer / Unpaid');

  const payKpi = computePayParts_(overallPayNums, overallHasVolunteer, allEntries.length);
  const adminKpi = computeScaleParts_(overallAdminNums, allEntries.length, true);
  const acuityKpi = computeScaleParts_(overallAcuityNums, allEntries.length, true);

  renderKpiCardsStrip_(body, [
    { label: 'AVG BASE PAY (ALL PAID)', value: payKpi.headline, sub: payKpi.sub },
    { label: 'AVG ADMIN RESP. (ALL)', value: adminKpi.headline, sub: adminKpi.sub },
    { label: 'AVG CLINICAL ACUITY (ALL)', value: acuityKpi.headline, sub: acuityKpi.sub },
  ]);

  // --- How to Use Intro ---
  const introHeading = body.appendParagraph('How to Use This Directory');
  introHeading
    .setHeading(DocumentApp.ParagraphHeading.HEADING2)
    .setSpacingBefore(12)
    .setSpacingAfter(4);
  styleTextBase_(introHeading.editAsText(), 11, true, DOC_THEME.primaryPurple, false);

  const bullets = [
    'Candid insights: Entries reflect real NU student experiences (pros, cons, pay, onboarding, and culture).',
    'Respect member privacy: Reach out thoughtfully to members who shared contact info, and keep this document within @u.northwestern.edu.',
    'Quick navigation: Click any organization below (or use Document Outline on the left) to jump straight to its full reviews.',
  ];
  for (const line of bullets) {
    const item = body.appendListItem(line);
    item.setGlyphType(DocumentApp.GlyphType.BULLET).setSpacingBefore(0).setSpacingAfter(2);
    styleTextBase_(item.editAsText(), 9.5, false, DOC_THEME.darkText, false);
  }

  // --- Company Overview Table (By Organization) ---
  const overviewHeading = body.appendParagraph('Company Overview (By Organization)');
  overviewHeading
    .setHeading(DocumentApp.ParagraphHeading.HEADING2)
    .setSpacingBefore(12)
    .setSpacingAfter(6);
  styleTextBase_(overviewHeading.editAsText(), 11, true, DOC_THEME.primaryPurple, false);

  const overviewRows = [
    [
      'Organization',
      'Entries',
      'Roles & Logistics',
      'Base Pay (Avg / Range)',
      'Admin (1–5)',
      'Acuity (1–5)',
    ],
  ];
  for (const group of orgGroups) {
    // Use empty placeholders for multi-line cells so we style every paragraph explicitly
    overviewRows.push([group.orgName, String(group.entries.length), '', '', '', '']);
  }

  const overviewTable = body.appendTable(overviewRows);
  overviewTable.setBorderColor(DOC_THEME.borderColor).setBorderWidth(0.75);
  const overviewColWidths = [134, 42, 134, 102, 64, 64]; // Sum = 540pt
  overviewColWidths.forEach((w, col) => overviewTable.setColumnWidth(col, w));

  const orgLinkCells = [];
  for (let r = 0; r < overviewRows.length; r++) {
    const isHeader = r === 0;
    const bg = isHeader ? DOC_THEME.primaryPurple : r % 2 === 1 ? '#FFFFFF' : '#FAF8FC';
    const group = isHeader ? null : orgGroups[r - 1];

    for (let c = 0; c < overviewColWidths.length; c++) {
      const cell = overviewTable.getCell(r, c);
      cell
        .setBackgroundColor(bg)
        .setPaddingTop(5)
        .setPaddingBottom(5)
        .setPaddingLeft(5)
        .setPaddingRight(5);

      const isCentered = c === 1 || c === 4 || c === 5;
      const p = cell.getChild(0).asParagraph();
      p.setSpacingBefore(0).setSpacingAfter(0);
      if (isCentered) {
        p.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
      }

      if (isHeader || c <= 1) {
        styleTextBase_(
          p.editAsText(),
          8.5,
          isHeader || c === 0,
          isHeader ? '#FFFFFF' : c === 0 ? DOC_THEME.primaryPurple : DOC_THEME.darkText,
          false
        );
        if (!isHeader && c === 0) {
          orgLinkCells.push({ groupIndex: r - 1, paragraph: p });
        }
      } else if (c === 2) {
        const rl = summarizeRolesAndLogisticsParts_(group.entries);
        setCellTwoLines_(
          cell,
          rl.primary,
          rl.secondary,
          { size: 8.5, bold: false, color: DOC_THEME.darkText },
          { size: 7.5, bold: false, color: DOC_THEME.mutedText },
          false
        );
      } else if (c === 3) {
        const payParts = splitStatLines_(group.stats.paySummary);
        setCellTwoLines_(
          cell,
          payParts.primary,
          payParts.secondary,
          { size: 8.5, bold: true, color: DOC_THEME.primaryPurple },
          { size: 7.5, bold: false, color: DOC_THEME.mutedText },
          false
        );
      } else {
        const scaleStr = c === 4 ? group.stats.adminSummary : group.stats.acuitySummary;
        const scaleParts = splitStatLines_(scaleStr);
        setCellTwoLines_(
          cell,
          scaleParts.primary,
          scaleParts.secondary,
          { size: 8.5, bold: true, color: DOC_THEME.darkText },
          { size: 7.5, bold: false, color: DOC_THEME.mutedText },
          true
        );
      }
    }
  }

  // --- Organization Sections & Individual Cards (Pageless continuous flow) ---
  for (let g = 0; g < orgGroups.length; g++) {
    const group = orgGroups[g];

    const dividerSpace = body.appendParagraph('');
    dividerSpace.setSpacingBefore(14).setSpacingAfter(2);
    body.appendHorizontalRule();

    const orgHeading = body.appendParagraph(
      group.orgName + ' (' + group.entries.length + (group.entries.length === 1 ? ' Entry)' : ' Entries)')
    );
    orgHeading
      .setHeading(DocumentApp.ParagraphHeading.HEADING1)
      .setSpacingBefore(6)
      .setSpacingAfter(6);
    styleTextBase_(orgHeading.editAsText(), 15, true, DOC_THEME.primaryPurple, false);

    const bookmark = doc.addBookmark(doc.newPosition(orgHeading, 0));
    const linkInfo = orgLinkCells.find((item) => item.groupIndex === g);
    if (linkInfo) {
      linkInfo.paragraph.editAsText().setLinkUrl('#bookmark=' + bookmark.getId());
    }

    // Per-Organization Averages Metrics Strip
    renderOrgStatsStrip_(body, group);

    const stripSpacer = body.appendParagraph('');
    stripSpacer.setSpacingBefore(0).setSpacingAfter(4);
    styleTextBase_(stripSpacer.editAsText(), 6, false, DOC_THEME.darkText, false);

    for (let i = 0; i < group.entries.length; i++) {
      renderMemberCard_(body, group.entries[i]);
      if (i < group.entries.length - 1) {
        body.appendHorizontalRule();
        const sep = body.appendParagraph('');
        sep.setSpacingBefore(0).setSpacingAfter(4);
        styleTextBase_(sep.editAsText(), 6, false, DOC_THEME.darkText, false);
      }
    }
  }

  // Bottom attribution visible in Pageless view
  const endDivider = body.appendParagraph('');
  endDivider.setSpacingBefore(12).setSpacingAfter(2);
  body.appendHorizontalRule();
  const endNote = body.appendParagraph(
    'NEMO EMS Networking Directory  •  Northwestern University (@u.northwestern.edu)'
  );
  endNote.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  endNote.setSpacingBefore(6).setSpacingAfter(4);
  styleTextBase_(endNote.editAsText(), 8.5, false, '#6B7280', false);
}

/**
 * Renders the 3-column Directory Overview KPI stat strip (540pt total).
 * @param {GoogleAppsScript.Document.Body} body
 * @param {Array<Object>} cards [{ label, value, sub }]
 */
function renderKpiCardsStrip_(body, cards) {
  const table = body.appendTable([cards.map(() => '')]);
  table.setBorderColor(DOC_THEME.borderColor).setBorderWidth(0.75);
  const colWidth = Math.floor(DOC_THEME.contentWidth / cards.length);

  for (let c = 0; c < cards.length; c++) {
    table.setColumnWidth(c, colWidth);
    const cell = table.getCell(0, c);
    cell
      .setBackgroundColor(DOC_THEME.softLavender)
      .setPaddingTop(8)
      .setPaddingBottom(8)
      .setPaddingLeft(10)
      .setPaddingRight(10);

    const card = cards[c];
    const pLabel = cell.getChild(0).asParagraph();
    pLabel.setSpacingBefore(0).setSpacingAfter(2);
    pLabel.setText(card.label);
    styleTextBase_(pLabel.editAsText(), 7.5, true, DOC_THEME.labelText, false);

    const pVal = cell.appendParagraph(card.value);
    pVal.setSpacingBefore(0).setSpacingAfter(2);
    styleTextBase_(pVal.editAsText(), 14, true, DOC_THEME.primaryPurple, false);

    if (card.sub) {
      const pSub = cell.appendParagraph(card.sub);
      pSub.setSpacingBefore(0).setSpacingAfter(0);
      styleTextBase_(pSub.editAsText(), 8, false, DOC_THEME.mutedText, false);
    }
  }
}

/**
 * Renders a 4-column averages & roles strip beneath an Organization Heading (540pt total).
 * @param {GoogleAppsScript.Document.Body} body
 * @param {Object} group
 */
function renderOrgStatsStrip_(body, group) {
  const rolesStr = summarizeUnique_(group.entries.map((e) => e.role), 3) || '—';
  const regionsStr =
    summarizeUnique_(group.entries.map((e) => shortRegion_(e.emsRegion)), 2) || '—';

  const cellsData = [
    { label: 'ROLES & REGION', value: rolesStr, sub: regionsStr },
    { label: 'BASE PAY', value: group.stats.payCard.headline, sub: group.stats.payCard.sub },
    { label: 'ADMIN RESP. (1–5)', value: group.stats.adminCard.headline, sub: group.stats.adminCard.sub },
    { label: 'CLINICAL ACUITY (1–5)', value: group.stats.acuityCard.headline, sub: group.stats.acuityCard.sub },
  ];

  const colWidths = [164, 136, 120, 120]; // Sum = 540pt
  const table = body.appendTable([cellsData.map(() => '')]);
  table.setBorderColor(DOC_THEME.borderColor).setBorderWidth(0.75);

  for (let c = 0; c < cellsData.length; c++) {
    table.setColumnWidth(c, colWidths[c]);
    const cell = table.getCell(0, c);
    cell
      .setBackgroundColor(DOC_THEME.tintLavender)
      .setPaddingTop(6)
      .setPaddingBottom(6)
      .setPaddingLeft(8)
      .setPaddingRight(8);

    const item = cellsData[c];
    const pLabel = cell.getChild(0).asParagraph();
    pLabel.setSpacingBefore(0).setSpacingAfter(2);
    pLabel.setText(item.label);
    styleTextBase_(pLabel.editAsText(), 7, true, DOC_THEME.labelText, false);

    const pVal = cell.appendParagraph(item.value);
    pVal.setSpacingBefore(0).setSpacingAfter(1);
    styleTextBase_(
      pVal.editAsText(),
      c === 0 ? 9 : 11,
      true,
      c === 0 ? DOC_THEME.darkText : DOC_THEME.primaryPurple,
      false
    );

    if (item.sub) {
      const pSub = cell.appendParagraph(item.sub);
      pSub.setSpacingBefore(0).setSpacingAfter(0);
      styleTextBase_(pSub.editAsText(), 7.5, false, DOC_THEME.mutedText, false);
    }
  }
}

/**
 * Populates a TableCell with 1 or 2 explicitly styled paragraphs so secondary
 * lines never inherit default 11pt Google Docs styling.
 * @param {GoogleAppsScript.Document.TableCell} cell
 * @param {string} primaryText
 * @param {string} secondaryText
 * @param {Object} primaryStyle
 * @param {Object} secondaryStyle
 * @param {boolean} centered
 */
function setCellTwoLines_(cell, primaryText, secondaryText, primaryStyle, secondaryStyle, centered) {
  const p1 = cell.getChild(0).asParagraph();
  p1.setSpacingBefore(0).setSpacingAfter(secondaryText ? 1 : 0);
  if (centered) {
    p1.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  }
  p1.setText(primaryText || '—');
  styleTextBase_(p1.editAsText(), primaryStyle.size, primaryStyle.bold, primaryStyle.color, false);

  if (secondaryText) {
    const p2 = cell.appendParagraph(secondaryText);
    p2.setSpacingBefore(0).setSpacingAfter(0);
    if (centered) {
      p2.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    }
    styleTextBase_(
      p2.editAsText(),
      secondaryStyle.size,
      secondaryStyle.bold,
      secondaryStyle.color,
      false
    );
  }
}

/**
 * Splits a newline-separated stat string into { primary, secondary }.
 * @param {string} str
 * @return {{ primary: string, secondary: string }}
 */
function splitStatLines_(str) {
  const parts = String(str || '').split('\n');
  return {
    primary: parts[0] || '—',
    secondary: parts.slice(1).join(' '),
  };
}

/**
 * Renders one self-contained member experience card inside an organization section.
 * @param {GoogleAppsScript.Document.Body} body
 * @param {Object} entry
 */
function renderMemberCard_(body, entry) {
  const namePart = entry.gradYear
    ? entry.displayName + " ('" + String(entry.gradYear).slice(-2) + ')'
    : entry.displayName;
  const headline = namePart + '   —   ' + entry.role;
  const subParts = [entry.site, entry.dates, entry.seasonType].filter(Boolean);

  const headerTable = body.appendTable([['']]);
  headerTable.setBorderColor(DOC_THEME.borderColor).setBorderWidth(0.75);
  headerTable.setColumnWidth(0, DOC_THEME.contentWidth);

  const hCell = headerTable.getCell(0, 0);
  hCell
    .setBackgroundColor(DOC_THEME.softLavender)
    .setPaddingTop(7)
    .setPaddingBottom(7)
    .setPaddingLeft(10)
    .setPaddingRight(10);

  const hTitle = hCell.getChild(0).asParagraph();
  hTitle.setSpacingBefore(0).setSpacingAfter(2);
  hTitle.setText(headline);
  styleTextBase_(hTitle.editAsText(), 11, true, DOC_THEME.primaryPurple, false);

  if (subParts.length > 0) {
    const hSub = hCell.appendParagraph(subParts.join('   •   '));
    hSub.setSpacingBefore(0).setSpacingAfter(0);
    styleTextBase_(hSub.editAsText(), 9, false, DOC_THEME.mutedText, false);
  }

  const factRows = [];
  const compParts = [];
  if (entry.empStatus) {
    compParts.push(entry.empStatus);
  }
  if (
    entry.payDisplay &&
    entry.payDisplay.toLowerCase() !== (entry.empStatus || '').toLowerCase()
  ) {
    compParts.push(entry.payDisplay);
  }
  if (entry.differentials) {
    compParts.push('Differentials: ' + entry.differentials);
  }
  if (compParts.length > 0) {
    factRows.push(['Compensation', compParts.join('  •  ')]);
  }

  const schedParts = [
    entry.flexibility,
    entry.shiftLengths ? 'Shifts: ' + entry.shiftLengths : '',
  ].filter(Boolean);
  if (schedParts.length > 0) {
    factRows.push(['Schedule & Shifts', schedParts.join('  •  ')]);
  }

  const logisticsParts = [
    entry.commute,
    entry.emsRegion ? 'EMS System: ' + entry.emsRegion : '',
  ].filter(Boolean);
  if (logisticsParts.length > 0) {
    factRows.push(['Commute & Region', logisticsParts.join('  •  ')]);
  }

  const credParts = [
    entry.credentials,
    entry.outOfStateStates ? 'Out-of-State Licenses: ' + entry.outOfStateStates : '',
  ].filter(Boolean);
  if (credParts.length > 0) {
    factRows.push(['Credentials', credParts.join('  •  ')]);
  }

  const hiringParts = [
    entry.appliedVia ? 'Applied: ' + entry.appliedVia : '',
    entry.interviewStages ? 'Stages: ' + entry.interviewStages : '',
    entry.adminRating ? 'Admin Responsiveness: ' + entry.adminRating + '/5' : '',
  ].filter(Boolean);
  if (hiringParts.length > 0) {
    factRows.push(['Hiring Process', hiringParts.join('  •  ')]);
  }

  if (entry.orientation) {
    factRows.push(['Orientation', entry.orientation]);
  }

  const clinicalParts = [
    entry.acuityRating ? 'Acuity: ' + entry.acuityRating + '/5' : '',
    entry.callTypes ? 'Work Type: ' + entry.callTypes : '',
    entry.skills ? 'Skills: ' + entry.skills : '',
  ].filter(Boolean);
  if (clinicalParts.length > 0) {
    factRows.push(['Clinical Exposure', clinicalParts.join('  •  ')]);
  }

  if (factRows.length > 0) {
    const factsTable = body.appendTable(factRows);
    factsTable.setBorderColor(DOC_THEME.lightBorder).setBorderWidth(0.5);
    factsTable.setColumnWidth(0, 128);
    factsTable.setColumnWidth(1, 412);

    for (let r = 0; r < factRows.length; r++) {
      const labelCell = factsTable.getCell(r, 0);
      labelCell
        .setBackgroundColor(DOC_THEME.labelBg)
        .setPaddingTop(4)
        .setPaddingBottom(4)
        .setPaddingLeft(8)
        .setPaddingRight(6);
      const lp = labelCell.getChild(0).asParagraph();
      lp.setSpacingBefore(0).setSpacingAfter(0);
      styleTextBase_(lp.editAsText(), 8.5, true, '#374151', false);

      const valCell = factsTable.getCell(r, 1);
      valCell
        .setBackgroundColor('#FFFFFF')
        .setPaddingTop(4)
        .setPaddingBottom(4)
        .setPaddingLeft(8)
        .setPaddingRight(8);
      const vp = valCell.getChild(0).asParagraph();
      vp.setSpacingBefore(0).setSpacingAfter(0);
      styleTextBase_(vp.editAsText(), 9, false, DOC_THEME.darkText, false);
    }
  }

  appendReflectionBlock_(body, 'Company Culture & Management', entry.culture);
  appendReflectionBlock_(body, 'Value for Pre-Health / Professional Goals', entry.preHealthValue);
  appendReflectionBlock_(body, 'Insider Advice & Warnings', entry.insiderAdvice);

  if (entry.isAnonymous) {
    const anonNote = body.appendParagraph('Submitted anonymously — informational entry only.');
    anonNote.setSpacingBefore(6).setSpacingAfter(8);
    styleTextBase_(anonNote.editAsText(), 8.5, false, '#6B7280', true);
  } else if (entry.contactBlurb) {
    const contactBox = body.appendTable([['']]);
    contactBox.setBorderColor(DOC_THEME.calloutBorder).setBorderWidth(0.75);
    contactBox.setColumnWidth(0, DOC_THEME.contentWidth);
    const cCell = contactBox.getCell(0, 0);
    cCell
      .setBackgroundColor(DOC_THEME.calloutBg)
      .setPaddingTop(6)
      .setPaddingBottom(6)
      .setPaddingLeft(10)
      .setPaddingRight(10);

    const cp = cCell.getChild(0).asParagraph();
    cp.setSpacingBefore(0).setSpacingAfter(0);
    const label = 'Connect: ';
    cp.setText(label + entry.contactBlurb);
    const txt = cp.editAsText();
    styleTextBase_(txt, 9, false, '#065F46', false);
    txt.setBold(0, label.length - 1, true);

    const afterPad = body.appendParagraph('');
    afterPad.setSpacingBefore(0).setSpacingAfter(4);
    styleTextBase_(afterPad.editAsText(), 6, false, DOC_THEME.darkText, false);
  } else {
    const afterPad = body.appendParagraph('');
    afterPad.setSpacingBefore(0).setSpacingAfter(4);
    styleTextBase_(afterPad.editAsText(), 6, false, DOC_THEME.darkText, false);
  }
}

/**
 * Appends a labeled reflection paragraph if text is non-empty.
 * @param {GoogleAppsScript.Document.Body} body
 * @param {string} label
 * @param {string} content
 */
function appendReflectionBlock_(body, label, content) {
  if (!content) {
    return;
  }
  const heading = body.appendParagraph(label);
  heading.setSpacingBefore(7).setSpacingAfter(2);
  styleTextBase_(heading.editAsText(), 9.5, true, DOC_THEME.primaryPurple, false);

  const para = body.appendParagraph(content);
  para.setSpacingBefore(0).setSpacingAfter(3).setLineSpacing(1.15);
  styleTextBase_(para.editAsText(), 9.5, false, DOC_THEME.darkText, false);
}

/**
 * Computes headline + subtitle for Pay KPI / Org stat cards.
 * @param {Array<number>} nums
 * @param {boolean} hasVolunteer
 * @param {number=} totalAllResponses When provided, adds overall context to subtitle
 * @return {{ headline: string, sub: string }}
 */
function computePayParts_(nums, hasVolunteer, totalAllResponses) {
  if (nums.length === 0) {
    return {
      headline: hasVolunteer ? 'Volunteer' : '—',
      sub: hasVolunteer ? 'Unpaid volunteer role' : 'No pay data',
    };
  }
  const sum = nums.reduce((acc, n) => acc + n, 0);
  const mean = sum / nums.length;
  const min = Math.min.apply(null, nums);
  const max = Math.max.apply(null, nums);

  const headline = '$' + mean.toFixed(2) + ' / hr';
  let sub;
  if (totalAllResponses) {
    sub =
      nums.length === 1 || min === max
        ? nums.length + ' paid of ' + totalAllResponses + ' responses'
        : nums.length + ' paid of ' + totalAllResponses + ' • $' + min.toFixed(2) + '–$' + max.toFixed(2);
  } else {
    sub =
      nums.length === 1 || min === max
        ? nums.length + (nums.length === 1 ? ' paid entry' : ' paid entries')
        : 'Range: $' + min.toFixed(2) + '–$' + max.toFixed(2);
  }
  if (hasVolunteer) {
    sub += ' (+ Volunteer)';
  }
  return { headline: headline, sub: sub };
}

/**
 * Computes headline + subtitle for 1–5 scale KPI / Org stat cards.
 * @param {Array<number>} nums
 * @param {number} totalCount
 * @param {boolean=} isOverall
 * @return {{ headline: string, sub: string }}
 */
function computeScaleParts_(nums, totalCount, isOverall) {
  if (nums.length === 0) {
    return { headline: '—', sub: 'No ratings yet' };
  }
  const sum = nums.reduce((acc, n) => acc + n, 0);
  const mean = sum / nums.length;
  const min = Math.min.apply(null, nums);
  const max = Math.max.apply(null, nums);

  const count = nums.length || totalCount;
  const headline = mean.toFixed(1) + ' / 5';
  let sub;
  if (isOverall) {
    sub =
      nums.length === 1 || min === max
        ? 'Across all ' + count + (count === 1 ? ' response' : ' responses')
        : 'Across all ' + count + ' responses • Range: ' + min + '–' + max;
  } else {
    sub =
      nums.length === 1 || min === max
        ? count + (count === 1 ? ' review' : ' reviews')
        : 'Range: ' + min + '–' + max + ' (' + count + ' reviews)';
  }
  return { headline: headline, sub: sub };
}

/**
 * Formats mean + min–max range for hourly base pay (plus volunteer flag if mixed).
 * @param {Array<number>} nums
 * @param {boolean} hasVolunteer
 * @param {boolean=} inline
 * @return {string}
 */
function formatPayStats_(nums, hasVolunteer, inline) {
  if (nums.length === 0) {
    return hasVolunteer ? 'Volunteer / Unpaid' : '—';
  }
  const sum = nums.reduce((acc, n) => acc + n, 0);
  const mean = sum / nums.length;
  const min = Math.min.apply(null, nums);
  const max = Math.max.apply(null, nums);
  const sep = inline ? ' ' : '\n';

  const base =
    nums.length === 1 || min === max
      ? '$' + mean.toFixed(2) + '/hr'
      : 'Avg $' + mean.toFixed(2) + '/hr' + sep + '($' + min.toFixed(2) + '–$' + max.toFixed(2) + ')';

  return hasVolunteer ? base + sep + '+ Volunteer' : base;
}

/**
 * Formats mean + min–max range for 1–5 scale metrics (Admin Responsiveness, Clinical Acuity).
 * @param {Array<number>} nums
 * @param {boolean=} inline
 * @return {string}
 */
function formatScaleStats_(nums, inline) {
  if (nums.length === 0) {
    return '—';
  }
  const sum = nums.reduce((acc, n) => acc + n, 0);
  const mean = sum / nums.length;
  const min = Math.min.apply(null, nums);
  const max = Math.max.apply(null, nums);
  const sep = inline ? ' ' : '\n';

  if (nums.length === 1 || min === max) {
    return mean.toFixed(1) + '/5';
  }
  return mean.toFixed(1) + '/5' + sep + '(' + min + '–' + max + ')';
}

/**
 * Joins up to `limit` unique non-empty values for summary lines.
 * @param {Array<string>} values
 * @param {number} limit
 * @return {string}
 */
function summarizeUnique_(values, limit) {
  const unique = [];
  const seen = new Set();
  for (const val of values) {
    const clean = String(val || '').trim();
    if (clean && !seen.has(clean.toLowerCase())) {
      seen.add(clean.toLowerCase());
      unique.push(clean);
    }
  }
  if (unique.length <= limit) {
    return unique.join(', ');
  }
  return unique.slice(0, limit).join(', ') + ' +' + (unique.length - limit) + ' more';
}

/**
 * Summarizes roles, scheduling flexibility, and transit as two separate styled lines
 * for the Overview table.
 * @param {Array<Object>} entries
 * @return {{ primary: string, secondary: string }}
 */
function summarizeRolesAndLogisticsParts_(entries) {
  const roles = summarizeUnique_(entries.map((e) => e.role), 2);
  const flex = summarizeUnique_(entries.map((e) => shortenFlex_(e.flexibility)), 2);
  const transit = summarizeUnique_(entries.map((e) => shortenCommute_(e.commute)), 2);
  const logistics = [flex, transit].filter(Boolean).join(' • ');
  return {
    primary: roles || '—',
    secondary: logistics,
  };
}

/**
 * @param {string} val
 * @return {string}
 */
function shortenFlex_(val) {
  const s = String(val || '').toLowerCase();
  if (!s) return '';
  if (s.startsWith('highly flexible')) return 'Self-sched/PRN';
  if (s.startsWith('moderately flexible')) return 'Monthly avail.';
  if (s.startsWith('rigid')) return 'Fixed shifts';
  if (s.startsWith('unaccommodating')) return 'Summer only';
  return String(val).split('(')[0].trim();
}

/**
 * @param {string} val
 * @return {string}
 */
function shortenCommute_(val) {
  const s = String(val || '').toLowerCase();
  if (!s) return '';
  if (s.startsWith('walking')) return 'Walkable';
  if (s.startsWith('public transit')) return 'Public transit';
  if (s.startsWith('requires personal car')) return 'Car/rideshare';
  return String(val).split('(')[0].trim();
}

/**
 * Shortens EMS region label for org summary headers.
 * @param {string} region
 * @return {string}
 */
function shortRegion_(region) {
  const clean = String(region || '').trim();
  if (!clean) {
    return '';
  }
  if (clean.toLowerCase().startsWith('not applicable')) {
    return 'No EMS Testing';
  }
  return clean.split('(')[0].trim();
}
