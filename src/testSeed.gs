/**
 * DEV-only helper that manages realistic sample form responses in
 * Form Responses 1 and Directory_Data so the team can turn test data on/off
 * without erasing manual test submissions.
 */

const SEED_EMAIL_SET = new Set([
  'maya.patel2026@u.northwestern.edu',
  'liam.oconnor2027@u.northwestern.edu',
  'sofia.martinez2026@u.northwestern.edu',
  'alex.chen2027@u.northwestern.edu',
  'ethan.kim2028@u.northwestern.edu',
  'jordan.rivera2025@u.northwestern.edu',
  'priya.nair2028@u.northwestern.edu',
]);

/**
 * Menu entry point (ON): idempotently seeds 9 realistic sample rows (8 unique
 * entries after deduplication, including multiple entries per employer/org)
 * into Form Responses 1 and syncs Directory_Data.
 */
function seedDevTestResponses() {
  if (CONFIG.ENV !== 'DEV') {
    throw new Error('seedDevTestResponses() can only be run when CONFIG.ENV is "DEV".');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Must be run from a bound Google Sheet.');
  }

  const rawSheet = ss.getSheetByName(CONFIG.RAW_SHEET_NAME);
  if (!rawSheet) {
    throw new Error('Raw sheet not found: ' + CONFIG.RAW_SHEET_NAME);
  }

  const lastCol = rawSheet.getLastColumn();
  if (lastCol === 0) {
    throw new Error('No header row found in "' + CONFIG.RAW_SHEET_NAME + '".');
  }

  // Clear any prior seeded rows first so clicking Seed twice never creates duplicates
  removeSeededRowsFromSheet_(rawSheet);

  const headers = rawSheet
    .getRange(1, 1, 1, lastCol)
    .getValues()[0]
    .map((h) => String(h).trim());
  const samples = buildDevSampleRecords_();

  const rowsToAppend = samples.map((record) =>
    headers.map((header) => resolveSampleValueForHeader_(header, record))
  );

  const startRow = rawSheet.getLastRow() + 1;
  rawSheet.getRange(startRow, 1, rowsToAppend.length, headers.length).setValues(rowsToAppend);
  SpreadsheetApp.flush();

  syncApprovedEntries({ triggerUid: 'seedDevTestResponses' });

  const approvedSheet = ss.getSheetByName(CONFIG.APPROVED_SHEET_NAME);
  if (approvedSheet) {
    approvedSheet.activate();
  }

  showAlertIfInteractive_(
    false,
    'Seeded ' +
      rowsToAppend.length +
      ' sample rows (8 unique entries across 5 orgs, including 2 entries each for MedEx Ambulance, Northwestern Medicine, and Saint Francis Hospital) into "' +
      CONFIG.APPROVED_SHEET_NAME +
      '".'
  );
}

/**
 * Menu entry point (OFF): removes ONLY the seeded sample rows from
 * Form Responses 1 (preserving manual test submissions) and re-syncs Directory_Data.
 */
function clearDevTestResponses() {
  if (CONFIG.ENV !== 'DEV') {
    throw new Error('clearDevTestResponses() can only be run when CONFIG.ENV is "DEV".');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Must be run from a bound Google Sheet.');
  }

  const rawSheet = ss.getSheetByName(CONFIG.RAW_SHEET_NAME);
  if (!rawSheet) {
    throw new Error('Raw sheet not found: ' + CONFIG.RAW_SHEET_NAME);
  }

  const removed = removeSeededRowsFromSheet_(rawSheet);
  SpreadsheetApp.flush();

  syncApprovedEntries({ triggerUid: 'clearDevTestResponses' });

  showAlertIfInteractive_(
    false,
    'Cleared ' +
      removed +
      ' seeded sample row(s) and refreshed "' +
      CONFIG.APPROVED_SHEET_NAME +
      '". Any manual submissions were kept.'
  );
}

/**
 * Deletes only rows whose Email Address matches SEED_EMAIL_SET.
 * Deletes in reverse order to avoid row-index shifting.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} rawSheet
 * @return {number} Number of rows deleted
 */
function removeSeededRowsFromSheet_(rawSheet) {
  const values = rawSheet.getDataRange().getValues();
  if (values.length < 2) {
    return 0;
  }

  const headers = values[0].map((h) => String(h).trim());
  const emailIdx = findHeaderIndex_(headers, ['Email Address', 'Email']);
  if (emailIdx === -1) {
    return 0;
  }

  let deleted = 0;
  for (let r = values.length - 1; r >= 1; r--) {
    const email = String(values[r][emailIdx] || '').trim().toLowerCase();
    if (SEED_EMAIL_SET.has(email)) {
      rawSheet.deleteRow(r + 1);
      deleted++;
    }
  }
  return deleted;
}

/**
 * Matches a sample record field to a Form Responses 1 column header.
 * @param {string} header
 * @param {Object} record
 * @return {*}
 */
function resolveSampleValueForHeader_(header, record) {
  if (Object.prototype.hasOwnProperty.call(record, header)) {
    return record[header];
  }
  const lower = header.toLowerCase();
  for (const key of Object.keys(record)) {
    if (lower.startsWith(key.toLowerCase())) {
      return record[key];
    }
  }
  return '';
}

/**
 * Returns 9 sample form response objects (8 unique after deduplication):
 * - Duplicate Email + Employer + Role (older vs newer)
 * - Multiple employers from the same student
 * - Multiple entries sharing the same Employer/Org (MedEx, Northwestern Medicine, Saint Francis Hospital)
 * - Anonymous volunteer (with skipped compensation + PII to test masking)
 * - Out-of-state multi-state EMT license + custom "Other" employer
 * - Event standby PRN role
 * @return {Array<Object>}
 */
function buildDevSampleRecords_() {
  const now = Date.now();
  const daysAgo = (d) => new Date(now - d * 24 * 60 * 60 * 1000);

  return [
    // 1. Earlier submission from Maya for MedEx (should be superseded by #2)
    {
      'Timestamp': daysAgo(10),
      'Email Address': 'maya.patel2026@u.northwestern.edu',
      'Would you be open to being contacted': 'Yes - via the contact info I provide in the next section',
      'Preferred Name (First, Last)': 'Maya Patel',
      'Preferred Contact Information / Blurb': 'Email me at maya.patel2026@u.northwestern.edu.',
      'Northwestern Class / Graduation Year': 2026,
      'Credentials Currently Held': 'NREMT EMT-B License, IL EMT-B State License (IDPH)',
      'Do you hold an Out-of-State EMT License?': 'No',
      'Which Out-of-State EMT License(s)': '',
      'Role / Position Title': 'EMT-Basic',
      'Employer / Organization Name': 'MedEx Ambulance',
      'Primary Type of Calls / Work Handled': 'Interfacility Transport (IFT / Dialysis / Discharges)',
      'Primary Station, Garage, or Hospital Site': 'Skokie, IL: MedEx Skokie Station',
      'EMS System / Region Entry Required': 'Region X (North Suburban - Evanston, Highland Park, St. Francis, etc.)',
      'Dates of Employment / Volunteer Service': '06/2025 - Present',
      'Type of Employment / Experience': 'On-Campus / During the School Year',
      'Employment Status': 'Paid - Part-Time',
      'Starting Base Pay ($ / hour)': 19.0,
      'Pay Differentials & Bonuses': 'None / Base hourly only',
      'Scheduling Flexibility for Students': 'Moderately flexible (Set availability submitted monthly)',
      'Transportation / Commute from Northwestern Campus': 'Requires Personal Car / Rideshare',
      'Typical Shift Lengths': '12 Hours',
      'How did you apply?': 'Company careers website',
      'Interview & Hiring Stages': 'Quick phone screening (< 20 mins), Practical BLS skill test / Driving assessment',
      'Administrative & Recruiter Responsiveness': 3,
      'Orientation Duration and Scheduling': 'Paid 1-week orientation.',
      'Skills Regularly Performed': 'Ambulance driving (Non-emergency), BLS assessment & vital signs, Stretcher operation & physical patient transfers',
      'Clinical Acuity': 2,
      'Company Culture & Management': 'Older draft before raise.',
      'Value for Pre-Health / Professional Goals': 'Older draft.',
      'Insider Advice & Warnings for Applicants': '',
      'Let us know how long this form took to complete (in minutes)': 6,
      'Please give feedback': '',
    },

    // 2. Updated submission from Maya for MedEx (wins over #1; shares MedEx section with #3)
    {
      'Timestamp': daysAgo(3),
      'Email Address': 'maya.patel2026@u.northwestern.edu',
      'Would you be open to being contacted': 'Yes - via the contact info I provide in the next section',
      'Preferred Name (First, Last)': 'Maya Patel',
      'Preferred Contact Information / Blurb': 'Feel free to email me at maya.patel2026@u.northwestern.edu or connect on LinkedIn (linkedin.com/in/mayapatel-nu). Happy to chat about MedEx hiring, Region X testing, or balancing 12s with organic chemistry!',
      'Northwestern Class / Graduation Year': 2026,
      'Credentials Currently Held': 'NREMT EMT-B License, IL EMT-B State License (IDPH)',
      'Do you hold an Out-of-State EMT License?': 'No',
      'Which Out-of-State EMT License(s)': '',
      'Role / Position Title': 'EMT-Basic',
      'Employer / Organization Name': 'MedEx Ambulance',
      'Primary Type of Calls / Work Handled': 'Interfacility Transport (IFT / Dialysis / Discharges), 911 Emergency Response',
      'Primary Station, Garage, or Hospital Site': 'Skokie, IL: MedEx Skokie Station',
      'EMS System / Region Entry Required': 'Region X (North Suburban - Evanston, Highland Park, St. Francis, etc.)',
      'Dates of Employment / Volunteer Service': '06/2025 - Present',
      'Type of Employment / Experience': 'On-Campus / During the School Year',
      'Employment Status': 'Paid - Part-Time',
      'Starting Base Pay ($ / hour)': 20.5,
      'Pay Differentials & Bonuses': 'Night shift differential, Weekend differential, Overtime readily available',
      'Scheduling Flexibility for Students': 'Moderately flexible (Set availability submitted monthly)',
      'Transportation / Commute from Northwestern Campus': 'Requires Personal Car / Rideshare',
      'Typical Shift Lengths': '10 Hours, 12 Hours',
      'How did you apply?': 'Company careers website, Referral from current employee / NEMO alum',
      'Interview & Hiring Stages': 'Quick phone screening (< 20 mins), In-person interview, Practical BLS skill test / Driving assessment',
      'Administrative & Recruiter Responsiveness': 4,
      'Orientation Duration and Scheduling': 'Paid 1-week classroom orientation (Mon–Fri, 9am–5pm) followed by 3 ride-along field training shifts. Classroom week is only held once a month, so plan to onboard over summer or break.',
      'Skills Regularly Performed': 'Ambulance driving (Non-emergency), BLS assessment & vital signs, Oxygen delivery & airway adjuncts (BVM, CPAP), Stretcher operation & physical patient transfers, Electronic PCR charting (iPads / Toughbooks)',
      'Clinical Acuity': 3,
      'Company Culture & Management': 'Lots of NU, Loyola, and UIC pre-meds work here, so partner morale is high and people understand exam weeks. Supervisors are reasonable if you submit availability on time. Trucks have Stryker power-loaders on most BLS rigs.',
      'Value for Pre-Health / Professional Goals': 'Great for getting comfortable taking vitals, talking to complex patients, and reading discharge summaries. Between dialysis runs you sometimes get 30–60 minutes to study Anki, though weekends can run nonstop.',
      'Insider Advice & Warnings for Applicants': 'Study the Region X SOP protocol summary before your skills check, and try to get a current NEMO member to put your name down as a referral—HR calls back way faster.',
      'Let us know how long this form took to complete (in minutes)': 7,
      'Please give feedback': 'Skips worked smoothly.',
    },

    // 3. Second student at MedEx Ambulance (different station & PRN -> groups with Maya in MedEx section)
    {
      'Timestamp': daysAgo(2),
      'Email Address': 'liam.oconnor2027@u.northwestern.edu',
      'Would you be open to being contacted': 'Yes - via the contact info I provide in the next section',
      'Preferred Name (First, Last)': "Liam O'Connor",
      'Preferred Contact Information / Blurb': 'Reach out at liam.oconnor2027@u.northwestern.edu if you want tips on working PRN out of the Chicago garage without a car!',
      'Northwestern Class / Graduation Year': 2027,
      'Credentials Currently Held': 'NREMT EMT-B License, IL EMT-B State License (IDPH)',
      'Do you hold an Out-of-State EMT License?': 'No',
      'Which Out-of-State EMT License(s)': '',
      'Role / Position Title': 'EMT-Basic',
      'Employer / Organization Name': 'MedEx Ambulance',
      'Primary Type of Calls / Work Handled': 'Interfacility Transport (IFT / Dialysis / Discharges), Special Events / Large Gathering Standby (Marathons, Concerts, Games)',
      'Primary Station, Garage, or Hospital Site': 'Chicago, IL: MedEx North Side Garage',
      'EMS System / Region Entry Required': 'Region XI (Chicago - UCMC, Northwestern, Illinois Masonic, etc.)',
      'Dates of Employment / Volunteer Service': '09/2025 - Present',
      'Type of Employment / Experience': 'On-Campus / During the School Year',
      'Employment Status': 'Paid - Per Diem / PRN',
      'Starting Base Pay ($ / hour)': 20.0,
      'Pay Differentials & Bonuses': 'Weekend differential, Run / Call bonus (flat rate per run)',
      'Scheduling Flexibility for Students': 'Highly flexible (Self-scheduling/PRN, week-by-week shift pickups)',
      'Transportation / Commute from Northwestern Campus': 'Public Transit accessible (CTA Purple Line / Metra / Pace)',
      'Typical Shift Lengths': '8 Hours, 12 Hours',
      'How did you apply?': 'Direct email / Call to HR / Recruiter',
      'Interview & Hiring Stages': 'Quick phone screening (< 20 mins), Practical BLS skill test / Driving assessment',
      'Administrative & Recruiter Responsiveness': 4,
      'Orientation Duration and Scheduling': 'Paid 1-week classroom week over winter break plus two 12-hour FTO rides; after clearing probation I switched to PRN.',
      'Skills Regularly Performed': 'Ambulance driving (Non-emergency), BLS assessment & vital signs, Stretcher operation & physical patient transfers, Electronic PCR charting (iPads / Toughbooks)',
      'Clinical Acuity': 2,
      'Company Culture & Management': 'Chill weekend crews and steady call volume. Dispatch can occasionally hold you 30 minutes past end-of-shift on late hospital discharges, so do not schedule an evening class right after.',
      'Value for Pre-Health / Professional Goals': 'Solid steady clinical hours with zero conflict during finals week since PRN only asks for 2 shifts a month.',
      'Insider Advice & Warnings for Applicants': 'Ask HR if you can start as Region XI if you want Chicago hospital discharges, or Region X if you live closer to Evanston.',
      'Let us know how long this form took to complete (in minutes)': 6,
      'Please give feedback': '',
    },

    // 4. Second distinct experience from Maya (Northwestern Medicine ER Tech)
    {
      'Timestamp': daysAgo(2),
      'Email Address': 'maya.patel2026@u.northwestern.edu',
      'Would you be open to being contacted': 'Yes - via the contact info I provide in the next section',
      'Preferred Name (First, Last)': 'Maya Patel',
      'Preferred Contact Information / Blurb': 'Reach out at maya.patel2026@u.northwestern.edu if you are deciding between ambulance IFT vs. hospital ER tech!',
      'Northwestern Class / Graduation Year': 2026,
      'Credentials Currently Held': 'NREMT EMT-B License, IL EMT-B State License (IDPH), Certified Phlebotomy Technician / Phlebotomy Trained',
      'Do you hold an Out-of-State EMT License?': 'No',
      'Which Out-of-State EMT License(s)': '',
      'Role / Position Title': 'Emergency Department Tech (ER Tech)',
      'Employer / Organization Name': 'Northwestern Medicine',
      'Primary Type of Calls / Work Handled': 'Emergency Department / Trauma Bay',
      'Primary Station, Garage, or Hospital Site': 'Chicago, IL: Northwestern Memorial Hospital ED',
      'EMS System / Region Entry Required': 'Not Applicable (Hospital / Clinic role without EMS testing)',
      'Dates of Employment / Volunteer Service': '06/2024 - 09/2024',
      'Type of Employment / Experience': 'Summer Experience On-Campus / In the greater NU-Chicago area',
      'Employment Status': 'Paid - Per Diem / PRN',
      'Starting Base Pay ($ / hour)': 22.75,
      'Pay Differentials & Bonuses': 'Night shift differential, Weekend differential, Experience-based raise steps',
      'Scheduling Flexibility for Students': 'Highly flexible (Self-scheduling/PRN, week-by-week shift pickups)',
      'Transportation / Commute from Northwestern Campus': 'Public Transit accessible (CTA Purple Line / Metra / Pace)',
      'Typical Shift Lengths': '12 Hours',
      'How did you apply?': 'Company careers website, Referral from current employee / NEMO alum',
      'Interview & Hiring Stages': 'Quick phone screening (< 20 mins), Formal virtual interview, In-person interview',
      'Administrative & Recruiter Responsiveness': 3,
      'Orientation Duration and Scheduling': 'Paid 2-week hospital + unit onboarding (weekday mornings) plus 4 weeks with an assigned preceptor on 12-hour shifts. Best started in June so you finish orientation before Fall quarter.',
      'Skills Regularly Performed': 'BLS assessment & vital signs, Phlebotomy / Peripheral blood draws, 12-Lead EKG placement & rhythm checks, IV insertion, Trauma bay resuscitation / CPR / Code participation',
      'Clinical Acuity': 5,
      'Company Culture & Management': 'Fast-paced Level 1 trauma center where nurses and residents genuinely rely on techs for EKGs, IVs, and CPR during codes. Very supportive team if you take initiative.',
      'Value for Pre-Health / Professional Goals': 'Unmatched clinical exposure and physician/resident networking; zero downtime to study on shift, so PRN scheduling during the quarter (2 shifts/month) is key.',
      'Insider Advice & Warnings for Applicants': 'Apply 2–3 months before summer—NM HR background checks and employee health clearance take 4–6 weeks.',
      'Let us know how long this form took to complete (in minutes)': 6,
      'Please give feedback': '',
    },

    // 5. Second student at Northwestern Medicine (Patient Care Tech -> shares Northwestern Medicine section)
    {
      'Timestamp': daysAgo(1),
      'Email Address': 'sofia.martinez2026@u.northwestern.edu',
      'Would you be open to being contacted': 'Yes - via the contact info I provide in the next section',
      'Preferred Name (First, Last)': 'Sofia Martinez',
      'Preferred Contact Information / Blurb': 'Email sofia.martinez2026@u.northwestern.edu to chat about inpatient PCT roles at NM or working night shifts during the school year.',
      'Northwestern Class / Graduation Year': 2026,
      'Credentials Currently Held': 'Certified Nursing Assistant (CNA), NREMT EMT-B License',
      'Do you hold an Out-of-State EMT License?': 'No',
      'Which Out-of-State EMT License(s)': '',
      'Role / Position Title': 'Patient Care Tech (PCT)',
      'Employer / Organization Name': 'Northwestern Medicine',
      'Primary Type of Calls / Work Handled': 'Hospital Inpatient / Floor Care',
      'Primary Station, Garage, or Hospital Site': 'Chicago, IL: Northwestern Memorial Hospital (Cardiology Telemetry)',
      'EMS System / Region Entry Required': 'Not Applicable (Hospital / Clinic role without EMS testing)',
      'Dates of Employment / Volunteer Service': '06/2025 - Present',
      'Type of Employment / Experience': 'On-Campus / During the School Year',
      'Employment Status': 'Paid - Part-Time',
      'Starting Base Pay ($ / hour)': 21.25,
      'Pay Differentials & Bonuses': 'Night shift differential, Weekend differential, Experience-based raise steps',
      'Scheduling Flexibility for Students': 'Moderately flexible (Set availability submitted monthly)',
      'Transportation / Commute from Northwestern Campus': 'Public Transit accessible (CTA Purple Line / Metra / Pace)',
      'Typical Shift Lengths': '12 Hours',
      'How did you apply?': 'Company careers website, Job fair',
      'Interview & Hiring Stages': 'Quick phone screening (< 20 mins), In-person interview',
      'Administrative & Recruiter Responsiveness': 4,
      'Orientation Duration and Scheduling': 'Paid 2-week central CNA/PCT training followed by 3 weeks of floor orientation with a preceptor. Unit manager was willing to start me right after finals.',
      'Skills Regularly Performed': 'BLS assessment & vital signs, Phlebotomy / Peripheral blood draws, 12-Lead EKG placement & rhythm checks, Electronic PCR charting (iPads / Toughbooks)',
      'Clinical Acuity': 4,
      'Company Culture & Management': 'Floor nurses appreciate PCTs who are proactive with morning vitals and blood glucose checks. Management respects exam schedules if you swap shifts in advance.',
      'Value for Pre-Health / Professional Goals': 'Great long-term patient relationships and plenty of conversations with attending cardiologists and fellows during rounds.',
      'Insider Advice & Warnings for Applicants': 'Even if you have an EMT-B, check whether the specific floor listing requires CNA certification or accepts EMT-B equivalents before applying.',
      'Let us know how long this form took to complete (in minutes)': 7,
      'Please give feedback': '',
    },

    // 6. Anonymous Medical Volunteer at Saint Francis Hospital (shares section with #7)
    {
      'Timestamp': daysAgo(5),
      'Email Address': 'alex.chen2027@u.northwestern.edu',
      'Would you be open to being contacted': 'No - prefer to keep my submission informational only and remain anonymous',
      'Preferred Name (First, Last)': 'Alex Chen (SHOULD BE MASKED)',
      'Preferred Contact Information / Blurb': 'Should not be published when anonymous!',
      'Northwestern Class / Graduation Year': 2027,
      'Credentials Currently Held': 'AHA Basic Life Support Instructor (CPR Class Teacher)',
      'Do you hold an Out-of-State EMT License?': 'No',
      'Which Out-of-State EMT License(s)': '',
      'Role / Position Title': 'Medical Volunteer',
      'Employer / Organization Name': 'Saint Francis Hospital',
      'Primary Type of Calls / Work Handled': 'Hospital Inpatient / Floor Care, Emergency Department / Trauma Bay',
      'Primary Station, Garage, or Hospital Site': 'Evanston, IL: Ascension Saint Francis Hospital',
      'EMS System / Region Entry Required': 'Not Applicable (Hospital / Clinic role without EMS testing)',
      'Dates of Employment / Volunteer Service': '01/2025 - Present',
      'Type of Employment / Experience': 'On-Campus / During the School Year',
      'Employment Status': 'Volunteer / Unpaid',
      'Starting Base Pay ($ / hour)': '',
      'Pay Differentials & Bonuses': '',
      'Scheduling Flexibility for Students': 'Highly flexible (Self-scheduling/PRN, week-by-week shift pickups)',
      'Transportation / Commute from Northwestern Campus': 'Public Transit accessible (CTA Purple Line / Metra / Pace)',
      'Typical Shift Lengths': 'Variable / Event-based',
      'How did you apply?': 'Direct email / Call to HR / Recruiter',
      'Interview & Hiring Stages': 'Quick phone screening (< 20 mins), In-person interview',
      'Administrative & Recruiter Responsiveness': 4,
      'Orientation Duration and Scheduling': 'Self-paced online compliance modules plus one 3-hour weekend hospital tour and badge pickup—very easy to fit around classes.',
      'Skills Regularly Performed': 'BLS assessment & vital signs',
      'Clinical Acuity': 3,
      'Company Culture & Management': 'Volunteer coordinator is super understanding around midterms and breaks. Mostly helping stock rooms, escort families, and comfort ED patients—lots of NU premeds volunteer here.',
      'Value for Pre-Health / Professional Goals': 'Easy way to get consistent clinical volunteering right near Evanston campus via the Purple Line/Pace 213 before you finish EMT-B licensing.',
      'Insider Advice & Warnings for Applicants': 'Ask specifically for Emergency Department placement on your volunteer intake form; otherwise you may get placed at the front lobby desk.',
      'Let us know how long this form took to complete (in minutes)': 5,
      'Please give feedback': '',
    },

    // 7. Second Medical Volunteer at Saint Francis Hospital (Named & contactable)
    {
      'Timestamp': daysAgo(1),
      'Email Address': 'ethan.kim2028@u.northwestern.edu',
      'Would you be open to being contacted': 'Yes - via the contact info I provide in the next section',
      'Preferred Name (First, Last)': 'Ethan Kim',
      'Preferred Contact Information / Blurb': 'Email ethan.kim2028@u.northwestern.edu if you want help finding the Saint Francis volunteer application contact or ED shift tips!',
      'Northwestern Class / Graduation Year': 2028,
      'Credentials Currently Held': 'NREMT EMT-B License',
      'Do you hold an Out-of-State EMT License?': 'No',
      'Which Out-of-State EMT License(s)': '',
      'Role / Position Title': 'Medical Volunteer',
      'Employer / Organization Name': 'Saint Francis Hospital',
      'Primary Type of Calls / Work Handled': 'Emergency Department / Trauma Bay',
      'Primary Station, Garage, or Hospital Site': 'Evanston, IL: Ascension Saint Francis Hospital ED',
      'EMS System / Region Entry Required': 'Not Applicable (Hospital / Clinic role without EMS testing)',
      'Dates of Employment / Volunteer Service': '09/2025 - Present',
      'Type of Employment / Experience': 'On-Campus / During the School Year',
      'Employment Status': 'Volunteer / Unpaid',
      'Starting Base Pay ($ / hour)': '',
      'Pay Differentials & Bonuses': '',
      'Scheduling Flexibility for Students': 'Moderately flexible (Set availability submitted monthly)',
      'Transportation / Commute from Northwestern Campus': 'Public Transit accessible (CTA Purple Line / Metra / Pace)',
      'Typical Shift Lengths': 'Variable / Event-based',
      'How did you apply?': 'Referral from current employee / NEMO alum, Direct email / Call to HR / Recruiter',
      'Interview & Hiring Stages': 'In-person interview',
      'Administrative & Recruiter Responsiveness': 5,
      'Orientation Duration and Scheduling': 'One 2-hour afternoon orientation and TB/immunization clearance; took about 2 weeks end-to-end before starting weekly 4-hour ED shifts.',
      'Skills Regularly Performed': 'BLS assessment & vital signs, Stretcher operation & physical patient transfers',
      'Clinical Acuity': 4,
      'Company Culture & Management': 'Because St. Francis is a Level 1 trauma center, the ED gets genuinely busy on Friday/Saturday evenings. Charge nurses let attentive volunteers observe trauma bays and resuscitations from the doorway.',
      'Value for Pre-Health / Professional Goals': 'Great low-commitment clinical volunteering (4 hrs/week) with real ambulance-to-ED handoff exposure right down Ridge Ave.',
      'Insider Advice & Warnings for Applicants': 'Weekend evening shifts (4pm–8pm) see way more EMS traffic than weekday mornings.',
      'Let us know how long this form took to complete (in minutes)': 5,
      'Please give feedback': '',
    },

    // 8. Out-of-State EMT-B with two state licenses + custom "Other" employer
    {
      'Timestamp': daysAgo(4),
      'Email Address': 'jordan.rivera2025@u.northwestern.edu',
      'Would you be open to being contacted': 'Yes - via the contact info I provide in the next section',
      'Preferred Name (First, Last)': 'Jordan Rivera',
      'Preferred Contact Information / Blurb': 'Email me at jordan.rivera2025@u.northwestern.edu — happy to talk about transferring NREMT reciprocity between states or working full-time 911 over the summer!',
      'Northwestern Class / Graduation Year': 2025,
      'Credentials Currently Held': 'NREMT EMT-B License, Out-of-State EMT-B License',
      'Do you hold an Out-of-State EMT License?': 'Yes',
      'Which Out-of-State EMT License(s)': 'California, Wisconsin',
      'Role / Position Title': 'EMT-Basic',
      'Employer / Organization Name': 'Bell Ambulance (Milwaukee 911)',
      'Primary Type of Calls / Work Handled': '911 Emergency Response, Interfacility Transport (IFT / Dialysis / Discharges)',
      'Primary Station, Garage, or Hospital Site': 'Milwaukee, WI: Bell South Station',
      'EMS System / Region Entry Required': 'Wisconsin DHS / Milwaukee County EMS',
      'Dates of Employment / Volunteer Service': '06/2025 - 09/2025',
      'Type of Employment / Experience': 'Summer Experience Off-Campus / Out of State',
      'Employment Status': 'Paid - Full-Time',
      'Starting Base Pay ($ / hour)': 21.0,
      'Pay Differentials & Bonuses': 'Night shift differential, Overtime readily available',
      'Scheduling Flexibility for Students': 'Unaccommodating for student schedules (Only feasible during the summer)',
      'Transportation / Commute from Northwestern Campus': 'Requires Personal Car / Rideshare',
      'Typical Shift Lengths': '12 Hours, 24 Hours',
      'How did you apply?': 'Company careers website, Direct email / Call to HR / Recruiter',
      'Interview & Hiring Stages': 'Quick phone screening (< 20 mins), Formal virtual interview, Practical BLS skill test / Driving assessment',
      'Administrative & Recruiter Responsiveness': 5,
      'Orientation Duration and Scheduling': 'Paid 2-week academy (Mon–Fri, 8am–4pm) covering EVOC driving and Milwaukee County protocols, followed by 4 field training shifts. Only realistic for summer full-time.',
      'Skills Regularly Performed': 'Ambulance driving (Non-emergency), Emergency driving (Lights & sirens), BLS assessment & vital signs, Oxygen delivery & airway adjuncts (BVM, CPAP), Stretcher operation & physical patient transfers, Electronic PCR charting (iPads / Toughbooks)',
      'Clinical Acuity': 4,
      'Company Culture & Management': 'Solid mix of career EMTs and summer college students. Busy urban 911 volume with power cots in newer units, though some older backup trucks still use manual stretchers.',
      'Value for Pre-Health / Professional Goals': 'Huge confidence boost running primary 911 assessments and giving radio reports to trauma centers. Almost no study downtime on day shifts.',
      'Insider Advice & Warnings for Applicants': 'Start your state license reciprocity application 6–8 weeks before summer—Wisconsin DHS turned mine around in 10 days with NREMT, whereas California took over a month.',
      'Let us know how long this form took to complete (in minutes)': 8,
      'Please give feedback': 'Multi-state checkbox made listing CA + WI clean.',
    },

    // 9. Special Events Standby EMT-B (PRN during school year)
    {
      'Timestamp': daysAgo(1),
      'Email Address': 'priya.nair2028@u.northwestern.edu',
      'Would you be open to being contacted': 'Yes - via the contact info I provide in the next section',
      'Preferred Name (First, Last)': 'Priya Nair',
      'Preferred Contact Information / Blurb': 'Message me on GroupMe or email priya.nair2028@u.northwestern.edu if you want info on working concerts, marathons, and NU game standbys!',
      'Northwestern Class / Graduation Year': 2028,
      'Credentials Currently Held': 'NREMT EMT-B License, IL EMT-B State License (IDPH)',
      'Do you hold an Out-of-State EMT License?': 'No',
      'Which Out-of-State EMT License(s)': '',
      'Role / Position Title': 'EMT-Basic',
      'Employer / Organization Name': 'Event Medical Solutions',
      'Primary Type of Calls / Work Handled': 'Special Events / Large Gathering Standby (Marathons, Concerts, Games)',
      'Primary Station, Garage, or Hospital Site': 'Chicago, IL: United Center / Soldier Field / Grant Park',
      'EMS System / Region Entry Required': 'Region XI (Chicago - UCMC, Northwestern, Illinois Masonic, etc.)',
      'Dates of Employment / Volunteer Service': '09/2025 - Present',
      'Type of Employment / Experience': 'On-Campus / During the School Year',
      'Employment Status': 'Paid - Per Diem / PRN',
      'Starting Base Pay ($ / hour)': 23.0,
      'Pay Differentials & Bonuses': 'Weekend differential',
      'Scheduling Flexibility for Students': 'Highly flexible (Self-scheduling/PRN, week-by-week shift pickups)',
      'Transportation / Commute from Northwestern Campus': 'Public Transit accessible (CTA Purple Line / Metra / Pace)',
      'Typical Shift Lengths': 'Variable / Event-based',
      'How did you apply?': 'Referral from current employee / NEMO alum, Job fair',
      'Interview & Hiring Stages': 'Quick phone screening (< 20 mins), Hired without formal interview',
      'Administrative & Recruiter Responsiveness': 4,
      'Orientation Duration and Scheduling': 'Short 3-hour online onboarding and uniform pickup at the Chicago office; super easy to complete during the first week of the quarter.',
      'Skills Regularly Performed': 'BLS assessment & vital signs, Oxygen delivery & airway adjuncts (BVM, CPAP), Paper PCR charting',
      'Clinical Acuity': 2,
      'Company Culture & Management': 'Very relaxed and student-friendly—you sign up on an app only for the games/concerts that fit your schedule. Great side income without burning out.',
      'Value for Pre-Health / Professional Goals': 'Mostly dehydration, minor trauma, and intoxication calls—less rigorous than 911/ED, but awesome for keeping your skills active during heavy coursework quarters.',
      'Insider Advice & Warnings for Applicants': 'Pick up big festival or marathon shifts early on the portal—they fill within a few hours of posting.',
      'Let us know how long this form took to complete (in minutes)': 5,
      'Please give feedback': '',
    },
  ];
}
