/**
 * Declarative schema for the NEMO Networking Directory Input Form.
 * Extracted from [DEV] Nemo Networking Directory Input Form.
 *
 * Edit this file to add, remove, or reorder sections, questions, options,
 * help text, and validation rules, then run syncFormFromSchema() in formBuilder.gs.
 */
const FORM_SCHEMA = {
  title: 'Nemo Networking Directory Input Form',
  description: [
    'Responses from this form will be added into the NEMO Networking Directory for Northwestern University students (A google document available as view only to @u.northwestern.edu users). This directory will serve as a resource for NEMO members to find EMS related jobs or volunteering connections.',
    '',
    'See our current directory here: Link',
    '',
    'Please give a candid, balanced picture of your experience (pros and cons). You can choose to leave your contact info for people to reach out for networking or remain completely anonymous.',
    '',
    'Please try to match the formatting in the example responses as close as possible.',
    '',
    'Thank you for contributing to the NEMO community!',
  ].join('\n'),

  settings: {
    collectEmail: true,
    allowResponseEdits: true,
    // requireLogin: true, // Uncomment to restrict to Northwestern Workspace domain
  },

  items: [
    // --- Intro / Contact & Credentials ---
    {
      type: 'MULTIPLE_CHOICE',
      title: 'Would you be open to being contacted by other NEMO members for networking or advice?',
      helpText: 'We have to collect emails to verify that only NU students are filling this form out. If you choose to remain anonymous, your email and identifying information will not be shared.',
      required: true,
      choices: [
        'Yes - via the contact info provided below',
        'No - prefer to keep my submission informational only and remain anonymous',
      ],
    },
    {
      type: 'TEXT',
      title: 'Preferred Name (First, Last)',
      helpText: 'Leave blank if you chose anonymous',
      required: false,
    },
    {
      type: 'PARAGRAPH',
      title: 'Preferred Contact Information / Blurb',
      helpText: 'e.g., "Feel free to email me at (email@u.northwestern.edu) or connect on LinkedIn (url). Happy to chat about working at company X!" Leave blank if you chose anonymous',
      required: false,
    },
    {
      type: 'TEXT',
      title: 'Northwestern Class / Graduation Year',
      helpText: 'e.g., 2026',
      required: false,
      validation: {
        kind: 'NUMBER',
        helpText: 'Please enter in year format',
      },
    },
    {
      type: 'CHECKBOX',
      title: 'Credentials Currently Held (Specify Out of State License in Other)',
      required: true,
      showOtherOption: true,
      choices: [
        'NREMT EMT-B License',
        'IL EMT-B State License (IDPH)',
        'Out-of-State EMT-B License',
        'AHA Basic Life Support Instructor (CPR Class Teacher)',
        'Certified Nursing Assistant (CNA)',
        'Certified Medical Assistant (CMA / CCMA)',
        'Certified Phlebotomy Technician / Phlebotomy Trained',
      ],
    },

    // --- Section: Organization & Role Details ---
    {
      type: 'PAGE_BREAK',
      title: 'Organization & Role Details',
    },
    {
      type: 'LIST',
      title: 'Role / Position Title',
      required: true,
      choices: [
        'EMT-Basic',
        'Advanced EMT / Paramedic',
        'Emergency Department Tech (ER Tech)',
        'Patient Care Tech (PCT)',
        'Outpatient Role / Medical Assistant (MA)',
        'Medical Volunteer',
        'Other',
      ],
    },
    {
      type: 'LIST',
      title: 'Employer / Organization Name',
      required: true,
      choices: [
        'Superior Ambulance',
        'MedEx Ambulance',
        'Lifeline Ambulance',
        'Elite Ambulance',
        'Event Medical Solutions',
        'Endeavor Health (Evanston, Skokie, Glenbrook)',
        'Saint Francis Hospital',
        'University of Chicago Medicine',
        'Northwestern Medicine',
        'Other',
      ],
    },
    {
      type: 'CHECKBOX',
      title: 'Primary Type of Calls / Work Handled',
      required: true,
      showOtherOption: true,
      choices: [
        'Interfacility Transport (IFT / Dialysis / Discharges)',
        '911 Emergency Response',
        'Special Events / Large Gathering Standby (Marathons, Concerts, Games)',
        'Hospital Inpatient / Floor Care',
        'Emergency Department / Trauma Bay',
        'Outpatient / Clinic',
      ],
    },
    {
      type: 'TEXT',
      title: 'Primary Station, Garage, or Hospital Site (City, State: Name)',
      helpText: 'e.g., "Skokie, IL: MedEx Station", "Evanston, IL: Evanston Hospital ER"',
      required: true,
    },
    {
      type: 'MULTIPLE_CHOICE',
      title: 'EMS System / Region Entry Required (Out Of State Specify System in Other)',
      required: true,
      showOtherOption: true,
      choices: [
        'Region X (North Suburban - Evanston, Highland Park, St. Francis, etc.)',
        'Region XI (Chicago - UCMC, Northwestern, Illinois Masonic, etc.)',
        'Region VIII / Other Chicago Suburban Region',
        'Not Applicable (Hospital / Clinic role without EMS testing)',
      ],
    },
    {
      type: 'TEXT',
      title: 'Dates of Employment / Volunteer Service',
      helpText: 'Format: "MM/YYYY - Present" or "MM/YYYY - MM/YYYY"',
      required: true,
    },
    {
      type: 'MULTIPLE_CHOICE',
      title: 'Type of Employment / Experience',
      required: true,
      choices: [
        'On-Campus / During the School Year',
        'Summer Experience On-Campus / In the greater NU-Chicago area',
        'Summer Experience Off-Campus / Out of State',
      ],
    },

    // --- Section: Compensation, Scheduling & Logistics ---
    {
      type: 'PAGE_BREAK',
      title: 'Compensation, Scheduling & Logistics',
    },
    {
      type: 'MULTIPLE_CHOICE',
      title: 'Employment Status',
      required: true,
      choices: [
        'Paid - Part-Time',
        'Paid - Per Diem / PRN',
        'Paid - Full-Time',
        'Volunteer / Unpaid',
      ],
    },
    {
      type: 'TEXT',
      title: 'Starting Base Pay ($ / hour)',
      helpText: 'Enter numerals only (e.g., 19.50). If volunteer, enter 0.',
      required: true,
      validation: {
        kind: 'NUMBER',
        helpText: 'Please enter a valid numeric value.',
      },
    },
    {
      type: 'CHECKBOX',
      title: 'Pay Differentials & Bonuses (Select all that apply)',
      required: false,
      showOtherOption: true,
      choices: [
        'Night shift differential',
        'Weekend differential',
        'Run / Call bonus (flat rate per run)',
        'Experience-based raise steps',
        'Overtime readily available',
        'None / Base hourly only',
      ],
    },
    {
      type: 'LIST',
      title: 'Scheduling Flexibility for Students',
      required: true,
      choices: [
        'Highly flexible (Self-scheduling/PRN, week-by-week shift pickups)',
        'Moderately flexible (Set availability submitted monthly)',
        'Rigid (Fixed recurring weekly shifts locked during onboarding)',
        'Unaccommodating for student schedules (Only feasible during the summer)',
      ],
    },
    {
      type: 'MULTIPLE_CHOICE',
      title: 'Transportation / Commute from Northwestern Campus',
      required: true,
      choices: [
        'Walking / Campus-adjacent',
        'Public Transit accessible (CTA Purple Line / Metra / Pace)',
        'Requires Personal Car / Rideshare',
      ],
    },
    {
      type: 'CHECKBOX',
      title: 'Typical Shift Lengths',
      required: true,
      choices: [
        '8 Hours',
        '10 Hours',
        '12 Hours',
        '13 Hours',
        '24 Hours',
        'Variable / Event-based',
      ],
    },

    // --- Section: Hiring & Onboarding Process ---
    {
      type: 'PAGE_BREAK',
      title: 'Hiring & Onboarding Process',
    },
    {
      type: 'CHECKBOX',
      title: 'How did you apply? (Select all that apply)',
      required: true,
      choices: [
        'Company careers website',
        'Direct email / Call to HR / Recruiter',
        'Referral from current employee / NEMO alum',
        'Job fair',
      ],
    },
    {
      type: 'CHECKBOX',
      title: 'Interview & Hiring Stages (Select all that apply)',
      required: true,
      choices: [
        'Quick phone screening (< 20 mins)',
        'Formal virtual interview',
        'In-person interview',
        'Practical BLS skill test / Driving assessment',
        'Hired without formal interview',
      ],
    },
    {
      type: 'SCALE',
      title: 'Administrative & Recruiter Responsiveness',
      helpText: 'How easy and quick was it to communicate with admin during hiring?',
      required: true,
      lowerBound: 1,
      upperBound: 5,
      leftLabel: 'Slow / Needed follow-ups',
      rightLabel: 'Fast & seamless',
    },
    {
      type: 'TEXT',
      title: 'Orientation Duration and Scheduling',
      helpText: 'e.g., "1 week classroom orientation from 9-5 on weekdays, only held monthly", "Flexible 2 day weekend orientation"',
      required: true,
    },

    // --- Section: Clinical Exposure, Culture & Advice ---
    {
      type: 'PAGE_BREAK',
      title: 'Clinical Exposure, Culture & Advice',
    },
    {
      type: 'CHECKBOX',
      title: 'Skills Regularly Performed (Select all that apply)',
      required: true,
      choices: [
        'Ambulance driving (Non-emergency)',
        'Emergency driving (Lights & sirens)',
        'BLS assessment & vital signs',
        'Oxygen delivery & airway adjuncts (BVM, CPAP)',
        'Stretcher operation & physical patient transfers',
        'Phlebotomy / Peripheral blood draws',
        '12-Lead EKG placement & rhythm checks',
        'IV insertion',
        'Trauma bay resuscitation / CPR / Code participation',
        'Electronic PCR charting (iPads / Toughbooks)',
        'Paper PCR charting',
      ],
    },
    {
      type: 'SCALE',
      title: 'Clinical Acuity',
      required: true,
      lowerBound: 1,
      upperBound: 5,
      leftLabel: 'Low acuity (Routine Transfers/Outpatient)',
      rightLabel: 'High acuity (Level 1 Trauma Center)',
    },
    {
      type: 'PARAGRAPH',
      title: 'Company Culture & Management',
      helpText: 'How is partner morale? Do many students (NU or other schools) work here? How does management treat student employees? Is equipment well-maintained (power-loaders vs. manual stretchers)?',
      required: true,
    },
    {
      type: 'PARAGRAPH',
      title: 'Value for Pre-Health / Professional Goals',
      helpText: 'How did this role help your patient interaction skills, clinical hours, physician connections, or med school preparation? Did you get a lot of downtime to study, or did the work conflict with your student life?',
      required: true,
    },
    {
      type: 'PARAGRAPH',
      title: 'Insider Advice & Warnings for Applicants',
      helpText: 'e.g., Specific people to reach out to, shift-bidding strategies, region test prep tips, or things you wish you knew before starting.',
      required: false,
    },

    // --- Section: Optional Feedback ---
    {
      type: 'PAGE_BREAK',
      title: 'Optional Feedback',
    },
    {
      type: 'TEXT',
      title: 'Let us know how long this form took to complete (in minutes)',
      required: false,
      validation: {
        kind: 'NUMBER',
        helpText: 'Please enter a number',
      },
    },
    {
      type: 'PARAGRAPH',
      title: 'Please give feedback for how this form could be improved (more questions, better wording, etc.)',
      required: false,
    },
  ],
};
