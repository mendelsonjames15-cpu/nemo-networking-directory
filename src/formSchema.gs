/**
 * Declarative schema for the NEMO Networking Directory Input Form.
 * Auto-synced from the DEV Google Form by formSync.gs.
 */
const FORM_SCHEMA = {
  "title": "Nemo Networking Directory Input Form",
  "description": "Responses from this form will be added to the NEMO Networking Directory, a view-only Google Doc shared with @u.northwestern.edu students as a resource for finding EMS jobs and medical volunteering connections.\n\nEstimated time: 5–8 minutes.\n\nPlease share a candid, balanced picture of your experience (pros and cons). You can choose to include contact info for networking or keep your submission completely anonymous.\n\nFormatting tip: Questions that need a specific format include an \"e.g., ...\" example right underneath them—please match those formats (especially dates, hourly pay, and your contact blurb) so we can generate your directory entry cleanly.\n\nThank you for contributing to the NEMO community!",
  "settings": {
    "collectEmail": true,
    "allowResponseEdits": true,
    "showProgressBar": true,
    "showLinkToRespondAgain": true,
    "confirmationMessage": "Thank you for contributing to the NEMO Networking Directory! If you have another EMT, ER tech, or medical volunteer experience to share, please submit another response using the link below."
  },
  "items": [
    {
      "type": "MULTIPLE_CHOICE",
      "title": "Would you be open to being contacted by other NEMO members for networking or advice?",
      "helpText": "We collect emails solely to verify that only NU students are filling this out. If you choose to remain anonymous, your email and identifying info will not be shared.",
      "required": true,
      "choices": [
        "Yes - via the contact info I provide in the next section",
        "No - prefer to keep my submission informational only and remain anonymous"
      ],
      "choiceRoutes": {
        "No - prefer to keep my submission informational only and remain anonymous": "Academic Background & Credentials"
      }
    },
    {
      "type": "PAGE_BREAK",
      "title": "Networking & Contact Info"
    },
    {
      "type": "TEXT",
      "title": "Preferred Name (First, Last)",
      "helpText": "How you'd like your name displayed in the directory.",
      "required": false
    },
    {
      "type": "PARAGRAPH",
      "title": "Preferred Contact Information / Blurb",
      "helpText": "Write in the 1st person exactly as you'd like it to appear in the directory (e.g., \"Feel free to email me at netid@u.northwestern.edu or connect on LinkedIn (url). Happy to chat about hiring and balancing shifts with pre-med classes!\").",
      "required": false
    },
    {
      "type": "PAGE_BREAK",
      "title": "Academic Background & Credentials"
    },
    {
      "type": "TEXT",
      "title": "Northwestern Class / Graduation Year",
      "helpText": "e.g., 2026",
      "required": false,
      "validation": {
        "kind": "NUMBER",
        "helpText": "Please enter in year format"
      }
    },
    {
      "type": "CHECKBOX",
      "title": "Credentials Currently Held",
      "required": true,
      "showOtherOption": true,
      "choices": [
        "NREMT EMT-B License",
        "IL EMT-B State License (IDPH)",
        "Out-of-State EMT-B License",
        "AHA Basic Life Support Instructor (CPR Class Teacher)",
        "Certified Nursing Assistant (CNA)",
        "Certified Medical Assistant (CMA / CCMA)",
        "Certified Phlebotomy Technician / Phlebotomy Trained"
      ]
    },
    {
      "type": "MULTIPLE_CHOICE",
      "title": "Do you hold an Out-of-State EMT License?",
      "required": true,
      "choices": [
        "Yes",
        "No"
      ],
      "choiceRoutes": {
        "No": "Organization & Role Details"
      }
    },
    {
      "type": "PAGE_BREAK",
      "title": "Out-of-State EMT License Details",
      "helpText": "Your Illinois (IL) license status was already recorded in the previous section, so Illinois is not listed below."
    },
    {
      "type": "CHECKBOX",
      "title": "Which Out-of-State EMT License(s) do you hold? (Select all that apply)",
      "helpText": "Select every state where you hold an active EMT license (full state names). Illinois is excluded because it was recorded in the previous question.",
      "required": true,
      "choices": [
        "Alabama",
        "Alaska",
        "Arizona",
        "Arkansas",
        "California",
        "Colorado",
        "Connecticut",
        "Delaware",
        "District of Columbia",
        "Florida",
        "Georgia",
        "Hawaii",
        "Idaho",
        "Indiana",
        "Iowa",
        "Kansas",
        "Kentucky",
        "Louisiana",
        "Maine",
        "Maryland",
        "Massachusetts",
        "Michigan",
        "Minnesota",
        "Mississippi",
        "Missouri",
        "Montana",
        "Nebraska",
        "Nevada",
        "New Hampshire",
        "New Jersey",
        "New Mexico",
        "New York",
        "North Carolina",
        "North Dakota",
        "Ohio",
        "Oklahoma",
        "Oregon",
        "Pennsylvania",
        "Rhode Island",
        "South Carolina",
        "South Dakota",
        "Tennessee",
        "Texas",
        "Utah",
        "Vermont",
        "Virginia",
        "Washington",
        "West Virginia",
        "Wisconsin",
        "Wyoming"
      ]
    },
    {
      "type": "PAGE_BREAK",
      "title": "Organization & Role Details"
    },
    {
      "type": "MULTIPLE_CHOICE",
      "title": "Role / Position Title",
      "required": true,
      "showOtherOption": true,
      "choices": [
        "EMT-Basic",
        "Advanced EMT / Paramedic",
        "Emergency Department Tech (ER Tech)",
        "Patient Care Tech (PCT)",
        "Outpatient Role / Medical Assistant (MA)",
        "Medical Volunteer"
      ]
    },
    {
      "type": "MULTIPLE_CHOICE",
      "title": "Employer / Organization Name",
      "required": true,
      "showOtherOption": true,
      "choices": [
        "Superior Ambulance",
        "MedEx Ambulance",
        "Lifeline Ambulance",
        "Elite Ambulance",
        "Event Medical Solutions",
        "Endeavor Health (Evanston, Skokie, Glenbrook)",
        "Saint Francis Hospital",
        "University of Chicago Medicine",
        "Northwestern Medicine"
      ]
    },
    {
      "type": "CHECKBOX",
      "title": "Primary Type of Calls / Work Handled",
      "required": true,
      "showOtherOption": true,
      "choices": [
        "Interfacility Transport (IFT / Dialysis / Discharges)",
        "911 Emergency Response",
        "Special Events / Large Gathering Standby (Marathons, Concerts, Games)",
        "Hospital Inpatient / Floor Care",
        "Emergency Department / Trauma Bay",
        "Outpatient / Clinic"
      ]
    },
    {
      "type": "TEXT",
      "title": "Primary Station, Garage, or Hospital Site (City, State: Name)",
      "helpText": "e.g., \"Skokie, IL: MedEx Station\" or \"Evanston, IL: Evanston Hospital ER\". If you rotate across multiple sites, list your primary one first or separate with semicolons.",
      "required": true
    },
    {
      "type": "MULTIPLE_CHOICE",
      "title": "EMS System / Region Entry Required (Out Of State Specify System in Other)",
      "required": true,
      "showOtherOption": true,
      "choices": [
        "Region X (North Suburban - Evanston, Highland Park, St. Francis, etc.)",
        "Region XI (Chicago - UCMC, Northwestern, Illinois Masonic, etc.)",
        "Region VIII / Other Chicago Suburban Region",
        "Not Applicable (Hospital / Clinic role without EMS testing)"
      ]
    },
    {
      "type": "TEXT",
      "title": "Dates of Employment / Volunteer Service",
      "helpText": "Format: \"MM/YYYY - Present\" or \"MM/YYYY - MM/YYYY\" (approximate month is fine, e.g., \"06/2025 - Present\").",
      "required": true
    },
    {
      "type": "MULTIPLE_CHOICE",
      "title": "Type of Employment / Experience",
      "required": true,
      "choices": [
        "On-Campus / During the School Year",
        "Summer Experience On-Campus / In the greater NU-Chicago area",
        "Summer Experience Off-Campus / Out of State"
      ]
    },
    {
      "type": "MULTIPLE_CHOICE",
      "title": "Employment Status",
      "required": true,
      "choices": [
        "Paid - Part-Time",
        "Paid - Per Diem / PRN",
        "Paid - Full-Time",
        "Volunteer / Unpaid"
      ],
      "choiceRoutes": {
        "Volunteer / Unpaid": "Scheduling & Logistics"
      }
    },
    {
      "type": "PAGE_BREAK",
      "title": "Compensation (Paid Positions)"
    },
    {
      "type": "TEXT",
      "title": "Starting Base Pay ($ / hour)",
      "helpText": "Enter numerals only (e.g., 19.50).",
      "required": true,
      "validation": {
        "kind": "NUMBER",
        "helpText": "Please enter a valid numeric value."
      }
    },
    {
      "type": "CHECKBOX",
      "title": "Pay Differentials & Bonuses (Select all that apply)",
      "required": false,
      "showOtherOption": true,
      "choices": [
        "Night shift differential",
        "Weekend differential",
        "Run / Call bonus (flat rate per run)",
        "Experience-based raise steps",
        "Overtime readily available",
        "None / Base hourly only"
      ]
    },
    {
      "type": "PAGE_BREAK",
      "title": "Scheduling & Logistics"
    },
    {
      "type": "LIST",
      "title": "Scheduling Flexibility for Students",
      "required": true,
      "choices": [
        "Highly flexible (Self-scheduling/PRN, week-by-week shift pickups)",
        "Moderately flexible (Set availability submitted monthly)",
        "Rigid (Fixed recurring weekly shifts locked during onboarding)",
        "Unaccommodating for student schedules (Only feasible during the summer)"
      ]
    },
    {
      "type": "MULTIPLE_CHOICE",
      "title": "Transportation / Commute from Northwestern Campus",
      "required": true,
      "choices": [
        "Walking / Campus-adjacent",
        "Public Transit accessible (CTA Purple Line / Metra / Pace)",
        "Requires Personal Car / Rideshare"
      ]
    },
    {
      "type": "CHECKBOX",
      "title": "Typical Shift Lengths",
      "required": true,
      "choices": [
        "8 Hours",
        "10 Hours",
        "12 Hours",
        "13 Hours",
        "24 Hours",
        "Variable / Event-based"
      ]
    },
    {
      "type": "PAGE_BREAK",
      "title": "Hiring & Onboarding Process"
    },
    {
      "type": "CHECKBOX",
      "title": "How did you apply? (Select all that apply)",
      "required": true,
      "choices": [
        "Company careers website",
        "Direct email / Call to HR / Recruiter",
        "Referral from current employee / NEMO alum",
        "Job fair"
      ]
    },
    {
      "type": "CHECKBOX",
      "title": "Interview & Hiring Stages (Select all that apply)",
      "required": true,
      "choices": [
        "Quick phone screening (< 20 mins)",
        "Formal virtual interview",
        "In-person interview",
        "Practical BLS skill test / Driving assessment",
        "Hired without formal interview"
      ]
    },
    {
      "type": "SCALE",
      "title": "Administrative & Recruiter Responsiveness",
      "helpText": "How easy and quick was it to communicate with admin during hiring?",
      "required": true,
      "lowerBound": 1,
      "upperBound": 5,
      "leftLabel": "Slow / Needed follow-ups",
      "rightLabel": "Fast & seamless"
    },
    {
      "type": "PARAGRAPH",
      "title": "Orientation Duration and Scheduling",
      "helpText": "Describe how long onboarding/field training took, whether it was paid, and how feasible it is during classes.\n• Example 1: \"Paid 1-week classroom orientation (Mon–Fri, 9am–5pm) followed by 3 ride-along field training shifts. Only held once a month, so it's hard to fit during the school year and works best over summer or break.\"\n• Example 2: \"Self-paced online hospital modules plus two flexible 4-hour weekend skills/shadow shifts—very easy to schedule around classes.\"",
      "required": true
    },
    {
      "type": "PAGE_BREAK",
      "title": "Clinical Exposure, Culture & Advice"
    },
    {
      "type": "CHECKBOX",
      "title": "Skills Regularly Performed (Select all that apply)",
      "required": true,
      "choices": [
        "Ambulance driving (Non-emergency)",
        "Emergency driving (Lights & sirens)",
        "BLS assessment & vital signs",
        "Oxygen delivery & airway adjuncts (BVM, CPAP)",
        "Stretcher operation & physical patient transfers",
        "Phlebotomy / Peripheral blood draws",
        "12-Lead EKG placement & rhythm checks",
        "IV insertion",
        "Trauma bay resuscitation / CPR / Code participation",
        "Electronic PCR charting (iPads / Toughbooks)",
        "Paper PCR charting"
      ]
    },
    {
      "type": "SCALE",
      "title": "Clinical Acuity",
      "required": true,
      "lowerBound": 1,
      "upperBound": 5,
      "leftLabel": "Low acuity (Routine Transfers/Outpatient)",
      "rightLabel": "High acuity (Level 1 Trauma Center)"
    },
    {
      "type": "PARAGRAPH",
      "title": "Company Culture & Management",
      "helpText": "Target 2–4 sentences covering:\n• Partner/coworker morale and whether many NU or college students work here\n• How management treats student employees\n• Equipment quality (e.g., power-loaders vs. manual stretchers)",
      "required": true
    },
    {
      "type": "PARAGRAPH",
      "title": "Value for Pre-Health / Professional Goals",
      "helpText": "Target 2–4 sentences covering:\n• Patient interaction, clinical skills, and physician/provider connections\n• Downtime to study vs. conflicts with classes/student life",
      "required": true
    },
    {
      "type": "PARAGRAPH",
      "title": "Insider Advice & Warnings for Applicants",
      "helpText": "Optional, target 2–4 sentences: e.g., specific people to reach out to, shift-bidding strategies, EMS region test prep tips, or things you wish you knew before starting.",
      "required": false
    },
    {
      "type": "PAGE_BREAK",
      "title": "Optional Feedback"
    },
    {
      "type": "TEXT",
      "title": "Let us know how long this form took to complete (in minutes)",
      "required": false,
      "validation": {
        "kind": "NUMBER",
        "helpText": "Please enter a number"
      }
    },
    {
      "type": "PARAGRAPH",
      "title": "Please give feedback for how this form could be improved (more questions, better wording, etc.)",
      "required": false
    }
  ]
};
