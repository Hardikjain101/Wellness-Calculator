/**
 * =============================================================================
 * KM WELLNESS VISIT ELIGIBILITY ENGINE
 * Complete Pediatric KM Eligibility, Audit, Reporting & Timeline System
 * =============================================================================
 * VERSION  : 3.7.0
 * PLATFORM : Google Apps Script (V8 Runtime)
 * CAPACITY : 50,000+ encounter rows
 * =============================================================================
 * DESCRIPTION:
 *   Enterprise-grade Google Apps Script for processing pediatric wellness visit
 *   (KM) eligibility from encounter export data. Produces a full audit-ready
 *   one-row-per-patient report covering eligibility status, KM timelines,
 *   missed milestones, gap/age validation, fluoride logic, and data quality.
 *
 * ENTRY POINTS:
 *   main()               - Run full report on real data
 *   runTestHarness()     - Generate synthetic data and run report
 *   runValidationLog()   - Debug a single patient (set patientId below)
 *   generateSampleOutput()- Alias for runTestHarness()
 *   onOpen()             - Adds KM Eligibility menu to spreadsheet
 *
 * CHANGELOG v3.7.0:
 *   1. COMPLETED KM CONFLICT DETECTION — new buildCompletedKMConflict() scans
 *      future appointments for KMs already completed by the patient. Adds two
 *      output columns: "Completed KM Future Appointment Conflict" and
 *      "Future KM Conflict Date". Uses the existing extractKM() regex engine
 *      and FUTURE_VISIT_TYPES filter; no new detection logic introduced.
 *
 * CHANGELOG v3.6.0:
 *   1. UNIFORM INFANT GAP RULE — 18M milestone now uses the same 1-month gap
 *      rule as all other infant milestones (NB–15M). The previous dual-gap
 *      rule (MAX of 18M birthday, 12M+6mo, 15M+1mo) has been removed.
 *      New standard: NB–18M = 1-month gap; 24M+ = 6-month gap. No exceptions.
 *      calculate18MonthEligibility() removed entirely.
 *
 * CHANGELOG v3.5.0:
 *   1. HOME PHONE — loadRegistryAccounts() now also returns a phone Map keyed
 *      by account number. "Home Phone" column inserted between DOB and
 *      Current Age in the report. Always sourced from the Registry sheet;
 *      encounter data is never used for phone lookups.
 *
 * CHANGELOG v3.4.0:
 *   1. REGISTRY ACTIVE/INACTIVE — Loads the Registry sheet and performs an
 *      exact account-number lookup. Adds "Registry Status" (ACTIVE / INACTIVE)
 *      as the final column. Existing logic, statuses, and filters are untouched.
 *   2. FUTURE KM PLANNING ANALYSIS — Separate from the KM-match validation:
 *      takes the Detected Future KM and calculates its own eligibility date
 *      using the existing engine, then compares against the appointment date.
 *      Outputs: Detected Future KM Eligibility Date, Future KM Planning Status
 *      (VALID FUTURE MILESTONE / FUTURE KM BOOKED TOO EARLY / NO FUTURE KM
 *      DETECTED / INVALID KM TEXT), and Future KM Planning Notes.
 *
 * CHANGELOG v3.3.0:
 *   1. KM MATCHING VALIDATION — A future appointment is only valid when its
 *      Visit Reason contains the SAME KM that is currently due, as detected
 *      by the existing extractKM() regex engine. Date check alone is not
 *      sufficient; both date AND KM must match.
 *   2. NEW OUTPUT COLUMNS — Future Appointment Visit Reason, Detected Future
 *      KM, KM Match Status (MATCHED / WRONG KM / NO KM FOUND /
 *      BEFORE ELIGIBILITY DATE).
 *   3. CONSISTENT KM DETECTION — extractKM() is reused for historical,
 *      current, and future appointments. No separate detection path.
 *
 * CHANGELOG v3.2.0:
 *   1. FUTURE APPOINTMENT VALIDATION — After calculating Current Due KM and
 *      Eligibility Date, the engine now searches all encounters for future
 *      appointments (ANN VISIT or Call in) for the same patient.
 *   2. ELIGIBILITY DATE VALIDATION — A future appointment only satisfies a KM
 *      if its date is ON OR AFTER the KM Eligibility Date.
 *   3. NEW OUTPUT COLUMNS — Future Appointment Found, Future Appointment Date,
 *      Future Appointment Type, Future KM Reserved, Valid Future Appointment,
 *      Scheduling Status, Call Required.
 *   4. SCHEDULING STATUS — Replaces the binary DUE NOW/FUTURE ELIGIBLE with
 *      actionable statuses: DUE NOW - NO APPOINTMENT, DUE NOW - FUTURE
 *      APPOINTMENT EXISTS, DUE NOW - INVALID FUTURE APPOINTMENT, NOT YET
 *      ELIGIBLE, COMPLETED.
 *
 * CHANGELOG v3.1.0:
 *   1. COMPLETED STATUS GATE — KM credit is now only given when Visit Status
 *      matches CONFIG.COMPLETED_STATUSES (Complete, CHK, Check Out, Survey).
 *      Cancelled / No-Show encounters are no longer counted as completed KMs.
 *   2. AGE-BRACKET CURRENT DUE — findCurrentDueKM() now starts from the
 *      patient's current age bracket, not from the oldest incomplete milestone.
 *      A 12-year-old will never see "NB" as their current due visit.
 *   3. Missed KMs are still fully tracked and displayed in the Missed KMs
 *      column, but they are excluded from the Current Due KM column.
 *
 * SETUP:
 *   1. Paste this entire file into a Google Apps Script project.
 *   2. Rename your encounter data sheet to match CONFIG.SOURCE_SHEET_NAME
 *      (default: "Encounter Export").
 *   3. Ensure your sheet has headers matching CONFIG.COLUMNS (case-insensitive).
 *   4. Run main() or use the custom menu → Run Full Report.
 * =============================================================================
 */

'use strict';

// =============================================================================
// SECTION 1: GLOBAL CONFIGURATION
// =============================================================================

/**
 * CONFIG - Central configuration object.
 * All tunable parameters live here; no magic strings in functions.
 */
const CONFIG = {

  // ---- Sheet names ----
  SOURCE_SHEET_NAME   : 'Encounter Export',
  OUTPUT_SHEET_NAME   : 'KM Eligibility Report',
  REGISTRY_SHEET_NAME : 'Registry',

  // ---- Registry source spreadsheet (external) ----
  // Registry now lives in its own spreadsheet with a fixed column layout.
  // Set REGISTRY_SPREADSHEET_ID to '' to read the "Registry" tab from the
  // active spreadsheet instead (same-file setup).
  REGISTRY_SPREADSHEET_ID : '1BLT8avPy7roef5Y0426_IGqWAeEPNVy9Ha3dYMiTlt0',

  // ---- Registry column layout (0-based indices; fixed positions, not header-matched) ----
  //   A = Patient Acct No | F = DOB | L = Gender | M = Patient Status (ACTIVE/INACTIVE)
  //   W = Cell Phone | Y = Home Phone
  REGISTRY_COLS : {
    ACCT_NO     : 0,   // A
    DOB         : 5,   // F
    GENDER      : 11,  // L
    STATUS      : 12,  // M
    CELL_PHONE  : 22,  // W
    HOME_PHONE  : 24   // Y
  },

  // ---- Expected column headers in source sheet (case-insensitive matching) ----
  COLUMNS : {
    APPOINTMENT_DATE : 'appointment date',
    VISIT_TYPE       : 'visit type',
    VISIT_STATUS     : 'visit status',
    VISIT_REASON     : 'visit reason',
    PATIENT_ACCT_NO  : 'patient acct no',
    PATIENT_NAME     : 'patient name',
    PATIENT_DOB      : 'patient dob'
  },

  // ---- Visit types to include for COMPLETED KM detection (all others ignored) ----
  VALID_VISIT_TYPES : ['ann visit', 'annual visit'],

  // ---- Visit types eligible to satisfy a FUTURE appointment search ----
  // Matches: "ANN VISIT : Annual Visit" and "Call in : Call in Change to other visit"
  FUTURE_VISIT_TYPES : ['ann visit', 'call in'],

  // ---- Visit statuses that count as a COMPLETED visit for KM credit.
  //
  //   Exact values as they appear in the Visit Status column:
  //     "Survey : Survey"   → patient completed the post-visit survey
  //     "CHK : Check Out"   → patient was checked out
  //
  //   Matching is case-insensitive substring, so both the short code
  //   ("CHK", "Survey") and the full label ("CHK : Check Out",
  //   "Survey : Survey") will match correctly.
  //
  //   ALL other statuses (Cancelled, No Show, Scheduled, etc.) are
  //   excluded — those encounters do NOT count as completed KMs.
  //
  //   Leave array EMPTY to disable the filter and count every status.
  COMPLETED_STATUSES : ['chk', 'survey'],

  // ---- Gap rules (months) ----
  GAP : {
    INFANT   : 1,   // NB through 15M
    STANDARD : 6    // 18M and above
  },

  // ---- Fluoride-eligible milestones (15M is explicitly excluded) ----
  FLUORIDE_MILESTONES : ['12M', '18M', '24M', '30M', '36M', '4Y', '5Y'],

  // ---- Performance: rows per batch write ----
  BATCH_SIZE : 1000,

  // ---- Report palette (hex) ----
  COLORS : {
    HEADER_BG       : '#1a3a5c',
    HEADER_FG       : '#FFFFFF',
    DUE_NOW_BG      : '#00C851',  // Green
    DUE_NOW_FG      : '#FFFFFF',
    FUTURE_BG       : '#FFBB33',  // Yellow
    FUTURE_FG       : '#333333',
    MISSED_BG       : '#FF4444',  // Red
    MISSED_FG       : '#FFFFFF',
    COMPLETED_BG    : '#33B5E5',  // Blue
    COMPLETED_FG    : '#FFFFFF',
    QUALITY_BG      : '#FFF3CD',  // Orange tint
    QUALITY_FG      : '#856404',
    ALT_ROW         : '#F4F7FB',
    WHITE           : '#FFFFFF'
  }
};

// =============================================================================
// SECTION 2: MILESTONE DEFINITIONS & LOOKUP TABLES
// =============================================================================

/**
 * MILESTONES - Ordered array of all wellness visit milestones.
 *
 * Fields:
 *   name       {string}  - Display name used throughout the system
 *   months     {number}  - Patient age in months at which milestone is due
 *   gapRule    {number}  - Minimum gap (months) from previous completed KM
 *   isInfant   {boolean} - true = infant 1-month gap rule (NB–18M); false = 6-month rule (24M+)
 */
const MILESTONES = [
  { name: 'NB',  months:   0, gapRule: 1, isInfant: true                   },
  { name: '1M',  months:   1, gapRule: 1, isInfant: true                   },
  { name: '2M',  months:   2, gapRule: 1, isInfant: true                   },
  { name: '4M',  months:   4, gapRule: 1, isInfant: true                   },
  { name: '6M',  months:   6, gapRule: 1, isInfant: true                   },
  { name: '9M',  months:   9, gapRule: 1, isInfant: true                   },
  { name: '12M', months:  12, gapRule: 1, isInfant: true                   },
  { name: '15M', months:  15, gapRule: 1, isInfant: true                   },
  { name: '18M', months:  18, gapRule: 1, isInfant: true  },
  { name: '24M', months:  24, gapRule: 6, isInfant: false                  },
  { name: '30M', months:  30, gapRule: 6, isInfant: false                  },
  { name: '36M', months:  36, gapRule: 6, isInfant: false                  },
  { name: '4Y',  months:  48, gapRule: 6, isInfant: false                  },
  { name: '5Y',  months:  60, gapRule: 6, isInfant: false                  },
  { name: '6Y',  months:  72, gapRule: 6, isInfant: false                  },
  { name: '7Y',  months:  84, gapRule: 6, isInfant: false                  },
  { name: '8Y',  months:  96, gapRule: 6, isInfant: false                  },
  { name: '9Y',  months: 108, gapRule: 6, isInfant: false                  },
  { name: '10Y', months: 120, gapRule: 6, isInfant: false                  },
  { name: '11Y', months: 132, gapRule: 6, isInfant: false                  },
  { name: '12Y', months: 144, gapRule: 6, isInfant: false                  },
  { name: '13Y', months: 156, gapRule: 6, isInfant: false                  },
  { name: '14Y', months: 168, gapRule: 6, isInfant: false                  },
  { name: '15Y', months: 180, gapRule: 6, isInfant: false                  },
  { name: '16Y', months: 192, gapRule: 6, isInfant: false                  },
  { name: '17Y', months: 204, gapRule: 6, isInfant: false                  },
  { name: '18Y', months: 216, gapRule: 6, isInfant: false                  },
  { name: '19Y', months: 228, gapRule: 6, isInfant: false                  },
  { name: '20Y', months: 240, gapRule: 6, isInfant: false                  },
  { name: '21Y', months: 252, gapRule: 6, isInfant: false                  },
  { name: '22Y', months: 264, gapRule: 6, isInfant: false                  },
  { name: '23Y', months: 276, gapRule: 6, isInfant: false                  },
  { name: '24Y', months: 288, gapRule: 6, isInfant: false                  },
  { name: '25Y', months: 300, gapRule: 6, isInfant: false                  },
  { name: '26Y', months: 312, gapRule: 6, isInfant: false                  },
  { name: '27Y', months: 324, gapRule: 6, isInfant: false                  },
  { name: '28Y', months: 336, gapRule: 6, isInfant: false                  },
  { name: '29Y', months: 348, gapRule: 6, isInfant: false                  },
  { name: '30Y', months: 360, gapRule: 6, isInfant: false                  },
  { name: '31Y', months: 372, gapRule: 6, isInfant: false                  },
  { name: '32Y', months: 384, gapRule: 6, isInfant: false                  },
  { name: '33Y', months: 396, gapRule: 6, isInfant: false                  },
  { name: '34Y', months: 408, gapRule: 6, isInfant: false                  },
  { name: '35Y', months: 420, gapRule: 6, isInfant: false                  },
  { name: '36Y', months: 432, gapRule: 6, isInfant: false                  },
  { name: '37Y', months: 444, gapRule: 6, isInfant: false                  },
  { name: '38Y', months: 456, gapRule: 6, isInfant: false                  },
  { name: '39Y', months: 468, gapRule: 6, isInfant: false                  },
  { name: '40Y', months: 480, gapRule: 6, isInfant: false                  },
  { name: '41Y', months: 492, gapRule: 6, isInfant: false                  },
  { name: '42Y', months: 504, gapRule: 6, isInfant: false                  },
  { name: '43Y', months: 516, gapRule: 6, isInfant: false                  },
  { name: '44Y', months: 528, gapRule: 6, isInfant: false                  },
  { name: '45Y', months: 540, gapRule: 6, isInfant: false                  },
  { name: '46Y', months: 552, gapRule: 6, isInfant: false                  },
  { name: '47Y', months: 564, gapRule: 6, isInfant: false                  },
  { name: '48Y', months: 576, gapRule: 6, isInfant: false                  },
  { name: '49Y', months: 588, gapRule: 6, isInfant: false                  },
  { name: '50Y', months: 600, gapRule: 6, isInfant: false                  },
  { name: '51Y', months: 612, gapRule: 6, isInfant: false                  },
  { name: '52Y', months: 624, gapRule: 6, isInfant: false                  },
  { name: '53Y', months: 636, gapRule: 6, isInfant: false                  },
  { name: '54Y', months: 648, gapRule: 6, isInfant: false                  },
  { name: '55Y', months: 660, gapRule: 6, isInfant: false                  },
  { name: '56Y', months: 672, gapRule: 6, isInfant: false                  },
  { name: '57Y', months: 684, gapRule: 6, isInfant: false                  },
  { name: '58Y', months: 696, gapRule: 6, isInfant: false                  },
  { name: '59Y', months: 708, gapRule: 6, isInfant: false                  },
  { name: '60Y', months: 720, gapRule: 6, isInfant: false                  }
];

// Pre-built hash lookups (populated immediately below) for O(1) access

/** name  →  milestone object       */
const MILESTONE_MAP = {};
/** name  →  index in MILESTONES[]  */
const MILESTONE_INDEX_MAP = {};
/** months → milestone name         */
const MILESTONE_MONTHS_MAP = {};

(function _buildMilestoneLookups() {
  MILESTONES.forEach(function(m, i) {
    MILESTONE_MAP[m.name]        = m;
    MILESTONE_INDEX_MAP[m.name]  = i;
    MILESTONE_MONTHS_MAP[m.months] = m.name;
  });
})();

// =============================================================================
// SECTION 3: KM DETECTION PATTERNS
// =============================================================================

/**
 * KM_PATTERNS - Ordered regex patterns for extracting a KM name from free-text
 * Visit Reason fields. Patterns are evaluated in declaration order; first match
 * wins. All matching is case-insensitive.
 *
 * Design notes:
 *   - Longer / more-specific numbers listed before shorter ones to avoid
 *     partial matches (e.g., "30M" before "3" would match).
 *   - Tolerant of spaces, punctuation, abbreviations, insurance notes, LVM tags.
 *   - Month-based KMs checked before year-based where there is overlap (e.g. 12M
 *     vs 1yr handled by specificity of "12" prefix).
 */
const KM_PATTERNS = [

  // ---- Newborn / NB ----
  { re: /\b(nb|newborn|new\s*born|nicu|1st\s*visit|first\s*visit|0\s*(?:m(?:th|onths?)?|mo(?:nth)?))\b/i, km: 'NB' },

  // ---- Explicit month KMs (longer numbers first) ----
  { re: /\b30\s*(?:m(?:th|onths?)?|mo(?:nth)?)\s*(?:km|well(?:ness)?|visit|check)?/i, km: '30M' },
  { re: /\b18\s*(?:m(?:th|onths?)?|mo(?:nth)?)\s*(?:km|well(?:ness)?|visit|check)?/i, km: '18M' },
  { re: /\b15\s*(?:m(?:th|onths?)?|mo(?:nth)?)\s*(?:km|well(?:ness)?|visit|check)?/i, km: '15M' },
  { re: /\b12\s*(?:m(?:th|onths?)?|mo(?:nth)?)\s*(?:km|well(?:ness)?|visit|check)?/i, km: '12M' },
  { re: /\b9\s*(?:m(?:th|onths?)?|mo(?:nth)?)\s*(?:km|well(?:ness)?|visit|check)?/i,  km: '9M'  },
  { re: /\b6\s*(?:m(?:th|onths?)?|mo(?:nth)?)\s*(?:km|well(?:ness)?|visit|check)?/i,  km: '6M'  },
  { re: /\b4\s*(?:m(?:th|onths?)?|mo(?:nth)?)\s*(?:km|well(?:ness)?|visit|check)?/i,  km: '4M'  },
  { re: /\b2\s*(?:m(?:th|onths?)?|mo(?:nth)?)\s*(?:km|well(?:ness)?|visit|check)?/i,  km: '2M'  },
  { re: /\b1\s*(?:m(?:th|onths?)?|mo(?:nth)?)\s*(?:km|well(?:ness)?|visit|check)?/i,  km: '1M'  },

  // ---- 36 month / 3 year ----
  { re: /\b(?:36\s*(?:m(?:th|onths?)?|mo(?:nth)?)|3\s*y(?:rs?|ears?)?)\s*(?:km|well(?:ness)?|visit|check)?/i, km: '36M' },

  // ---- 24 month / 2 year ----
  { re: /\b(?:24\s*(?:m(?:th|onths?)?|mo(?:nth)?)|2\s*y(?:rs?|ears?)?)\s*(?:km|well(?:ness)?|visit|check)?/i, km: '24M' },

  // ---- Year-based KMs (60 down to 4) ----
  { re: /\b60\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '60Y' },
  { re: /\b59\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '59Y' },
  { re: /\b58\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '58Y' },
  { re: /\b57\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '57Y' },
  { re: /\b56\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '56Y' },
  { re: /\b55\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '55Y' },
  { re: /\b54\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '54Y' },
  { re: /\b53\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '53Y' },
  { re: /\b52\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '52Y' },
  { re: /\b51\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '51Y' },
  { re: /\b50\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '50Y' },
  { re: /\b49\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '49Y' },
  { re: /\b48\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '48Y' },
  { re: /\b47\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '47Y' },
  { re: /\b46\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '46Y' },
  { re: /\b45\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '45Y' },
  { re: /\b44\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '44Y' },
  { re: /\b43\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '43Y' },
  { re: /\b42\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '42Y' },
  { re: /\b41\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '41Y' },
  { re: /\b40\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '40Y' },
  { re: /\b39\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '39Y' },
  { re: /\b38\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '38Y' },
  { re: /\b37\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '37Y' },
  { re: /\b36\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '36Y' },
  { re: /\b35\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '35Y' },
  { re: /\b34\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '34Y' },
  { re: /\b33\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '33Y' },
  { re: /\b32\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '32Y' },
  { re: /\b31\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '31Y' },
  { re: /\b30\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '30Y' },
  { re: /\b29\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '29Y' },
  { re: /\b28\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '28Y' },
  { re: /\b27\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '27Y' },
  { re: /\b26\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '26Y' },
  { re: /\b25\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '25Y' },
  { re: /\b24\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '24Y' },
  { re: /\b23\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '23Y' },
  { re: /\b22\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '22Y' },
  { re: /\b21\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '21Y' },
  { re: /\b20\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '20Y' },
  { re: /\b19\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '19Y' },
  { re: /\b18\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '18Y' },
  { re: /\b17\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '17Y' },
  { re: /\b16\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '16Y' },
  { re: /\b15\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '15Y' },
  { re: /\b14\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '14Y' },
  { re: /\b13\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '13Y' },
  { re: /\b12\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '12Y' },
  { re: /\b11\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '11Y' },
  { re: /\b10\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i, km: '10Y' },
  { re: /\b9\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i,  km: '9Y'  },
  { re: /\b8\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i,  km: '8Y'  },
  { re: /\b7\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i,  km: '7Y'  },
  { re: /\b6\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i,  km: '6Y'  },
  { re: /\b5\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i,  km: '5Y'  },
  { re: /\b4\s*(?:km\s*)?y(?:rs?|ears?)?\s*(?:km|well(?:ness)?|visit|check)?/i,  km: '4Y'  }
];

// =============================================================================
// SECTION 4: OUTPUT COLUMN DEFINITIONS
// =============================================================================

/**
 * OUTPUT_HEADERS - Defines every column in the report sheet, in order.
 * The index positions here are referenced by formatReport() for column widths
 * and conditional formatting.
 */
const OUTPUT_HEADERS = [
  'Patient Acct No',            //  0  A
  'Patient Name',               //  1  B
  'DOB',                        //  2  C
  'Home Phone',                 //  3  D  ← from Registry
  'Cell Phone',                 //  4  E  ← from Registry (near demographics)
  'Current Age',                //  5  F
  'Last Completed KM',          //  6  G
  'Last KM Date',               //  7  H
  'Current Due KM',             //  8  I
  'Current Eligibility Date',              //  9  J
  'KM Eligibility End Date',               // 10  K  ← following milestone birthday − 1 day
  'Days Remaining In Current KM Window',   // 11  L
  'KM Window Priority',                    // 12  M  ← HIGH/MEDIUM/LOW
  'Eligibility Status',                    // 13  N
  'Next KM',                               // 14  O
  'Next KM Eligibility Date',              // 15  P
  'Remaining KM Count',                    // 16  Q
  // ── Future Appointment Validation ────────────────────────────────────────
  'Future Appointment Found',              // 17  R
  'Future Appointment Date',               // 18  S
  'Future Appointment Type',               // 19  T
  'Detected Future KM',                    // 20  U
  'Future KM Reserved',                    // 21  V
  'Valid Future Appointment',              // 22  W
  // Scheduling Status is the single source of truth for both scheduling
  // validation AND future KM planning — when planning info exists, it is
  // appended in parentheses (see buildPatientSummary()). The former separate
  // "Future KM Planning Status" column has been removed.
  'Scheduling Status',                     // 23  X
  'Call Required',                         // 24  Y
  'Detected Future KM Eligibility Date',   // 25  Z
  // ── Registry Validation ────────────────────────────────────────────────────
  'Registry Status',                       // 26  AA
  // ── Completed KM Conflict Detection ───────────────────────────────────────
  'Completed KM Future Appointment Conflict', // 27  AB
  'Future KM Conflict Date'               // 28  AC
];

// =============================================================================
// SECTION 5: MAIN ENTRY POINT
// =============================================================================

/**
 * main() - Primary entry point.
 *
 * Orchestration pipeline:
 *   1. loadData()       → read source sheet in one batch call
 *   2. getColumnMap()   → map headers to indices
 *   3. groupPatients()  → group + sort encounters by patient
 *   4. buildPatientSummary() per patient
 *   5. writeResults()   → batch write to output sheet
 *   6. formatReport()   → professional formatting + conditional rules
 */
function main() {
  const t0 = Date.now();
  Logger.log('══════════════════════════════════════════');
  Logger.log('  KM Eligibility Engine — START');
  Logger.log('  ' + new Date().toISOString());
  Logger.log('══════════════════════════════════════════');

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // ── 1. Load ──────────────────────────────────────────────────────────────
    Logger.log('[1/6] Loading source data…');
    const { headers, rows } = loadData(ss);
    if (!rows || rows.length === 0) {
      _alert('No data rows found in "' + CONFIG.SOURCE_SHEET_NAME + '".');
      return;
    }
    Logger.log('      ' + rows.length + ' rows loaded.');

    // ── 2. Map columns ───────────────────────────────────────────────────────
    Logger.log('[2/6] Mapping columns…');
    const colMap = getColumnMap(headers);
    validateColumnMap(colMap);

    // ── 3. Group patients ────────────────────────────────────────────────────
    Logger.log('[3/6] Grouping patients…');
    const patientMap = groupPatients(rows, colMap);
    const patientIds  = Object.keys(patientMap);
    Logger.log('      ' + patientIds.length + ' unique patients found.');

    // ── 3.5. Load Registry ────────────────────────────────────────────────────
    // Loaded once; passed into buildPatientSummary() for O(1) lookups.
    const registry           = loadRegistryAccounts(ss);
    const registryAccounts   = registry.accounts;    // Set<string>  — ACTIVE check
    const registryPhones     = registry.phones;      // Map<string>  — Home Phone
    const registryCellPhones = registry.cellPhones;  // Map<string>  — Cell Phone

    // ── 4. Process patients ──────────────────────────────────────────────────
    Logger.log('[4/6] Processing patients…');
    const today = _today();
    const outputRows = [];

    for (let i = 0; i < patientIds.length; i++) {
      const id = patientIds[i];
      try {
        outputRows.push(buildPatientSummary(id, patientMap[id], today, registryAccounts, registryPhones, registryCellPhones));
      } catch (err) {
        Logger.log('  !! ERROR patient ' + id + ': ' + err.message);
        outputRows.push(_buildErrorRow(id, patientMap[id], err.message, registryAccounts));
      }
      if ((i + 1) % 500 === 0) {
        Logger.log('      ' + (i + 1) + ' / ' + patientIds.length + ' processed…');
      }
    }

    // ── 5. Write results ─────────────────────────────────────────────────────
    Logger.log('[5/6] Writing ' + outputRows.length + ' rows to output sheet…');
    writeResults(ss, outputRows);

    // ── 6. Format ────────────────────────────────────────────────────────────
    // Re-fetch the sheet by name AFTER writeResults + its final flush.
    // Never pass the sheet reference returned by writeResults directly —
    // the flush inside writeResults can invalidate any previously held handle.
    Logger.log('[6/6] Applying report formatting…');
    SpreadsheetApp.flush(); // ensure all prior writes are fully committed
    const outSheet = ss.getSheetByName(CONFIG.OUTPUT_SHEET_NAME);
    if (!outSheet) throw new Error('Output sheet not found after write step.');
    formatReport(outSheet, outputRows.length);

    const elapsed = ((Date.now() - t0) / 1000).toFixed(2);
    Logger.log('══════════════════════════════════════════');
    Logger.log('  KM Eligibility Engine — DONE  (' + elapsed + 's)');
    Logger.log('  Patients: ' + outputRows.length + '  |  Source rows: ' + rows.length);
    Logger.log('══════════════════════════════════════════');

    _alert(
      '✅ KM Eligibility Report Generated\n\n' +
      'Patients processed : ' + outputRows.length + '\n' +
      'Source rows        : ' + rows.length + '\n' +
      'Runtime            : ' + elapsed + ' seconds\n\n' +
      'Sheet → "' + CONFIG.OUTPUT_SHEET_NAME + '"'
    );

  } catch (err) {
    Logger.log('FATAL: ' + err.message + '\n' + (err.stack || ''));
    _alert('❌ Fatal Error:\n\n' + err.message + '\n\nCheck View → Logs for details.');
    throw err;
  }
}

// =============================================================================
// SECTION 6: DATA LOADING
// =============================================================================

/**
 * loadData() - Reads all data from the source sheet in a single batch call.
 *
 * @param  {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {{ headers: string[], rows: any[][] }}
 */
function loadData(ss) {
  const sheet = ss.getSheetByName(CONFIG.SOURCE_SHEET_NAME);
  if (!sheet) {
    throw new Error(
      'Source sheet "' + CONFIG.SOURCE_SHEET_NAME + '" not found.\n' +
      'Rename your data tab or update CONFIG.SOURCE_SHEET_NAME.'
    );
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  if (lastRow < 2) {
    throw new Error('Source sheet has only ' + lastRow + ' row(s) — no data to process.');
  }

  // Single getValues() call — critical for performance at 50k+ rows
  const allData = sheet.getRange(1, 1, lastRow, lastCol).getValues();

  return {
    headers : allData[0].map(function(h) { return String(h).trim(); }),
    rows    : allData.slice(1)
  };
}

// =============================================================================
// SECTION 6B: REGISTRY LOADER
// =============================================================================

/**
 * loadRegistryAccounts() - Reads the Registry sheet (external spreadsheet,
 * fixed column layout) and returns:
 *   - an ACTIVE-account Set, driven by the Patient Status column (NOT mere
 *     row existence — a patient absent from Registry, or present but marked
 *     INACTIVE, is INACTIVE)
 *   - a Home Phone Map and a Cell Phone Map, both keyed by Patient Acct No
 *
 * Registry column layout (fixed positions — see CONFIG.REGISTRY_COLS):
 *   A = Patient Acct No | F = DOB | L = Gender | M = Patient Status
 *   W = Cell Phone       | Y = Home Phone
 *
 * Source spreadsheet: CONFIG.REGISTRY_SPREADSHEET_ID (external file), tab
 * CONFIG.REGISTRY_SHEET_NAME. Falls back to the active spreadsheet when
 * REGISTRY_SPREADSHEET_ID is blank.
 *
 * If the spreadsheet/sheet cannot be opened, empty collections are returned
 * (all patients default to INACTIVE / blank phones) with a warning logged.
 *
 * @param  {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {{ accounts: Set<string>, phones: Map<string,string>, cellPhones: Map<string,string> }}
 */
function loadRegistryAccounts(ss) {
  const empty = { accounts: new Set(), phones: new Map(), cellPhones: new Map() };

  // ── Resolve the Registry source spreadsheet ─────────────────────────────
  let registrySS;
  if (CONFIG.REGISTRY_SPREADSHEET_ID) {
    try {
      registrySS = SpreadsheetApp.openById(CONFIG.REGISTRY_SPREADSHEET_ID);
    } catch (e) {
      Logger.log(
        'WARNING: Cannot open Registry spreadsheet (ID: ' + CONFIG.REGISTRY_SPREADSHEET_ID + '). ' +
        'All patients will be INACTIVE with blank phones. Error: ' + e.message
      );
      return empty;
    }
  } else {
    registrySS = ss; // same spreadsheet as the Wellness Calculator
  }

  const sheet = registrySS.getSheetByName(CONFIG.REGISTRY_SHEET_NAME);
  if (!sheet) {
    Logger.log(
      'WARNING: Registry sheet "' + CONFIG.REGISTRY_SHEET_NAME + '" not found. ' +
      'All patients will be INACTIVE with blank phones.'
    );
    return empty;
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    Logger.log('WARNING: Registry sheet has no data rows.');
    return empty;
  }

  const lastCol = sheet.getLastColumn();
  const RC      = CONFIG.REGISTRY_COLS;

  if (lastCol <= RC.HOME_PHONE) {
    Logger.log(
      'WARNING: Registry sheet only has ' + lastCol + ' column(s); expected at least ' +
      (RC.HOME_PHONE + 1) + ' (through column Y). Reading what is available.'
    );
  }

  const data = sheet.getRange(1, 1, lastRow, lastCol).getValues();

  const accounts   = new Set();
  const phones     = new Map();
  const cellPhones = new Map();

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const acc = String(row[RC.ACCT_NO] || '').trim();
    if (!acc) continue;

    // ── Active/Inactive: driven ONLY by Patient Status (col M), never by
    //    mere row existence ────────────────────────────────────────────────
    const status = String(row[RC.STATUS] || '').trim().toUpperCase();
    if (status === 'ACTIVE') accounts.add(acc);

    const homePhone = String(row[RC.HOME_PHONE] || '').trim();
    if (homePhone) phones.set(acc, homePhone);

    const cellPhone = String(row[RC.CELL_PHONE] || '').trim();
    if (cellPhone) cellPhones.set(acc, cellPhone);
  }

  Logger.log(
    'Registry loaded: ' + accounts.size + ' ACTIVE accounts, ' +
    phones.size + ' with home phone, ' + cellPhones.size + ' with cell phone.'
  );
  return { accounts: accounts, phones: phones, cellPhones: cellPhones };
}

// =============================================================================
// SECTION 7: COLUMN MAPPING
// =============================================================================

/**
 * getColumnMap() - Maps logical column keys to 0-based array indices.
 * Matching is case-insensitive and substring-tolerant.
 *
 * @param  {string[]} headers
 * @return {Object}  { APPOINTMENT_DATE: n, VISIT_TYPE: n, … }
 */
function getColumnMap(headers) {
  const norm = headers.map(function(h) { return h.toLowerCase().trim(); });
  const colMap = {};

  Object.keys(CONFIG.COLUMNS).forEach(function(key) {
    const target = CONFIG.COLUMNS[key].toLowerCase().trim();
    // Exact match first, then substring
    let idx = norm.indexOf(target);
    if (idx === -1) idx = norm.findIndex(function(h) { return h.includes(target); });
    colMap[key] = idx; // -1 if not found
  });

  return colMap;
}

/**
 * validateColumnMap() - Throws a descriptive error if required columns are absent.
 *
 * @param {Object} colMap
 */
function validateColumnMap(colMap) {
  const required = ['APPOINTMENT_DATE', 'VISIT_TYPE', 'PATIENT_ACCT_NO', 'PATIENT_DOB'];
  const missing  = required.filter(function(k) {
    return colMap[k] === undefined || colMap[k] === -1;
  });
  if (missing.length > 0) {
    throw new Error(
      'Required column(s) not found: ' +
      missing.map(function(k) { return '"' + CONFIG.COLUMNS[k] + '"'; }).join(', ') + '.\n' +
      'Verify your sheet headers match the expected names (case-insensitive).'
    );
  }
}

// =============================================================================
// SECTION 8: PATIENT GROUPING
// =============================================================================

/**
 * groupPatients() - Groups encounter rows by Patient Acct No.
 *
 * For each patient, builds:
 *   .id          {string}  Patient account number
 *   .name        {string}  Patient name (first non-empty found)
 *   .dob         {Date}    Date of birth (first valid found)
 *   .encounters  {Array}   Only ANN VISIT rows, sorted ascending by date
 *   .allRows     {Array}   All rows for the patient (for quality checks)
 *
 * @param  {any[][]} rows    Raw data rows (excluding header)
 * @param  {Object}  colMap  Column index map
 * @return {Object}          Map of patientId → patient record
 */
function groupPatients(rows, colMap) {
  const patients = {};

  rows.forEach(function(row, rowIdx) {
    const id = _str(row[colMap.PATIENT_ACCT_NO]);
    if (!id) return; // skip blank patient IDs

    // First encounter for this patient — initialise record
    if (!patients[id]) {
      patients[id] = { id: id, name: '', dob: null, encounters: [], allRows: [] };
    }
    const pt = patients[id];

    // Harvest name and DOB from each row (use first non-empty values)
    if (!pt.name && colMap.PATIENT_NAME >= 0) {
      pt.name = _str(row[colMap.PATIENT_NAME]);
    }
    if (!pt.dob && colMap.PATIENT_DOB >= 0) {
      pt.dob = _parseDate(row[colMap.PATIENT_DOB]);
    }

    const apptDate   = _parseDate(row[colMap.APPOINTMENT_DATE]);
    const visitType  = _str(row[colMap.VISIT_TYPE]);
    const visitStatus= colMap.VISIT_STATUS >= 0 ? _str(row[colMap.VISIT_STATUS]) : '';
    const visitReason= colMap.VISIT_REASON >= 0 ? _str(row[colMap.VISIT_REASON]) : '';

    const enc = {
      rowIndex     : rowIdx + 2,  // 1-based sheet row (offset for header)
      appointmentDate : apptDate,
      visitType,
      visitStatus,
      visitReason
    };

    pt.allRows.push(enc);

    // Only add to encounters[] when visit type matches filter
    const vtNorm = visitType.toLowerCase();
    const isValid = CONFIG.VALID_VISIT_TYPES.some(function(vt) {
      return vtNorm === vt || vtNorm.includes(vt);
    });
    if (isValid) pt.encounters.push(enc);
  });

  // Sort both arrays by appointment date ascending
  const _byDate = function(a, b) {
    if (!a.appointmentDate && !b.appointmentDate) return 0;
    if (!a.appointmentDate) return 1;
    if (!b.appointmentDate) return -1;
    return a.appointmentDate - b.appointmentDate;
  };
  Object.values(patients).forEach(function(pt) {
    pt.encounters.sort(_byDate);
    pt.allRows.sort(_byDate);
  });

  return patients;
}

// =============================================================================
// SECTION 9: KM DETECTION
// =============================================================================

/**
 * extractKM() - Detects a KM milestone name from free-text Visit Reason.
 * Applies KM_PATTERNS in order; returns the first match, or null.
 *
 * @param  {string}      visitReason  Raw Visit Reason text
 * @return {string|null}              e.g. 'NB', '4M', '12Y', or null
 */
function extractKM(visitReason) {
  if (!visitReason) return null;
  const text = String(visitReason).trim();
  if (!text) return null;

  for (let i = 0; i < KM_PATTERNS.length; i++) {
    if (KM_PATTERNS[i].re.test(text)) return KM_PATTERNS[i].km;
  }
  return null;
}

// =============================================================================
// SECTION 10: TIMELINE BUILDERS
// =============================================================================

/**
 * buildEncounterTimeline() - Produces a human-readable, multi-line string of
 * all annual visit encounters for display in the Encounter Timeline column.
 *
 * Format per line:
 *   MM/dd/yyyy → KM_LABEL [first 50 chars of reason if available]
 *
 * @param  {Array}  encounters  Sorted encounter array
 * @return {string}
 */
function buildEncounterTimeline(encounters) {
  if (!encounters || encounters.length === 0) return 'No encounters';

  return encounters.map(function(enc) {
    const dateStr  = _fmtDate(enc.appointmentDate);
    const km       = extractKM(enc.visitReason);
    const kmLabel  = km ? km : (enc.visitReason ? 'No KM Detected' : 'No Reason Recorded');
    const snippet  = enc.visitReason
      ? ' [' + enc.visitReason.substring(0, 50) + (enc.visitReason.length > 50 ? '…' : '') + ']'
      : '';
    return dateStr + ' → ' + kmLabel + snippet;
  }).join('\n');
}

/**
 * buildKMTimeline() - Produces a numbered list of completed KMs.
 *
 * Format:
 *   #1 MM/dd/yyyy = KM_NAME
 *   #2 MM/dd/yyyy = KM_NAME
 *   …
 *
 * @param  {Array}  completedKMs  [{km, date}] sorted by milestone order
 * @return {string}
 */
function buildKMTimeline(completedKMs) {
  if (!completedKMs || completedKMs.length === 0) return 'No KMs completed';

  return completedKMs.map(function(entry, i) {
    return '#' + (i + 1) + '  ' + _fmtDate(entry.date) + ' = ' + entry.km;
  }).join('\n');
}

/**
 * buildKMProgression() - Builds the milestone progression string with status symbols.
 *
 * Symbols:
 *   ✓       Completed
 *   ✗       Missed
 *   ←DUE    Currently due
 *   Pending Eligible in the future
 *   ·       Not yet applicable
 *
 * @param  {Object} kmStatus  Map of km name → status string
 * @return {string}
 */
function buildKMProgression(kmStatus) {
  return MILESTONES.map(function(m) {
    const status = kmStatus[m.name] || 'Future';
    let tag = '';
    switch (status) {
      case 'Completed': tag = '✓';       break;
      case 'Missed':    tag = '✗';       break;
      case 'Due':       tag = '←DUE';    break;
      case 'Pending':   tag = 'Pending'; break;
      default:          tag = '·';
    }
    return m.name + ' ' + tag;
  }).join('  ');
}

// =============================================================================
// SECTION 11: DATE / AGE UTILITIES
// =============================================================================

/**
 * _parseDate() - Safely converts a spreadsheet cell value to a Date object.
 * Handles: Date objects, numeric serial dates, ISO strings, locale strings.
 * Always returns a time-zeroed Date or null.
 *
 * @param  {*}         value
 * @return {Date|null}
 */
function _parseDate(value) {
  if (!value && value !== 0) return null;

  let d;
  if (value instanceof Date) {
    d = value;
  } else if (typeof value === 'number') {
    // Google Sheets serial date (days since 1899-12-30)
    d = new Date(Math.round((value - 25569) * 86400000));
  } else {
    d = new Date(String(value));
  }

  if (isNaN(d.getTime())) return null;
  // Strip time component
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

/**
 * _fmtDate() - Formats a Date as MM/dd/yyyy. Returns 'N/A' if null.
 *
 * @param  {Date|null} date
 * @return {string}
 */
function _fmtDate(date) {
  if (!date) return 'N/A';
  return (
    String(date.getMonth() + 1).padStart(2, '0') + '/' +
    String(date.getDate()).padStart(2, '0') + '/' +
    date.getFullYear()
  );
}

/**
 * calculateAge() - Returns floor-months between dob and refDate.
 * Matches pediatric convention (a child born on the 5th is "2 months old"
 * on the 5th of the month two months later, but not the day before).
 *
 * @param  {Date} dob
 * @param  {Date} refDate
 * @return {number} Age in complete months
 */
function calculateAge(dob, refDate) {
  if (!dob || !refDate) return 0;
  let months = (refDate.getFullYear() - dob.getFullYear()) * 12 +
               (refDate.getMonth() - dob.getMonth());
  if (refDate.getDate() < dob.getDate()) months -= 1;
  return Math.max(0, months);
}

/**
 * _ageDisplay() - Human-readable age string.
 *
 * @param  {Date} dob
 * @param  {Date} refDate
 * @return {string} e.g. "3 yr 2 mo" or "7 months" or "Unknown"
 */
function _ageDisplay(dob, refDate) {
  if (!dob || !refDate) return 'Unknown';
  const total  = calculateAge(dob, refDate);
  const years  = Math.floor(total / 12);
  const months = total % 12;
  if (years === 0) return months + ' month' + (months !== 1 ? 's' : '');
  if (months === 0) return years + ' yr' + (years !== 1 ? 's' : '');
  return years + ' yr ' + months + ' mo';
}

/**
 * calculateMilestoneDate() - Returns the date when the patient reaches a
 * given milestone age (DOB + milestoneMonths).
 *
 * @param  {Date}   dob
 * @param  {number} milestoneMonths
 * @return {Date|null}
 */
function calculateMilestoneDate(dob, milestoneMonths) {
  if (!dob) return null;
  const yrs = Math.floor(milestoneMonths / 12);
  const mos = milestoneMonths % 12;
  const d   = new Date(dob);
  d.setFullYear(d.getFullYear() + yrs);
  d.setMonth(d.getMonth() + mos);
  return d;
}

/**
 * _addMonths() - Adds N months to a date.
 *
 * @param  {Date}   date
 * @param  {number} months
 * @return {Date|null}
 */
function _addMonths(date, months) {
  if (!date) return null;
  const d = new Date(date);
  d.setMonth(d.getMonth() + months);
  return d;
}

/**
 * calculateKMWindowEndDate() - Returns the last day of the current KM's
 * eligibility window: the birthday of the FOLLOWING milestone − 1 day.
 * Age/birthday only — gap rules are intentionally excluded.
 *
 * @param  {Date}   dob           Patient date of birth
 * @param  {string} currentDueKM  Current due milestone name (e.g. '24M')
 * @return {Date|null}
 */
function calculateKMWindowEndDate(dob, currentDueKM) {
  if (!dob || !currentDueKM || currentDueKM === 'N/A' ||
      currentDueKM === 'All Complete' || currentDueKM === 'Unknown') return null;
  const currentIdx = MILESTONE_INDEX_MAP[currentDueKM];
  if (currentIdx === undefined) return null;
  const followingIdx = currentIdx + 1;
  if (followingIdx >= MILESTONES.length) return null;
  const followingBirthday = calculateMilestoneDate(dob, MILESTONES[followingIdx].months);
  if (!followingBirthday) return null;
  const endDate = new Date(followingBirthday);
  endDate.setDate(endDate.getDate() - 1);
  return endDate;
}

/**
 * _today() - Returns a time-zeroed Date for today.
 * Centralised so tests can easily patch the reference date.
 *
 * @return {Date}
 */
function _today() {
  const d = new Date();
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

// =============================================================================
// SECTION 12: ELIGIBILITY ENGINE
// =============================================================================

/**
 * calculateEligibility() - Core eligibility calculation.
 *
 * Determines the earliest date a patient becomes eligible for a milestone.
 * Rules applied (highest date wins):
 *   1. Milestone birthday (DOB + milestone months)
 *   2. Previous completed KM date + gap rule months
 *
 * Gap rules: NB–18M use gapRule=1 (isInfant: true); 24M+ use gapRule=6.
 * 18M is treated identically to 15M — no exceptions.
 *
 * @param  {Object}    milestone    Milestone definition object from MILESTONES[]
 * @param  {Date}      dob          Patient date of birth
 * @param  {Date|null} prevKMDate   Date of the immediately preceding completed KM
 * @return {{ eligibilityDate: Date, explanation: string, ruleApplied: string }}
 */
function calculateEligibility(milestone, dob, prevKMDate) {
  const milestoneBirthday = calculateMilestoneDate(dob, milestone.months);
  const parts = [];
  parts.push(milestone.name + ' birthday: ' + _fmtDate(milestoneBirthday));

  let eligibilityDate = milestoneBirthday;
  let ruleApplied     = 'Age Rule (' + milestone.name + ' birthday)';

  if (prevKMDate) {
    const gapDate = _addMonths(prevKMDate, milestone.gapRule);
    parts.push(
      'Prev KM ' + _fmtDate(prevKMDate) +
      ' + ' + milestone.gapRule + 'mo gap = ' + _fmtDate(gapDate)
    );
    if (gapDate > eligibilityDate) {
      eligibilityDate = gapDate;
      ruleApplied     = 'Gap Rule (prev KM + ' + milestone.gapRule + ' months)';
    }
  } else {
    parts.push('No previous KM; age rule only');
  }

  if (eligibilityDate <= milestoneBirthday && prevKMDate) {
    parts.push('Gap satisfied before birthday → birthday governs');
  } else if (prevKMDate) {
    parts.push('Gap rule governs → eligible ' + _fmtDate(eligibilityDate));
  }

  return {
    eligibilityDate : eligibilityDate,
    explanation     : parts.join(' | '),
    ruleApplied     : ruleApplied
  };
}

// =============================================================================
// SECTION 13: MISSED KM DETECTION
// =============================================================================

/**
 * findMissedKMs() - Returns an array of milestone names that were skipped.
 *
 * A milestone is MISSED when:
 *   - The patient's current age has already passed the NEXT milestone's age, AND
 *   - The milestone has not been completed.
 *
 * Example: patient turns 4 months → 2M is now MISSED if not completed.
 *
 * @param  {Date}  dob          Patient date of birth
 * @param  {Date}  today        Current date
 * @param  {Set}   completedSet Set of completed KM name strings
 * @return {string[]}           Array of missed milestone names
 */
function findMissedKMs(dob, today, completedSet) {
  if (!dob) return [];

  const ageMonths = calculateAge(dob, today);
  const missed    = [];

  for (let i = 0; i < MILESTONES.length - 1; i++) {
    const curr = MILESTONES[i];
    const next = MILESTONES[i + 1];

    // Patient has aged past the next milestone → current one is now overdue
    if (ageMonths >= next.months && !completedSet.has(curr.name)) {
      missed.push(curr.name);
    }
  }

  // Last milestone (25Y) — only flag missed if patient is over 25Y
  const last = MILESTONES[MILESTONES.length - 1];
  if (ageMonths > last.months && !completedSet.has(last.name)) {
    missed.push(last.name);
  }

  return missed;
}

// =============================================================================
// SECTION 14: CURRENT DUE KM LOGIC
// =============================================================================

/**
 * findCurrentDueKM() - Determines the CURRENT AGE-APPROPRIATE due KM.
 *
 * KEY DESIGN RULE (v3.1):
 *   The function starts its search from the milestone whose age bracket
 *   contains the patient's current age — NOT from the oldest incomplete
 *   milestone.  This prevents surfacing historical "missed" milestones
 *   (e.g. NB for a 12-year-old) as the "current due" visit.
 *
 * Bracket definition for milestone[i]:
 *   [ MILESTONES[i].months,  MILESTONES[i+1].months )
 *   The last milestone (25Y) has an open right end.
 *
 * Search algorithm:
 *   1. Find the bracket index that contains currentAgeMonths.
 *   2. Starting from that index, walk forward through milestones.
 *   3. Skip any that are already completed.
 *   4. For the first incomplete milestone found, apply eligibility rules.
 *      → If eligibilityDate ≤ today : DUE NOW
 *      → If eligibilityDate > today : FUTURE ELIGIBLE
 *   5. Milestones before the bracket are recorded as MISSED (in
 *      findMissedKMs) but are NOT returned as "current due".
 *
 * @param  {Date}   dob
 * @param  {Date}   today
 * @param  {Array}  completedKMs  [{km, date}] sorted by milestone order
 * @param  {Set}    completedSet  Set of completed KM names
 * @param  {Object} kmDates       Map of km name → completion Date
 * @return {{ dueKM, eligibilityDate, status, explanation }}
 */
function findCurrentDueKM(dob, today, completedKMs, completedSet, kmDates) {
  if (!dob) {
    return {
      dueKM           : 'Unknown',
      eligibilityDate : null,
      status          : 'MISSING DOB',
      explanation     : 'Cannot determine due KM without a valid date of birth.'
    };
  }

  const currentAgeMonths = calculateAge(dob, today);

  // ── Step 1: Locate the patient's current age bracket ──────────────────────
  // The bracket for MILESTONES[i] spans [MILESTONES[i].months, MILESTONES[i+1].months).
  // We find the highest i where MILESTONES[i].months <= currentAgeMonths.
  let bracketIdx = 0;
  for (let i = 0; i < MILESTONES.length; i++) {
    if (currentAgeMonths >= MILESTONES[i].months) {
      bracketIdx = i;
    } else {
      break;
    }
  }
  // bracketIdx is now the index of the most recent milestone age the patient
  // has reached.  Milestones before this are "historical" / potentially missed,
  // but should NOT be surfaced as the current due visit.

  // ── Step 2: Walk forward from bracketIdx to find what's due ───────────────
  for (let i = bracketIdx; i < MILESTONES.length; i++) {
    const milestone = MILESTONES[i];
    if (completedSet.has(milestone.name)) continue; // already done, try next

    const prevKMDate = _getPrevKMDate(i, completedSet, kmDates);
    const elig = calculateEligibility(milestone, dob, prevKMDate);

    if (elig.eligibilityDate <= today) {
      return {
        dueKM           : milestone.name,
        eligibilityDate : elig.eligibilityDate,
        status          : 'DUE NOW',
        explanation     :
          'Patient is eligible for ' + milestone.name +
          ' (eligible since ' + _fmtDate(elig.eligibilityDate) + '). ' +
          elig.explanation
      };
    } else {
      return {
        dueKM           : milestone.name,
        eligibilityDate : elig.eligibilityDate,
        status          : 'FUTURE ELIGIBLE',
        explanation     :
          'Not yet eligible for ' + milestone.name +
          '. Eligible on ' + _fmtDate(elig.eligibilityDate) + '. ' +
          elig.explanation
      };
    }
  }

  return {
    dueKM           : 'All Complete',
    eligibilityDate : null,
    status          : 'ALL COMPLETE',
    explanation     : 'All wellness milestones (NB–25Y) have been completed.'
  };
}

/**
 * _getPrevKMDate() - Returns the date of the most recently completed milestone
 * before the given index, or null if none exists.
 *
 * @param  {number} idx
 * @param  {Set}    completedSet
 * @param  {Object} kmDates
 * @return {Date|null}
 */
function _getPrevKMDate(idx, completedSet, kmDates) {
  for (let i = idx - 1; i >= 0; i--) {
    const name = MILESTONES[i].name;
    if (completedSet.has(name) && kmDates[name]) return kmDates[name];
  }
  return null;
}

// =============================================================================
// SECTION 15: FLUORIDE LOGIC
// =============================================================================

/**
 * calculateFluoride() - Determines whether fluoride is due at the current KM.
 *
 * Eligible milestones: 12M, 18M, 24M, 30M, 36M, 4Y, 5Y
 * 15M is NEVER fluoride-eligible per clinical rule.
 *
 * @param  {string} kmName  Current due KM name
 * @return {string}         'YES', 'NO', or 'N/A'
 */
function calculateFluoride(kmName) {
  if (!kmName || kmName === 'All Complete' || kmName === 'Unknown') return 'N/A';
  return CONFIG.FLUORIDE_MILESTONES.indexOf(kmName) !== -1 ? 'YES' : 'NO';
}

// =============================================================================
// SECTION 15B: FUTURE APPOINTMENT VALIDATION
// =============================================================================

/**
 * findFutureAppointment() - Finds the earliest future appointment for a patient
 * that has an eligible visit type (ANN VISIT or Call in).
 *
 * Searches patient.allRows (all visit types, not just ANN VISIT) so that
 * "Call in : Call in Change to other visit" encounters — which are excluded from
 * the KM completion logic — are still evaluated here.
 *
 * @param  {Object} patient  Patient record (must have .allRows)
 * @param  {Date}   today    Reference date
 * @return {Object|null}     Encounter object with .appointmentDate / .visitType,
 *                           or null if no qualifying future appointment exists
 */
function findFutureAppointment(patient, today) {
  if (!patient.allRows || patient.allRows.length === 0) return null;

  const candidates = [];

  patient.allRows.forEach(function(enc) {
    if (!enc.appointmentDate) return;
    if (enc.appointmentDate < today) return; // same-day and future appointments both qualify

    const vtNorm = enc.visitType.toLowerCase();
    const isEligible = CONFIG.FUTURE_VISIT_TYPES.some(function(vt) {
      return vtNorm === vt || vtNorm.includes(vt);
    });
    if (!isEligible) return;

    candidates.push(enc);
  });

  if (candidates.length === 0) return null;

  // Return the earliest qualifying future appointment
  candidates.sort(function(a, b) { return a.appointmentDate - b.appointmentDate; });
  return candidates[0];
}

/**
 * buildSchedulingStatus() - Derives all ten future-appointment output fields.
 *
 * Validation requires BOTH conditions to be true for an appointment to be valid:
 *   1. futureAppt.appointmentDate >= currentDue.eligibilityDate  (date check)
 *   2. extractKM(futureAppt.visitReason) === currentDue.dueKM    (KM match)
 *
 * The same extractKM() engine used for historical visits is reused here — no
 * separate detection path.
 *
 * KM Match Status values:
 *   BEFORE ELIGIBILITY DATE  — appointment is before the eligibility date
 *   NO KM FOUND              — date ok but visit reason contains no KM pattern
 *   WRONG KM                 — date ok, a KM was detected but it does not match
 *   MATCHED                  — date ok AND detected KM equals current due KM
 *
 * @param  {Object}      currentDue  Result object from findCurrentDueKM()
 * @param  {Object|null} futureAppt  Encounter from findFutureAppointment(), or null
 * @return {{
 *   futureApptFound    : string,
 *   futureApptDate     : string,
 *   futureApptType     : string,
 *   futureApptReason   : string,
 *   detectedFutureKM   : string,
 *   kmMatchStatus      : string,
 *   futureKMReserved   : string,
 *   validFutureAppt    : string,
 *   schedulingStatus   : string,
 *   callRequired       : string
 * }}
 */
function buildSchedulingStatus(currentDue, futureAppt) {
  const eligDate = currentDue.eligibilityDate;

  // ── Helper: build the N/A baseline object ────────────────────────────────
  function _naResult(schedulingStatus, callRequired) {
    return {
      futureApptFound  : 'NO',
      futureApptDate   : 'N/A',
      futureApptType   : 'N/A',
      futureApptReason : 'N/A',
      detectedFutureKM : 'N/A',
      kmMatchStatus    : 'N/A',
      futureKMReserved : 'N/A',
      validFutureAppt  : 'N/A',
      schedulingStatus : schedulingStatus,
      callRequired     : callRequired
    };
  }

  // ── ALL COMPLETE ──────────────────────────────────────────────────────────
  if (currentDue.status === 'ALL COMPLETE') {
    return _naResult('COMPLETED', 'NO');
  }

  // ── MISSING DOB / PROCESSING ERROR ───────────────────────────────────────
  if (currentDue.status === 'MISSING DOB' || currentDue.status === 'PROCESSING ERROR') {
    const r = _naResult(currentDue.status, 'N/A');
    r.futureApptFound = 'N/A';
    return r;
  }

  // ── No future appointment ─────────────────────────────────────────────────
  if (!futureAppt) {
    const isDueNow = currentDue.status === 'DUE NOW';
    return _naResult(
      isDueNow ? 'DUE NOW - NO APPOINTMENT' : 'NOT YET ELIGIBLE',
      isDueNow ? 'YES' : 'NO'
    );
  }

  // ── Future appointment found — run both checks ────────────────────────────
  const apptDate   = futureAppt.appointmentDate;
  const apptReason = futureAppt.visitReason || '';

  // Check 1: date
  const dateIsValid = eligDate !== null && apptDate >= eligDate;

  // Check 2: KM detection and exact match (reuses the shared regex engine)
  const detectedKM = extractKM(apptReason);
  const kmMatches  = detectedKM !== null && detectedKM === currentDue.dueKM;

  // ── KM Match Status ───────────────────────────────────────────────────────
  let kmMatchStatus;
  if (!dateIsValid) {
    kmMatchStatus = 'BEFORE ELIGIBILITY DATE';
  } else if (detectedKM === null) {
    kmMatchStatus = 'NO KM FOUND';
  } else if (!kmMatches) {
    kmMatchStatus = 'WRONG KM';
  } else {
    kmMatchStatus = 'MATCHED';
  }

  // Both checks must pass for the appointment to count as a valid reservation
  const isValid = dateIsValid && kmMatches;

  // ── Future KM Reserved ───────────────────────────────────────────────────
  let futureKMReserved;
  if (isValid) {
    futureKMReserved = currentDue.dueKM;
  } else if (!dateIsValid) {
    futureKMReserved = 'INVALID - BEFORE ELIGIBILITY DATE';
  } else if (detectedKM === null) {
    futureKMReserved = 'INVALID - NO KM DETECTED';
  } else {
    futureKMReserved = 'INVALID - WRONG KM (' + detectedKM + ')';
  }

  // ── Scheduling Status ────────────────────────────────────────────────────
  let schedulingStatus;
  if (currentDue.status === 'DUE NOW') {
    schedulingStatus = isValid
      ? 'DUE NOW - FUTURE APPOINTMENT EXISTS'
      : 'DUE NOW - INVALID FUTURE APPOINTMENT';
  } else {
    // FUTURE ELIGIBLE — patient is not yet due regardless of appointment validity
    schedulingStatus = 'NOT YET ELIGIBLE';
  }

  // Call is required only when the KM is DUE NOW and no valid appointment covers it
  const callRequired = (currentDue.status === 'DUE NOW' && !isValid) ? 'YES' : 'NO';

  return {
    futureApptFound  : 'YES',
    futureApptDate   : _fmtDate(apptDate),
    futureApptType   : futureAppt.visitType,
    futureApptReason : apptReason,
    detectedFutureKM : detectedKM !== null ? detectedKM : 'NONE',
    kmMatchStatus    : kmMatchStatus,
    futureKMReserved : futureKMReserved,
    validFutureAppt  : isValid ? 'YES' : 'NO',
    schedulingStatus : schedulingStatus,
    callRequired     : callRequired
  };
}

// =============================================================================
// SECTION 15C: FUTURE KM PLANNING ANALYSIS (VALIDATION B)
// =============================================================================

/**
 * buildFutureKMPlanning() - Evaluates whether the Detected Future KM is
 * correctly scheduled for its OWN eligibility milestone.
 *
 * This is INDEPENDENT of the Current Due KM match check (Validation A).
 * It answers: "Even if this appointment doesn't cover what's due TODAY,
 * is it correctly placed for the FUTURE milestone it targets?"
 *
 * Algorithm:
 *   1. If no future appointment → return N/A
 *   2. If detectedKM is null/NONE → NO FUTURE KM DETECTED
 *   3. If detectedKM is not in MILESTONES → INVALID KM TEXT
 *   4. If detectedKM is already completed → KM ALREADY COMPLETED
 *   5. Calculate eligibility date for detectedKM using existing engine
 *   6. Compare futureApptDate >= eligibilityDate
 *      → VALID FUTURE MILESTONE or FUTURE KM BOOKED TOO EARLY
 *
 * @param  {string}      detectedKMStr    Value of scheduling.detectedFutureKM
 * @param  {Date|null}   futureApptDate   Raw Date from the future appointment
 * @param  {Date|null}   dob              Patient date of birth
 * @param  {Set}         completedSet     Set of already-completed KM names
 * @param  {Object}      kmDates          Map of km name → completion Date
 * @return {{ detectedFutureKMEligDate, futurePlanningStatus, futurePlanningNotes }}
 */
function buildFutureKMPlanning(detectedKMStr, futureApptDate, dob, completedSet, kmDates) {

  // ── No future appointment ─────────────────────────────────────────────────
  if (!futureApptDate) {
    return {
      detectedFutureKMEligDate : 'N/A',
      futurePlanningStatus     : 'N/A',
      futurePlanningNotes      : 'No future appointment found.'
    };
  }

  // ── No KM detected in future visit reason ────────────────────────────────
  if (!detectedKMStr || detectedKMStr === 'NONE' || detectedKMStr === 'N/A') {
    return {
      detectedFutureKMEligDate : 'N/A',
      futurePlanningStatus     : 'NO FUTURE KM DETECTED',
      futurePlanningNotes      : 'No KM pattern was found in the future appointment visit reason.'
    };
  }

  // ── Validate the detected KM is a recognised milestone ───────────────────
  const milestoneIdx = MILESTONE_INDEX_MAP[detectedKMStr];
  const milestone    = milestoneIdx !== undefined ? MILESTONES[milestoneIdx] : null;
  if (!milestone) {
    return {
      detectedFutureKMEligDate : 'N/A',
      futurePlanningStatus     : 'INVALID KM TEXT',
      futurePlanningNotes      : '"' + detectedKMStr + '" is not a recognised milestone name.'
    };
  }

  // ── Guard: DOB required ───────────────────────────────────────────────────
  if (!dob) {
    return {
      detectedFutureKMEligDate : 'N/A',
      futurePlanningStatus     : 'N/A',
      futurePlanningNotes      : 'Cannot calculate eligibility without DOB.'
    };
  }

  // ── Already completed ─────────────────────────────────────────────────────
  if (completedSet.has(detectedKMStr)) {
    return {
      detectedFutureKMEligDate : _fmtDate(kmDates[detectedKMStr] || null),
      futurePlanningStatus     : 'KM ALREADY COMPLETED',
      futurePlanningNotes      :
        detectedKMStr + ' was already completed on ' +
        _fmtDate(kmDates[detectedKMStr] || null) +
        '. This future appointment cannot be a new ' + detectedKMStr + ' KM visit.'
    };
  }

  // ── Calculate eligibility for the detected future KM ─────────────────────
  // Uses the same gap-rule engine as the rest of the system.
  // prevKMDate is the most recently completed milestone before detectedKMStr.
  const prevKMDate = _getPrevKMDate(milestoneIdx, completedSet, kmDates);
  const elig     = calculateEligibility(milestone, dob, prevKMDate);
  const eligDate = elig.eligibilityDate;
  const isOnTime = futureApptDate >= eligDate;

  return {
    detectedFutureKMEligDate : _fmtDate(eligDate),
    futurePlanningStatus     : isOnTime ? 'VALID FUTURE MILESTONE' : 'FUTURE KM BOOKED TOO EARLY',
    futurePlanningNotes      : isOnTime
      ? 'Future appointment is scheduled for ' + detectedKMStr + ' KM and occurs on or after ' +
        'the calculated ' + detectedKMStr + ' eligibility date (' + _fmtDate(eligDate) + ').'
      : 'Future appointment is scheduled for ' + detectedKMStr + ' KM but occurs before ' +
        'the patient becomes eligible for ' + detectedKMStr +
        ' (eligibility date: ' + _fmtDate(eligDate) + ').'
  };
}

// =============================================================================
// SECTION 15D: COMPLETED KM CONFLICT DETECTION
// =============================================================================

/**
 * buildCompletedKMConflict() - Detects future appointments booked for a KM
 * that the patient has already completed.
 *
 * A conflict occurs when a future appointment's detected KM (via extractKM())
 * exactly matches a KM already in completedSet.  Only the earliest such
 * conflict is reported.
 *
 * Reuses CONFIG.FUTURE_VISIT_TYPES and extractKM() — no new regex or
 * detection logic.  Does not modify eligibility, scheduling, or completion data.
 *
 * @param  {Object} patient       Patient record with .allRows
 * @param  {Date}   today         Reference date
 * @param  {Set}    completedSet  Set of already-completed KM names
 * @return {{ conflictStatus: string, conflictDate: string }}
 */
function buildCompletedKMConflict(patient, today, completedSet) {
  const NO_CONFLICT = { conflictStatus: '', conflictDate: '' };

  if (!patient.allRows || patient.allRows.length === 0) return NO_CONFLICT;
  if (!completedSet || completedSet.size === 0) return NO_CONFLICT;

  const conflicts = [];

  patient.allRows.forEach(function(enc) {
    if (!enc.appointmentDate) return;
    if (enc.appointmentDate < today) return;   // strictly past appointments only — same-day is included

    const vtNorm = enc.visitType.toLowerCase();
    const isEligible = CONFIG.FUTURE_VISIT_TYPES.some(function(vt) {
      return vtNorm === vt || vtNorm.includes(vt);
    });
    if (!isEligible) return;

    const detectedKM = extractKM(enc.visitReason || '');
    if (!detectedKM) return;

    if (completedSet.has(detectedKM)) {
      conflicts.push({ km: detectedKM, date: enc.appointmentDate });
    }
  });

  if (conflicts.length === 0) return NO_CONFLICT;

  // Report the earliest conflict date
  conflicts.sort(function(a, b) { return a.date - b.date; });
  const first = conflicts[0];

  const isSameDay = first.date.getTime() === today.getTime();
  return {
    conflictStatus : (isSameDay ? 'CONFLICT – SAME DAY ' : 'CONFLICT – FUTURE ') + first.km + ' KM APPOINTMENT EXISTS',
    conflictDate   : _fmtDate(first.date)
  };
}

// =============================================================================
// SECTION 16: DATA QUALITY ENGINE
// =============================================================================

/**
 * runQualityChecks() - Runs a full suite of data quality validations.
 *
 * Checks performed:
 *   ✦ Missing DOB
 *   ✦ Missing appointment dates
 *   ✦ Future appointment dates
 *   ✦ Encounters before DOB
 *   ✦ Duplicate KM detection (same KM on multiple encounters)
 *   ✦ Multiple distinct KMs on the same calendar date
 *   ✦ Out-of-order KM sequence (chronologically inverted milestone order)
 *   ✦ Unrecognised visit reason text (no KM detected but row exists)
 *
 * @param  {Object}  patient  Patient record
 * @param  {Date}    today    Current date
 * @return {string[]}         Array of issue description strings
 */
function runQualityChecks(patient, today) {
  const issues = [];
  today = today || _today();

  // ── Missing DOB ────────────────────────────────────────────────────────────
  if (!patient.dob) {
    issues.push('MISSING DOB: Date of birth not found or invalid.');
  }

  // ── No encounters ──────────────────────────────────────────────────────────
  if (!patient.encounters || patient.encounters.length === 0) {
    issues.push('NO VALID ENCOUNTERS: No ANN VISIT rows found for this patient.');
    return issues; // nothing more to check
  }

  const encounters = patient.encounters;
  const dob        = patient.dob;

  // ── Missing appointment dates ──────────────────────────────────────────────
  const noDates = encounters.filter(function(e) { return !e.appointmentDate; });
  if (noDates.length > 0) {
    issues.push('MISSING DATES: ' + noDates.length + ' encounter(s) have no appointment date.');
  }

  // ── Future appointment dates ───────────────────────────────────────────────
  const future = encounters.filter(function(e) {
    return e.appointmentDate && e.appointmentDate > today;
  });
  if (future.length > 0) {
    issues.push(
      'FUTURE DATES: ' + future.length + ' encounter(s) have future dates: ' +
      future.map(function(e) { return _fmtDate(e.appointmentDate); }).join(', ')
    );
  }

  // ── Encounters before DOB ─────────────────────────────────────────────────
  if (dob) {
    const beforeBirth = encounters.filter(function(e) {
      return e.appointmentDate && e.appointmentDate < dob;
    });
    if (beforeBirth.length > 0) {
      issues.push(
        'BEFORE DOB: ' + beforeBirth.length + ' encounter(s) dated before ' + _fmtDate(dob)
      );
    }
  }

  // ── KM-level checks ───────────────────────────────────────────────────────
  const kmCount   = {};  // km → count
  const kmByDate  = {};  // dateStr → [km, …]

  encounters.forEach(function(enc) {
    if (!enc.appointmentDate) return;
    const km = extractKM(enc.visitReason);
    if (!km) return;

    // Duplicate KM count
    kmCount[km] = (kmCount[km] || 0) + 1;

    // Multiple KMs same date
    const dateKey = _fmtDate(enc.appointmentDate);
    if (!kmByDate[dateKey]) kmByDate[dateKey] = [];
    kmByDate[dateKey].push(km);
  });

  // Flag duplicates
  Object.keys(kmCount).forEach(function(km) {
    if (kmCount[km] > 1) {
      issues.push('DUPLICATE KM: "' + km + '" appears ' + kmCount[km] + ' times across encounters.');
    }
  });

  // Flag multiple distinct KMs on same date
  Object.keys(kmByDate).forEach(function(d) {
    const list = kmByDate[d];
    // Deduplicate then check
    const unique = list.filter(function(v, i, a) { return a.indexOf(v) === i; });
    if (unique.length > 1) {
      issues.push('SAME-DATE MULTIPLE KMs on ' + d + ': ' + unique.join(', '));
    }
  });

  // ── Out-of-order KM sequence ───────────────────────────────────────────────
  const chronoKMs = encounters
    .filter(function(e) { return e.appointmentDate && extractKM(e.visitReason); })
    .map(function(e) { return { km: extractKM(e.visitReason), date: e.appointmentDate }; })
    .sort(function(a, b) { return a.date - b.date; });

  for (let i = 1; i < chronoKMs.length; i++) {
    const prevIdx = MILESTONE_INDEX_MAP[chronoKMs[i - 1].km];
    const currIdx = MILESTONE_INDEX_MAP[chronoKMs[i].km];
    if (prevIdx !== undefined && currIdx !== undefined && currIdx < prevIdx) {
      issues.push(
        'OUT-OF-ORDER: ' + chronoKMs[i].km +
        ' (' + _fmtDate(chronoKMs[i].date) + ')' +
        ' recorded chronologically after ' + chronoKMs[i - 1].km +
        ' (' + _fmtDate(chronoKMs[i - 1].date) + ').'
      );
    }
  }

  return issues;
}

// =============================================================================
// SECTION 17: PATIENT SUMMARY BUILDER
// =============================================================================

/**
 * buildPatientSummary() - Master orchestrator for a single patient.
 *
 * Calls every engine in turn and assembles the final output row array.
 * Output columns match OUTPUT_HEADERS exactly (same index positions).
 *
 * @param  {string}         patientId
 * @param  {Object}         patient           Patient record from groupPatients()
 * @param  {Date}           today
 * @param  {Set<string>}    registryAccounts  Set of ACTIVE account numbers
 * @param  {Map<string,string>} registryPhones  Map of acctNo → Home Phone
 * @param  {Map<string,string>} registryCellPhones  Map of acctNo → Cell Phone
 * @return {Array}                             Output row matching OUTPUT_HEADERS
 */
function buildPatientSummary(patientId, patient, today, registryAccounts, registryPhones, registryCellPhones) {
  const dob        = patient.dob;
  const encounters = patient.encounters || [];

  // ── Step 1: Collect completed KMs ─────────────────────────────────────────
  // De-duplicate: keep first occurrence of each KM name (by encounter date order).
  // A KM only counts as completed when the visit status indicates the visit was
  // actually completed (CHK / Check Out / Survey / Complete / etc.).
  // Visit Type is NOT a filter here — any visit type qualifies as long as a KM
  // is detected in Visit Reason and the Visit Status is a completed status.
  const completedKMs  = [];     // [{km, date}] in milestone order
  const completedSet  = new Set();
  const kmDates       = {};     // km name → Date

  (patient.allRows || []).forEach(function(enc) {
    if (!enc.appointmentDate) return;
    // ── STATUS GATE: only credit visits with a completed status ──────────────
    if (!_isCompletedStatus(enc.visitStatus)) return;
    const km = extractKM(enc.visitReason);
    if (km && !completedSet.has(km)) {
      completedSet.add(km);
      kmDates[km] = enc.appointmentDate;
      completedKMs.push({ km: km, date: enc.appointmentDate });
    }
  });

  // Sort completed KMs by canonical milestone order (not visit date)
  completedKMs.sort(function(a, b) {
    const ai = MILESTONE_INDEX_MAP[a.km] !== undefined ? MILESTONE_INDEX_MAP[a.km] : 999;
    const bi = MILESTONE_INDEX_MAP[b.km] !== undefined ? MILESTONE_INDEX_MAP[b.km] : 999;
    return ai - bi;
  });

  // ── Step 2: Find missed KMs ────────────────────────────────────────────────
  const missedKMs = findMissedKMs(dob, today, completedSet);

  // ── Step 3: Current due KM + eligibility ──────────────────────────────────
  const currentDue = findCurrentDueKM(dob, today, completedKMs, completedSet, kmDates);

  // ── Step 4: Next KM after current due ─────────────────────────────────────
  let nextKM              = 'N/A';
  let nextKMEligDate      = null;

  if (currentDue.dueKM && currentDue.dueKM !== 'All Complete' && currentDue.dueKM !== 'Unknown') {
    const dueIdx = MILESTONE_INDEX_MAP[currentDue.dueKM];
    if (dueIdx !== undefined && dueIdx < MILESTONES.length - 1) {
      const nextMs       = MILESTONES[dueIdx + 1];
      nextKM             = nextMs.name;
      // Approximate next eligibility: the later of milestone birthday and
      // current-due milestone date + gap rule
      const nextBirthday = calculateMilestoneDate(dob, nextMs.months);
      const nextAfterDue = currentDue.eligibilityDate
        ? _addMonths(currentDue.eligibilityDate, nextMs.gapRule)
        : null;
      nextKMEligDate = (nextAfterDue && nextAfterDue > nextBirthday)
        ? nextAfterDue
        : nextBirthday;
    }
  }

  // ── Step 4b: KM Window End Date, Days Remaining, Window Priority ─────────
  const kmWindowEndDate       = calculateKMWindowEndDate(dob, currentDue.dueKM);
  const daysRemainingInWindow = kmWindowEndDate !== null
    ? Math.floor((kmWindowEndDate - today) / 86400000)
    : null;
  const kmWindowPriority = kmWindowEndDate === null
    ? 'N/A'
    : (daysRemainingInWindow <= 30 ? 'HIGH' : daysRemainingInWindow <= 90 ? 'MEDIUM' : 'LOW');

  // ── Step 5: Last encounter info ────────────────────────────────────────────
  let lastEncDate            = null;
  let daysSinceLastEnc       = 'N/A';

  if (encounters.length > 0) {
    lastEncDate = encounters[encounters.length - 1].appointmentDate;
    if (lastEncDate) {
      daysSinceLastEnc = Math.floor((today - lastEncDate) / 86400000);
    }
  }

  // ── Step 6: Last completed KM ─────────────────────────────────────────────
  let lastCompletedKM = 'None';
  let lastKMDate      = null;

  if (completedKMs.length > 0) {
    const last      = completedKMs[completedKMs.length - 1];
    lastCompletedKM = last.km;
    lastKMDate      = last.date;
  }

  // ── Step 7: Fluoride ──────────────────────────────────────────────────────
  const fluorideDue = calculateFluoride(currentDue.dueKM);

  // ── Step 8: KM status map for progression string ──────────────────────────
  const kmStatus = {};
  MILESTONES.forEach(function(m) {
    if (completedSet.has(m.name)) {
      kmStatus[m.name] = 'Completed';
    } else if (missedKMs.indexOf(m.name) !== -1) {
      kmStatus[m.name] = 'Missed';
    } else if (currentDue.dueKM === m.name) {
      kmStatus[m.name] = (currentDue.status === 'DUE NOW') ? 'Due' : 'Pending';
    } else {
      kmStatus[m.name] = 'Future';
    }
  });

  // ── Step 9: Timeline strings ───────────────────────────────────────────────
  const kmTimeline      = buildKMTimeline(completedKMs);
  const encTimeline     = buildEncounterTimeline(encounters);
  const kmProgression   = buildKMProgression(kmStatus);

  // ── Step 10: Data quality ──────────────────────────────────────────────────
  const qualityIssues = runQualityChecks(patient, today);

  // ── Step 11: Validation notes ─────────────────────────────────────────────
  const validationNotes = _buildValidationNotes(dob, completedKMs, missedKMs, kmDates);

  // ── Step 12: Future appointment check (Validation A — KM match) ─────────
  const futureAppt  = findFutureAppointment(patient, today);
  const scheduling  = buildSchedulingStatus(currentDue, futureAppt);

  // ── Step 12b: Future KM Planning analysis (Validation B — independent) ───
  // Evaluates whether the Detected Future KM is correctly scheduled for its
  // own milestone, regardless of whether it matches the Current Due KM.
  const futurePlanning = buildFutureKMPlanning(
    scheduling.detectedFutureKM,
    futureAppt ? futureAppt.appointmentDate : null,
    dob,
    completedSet,
    kmDates
  );

  // ── Step 12c: Completed KM conflict detection ─────────────────────────────
  // Checks whether any future appointment targets a KM the patient has already
  // completed.  Uses the same extractKM() and FUTURE_VISIT_TYPES as the rest
  // of the system — no new detection logic.
  const conflict = buildCompletedKMConflict(patient, today, completedSet);

  // ── Step 13: Audit notes (includes future appointment narrative) ──────────
  const auditNotes = _buildAuditNotes(patient, completedKMs, missedKMs, currentDue, kmDates, dob, scheduling);

  // ── Step 13b: Merge Future KM Planning Status into Scheduling Status ─────
  // The two used to be separate columns with overlapping information. Now
  // Scheduling Status is the single source of truth: when planning info
  // exists (i.e. is not 'N/A'), it is appended in parentheses.
  let schedulingStatusDisplay = scheduling.schedulingStatus;
  if (futurePlanning.futurePlanningStatus && futurePlanning.futurePlanningStatus !== 'N/A') {
    schedulingStatusDisplay += ' (' + futurePlanning.futurePlanningStatus + ')';
  }

  // ── Step 14: Registry lookups (Home Phone + Status) ─────────────────────
  const homePhone      = (registryPhones && registryPhones.has(patientId))
    ? registryPhones.get(patientId)
    : '';
  const registryStatus = (registryAccounts && registryAccounts.has(patientId))
    ? 'ACTIVE'
    : 'INACTIVE';
  const cellPhone       = (registryCellPhones && registryCellPhones.has(patientId))
    ? registryCellPhones.get(patientId)
    : '';

  // ── Step 15: Remaining KM count (not missed, not completed) ──────────────
  const remainingCount = MILESTONES.filter(function(m) {
    return !completedSet.has(m.name) && missedKMs.indexOf(m.name) === -1;
  }).length;

  // ── Assemble output row (must match OUTPUT_HEADERS order) ─────────────────
  return [
    patientId,                                                     //  0 Patient Acct No
    patient.name || 'N/A',                                         //  1 Patient Name
    _fmtDate(dob),                                                 //  2 DOB
    homePhone,                                                     //  3 Home Phone
    cellPhone,                                                     //  4 Cell Phone
    _ageDisplay(dob, today),                                       //  5 Current Age
    lastCompletedKM,                                               //  6 Last Completed KM
    _fmtDate(lastKMDate),                                          //  7 Last KM Date
    currentDue.dueKM || 'N/A',                                    //  8 Current Due KM
    _fmtDate(currentDue.eligibilityDate),                          //  9 Current Eligibility Date
    _fmtDate(kmWindowEndDate),                                     // 10 KM Eligibility End Date
    daysRemainingInWindow !== null ? daysRemainingInWindow : '',   // 11 Days Remaining In Current KM Window
    kmWindowPriority,                                              // 12 KM Window Priority
    currentDue.status,                                             // 13 Eligibility Status
    nextKM,                                                        // 14 Next KM
    _fmtDate(nextKMEligDate),                                      // 15 Next KM Eligibility Date
    remainingCount,                                                // 16 Remaining KM Count
    // ── Future Appointment Validation ───────────────────────────────────────
    scheduling.futureApptFound,                                    // 17 Future Appointment Found
    scheduling.futureApptDate,                                     // 18 Future Appointment Date
    scheduling.futureApptType,                                     // 19 Future Appointment Type
    scheduling.detectedFutureKM,                                   // 20 Detected Future KM
    scheduling.futureKMReserved,                                   // 21 Future KM Reserved
    scheduling.validFutureAppt,                                    // 22 Valid Future Appointment
    schedulingStatusDisplay,                                       // 23 Scheduling Status (merged with planning status)
    scheduling.callRequired,                                       // 24 Call Required
    futurePlanning.detectedFutureKMEligDate,                       // 25 Detected Future KM Eligibility Date
    // ── Registry Validation ─────────────────────────────────────────────────
    registryStatus,                                                // 26 Registry Status
    // ── Completed KM Conflict Detection ─────────────────────────────────────
    conflict.conflictStatus,                                       // 27 Completed KM Future Appointment Conflict
    conflict.conflictDate                                          // 28 Future KM Conflict Date
  ];
}

/**
 * _buildAuditNotes() - Constructs a thorough audit trail narrative, including
 * the future appointment validation result.
 *
 * @param {Object} patient
 * @param {Array}  completedKMs
 * @param {Array}  missedKMs
 * @param {Object} currentDue
 * @param {Object} kmDates
 * @param {Date}   dob
 * @param {Object} scheduling  Result from buildSchedulingStatus()
 * @return {string}
 */
function _buildAuditNotes(patient, completedKMs, missedKMs, currentDue, kmDates, dob, scheduling) {
  const p = [];

  p.push('DOB: ' + _fmtDate(dob));

  // Completed KMs
  if (completedKMs.length > 0) {
    p.push(
      'Completed (' + completedKMs.length + '): ' +
      completedKMs.map(function(k) {
        return k.km + ' on ' + _fmtDate(k.date);
      }).join(', ')
    );
  } else {
    p.push('Completed: None');
  }

  // Missed KMs
  if (missedKMs.length > 0) {
    p.push('Missed KMs: ' + missedKMs.join(', '));
  }

  // Current due + rule
  p.push('Current Due: ' + currentDue.dueKM + ' [' + currentDue.status + ']');
  p.push('Governing Rule: ' + currentDue.explanation);

  // ── Future appointment audit narrative ────────────────────────────────────
  if (scheduling) {
    const eligDateStr = _fmtDate(currentDue.eligibilityDate);

    if (scheduling.futureApptFound === 'YES') {
      // Line 1: core facts
      p.push(
        'FUTURE APPOINTMENT: Current Due KM = ' + currentDue.dueKM + '.' +
        ' Eligibility Date = ' + eligDateStr + '.' +
        ' Future Appointment = ' + scheduling.futureApptDate + '.' +
        ' Visit Reason = "' + scheduling.futureApptReason + '".' +
        ' Detected Future KM = ' + scheduling.detectedFutureKM + '.' +
        ' KM Match Status = ' + scheduling.kmMatchStatus + '.'
      );

      // Line 2: outcome
      if (scheduling.validFutureAppt === 'YES') {
        p.push(
          'Appointment date is on or after eligibility date and KM matches. ' +
          'Appointment is valid. No outreach required.'
        );
      } else if (scheduling.kmMatchStatus === 'BEFORE ELIGIBILITY DATE') {
        p.push(
          'Appointment occurs before eligibility date and cannot satisfy KM. ' +
          'Outreach required.'
        );
      } else if (scheduling.kmMatchStatus === 'NO KM FOUND') {
        p.push(
          'Appointment date is valid but no KM was detected in Visit Reason. ' +
          'Appointment cannot satisfy KM requirement. Outreach required.'
        );
      } else if (scheduling.kmMatchStatus === 'WRONG KM') {
        p.push(
          'Appointment date is valid but detected KM (' + scheduling.detectedFutureKM +
          ') does not match current due KM (' + currentDue.dueKM + '). ' +
          'Appointment cannot satisfy KM requirement. Outreach required.'
        );
      }
    } else if (scheduling.futureApptFound === 'NO' && currentDue.status === 'DUE NOW') {
      p.push(
        'FUTURE APPOINTMENT: Current Due KM = ' + currentDue.dueKM + '.' +
        ' Eligibility Date = ' + eligDateStr + '.' +
        ' No future appointment found. Outreach required.'
      );
    }

    p.push('Scheduling Status: ' + scheduling.schedulingStatus);
    p.push('Call Required: ' + scheduling.callRequired);
  }

  return p.join('\n');
}

/**
 * _buildValidationNotes() - Builds per-transition gap and age validation log.
 *
 * @param {Date}   dob
 * @param {Array}  completedKMs
 * @param {Array}  missedKMs
 * @param {Object} kmDates
 * @return {string}
 */
function _buildValidationNotes(dob, completedKMs, missedKMs, kmDates) {
  const notes = [];

  for (let i = 1; i < completedKMs.length; i++) {
    const prev = completedKMs[i - 1];
    const curr = completedKMs[i];
    if (!prev.date || !curr.date) continue;

    const prevMs = MILESTONE_MAP[prev.km];
    const currMs = MILESTONE_MAP[curr.km];
    if (!prevMs || !currMs) continue;

    // Gap check
    const actualGapDays   = (curr.date - prev.date) / 86400000;
    const actualGapMonths = actualGapDays / 30.4375;
    const requiredGap     = currMs.gapRule;
    const gapOk           = actualGapMonths >= (requiredGap - 0.15); // 4-day tolerance

    notes.push(
      (gapOk ? '✓ GAP OK' : '⚠ GAP VIOLATION') +
      ': ' + prev.km + '→' + curr.km +
      ' actual=' + actualGapMonths.toFixed(1) + 'mo' +
      ' required=' + requiredGap + 'mo'
    );

    // Age check
    if (dob && curr.date) {
      const ageAtVisit = calculateAge(dob, curr.date);
      const ageOk      = ageAtVisit >= currMs.months;
      notes.push(
        (ageOk ? '✓ AGE OK' : '⚠ AGE VIOLATION') +
        ': ' + curr.km + ' at age ' + ageAtVisit + 'mo (required ≥ ' + currMs.months + 'mo)'
      );
    }
  }

  if (missedKMs.length > 0) {
    notes.push('Missed milestones: ' + missedKMs.join(', '));
  }

  if (notes.length === 0) {
    return completedKMs.length > 0
      ? 'All gap and age validations passed (' + completedKMs.length + ' KMs checked).'
      : 'No KMs to validate.';
  }

  return notes.join('\n');
}

/**
 * _buildErrorRow() - Returns a placeholder output row when processing fails.
 *
 * @param {string} patientId
 * @param {Object} patient
 * @param {string} errorMsg
 * @return {Array}
 */
function _buildErrorRow(patientId, patient, errorMsg, registryAccounts) {
  const row = new Array(OUTPUT_HEADERS.length).fill('—');
  row[0]  = patientId;
  row[1]  = (patient && patient.name) ? patient.name : 'N/A';
  row[2]  = _fmtDate(patient && patient.dob ? patient.dob : null);
  row[3]  = '';                   // Home Phone (blank for error rows)
  row[4]  = '';                   // Cell Phone (blank for error rows)
  row[13] = 'PROCESSING ERROR';   // Eligibility Status
  row[17] = 'N/A';                // Future Appointment Found
  row[18] = 'N/A';                // Future Appointment Date
  row[19] = 'N/A';                // Future Appointment Type
  row[20] = 'N/A';                // Detected Future KM
  row[21] = 'N/A';                // Future KM Reserved
  row[22] = 'N/A';                // Valid Future Appointment
  row[23] = 'PROCESSING ERROR: ' + errorMsg; // Scheduling Status
  row[24] = 'N/A';                // Call Required
  row[25] = 'N/A';                // Detected Future KM Eligibility Date
  row[26] = (registryAccounts && registryAccounts.has(patientId)) ? 'ACTIVE' : 'INACTIVE'; // Registry Status
  row[27] = '';   // Completed KM Future Appointment Conflict (blank = not applicable for error rows)
  row[28] = '';   // Future KM Conflict Date
  return row;
}

// =============================================================================
// SECTION 18: RESULTS WRITER
// =============================================================================

/**
 * writeResults() - Writes all output rows to the report sheet.
 *
 * Strategy:
 *   - Clear or create the output sheet.
 *   - Prepend the header row.
 *   - Write in CONFIG.BATCH_SIZE chunks to stay within Apps Script quotas.
 *
 * @param  {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param  {Array[]} outputRows  Array of output row arrays
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function writeResults(ss, outputRows) {
  // ═══════════════════════════════════════════════════════════════════════════
  // WHY THIS IS WRITTEN THIS WAY:
  //
  // Apps Script caches sheet objects internally.  Calling clear() on a sheet
  // that previously held filters / banding / CF rules leaves stale metadata
  // bound to the old sheet ID.  Any subsequent getRange().setValues() call
  // causes the runtime to look up that cached ID and fail with:
  //   "A sheet with ID 'xxxxxxxxx' does not exist."
  //
  // The only 100% reliable remedy is:
  //   1. DELETE the old sheet — removes the stale ID from the API graph.
  //   2. SpreadsheetApp.flush() — forces the deletion to be committed to the
  //      server BEFORE we create the new sheet.
  //   3. INSERT a brand-new sheet — new sheet, new clean ID.
  //   4. SpreadsheetApp.flush() — stabilises the insert.
  //   5. Re-fetch the sheet BY NAME — never trust a cached reference across
  //      flush boundaries; always get a fresh handle.
  //   6. SpreadsheetApp.flush() after each chunk write — keeps the API
  //      connection alive and prevents quota-related ID invalidation on large
  //      datasets.
  // ═══════════════════════════════════════════════════════════════════════════

  // ── Step 1: Remove any existing output sheet ──────────────────────────────
  const existing = ss.getSheetByName(CONFIG.OUTPUT_SHEET_NAME);
  if (existing) {
    // Google Sheets requires ≥ 1 visible sheet — add a placeholder if needed
    if (ss.getSheets().length === 1) {
      ss.insertSheet('_km_tmp_');
      SpreadsheetApp.flush(); // commit the placeholder before deleting
    }
    ss.deleteSheet(existing);
    SpreadsheetApp.flush(); // ← CRITICAL: commit the delete before any insert
  }

  // ── Step 2: Create a brand-new output sheet ───────────────────────────────
  ss.insertSheet(CONFIG.OUTPUT_SHEET_NAME);
  SpreadsheetApp.flush(); // ← CRITICAL: stabilise the insert before writing

  // Re-fetch by name — this gives a guaranteed-fresh reference with a clean ID
  const outSheet = ss.getSheetByName(CONFIG.OUTPUT_SHEET_NAME);
  if (!outSheet) {
    throw new Error(
      'Failed to create output sheet "' + CONFIG.OUTPUT_SHEET_NAME + '". ' +
      'Please check spreadsheet permissions and try again.'
    );
  }

  // ── Step 3: Write data in batches ─────────────────────────────────────────
  const allData = [OUTPUT_HEADERS].concat(outputRows);
  const numRows = allData.length;
  const numCols = OUTPUT_HEADERS.length;

  if (numRows <= CONFIG.BATCH_SIZE) {
    // Small dataset — single atomic write
    outSheet.getRange(1, 1, numRows, numCols).setValues(allData);
    SpreadsheetApp.flush();
  } else {
    // Large dataset — chunked writes; flush after each chunk to prevent
    // the API from invalidating the sheet reference on long-running writes
    for (let start = 0; start < numRows; start += CONFIG.BATCH_SIZE) {
      const chunk = allData.slice(start, start + CONFIG.BATCH_SIZE);
      outSheet.getRange(start + 1, 1, chunk.length, numCols).setValues(chunk);
      SpreadsheetApp.flush(); // ← commit chunk before next iteration
      Logger.log('  Written rows ' + (start + 1) + '–' + (start + chunk.length));
    }
  }

  // ── Step 4: Remove the temporary placeholder sheet if it was created ──────
  const tmp = ss.getSheetByName('_km_tmp_');
  if (tmp) {
    ss.deleteSheet(tmp);
    SpreadsheetApp.flush();
  }

  // Return a fresh reference (not the one from before the final flush)
  return ss.getSheetByName(CONFIG.OUTPUT_SHEET_NAME);
}

// =============================================================================
// SECTION 19: REPORT FORMATTING
// =============================================================================

/**
 * formatReport() - Applies the full professional formatting suite.
 *
 * Applied in order to avoid Sheets API conflicts:
 *   1. Header style (background, font, weight, alignment)
 *   2. Freeze rows and columns
 *   3. Auto-filter
 *   4. Alternating row colours
 *   5. Wrap strategy for timeline columns
 *   6. Conditional formatting rules
 *   7. Column widths
 *   8. Data font + alignment
 *   9. Sheet tab colour
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} dataRowCount  Number of data rows (excluding header)
 */
function formatReport(sheet, dataRowCount) {
  if (dataRowCount === 0) return;

  const totalRows = dataRowCount + 1; // include header
  const totalCols = OUTPUT_HEADERS.length;

  // ── 1. Header ─────────────────────────────────────────────────────────────
  const hdrRange = sheet.getRange(1, 1, 1, totalCols);
  hdrRange
    .setBackground(CONFIG.COLORS.HEADER_BG)
    .setFontColor(CONFIG.COLORS.HEADER_FG)
    .setFontWeight('bold')
    .setFontSize(11)
    .setFontFamily('Google Sans, Arial, sans-serif')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sheet.setRowHeight(1, 44);

  // ── 2. Freeze ─────────────────────────────────────────────────────────────
  sheet.setFrozenRows(1);
  // Patient Acct No, Patient Name, DOB, Home Phone, Cell Phone, Current Age —
  // the full demographic cluster — stay visible without horizontal scrolling.
  sheet.setFrozenColumns(6);

  // ── 3. Filter ─────────────────────────────────────────────────────────────
  // Remove any pre-existing filter before creating a new one (safe on fresh sheets too)
  try { if (sheet.getFilter()) sheet.getFilter().remove(); } catch (e) { /* none */ }
  sheet.getRange(1, 1, totalRows, totalCols).createFilter();

  // ── 4. Alternating row colours ────────────────────────────────────────────
  // Apply via banding (more performant than per-row calls)
  try {
    const dataRange = sheet.getRange(2, 1, dataRowCount, totalCols);
    dataRange.applyRowBanding(
      SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false
    );
  } catch (e) {
    // If banding fails (e.g. already applied), skip — not critical
    Logger.log('Banding skipped: ' + e.message);
  }

  // ── 5. Wrap text for long-content columns ─────────────────────────────────
  // Scheduling Status (col 24) and Completed KM Conflict (col 28) can both
  // contain long values — wrap both columns.
  [24, 28].forEach(function(col) {
    sheet.getRange(2, col, dataRowCount, 1)
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  });

  // ── 6. Conditional formatting ─────────────────────────────────────────────
  _applyConditionalFormatting(sheet, dataRowCount);

  // ── 7. Column widths ──────────────────────────────────────────────────────
  _applyColumnWidths(sheet);

  // ── 8. Data cell font + alignment ─────────────────────────────────────────
  sheet.getRange(2, 1, dataRowCount, totalCols)
    .setFontFamily('Roboto, Arial, sans-serif')
    .setFontSize(10)
    .setVerticalAlignment('top');

  // ── 9. Tab colour ─────────────────────────────────────────────────────────
  sheet.setTabColor('#1a3a5c');

  // ── Default row height for data rows (readability) ────────────────────────
  // setRowHeights is more efficient than per-row calls
  sheet.setRowHeightsForced(2, dataRowCount, 20);

  Logger.log('Formatting applied to ' + dataRowCount + ' data rows.');
}

/**
 * _applyConditionalFormatting() - Adds colour rules to key columns.
 *
 * Rules:
 *   Eligibility Status (col 11):
 *     DUE NOW        → Green bg / white text
 *     FUTURE ELIGIBLE→ Yellow bg / dark text
 *     ALL COMPLETE   → Blue bg / white text
 *     MISSING DOB    → Orange bg
 *     ERROR          → Red bg
 *
 *   KM Window Priority (col 11): HIGH/MEDIUM/LOW → Red/Orange/Green
 *   Eligibility Status (col 12): DUE NOW/FUTURE/ALL COMPLETE → Green/Yellow/Blue
 *
 * @param {Sheet}  sheet
 * @param {number} dataRowCount
 */
function _applyConditionalFormatting(sheet, dataRowCount) {
  // 1-based column numbers matching OUTPUT_HEADERS (27 columns)
  const winPriorityRange = sheet.getRange(2, 13, dataRowCount, 1); // KM Window Priority (col 13)
  const statusRange      = sheet.getRange(2, 14, dataRowCount, 1); // Eligibility Status (col 14)
  const validApptRange   = sheet.getRange(2, 23, dataRowCount, 1); // Valid Future Appt  (col 23)
  const schedStatusRange = sheet.getRange(2, 24, dataRowCount, 1); // Scheduling Status  (col 24)
  const callReqRange     = sheet.getRange(2, 25, dataRowCount, 1); // Call Required      (col 25)
  const registryRange    = sheet.getRange(2, 27, dataRowCount, 1); // Registry Status    (col 27)
  const conflictRange    = sheet.getRange(2, 28, dataRowCount, 1); // KM Conflict        (col 28)
  const rules            = [];

  // ── KM Window Priority (col 11) ───────────────────────────────────────────
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('HIGH')
    .setBackground(CONFIG.COLORS.MISSED_BG)
    .setFontColor(CONFIG.COLORS.MISSED_FG)
    .setRanges([winPriorityRange]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('MEDIUM')
    .setBackground('#FF8800')
    .setFontColor('#FFFFFF')
    .setRanges([winPriorityRange]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('LOW')
    .setBackground(CONFIG.COLORS.DUE_NOW_BG)
    .setFontColor(CONFIG.COLORS.DUE_NOW_FG)
    .setRanges([winPriorityRange]).build());

  // ── Eligibility Status (col 11) ───────────────────────────────────────────

  // DUE NOW → Green
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('DUE NOW')
    .setBackground(CONFIG.COLORS.DUE_NOW_BG)
    .setFontColor(CONFIG.COLORS.DUE_NOW_FG)
    .setRanges([statusRange]).build());

  // FUTURE ELIGIBLE → Yellow
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('FUTURE ELIGIBLE')
    .setBackground(CONFIG.COLORS.FUTURE_BG)
    .setFontColor(CONFIG.COLORS.FUTURE_FG)
    .setRanges([statusRange]).build());

  // ALL COMPLETE → Blue
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('ALL COMPLETE')
    .setBackground(CONFIG.COLORS.COMPLETED_BG)
    .setFontColor(CONFIG.COLORS.COMPLETED_FG)
    .setRanges([statusRange]).build());

  // MISSING DOB → Orange
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextContains('MISSING')
    .setBackground('#FF8800')
    .setFontColor('#FFFFFF')
    .setRanges([statusRange]).build());

  // ERROR → Red
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextContains('ERROR')
    .setBackground(CONFIG.COLORS.MISSED_BG)
    .setFontColor(CONFIG.COLORS.MISSED_FG)
    .setRanges([statusRange]).build());

  // ── Scheduling Status (col 24) ────────────────────────────────────────────
  // Uses whenTextStartsWith — Scheduling Status may now carry a parenthetical
  // Future KM Planning suffix, e.g. "DUE NOW - INVALID FUTURE APPOINTMENT
  // (FUTURE KM BOOKED TOO EARLY)" — so exact match would miss it.

  // COMPLETED → Blue
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextStartsWith('COMPLETED')
    .setBackground(CONFIG.COLORS.COMPLETED_BG)
    .setFontColor(CONFIG.COLORS.COMPLETED_FG)
    .setRanges([schedStatusRange]).build());

  // DUE NOW - FUTURE APPOINTMENT EXISTS → Green (no action needed)
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextStartsWith('DUE NOW - FUTURE APPOINTMENT EXISTS')
    .setBackground(CONFIG.COLORS.DUE_NOW_BG)
    .setFontColor(CONFIG.COLORS.DUE_NOW_FG)
    .setRanges([schedStatusRange]).build());

  // DUE NOW - NO APPOINTMENT → Red (needs call)
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextStartsWith('DUE NOW - NO APPOINTMENT')
    .setBackground(CONFIG.COLORS.MISSED_BG)
    .setFontColor(CONFIG.COLORS.MISSED_FG)
    .setRanges([schedStatusRange]).build());

  // DUE NOW - INVALID FUTURE APPOINTMENT → Orange (appointment exists but unusable)
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextStartsWith('DUE NOW - INVALID FUTURE APPOINTMENT')
    .setBackground('#FF8800')
    .setFontColor('#FFFFFF')
    .setRanges([schedStatusRange]).build());

  // NOT YET ELIGIBLE → Yellow
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextStartsWith('NOT YET ELIGIBLE')
    .setBackground(CONFIG.COLORS.FUTURE_BG)
    .setFontColor(CONFIG.COLORS.FUTURE_FG)
    .setRanges([schedStatusRange]).build());

  // ── Call Required (col 25) ────────────────────────────────────────────────

  // Call Required = YES → Red
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('YES')
    .setBackground(CONFIG.COLORS.MISSED_BG)
    .setFontColor(CONFIG.COLORS.MISSED_FG)
    .setRanges([callReqRange]).build());

  // Call Required = NO → Green
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('NO')
    .setBackground(CONFIG.COLORS.DUE_NOW_BG)
    .setFontColor(CONFIG.COLORS.DUE_NOW_FG)
    .setRanges([callReqRange]).build());

  // ── Valid Future Appointment (col 22) ────────────────────────────────────

  // YES → Green
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('YES')
    .setBackground('#D4EDDA')
    .setFontColor('#155724')
    .setRanges([validApptRange]).build());

  // NO → Light red (invalid appointment)
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('NO')
    .setBackground('#FFE0E0')
    .setFontColor('#CC0000')
    .setRanges([validApptRange]).build());

  // Future KM Planning Status no longer exists as a separate column — its
  // values are appended in parentheses onto Scheduling Status instead (see
  // the whenTextStartsWith rules above and buildPatientSummary()).

  // ── Registry Status (col 27) ──────────────────────────────────────────────

  // ACTIVE → Green
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('ACTIVE')
    .setBackground('#D4EDDA')
    .setFontColor('#155724')
    .setRanges([registryRange]).build());

  // INACTIVE → Light red
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('INACTIVE')
    .setBackground('#FFE0E0')
    .setFontColor('#CC0000')
    .setRanges([registryRange]).build());

  // ── Completed KM Conflict (col 28) ────────────────────────────────────────

  // CONFLICT → Orange (needs staff review — appointment should be cancelled)
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextStartsWith('CONFLICT')
    .setBackground('#FF8800')
    .setFontColor('#FFFFFF')
    .setRanges([conflictRange]).build());

  sheet.setConditionalFormatRules(rules);
}

/**
 * _applyColumnWidths() - Sets pixel widths for each output column.
 *
 * @param {Sheet} sheet
 */
function _applyColumnWidths(sheet) {
  // 1-based column index → pixel width
  const widths = {
     1: 130,   // Patient Acct No
     2: 165,   // Patient Name
     3: 100,   // DOB
     4: 130,   // Home Phone
     5: 130,   // Cell Phone
     6: 120,   // Current Age
     7: 135,   // Last Completed KM
     8: 120,   // Last KM Date
     9: 125,   // Current Due KM
    10: 165,   // Current Eligibility Date
    11: 195,   // KM Eligibility End Date
    12: 215,   // Days Remaining In Current KM Window
    13: 150,   // KM Window Priority
    14: 145,   // Eligibility Status
    15: 105,   // Next KM
    16: 185,   // Next KM Eligibility Date
    17: 155,   // Remaining KM Count
    // ── Future Appointment Validation ───────────────────────────────────────
    18: 170,   // Future Appointment Found
    19: 170,   // Future Appointment Date
    20: 290,   // Future Appointment Type
    21: 160,   // Detected Future KM
    22: 230,   // Future KM Reserved
    23: 190,   // Valid Future Appointment
    24: 340,   // Scheduling Status (may carry a planning-status suffix)
    25: 130,   // Call Required
    26: 235,   // Detected Future KM Eligibility Date
    // ── Registry ────────────────────────────────────────────────────────────
    27: 120,   // Registry Status
    // ── Completed KM Conflict ───────────────────────────────────────────────
    28: 320,   // Completed KM Future Appointment Conflict
    29: 130    // Future KM Conflict Date
  };

  Object.keys(widths).forEach(function(col) {
    sheet.setColumnWidth(parseInt(col), widths[col]);
  });
}

// =============================================================================
// SECTION 20: HELPER UTILITIES
// =============================================================================

/**
 * _str() - Safely converts a value to a trimmed string.
 * @param {*} v
 * @return {string}
 */
function _str(v) {
  return v != null ? String(v).trim() : '';
}

/**
 * _alert() - Shows a UI alert (gracefully degrades if no UI context).
 * @param {string} msg
 */
function _alert(msg) {
  try {
    SpreadsheetApp.getUi().alert(msg);
  } catch (e) {
    Logger.log('ALERT: ' + msg);
  }
}

/**
 * _isCompletedStatus() - Returns true when a visit status string indicates the
 * visit was actually completed (CHK / Check Out / Survey / Complete / etc.).
 *
 * If CONFIG.COMPLETED_STATUSES is empty, every status passes (no filter).
 *
 * @param  {string}  status  Raw Visit Status cell value
 * @return {boolean}
 */
function _isCompletedStatus(status) {
  if (!CONFIG.COMPLETED_STATUSES || CONFIG.COMPLETED_STATUSES.length === 0) return true;
  const norm = String(status || '').toLowerCase().trim();
  return CONFIG.COMPLETED_STATUSES.some(function(s) {
    return norm === s || norm.includes(s);
  });
}

// =============================================================================
// SECTION 21: TEST HARNESS
// =============================================================================

/**
 * runTestHarness() - Generates a synthetic encounter dataset covering all
 * major rule paths, then runs the full pipeline.
 *
 * Scenarios covered:
 *   PT001 — Compliant newborn through 6M (7mo old); 9M due
 *   PT002 — Complete through 15M (20mo old); 18M due (1-month infant gap rule)
 *   PT003 — Sparse visits: NB, 12M, 5Y (now 5yo); many missed KMs
 *   PT004 — Missing DOB — quality issue flagged
 *   PT005 — Teenager, 13Y just completed
 *   PT006 — Complete through 36M (~4yr 2mo old); 4Y due + fluoride YES
 *   PT007 — Adult 22Y just completed; 23Y upcoming
 *   PT008 — Duplicate KM scenario (quality warning)
 *   PT009 — Out-of-order KM (quality warning)
 */
function runTestHarness() {
  Logger.log('=== TEST HARNESS START ===');

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Create / clear source sheet
  let src = ss.getSheetByName(CONFIG.SOURCE_SHEET_NAME);
  if (!src) {
    src = ss.insertSheet(CONFIG.SOURCE_SHEET_NAME);
  } else {
    src.clear();
  }

  const headers = [
    'Patient Acct No', 'Patient Name', 'Patient DOB',
    'Appointment Date', 'Visit Type', 'Visit Status', 'Visit Reason'
  ];

  const today = _today();
  const rows  = _generateTestRows(today);

  src.getRange(1, 1, 1, headers.length).setValues([headers]);
  src.getRange(2, 1, rows.length, headers.length).setValues(rows);

  const patientCount = (new Set(rows.map(function(r) { return r[0]; }))).size;
  Logger.log('Test data: ' + rows.length + ' rows, ' + patientCount + ' patients');

  main();

  Logger.log('=== TEST HARNESS COMPLETE ===');
}

/**
 * _generateTestRows() - Builds the synthetic encounter rows for the test harness.
 *
 * @param  {Date}    today
 * @return {Array[]} Array of row arrays
 */
function _generateTestRows(today) {
  const rows = [];

  // Helper: add N months to a date
  function am(d, n) {
    const r = new Date(d);
    r.setMonth(r.getMonth() + n);
    return r;
  }

  // Helper: format date as MM/dd/yyyy string (Sheets will parse it)
  function fd(d) {
    return _fmtDate(d);
  }

  // status defaults to 'Complete' when omitted — matches COMPLETED_STATUSES
  function addRow(id, name, dob, appt, reason, status) {
    rows.push([id, name, fd(dob), fd(appt), 'ANN VISIT', status || 'Complete', reason]);
  }

  // ── PT001: 7-month-old, NB–6M complete, 9M due ───────────────────────────
  // Uses real status values: "CHK : Check Out" and "Survey : Survey"
  const dob1 = am(today, -7);
  addRow('PT001', 'Baby Smith',    dob1, am(dob1, 0),  'nb 1st visit newborn',   'CHK : Check Out');
  addRow('PT001', 'Baby Smith',    dob1, am(dob1, 1),  '1mth km',                'Survey : Survey');
  addRow('PT001', 'Baby Smith',    dob1, am(dob1, 2),  '2mth km',                'CHK : Check Out');
  addRow('PT001', 'Baby Smith',    dob1, am(dob1, 4),  '4mth km',                'CHK : Check Out');
  addRow('PT001', 'Baby Smith',    dob1, am(dob1, 6),  '6mth km',                'Survey : Survey');

  // ── PT002: 20-month-old, NB–15M complete, 18M due (1-month gap) ──────────
  const dob2 = am(today, -20);
  addRow('PT002', 'Jones, Baby',   dob2, am(dob2, 0),  'NB');
  addRow('PT002', 'Jones, Baby',   dob2, am(dob2, 1),  '1 month km');
  addRow('PT002', 'Jones, Baby',   dob2, am(dob2, 2),  '2 month km');
  addRow('PT002', 'Jones, Baby',   dob2, am(dob2, 4),  '4 month km');
  addRow('PT002', 'Jones, Baby',   dob2, am(dob2, 6),  '6 month km');
  addRow('PT002', 'Jones, Baby',   dob2, am(dob2, 9),  '9mth km');
  addRow('PT002', 'Jones, Baby',   dob2, am(dob2, 12), '12 mth km - well child');
  addRow('PT002', 'Jones, Baby',   dob2, am(dob2, 15), '15mth km lobby note: LVM 3x');

  // ── PT003: 60-month-old (5yr), sparse: NB + 12M + 5Y, many missed ────────
  const dob3 = am(today, -60);
  addRow('PT003', 'Old Child',     dob3, am(dob3, 0),  'NB visit');
  addRow('PT003', 'Old Child',     dob3, am(dob3, 12), '12 month km');
  addRow('PT003', 'Old Child',     dob3, am(dob3, 60), '5yr km annual wellness');

  // ── PT004: Missing DOB — quality issue ───────────────────────────────────
  rows.push(['PT004', 'No DOB Patient', '', fd(today), 'ANN VISIT', 'Complete', 'NB']);

  // ── PT005: 13-year-old, only 13Y visit on record ─────────────────────────
  const dob5 = am(today, -156);
  addRow('PT005', 'Teen Patient',  dob5, am(dob5, 156), '13 yr km annual');

  // ── PT006: 4yr 2mo, complete NB–36M, 4Y due, fluoride YES ────────────────
  const dob6 = am(today, -50);
  addRow('PT006', 'Toddler Green', dob6, am(dob6, 0),  'newborn');
  addRow('PT006', 'Toddler Green', dob6, am(dob6, 1),  '1mth km');
  addRow('PT006', 'Toddler Green', dob6, am(dob6, 2),  '2mth km');
  addRow('PT006', 'Toddler Green', dob6, am(dob6, 4),  '4mth km');
  addRow('PT006', 'Toddler Green', dob6, am(dob6, 6),  '6mth km');
  addRow('PT006', 'Toddler Green', dob6, am(dob6, 9),  '9mth km');
  addRow('PT006', 'Toddler Green', dob6, am(dob6, 12), '12mth km');
  addRow('PT006', 'Toddler Green', dob6, am(dob6, 15), '15mth km');
  addRow('PT006', 'Toddler Green', dob6, am(dob6, 18), '18mth km');
  addRow('PT006', 'Toddler Green', dob6, am(dob6, 24), '24mth km');
  addRow('PT006', 'Toddler Green', dob6, am(dob6, 30), '30mth km');
  addRow('PT006', 'Toddler Green', dob6, am(dob6, 36), '36mth km / 3 yr');

  // ── PT007: 22-year-old, 22Y just done, 23Y upcoming ──────────────────────
  const dob7 = am(today, -266);
  addRow('PT007', 'Adult Williams',dob7, am(dob7, 264), '22 yr km annual well visit');

  // ── PT008: Duplicate 4M KM (quality warning) ─────────────────────────────
  const dob8 = am(today, -8);
  addRow('PT008', 'Dup Test',      dob8, am(dob8, 0),  'NB');
  addRow('PT008', 'Dup Test',      dob8, am(dob8, 1),  '1mth km');
  addRow('PT008', 'Dup Test',      dob8, am(dob8, 2),  '2mth km');
  addRow('PT008', 'Dup Test',      dob8, am(dob8, 4),  '4mth km');
  addRow('PT008', 'Dup Test',      dob8, am(dob8, 4),  '4 month km - re-entry duplicate');

  // ── PT009: Out-of-order KM sequence (quality warning) ────────────────────
  const dob9 = am(today, -6);
  addRow('PT009', 'Order Test',    dob9, am(dob9, 0),  'NB');
  addRow('PT009', 'Order Test',    dob9, am(dob9, 2),  '2mth km');
  addRow('PT009', 'Order Test',    dob9, am(dob9, 1),  '1 month km'); // entered late, out of order

  // ── PT010: Age-bracket test — born ~2012, many historical visits NEVER done.
  //   Validates that Current Due = 13Y (or 14Y), NOT NB.
  //   Only has a 12Y visit on record; 13Y should surface as due.
  const dob10 = new Date(today.getFullYear() - 13, today.getMonth(), today.getDate());
  // 12Y visit with CHK status — tests CHK-as-completed logic
  rows.push(['PT010', 'Bracket Test 2012', fd(dob10),
             fd(am(dob10, 144)), 'ANN VISIT', 'CHK', '12 yr km']);
  // A cancelled 13Y visit that should NOT count (status won't match COMPLETED_STATUSES)
  rows.push(['PT010', 'Bracket Test 2012', fd(dob10),
             fd(am(dob10, 155)), 'ANN VISIT', 'CANCELLED', '13 yr km attempt']);

  // ── PT011: Real status value test
  //   "Survey : Survey" and "CHK : Check Out" → credited as completed KMs
  //   "No Show" → NOT credited; 4M remains incomplete
  const dob11 = am(today, -3);
  rows.push(['PT011', 'Survey Status Test', fd(dob11),
             fd(am(dob11, 0)), 'ANN VISIT', 'Survey : Survey',   'NB']);
  rows.push(['PT011', 'Survey Status Test', fd(dob11),
             fd(am(dob11, 1)), 'ANN VISIT', 'Survey : Survey',   '1mth km']);
  rows.push(['PT011', 'Survey Status Test', fd(dob11),
             fd(am(dob11, 2)), 'ANN VISIT', 'CHK : Check Out',   '2mth km']);
  // No Show — should NOT count as a completed KM
  rows.push(['PT011', 'Survey Status Test', fd(dob11),
             fd(am(dob11, 4)), 'ANN VISIT', 'No Show',           '4mth km']);

  return rows;
}

// =============================================================================
// SECTION 22: VALIDATION LOG (SINGLE PATIENT DEBUG)
// =============================================================================

/**
 * runValidationLog() - Runs a detailed console diagnostic for one patient.
 *
 * HOW TO USE:
 *   1. Set VALIDATION_PATIENT_ID to the account number you want to inspect.
 *   2. Run this function.
 *   3. Open View → Logs to see the step-by-step analysis.
 */
var VALIDATION_PATIENT_ID = 'PT002'; // ← Change this before running

function runValidationLog() {
  Logger.log('══ VALIDATION LOG ══ Patient: ' + VALIDATION_PATIENT_ID);

  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const {headers, rows} = loadData(ss);
  const colMap   = getColumnMap(headers);
  validateColumnMap(colMap);
  const patients = groupPatients(rows, colMap);
  const patient  = patients[VALIDATION_PATIENT_ID];

  if (!patient) {
    Logger.log('Patient "' + VALIDATION_PATIENT_ID + '" not found in source sheet.');
    return;
  }

  const today = _today();
  Logger.log('Name    : ' + patient.name);
  Logger.log('DOB     : ' + _fmtDate(patient.dob));
  Logger.log('Age     : ' + _ageDisplay(patient.dob, today));
  Logger.log('Encounters (ANN VISIT): ' + patient.encounters.length);
  Logger.log('──────────────────────────────────────────');

  patient.encounters.forEach(function(enc, i) {
    const km = extractKM(enc.visitReason);
    Logger.log(
      '[' + (i + 1) + '] ' + _fmtDate(enc.appointmentDate) +
      ' | Reason: "' + enc.visitReason + '"' +
      ' | Detected KM: ' + (km || '—NONE—')
    );
  });

  Logger.log('──────────────────────────────────────────');

  // Pass empty registry collections so the function doesn't error
  const summary = buildPatientSummary(VALIDATION_PATIENT_ID, patient, today, new Set(), new Map(), new Map());

  // Indices below match OUTPUT_HEADERS exactly (logged generically so this
  // never drifts out of sync with the output schema again).
  OUTPUT_HEADERS.forEach(function (header, i) {
    Logger.log(header + ' : ' + summary[i]);
  });
  Logger.log('──────────────────────────────────────────');
  Logger.log('Note: Scheduling Status now includes the former "Future KM ' +
    'Planning Status" as a parenthetical suffix when planning info exists.');
  Logger.log('══ END VALIDATION LOG ══');
}

// =============================================================================
// SECTION 23: EXAMPLE EXECUTION + MENU
// =============================================================================

/**
 * generateSampleOutput() - Alias for runTestHarness().
 * Provides a one-click demo without needing real data.
 */
function generateSampleOutput() {
  runTestHarness();
}

/**
 * onOpen() - Installs the custom KM Eligibility menu when the spreadsheet opens.
 * Requires either the spreadsheet owner opening it, or appropriate triggers.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🏥 KM Eligibility')
    .addItem('▶  Run Full Report',              'main')
    .addSeparator()
    .addItem('🧪  Run Test Harness',             'runTestHarness')
    .addItem('🔍  Validate Single Patient',      'runValidationLog')
    .addItem('📊  Generate Sample Output',       'generateSampleOutput')
    .addSeparator()
    .addItem('ℹ️   About / Version',              'showAbout')
    .addToUi();
}

/**
 * showAbout() - Displays version, milestone count, and configuration summary.
 */
function showAbout() {
  _alert(
    'KM Wellness Visit Eligibility Engine\n' +
    'Version: 3.7.0\n\n' +
    'Milestones: NB → 25Y (' + MILESTONES.length + ' total)\n' +
    'KM Detection Patterns: ' + KM_PATTERNS.length + '\n' +
    'Fluoride Milestones: ' + CONFIG.FLUORIDE_MILESTONES.join(', ') + '\n\n' +
    'Source Sheet : "' + CONFIG.SOURCE_SHEET_NAME + '"\n' +
    'Output Sheet : "' + CONFIG.OUTPUT_SHEET_NAME + '"\n\n' +
    'Capacity: 50,000+ encounter rows\n' +
    'Batch size: ' + CONFIG.BATCH_SIZE + ' rows/write\n\n' +
    'Run "▶ Run Full Report" to process your data.\n' +
    'Run "🧪 Run Test Harness" to demo without real data.'
  );
}

// =============================================================================
// END OF FILE
// =============================================================================
