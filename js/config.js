/**
 * Centralized Jira & Zephyr Custom Field Mappings, Status Definitions,
 * Ageing Buckets, RAG Thresholds, and Exact Corporate Outlook Template Palette.
 */

window.REPORT_CONFIG = {
  ZEPHYR_TESTCASE_FIELDS: {
    testCaseId: ['customfield_18601', 'customfield_1861'],
    testPhase: ['customfield_10949'],
    country: ['customfield_10136'],
    programProject: ['customfield_15309'],
    fsReference: ['customfield_18612'],
    fsSetName: ['customfield_18611'],
    osType: ['customfield_18602'],
    testPlatform: ['customfield_18603'],
    browser: ['customfield_18604'],
    scenarioId: ['customfield_18605'],
    scenarioDescription: ['customfield_18606'],
    subScenarioId: ['customfield_18607'],
    subScenarioDescription: ['customfield_18608'],
    positiveNegative: ['customfield_18609'],
    testExecutionType: ['customfield_18610'],
    domain: ['customfield_10130'],
    application: ['customfield_11002'],
    automationReference: ['customfield_18613'],
    automationStatus: ['customfield_18614'],
    automationTool: ['customfield_18615'],
    testComplexity: ['customfield_18616'],
    testType: ['customfield_10948']
  },

  JIRA_DEFECT_FIELDS: {
    defectSeverity: ['customfield_10915'],
    application: ['customfield_11708'],
    country: ['customfield_10136'],
    testEnvironment: ['customfield_18930'],
    testPhase: ['customfield_10949'],
    platform: ['customfield_10931']
  },

  STANDARD_JIRA_FIELDS: [
    'summary', 'description', 'status', 'issuetype', 'priority', 'resolution',
    'assignee', 'reporter', 'created', 'updated', 'resolutiondate', 'duedate',
    'labels', 'components', 'fixVersions', 'issuelinks', 'parent'
  ],

  METADATA_OPTION_FIELD_IDS: {
    domain: '10130',
    testCaseApplication: '11002',
    defectApplication: '11708',
    programProject: '15309'
  },

  DEFAULT_ZEPHYR_STATUS_MAP: {
    '-1': 'UNEXECUTED',
    '1': 'PASS',
    '2': 'FAIL',
    '3': 'WIP',
    '4': 'BLOCKED',
    '5': 'N/A',
    '6': 'DEFERRED'
  },

  // Exact 15 canonical Defect Status rows from the corporate DSR/WSR template
  DEFECT_STATUS_ROWS: [
    'Open',
    'Reopened',
    'Under Review',
    'Awaiting Clarification',
    'Fix in Progress',
    'Ready for SIT Deployment',
    'In SIT',
    'SIT Done',
    'Ready for UAT Deployment',
    'In UAT',
    'UAT Done',
    'Ready for Prod Deployment',
    'Resolved',
    'Resolved with No Code Fix',
    'Duplicate'
  ],

  // Maps Jira workflow synonyms into the exact 15 canonical template rows
  DEFECT_STATUS_ALIASES: {
    'in progress': 'Fix in Progress',
    'fixing': 'Fix in Progress',
    'fixed': 'Resolved',
    'closed': 'Resolved',
    'done': 'Resolved',
    'verified': 'Resolved',
    'rejected': 'Resolved with No Code Fix',
    'cancelled': 'Resolved with No Code Fix',
    'canceled': 'Resolved with No Code Fix',
    'not a defect': 'Resolved with No Code Fix',
    'invalid': 'Resolved with No Code Fix',
    'deferred': 'Resolved with No Code Fix',
    'working as designed': 'Resolved with No Code Fix'
  },

  CLOSED_DEFECT_STATUS_PATTERNS: [
    /^resolved$/i,
    /^resolved with no code fix$/i,
    /^duplicate$/i,
    /^closed$/i,
    /^done$/i,
    /^rejected$/i,
    /^cancelled$/i,
    /^canceled$/i,
    /^not a defect$/i,
    /^sit done$/i,
    /^uat done$/i
  ],

  SEVERITY_COLUMNS: [
    { key: 'critical', label: '1 - Critical', patterns: [/^1\b/i, /critical/i, /sev\s*1/i, /^p1$/i, /blocker/i] },
    { key: 'high', label: '2 - High', patterns: [/^2\b/i, /high/i, /sev\s*2/i, /^p2$/i, /major/i] },
    { key: 'medium', label: '3 - Medium', patterns: [/^3\b/i, /medium/i, /med/i, /sev\s*3/i, /^p3$/i, /normal/i] },
    { key: 'low', label: '4 - Low', patterns: [/^4\b/i, /low/i, /sev\s*4/i, /^p4$/i, /minor/i, /trivial/i] }
  ],

  AGEING_BUCKETS: [
    { key: '0-2', label: '0 - 2 days', min: 0, max: 2 },
    { key: '3-5', label: '3 - 5 days', min: 3, max: 5 },
    { key: 'gt1w', label: '> 1 week', min: 6, max: 14 },
    { key: 'gt2w', label: '> 2 weeks', min: 15, max: 21 },
    { key: 'gt3w', label: '> 3 weeks', min: 22, max: 28 },
    { key: 'gt4w', label: '> 4 weeks', min: 29, max: 35 },
    { key: 'gt5w', label: '> 5 weeks', min: 36, max: Infinity }
  ],

  DEFAULT_RAG_RULES: {
    greenMinPassPct: 80,
    amberMinPassPct: 65,
    redMinBlockedPct: 20,
    redMinExecGapPct: 30
  },

  // Exact corporate Outlook email palette matching the reference screenshots
  COLORS: {
    navyHeader: '#1F3864',
    navySubHeader: '#2F5597',
    colHeaderBg: '#D9D9D9',
    subTotalBg: '#D9D9D9',
    totalBg: '#E7E6E6',
    borderColor: '#A6A6A6',
    gridBorder: '#BFBFBF',
    highlightLabelBg: '#D9D9D9',
    footnoteBlue: '#2F5597',
    ragGreen: '#38761D',
    ragGreenText: '#38761D',
    ragAmber: '#BF9000',
    ragRed: '#C00000'
  }
};
