/**
 * Centralized Jira & Zephyr Custom Field Mappings, Status Definitions,
 * Ageing Buckets, and RAG Threshold Defaults.
 *
 * Custom field IDs match the office Jira Data Center & Zephyr setup from the reference codebase.
 */

window.REPORT_CONFIG = {
  // Exact custom field IDs from reference codebase (lib/jira-field-mapping.js)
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
    'summary',
    'description',
    'status',
    'issuetype',
    'priority',
    'resolution',
    'assignee',
    'reporter',
    'created',
    'updated',
    'resolutiondate',
    'duedate',
    'labels',
    'components',
    'fixVersions',
    'issuelinks',
    'parent'
  ],

  // Default custom field numeric IDs for /rest/api/latest/customFields/{id}/options
  METADATA_OPTION_FIELD_IDS: {
    domain: '10130',
    testCaseApplication: '11002',
    defectApplication: '11708',
    programProject: '15309'
  },

  // Standard Zephyr Squad/Essential execution status fallback mapping
  // (overridden dynamically at login from GET /rest/zapi/latest/util/testExecutionStatus)
  DEFAULT_ZEPHYR_STATUS_MAP: {
    '-1': 'UNEXECUTED',
    '1': 'PASS',
    '2': 'FAIL',
    '3': 'WIP',
    '4': 'BLOCKED',
    '5': 'N/A',
    '6': 'DEFERRED'
  },

  // Canonical Defect Status rows matching the corporate DSR/WSR email template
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

  // Statuses considered closed/resolved (excluded from Outstanding Ageing & Open Critical/High)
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

  // Canonical Severity columns matching the corporate DSR/WSR email template
  SEVERITY_COLUMNS: [
    { key: 'critical', label: '1 - Critical', patterns: [/^1\b/i, /critical/i, /sev\s*1/i, /^p1$/i, /blocker/i] },
    { key: 'high', label: '2 - High', patterns: [/^2\b/i, /high/i, /sev\s*2/i, /^p2$/i, /major/i] },
    { key: 'medium', label: '3 - Medium', patterns: [/^3\b/i, /medium/i, /med/i, /sev\s*3/i, /^p3$/i, /normal/i] },
    { key: 'low', label: '4 - Low', patterns: [/^4\b/i, /low/i, /sev\s*4/i, /^p4$/i, /minor/i, /trivial/i] }
  ],

  // Canonical Ageing buckets for Open Defects matching the corporate DSR/WSR email template
  AGEING_BUCKETS: [
    { key: '0-2', label: '0 - 2 days', min: 0, max: 2 },
    { key: '3-5', label: '3 - 5 days', min: 3, max: 5 },
    { key: 'gt1w', label: '> 1 week', min: 6, max: 14 },
    { key: 'gt2w', label: '> 2 weeks', min: 15, max: 21 },
    { key: 'gt3w', label: '> 3 weeks', min: 22, max: 28 },
    { key: 'gt4w', label: '> 4 weeks', min: 29, max: 35 },
    { key: 'gt5w', label: '> 5 weeks', min: 36, max: Infinity }
  ],

  // Default RAG thresholds (editable in UI)
  DEFAULT_RAG_RULES: {
    greenMinPassPct: 80,      // >= 80% pass and low blocked => GREEN
    amberMinPassPct: 65,      // 65% - 79% pass => AMBER
    redMinBlockedPct: 20,     // >= 20% blocked => RED
    redMinExecGapPct: 30      // Planned - Actual >= 30% => RED
  },

  // Corporate Outlook email palette matching the attached report screenshots
  COLORS: {
    navyHeader: '#1F3864',
    navySubHeader: '#2F5597',
    lightBlueHeader: '#D9E1F2',
    subTotalBg: '#E9EDF4',
    totalBg: '#D9E1F2',
    borderColor: '#8EA9DB',
    gridBorder: '#BFBFBF',
    highlightLabelBg: '#D9D9D9',
    ragGreen: '#548235',
    ragGreenText: '#38761D',
    ragAmber: '#BF9000',
    ragAmberFill: '#FFC000',
    ragRed: '#C00000'
  }
};
