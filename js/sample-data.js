/**
 * Sanitized Sample Dataset for Offline UI Preview & Copy/Download Testing.
 * Contains no real corporate URLs, credentials, or personal data.
 */

window.SAMPLE_REPORT_DATA = (function () {
  const Engine = window.ReportEngine;

  const meta = {
    reportType: 'DSR',
    reportDate: '2026-10-23',
    asOfTime: '6pm',
    weekStartDate: '2026-10-19',
    weekEndDate: '2026-10-23',
    senderName: 'QA Lead',
    programCode: 'PRJ01',
    programShortName: 'Digital Upgrades',
    workstream: 'WS1',
    releaseLabel: 'Nov 14 release',
    bannerTitle: 'PRJ01 Digital Platform - Digital Upgrades – Nov release',
    greetingProgramTitle: 'PRJ01 - Digital Upgrades – Nov 14 release',
    emailSubject: 'PRJ01 - Digital Upgrades - WS1 - SIT Progression Nov release Daily Status Report _23-Oct-2026',
    testPhaseLabel: 'SIT Progression',
    testPhaseFeature: 'SIT Functional - Digital Upgrade - Agile Application',
    featureHeading: 'Digital Upgrade – Agile Application',
    defectTestPhaseLabel: 'SIT - Progression',
    plannedStartDate: '2026-10-05',
    plannedEndDate: '2026-10-09',
    actualStartDate: '2026-10-06',
    actualEndDate: '',
    footnote: '**Note: DSR reflects total count of test cases planned as part of Digital release on Nov 14 release.',
    baseUrl: 'https://jira.your-company.com',
    reportDateDisplayBanner: '23/10/2026',
    reportDateDisplaySubject: '23-Oct-2026',
    plannedStartDisplay: '05-Oct-26',
    plannedEndDisplay: '09-Oct-26',
    actualStartDisplay: '06-Oct-26',
    actualEndDisplay: ''
  };

  const rawRows = [
    {
      id: 'APP-1001',
      application: 'WSM',
      workPackage: 'APP-1001 - Support Profile Retrieval for Residential and Mailing Address',
      plannedStartDate: '05-Oct-26',
      plannedCompletionDate: '08-Oct-26',
      latestStartDate: '06-Oct-26',
      latestCompletionDate: '12-Oct-26',
      designed: 30,
      passed: 28,
      failed: 2,
      blocked: 0,
      notApplicable: 0,
      inProgress: 0,
      defectKeys: ['APP-2001'],
      remarks: 'APP-2001'
    },
    {
      id: 'APP-1002',
      application: 'WSM',
      workPackage: 'APP-1002 - Support API Security FAPI 2.0 Changes',
      plannedStartDate: '08-Oct-26',
      plannedCompletionDate: '09-Oct-26',
      latestStartDate: '',
      latestCompletionDate: '',
      designed: 18,
      passed: 0,
      failed: 0,
      blocked: 0,
      notApplicable: 18,
      inProgress: 0,
      defectKeys: [],
      remarks: 'API bypasses biometric check; cannot be executed in SIT'
    },
    {
      id: 'APP-1003',
      application: 'WSM',
      workPackage: 'APP-1003 - Support Authentication for Application Status Check',
      plannedStartDate: '08-Oct-26',
      plannedCompletionDate: '09-Oct-26',
      latestStartDate: '10-Oct-26',
      latestCompletionDate: '',
      designed: 10,
      passed: 7,
      failed: 3,
      blocked: 0,
      notApplicable: 0,
      inProgress: 0,
      defectKeys: ['APP-2002'],
      remarks: 'APP-2002'
    },
    {
      id: 'APP-1004',
      application: 'WSM',
      workPackage: 'APP-1004 - Support Onboarding Data Retrieval for CASA Applications',
      plannedStartDate: '08-Oct-26',
      plannedCompletionDate: '09-Oct-26',
      latestStartDate: '10-Oct-26',
      latestCompletionDate: '',
      designed: 24,
      passed: 7,
      failed: 4,
      blocked: 13,
      notApplicable: 0,
      inProgress: 0,
      defectKeys: ['APP-2003'],
      remarks: 'APP-2003'
    },
    {
      id: 'APP-1005',
      application: 'WSM',
      workPackage: 'APP-1005 - Employer Name Extended Length Support for Loan Products',
      plannedStartDate: '09-Sep-26',
      plannedCompletionDate: '09-Oct-26',
      latestStartDate: '10-Aug-26',
      latestCompletionDate: '08-Oct-26',
      designed: 57,
      passed: 57,
      failed: 0,
      blocked: 0,
      notApplicable: 0,
      inProgress: 0,
      defectKeys: [],
      remarks: ''
    },
    {
      id: 'APP-1006',
      application: 'PIB',
      workPackage: 'APP-1006 - [PIB] Support Extended Employer Name (max 200 char)',
      plannedStartDate: '09-Sep-26',
      plannedCompletionDate: '09-Oct-26',
      latestStartDate: '02-Oct-26',
      latestCompletionDate: '12-Oct-26',
      designed: 19,
      passed: 17,
      failed: 1,
      blocked: 0,
      notApplicable: 1,
      inProgress: 0,
      defectKeys: [],
      remarks: ''
    }
  ];

  const executionRows = rawRows.map(r => Engine.computeRowMetrics(r));

  const totals = executionRows.reduce(
    (acc, r) => {
      acc.designed += r.designed;
      acc.toBeExecuted += r.toBeExecuted;
      acc.plannedToBeExecuted += r.plannedToBeExecuted;
      acc.passed += r.passed;
      acc.failed += r.failed;
      acc.blocked += r.blocked;
      acc.notApplicable += r.notApplicable;
      acc.inProgress += r.inProgress;
      return acc;
    },
    { designed: 0, toBeExecuted: 0, plannedToBeExecuted: 0, passed: 0, failed: 0, blocked: 0, notApplicable: 0, inProgress: 0 }
  );

  const overallExecution = Engine.computeRowMetrics({ ...totals, ragOverride: 'GREEN' });

  const defectStatusRows = [
    { status: 'Open', critical: 0, high: 0, medium: 0, low: 0, total: 0 },
    { status: 'Reopened', critical: 0, high: 0, medium: 0, low: 0, total: 0 },
    { status: 'Under Review', critical: 0, high: 1, medium: 2, low: 0, total: 3 },
    { status: 'Awaiting Clarification', critical: 0, high: 1, medium: 0, low: 0, total: 1 },
    { status: 'Fix in Progress', critical: 0, high: 0, medium: 0, low: 0, total: 0 },
    { status: 'Ready for SIT Deployment', critical: 0, high: 0, medium: 0, low: 0, total: 0 },
    { status: 'In SIT', critical: 0, high: 0, medium: 1, low: 0, total: 1 },
    { status: 'SIT Done', critical: 0, high: 0, medium: 0, low: 0, total: 0 },
    { status: 'Ready for UAT Deployment', critical: 0, high: 0, medium: 0, low: 0, total: 0 },
    { status: 'In UAT', critical: 0, high: 0, medium: 0, low: 0, total: 0 },
    { status: 'UAT Done', critical: 0, high: 0, medium: 0, low: 0, total: 0 },
    { status: 'Ready for Prod Deployment', critical: 0, high: 0, medium: 0, low: 0, total: 0 },
    { status: 'Resolved', critical: 2, high: 0, medium: 0, low: 0, total: 2 },
    { status: 'Resolved with No Code Fix', critical: 3, high: 6, medium: 3, low: 1, total: 13 },
    { status: 'Duplicate', critical: 0, high: 0, medium: 0, low: 0, total: 0 }
  ];

  const defectStatusTotal = { status: 'Total', critical: 5, high: 8, medium: 6, low: 1, total: 20 };

  const ageingRows = [
    { label: '0 - 2 days', critical: 0, high: 0, medium: 0, low: 0, total: 0, remarks: '' },
    { label: '3 - 5 days', critical: 0, high: 2, medium: 1, low: 0, total: 3, remarks: '' },
    { label: '> 1 week', critical: 0, high: 0, medium: 2, low: 0, total: 2, remarks: '' },
    { label: '> 2 weeks', critical: 0, high: 0, medium: 0, low: 0, total: 0, remarks: '' },
    { label: '> 3 weeks', critical: 0, high: 0, medium: 0, low: 0, total: 0, remarks: '' },
    { label: '> 4 weeks', critical: 0, high: 0, medium: 0, low: 0, total: 0, remarks: '' },
    { label: '> 5 weeks', critical: 0, high: 0, medium: 0, low: 0, total: 0, remarks: '' }
  ];

  const ageingTotal = { label: 'Total', critical: 0, high: 2, medium: 3, low: 0, total: 5 };

  const openCriticalHighDefects = [
    {
      key: 'APP-2003',
      url: 'https://jira.your-company.com/browse/APP-2003',
      summary: '[PRJ01 SIT] Unable to apply CASA product via Pre-Login flow',
      status: 'Under Review',
      sevKey: 'high',
      severity: '2 - High',
      assignee: 'Dev Engineer A',
      reportedBy: 'QA Tester A',
      createdDate: '16/Oct/2026',
      application: 'WSM',
      testPhase: 'SIT - Progression',
      etaFix: '25/Oct/2026',
      ageing: 5,
      remarks: 'Fix pending SIT deployment'
    },
    {
      key: 'APP-2002',
      url: 'https://jira.your-company.com/browse/APP-2002',
      summary: 'PRJ01 - SIT - CASA Form unable to proceed for Foreigner ID validation',
      status: 'Awaiting Clarification',
      sevKey: 'high',
      severity: '2 - High',
      assignee: 'Dev Engineer B',
      reportedBy: 'QA Tester B',
      createdDate: '16/Oct/2026',
      application: 'WSM',
      testPhase: 'SIT - Progression',
      etaFix: '26/Oct/2026',
      ageing: 5,
      remarks: 'Clarification sent to BA team'
    }
  ];

  const model = {
    meta,
    highlights: [
      '4 of 6 WorkPackages/Stories achieved 100% test execution; 2 pending completion due to outstanding high defects.',
      'Execution of APP-1004 – CASA Applications is blocked due to defect [APP-2003 - Ageing - 5 Days] impacts 13 test cases. Code deployment for issue fix is pending in SIT.'
    ],
    scheduleRows: [
      {
        phaseFeature: meta.testPhaseFeature,
        plannedStart: meta.plannedStartDisplay,
        plannedEnd: meta.plannedEndDisplay,
        actualStart: meta.actualStartDisplay,
        actualEnd: meta.actualEndDisplay,
        ...overallExecution,
        remarks: ''
      }
    ],
    overallExecution,
    executionRows,
    defectStatusRows,
    defectStatusTotal,
    ageingRows,
    ageingTotal,
    openCriticalHighDefects,
    allDefectsCount: 20,
    wsrSummary: {
      weekStartLabel: '19-Oct-2026',
      weekEndLabel: '23-Oct-2026',
      weeklyExec: { executed: 48, passed: 42, failed: 6, blocked: 13 },
      weeklyDefects: { raised: 4, resolved: 6 },
      netOpenDefects: 5,
      accomplishments: [
        'Executed 48 test cases this week across WSM and PIB (42 Passed, 6 Failed).',
        'Completed 100% SIT execution for APP-1001, APP-1005, and APP-1006.',
        'Retested and closed 6 defects during the week.'
      ],
      nextWeekPlan: [
        'Deploy fix for APP-2003 and unblock remaining 13 CASA test cases.',
        'Close BA clarification for APP-2002 and retest failed scenarios.',
        'Complete SIT exit review and obtain sign-off for UAT entry.'
      ],
      risks: [
        '13 test cases on APP-1004 remain blocked pending SIT deployment of APP-2003 (Ageing: 5 days).',
        'Foreigner ID validation requirement clarification required by 26-Oct to stay on track for UAT.'
      ]
    }
  };

  return { meta, model };
})();
