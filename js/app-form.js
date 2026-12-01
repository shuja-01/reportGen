/**
 * Step 2 Form Helpers: Auto-Title/Subject, Auto-Defect JQL, Mandatory Validation,
 * and Form Metadata Collection.
 */

window.AppForm = (function () {
  const Engine = window.ReportEngine;
  const Client = window.JiraZephyrClient;
  const UI = window.AppEditor;
  const { $, todayIso } = UI;

  function updateAutoTitleAndSubject({ currentReportType, bannerManuallyEdited, subjectManuallyEdited }) {
    const code = $('programCode').value.trim();
    const prog = $('programShortName').value.trim();
    const ws = $('workstream').value.trim();
    const phase = $('testPhaseLabel').value.trim() || 'SIT Progression';
    const rel = $('releaseLabel').value.trim();

    if (!bannerManuallyEdited) {
      const parts = [code, prog, rel].filter(Boolean);
      if (parts.length) $('bannerTitle').value = parts.join(' - ');
    }

    if (!subjectManuallyEdited) {
      const isWsr = currentReportType === 'WSR';
      const typeLabel = isWsr ? 'Weekly Status Report' : 'Daily Status Report';
      const dateStr = isWsr && $('weekStartDate').value && $('weekEndDate').value
        ? `${Engine.formatDDMMMYYYY($('weekStartDate').value)}_to_${Engine.formatDDMMMYYYY($('weekEndDate').value)}`
        : Engine.formatDDMMMYYYY($('reportDate').value || todayIso());
      const prefix = [code, prog, ws, `${phase} ${rel}`.trim()].filter(Boolean).join(' - ');
      if (prefix) $('emailSubject').value = `${prefix} ${typeLabel} _${dateStr}`;
    }
  }

  function updateAutoDefectJql(defectJqlManuallyEdited, defectIssueTypes = ['Defect']) {
    if (defectJqlManuallyEdited) return;
    const projectKey = $('jiraProjectSelect').selectedOptions[0]?.dataset?.key || '';
    const programProject = $('programProjectSelect').value.trim();
    const selectedApps = Array.from($('applicationFilterSelect').selectedOptions)
      .map(o => o.value.trim())
      .filter(Boolean);

    const clauses = [];
    if (projectKey) clauses.push(`project = "${projectKey}"`);
    if (programProject) clauses.push(`"Program/Project" = "${programProject}"`);
    if (selectedApps.length === 1) {
      clauses.push(`("Applications" = "${selectedApps[0]}" OR "Application" = "${selectedApps[0]}")`);
    } else if (selectedApps.length > 1) {
      const inList = selectedApps.map(a => `"${a}"`).join(', ');
      clauses.push(`("Applications" in (${inList}) OR "Application" in (${inList}))`);
    }

    const safeTypes = Array.isArray(defectIssueTypes) && defectIssueTypes.length > 0 ? defectIssueTypes : ['Defect'];
    if (safeTypes.length === 1) {
      clauses.push(`issuetype = "${safeTypes[0]}"`);
    } else {
      clauses.push(`issuetype in (${safeTypes.map(t => `"${t}"`).join(', ')})`);
    }
    $('defectJqlInput').value = clauses.join(' AND ') + ' ORDER BY created DESC';
  }

  function validateMandatoryFields(currentReportType) {
    document.querySelectorAll('.invalid').forEach(el => el.classList.remove('invalid'));
    if (!Client.state.connected) return ['Please connect to Jira first in Step 1.'];

    const required = [
      ['reportDate', 'Report Date'],
      ['senderName', 'Sender / Prepared By'],
      ['programShortName', 'Program / Initiative Name'],
      ['releaseLabel', 'Release Name'],
      ['bannerTitle', 'Report Banner Title'],
      ['emailSubject', 'Email Subject Line'],
      ['testPhaseLabel', 'Test Phase Title'],
      ['testPhaseFeature', 'Test Phase - Feature Row'],
      ['featureHeading', 'Highlights Feature Heading'],
      ['plannedStartDate', 'Latest Planned Start Date'],
      ['plannedEndDate', 'Latest Planned End Date'],
      ['actualStartDate', 'Actual Start Date'],
      ['jiraProjectSelect', 'Jira Project']
    ];
    if (currentReportType === 'WSR') {
      required.push(['weekStartDate', 'WSR Week Start'], ['weekEndDate', 'WSR Week End']);
    }

    const mode = $('zephyrSourceMode').value;
    if (mode === 'zql') required.push(['zqlQueryInput', 'Zephyr ZQL Query']);
    if (mode === 'jira_only') required.push(['tcFallbackJql', 'Jira Test Cases JQL']);

    const missing = [];
    for (const [id, label] of required) {
      const el = $(id);
      if (!el || !String(el.value || '').trim()) {
        if (el) el.classList.add('invalid');
        missing.push(label);
      }
    }
    if (mode === 'cycles' && document.querySelectorAll('.cycle-checkbox:checked').length === 0) {
      missing.push('At least one Zephyr Test Cycle');
    }
    return missing;
  }

  function collectFormMeta(currentReportType) {
    const programCode = $('programCode').value.trim();
    const programShortName = $('programShortName').value.trim();
    const releaseLabel = $('releaseLabel').value.trim();

    return {
      reportType: currentReportType,
      reportDate: $('reportDate').value,
      asOfTime: $('asOfTime').value.trim(),
      weekStartDate: $('weekStartDate').value,
      weekEndDate: $('weekEndDate').value,
      senderName: $('senderName').value.trim(),
      programCode,
      programShortName,
      workstream: $('workstream').value.trim(),
      releaseLabel,
      bannerTitle: $('bannerTitle').value.trim(),
      greetingProgramTitle: [programCode, programShortName, releaseLabel].filter(Boolean).join(' - '),
      emailSubject: $('emailSubject').value.trim(),
      testPhaseLabel: $('testPhaseLabel').value.trim(),
      testPhaseFeature: $('testPhaseFeature').value.trim(),
      featureHeading: $('featureHeading').value.trim(),
      defectTestPhaseLabel: $('defectTestPhaseLabel').value.trim() || $('testPhaseLabel').value.trim(),
      plannedStartDate: $('plannedStartDate').value,
      plannedEndDate: $('plannedEndDate').value,
      actualStartDate: $('actualStartDate').value,
      actualEndDate: $('actualEndDate').value,
      groupBy: $('groupByMode').value,
      defaultApplication: $('defaultApplication').value.trim() || 'WSM',
      overallRagOverride: $('overallRagOverride').value || null,
      ageingMode: $('ageingMode').value || 'calendar',
      ragRules: {
        greenMinPassPct: Number($('ragGreenMinPass').value) || 80,
        amberMinPassPct: 65,
        redMinBlockedPct: Number($('ragRedMinBlocked').value) || 20,
        redMinExecGapPct: 30
      },
      footnote:
        $('footnoteInput').value.trim() ||
        `**Note: ${currentReportType} reflects total count of test cases planned as part of ${releaseLabel || 'this release'}.`,
      baseUrl: Client.state.baseUrl || ''
    };
  }

  function collectLinkedDefectKeys(executions, testCaseIssues) {
    const keys = new Set();
    (executions || []).forEach(ex => {
      (ex.defects || []).forEach(d => {
        const k = typeof d === 'string' ? d : d?.key;
        if (k) keys.add(k);
      });
    });
    (testCaseIssues || []).forEach(tc => {
      (tc?.fields?.issuelinks || []).forEach(link => {
        const t = link?.outwardIssue || link?.inwardIssue;
        if (t?.key && Engine.isDefectIssueType(t?.fields?.issuetype?.name)) keys.add(t.key);
      });
    });
    return Array.from(keys);
  }

  return {
    updateAutoTitleAndSubject,
    updateAutoDefectJql,
    validateMandatoryFields,
    collectFormMeta,
    collectLinkedDefectKeys
  };
})();
