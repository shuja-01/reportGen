/**
 * DSR & WSR Data Aggregation Engine.
 * Aggregates Zephyr executions + Jira Test Cases/Stories + Jira Defects
 * into the structured report model rendered for Outlook/Gmail.
 */

window.ReportEngine = (function () {
  const CFG = window.REPORT_CONFIG;
  const H = window.ReportHelpers;

  function sumExecutionTotals(rows) {
    return rows.reduce(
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
      {
        designed: 0,
        toBeExecuted: 0,
        plannedToBeExecuted: 0,
        passed: 0,
        failed: 0,
        blocked: 0,
        notApplicable: 0,
        inProgress: 0
      }
    );
  }

  function sumSeverityMatrix(rows, labelField, labelVal) {
    return rows.reduce(
      (acc, r) => {
        acc.critical += r.critical;
        acc.high += r.high;
        acc.medium += r.medium;
        acc.low += r.low;
        acc.total += r.total;
        return acc;
      },
      { [labelField]: labelVal, critical: 0, high: 0, medium: 0, low: 0, total: 0 }
    );
  }

  function buildAutoHighlights({ executionRows, overallExecution, openCriticalHighDefects, ageingTotal }) {
    const bullets = [];
    const totalStories = executionRows.length;
    const completedStories = executionRows.filter(r => r.toBeExecuted > 0 && r.pctExecution >= 100).length;
    const pendingCount = executionRows.filter(r => r.toBeExecuted > 0 && r.pctExecution < 100).length;

    if (totalStories > 0) {
      bullets.push(
        `${completedStories} of ${totalStories} WorkPackages/Stories achieved 100% test execution` +
        (pendingCount > 0 ? `; ${pendingCount} pending completion.` : '.')
      );
    }

    for (const row of executionRows.filter(r => r.blocked > 0).slice(0, 3)) {
      const linkedDef = openCriticalHighDefects.find(d => row.defectKeys.includes(d.key));
      const defectNote = linkedDef
        ? ` due to defect [${linkedDef.key} - Ageing - ${linkedDef.ageing} Days]`
        : row.defectKeys.length > 0
          ? ` due to defect [${row.defectKeys[0]}]`
          : '';
      bullets.push(
        `Execution of ${row.workPackage} is blocked${defectNote}, impacting ${row.blocked} test case${row.blocked === 1 ? '' : 's'}.`
      );
    }

    if (openCriticalHighDefects.length > 0) {
      const crit = openCriticalHighDefects.filter(d => d.sevKey === 'critical').length;
      const high = openCriticalHighDefects.filter(d => d.sevKey === 'high').length;
      bullets.push(
        `${ageingTotal.total} total open defect(s) outstanding (${crit} Critical, ${high} High, ${ageingTotal.medium} Medium, ${ageingTotal.low} Low).`
      );
    } else if (ageingTotal.total === 0) {
      bullets.push('No open Critical or High severity defects outstanding as of report cut-off.');
    }

    if (bullets.length === 0) {
      bullets.push(`Overall test execution is at ${overallExecution.pctExecution}% with a ${overallExecution.pctPassed}% pass rate.`);
    }
    return bullets;
  }

  function buildWsrBullets({ executionRows, weeklyExec, weeklyDefects, openCriticalHighDefects }) {
    const accomplishments = [];
    const completedCount = executionRows.filter(r => r.toBeExecuted > 0 && r.pctExecution >= 100).length;
    if (weeklyExec.executed > 0) {
      accomplishments.push(`Executed ${weeklyExec.executed} test cases this week (${weeklyExec.passed} Passed, ${weeklyExec.failed} Failed).`);
    }
    if (completedCount > 0) {
      accomplishments.push(`Completed 100% execution across ${completedCount} of ${executionRows.length} planned stories/workpackages.`);
    }
    if (weeklyDefects.resolved > 0) {
      accomplishments.push(`Resolved/Closed ${weeklyDefects.resolved} defect(s) during the reporting week.`);
    }
    if (accomplishments.length === 0) {
      accomplishments.push('Continued test execution and defect retesting as per release schedule.');
    }

    const nextWeekPlan = [];
    const remaining = executionRows.filter(r => r.notExecuted > 0);
    if (remaining.length > 0) {
      const remTcs = remaining.reduce((s, r) => s + r.notExecuted, 0);
      nextWeekPlan.push(`Complete remaining ${remTcs} test case(s) across ${remaining.length} in-progress/blocked story(s).`);
    }
    if (openCriticalHighDefects.length > 0) {
      nextWeekPlan.push(`Retest and close ${openCriticalHighDefects.length} open Critical/High defect(s) once fixes are deployed.`);
    }
    nextWeekPlan.push('Prepare SIT sign-off and coordinate UAT deployment readiness.');

    const risks = [];
    const blockedTcs = executionRows.reduce((s, r) => s + r.blocked, 0);
    if (blockedTcs > 0) risks.push(`${blockedTcs} test case(s) currently blocked pending defect fixes / environment deployment.`);
    const ageingHigh = openCriticalHighDefects.filter(d => d.ageing >= 5);
    if (ageingHigh.length > 0) {
      risks.push(`${ageingHigh.length} open Critical/High defect(s) ageing >= 5 days: ${ageingHigh.map(d => d.key).join(', ')}.`);
    }
    if (risks.length === 0) risks.push('No major blockers or schedule risks identified at this time.');

    return { accomplishments, nextWeekPlan, risks };
  }

  function buildReportModel({
    meta,
    executions = [],
    testCaseIssues = [],
    defectIssues = [],
    cycles = [],
    statusMap = CFG.DEFAULT_ZEPHYR_STATUS_MAP,
    dynamicFieldIds = null
  }) {
    const ragRules = { ...CFG.DEFAULT_RAG_RULES, ...(meta.ragRules || {}) };
    const reportDate = H.parseAnyDate(meta.reportDate) || new Date();
    const ageingMode = meta.ageingMode || 'calendar';
    const baseUrl = String(meta.baseUrl || '').replace(/\/+$/, '');

    const tcByKey = new Map(testCaseIssues.filter(i => i?.key).map(i => [i.key, i]));
    const cycleById = new Map(cycles.filter(c => c?.id).map(c => [String(c.id), c]));

    const dyn = key => (dynamicFieldIds?.[key] ? Array.from(dynamicFieldIds[key]) : []);
    const weekStart = H.parseAnyDate(meta.weekStartDate);
    const weekEnd = H.parseAnyDate(meta.weekEndDate);

    function isInWeek(d) {
      if (!d || !weekStart || !weekEnd) return false;
      const t = new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
      const s = new Date(weekStart.getFullYear(), weekStart.getMonth(), weekStart.getDate()).getTime();
      const e = new Date(weekEnd.getFullYear(), weekEnd.getMonth(), weekEnd.getDate()).getTime();
      return t >= s && t <= e;
    }

    function resolveGroup(exec, tcIssue) {
      const f = tcIssue?.fields || {};
      const appName =
        H.readFirstField(f, [...CFG.ZEPHYR_TESTCASE_FIELDS.application, ...dyn('testCaseApplication'), ...CFG.JIRA_DEFECT_FIELDS.application]) ||
        (f.components || []).map(c => c?.name).filter(Boolean)[0] ||
        meta.defaultApplication ||
        'WSM';

      const cycleInfo = cycleById.get(String(exec.cycleId || '')) || {};
      const folderName = String(exec.folderName || '').trim();
      const cycleName = String(exec.cycleName || cycleInfo.name || '').trim();
      const groupBy = meta.groupBy || 'story';

      let groupKey = '';
      let workPackageLabel = '';

      if (groupBy === 'story') {
        const linkedStory = (Array.isArray(f.issuelinks) ? f.issuelinks : [])
          .map(l => l?.outwardIssue || l?.inwardIssue)
          .find(t => t?.key && !H.isDefectIssueType(t?.fields?.issuetype?.name) && H.isStoryIssueType(t?.fields?.issuetype?.name));

        if (linkedStory) {
          groupKey = linkedStory.key;
          workPackageLabel = `${linkedStory.key}${linkedStory.fields?.summary ? ` - ${linkedStory.fields.summary}` : ''}`;
        } else if (f.parent?.key) {
          groupKey = f.parent.key;
          workPackageLabel = `${f.parent.key}${f.parent.fields?.summary ? ` - ${f.parent.fields.summary}` : ''}`;
        } else if (folderName) {
          groupKey = `folder:${folderName}`;
          workPackageLabel = folderName;
        } else if (cycleName) {
          groupKey = `cycle:${cycleName}`;
          workPackageLabel = cycleName;
        } else {
          groupKey = `app:${appName}`;
          workPackageLabel = `${appName} - General Test Cases`;
        }
      } else if (groupBy === 'folder') {
        workPackageLabel = folderName || cycleName || `${appName} - Unassigned Folder`;
        groupKey = `folder:${workPackageLabel}`;
      } else if (groupBy === 'cycle') {
        workPackageLabel = cycleName || folderName || `${appName} - Default Cycle`;
        groupKey = `cycle:${workPackageLabel}`;
      } else {
        workPackageLabel = appName;
        groupKey = `app:${appName}`;
      }

      const plannedStart = H.readFirstField(f, dyn('plannedStart')) || cycleInfo.startDate || meta.plannedStartDate || '';
      const plannedEnd = H.readFirstField(f, dyn('plannedEnd')) || cycleInfo.endDate || meta.plannedEndDate || '';
      return { groupKey, appName, workPackageLabel, plannedStart, plannedEnd };
    }

    const groupMap = new Map();
    const weeklyExec = { executed: 0, passed: 0, failed: 0, blocked: 0 };

    const records =
      executions.length > 0
        ? executions.map(ex => ({ exec: ex, tcIssue: tcByKey.get(ex.issueKey || ex.key || '') || null }))
        : testCaseIssues.map(issue => ({
            exec: {
              issueKey: issue.key,
              executionStatus: issue.fields?.status?.name || 'UNEXECUTED',
              executedOn: issue.fields?.updated || '',
              defects: []
            },
            tcIssue: issue
          }));

    for (const { exec, tcIssue } of records) {
      const { groupKey, appName, workPackageLabel, plannedStart, plannedEnd } = resolveGroup(exec, tcIssue);
      if (!groupMap.has(groupKey)) {
        groupMap.set(groupKey, {
          id: groupKey,
          application: appName,
          workPackage: workPackageLabel,
          plannedStartDate: H.formatDDMMMYY(plannedStart),
          plannedCompletionDate: H.formatDDMMMYY(plannedEnd),
          _minExecDate: null,
          _maxExecDate: null,
          designed: 0,
          passed: 0,
          failed: 0,
          blocked: 0,
          notApplicable: 0,
          inProgress: 0,
          unexecuted: 0,
          defectKeys: new Set(),
          ragOverride: null
        });
      }

      const grp = groupMap.get(groupKey);
      grp.designed += 1;
      const bucket = H.classifyExecutionStatus(exec.executionStatus ?? exec.status, statusMap);
      grp[bucket] += 1;

      const execDate = H.parseAnyDate(exec.executedOn || exec.executedOnVal || exec.lastExecutedOn);
      if (execDate && bucket !== 'unexecuted') {
        if (!grp._minExecDate || execDate < grp._minExecDate) grp._minExecDate = execDate;
        if (!grp._maxExecDate || execDate > grp._maxExecDate) grp._maxExecDate = execDate;
        if (isInWeek(execDate)) {
          if (bucket === 'passed') { weeklyExec.executed += 1; weeklyExec.passed += 1; }
          else if (bucket === 'failed') { weeklyExec.executed += 1; weeklyExec.failed += 1; }
          else if (bucket === 'blocked') { weeklyExec.blocked += 1; }
        }
      }

      (Array.isArray(exec.defects) ? exec.defects : []).forEach(d => {
        const k = typeof d === 'string' ? d : d?.key;
        if (k) grp.defectKeys.add(k);
      });
      (Array.isArray(tcIssue?.fields?.issuelinks) ? tcIssue.fields.issuelinks : []).forEach(link => {
        const t = link?.outwardIssue || link?.inwardIssue;
        if (t?.key && H.isDefectIssueType(t?.fields?.issuetype?.name)) grp.defectKeys.add(t.key);
      });
    }

    const defectByKey = new Map(defectIssues.filter(d => d?.key).map(d => [d.key, d]));

    const executionRows = Array.from(groupMap.values()).map(grp => {
      const computed = H.computeRowMetrics(grp, ragRules);
      const allDefKeys = Array.from(grp.defectKeys);
      const openDefKeys = allDefKeys.filter(k => {
        const d = defectByKey.get(k);
        return !d || !H.isClosedDefectStatus(d.fields?.status?.name);
      });
      const remarkKeys = openDefKeys.length > 0 ? openDefKeys : allDefKeys;
      return {
        ...computed,
        latestStartDate: grp._minExecDate ? H.formatDDMMMYY(grp._minExecDate) : '',
        latestCompletionDate: computed.pctExecution >= 100 && grp._maxExecDate ? H.formatDDMMMYY(grp._maxExecDate) : '',
        defectKeys: allDefKeys,
        remarks: remarkKeys.slice(0, 3).join(', ')
      };
    });

    const overallExecution = H.computeRowMetrics(
      { ...sumExecutionTotals(executionRows), ragOverride: meta.overallRagOverride || null },
      ragRules
    );

    // Defects Status x Severity & Ageing Matrices
    const statusCounts = new Map(
      CFG.DEFECT_STATUS_ROWS.map(s => [s.toLowerCase(), { status: s, critical: 0, high: 0, medium: 0, low: 0, total: 0 }])
    );
    const ageingRows = CFG.AGEING_BUCKETS.map(b => ({ ...b, critical: 0, high: 0, medium: 0, low: 0, total: 0, remarks: '' }));
    const openCriticalHighDefects = [];
    const weeklyDefects = { raised: 0, resolved: 0 };
    const seenDefects = new Set();

    for (const issue of defectIssues) {
      if (!issue?.key || seenDefects.has(issue.key)) continue;
      seenDefects.add(issue.key);

      const f = issue.fields || {};
      const statusName = String(f.status?.name || 'Open').trim();
      const rawSev = H.readFirstField(f, [...CFG.JIRA_DEFECT_FIELDS.defectSeverity, ...dyn('defectSeverity')]);
      const sevKey = H.classifySeverity(rawSev, f.priority?.name);
      const closed = H.isClosedDefectStatus(statusName);
      const createdDate = H.parseAnyDate(f.created);
      const ageingDays = H.diffDays(createdDate, reportDate, ageingMode);

      if (isInWeek(createdDate)) weeklyDefects.raised += 1;
      if (closed && isInWeek(H.parseAnyDate(f.resolutiondate) || H.parseAnyDate(f.updated))) weeklyDefects.resolved += 1;

      const lower = statusName.toLowerCase();
      if (!statusCounts.has(lower)) {
        statusCounts.set(lower, { status: statusName, critical: 0, high: 0, medium: 0, low: 0, total: 0 });
      }
      const sRow = statusCounts.get(lower);
      sRow[sevKey] += 1;
      sRow.total += 1;

      if (!closed) {
        const bucket = ageingRows.find(b => ageingDays >= b.min && ageingDays <= b.max) || ageingRows[ageingRows.length - 1];
        bucket[sevKey] += 1;
        bucket.total += 1;

        if (sevKey === 'critical' || sevKey === 'high') {
          openCriticalHighDefects.push({
            key: issue.key,
            url: baseUrl ? `${baseUrl}/browse/${issue.key}` : '',
            summary: String(f.summary || '').trim(),
            status: statusName,
            sevKey,
            severity: H.getSeverityLabel(sevKey),
            assignee: f.assignee?.displayName || f.assignee?.name || 'Unassigned',
            reportedBy: f.reporter?.displayName || f.reporter?.name || '',
            createdDate: H.formatDDMMMYYYY(createdDate, '/'),
            application:
              H.readFirstField(f, [...CFG.JIRA_DEFECT_FIELDS.application, ...dyn('defectApplication'), ...CFG.ZEPHYR_TESTCASE_FIELDS.application]) ||
              (f.components || []).map(c => c?.name).filter(Boolean).join(', ') ||
              meta.defaultApplication || '',
            testPhase:
              H.readFirstField(f, [...CFG.JIRA_DEFECT_FIELDS.testPhase, ...dyn('testPhase')]) ||
              meta.defectTestPhaseLabel || meta.testPhaseLabel || 'SIT - Progression',
            etaFix: H.readFirstField(f, dyn('etaFix')) || (f.duedate ? H.formatDDMMMYYYY(f.duedate, '/') : ''),
            ageing: ageingDays,
            remarks: ''
          });
        }
      }
    }

    const sevOrder = { critical: 1, high: 2, medium: 3, low: 4 };
    openCriticalHighDefects.sort((a, b) => (sevOrder[a.sevKey] - sevOrder[b.sevKey]) || (b.ageing - a.ageing));

    const defectStatusRows = Array.from(statusCounts.values());
    const defectStatusTotal = sumSeverityMatrix(defectStatusRows, 'status', 'Total');
    const ageingTotal = sumSeverityMatrix(ageingRows, 'label', 'Total');
    const highlights = buildAutoHighlights({ executionRows, overallExecution, openCriticalHighDefects, ageingTotal });
    const wsrBullets = buildWsrBullets({ executionRows, weeklyExec, weeklyDefects, openCriticalHighDefects });

    return {
      meta: {
        ...meta,
        reportDateDisplayBanner: H.formatDDMMYYYY(reportDate),
        reportDateDisplaySubject: H.formatDDMMMYYYY(reportDate),
        plannedStartDisplay: H.formatDDMMMYY(meta.plannedStartDate),
        plannedEndDisplay: H.formatDDMMMYY(meta.plannedEndDate),
        actualStartDisplay: H.formatDDMMMYY(meta.actualStartDate),
        actualEndDisplay: H.formatDDMMMYY(meta.actualEndDate)
      },
      highlights,
      scheduleRows: [
        {
          phaseFeature: meta.testPhaseFeature || 'SIT Functional',
          plannedStart: H.formatDDMMMYY(meta.plannedStartDate),
          plannedEnd: H.formatDDMMMYY(meta.plannedEndDate),
          actualStart: H.formatDDMMMYY(meta.actualStartDate),
          actualEnd: H.formatDDMMMYY(meta.actualEndDate),
          ...overallExecution,
          remarks: meta.scheduleRemarks || ''
        }
      ],
      overallExecution,
      executionRows,
      defectStatusRows,
      defectStatusTotal,
      ageingRows,
      ageingTotal,
      openCriticalHighDefects,
      allDefectsCount: seenDefects.size,
      wsrSummary: {
        weekStartLabel: H.formatDDMMMYYYY(meta.weekStartDate),
        weekEndLabel: H.formatDDMMMYYYY(meta.weekEndDate),
        weeklyExec,
        weeklyDefects,
        netOpenDefects: ageingTotal.total,
        ...wsrBullets
      }
    };
  }

  function recalculateModel(model) {
    const ragRules = { ...CFG.DEFAULT_RAG_RULES, ...(model.meta.ragRules || {}) };
    model.executionRows = model.executionRows.map(r => H.computeRowMetrics(r, ragRules));
    model.overallExecution = H.computeRowMetrics(
      { ...sumExecutionTotals(model.executionRows), ragOverride: model.meta.overallRagOverride || null },
      ragRules
    );
    if (model.scheduleRows?.length > 0) {
      model.scheduleRows[0] = { ...model.scheduleRows[0], ...model.overallExecution };
    }
    return model;
  }

  return {
    ...H,
    buildReportModel,
    recalculateModel
  };
})();
