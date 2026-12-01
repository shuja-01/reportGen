/**
 * Outlook-Safe Inline-CSS Table Renderers:
 *  - Executive Banner & Key Highlights
 *  - WSR Weekly Progress Summary
 *  - Test Schedule & Execution Summary
 *  - Test Case Execution Details (23 compact columns fitting desktop & Outlook)
 */

window.ReportTableRenderers = (function () {
  const C = window.REPORT_CONFIG.COLORS;

  function esc(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function ragFillColor(rag) {
    const u = String(rag || 'GREEN').toUpperCase();
    if (u === 'RED') return C.ragRed;
    if (u === 'AMBER' || u === 'YELLOW') return C.ragAmber;
    return C.ragGreen;
  }

  function ragTextColor(rag) {
    const u = String(rag || 'GREEN').toUpperCase();
    if (u === 'RED') return C.ragRed;
    if (u === 'AMBER' || u === 'YELLOW') return C.ragAmber;
    return C.ragGreenText;
  }

  function formatHighlightBullet(text) {
    return esc(text).replace(
      /(\[[^\]]*Ageing[^\]]*\])/gi,
      '<span style="color:#C55A11;font-weight:bold;">$1</span>'
    );
  }

  const FONT = 'font-family:Calibri,Arial,Helvetica,sans-serif;';
  const STYLES = {
    FONT,
    TH_BANNER: `${FONT}background-color:${C.navyHeader};color:#FFFFFF;font-size:10.5px;font-weight:bold;text-align:center;padding:5px 6px;border:1px solid ${C.navyHeader};letter-spacing:0.3px;`,
    TH_SUB: `${FONT}background-color:${C.lightBlueHeader};color:#1F3864;font-size:9.5px;font-weight:bold;text-align:center;padding:4px 4px;border:1px solid ${C.borderColor};vertical-align:middle;line-height:1.2;`,
    TH_EXEC: `${FONT}background-color:${C.lightBlueHeader};color:#1F3864;font-size:9px;font-weight:bold;text-align:center;padding:3px 3px;border:1px solid ${C.borderColor};vertical-align:middle;line-height:1.15;`,
    TD_BASE: `${FONT}font-size:10px;color:#111827;padding:4px 5px;border:1px solid ${C.gridBorder};vertical-align:middle;line-height:1.25;word-wrap:break-word;`,
    TD_CENTER: `${FONT}font-size:10px;color:#111827;padding:4px 4px;border:1px solid ${C.gridBorder};vertical-align:middle;line-height:1.25;text-align:center;`,
    TD_LEFT: `${FONT}font-size:10px;color:#111827;padding:4px 5px;border:1px solid ${C.gridBorder};vertical-align:middle;line-height:1.25;text-align:left;word-wrap:break-word;`,
    TD_EXEC_C: `${FONT}font-size:9.5px;color:#111827;padding:3px 3px;border:1px solid ${C.gridBorder};vertical-align:middle;line-height:1.2;text-align:center;`,
    TD_EXEC_L: `${FONT}font-size:9.5px;color:#111827;padding:3px 4px;border:1px solid ${C.gridBorder};vertical-align:middle;line-height:1.2;text-align:left;word-wrap:break-word;overflow-wrap:anywhere;`,
    TD_TOTAL: `${FONT}font-size:9.5px;font-weight:bold;color:#1F3864;background-color:${C.totalBg};padding:4px 3px;border:1px solid ${C.borderColor};text-align:center;vertical-align:middle;`,
    TD_SUBTOTAL: `${FONT}font-size:9.5px;font-weight:bold;color:#1F3864;background-color:${C.subTotalBg};padding:4px 3px;border:1px solid ${C.borderColor};text-align:center;vertical-align:middle;`
  };

  function renderTopBannerAndHighlights(model) {
    const m = model.meta;
    const ov = model.overallExecution;
    const overallRag = ov.rag || 'GREEN';
    const isWsr = m.reportType === 'WSR';
    const bannerDate = isWsr && model.wsrSummary.weekEndLabel
      ? `${model.wsrSummary.weekStartLabel} - ${model.wsrSummary.weekEndLabel}`
      : m.reportDateDisplayBanner;

    const bulletsHtml = (model.highlights || [])
      .filter(Boolean)
      .map(b => `<li style="${FONT}font-size:10.5px;color:#111827;margin:3px 0;line-height:1.38;">${formatHighlightBullet(b)}</li>`)
      .join('');

    const footnoteHtml = m.footnote
      ? `<p style="${FONT}font-size:10px;color:#374151;margin:10px 0 2px 0;">${esc(m.footnote)}</p>`
      : '';

    return `
      <table cellpadding="0" cellspacing="0" border="0" style="width:100%;border-collapse:collapse;margin-bottom:12px;${FONT}">
        <tr>
          <td colspan="2" style="${FONT}background-color:${C.navyHeader};color:#FFFFFF;font-size:11px;font-weight:bold;padding:6px 10px;border:1px solid ${C.navyHeader};text-align:left;">
            ${esc(m.bannerTitle || 'Status Report')}
          </td>
          <td style="${FONT}background-color:${C.navyHeader};color:#FFFFFF;font-size:10px;font-weight:bold;padding:6px 8px;border:1px solid #3B5998;text-align:center;white-space:nowrap;width:145px;">
            ${isWsr ? 'WEEKLY TEST REPORTING' : 'TEST STATUS REPORTING'}
          </td>
          <td style="${FONT}background-color:${C.navyHeader};color:#FFFFFF;font-size:10px;font-weight:bold;padding:6px 8px;border:1px solid #3B5998;text-align:center;white-space:nowrap;width:110px;">
            ${esc(bannerDate)}
          </td>
          <td style="${FONT}background-color:${C.navyHeader};color:#FFFFFF;font-size:10px;font-weight:bold;padding:6px 8px;border:1px solid #3B5998;text-align:center;white-space:nowrap;width:65px;">
            STATUS
          </td>
          <td style="background-color:${ragFillColor(overallRag)};border:1px solid ${C.navyHeader};width:65px;text-align:center;">&nbsp;</td>
        </tr>
        <tr>
          <td style="${FONT}background-color:${C.highlightLabelBg};color:#1F3864;font-size:10px;font-weight:bold;text-align:center;vertical-align:middle;padding:8px 4px;border:1px solid ${C.gridBorder};width:85px;letter-spacing:0.3px;">
            KEY<br/>HIGHLIGHTS
          </td>
          <td colspan="5" style="${FONT}background-color:#FFFFFF;padding:8px 12px;border:1px solid ${C.gridBorder};vertical-align:top;text-align:left;">
            <div style="${FONT}font-size:11px;font-weight:bold;color:#111827;margin-bottom:3px;">
              Overall ${esc(m.testPhaseLabel || 'SIT Progression')} :
              <span style="color:${ragTextColor(overallRag)};font-weight:bold;">${esc(overallRag)}</span>
            </div>
            <div style="${FONT}font-size:10.5px;color:#111827;margin-bottom:8px;">
              Execution Status: Planned: <b>${ov.pctPlanned}%</b> vs Actual: <b>${ov.pctExecution}%</b> executed with Passing Rate of <b>${ov.pctPassed}%</b>
              (${ov.executed} / ${ov.toBeExecuted} executed; ${ov.passed} Passed, ${ov.failed} Failed, ${ov.blocked} Blocked)
            </div>
            <div style="${FONT}font-size:11px;font-weight:bold;text-decoration:underline;color:#1F3864;margin-bottom:4px;">
              ${esc(m.featureHeading || m.testPhaseFeature || 'Agile Application')}
            </div>
            <ul style="margin:4px 0 6px 18px;padding:0;">${bulletsHtml}</ul>
            ${footnoteHtml}
          </td>
        </tr>
      </table>`;
  }

  function renderWsrWeeklySection(model) {
    if (model.meta.reportType !== 'WSR') return '';
    const w = model.wsrSummary;
    const { TH_BANNER, TH_SUB, TD_CENTER, TD_LEFT } = STYLES;

    const listHtml = arr =>
      `<ul style="margin:4px 0 4px 16px;padding:0;">` +
      (arr || []).filter(Boolean).map(i => `<li style="${FONT}font-size:10px;color:#111827;margin:3px 0;line-height:1.35;">${esc(i)}</li>`).join('') +
      `</ul>`;

    return `
      <table cellpadding="0" cellspacing="0" border="0" style="width:100%;border-collapse:collapse;margin-bottom:12px;${FONT}">
        <tr><td colspan="6" style="${TH_BANNER}">WEEKLY PROGRESS SUMMARY (${esc(w.weekStartLabel || 'Week Start')} to ${esc(w.weekEndLabel || 'Week End')})</td></tr>
        <tr>
          <th style="${TH_SUB}">Executed This Week</th>
          <th style="${TH_SUB}">Passed This Week</th>
          <th style="${TH_SUB}">Failed This Week</th>
          <th style="${TH_SUB}">Defects Raised (Week)</th>
          <th style="${TH_SUB}">Defects Resolved (Week)</th>
          <th style="${TH_SUB}">Net Open Defects</th>
        </tr>
        <tr>
          <td style="${TD_CENTER}font-weight:bold;font-size:11.5px;">${w.weeklyExec.executed}</td>
          <td style="${TD_CENTER}font-weight:bold;font-size:11.5px;color:${C.ragGreenText};">${w.weeklyExec.passed}</td>
          <td style="${TD_CENTER}font-weight:bold;font-size:11.5px;color:${C.ragRed};">${w.weeklyExec.failed}</td>
          <td style="${TD_CENTER}font-weight:bold;font-size:11.5px;">${w.weeklyDefects.raised}</td>
          <td style="${TD_CENTER}font-weight:bold;font-size:11.5px;color:${C.ragGreenText};">${w.weeklyDefects.resolved}</td>
          <td style="${TD_CENTER}font-weight:bold;font-size:11.5px;color:${w.netOpenDefects > 0 ? C.ragAmber : C.ragGreenText};">${w.netOpenDefects}</td>
        </tr>
      </table>
      <table cellpadding="0" cellspacing="0" border="0" style="width:100%;border-collapse:collapse;margin-bottom:12px;${FONT}">
        <tr>
          <th style="${TH_SUB}width:34%;text-align:left;padding-left:8px;">Key Accomplishments This Week</th>
          <th style="${TH_SUB}width:33%;text-align:left;padding-left:8px;">Planned Activities Next Week</th>
          <th style="${TH_SUB}width:33%;text-align:left;padding-left:8px;">Risks, Issues &amp; Dependencies</th>
        </tr>
        <tr>
          <td style="${TD_LEFT}vertical-align:top;background-color:#FFFFFF;">${listHtml(w.accomplishments)}</td>
          <td style="${TD_LEFT}vertical-align:top;background-color:#FFFFFF;">${listHtml(w.nextWeekPlan)}</td>
          <td style="${TD_LEFT}vertical-align:top;background-color:#FFFFFF;">${listHtml(w.risks)}</td>
        </tr>
      </table>`;
  }

  function renderScheduleSummaryTable(model) {
    const ov = model.overallExecution;
    const { TH_BANNER, TH_SUB, TD_CENTER, TD_LEFT, TD_TOTAL } = STYLES;

    const rowsHtml = (model.scheduleRows || [])
      .map(
        r => `
        <tr>
          <td style="${TD_LEFT}background-color:#FFFFFF;">${esc(r.phaseFeature)}</td>
          <td style="${TD_CENTER}background-color:#FFFFFF;white-space:nowrap;">${esc(r.plannedStart)}</td>
          <td style="${TD_CENTER}background-color:#FFFFFF;white-space:nowrap;">${esc(r.plannedEnd)}</td>
          <td style="${TD_CENTER}background-color:#FFFFFF;white-space:nowrap;">${esc(r.actualStart)}</td>
          <td style="${TD_CENTER}background-color:#FFFFFF;white-space:nowrap;">${esc(r.actualEnd)}</td>
          <td style="${TD_CENTER}background-color:#FFFFFF;">${r.toBeExecuted}</td>
          <td style="${TD_CENTER}background-color:#FFFFFF;">${r.executed}</td>
          <td style="${TD_CENTER}background-color:#FFFFFF;">${r.pctPlanned}%</td>
          <td style="${TD_CENTER}background-color:#FFFFFF;">${r.pctExecution}%</td>
          <td style="${TD_CENTER}background-color:#FFFFFF;">${r.pctPassed}%</td>
          <td style="${TD_CENTER}background-color:#FFFFFF;">${r.pctFailed}%</td>
          <td style="${TD_CENTER}background-color:#FFFFFF;">${r.pctBlocked}%</td>
          <td style="background-color:${ragFillColor(r.rag)};border:1px solid ${C.gridBorder};width:48px;">&nbsp;</td>
          <td style="${TD_LEFT}background-color:#FFFFFF;">${esc(r.remarks || '')}</td>
        </tr>`
      )
      .join('');

    return `
      <table cellpadding="0" cellspacing="0" border="0" style="width:100%;border-collapse:collapse;margin-bottom:12px;${FONT}">
        <tr><td colspan="14" style="${TH_BANNER}">TEST SCHEDULE AND TEST EXECUTION SUMMARY</td></tr>
        <tr>
          <th rowspan="2" style="${TH_SUB}width:20%;">Test Phase - Feature</th>
          <th colspan="2" style="${TH_SUB}">Latest Planned Dates</th>
          <th colspan="2" style="${TH_SUB}">Actual Dates</th>
          <th rowspan="2" style="${TH_SUB}"># TC to be Executed</th>
          <th rowspan="2" style="${TH_SUB}"># TC Executed</th>
          <th rowspan="2" style="${TH_SUB}">% Planned TC Execution</th>
          <th rowspan="2" style="${TH_SUB}">% Actual TC Execution</th>
          <th rowspan="2" style="${TH_SUB}">% TC Passed</th>
          <th rowspan="2" style="${TH_SUB}">% TC Failed</th>
          <th rowspan="2" style="${TH_SUB}">% TC Blocked</th>
          <th rowspan="2" style="${TH_SUB}width:50px;">RAG Status</th>
          <th rowspan="2" style="${TH_SUB}width:10%;">Remarks</th>
        </tr>
        <tr>
          <th style="${TH_SUB}">Start Date</th><th style="${TH_SUB}">End Date</th>
          <th style="${TH_SUB}">Start Date</th><th style="${TH_SUB}">End Date</th>
        </tr>
        ${rowsHtml}
        <tr>
          <td style="${TD_TOTAL}text-align:right;padding-right:8px;">OVERALL STATUS</td>
          <td style="${TD_TOTAL}white-space:nowrap;">${esc(model.meta.plannedStartDisplay)}</td>
          <td style="${TD_TOTAL}white-space:nowrap;">${esc(model.meta.plannedEndDisplay)}</td>
          <td style="${TD_TOTAL}white-space:nowrap;">${esc(model.meta.actualStartDisplay)}</td>
          <td style="${TD_TOTAL}white-space:nowrap;">${esc(model.meta.actualEndDisplay)}</td>
          <td style="${TD_TOTAL}">${ov.toBeExecuted}</td>
          <td style="${TD_TOTAL}">${ov.executed}</td>
          <td style="${TD_TOTAL}">${ov.pctPlanned}%</td>
          <td style="${TD_TOTAL}">${ov.pctExecution}%</td>
          <td style="${TD_TOTAL}">${ov.pctPassed}%</td>
          <td style="${TD_TOTAL}">${ov.pctFailed}%</td>
          <td style="${TD_TOTAL}">${ov.pctBlocked}%</td>
          <td style="background-color:${ragFillColor(ov.rag)};border:1px solid ${C.borderColor};">&nbsp;</td>
          <td style="${TD_TOTAL}"></td>
        </tr>
      </table>`;
  }

  function renderExecutionDetailsTable(model) {
    const ov = model.overallExecution;
    const rows = model.executionRows || [];
    const { TH_BANNER, TH_EXEC, TD_EXEC_C, TD_EXEC_L, TD_SUBTOTAL, TD_TOTAL } = STYLES;

    const bodyRowsHtml =
      rows.length === 0
        ? `<tr><td colspan="23" style="${TD_EXEC_C}padding:12px;color:#6B7280;background-color:#FFFFFF;">No test case execution records found for the selected scope.</td></tr>`
        : rows
            .map(
              r => `
            <tr>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;word-wrap:break-word;">${esc(r.application)}</td>
              <td style="${TD_EXEC_L}background-color:#FFFFFF;">${esc(r.workPackage)}</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;white-space:nowrap;">${esc(r.plannedStartDate)}</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;white-space:nowrap;">${esc(r.plannedCompletionDate)}</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;white-space:nowrap;">${esc(r.latestStartDate)}</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;white-space:nowrap;">${esc(r.latestCompletionDate)}</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;">${r.designed}</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;">${r.toBeExecuted}</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;">${r.plannedToBeExecuted}</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;">${r.executed}</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;">${r.passed}</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;">${r.failed}</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;">${r.blocked}</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;">${r.notApplicable}</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;">${r.inProgress}</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;">${r.notExecuted}</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;">${r.pctExecution}%</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;">${r.pctPlanned}%</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;">${r.pctPassed}%</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;">${r.pctFailed}%</td>
              <td style="${TD_EXEC_C}background-color:#FFFFFF;">${r.pctBlocked}%</td>
              <td style="background-color:${ragFillColor(r.rag)};border:1px solid ${C.gridBorder};width:32px;">&nbsp;</td>
              <td style="${TD_EXEC_L}background-color:#FFFFFF;">${esc(r.remarks)}</td>
            </tr>`
            )
            .join('');

    const totalCells = style => `
      <td style="${style}">${ov.designed}</td><td style="${style}">${ov.toBeExecuted}</td><td style="${style}">${ov.plannedToBeExecuted}</td>
      <td style="${style}">${ov.executed}</td><td style="${style}">${ov.passed}</td><td style="${style}">${ov.failed}</td>
      <td style="${style}">${ov.blocked}</td><td style="${style}">${ov.notApplicable}</td><td style="${style}">${ov.inProgress}</td><td style="${style}">${ov.notExecuted}</td>
      <td style="${style}">${ov.pctExecution}%</td><td style="${style}">${ov.pctPlanned}%</td><td style="${style}">${ov.pctPassed}%</td>
      <td style="${style}">${ov.pctFailed}%</td><td style="${style}">${ov.pctBlocked}%</td><td style="${style}"></td><td style="${style}"></td>`;

    return `
      <table cellpadding="0" cellspacing="0" border="0" style="width:100%;table-layout:fixed;border-collapse:collapse;margin-bottom:14px;${FONT}">
        <colgroup>
          <col style="width:5.5%;" /><col style="width:16.5%;" />
          <col style="width:4.8%;" /><col style="width:4.8%;" /><col style="width:4.8%;" /><col style="width:4.8%;" />
          <col style="width:3.2%;" /><col style="width:3.2%;" /><col style="width:3.2%;" />
          <col style="width:3.2%;" /><col style="width:3.1%;" /><col style="width:3.1%;" />
          <col style="width:3.1%;" /><col style="width:3.1%;" /><col style="width:3.2%;" /><col style="width:3.2%;" />
          <col style="width:3.5%;" /><col style="width:3.5%;" /><col style="width:3.4%;" /><col style="width:3.4%;" /><col style="width:3.4%;" />
          <col style="width:2.8%;" /><col style="width:7.2%;" />
        </colgroup>
        <tr><td colspan="23" style="${TH_BANNER}">TEST CASE EXECUTION DETAILS</td></tr>
        <tr>
          <th rowspan="2" style="${TH_EXEC}">App</th>
          <th rowspan="2" style="${TH_EXEC}">WorkPackage / Stories</th>
          <th rowspan="2" style="${TH_EXEC}">Planned Start</th>
          <th rowspan="2" style="${TH_EXEC}">Planned End</th>
          <th rowspan="2" style="${TH_EXEC}">Latest Start</th>
          <th rowspan="2" style="${TH_EXEC}">Latest End</th>
          <th colspan="3" style="${TH_EXEC}">TC Design, Built &amp; Plan</th>
          <th colspan="3" style="${TH_EXEC}">Test Case (TC) Executed</th>
          <th colspan="4" style="${TH_EXEC}">Test Case (TC) Not Executed</th>
          <th rowspan="2" style="${TH_EXEC}">% Exec</th>
          <th rowspan="2" style="${TH_EXEC}">% Plan</th>
          <th rowspan="2" style="${TH_EXEC}">% Pass</th>
          <th rowspan="2" style="${TH_EXEC}">% Fail</th>
          <th rowspan="2" style="${TH_EXEC}">% Blk</th>
          <th rowspan="2" style="${TH_EXEC}">RAG</th>
          <th rowspan="2" style="${TH_EXEC}">Remarks</th>
        </tr>
        <tr>
          <th style="${TH_EXEC}">Built</th><th style="${TH_EXEC}">To Exec</th><th style="${TH_EXEC}">Plan</th>
          <th style="${TH_EXEC}">Exec</th><th style="${TH_EXEC}">Pass</th><th style="${TH_EXEC}">Fail</th>
          <th style="${TH_EXEC}">Blk</th><th style="${TH_EXEC}">N/A</th><th style="${TH_EXEC}">WIP</th><th style="${TH_EXEC}">Not Exec</th>
        </tr>
        ${bodyRowsHtml}
        <tr>
          <td colspan="2" style="${TD_SUBTOTAL}text-align:right;padding-right:6px;">${esc(model.meta.featureHeading || model.meta.testPhaseFeature || 'Feature Subtotal')}</td>
          <td style="${TD_SUBTOTAL}white-space:nowrap;">${esc(model.meta.plannedStartDisplay)}</td>
          <td style="${TD_SUBTOTAL}white-space:nowrap;">${esc(model.meta.plannedEndDisplay)}</td>
          <td style="${TD_SUBTOTAL}"></td><td style="${TD_SUBTOTAL}"></td>
          ${totalCells(TD_SUBTOTAL)}
        </tr>
        <tr>
          <td colspan="6" style="${TD_TOTAL}text-align:right;padding-right:8px;">OVERALL PROGRESSION STATUS (TOTAL)</td>
          ${totalCells(TD_TOTAL)}
        </tr>
      </table>`;
  }

  return {
    esc,
    STYLES,
    renderTopBannerAndHighlights,
    renderWsrWeeklySection,
    renderScheduleSummaryTable,
    renderExecutionDetailsTable
  };
})();
