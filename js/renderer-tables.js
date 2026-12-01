/**
 * Outlook-Safe Inline-CSS Table Renderers matching the exact corporate DSR/WSR email template:
 *  - Executive Banner & Key Highlights (supports single & multi-phase Progression/Regression)
 *  - WSR Weekly Progress Summary
 *  - TEST SCHEDULE AND TEST EXECUTION SUMMARY
 *  - TEST CASE EXECUTION DETAILS (exact full column headers & per-phase subtotals)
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
    return esc(text)
      .replace(/(\[[^\]]*Ageing[^\]]*\])/gi, '<span style="color:#C00000;font-weight:bold;">$1</span>')
      .replace(/\b(Completed)\b/g, '<span style="color:#38761D;font-weight:bold;">$1</span>');
  }

  const FONT = 'font-family:Calibri,Arial,Helvetica,sans-serif;';
  const STYLES = {
    FONT,
    TH_BANNER: `${FONT}background-color:${C.navyHeader};color:#FFFFFF;font-size:10.5px;font-weight:bold;text-align:center;padding:5px 6px;border:1px solid ${C.navyHeader};letter-spacing:0.2px;`,
    TH_SUB: `${FONT}background-color:${C.colHeaderBg};color:#000000;font-size:9.5px;font-weight:bold;text-align:center;padding:4px 4px;border:1px solid ${C.borderColor};vertical-align:middle;line-height:1.2;`,
    TH_EXEC: `${FONT}background-color:${C.colHeaderBg};color:#000000;font-size:9px;font-weight:bold;text-align:center;padding:3px 2px;border:1px solid ${C.borderColor};vertical-align:middle;line-height:1.15;`,
    TD_BASE: `${FONT}font-size:10px;color:#000000;padding:3.5px 5px;border:1px solid ${C.gridBorder};vertical-align:middle;line-height:1.25;word-wrap:break-word;`,
    TD_CENTER: `${FONT}font-size:10px;color:#000000;padding:3.5px 4px;border:1px solid ${C.gridBorder};vertical-align:middle;line-height:1.25;text-align:center;`,
    TD_LEFT: `${FONT}font-size:10px;color:#000000;padding:3.5px 5px;border:1px solid ${C.gridBorder};vertical-align:middle;line-height:1.25;text-align:left;word-wrap:break-word;`,
    TD_EXEC_C: `${FONT}font-size:9px;color:#000000;padding:3px 2px;border:1px solid ${C.gridBorder};vertical-align:middle;line-height:1.2;text-align:center;`,
    TD_EXEC_L: `${FONT}font-size:9px;color:#000000;padding:3px 4px;border:1px solid ${C.gridBorder};vertical-align:middle;line-height:1.2;text-align:left;word-wrap:break-word;overflow-wrap:anywhere;`,
    TD_SUBTOTAL: `${FONT}font-size:9px;font-weight:bold;color:#000000;background-color:${C.subTotalBg};padding:4px 3px;border:1px solid ${C.borderColor};text-align:center;vertical-align:middle;`,
    TD_TOTAL: `${FONT}font-size:9.5px;font-weight:bold;color:#000000;background-color:${C.totalBg};padding:4px 3px;border:1px solid ${C.borderColor};text-align:center;vertical-align:middle;`
  };

  function renderTopBannerAndHighlights(model) {
    const m = model.meta;
    const ov = model.overallExecution;
    const overallRag = ov.rag || 'GREEN';
    const isWsr = m.reportType === 'WSR';
    const bannerDate = isWsr && model.wsrSummary.weekEndLabel
      ? `${model.wsrSummary.weekStartLabel} - ${model.wsrSummary.weekEndLabel}`
      : m.reportDateDisplayBanner;

    const sections = Array.isArray(model.phaseSections) && model.phaseSections.length > 0 ? model.phaseSections : null;
    let bodyContentHtml = '';

    if (sections && sections.length > 1 && !model.meta.highlightsEdited) {
      const blocks = sections
        .map(sec => {
          const bHtml = (sec.bullets || [])
            .map(b => `<li style="${FONT}font-size:10.5px;color:#111827;margin:2px 0;line-height:1.35;">${formatHighlightBullet(b)}</li>`)
            .join('');
          return `
            <div style="${FONT}font-size:10.5px;font-weight:bold;color:#111827;margin:8px 0 2px 0;">
              ${esc(sec.highlightTitle)}: <span style="color:${ragTextColor(sec.rag)};font-weight:bold;">${esc(sec.rag)}</span>
            </div>
            <div style="${FONT}font-size:10.5px;color:#111827;margin-bottom:3px;">
              Planned: ${sec.pctPlanned}% | Actual: ${sec.pctExecution}% Executed | Pass Rate: ${sec.pctPassed}%
            </div>
            <ul style="margin:2px 0 6px 18px;padding:0;">${bHtml}</ul>`;
        })
        .join('');

      bodyContentHtml = `
        <div style="${FONT}font-size:11px;font-weight:bold;color:#111827;margin-bottom:4px;">
          Overall Project Status : <span style="color:${ragTextColor(overallRag)};font-weight:bold;">${esc(overallRag)}</span>
        </div>
        ${blocks}`;
    } else {
      const bulletsHtml = (model.highlights || [])
        .filter(Boolean)
        .map(b => `<li style="${FONT}font-size:10.5px;color:#111827;margin:2px 0;line-height:1.38;">${formatHighlightBullet(b)}</li>`)
        .join('');

      bodyContentHtml = `
        <div style="${FONT}font-size:11px;font-weight:bold;color:#111827;margin-bottom:3px;">
          Overall Project Status : <span style="color:${ragTextColor(overallRag)};font-weight:bold;">${esc(overallRag)}</span>
        </div>
        <div style="${FONT}font-size:10.5px;font-weight:bold;color:#111827;margin:6px 0 2px 0;">
          ${esc(m.testPhaseLabel || 'SIT Progression')}: <span style="color:${ragTextColor(overallRag)};font-weight:bold;">${esc(overallRag)}</span>
        </div>
        <div style="${FONT}font-size:10.5px;color:#111827;margin-bottom:6px;">
          Planned: ${ov.pctPlanned}% | Actual: ${ov.pctExecution}% Executed | Pass Rate: ${ov.pctPassed}%
        </div>
        <div style="${FONT}font-size:10.5px;font-weight:bold;text-decoration:underline;color:#111827;margin-bottom:4px;">
          ${esc(m.featureHeading || m.testPhaseFeature || 'Agile Application')}
        </div>
        <ul style="margin:2px 0 6px 18px;padding:0;">${bulletsHtml}</ul>`;
    }

    const footnoteHtml = m.footnote
      ? `<p style="${FONT}font-size:10px;color:${C.footnoteBlue};margin:8px 0 2px 0;">${esc(m.footnote)}</p>`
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
          <td style="${FONT}background-color:${C.highlightLabelBg};color:#000000;font-size:9.5px;font-weight:bold;text-align:center;vertical-align:middle;padding:8px 4px;border:1px solid ${C.borderColor};width:72px;">
            <div style="writing-mode:vertical-rl;transform:rotate(180deg);margin:0 auto;letter-spacing:0.6px;white-space:nowrap;">KEY HIGHLIGHTS</div>
          </td>
          <td colspan="5" style="${FONT}background-color:#FFFFFF;padding:8px 12px;border:1px solid ${C.borderColor};vertical-align:top;text-align:left;">
            ${bodyContentHtml}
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
          <th style="${TH_SUB}">Executed This Week</th><th style="${TH_SUB}">Passed This Week</th><th style="${TH_SUB}">Failed This Week</th>
          <th style="${TH_SUB}">Defects Raised (Week)</th><th style="${TH_SUB}">Defects Resolved (Week)</th><th style="${TH_SUB}">Net Open Defects</th>
        </tr>
        <tr>
          <td style="${TD_CENTER}font-weight:bold;">${w.weeklyExec.executed}</td>
          <td style="${TD_CENTER}font-weight:bold;color:${C.ragGreenText};">${w.weeklyExec.passed}</td>
          <td style="${TD_CENTER}font-weight:bold;color:${C.ragRed};">${w.weeklyExec.failed}</td>
          <td style="${TD_CENTER}font-weight:bold;">${w.weeklyDefects.raised}</td>
          <td style="${TD_CENTER}font-weight:bold;color:${C.ragGreenText};">${w.weeklyDefects.resolved}</td>
          <td style="${TD_CENTER}font-weight:bold;color:${w.netOpenDefects > 0 ? C.ragAmber : C.ragGreenText};">${w.netOpenDefects}</td>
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
          <td style="background-color:${ragFillColor(r.rag)};border:1px solid ${C.gridBorder};width:50px;">&nbsp;</td>
          <td style="${TD_LEFT}background-color:#FFFFFF;">${esc(r.remarks || '')}</td>
        </tr>`
      )
      .join('');

    return `
      <table cellpadding="0" cellspacing="0" border="0" style="width:100%;border-collapse:collapse;margin-bottom:12px;${FONT}">
        <tr><td colspan="14" style="${TH_BANNER}">TEST SCHEDULE AND TEST EXECUTION SUMMARY</td></tr>
        <tr>
          <th rowspan="2" style="${TH_SUB}width:18%;">Test Phase - Feature</th>
          <th colspan="2" style="${TH_SUB}">Latest Planned Dates</th>
          <th colspan="2" style="${TH_SUB}">Actual Dates</th>
          <th rowspan="2" style="${TH_SUB}"># TC to be Executed</th>
          <th rowspan="2" style="${TH_SUB}"># TC Executed</th>
          <th rowspan="2" style="${TH_SUB}">% Planned TC Execution</th>
          <th rowspan="2" style="${TH_SUB}">% Actual TC Execution</th>
          <th rowspan="2" style="${TH_SUB}">% TC Passed</th>
          <th rowspan="2" style="${TH_SUB}">% TC Failed</th>
          <th rowspan="2" style="${TH_SUB}">% TC Blocked</th>
          <th rowspan="2" style="${TH_SUB}width:54px;">RAG Status</th>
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
    const { TH_BANNER, TH_EXEC, TD_EXEC_C, TD_EXEC_L, TD_SUBTOTAL, TD_TOTAL } = STYLES;

    const renderRow = r => `
      <tr>
        <td style="${TD_EXEC_C}background-color:#FFFFFF;">${esc(r.application)}</td>
        <td style="${TD_EXEC_L}background-color:#FFFFFF;">${esc(r.workPackage)}</td>
        <td style="${TD_EXEC_C}background-color:#FFFFFF;">${esc(r.plannedStartDate)}</td>
        <td style="${TD_EXEC_C}background-color:#FFFFFF;">${esc(r.plannedCompletionDate)}</td>
        <td style="${TD_EXEC_C}background-color:#FFFFFF;">${esc(r.latestStartDate)}</td>
        <td style="${TD_EXEC_C}background-color:#FFFFFF;">${esc(r.latestCompletionDate)}</td>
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
        <td style="background-color:${ragFillColor(r.rag)};border:1px solid ${C.gridBorder};">&nbsp;</td>
        <td style="${TD_EXEC_L}background-color:#FFFFFF;">${esc(r.remarks)}</td>
      </tr>`;

    const metricCells = (obj, style) => `
      <td style="${style}">${obj.designed}</td><td style="${style}">${obj.toBeExecuted}</td><td style="${style}">${obj.plannedToBeExecuted}</td>
      <td style="${style}">${obj.executed}</td><td style="${style}">${obj.passed}</td><td style="${style}">${obj.failed}</td>
      <td style="${style}">${obj.blocked}</td><td style="${style}">${obj.notApplicable}</td><td style="${style}">${obj.inProgress}</td><td style="${style}">${obj.notExecuted}</td>
      <td style="${style}">${obj.pctExecution}%</td><td style="${style}">${obj.pctPlanned}%</td><td style="${style}">${obj.pctPassed}%</td>
      <td style="${style}">${obj.pctFailed}%</td><td style="${style}">${obj.pctBlocked}%</td><td style="${style}"></td><td style="${style}"></td>`;

    const sections = Array.isArray(model.phaseSections) && model.phaseSections.length > 0
      ? model.phaseSections
      : [{ subtotalLabel: model.meta.featureHeading || 'Feature Subtotal', plannedStart: model.meta.plannedStartDisplay, plannedEnd: model.meta.plannedEndDisplay, ...ov, rows: model.executionRows || [] }];

    const sectionsHtml =
      (model.executionRows || []).length === 0
        ? `<tr><td colspan="23" style="${TD_EXEC_C}padding:12px;color:#6B7280;background-color:#FFFFFF;">No test case execution records found for the selected scope.</td></tr>`
        : sections
            .map(sec => {
              const rowsStr = (sec.rows || []).map(renderRow).join('');
              const subRow = `
                <tr>
                  <td colspan="2" style="${TD_SUBTOTAL}text-align:right;padding-right:6px;">${esc(sec.subtotalLabel || sec.phaseName)}</td>
                  <td style="${TD_SUBTOTAL}">${esc(sec.plannedStart || '')}</td>
                  <td style="${TD_SUBTOTAL}">${esc(sec.plannedEnd || '')}</td>
                  <td style="${TD_SUBTOTAL}"></td><td style="${TD_SUBTOTAL}"></td>
                  ${metricCells(sec, TD_SUBTOTAL)}
                </tr>`;
              return rowsStr + subRow;
            })
            .join('');

    return `
      <table cellpadding="0" cellspacing="0" border="0" style="width:100%;table-layout:fixed;border-collapse:collapse;margin-bottom:14px;${FONT}">
        <colgroup>
          <col style="width:4.2%;" /><col style="width:16.3%;" />
          <col style="width:4.5%;" /><col style="width:4.7%;" /><col style="width:4.5%;" /><col style="width:4.7%;" />
          <col style="width:3.6%;" /><col style="width:3.6%;" /><col style="width:3.8%;" />
          <col style="width:3.6%;" /><col style="width:3.2%;" /><col style="width:3.1%;" />
          <col style="width:3.3%;" /><col style="width:3.8%;" /><col style="width:3.9%;" /><col style="width:3.7%;" />
          <col style="width:3.8%;" /><col style="width:3.8%;" /><col style="width:3.4%;" /><col style="width:3.3%;" /><col style="width:3.5%;" />
          <col style="width:3.2%;" /><col style="width:4.5%;" />
        </colgroup>
        <tr><td colspan="23" style="${TH_BANNER}">TEST CASE EXECUTION DETAILS</td></tr>
        <tr>
          <th rowspan="2" style="${TH_EXEC}">Application</th>
          <th rowspan="2" style="${TH_EXEC}">WorkPackage/Stories</th>
          <th rowspan="2" style="${TH_EXEC}">Planned Start Date</th>
          <th rowspan="2" style="${TH_EXEC}">Planned Completion Date</th>
          <th rowspan="2" style="${TH_EXEC}">Latest Start Date</th>
          <th rowspan="2" style="${TH_EXEC}">Latest Completion Date</th>
          <th colspan="3" style="${TH_EXEC}">TC Design, Built &amp; Plan</th>
          <th colspan="3" style="${TH_EXEC}">Test Case (TC) Executed</th>
          <th colspan="4" style="${TH_EXEC}">Test Case (TC) Not Executed</th>
          <th rowspan="2" style="${TH_EXEC}">% TC Execution</th>
          <th rowspan="2" style="${TH_EXEC}">% Planned TC Execution</th>
          <th rowspan="2" style="${TH_EXEC}">% TC Passed</th>
          <th rowspan="2" style="${TH_EXEC}">% TC Failed</th>
          <th rowspan="2" style="${TH_EXEC}">% TC Blocked</th>
          <th rowspan="2" style="${TH_EXEC}">RAG Execution</th>
          <th rowspan="2" style="${TH_EXEC}">Remarks</th>
        </tr>
        <tr>
          <th style="${TH_EXEC}"># TC Designed/Built</th>
          <th style="${TH_EXEC}"># TC to be Executed</th>
          <th style="${TH_EXEC}"># Planned TC to be executed</th>
          <th style="${TH_EXEC}"># TC Executed</th>
          <th style="${TH_EXEC}"># TC Passed</th>
          <th style="${TH_EXEC}"># TC Failed</th>
          <th style="${TH_EXEC}"># TC Blocked</th>
          <th style="${TH_EXEC}"># TC Not Applicable</th>
          <th style="${TH_EXEC}"># TC In Progress/Others</th>
          <th style="${TH_EXEC}"># TC Not Executed</th>
        </tr>
        ${sectionsHtml}
        <tr>
          <td colspan="6" style="${TD_TOTAL}text-align:right;padding-right:8px;">OVERALL PROGRESSION STATUS (TOTAL)</td>
          ${metricCells(ov, TD_TOTAL)}
        </tr>
      </table>`;
  }

  return { esc, STYLES, renderTopBannerAndHighlights, renderWsrWeeklySection, renderScheduleSummaryTable, renderExecutionDetailsTable };
})();
