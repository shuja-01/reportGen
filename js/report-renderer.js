/**
 * Outlook / Gmail-Safe Email Report Assembler & Defect Tables Renderer.
 * Uses table renderers from js/renderer-tables.js to produce the final email HTML & plain text.
 */

window.ReportRenderer = (function () {
  const C = window.REPORT_CONFIG.COLORS;
  const T = window.ReportTableRenderers;
  const { esc, STYLES } = T;
  const { FONT, TH_BANNER, TH_SUB, TD_BASE, TD_CENTER, TD_LEFT, TD_TOTAL } = STYLES;

  function blankZero(val) {
    const n = Number(val || 0);
    return n === 0 ? '' : String(n);
  }

  function buildEmailSubject(model) {
    const m = model.meta;
    if (m.emailSubject && m.emailSubject.trim()) return m.emailSubject.trim();
    const isWsr = m.reportType === 'WSR';
    const typeLabel = isWsr ? 'Weekly Status Report' : 'Daily Status Report';
    const datePart = isWsr && m.weekStartDate && m.weekEndDate
      ? `${model.wsrSummary.weekStartLabel}_to_${model.wsrSummary.weekEndLabel}`
      : m.reportDateDisplaySubject;
    const parts = [m.programCode, m.programShortName, m.workstream, `${m.testPhaseLabel || 'SIT Progression'} ${m.releaseLabel || ''}`.trim()]
      .filter(Boolean)
      .join(' - ');
    return `${parts} ${typeLabel} _${datePart}`.replace(/\s+/g, ' ').trim();
  }

  function renderDefectStatusAndAgeingTable(model) {
    const leftRows = [...(model.defectStatusRows || []), model.defectStatusTotal];
    const rightRows = [...(model.ageingRows || []), { ...model.ageingTotal, isTotal: true }];
    const rowCount = Math.max(leftRows.length, rightRows.length);

    let rowsHtml = '';
    for (let i = 0; i < rowCount; i++) {
      const L = leftRows[i];
      const R = rightRows[i];
      const isLeftTotal = L && L.status === 'Total';
      const isRightTotal = R && R.isTotal;

      const leftCells = L
        ? `
          <td style="${isLeftTotal ? `${TD_TOTAL}text-align:right;padding-right:8px;` : `${TD_BASE}text-align:right;font-weight:bold;background-color:#F2F2F2;padding-right:8px;`}">${esc(L.status)}</td>
          <td style="${isLeftTotal ? TD_TOTAL : `${TD_CENTER}background-color:#FFFFFF;`}">${isLeftTotal ? L.critical : blankZero(L.critical)}</td>
          <td style="${isLeftTotal ? TD_TOTAL : `${TD_CENTER}background-color:#FFFFFF;`}">${isLeftTotal ? L.high : blankZero(L.high)}</td>
          <td style="${isLeftTotal ? TD_TOTAL : `${TD_CENTER}background-color:#FFFFFF;`}">${isLeftTotal ? L.medium : blankZero(L.medium)}</td>
          <td style="${isLeftTotal ? TD_TOTAL : `${TD_CENTER}background-color:#FFFFFF;`}">${isLeftTotal ? L.low : blankZero(L.low)}</td>
          <td style="${isLeftTotal ? TD_TOTAL : `${TD_CENTER}background-color:#FFFFFF;font-weight:bold;`}">${L.total}</td>`
        : `<td colspan="6" style="border:none;background-color:#FFFFFF;"></td>`;

      const rightCells = R
        ? `
          <td style="${isRightTotal ? `${TD_TOTAL}text-align:right;padding-right:8px;` : `${TD_BASE}text-align:left;font-weight:bold;background-color:#F2F2F2;padding-left:8px;`}">${esc(R.label)}</td>
          <td style="${isRightTotal ? TD_TOTAL : `${TD_CENTER}background-color:#FFFFFF;`}">${isRightTotal ? R.critical : blankZero(R.critical)}</td>
          <td style="${isRightTotal ? TD_TOTAL : `${TD_CENTER}background-color:#FFFFFF;`}">${isRightTotal ? R.high : blankZero(R.high)}</td>
          <td style="${isRightTotal ? TD_TOTAL : `${TD_CENTER}background-color:#FFFFFF;`}">${isRightTotal ? R.medium : blankZero(R.medium)}</td>
          <td style="${isRightTotal ? TD_TOTAL : `${TD_CENTER}background-color:#FFFFFF;`}">${isRightTotal ? R.low : blankZero(R.low)}</td>
          <td style="${isRightTotal ? TD_TOTAL : `${TD_CENTER}background-color:#FFFFFF;font-weight:bold;`}">${R.total}</td>
          <td style="${isRightTotal ? TD_TOTAL : `${TD_LEFT}background-color:#FFFFFF;`}">${esc(R.remarks || '')}</td>`
        : `<td colspan="7" style="border:none;background-color:#FFFFFF;"></td>`;

      rowsHtml += `<tr>${leftCells}${rightCells}</tr>`;
    }

    return `
      <div style="${FONT}font-size:11.5px;font-weight:bold;text-decoration:underline;color:#111827;margin:14px 0 4px 0;">Defects Summary:</div>
      <div style="${FONT}font-size:11px;font-weight:bold;color:#111827;margin:0 0 6px 0;">Defect Status and Ageing Outstanding Defects:</div>
      <table cellpadding="0" cellspacing="0" border="0" style="width:100%;table-layout:fixed;border-collapse:collapse;margin-bottom:14px;${FONT}">
        <tr><td colspan="13" style="${TH_BANNER}">TEST DEFECT STATUS (ALL STATUS) and AGEING FOR OUTSTANDING DEFECTS</td></tr>
        <tr>
          <th style="${TH_SUB}width:15%;">Test Defect<br/>(Status vs Severity)</th>
          <th style="${TH_SUB}width:5.5%;">1 - Critical</th>
          <th style="${TH_SUB}width:5.5%;">2 - High</th>
          <th style="${TH_SUB}width:5.5%;">3 - Medium</th>
          <th style="${TH_SUB}width:5%;">4 - Low</th>
          <th style="${TH_SUB}width:5%;">Total</th>
          <th style="${TH_SUB}width:11%;">Defect Ageing<br/>(Open Defects)</th>
          <th style="${TH_SUB}width:5.5%;">1 - Critical</th>
          <th style="${TH_SUB}width:5.5%;">2 - High</th>
          <th style="${TH_SUB}width:5.5%;">3 - Medium</th>
          <th style="${TH_SUB}width:5%;">4 - Low</th>
          <th style="${TH_SUB}width:5%;">Total</th>
          <th style="${TH_SUB}width:21%;">Remarks</th>
        </tr>
        ${rowsHtml}
      </table>`;
  }

  function renderOpenCriticalHighTable(model) {
    const defects = model.openCriticalHighDefects || [];
    const rowsHtml =
      defects.length === 0
        ? `<tr><td colspan="12" style="${TD_CENTER}padding:10px;color:#38761D;font-weight:bold;background-color:#FFFFFF;">No Open 1 - Critical or 2 - High Severity Defects</td></tr>`
        : defects
            .map(d => {
              const linkHtml = d.url
                ? `<a href="${esc(d.url)}" target="_blank" style="color:#1155CC;text-decoration:underline;font-weight:bold;">${esc(d.key)}</a>`
                : `<b>${esc(d.key)}</b>`;
              return `
                <tr>
                  <td style="${TD_CENTER}background-color:#FFFFFF;white-space:nowrap;">${linkHtml}</td>
                  <td style="${TD_LEFT}background-color:#FFFFFF;">${esc(d.summary)}</td>
                  <td style="${TD_CENTER}background-color:#FFFFFF;white-space:nowrap;">${esc(d.status)}</td>
                  <td style="${TD_CENTER}background-color:#FFFFFF;white-space:nowrap;font-weight:bold;color:${d.sevKey === 'critical' ? C.ragRed : '#B45309'};">${esc(d.severity)}</td>
                  <td style="${TD_LEFT}background-color:#FFFFFF;">${esc(d.assignee)}</td>
                  <td style="${TD_LEFT}background-color:#FFFFFF;">${esc(d.reportedBy)}</td>
                  <td style="${TD_CENTER}background-color:#FFFFFF;white-space:nowrap;">${esc(d.createdDate)}</td>
                  <td style="${TD_CENTER}background-color:#FFFFFF;">${esc(d.application)}</td>
                  <td style="${TD_CENTER}background-color:#FFFFFF;">${esc(d.testPhase)}</td>
                  <td style="${TD_CENTER}background-color:#FFFFFF;white-space:nowrap;">${esc(d.etaFix)}</td>
                  <td style="${TD_CENTER}background-color:#FFFFFF;font-weight:bold;">${d.ageing}</td>
                  <td style="${TD_LEFT}background-color:#FFFFFF;">${esc(d.remarks)}</td>
                </tr>`;
            })
            .join('');

    return `
      <div style="${FONT}font-size:11px;font-weight:bold;color:#111827;margin:10px 0 6px 0;">Open Critical &amp; High Defects:</div>
      <table cellpadding="0" cellspacing="0" border="0" style="width:100%;table-layout:fixed;border-collapse:collapse;margin-bottom:14px;${FONT}">
        <tr><td colspan="12" style="${TH_BANNER}">TEST DEFECTS (Open 1-Critical and 2-High Severity Defects)</td></tr>
        <tr>
          <th style="${TH_SUB}width:7.5%;">JIRA ID (Link)</th>
          <th style="${TH_SUB}width:22%;">Summary</th>
          <th style="${TH_SUB}width:8.5%;">Status</th>
          <th style="${TH_SUB}width:6.5%;">Severity</th>
          <th style="${TH_SUB}width:9.5%;">Assignee</th>
          <th style="${TH_SUB}width:9.5%;">Reported By</th>
          <th style="${TH_SUB}width:6.5%;">Created</th>
          <th style="${TH_SUB}width:8.5%;">Application</th>
          <th style="${TH_SUB}width:7%;">Test Phase</th>
          <th style="${TH_SUB}width:5.5%;">ETA Fix</th>
          <th style="${TH_SUB}width:4%;">Age</th>
          <th style="${TH_SUB}width:5%;">Remarks</th>
        </tr>
        ${rowsHtml}
      </table>`;
  }

  function renderEmailHtml(model) {
    const m = model.meta;
    const isWsr = m.reportType === 'WSR';
    const greetingLine = isWsr
      ? `Please find Weekly Status Report for <b>${esc(m.greetingProgramTitle || m.bannerTitle)}</b> for the week of <b>${esc(model.wsrSummary.weekStartLabel)}</b> to <b>${esc(model.wsrSummary.weekEndLabel)}</b>.`
      : `Please find ${esc(m.testPhaseLabel || 'SIT Progression')} report for <b>${esc(m.greetingProgramTitle || m.bannerTitle)}</b> as of ${esc(m.reportDateDisplaySubject)}${m.asOfTime ? ` ${esc(m.asOfTime)}` : ''}.`;

    return `
      <div id="emailReportRoot" style="${FONT}color:#111827;background-color:#FFFFFF;font-size:11.5px;line-height:1.45;">
        <p style="${FONT}font-size:11.5px;margin:0 0 10px 0;color:#111827;">Hello All,</p>
        <p style="${FONT}font-size:11.5px;margin:0 0 12px 0;color:#111827;">${greetingLine}</p>
        ${T.renderTopBannerAndHighlights(model)}
        ${T.renderWsrWeeklySection(model)}
        ${T.renderScheduleSummaryTable(model)}
        ${T.renderExecutionDetailsTable(model)}
        ${renderDefectStatusAndAgeingTable(model)}
        ${renderOpenCriticalHighTable(model)}
        <p style="${FONT}font-size:11.5px;margin:14px 0 4px 0;color:#111827;">Thanks,</p>
        <p style="${FONT}font-size:11.5px;margin:0;font-weight:bold;color:#111827;">${esc(m.senderName || 'QA Team')}</p>
      </div>`;
  }

  function renderPlainText(model) {
    const m = model.meta;
    const ov = model.overallExecution;
    return [
      `Subject: ${buildEmailSubject(model)}`,
      '',
      'Hello All,',
      `Please find ${m.reportType === 'WSR' ? 'Weekly Status Report' : m.testPhaseLabel || 'SIT Progression report'} for ${m.greetingProgramTitle || m.bannerTitle} as of ${m.reportDateDisplaySubject} ${m.asOfTime || ''}.`,
      '',
      `OVERALL STATUS: ${ov.rag}`,
      `Execution: Planned ${ov.pctPlanned}% vs Actual ${ov.pctExecution}% (${ov.executed}/${ov.toBeExecuted}) | Pass Rate: ${ov.pctPassed}% | Failed: ${ov.failed} | Blocked: ${ov.blocked}`,
      '',
      'KEY HIGHLIGHTS:',
      ...(model.highlights || []).map(h => `- ${h}`),
      '',
      `OPEN DEFECTS: ${model.ageingTotal.total} (Critical: ${model.ageingTotal.critical}, High: ${model.ageingTotal.high}, Medium: ${model.ageingTotal.medium}, Low: ${model.ageingTotal.low})`,
      ...model.openCriticalHighDefects.map(d => `- ${d.key} [${d.severity} | ${d.status} | Ageing ${d.ageing}d]: ${d.summary}`),
      '',
      'Thanks,',
      m.senderName || 'QA Team'
    ].join('\n');
  }

  return {
    buildEmailSubject,
    renderEmailHtml,
    renderPlainText
  };
})();
