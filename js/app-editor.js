/**
 * UI Helpers & Inline Quick-Editor Module for DSR/WSR Report Preview.
 */

window.AppEditor = (function () {
  const $ = id => document.getElementById(id);

  function escapeHtml(s) {
    return String(s ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function showToast(msg, type = 'ok') {
    const el = $('toast');
    el.textContent = msg;
    el.className = `toast ${type}`;
    clearTimeout(el._timer);
    el._timer = setTimeout(() => el.classList.add('hidden'), 3500);
  }

  function setPill(pillId, textId, text, variant = 'neutral') {
    $(pillId).className = `pill pill-${variant}`;
    $(textId).textContent = text;
  }

  function appendLog(msg) {
    const box = $('progressLog');
    box.classList.remove('hidden');
    box.textContent += `[${new Date().toLocaleTimeString()}] ${msg}\n`;
    box.scrollTop = box.scrollHeight;
  }

  function clearLog() {
    const box = $('progressLog');
    box.textContent = '';
    box.classList.add('hidden');
  }

  function todayIso(offsetDays = 0) {
    const d = new Date();
    d.setDate(d.getDate() + offsetDays);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  }

  function populateSelect(selectEl, items, { defaultLabel = '', keepValue = true } = {}) {
    const prevSet = keepValue
      ? new Set(Array.from(selectEl.selectedOptions).map(o => o.value).filter(Boolean))
      : new Set();
    const opts = [];
    if (defaultLabel && !selectEl.multiple) {
      opts.push(`<option value="">${escapeHtml(defaultLabel)}</option>`);
    }
    for (const item of items) {
      const value = typeof item === 'string' ? item : item.value;
      const label = typeof item === 'string' ? item : item.label;
      const selAttr = prevSet.has(value) ? ' selected' : '';
      opts.push(`<option value="${escapeHtml(value)}"${selAttr}>${escapeHtml(label)}</option>`);
    }
    selectEl.innerHTML = opts.join('');
    selectEl.disabled = items.length === 0 && !defaultLabel;
  }

  function populateInlineEditor(model) {
    if (!model) return;
    $('editHighlightsTextarea').value = (model.highlights || []).join('\n');
    $('editFootnoteInput').value = model.meta.footnote || '';
    $('editOverallRagSelect').value = model.meta.overallRagOverride || '';

    const isWsr = model.meta.reportType === 'WSR';
    $('editWsrSection').classList.toggle('hidden', !isWsr);
    if (isWsr) {
      $('editWsrAccomplishments').value = (model.wsrSummary.accomplishments || []).join('\n');
      $('editWsrNextWeek').value = (model.wsrSummary.nextWeekPlan || []).join('\n');
      $('editWsrRisks').value = (model.wsrSummary.risks || []).join('\n');
    }

    $('editExecRowsContainer').innerHTML = `
      <table class="mini-edit-table">
        <thead>
          <tr>
            <th>WorkPackage / Story</th>
            <th style="width:92px;">Planned Start</th>
            <th style="width:92px;">Planned End</th>
            <th style="width:92px;">Latest Start</th>
            <th style="width:92px;">Latest End</th>
            <th style="width:76px;"># Planned</th>
            <th style="width:95px;">RAG</th>
            <th>Remarks</th>
          </tr>
        </thead>
        <tbody>
          ${model.executionRows
            .map(
              (r, idx) => `
              <tr>
                <td>${escapeHtml(r.workPackage)}</td>
                <td><input data-erow="${idx}" data-field="plannedStartDate" value="${escapeHtml(r.plannedStartDate)}" /></td>
                <td><input data-erow="${idx}" data-field="plannedCompletionDate" value="${escapeHtml(r.plannedCompletionDate)}" /></td>
                <td><input data-erow="${idx}" data-field="latestStartDate" value="${escapeHtml(r.latestStartDate)}" /></td>
                <td><input data-erow="${idx}" data-field="latestCompletionDate" value="${escapeHtml(r.latestCompletionDate)}" /></td>
                <td><input type="number" min="0" data-erow="${idx}" data-field="plannedToBeExecuted" value="${r.plannedToBeExecuted}" /></td>
                <td>
                  <select data-erow="${idx}" data-field="ragOverride">
                    <option value="" ${!r.ragOverride ? 'selected' : ''}>Auto (${r.autoRag})</option>
                    <option value="GREEN" ${r.ragOverride === 'GREEN' ? 'selected' : ''}>GREEN</option>
                    <option value="AMBER" ${r.ragOverride === 'AMBER' ? 'selected' : ''}>AMBER</option>
                    <option value="RED" ${r.ragOverride === 'RED' ? 'selected' : ''}>RED</option>
                  </select>
                </td>
                <td><input data-erow="${idx}" data-field="remarks" value="${escapeHtml(r.remarks)}" /></td>
              </tr>`
            )
            .join('')}
        </tbody>
      </table>`;

    const defs = model.openCriticalHighDefects || [];
    $('editDefectsContainer').innerHTML =
      defs.length === 0
        ? '<span class="muted">No open Critical/High defects.</span>'
        : `
          <table class="mini-edit-table">
            <thead>
              <tr>
                <th style="width:115px;">JIRA ID</th>
                <th>Summary</th>
                <th style="width:115px;">ETA Fix</th>
                <th>Remarks</th>
              </tr>
            </thead>
            <tbody>
              ${defs
                .map(
                  (d, idx) => `
                  <tr>
                    <td><strong>${escapeHtml(d.key)}</strong></td>
                    <td>${escapeHtml(d.summary)}</td>
                    <td><input data-drow="${idx}" data-field="etaFix" value="${escapeHtml(d.etaFix)}" placeholder="e.g. 25/Oct/2026" /></td>
                    <td><input data-drow="${idx}" data-field="remarks" value="${escapeHtml(d.remarks)}" placeholder="Add remark..." /></td>
                  </tr>`
                )
                .join('')}
            </tbody>
          </table>`;
  }

  function applyInlineEditsToModel(model) {
    if (!model) return model;

    model.highlights = $('editHighlightsTextarea').value.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
    model.meta.highlightsEdited = true;
    model.meta.footnote = $('editFootnoteInput').value.trim();
    model.meta.overallRagOverride = $('editOverallRagSelect').value || null;

    if (model.meta.reportType === 'WSR') {
      model.wsrSummary.accomplishments = $('editWsrAccomplishments').value.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
      model.wsrSummary.nextWeekPlan = $('editWsrNextWeek').value.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
      model.wsrSummary.risks = $('editWsrRisks').value.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
    }

    document.querySelectorAll('[data-erow]').forEach(input => {
      const row = model.executionRows[Number(input.dataset.erow)];
      if (!row) return;
      const field = input.dataset.field;
      if (field === 'plannedToBeExecuted') row[field] = Number(input.value) || 0;
      else if (field === 'ragOverride') row[field] = input.value || null;
      else row[field] = input.value.trim();
    });

    document.querySelectorAll('[data-drow]').forEach(input => {
      const def = model.openCriticalHighDefects[Number(input.dataset.drow)];
      if (def) def[input.dataset.field] = input.value.trim();
    });

    return window.ReportEngine.recalculateModel(model);
  }

  function fillFormFromSampleMeta(m) {
    Object.entries({
      reportDate: m.reportDate, asOfTime: m.asOfTime, weekStartDate: m.weekStartDate, weekEndDate: m.weekEndDate,
      senderName: m.senderName, programCode: m.programCode, programShortName: m.programShortName,
      workstream: m.workstream, releaseLabel: m.releaseLabel, bannerTitle: m.bannerTitle,
      testPhaseLabel: m.testPhaseLabel, testPhaseFeature: m.testPhaseFeature, featureHeading: m.featureHeading,
      plannedStartDate: m.plannedStartDate, plannedEndDate: m.plannedEndDate,
      actualStartDate: m.actualStartDate, actualEndDate: m.actualEndDate || '', footnoteInput: m.footnote
    }).forEach(([id, val]) => { if ($(id)) $(id).value = val; });
  }

  function renderCyclesList(container, cycles) {
    if (!cycles || cycles.length === 0) {
      container.innerHTML = '<span class="muted">No Zephyr cycles found for the selected Fix Version(s). Pick another Fix Version or switch to ZQL.</span>';
      return;
    }
    container.innerHTML = cycles
      .map(c => `
        <label class="cycle-item">
          <input type="checkbox" class="cycle-checkbox" value="${escapeHtml(c._compositeKey)}" checked />
          <div>
            <strong>${escapeHtml(c.name)}</strong>
            <div class="cycle-meta">${c.versionName ? `${escapeHtml(c.versionName)} • ` : ''}ID: ${escapeHtml(c.id)}${c.totalExecutions ? ` • ${c.totalExecutions} execs` : ''}${c.startDate || c.endDate ? ` • ${escapeHtml(c.startDate || '?')} → ${escapeHtml(c.endDate || '?')}` : ''}</div>
          </div>
        </label>`)
      .join('');
  }

  return {
    $,
    escapeHtml,
    showToast,
    setPill,
    appendLog,
    clearLog,
    todayIso,
    populateSelect,
    populateInlineEditor,
    applyInlineEditsToModel,
    fillFormFromSampleMeta,
    renderCyclesList
  };
})();
