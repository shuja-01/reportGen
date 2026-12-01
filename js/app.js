/**
 * Main UI Controller for DSR & WSR Status Report Generator.
 * Handles Step 1 (Auth/Metadata), Step 2 (Jira/Zephyr Fetch), and Step 3 (Preview & Exports).
 */

(function () {
  const Client = window.JiraZephyrClient;
  const Engine = window.ReportEngine;
  const Renderer = window.ReportRenderer;
  const Export = window.ExportUtils;
  const UI = window.AppEditor;
  const Form = window.AppForm;
  const { $, escapeHtml, showToast, setPill, appendLog, clearLog, todayIso, populateSelect } = UI;

  let currentReportType = 'DSR';
  let loadedCycles = [];
  let projectDefectTypes = ['Defect'];
  let currentModel = null;
  let currentEmailHtml = '';
  let currentPlainText = '';
  let subjectManuallyEdited = false;
  let bannerManuallyEdited = false;
  let defectJqlManuallyEdited = false;

  const syncTitleSubject = () =>
    Form.updateAutoTitleAndSubject({ currentReportType, bannerManuallyEdited, subjectManuallyEdited });

  function setReportType(type) {
    currentReportType = type === 'WSR' ? 'WSR' : 'DSR';
    const isWsr = currentReportType === 'WSR';
    $('modeDsrBtn').classList.toggle('active', !isWsr);
    $('modeWsrBtn').classList.toggle('active', isWsr);
    $('asOfTimeWrap').classList.toggle('hidden', isWsr);
    $('weekStartWrap').classList.toggle('hidden', !isWsr);
    $('weekEndWrap').classList.toggle('hidden', !isWsr);

    if (isWsr && !$('weekStartDate').value) {
      $('weekStartDate').value = todayIso(-6);
      $('weekEndDate').value = $('reportDate').value || todayIso();
    }

    subjectManuallyEdited = false;
    syncTitleSubject();

    if (currentModel) {
      currentModel.meta.reportType = currentReportType;
      currentModel.meta.weekStartDate = $('weekStartDate').value;
      currentModel.meta.weekEndDate = $('weekEndDate').value;
      currentModel.meta.emailSubject = $('emailSubject').value.trim();
      currentModel.wsrSummary.weekStartLabel = Engine.formatDDMMMYYYY($('weekStartDate').value);
      currentModel.wsrSummary.weekEndLabel = Engine.formatDDMMMYYYY($('weekEndDate').value);
      renderCurrentReport();
    }
  }

  function renderCurrentReport() {
    if (!currentModel) return;
    $('generatedSubjectBox').value = Renderer.buildEmailSubject(currentModel);
    currentEmailHtml = Renderer.renderEmailHtml(currentModel);
    currentPlainText = Renderer.renderPlainText(currentModel);
    $('reportPreviewContainer').innerHTML = currentEmailHtml;
    UI.populateInlineEditor(currentModel);
  }

  function onConnectedUiUpdate(info) {
    setPill('jiraPill', 'jiraStatusText', `Jira: ${info.displayName || info.username}`, 'ok');
    setPill(
      'zephyrPill',
      'zephyrStatusText',
      info.zephyrAvailable ? 'Zephyr: Connected' : 'Zephyr: Check Cycle/ZQL',
      info.zephyrAvailable ? 'ok' : 'warn'
    );
    $('disconnectBtn').classList.remove('hidden');
    if (info.baseUrl) $('jiraUrl').value = info.baseUrl;
    if (!$('senderName').value) $('senderName').value = info.displayName || info.username || '';
    $('loadCyclesBtn').disabled = false;
  }

  async function loadJiraMetadataIntoUi() {
    const fb = $('connectFeedback');
    fb.className = 'status-msg';
    try {
      const meta = await Client.loadMetadata(msg => { fb.textContent = msg; });
      const projSelect = $('jiraProjectSelect');
      projSelect.innerHTML =
        '<option value="">-- Select Jira Project --</option>' +
        meta.projects
          .map(p => `<option value="${escapeHtml(p.id)}" data-key="${escapeHtml(p.key)}">${escapeHtml(`${p.key} — ${p.name}`)}</option>`)
          .join('');
      projSelect.disabled = meta.projects.length === 0;

      populateSelect($('programProjectSelect'), meta.programProjects, { defaultLabel: 'All / Optional Program/Project' });
      $('programProjectSelect').disabled = false;
      populateSelect($('applicationFilterSelect'), meta.applications, { defaultLabel: 'All Applications' });
      $('applicationFilterSelect').disabled = false;

      fb.className = 'status-msg ok';
      fb.textContent = `Connected! Loaded ${meta.projects.length} projects, ${meta.programProjects.length} programs, ${meta.applications.length} applications.`;
    } catch (err) {
      fb.className = 'status-msg error';
      fb.textContent = `Connected, but metadata load had warnings: ${err.message}`;
    }
  }

  async function initApp() {
    $('reportDate').value = todayIso();
    $('plannedStartDate').value = todayIso(-14);
    $('plannedEndDate').value = todayIso(7);
    $('actualStartDate').value = todayIso(-14);
    $('weekStartDate').value = todayIso(-6);
    $('weekEndDate').value = todayIso();

    const status = await Client.detectMode();
    if (status.proxyActive) {
      setPill('modePill', 'modeText', 'Local Proxy Active (CORS-Safe)', 'ok');
      $('corsBanner').classList.add('hidden');
    } else {
      setPill('modePill', 'modeText', 'Direct Browser Mode', 'warn');
      $('corsBanner').classList.remove('hidden');
    }
    if (status.defaultJiraUrl && !$('jiraUrl').value) $('jiraUrl').value = status.defaultJiraUrl;

    if (status.connected && status.user) {
      onConnectedUiUpdate({ ...status.user, zephyrAvailable: true });
      await loadJiraMetadataIntoUi();
    }
  }

  async function handleConnect() {
    const baseUrl = $('jiraUrl').value.trim();
    const authType = $('authType').value;
    const username = $('jiraUser').value.trim();
    const secret = $('jiraSecret').value;
    const fb = $('connectFeedback');

    if (!baseUrl || !secret) {
      fb.className = 'status-msg error';
      fb.textContent = 'Please enter Jira Base URL and PAT / Password.';
      return;
    }
    if (authType !== 'bearer' && !username) {
      fb.className = 'status-msg error';
      fb.textContent = 'Login ID / Username is required for Basic or Cloud auth.';
      return;
    }

    const btn = $('connectBtn');
    btn.disabled = true;
    btn.textContent = '⏳ Connecting...';
    fb.className = 'status-msg';
    fb.textContent = 'Verifying credentials against Jira & Zephyr...';

    try {
      const res = await Client.connect({ baseUrl, username, secret, authType });
      $('jiraSecret').value = '';
      onConnectedUiUpdate(res);
      await loadJiraMetadataIntoUi();
      showToast(`Connected as ${res.displayName}`, 'ok');
    } catch (err) {
      setPill('jiraPill', 'jiraStatusText', 'Jira: Connection Failed', 'warn');
      fb.className = 'status-msg error';
      fb.textContent = err.message;
      showToast('Jira connection failed', 'err');
    } finally {
      btn.disabled = false;
      btn.textContent = '⚡ Connect & Verify Jira + Zephyr';
    }
  }

  async function handleDisconnect() {
    await Client.disconnect();
    setPill('jiraPill', 'jiraStatusText', 'Jira: Disconnected', 'neutral');
    setPill('zephyrPill', 'zephyrStatusText', 'Zephyr: Not Verified', 'neutral');
    $('disconnectBtn').classList.add('hidden');
    $('connectFeedback').textContent = 'Disconnected. Credentials cleared from memory.';
    $('jiraProjectSelect').disabled = true;
    $('fixVersionSelect').disabled = true;
    $('loadCyclesBtn').disabled = true;
    showToast('Disconnected & credentials cleared', 'ok');
  }

  let projectReqSeq = 0;
  let cycleReqSeq = 0;

  async function handleProjectChange() {
    const seq = ++projectReqSeq;
    cycleReqSeq += 1; // Cancel any in-flight cycle loads from previous project
    loadedCycles = [];
    Client.clearCycleCache?.();

    const sel = $('jiraProjectSelect');
    const projectId = sel.value;
    const projectKey = sel.selectedOptions[0]?.dataset?.key || '';
    const versionSelect = $('fixVersionSelect');
    const cycleBox = $('cyclesListContainer');
    projectDefectTypes = ['Defect'];
    Form.updateAutoDefectJql(defectJqlManuallyEdited, projectDefectTypes);

    if (!projectId || !projectKey) {
      versionSelect.innerHTML = '<option value="-1">Unscheduled / All (-1)</option>';
      versionSelect.dataset.loading = '0';
      versionSelect.disabled = true;
      window.SearchableSelect?.refresh(versionSelect);
      cycleBox.textContent = 'Select a Jira Project and Fix Version(s) to load Zephyr Test Cycles.';
      return;
    }

    versionSelect.dataset.loading = '1';
    versionSelect.disabled = true;
    versionSelect.innerHTML = '<option value="-1">Loading versions...</option>';
    window.SearchableSelect?.refresh(versionSelect);
    cycleBox.textContent = 'Loading project versions...';

    let versionCount = 0;
    try {
      const versions = await Client.getProjectVersions(projectKey);
      if (seq !== projectReqSeq) return;
      versionCount = versions.length;
      versionSelect.innerHTML =
        '<option value="-1">Unscheduled / All (-1)</option>' +
        versions
          .map(v => `<option value="${escapeHtml(v.id)}" data-name="${escapeHtml(v.name)}">${escapeHtml(v.name)}${v.releaseDate ? ` (${escapeHtml(v.releaseDate)})` : ''}</option>`)
          .join('');
    } catch (err) {
      if (seq !== projectReqSeq) return;
      versionSelect.innerHTML = '<option value="-1">Unscheduled / All (-1)</option>';
      showToast(`Could not load versions: ${err.message}`, 'err');
    } finally {
      if (seq === projectReqSeq) {
        versionSelect.dataset.loading = '0';
        versionSelect.disabled = false;
        window.SearchableSelect?.refresh(versionSelect);
      }
    }

    if (seq !== projectReqSeq) return;
    cycleBox.innerHTML = `<span class="muted">Loaded ${versionCount} version(s). Select one or more Fix Version(s) above (or "Unscheduled / All (-1)") to load related Zephyr Test Cycles.</span>`;

    // Detect valid defect issue types sequentially (avoids hitting Jira rate limit alongside /versions)
    Client.getProjectDetails(projectKey).then(proj => {
      if (seq !== projectReqSeq) return;
      const types = (proj?.issueTypes || [])
        .map(it => String(it?.name || '').trim())
        .filter(n => /\b(defect|bug)\b/i.test(n));
      if (types.length > 0) {
        projectDefectTypes = [...new Set(types)];
        Form.updateAutoDefectJql(defectJqlManuallyEdited, projectDefectTypes);
      }
    });
  }

  async function handleLoadCycles({ forceRefresh = false } = {}) {
    const seq = ++cycleReqSeq;
    const projectId = $('jiraProjectSelect').value;
    const container = $('cyclesListContainer');
    if (!projectId) { container.textContent = 'Select a Jira Project first.'; return; }

    const selectedVersionOpts = Array.from($('fixVersionSelect').selectedOptions).filter(o => o.value !== '');
    if (selectedVersionOpts.length === 0) {
      loadedCycles = [];
      container.innerHTML = '<span class="muted">Select one or more Fix Version(s) above (or "Unscheduled / All (-1)") to load related Zephyr Test Cycles.</span>';
      return;
    }

    const versionsToLoad = selectedVersionOpts.map(o => ({ id: o.value, name: o.dataset.name || o.textContent.trim() }));
    container.textContent = `Loading Zephyr test cycles for ${versionsToLoad.length} selected version(s)...`;
    try {
      const combined = [];
      const seenKeys = new Set();

      for (let i = 0; i < versionsToLoad.length; i++) {
        if (seq !== cycleReqSeq) return;
        const ver = versionsToLoad[i];
        const list = await Client.getZephyrCycles(projectId, ver.id, { forceRefresh });
        if (seq !== cycleReqSeq) return;
        for (const c of list) {
          const compositeKey = `${c.id}::${ver.id}`;
          if (seenKeys.has(compositeKey)) continue;
          seenKeys.add(compositeKey);
          combined.push({ ...c, versionId: ver.id, versionName: c.versionName || ver.name, _compositeKey: compositeKey });
        }
        if (i + 1 < versionsToLoad.length) await Client.sleep(200);
      }

      if (seq !== cycleReqSeq) return;
      loadedCycles = combined;
      UI.renderCyclesList(container, loadedCycles);
    } catch (err) {
      if (seq !== cycleReqSeq) return;
      container.innerHTML = `<span style="color:#b91c1c;">Failed to load Zephyr cycles: ${escapeHtml(err.message)}.</span>`;
    }
  }

  async function handleGenerateLiveReport() {
    const missing = Form.validateMandatoryFields(currentReportType);
    if (missing.length > 0) {
      $('fetchStatusText').className = 'status-msg error';
      $('fetchStatusText').textContent = `Missing mandatory fields: ${missing.join(', ')}`;
      showToast('Please fill all mandatory fields highlighted in red', 'err');
      return;
    }

    const btn = $('generateReportBtn');
    btn.disabled = true;
    btn.textContent = '⏳ Fetching Jira & Zephyr Data...';
    $('fetchStatusText').className = 'status-msg';
    $('fetchStatusText').textContent = 'Fetching live data...';
    clearLog();

    try {
      const meta = Form.collectFormMeta(currentReportType);
      const projectId = $('jiraProjectSelect').value;
      const versionId = $('fixVersionSelect').value || '-1';
      const sourceMode = $('zephyrSourceMode').value;

      let executions = [];
      let testCaseIssues = [];
      let selectedCycles = [];

      if (sourceMode === 'cycles') {
        const checkedKeys = Array.from(document.querySelectorAll('.cycle-checkbox:checked')).map(cb => cb.value);
        selectedCycles = loadedCycles.filter(c => checkedKeys.includes(c._compositeKey || c.id));
        const projectKey = $('jiraProjectSelect').selectedOptions[0]?.dataset?.key || '';
        appendLog(`Step 1/4: Fetching Zephyr executions from ${selectedCycles.length} cycle(s)...`);
        for (const cyc of selectedCycles) {
          const cycExecs = await Client.getZephyrExecutionsByCycle({
            cycleId: cyc.id,
            cycleName: cyc.name,
            projectId,
            projectKey,
            versionId: cyc.versionId || versionId,
            onLog: appendLog,
            onProgress: (l, t) => { $('fetchStatusText').textContent = `Cycle "${cyc.name}": ${l}${t ? `/${t}` : ''}...`; }
          });
          executions.push(...cycExecs);
          appendLog(`  • Cycle "${cyc.name}" (${cyc.versionName || cyc.versionId}): ${cycExecs.length} executions.`);
        }
      } else if (sourceMode === 'zql') {
        appendLog('Step 1/4: Searching Zephyr executions via ZQL...');
        executions = await Client.searchZephyrByZql({
          zqlQuery: $('zqlQueryInput').value.trim(),
          zqlEndpoint: $('zqlEndpointInput').value.trim(),
          onProgress: (l, t) => { $('fetchStatusText').textContent = `ZQL: ${l}${t ? `/${t}` : ''}...`; }
        });
        appendLog(`  • Retrieved ${executions.length} executions.`);
      } else {
        appendLog('Step 1/4: Fetching Test Cases directly from Jira...');
        const res = await Client.searchJiraIssues($('tcFallbackJql').value.trim(), null, {
          onProgress: (l, t) => { $('fetchStatusText').textContent = `Jira Test Cases: ${l}/${t}...`; }
        });
        testCaseIssues = res.issues;
        appendLog(`  • Retrieved ${testCaseIssues.length} Jira Test Cases.`);
      }

      if (executions.length > 0) {
        const tcKeys = [...new Set(executions.map(e => e.issueKey || e.key).filter(Boolean))];
        appendLog(`Step 2/4: Enriching ${tcKeys.length} Jira Test Cases & linked Stories...`);
        testCaseIssues = await Client.fetchJiraIssuesByKeys(tcKeys, null, (l, t) => {
          $('fetchStatusText').textContent = `Jira Test Cases: ${l}/${t}...`;
        });
      }

      const onlyLinked = Boolean($('onlyLinkedDefectsChk')?.checked);
      const defectJql = $('defectJqlInput').value.trim();
      let defectIssues = [];
      if (!onlyLinked && defectJql) {
        appendLog('Step 3/4: Fetching Jira Defects...');
        const defRes = await Client.searchJiraIssues(defectJql, null, {
          onProgress: (l, t) => { $('fetchStatusText').textContent = `Jira Defects: ${l}/${t}...`; }
        });
        defectIssues = defRes.issues;
        appendLog(`  • Retrieved ${defectIssues.length} Jira Defects.`);
      } else if (onlyLinked) {
        appendLog('Step 3/4: Fetching only defects linked to selected Cycles & Test Cases...');
      }

      const existingKeys = new Set(defectIssues.map(d => d.key));
      const extraKeys = Form.collectLinkedDefectKeys(executions, testCaseIssues).filter(k => !existingKeys.has(k));
      if (extraKeys.length > 0) {
        appendLog(`  • Fetching ${extraKeys.length} execution/test-case linked defect(s)...`);
        defectIssues.push(...(await Client.fetchJiraIssuesByKeys(extraKeys)));
      }

      appendLog('Step 4/4: Aggregating metrics and rendering Outlook HTML...');
      currentModel = Engine.buildReportModel({
        meta, executions, testCaseIssues, defectIssues,
        cycles: selectedCycles,
        statusMap: Client.state.zephyrStatusMap,
        dynamicFieldIds: Client.state.dynamicFieldIds
      });

      renderCurrentReport();
      $('step3Card').classList.remove('hidden');
      $('step3Card').scrollIntoView({ behavior: 'smooth', block: 'start' });
      $('fetchStatusText').className = 'status-msg ok';
      $('fetchStatusText').textContent = `Done! ${currentModel.executionRows.length} stories/workpackages, ${currentModel.allDefectsCount} defects.`;
      appendLog('Report generation completed.');
      showToast('Status report generated!', 'ok');
    } catch (err) {
      appendLog(`ERROR: ${err.message}`);
      $('fetchStatusText').className = 'status-msg error';
      $('fetchStatusText').textContent = `Failed: ${err.message}`;
      showToast(`Report generation failed: ${err.message}`, 'err');
    } finally {
      btn.disabled = false;
      btn.textContent = '🚀 Fetch Jira & Zephyr Data and Generate Report';
    }
  }

  function handleLoadSamplePreview() {
    const sample = window.SAMPLE_REPORT_DATA;
    if (!sample) return;
    UI.fillFormFromSampleMeta(sample.meta);
    subjectManuallyEdited = false;
    bannerManuallyEdited = true;
    syncTitleSubject();
    currentModel = JSON.parse(JSON.stringify(sample.model));
    currentModel.meta.reportType = currentReportType;
    currentModel.meta.emailSubject = $('emailSubject').value.trim();
    renderCurrentReport();
    $('step3Card').classList.remove('hidden');
    $('step3Card').scrollIntoView({ behavior: 'smooth', block: 'start' });
    showToast(`Loaded ${currentReportType} sample preview!`, 'ok');
  }

  function bindEvents() {
    $('authType').addEventListener('change', () => $('userReqStar').classList.toggle('hidden', $('authType').value === 'bearer'));
    $('connectBtn').addEventListener('click', handleConnect);
    $('disconnectBtn').addEventListener('click', handleDisconnect);
    $('loadSampleBtn').addEventListener('click', handleLoadSamplePreview);
    $('toggleStep1Btn').addEventListener('click', () => { $('toggleStep1Btn').textContent = $('step1Body').classList.toggle('hidden') ? 'Show' : 'Hide'; });
    $('toggleStep2Btn').addEventListener('click', () => { $('toggleStep2Btn').textContent = $('step2Body').classList.toggle('hidden') ? 'Show' : 'Hide'; });
    $('modeDsrBtn').addEventListener('click', () => setReportType('DSR'));
    $('modeWsrBtn').addEventListener('click', () => setReportType('WSR'));

    ['programCode', 'programShortName', 'workstream', 'releaseLabel', 'testPhaseLabel', 'reportDate', 'weekStartDate', 'weekEndDate']
      .forEach(id => $(id).addEventListener('input', syncTitleSubject));
    $('bannerTitle').addEventListener('input', () => { bannerManuallyEdited = Boolean($('bannerTitle').value.trim()); });
    $('emailSubject').addEventListener('input', () => { subjectManuallyEdited = Boolean($('emailSubject').value.trim()); });
    $('defectJqlInput').addEventListener('input', () => { defectJqlManuallyEdited = Boolean($('defectJqlInput').value.trim()); });

    $('jiraProjectSelect').addEventListener('change', handleProjectChange);
    let cycleDebounceTimer = null;
    $('fixVersionSelect').addEventListener('change', () => {
      clearTimeout(cycleDebounceTimer);
      cycleDebounceTimer = setTimeout(() => handleLoadCycles({ forceRefresh: false }), 450);
    });
    $('programProjectSelect').addEventListener('change', () => { defectJqlManuallyEdited = false; Form.updateAutoDefectJql(false, projectDefectTypes); });
    $('applicationFilterSelect').addEventListener('change', () => { defectJqlManuallyEdited = false; Form.updateAutoDefectJql(false, projectDefectTypes); });
    $('loadCyclesBtn').addEventListener('click', () => handleLoadCycles({ forceRefresh: true }));
    $('selectAllCyclesBtn').addEventListener('click', () => {
      document.querySelectorAll('.cycle-item:not(.hidden) .cycle-checkbox').forEach(cb => { cb.checked = true; });
    });
    $('clearAllCyclesBtn').addEventListener('click', () => {
      document.querySelectorAll('.cycle-item:not(.hidden) .cycle-checkbox').forEach(cb => { cb.checked = false; });
    });
    $('cycleSearchInput').addEventListener('input', e => {
      const q = e.target.value.trim().toLowerCase();
      document.querySelectorAll('.cycle-item').forEach(item => {
        item.classList.toggle('hidden', Boolean(q && !item.textContent.toLowerCase().includes(q)));
      });
    });
    $('zephyrSourceMode').addEventListener('change', () => {
      const mode = $('zephyrSourceMode').value;
      $('cyclesSourceBox').classList.toggle('hidden', mode !== 'cycles');
      $('zqlSourceBox').classList.toggle('hidden', mode !== 'zql');
      $('jiraOnlySourceBox').classList.toggle('hidden', mode !== 'jira_only');
    });

    $('generateReportBtn').addEventListener('click', handleGenerateLiveReport);
    $('toggleEditorBtn').addEventListener('click', () => $('inlineEditorPanel').classList.toggle('hidden'));
    $('closeEditorBtn').addEventListener('click', () => $('inlineEditorPanel').classList.add('hidden'));
    $('applyEditsBtn').addEventListener('click', () => {
      UI.applyInlineEditsToModel(currentModel);
      renderCurrentReport();
      showToast('Report updated!', 'ok');
    });

    $('copyEmailBtn').addEventListener('click', async () => {
      if (!currentEmailHtml) return;
      try {
        await Export.copyRichReport(currentEmailHtml, currentPlainText, $('reportPreviewContainer'));
        showToast('Report copied! Press Ctrl+V in Outlook/Gmail to paste.', 'ok');
      } catch (err) { showToast(`Copy failed: ${err.message}`, 'err'); }
    });
    $('copySubjectBtn').addEventListener('click', async () => {
      const ok = await Export.copyPlainText($('generatedSubjectBox').value);
      showToast(ok ? 'Email subject copied!' : 'Could not copy subject', ok ? 'ok' : 'err');
    });
    $('downloadHtmlBtn').addEventListener('click', () => currentEmailHtml && showToast(`Downloaded ${Export.downloadHtml($('generatedSubjectBox').value, currentEmailHtml)}`, 'ok'));
    $('downloadExcelBtn').addEventListener('click', () => currentEmailHtml && showToast(`Downloaded ${Export.downloadExcel($('generatedSubjectBox').value, currentEmailHtml)}`, 'ok'));
    $('downloadJsonBtn').addEventListener('click', () => currentModel && showToast(`Downloaded ${Export.downloadJson($('generatedSubjectBox').value, currentModel)}`, 'ok'));
    $('printReportBtn').addEventListener('click', () => window.print());
  }

  document.addEventListener('DOMContentLoaded', () => { bindEvents(); initApp(); });
})();
