/**
 * Jira & Zephyr Data Query Methods (Metadata, Versions, Cycles, Folders, Executions, ZQL, JQL).
 * Extends window.JiraZephyrClient defined in api-transport.js.
 */

(function () {
  const Client = window.JiraZephyrClient;
  const CFG = window.REPORT_CONFIG;
  const { state, request, sleep, getSearchFieldList } = Client;

  function extractExecutionBatch(data) {
    if (!data) return [];
    if (Array.isArray(data)) return data;
    if (Array.isArray(data.executions)) return data.executions;
    if (Array.isArray(data.executionList)) return data.executionList;
    if (Array.isArray(data.execution)) return data.execution;
    if (Array.isArray(data.searchObjectList)) return data.searchObjectList;
    return [];
  }

  async function loadMetadata(onStatus) {
    const report = msg => {
      if (typeof onStatus === 'function') onStatus(msg);
    };

    report('Loading Jira projects...');
    let projects = [];
    try {
      const rawProjects = await request('/rest/api/latest/project');
      if (Array.isArray(rawProjects)) {
        projects = rawProjects
          .map(p => ({ id: String(p.id), key: String(p.key), name: String(p.name || p.key) }))
          .sort((a, b) => a.key.localeCompare(b.key));
      }
    } catch {
      projects = [];
    }
    state.allProjects = projects;

    async function loadFieldOptions(numericId) {
      try {
        const res = await request(
          `/rest/api/latest/customFields/${numericId}/options?maxResults=1000&useAllContexts=true&sortByOptionName=true`
        );
        return (res?.options || [])
          .filter(o => o && o.value && !o.disabled)
          .map(o => String(o.value).trim());
      } catch {
        return [];
      }
    }

    report('Loading Program/Project options...');
    await sleep(300);
    const programProjects = [...new Set(await loadFieldOptions(CFG.METADATA_OPTION_FIELD_IDS.programProject))].sort();

    report('Loading Domain & Application options...');
    await sleep(300);
    const domains = [...new Set(await loadFieldOptions(CFG.METADATA_OPTION_FIELD_IDS.domain))].sort();

    await sleep(300);
    const tcApps = await loadFieldOptions(CFG.METADATA_OPTION_FIELD_IDS.testCaseApplication);
    await sleep(300);
    const defectApps = await loadFieldOptions(CFG.METADATA_OPTION_FIELD_IDS.defectApplication);
    const applications = [...new Set([...tcApps, ...defectApps])].sort();

    return { projects, programProjects, domains, applications };
  }

  async function getProjectDetails(projectKey) {
    if (!projectKey) return null;
    try {
      return await request(`/rest/api/latest/project/${encodeURIComponent(projectKey)}`);
    } catch {
      return null;
    }
  }

  async function getProjectVersions(projectKey) {
    if (!projectKey) return [];
    const data = await request(`/rest/api/latest/project/${encodeURIComponent(projectKey)}/versions`);
    const list = Array.isArray(data)
      ? data
      : Array.isArray(data?.values)
        ? data.values
        : [];
    return list
      .map(v => ({
        id: String(v.id),
        name: String(v.name || ''),
        released: Boolean(v.released),
        archived: Boolean(v.archived),
        startDate: v.startDate || '',
        releaseDate: v.releaseDate || ''
      }))
      .filter(v => !v.archived)
      .sort((a, b) => (b.releaseDate || '').localeCompare(a.releaseDate || '') || a.name.localeCompare(b.name));
  }

  const cycleCache = new Map();

  function clearCycleCache() {
    cycleCache.clear();
  }

  async function getZephyrCycles(projectId, versionId = '-1', { forceRefresh = false } = {}) {
    const vid = String(versionId || '-1');
    const cacheKey = `${projectId}::${vid}`;
    if (!forceRefresh && cycleCache.has(cacheKey)) {
      return cycleCache.get(cacheKey).map(c => ({ ...c }));
    }

    const data = await request(
      `/rest/zapi/latest/cycle?projectId=${encodeURIComponent(projectId)}&versionId=${encodeURIComponent(vid)}`
    );

    const cycles = [];
    const seen = new Set();

    // If Zephyr nests response by versionId key (e.g. { "48614": [...] }), target ONLY the requested vid
    const rootSource =
      data && typeof data === 'object' && !Array.isArray(data) && Array.isArray(data[vid])
        ? data[vid]
        : data;

    function extractFromObj(obj) {
      if (!obj || typeof obj !== 'object') return;
      if (Array.isArray(obj)) {
        obj.forEach(item => extractFromObj(item));
        return;
      }
      for (const [key, val] of Object.entries(obj)) {
        if (key === 'recordsCount') continue;
        // Skip nested arrays belonging to OTHER versionIds
        if (Array.isArray(val)) {
          if (/^-?\d+$/.test(key) && key !== vid) continue;
          val.forEach(entry => {
            if (entry && typeof entry === 'object') extractFromObj(entry);
          });
          continue;
        }
        if (val && typeof val === 'object' && val.name) {
          const cid = String(val.id ?? key);
          const itemVid = val.versionId != null ? String(val.versionId) : vid;
          // Strictly keep ONLY cycles matching the requested versionId (and drop Ad hoc -1 when a real version is selected)
          if (itemVid !== vid) continue;
          if (vid !== '-1' && cid === '-1') continue;

          if (!seen.has(cid)) {
            seen.add(cid);
            cycles.push({
              id: cid,
              name: String(val.name),
              description: val.description || '',
              build: val.build || '',
              environment: val.environment || '',
              startDate: val.startDate || '',
              endDate: val.endDate || '',
              versionId: vid,
              versionName: val.versionName || '',
              projectId: String(val.projectId || projectId),
              totalExecutions: Number(val.totalExecutions || 0)
            });
          }
        }
      }
    }

    extractFromObj(rootSource);
    cycles.sort((a, b) => a.name.localeCompare(b.name));
    cycleCache.set(cacheKey, cycles);
    return cycles.map(c => ({ ...c }));
  }

  async function getZephyrFolders(cycleId, projectId, versionId = '-1') {
    try {
      const data = await request(
        `/rest/zapi/latest/cycle/${encodeURIComponent(cycleId)}/folders` +
        `?projectId=${encodeURIComponent(projectId)}&versionId=${encodeURIComponent(versionId || '-1')}`
      );
      const list = Array.isArray(data)
        ? data
        : Array.isArray(data?.folders)
          ? data.folders
          : [];
      return list.map(f => ({
        id: String(f.folderId || f.id),
        name: String(f.folderName || f.name || 'Unnamed Folder'),
        totalExecutions: Number(f.totalExecutions || 0)
      }));
    } catch {
      return [];
    }
  }

  async function fetchExecutionPages({ cycleId, projectId, versionId = '-1', folderId = '', onProgress }) {
    const executions = [];
    const limit = 100;
    let offset = 0;
    let totalCount = null;

    for (let guard = 0; guard < 200; guard++) {
      let endpoint =
        `/rest/zapi/latest/execution?cycleId=${encodeURIComponent(cycleId)}` +
        `&projectId=${encodeURIComponent(projectId)}&versionId=${encodeURIComponent(versionId || '-1')}` +
        `&offset=${offset}&limit=${limit}`;
      if (folderId) endpoint += `&folderId=${encodeURIComponent(folderId)}`;

      const data = await request(endpoint);
      const batch = extractExecutionBatch(data);
      if (data?.recordsCount != null) totalCount = Number(data.recordsCount);
      else if (data?.totalCount != null) totalCount = Number(data.totalCount);
      if (batch.length === 0) break;

      executions.push(...batch);
      offset += batch.length;
      if (typeof onProgress === 'function') onProgress(executions.length, totalCount);
      if ((totalCount !== null && executions.length >= totalCount) || (batch.length < limit && totalCount === null)) break;
      await sleep(160);
    }
    return executions;
  }

  /**
   * Fetches executions for a Zephyr Cycle, including nested Folders inside the cycle,
   * and falls back to ZQL cycleName search if direct cycle/folder endpoints return 0.
   */
  async function getZephyrExecutionsByCycle({
    cycleId,
    cycleName = '',
    projectId,
    projectKey = '',
    versionId = '-1',
    folderId = '',
    onProgress,
    onLog
  }) {
    const log = msg => { if (typeof onLog === 'function') onLog(msg); };
    const seenIds = new Set();
    const collected = [];

    const addUnique = (items, extra = {}) => {
      for (const ex of items) {
        const uid = String(ex.id || `${ex.issueKey || ex.issueId}-${ex.cycleId || cycleId}-${ex.folderId || extra.folderId || ''}`);
        if (seenIds.has(uid)) continue;
        seenIds.add(uid);
        collected.push({
          ...ex,
          cycleId: ex.cycleId || cycleId,
          cycleName: ex.cycleName || cycleName,
          folderId: ex.folderId || extra.folderId || '',
          folderName: ex.folderName || extra.folderName || ''
        });
      }
    };

    // 1. Fetch direct cycle executions
    const rootExecs = await fetchExecutionPages({ cycleId, projectId, versionId, folderId, onProgress });
    addUnique(rootExecs);

    // 2. If no specific folderId was requested, also inspect Zephyr Folders inside this cycle
    if (!folderId && String(cycleId) !== '-1') {
      const folders = await getZephyrFolders(cycleId, projectId, versionId);
      if (folders.length > 0) {
        log(`  • Found ${folders.length} folder(s) inside "${cycleName || cycleId}". Fetching folder executions...`);
        for (const folder of folders) {
          const fExecs = await fetchExecutionPages({
            cycleId,
            projectId,
            versionId,
            folderId: folder.id,
            onProgress
          });
          addUnique(fExecs, { folderId: folder.id, folderName: folder.name });
        }
      }
    }

    // 3. Fallback: If still 0 and we have cycleName, try Zephyr ZQL search for this cycle
    if (collected.length === 0 && cycleName) {
      try {
        const zql = projectKey
          ? `project = "${projectKey}" AND cycleName = "${cycleName}"`
          : `cycleName = "${cycleName}"`;
        log(`  • Direct cycle API returned 0; trying Zephyr ZQL fallback: ${zql}`);
        const zqlExecs = await searchZephyrByZql({ zqlQuery: zql, onProgress });
        addUnique(zqlExecs);
      } catch (zqlErr) {
        log(`  • ZQL fallback skipped (${zqlErr.message}).`);
      }
    }

    return collected;
  }

  async function searchZephyrByZql({
    zqlQuery,
    zqlEndpoint = '/rest/zapi/latest/zql/executeSearch',
    onProgress
  }) {
    const cleanEndpoint = String(zqlEndpoint || '/rest/zapi/latest/zql/executeSearch').trim();
    const executions = [];
    const maxRecords = 100;
    let offset = 0;
    let totalCount = null;

    for (let guard = 0; guard < 200; guard++) {
      const endpoint =
        `${cleanEndpoint}?zqlQuery=${encodeURIComponent(zqlQuery)}&offset=${offset}&maxRecords=${maxRecords}`;
      const data = await request(endpoint);
      const batch = extractExecutionBatch(data);
      if (data?.totalCount != null) totalCount = Number(data.totalCount);
      else if (data?.recordsCount != null) totalCount = Number(data.recordsCount);
      if (batch.length === 0) break;

      executions.push(...batch);
      offset += batch.length;
      if (typeof onProgress === 'function') onProgress(executions.length, totalCount);
      if ((totalCount !== null && executions.length >= totalCount) || (batch.length < maxRecords && totalCount === null)) break;
      await sleep(180);
    }
    return executions;
  }

  async function searchJiraIssues(jql, fields = null, { maxTotal = 5000, onProgress } = {}) {
    const fieldList = Array.isArray(fields) && fields.length > 0 ? fields : getSearchFieldList();
    const issues = [];
    let startAt = 0;
    let total = 0;
    const pageSize = 200;

    for (let guard = 0; guard < 100; guard++) {
      const remaining = Math.min(pageSize, maxTotal - issues.length);
      if (remaining <= 0) break;

      let data;
      try {
        data = await request('/rest/api/latest/search', {
          method: 'POST',
          body: { jql, startAt, maxResults: remaining, fields: fieldList }
        });
      } catch {
        const getEp =
          `/rest/api/latest/search?jql=${encodeURIComponent(jql)}` +
          `&startAt=${startAt}&maxResults=${remaining}&fields=${encodeURIComponent(fieldList.join(','))}`;
        data = await request(getEp, { method: 'GET' });
      }

      total = Number(data?.total || 0);
      const batch = Array.isArray(data?.issues) ? data.issues : [];
      if (batch.length === 0) break;

      issues.push(...batch);
      startAt += batch.length;
      if (typeof onProgress === 'function') onProgress(issues.length, total);
      if (issues.length >= total || issues.length >= maxTotal) break;
      await sleep(220);
    }
    return { total, issues };
  }

  async function fetchJiraIssuesByKeys(keys, fields = null, onProgress = null) {
    const uniqueKeys = [...new Set((keys || []).map(k => String(k || '').trim()).filter(Boolean))];
    if (uniqueKeys.length === 0) return [];

    const all = [];
    const chunkSize = 80;
    for (let i = 0; i < uniqueKeys.length; i += chunkSize) {
      const slice = uniqueKeys.slice(i, i + chunkSize);
      const jql = `key in (${slice.map(k => `"${k}"`).join(',')})`;
      const res = await searchJiraIssues(jql, fields, { maxTotal: slice.length + 10 });
      all.push(...res.issues);
      if (typeof onProgress === 'function') onProgress(all.length, uniqueKeys.length);
      if (i + chunkSize < uniqueKeys.length) await sleep(180);
    }
    return all;
  }

  Object.assign(Client, {
    loadMetadata,
    getProjectDetails,
    getProjectVersions,
    getZephyrCycles,
    clearCycleCache,
    getZephyrFolders,
    getZephyrExecutionsByCycle,
    searchZephyrByZql,
    searchJiraIssues,
    fetchJiraIssuesByKeys
  });
})();
