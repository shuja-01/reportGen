/**
 * Jira & Zephyr Data Query Methods (Metadata, Versions, Cycles, Executions, ZQL, JQL).
 * Extends window.JiraZephyrClient defined in api-transport.js.
 */

(function () {
  const Client = window.JiraZephyrClient;
  const CFG = window.REPORT_CONFIG;
  const { state, request, sleep, getSearchFieldList } = Client;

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

  async function getProjectVersions(projectKey) {
    if (!projectKey) return [];
    const data = await request(`/rest/api/latest/project/${encodeURIComponent(projectKey)}/versions`);
    if (!Array.isArray(data)) return [];
    return data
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

  async function getZephyrCycles(projectId, versionId = '-1') {
    const vid = versionId || '-1';
    const data = await request(
      `/rest/zapi/latest/cycle?projectId=${encodeURIComponent(projectId)}&versionId=${encodeURIComponent(vid)}`
    );

    const cycles = [];
    const seen = new Set();

    function extractFromObj(obj) {
      if (!obj || typeof obj !== 'object') return;
      if (Array.isArray(obj)) {
        obj.forEach(item => extractFromObj(item));
        return;
      }
      for (const [key, val] of Object.entries(obj)) {
        if (key === 'recordsCount') continue;
        if (val && typeof val === 'object' && !Array.isArray(val) && val.name) {
          const cid = String(val.id || key);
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
              versionId: String(val.versionId || vid),
              versionName: val.versionName || '',
              projectId: String(val.projectId || projectId),
              totalExecutions: Number(val.totalExecutions || 0)
            });
          }
        } else if (Array.isArray(val)) {
          val.forEach(entry => {
            if (entry && typeof entry === 'object') extractFromObj(entry);
          });
        }
      }
    }

    extractFromObj(data);
    return cycles.sort((a, b) => a.name.localeCompare(b.name));
  }

  async function getZephyrFolders(cycleId, projectId, versionId = '-1') {
    try {
      const data = await request(
        `/rest/zapi/latest/cycle/${encodeURIComponent(cycleId)}/folders` +
        `?projectId=${encodeURIComponent(projectId)}&versionId=${encodeURIComponent(versionId || '-1')}`
      );
      if (!Array.isArray(data)) return [];
      return data.map(f => ({
        id: String(f.folderId || f.id),
        name: String(f.folderName || f.name || 'Unnamed Folder'),
        totalExecutions: Number(f.totalExecutions || 0)
      }));
    } catch {
      return [];
    }
  }

  async function getZephyrExecutionsByCycle({ cycleId, projectId, versionId = '-1', folderId = '', onProgress }) {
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
      const batch = Array.isArray(data?.executions)
        ? data.executions
        : Array.isArray(data?.executionList)
          ? data.executionList
          : Array.isArray(data)
            ? data
            : [];

      if (data?.recordsCount != null) totalCount = Number(data.recordsCount);
      else if (data?.totalCount != null) totalCount = Number(data.totalCount);
      if (batch.length === 0) break;

      executions.push(...batch);
      offset += batch.length;
      if (typeof onProgress === 'function') onProgress(executions.length, totalCount);
      if ((totalCount !== null && executions.length >= totalCount) || (batch.length < limit && totalCount === null)) break;
      await sleep(180);
    }
    return executions;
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
      const batch = Array.isArray(data?.executions)
        ? data.executions
        : Array.isArray(data?.searchObjectList)
          ? data.searchObjectList
          : Array.isArray(data?.executionList)
            ? data.executionList
            : [];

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
    getProjectVersions,
    getZephyrCycles,
    getZephyrFolders,
    getZephyrExecutionsByCycle,
    searchZephyrByZql,
    searchJiraIssues,
    fetchJiraIssuesByKeys
  });
})();
