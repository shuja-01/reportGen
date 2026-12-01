/**
 * Jira & Zephyr API Transport, Session State, Authentication, and Field Discovery.
 * Automatically uses local proxy (/api/*) when served via `node server.js`,
 * or falls back to direct browser fetch() if opened standalone.
 */

window.JiraZephyrClient = (function () {
  const CFG = window.REPORT_CONFIG;

  const state = {
    proxyActive: false,
    connected: false,
    baseUrl: '',
    username: '',
    displayName: '',
    authType: 'bearer',
    directSecret: '', // RAM-only fallback for direct mode; never persisted
    zephyrAvailable: false,
    zephyrStatusMap: { ...CFG.DEFAULT_ZEPHYR_STATUS_MAP },
    dynamicFieldIds: {
      testPhase: new Set(),
      defectApplication: new Set(),
      testCaseApplication: new Set(),
      defectSeverity: new Set(),
      testEnvironment: new Set(),
      defectPlatform: new Set(),
      country: new Set(),
      domain: new Set(),
      programProject: new Set(),
      plannedStart: new Set(),
      plannedEnd: new Set(),
      etaFix: new Set(),
      epicLink: new Set()
    },
    allProjects: []
  };

  function sleep(ms) {
    return new Promise(resolve => setTimeout(resolve, ms));
  }

  function cleanBaseUrl(url) {
    return String(url || '').trim().replace(/\/+$/, '');
  }

  function buildDirectHeaders() {
    const headers = { Accept: 'application/json', 'Content-Type': 'application/json' };
    if (state.authType === 'bearer') {
      headers.Authorization = `Bearer ${state.directSecret}`;
    } else {
      headers.Authorization = `Basic ${btoa(`${state.username}:${state.directSecret}`)}`;
    }
    return headers;
  }

  async function detectMode() {
    if (window.location.protocol === 'file:') {
      state.proxyActive = false;
      return { proxyActive: false, connected: false, defaultJiraUrl: '' };
    }
    try {
      const res = await fetch('/api/status', { cache: 'no-store' });
      if (!res.ok) throw new Error('Proxy unavailable');
      const data = await res.json();
      state.proxyActive = Boolean(data.proxyActive);
      if (data.connected && data.user) {
        state.connected = true;
        state.baseUrl = data.user.baseUrl || '';
        state.username = data.user.username || '';
        state.displayName = data.user.displayName || state.username;
        state.authType = data.user.authType || 'bearer';
      }
      return data;
    } catch {
      state.proxyActive = false;
      return { proxyActive: false, connected: false, defaultJiraUrl: '' };
    }
  }

  async function request(endpoint, { method = 'GET', body = null } = {}) {
    if (state.proxyActive) {
      const res = await fetch('/api/proxy', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ endpoint, method, body })
      });
      const data = await res.json().catch(() => ({ error: `HTTP ${res.status}` }));
      if (!res.ok) {
        const err = new Error(data.error || data.message || `Request failed (HTTP ${res.status})`);
        err.statusCode = data.statusCode || res.status;
        throw err;
      }
      return data;
    }

    const url = state.baseUrl + endpoint;
    const fetchOpts = { method, headers: buildDirectHeaders() };
    if (method === 'POST' && body != null) {
      fetchOpts.body = typeof body === 'string' ? body : JSON.stringify(body);
    }

    let res;
    try {
      res = await fetch(url, fetchOpts);
    } catch {
      throw new Error(
        `Browser blocked direct request to ${url} (likely CORS or corporate SSL). ` +
        `Start the local proxy with "node server.js" and open http://localhost:8090.`
      );
    }

    const text = await res.text();
    let data = null;
    try {
      data = JSON.parse(text);
    } catch {
      data = null;
    }

    if (!res.ok || !data) {
      const msg = data?.errorMessages?.join('; ') || data?.message || `HTTP ${res.status} from ${endpoint}`;
      const err = new Error(msg);
      err.statusCode = res.status;
      throw err;
    }
    return data;
  }

  function registerDynamicFields(fieldsArray) {
    if (!Array.isArray(fieldsArray)) return;
    Object.values(state.dynamicFieldIds).forEach(s => s.clear());

    for (const field of fieldsArray) {
      const id = String(field?.id || '').trim();
      const name = String(field?.name || '').trim().toLowerCase().replace(/:$/, '').trim();
      if (!id.startsWith('customfield_') || !name) continue;

      if (name === 'test phase') state.dynamicFieldIds.testPhase.add(id);
      else if (name === 'applications') state.dynamicFieldIds.defectApplication.add(id);
      else if (name === 'application') state.dynamicFieldIds.testCaseApplication.add(id);
      else if (name === 'defect severity' || name === 'severity') state.dynamicFieldIds.defectSeverity.add(id);
      else if (name === 'test environment') state.dynamicFieldIds.testEnvironment.add(id);
      else if (name === 'platform') state.dynamicFieldIds.defectPlatform.add(id);
      else if (name === 'country') state.dynamicFieldIds.country.add(id);
      else if (name === 'domain') state.dynamicFieldIds.domain.add(id);
      else if (name === 'program/project' || name === 'program / project') state.dynamicFieldIds.programProject.add(id);
      else if (name.includes('planned start') || name === 'start date') state.dynamicFieldIds.plannedStart.add(id);
      else if (name.includes('planned end') || name.includes('planned completion') || name === 'target end') state.dynamicFieldIds.plannedEnd.add(id);
      else if (name.includes('eta') || name.includes('target fix')) state.dynamicFieldIds.etaFix.add(id);
      else if (name === 'epic link') state.dynamicFieldIds.epicLink.add(id);
    }
  }

  function getSearchFieldList() {
    const all = new Set([
      ...CFG.STANDARD_JIRA_FIELDS,
      ...Object.values(CFG.ZEPHYR_TESTCASE_FIELDS).flat(),
      ...Object.values(CFG.JIRA_DEFECT_FIELDS).flat()
    ]);
    Object.values(state.dynamicFieldIds).forEach(set => set.forEach(id => all.add(id)));
    return Array.from(all);
  }

  function parseZephyrStatusMap(rawStatuses) {
    const map = { ...CFG.DEFAULT_ZEPHYR_STATUS_MAP };
    const list = Array.isArray(rawStatuses)
      ? rawStatuses
      : rawStatuses && typeof rawStatuses === 'object'
        ? Object.values(rawStatuses)
        : [];
    for (const item of list) {
      if (item && item.id != null && item.name) {
        map[String(item.id)] = String(item.name).trim().toUpperCase();
      }
    }
    return map;
  }

  async function connect({ baseUrl, username, secret, authType }) {
    const cleanUrl = cleanBaseUrl(baseUrl);
    if (!cleanUrl || !secret) {
      throw new Error('Jira Base URL and Password / PAT Token are required.');
    }

    if (state.proxyActive) {
      const res = await fetch('/api/connect', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ baseUrl: cleanUrl, username, secret, authType })
      });
      const data = await res.json().catch(() => ({ error: `HTTP ${res.status}` }));
      if (!res.ok) throw new Error(data.error || `Connection failed (HTTP ${res.status})`);

      state.connected = true;
      state.baseUrl = data.baseUrl || cleanUrl;
      state.username = data.username || username;
      state.displayName = data.displayName || state.username;
      state.authType = data.authType || authType;
      state.zephyrAvailable = Boolean(data.zephyr?.available);
      if (data.zephyr?.statuses) state.zephyrStatusMap = parseZephyrStatusMap(data.zephyr.statuses);
    } else {
      state.baseUrl = cleanUrl;
      state.username = username || '';
      state.authType = authType || 'bearer';
      state.directSecret = secret;

      let me;
      try {
        me = await request('/rest/api/latest/myself');
      } catch (firstErr) {
        try {
          me = await request('/rest/api/3/myself');
        } catch {
          state.directSecret = '';
          throw firstErr;
        }
      }
      state.connected = true;
      state.username = me.name || me.emailAddress || username || 'Jira User';
      state.displayName = me.displayName || state.username;

      try {
        await request('/rest/zapi/latest/systemInfo');
        state.zephyrAvailable = true;
      } catch {
        state.zephyrAvailable = false;
      }
    }

    try {
      const statuses = await request('/rest/zapi/latest/util/testExecutionStatus');
      state.zephyrStatusMap = parseZephyrStatusMap(statuses);
      state.zephyrAvailable = true;
    } catch {
      // Keep default status ID mapping
    }

    try {
      const fields = await request('/rest/api/latest/field');
      registerDynamicFields(fields);
    } catch {
      // Keep static customfield_* IDs
    }

    return {
      connected: true,
      baseUrl: state.baseUrl,
      username: state.username,
      displayName: state.displayName,
      authType: state.authType,
      zephyrAvailable: state.zephyrAvailable,
      zephyrStatusMap: { ...state.zephyrStatusMap }
    };
  }

  async function disconnect() {
    if (state.proxyActive) {
      await fetch('/api/disconnect', { method: 'POST' }).catch(() => {});
    }
    state.connected = false;
    state.directSecret = '';
    state.zephyrAvailable = false;
    state.allProjects = [];
  }

  return {
    state,
    sleep,
    detectMode,
    connect,
    disconnect,
    request,
    getSearchFieldList
  };
})();
