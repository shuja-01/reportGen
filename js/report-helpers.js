/**
 * Shared Date, Text, Status Classification, Severity, and RAG Calculation Helpers
 * used by the DSR & WSR Report Engine.
 */

window.ReportHelpers = (function () {
  const CFG = window.REPORT_CONFIG;
  const MONTHS_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

  function parseAnyDate(val) {
    if (!val) return null;
    if (val instanceof Date) return isNaN(val.getTime()) ? null : val;
    if (typeof val === 'number') {
      const d = new Date(val);
      return isNaN(d.getTime()) ? null : d;
    }

    const s = String(val).trim();
    if (!s) return null;
    if (/^today\b/i.test(s)) return new Date();
    if (/^yesterday\b/i.test(s)) {
      const d = new Date();
      d.setDate(d.getDate() - 1);
      return d;
    }

    const m1 = s.match(/^(\d{1,2})[\/\-]([A-Za-z]{3})[\/\-](\d{2,4})/);
    if (m1) {
      const day = Number(m1[1]);
      const monIdx = MONTHS_SHORT.findIndex(m => m.toLowerCase() === m1[2].toLowerCase());
      let yr = Number(m1[3]);
      if (yr < 100) yr += 2000;
      if (monIdx >= 0) return new Date(yr, monIdx, day);
    }

    const mIso = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (mIso) return new Date(Number(mIso[1]), Number(mIso[2]) - 1, Number(mIso[3]));

    const d = new Date(s);
    return isNaN(d.getTime()) ? null : d;
  }

  function formatDDMMMYY(val) {
    const d = parseAnyDate(val);
    if (!d) return '';
    return `${String(d.getDate()).padStart(2, '0')}-${MONTHS_SHORT[d.getMonth()]}-${String(d.getFullYear()).slice(-2)}`;
  }

  function formatDDMMMYYYY(val, sep = '-') {
    const d = parseAnyDate(val);
    if (!d) return '';
    return `${String(d.getDate()).padStart(2, '0')}${sep}${MONTHS_SHORT[d.getMonth()]}${sep}${d.getFullYear()}`;
  }

  function formatDDMMYYYY(val) {
    const d = parseAnyDate(val);
    if (!d) return '';
    return `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`;
  }

  function diffDays(startVal, endVal, mode = 'calendar') {
    const start = parseAnyDate(startVal);
    const end = parseAnyDate(endVal) || new Date();
    if (!start) return 0;

    const s = new Date(start.getFullYear(), start.getMonth(), start.getDate());
    const e = new Date(end.getFullYear(), end.getMonth(), end.getDate());
    if (e <= s) return 0;

    if (mode === 'business') {
      let count = 0;
      const cur = new Date(s);
      while (cur < e) {
        cur.setDate(cur.getDate() + 1);
        const day = cur.getDay();
        if (day !== 0 && day !== 6) count += 1;
      }
      return count;
    }
    return Math.floor((e.getTime() - s.getTime()) / (24 * 60 * 60 * 1000));
  }

  function extractFieldText(v) {
    if (v == null) return '';
    if (typeof v === 'string') return v;
    if (Array.isArray(v)) return v.map(extractFieldText).map(s => s.trim()).filter(Boolean).join(', ');
    if (typeof v === 'object') {
      if (v.value != null) return extractFieldText(v.value);
      if (v.displayName != null) return extractFieldText(v.displayName);
      if (v.name != null) return extractFieldText(v.name);
      if (typeof v.text === 'string') return v.text;
      if (Array.isArray(v.content)) return v.content.map(extractFieldText).filter(Boolean).join(' ');
      if (v.content != null) return extractFieldText(v.content);
      return '';
    }
    return String(v);
  }

  function readFirstField(fieldsObj, ids = []) {
    if (!fieldsObj) return '';
    for (const id of ids) {
      const val = extractFieldText(fieldsObj[id]).trim();
      if (val) return val;
    }
    return '';
  }

  function classifyExecutionStatus(rawStatus, statusMap = CFG.DEFAULT_ZEPHYR_STATUS_MAP) {
    let label = '';
    if (rawStatus && typeof rawStatus === 'object') {
      label = String(rawStatus.name || statusMap[String(rawStatus.id)] || rawStatus.id || '');
    } else {
      const key = String(rawStatus ?? '').trim();
      label = statusMap[key] || key;
    }
    const u = label.trim().toUpperCase();
    if (!u || u === '-1' || u.includes('UNEXECUTED') || u === 'NOT EXECUTED' || u === 'TODO' || u === 'TO DO' || u === 'OPEN') {
      return 'unexecuted';
    }
    if (u === 'PASS' || u === 'PASSED' || (u.includes('PASS') && !u.includes('FAIL'))) return 'passed';
    if (u === 'FAIL' || u === 'FAILED' || u.includes('FAIL')) return 'failed';
    if (u.includes('BLOCK')) return 'blocked';
    if (u === 'N/A' || u === 'NA' || u.includes('NOT APPLICABLE') || u.includes('DESCOPE') || u.includes('CANCEL')) {
      return 'notApplicable';
    }
    if (u.includes('WIP') || u.includes('PROGRESS') || u.includes('DEFER') || u.includes('HOLD') || u.includes('OTHER')) {
      return 'inProgress';
    }
    return 'unexecuted';
  }

  function classifySeverity(rawSeverity, fallbackPriority = '') {
    const combined = String(rawSeverity || fallbackPriority || '').trim();
    for (const col of CFG.SEVERITY_COLUMNS) {
      if (col.patterns.some(rx => rx.test(combined))) return col.key;
    }
    return 'medium';
  }

  function getSeverityLabel(sevKey) {
    const found = CFG.SEVERITY_COLUMNS.find(c => c.key === sevKey);
    return found ? found.label : '3 - Medium';
  }

  function isClosedDefectStatus(statusName) {
    return CFG.CLOSED_DEFECT_STATUS_PATTERNS.some(rx => rx.test(String(statusName || '').trim()));
  }

  function normalizeDefectStatus(rawStatus) {
    const clean = String(rawStatus || 'Open').trim();
    const lower = clean.toLowerCase();
    const exact = CFG.DEFECT_STATUS_ROWS.find(r => r.toLowerCase() === lower);
    if (exact) return exact;
    if (CFG.DEFECT_STATUS_ALIASES && CFG.DEFECT_STATUS_ALIASES[lower]) {
      return CFG.DEFECT_STATUS_ALIASES[lower];
    }
    return isClosedDefectStatus(clean) ? 'Resolved' : 'Open';
  }

  function shortenApplicationCode(rawApp, fallback = 'WSM') {
    const first = String(rawApp || '').split(',')[0].trim();
    if (!first) return fallback;
    // Extract concise leading code like "WSM - Customer Profile..." -> "WSM" or "PIB - ..." -> "PIB"
    const dashMatch = first.match(/^([A-Za-z0-9]{2,8})\s*[-–]/);
    if (dashMatch) {
      const code = dashMatch[1].toUpperCase();
      if (code === 'SPL' && /tmrw/i.test(first)) return 'TMRW';
      return code;
    }
    if (/mobile banking/i.test(first)) return fallback || 'WSM';
    return first.length > 14 ? first.slice(0, 14).trim() : first;
  }

  function detectPhaseSection(exec, tcIssue, defaultLabel = 'SIT Functional') {
    const combined = `${exec?.cycleName || ''} ${exec?.versionName || ''} ${exec?.folderName || ''} ${tcIssue?.fields?.summary || ''}`.toLowerCase();
    if (combined.includes('regression')) return 'SIT Regression';
    return defaultLabel;
  }

  function isDefectIssueType(typeName) {
    const l = String(typeName || '').toLowerCase();
    return l.includes('defect') || l.includes('bug') || l.includes('incident');
  }

  function isStoryIssueType(typeName) {
    const l = String(typeName || '').toLowerCase();
    return (
      l.includes('story') ||
      l.includes('ust') ||
      l.includes('requirement') ||
      l.includes('feature') ||
      l.includes('epic') ||
      l.includes('task') ||
      l.includes('workpackage')
    );
  }

  function computeRowMetrics(row, ragRules = CFG.DEFAULT_RAG_RULES) {
    const designed = Number(row.designed || 0);
    const notApplicable = Number(row.notApplicable || 0);
    const toBeExecuted = Math.max(0, designed - notApplicable);
    const plannedToBeExecuted =
      row.plannedToBeExecuted !== undefined && row.plannedToBeExecuted !== null && row.plannedToBeExecuted !== ''
        ? Number(row.plannedToBeExecuted)
        : toBeExecuted;

    const passed = Number(row.passed || 0);
    const failed = Number(row.failed || 0);
    const executed = passed + failed;
    const blocked = Number(row.blocked || 0);
    const inProgress = Number(row.inProgress || 0);
    const notExecuted = Math.max(0, toBeExecuted - executed);

    const pctExecution = toBeExecuted > 0 ? Math.round((executed / toBeExecuted) * 100) : 0;
    const pctPlanned = toBeExecuted > 0 ? Math.round((plannedToBeExecuted / toBeExecuted) * 100) : 0;
    const pctPassed = executed > 0 ? Math.round((passed / executed) * 100) : 0;
    const pctFailed = executed > 0 ? Math.round((failed / executed) * 100) : 0;
    const pctBlocked = toBeExecuted > 0 ? Math.round((blocked / toBeExecuted) * 100) : 0;

    let autoRag = 'GREEN';
    if (toBeExecuted === 0) {
      autoRag = 'GREEN';
    } else if (
      pctBlocked >= (ragRules.redMinBlockedPct ?? 20) ||
      (pctPlanned - pctExecution) >= (ragRules.redMinExecGapPct ?? 30) ||
      (executed > 0 && pctPassed < (ragRules.amberMinPassPct ?? 65))
    ) {
      autoRag = 'RED';
    } else if (
      (executed > 0 && pctPassed < (ragRules.greenMinPassPct ?? 80)) ||
      pctBlocked > 0 ||
      (pctPlanned - pctExecution) >= 10
    ) {
      autoRag = 'AMBER';
    }

    return {
      ...row,
      designed,
      toBeExecuted,
      plannedToBeExecuted,
      executed,
      passed,
      failed,
      blocked,
      notApplicable,
      inProgress,
      notExecuted,
      pctExecution,
      pctPlanned,
      pctPassed,
      pctFailed,
      pctBlocked,
      rag: row.ragOverride || autoRag,
      autoRag
    };
  }

  return {
    parseAnyDate,
    formatDDMMMYY,
    formatDDMMMYYYY,
    formatDDMMYYYY,
    diffDays,
    extractFieldText,
    readFirstField,
    classifyExecutionStatus,
    classifySeverity,
    getSeverityLabel,
    isClosedDefectStatus,
    normalizeDefectStatus,
    shortenApplicationCode,
    detectPhaseSection,
    isDefectIssueType,
    isStoryIssueType,
    computeRowMetrics
  };
})();
