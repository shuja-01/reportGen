/**
 * Interactive Field & Button Tooltip System.
 * Automatically injects a clickable/hoverable (?) help badge next to every form field
 * explaining what the field does, where it appears in the DSR/WSR email, and an example.
 */

(function () {
  const FIELD_TIPS = {
    // Step 1: Login
    jiraUrl: 'Your company Jira Data Center base URL (no trailing slash). Example: https://jira.your-company.com. Used for both Jira & Zephyr APIs and clickable defect links.',
    authType: 'Choose PAT / Bearer Token (recommended for Jira Data Center) or Basic (enterprise username + password).',
    jiraUser: 'Your enterprise Jira login ID. Required for Basic / Cloud auth; optional when using a PAT / Bearer token.',
    jiraSecret: 'Your Jira Personal Access Token (PAT) or password. Stored strictly in local RAM and cleared when you disconnect or close the server.',

    // Step 2A: Report Header & Schedule
    reportDate: 'Cut-off date for the status report. Appears in the email greeting, top-right navy banner (DD/MM/YYYY), subject line, and is used to calculate open defect ageing.',
    asOfTime: 'Cut-off time shown in the DSR email greeting. Example: "6pm" -> "as of 23-Oct-2026 6pm".',
    weekStartDate: 'Start date of the Weekly Status Report (WSR) period. Used to calculate tests executed and defects raised/closed during this week.',
    weekEndDate: 'End date of the Weekly Status Report (WSR) period. Shown in the WSR banner, greeting, and Weekly Progress Summary.',
    senderName: 'Your name shown in the email sign-off ("Thanks, <Your Name>"). Auto-filled from your Jira display name after login.',
    programCode: 'Short program/project code (optional). Example: "KR06". Auto-prefixed to the Report Banner Title and Email Subject.',
    programShortName: 'Initiative or program name shown in the greeting, banner, and subject. Example: "UOBS MyInfo Upgrades".',
    workstream: 'Workstream identifier (optional). Example: "WS1" or "WS2". Included in the Email Subject line.',
    releaseLabel: 'Target release name shown in the greeting, subject, and default footnote. Example: "Nov 14 release".',
    bannerTitle: 'Text displayed in the top-left dark navy executive banner of the email. Auto-built from Program Code + Name + Release (editable).',
    emailSubject: 'Ready-to-copy Outlook/Gmail email subject line. Auto-built from your metadata above (editable).',
    testPhaseLabel: 'High-level test phase shown in the greeting ("Please find <Test Phase> report...") and Key Highlights ("Overall <Test Phase> : GREEN"). Example: "SIT Progression".',
    testPhaseFeature: 'Row label in the "TEST SCHEDULE AND TEST EXECUTION SUMMARY" table. Example: "SIT Functional - MyInfo Upgrade - Agile Application".',
    featureHeading: 'Underlined subheading above the Key Highlights bullets and subtotal row in Test Case Execution Details. Example: "MyInfo Upgrade – Agile Application".',
    plannedStartDate: 'Latest Planned Start Date shown in "TEST SCHEDULE AND TEST EXECUTION SUMMARY" and used as fallback Planned Start for stories.',
    plannedEndDate: 'Latest Planned End Date shown in "TEST SCHEDULE AND TEST EXECUTION SUMMARY" and used as fallback Planned Completion for stories.',
    actualStartDate: 'Actual Start Date when test execution began. Shown in the Schedule Summary and OVERALL STATUS row.',
    actualEndDate: 'Actual End Date when execution finished. Leave blank if testing is still in progress.',

    // Step 2B: Jira & Zephyr Scope
    jiraProjectSelect: 'Jira Project containing your Zephyr Test Cycles and/or Defects. Selecting a project automatically loads its Fix Versions, Zephyr Cycles, and valid Defect issue types.',
    fixVersionSelect: 'Search and select ONE or MULTIPLE Jira Fix Versions / Releases. Zephyr Test Cycles from all selected versions will be loaded and combined automatically. Leave empty for Unscheduled / All (-1).',
    programProjectSelect: 'Optional Jira Program/Project (customfield_15309) filter added to the Defects JQL so only defects belonging to this program are pulled. Leave blank to include all.',
    applicationFilterSelect: 'Search and select ONE or MULTIPLE Applications to filter Jira Defects (builds an IN(...) JQL clause automatically). Leave empty to include all applications!',
    zephyrSourceMode: 'How to fetch test execution results: (1) Zephyr Test Cycles (recommended — also fetches nested folders), (2) Zephyr ZQL Query, or (3) Jira Test Cases JQL fallback.',
    groupByMode: 'Controls how rows in "TEST CASE EXECUTION DETAILS" are grouped: Linked User Story/UST (via Jira issue links, auto-falls back to Folder/Cycle), Zephyr Folder, Zephyr Cycle, or Application.',
    defaultApplication: 'Fallback short Application code (e.g. "WSM" or "TMRW") shown in the Application column when a Test Case has no Application custom field set.',
    zqlQueryInput: 'Zephyr Query Language (ZQL) filter used when Test Execution Source is "Zephyr ZQL Query". Example: project = "TMRW" AND cycleName = "SIT_Cycle_1".',
    zqlEndpointInput: 'REST path for Zephyr ZQL search (default: /rest/zapi/latest/zql/executeSearch). Change only if your Jira instance uses a custom Zephyr ZQL path.',
    tcFallbackJql: 'Jira JQL to load Test Cases directly when Zephyr APIs are unavailable.',
    defectJqlInput: 'Exact Jira JQL executed to build the Defect Status, Ageing, and Open Critical/High tables. Auto-built from Project/Program/App and fully editable! Execution-linked defects are also merged automatically.',
    defectTestPhaseLabel: 'Fallback value for the "Test Phase" column in the Open Critical & High Defects table if a defect has no Test Phase field set in Jira.',
    overallRagOverride: 'Auto-calculates Overall RAG (Green/Amber/Red) from Pass % & Blocked %, or lets you force a specific status color.',
    ageingMode: 'Choose whether Open Defect Ageing counts all Calendar Days or Business Days (Mon–Fri only).',
    ragGreenMinPass: 'Minimum % TC Passed required for a story/overall row to be marked GREEN (default: 80%).',
    ragRedMinBlocked: 'Minimum % TC Blocked that triggers a RED status for a story/overall row (default: 20%).',
    footnoteInput: 'Optional note displayed at the bottom of the Key Highlights box (e.g. "**Note: DSR reflects total count of test cases planned...").'
  };

  const BUTTON_TIPS = {
    modeDsrBtn: 'Daily Status Report: executive banner, Key Highlights, Test Schedule Summary, Test Case Execution Details, Defect Status & Ageing, and Open Critical/High Defects.',
    modeWsrBtn: 'Weekly Status Report: includes everything in DSR plus a Weekly Progress Summary (executed/passed/failed this week, defects raised vs resolved, Accomplishments, Next Week Plan, and Risks).',
    loadSampleBtn: 'Load a built-in sample DSR/WSR preview without calling Jira so you can inspect the layout and test Copy-to-Outlook or Download right away.',
    loadCyclesBtn: 'Reload Zephyr Test Cycles for the currently selected Jira Project and Fix Version.',
    copyEmailBtn: 'Copies the full report with Outlook-safe inline CSS tables to your clipboard. Open Outlook/Gmail compose and press Ctrl+V.',
    copySubjectBtn: 'Copies the generated email subject line to your clipboard.',
    downloadHtmlBtn: 'Saves a standalone email-ready .html file.',
    downloadExcelBtn: 'Saves an Excel-compatible .xls workbook preserving all tables and RAG colors.',
    toggleEditorBtn: 'Open inline editor to tweak Key Highlights, Footnote, per-story Dates, RAG overrides, Remarks, or Defect ETA Fix before copying.'
  };

  let tipBox = null;

  function ensureTipBox() {
    if (tipBox) return tipBox;
    tipBox = document.createElement('div');
    tipBox.id = 'floatingTooltip';
    tipBox.className = 'floating-tooltip hidden';
    tipBox.setAttribute('role', 'tooltip');
    document.body.appendChild(tipBox);
    return tipBox;
  }

  function showTooltip(anchorEl, text) {
    if (!text) return;
    const box = ensureTipBox();
    box.textContent = text;
    box.classList.remove('hidden');

    const rect = anchorEl.getBoundingClientRect();
    const boxRect = box.getBoundingClientRect();
    const pad = 10;

    let top = rect.top - boxRect.height - 8;
    if (top < pad) top = rect.bottom + 8;

    let left = rect.left + rect.width / 2 - boxRect.width / 2;
    if (left < pad) left = pad;
    if (left + boxRect.width > window.innerWidth - pad) {
      left = Math.max(pad, window.innerWidth - boxRect.width - pad);
    }

    box.style.top = `${top}px`;
    box.style.left = `${left}px`;
  }

  function hideTooltip() {
    if (tipBox) tipBox.classList.add('hidden');
  }

  function bindHover(el, text) {
    el.addEventListener('mouseenter', () => showTooltip(el, text));
    el.addEventListener('mouseleave', hideTooltip);
    el.addEventListener('focus', () => showTooltip(el, text));
    el.addEventListener('blur', hideTooltip);
  }

  function initTooltips() {
    // 1. Attach (?) badge to every form field label
    for (const [fieldId, tipText] of Object.entries(FIELD_TIPS)) {
      const label = document.querySelector(`label[for="${fieldId}"]`);
      if (label && !label.querySelector('.tip-badge')) {
        const badge = document.createElement('span');
        badge.className = 'tip-badge';
        badge.textContent = '?';
        badge.tabIndex = 0;
        badge.setAttribute('aria-label', tipText);
        badge.addEventListener('click', e => {
          e.preventDefault();
          e.stopPropagation();
          showTooltip(badge, tipText);
        });
        bindHover(badge, tipText);
        label.appendChild(badge);
      }
      const inputEl = document.getElementById(fieldId);
      if (inputEl) inputEl.setAttribute('data-tip', tipText);
    }

    // 2. Attach hover tooltips to key buttons
    for (const [btnId, tipText] of Object.entries(BUTTON_TIPS)) {
      const btn = document.getElementById(btnId);
      if (btn) bindHover(btn, tipText);
    }

    document.addEventListener('scroll', hideTooltip, true);
    document.addEventListener('click', e => {
      if (!e.target.classList?.contains('tip-badge')) hideTooltip();
    });
  }

  document.addEventListener('DOMContentLoaded', initTooltips);
})();
