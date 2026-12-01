# DSR & WSR Status Report Generator (Jira + Zephyr)

A lightweight, pure **HTML, CSS, and vanilla JavaScript** UI application (with an optional zero-dependency Node.js local proxy) that pulls live execution and defect data from **Jira Data Center** and **Zephyr Essential / Zephyr Squad Data Center** to generate corporate **Daily Status Reports (DSR)** and **Weekly Status Reports (WSR)** ready to paste straight into Outlook or Gmail.

---

## Features

- **Pure Basic Stack**: Plain HTML5, CSS3, and modular vanilla JS — no React, no bundler, no `npm install`.
- **Zero-Dependency Local Proxy (`server.js`)**: Uses only Node.js built-ins (`http`, `fs`, `path`, `url`) to avoid corporate browser CORS blocks and support enterprise TLS certificates. Credentials stay strictly in local RAM and are wiped when you disconnect or stop the server.
- **Jira + Zephyr Integration**:
  - Supports **PAT / Bearer Token** (recommended for Jira Data Center), **Basic Auth**, and **Jira Cloud**.
  - Auto-loads Jira Projects, Fix Versions, `Program/Project` (`customfield_15309`), `Domain` (`customfield_10130`), and `Application` (`customfield_11002` / `customfield_11708`).
  - Auto-loads Zephyr execution statuses (`/rest/zapi/latest/util/testExecutionStatus`) and Test Cycles (`/rest/zapi/latest/cycle`).
  - Supports **3 test execution sources**: Zephyr Test Cycles (multi-select), Zephyr ZQL Query (configurable endpoint), or Jira Test Cases fallback.
  - Performs the 2-step Zephyr -> Jira linkage to group test cases by **Linked User Story / WorkPackage**, Zephyr Folder, Zephyr Cycle, or Application.
  - Fetches Jira Defects via editable JQL + merges execution-linked defects automatically.
- **Exact Corporate Outlook Report Structure**:
  1. Top Navy Executive Banner + Date + RAG Status + **Key Highlights**
  2. *(WSR Mode only)* **Weekly Progress Summary** (Weekly Executions, Defect Velocity, Accomplishments, Next Week Plan, Risks)
  3. **Test Schedule and Test Execution Summary** + `OVERALL STATUS`
  4. **Test Case Execution Details** (23-column grouped table with exact `%` formulas & RAG execution indicators)
  5. **Test Defect Status (All Status) & Ageing for Outstanding Defects** (side-by-side matrix)
  6. **Open 1-Critical and 2-High Severity Defects** (with clickable Jira links, Ageing, ETA Fix, Remarks)
- **Inline Quick-Editor**: Tweak Key Highlights, Footnote, Overall RAG, per-story Planned/Actual Dates, RAG overrides, Remarks, and Defect ETA Fix before sending.
- **1-Click Copy & Downloads**:
  - **Copy Report for Email (Outlook / Gmail)** — 100% inline-CSS HTML tables so pasting (`Ctrl+V`) into Outlook preserves colors, borders, column spans, RAG cells, and links.
  - **Copy Email Subject**
  - **Download HTML (`.html`)**
  - **Download Excel (`.xls`)**
  - **Download JSON (`.json`)**
  - **Print / Save PDF**
- **Offline Sample Preview**: Click **Load Sample Preview** at the top right to inspect DSR/WSR layouts and test Copy/Download before connecting to Jira.

---

## Quick Start on Your Office Laptop

### Option 1: Recommended (With Local Proxy — Solves Corporate CORS)

1. Ensure **Node.js 18+** is installed (no `npm install` needed!).
2. *(Optional)* Copy `.env.example` to `.env` and set your `JIRA_BASE_URL` (and `ALLOW_INSECURE_TLS=1` only if your company uses an internal CA certificate that Node does not trust by default).
3. Open a terminal inside `dsr-wsr-reporter` and run:
   ```bash
   node server.js
   ```
4. Open your browser to:
   ```
   http://localhost:8090
   ```

### Option 2: Direct Browser Mode (Preview / CORS-Enabled Jira Only)

- Double-click `index.html` to open directly in Chrome/Edge.
- You can use **Load Sample Preview** right away. (Live corporate Jira/Zephyr calls usually require Option 1 because browsers block cross-origin requests without a local proxy.)

---

## APIs Used (Read-Only Only)

- **Jira Data Center (`/rest/api/latest/...`)**:
  - `GET /rest/api/latest/myself`
  - `GET /rest/api/latest/field`
  - `GET /rest/api/latest/project` & `/project/{key}/versions`
  - `GET /rest/api/latest/customFields/{10130|11002|11708|15309}/options`
  - `POST /rest/api/latest/search` (with `GET` fallback & full pagination)
- **Zephyr Data Center (`/rest/zapi/latest/...`)**:
  - `GET /rest/zapi/latest/systemInfo`
  - `GET /rest/zapi/latest/util/testExecutionStatus`
  - `GET /rest/zapi/latest/cycle?projectId=...&versionId=...`
  - `GET /rest/zapi/latest/execution?cycleId=...&projectId=...&versionId=...&offset=...&limit=...`
  - `GET /rest/zapi/latest/zql/executeSearch?zqlQuery=...` (configurable path in UI)

---

## Security Notes

- Strictly read-only endpoints only — the proxy blocks any write/delete/mutation Jira or Zephyr routes.
- Never commit `.env` or real tokens/screenshots containing credentials to Git.
