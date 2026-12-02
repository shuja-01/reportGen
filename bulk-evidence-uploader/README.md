# Bulk Evidence Uploader for Jira & Zephyr (Excel VBA)

Built specifically for uploading test evidences across **1,000+ Jira/Zephyr test cases** where all evidence files sit inside **one flat folder (or nested folders)** with the Jira Issue Key embedded anywhere in the filename (for example: `abcd_TMRW-37373_fdhehd.doc`, `TMRW-37373_fdhehd.txt`, `abcd_TMRW-37373.xlsx`).

---

## Key Architectural Improvements (Built for 1,000+ Test Cases)

1. **Zero Redundant Jira Lookups (Saves 1,000 API Calls)**:
   - `FetchTestCasesByJql` uses paginated `POST /rest/api/latest/search` (100 issues/page) to fetch **Issue Key + Numeric Issue ID + Summary** together — eliminating 1,000 individual `GET /issue/{key}` calls during Zephyr Execution ID lookup!
2. **Instant O(N) Hash-Map Evidence Matching (No False Partial Matches)**:
   - Scans your evidence folder **once**, extracts every Jira key (`[A-Z][A-Z0-9]+-\d+`) with strict boundary regex (so `TMRW-373` **never** falsely matches `TMRW-37373`), and indexes `Key -> File Paths` in a `Scripting.Dictionary`.
   - Matches 1,000 test cases × 2,000 files in **< 1 second**, supports **multiple evidence files per ticket** (separated by ` | `), and lists any unmatched/orphan files in the **`UnmatchedFiles`** tab so typos are caught immediately.
3. **100% Resumable with Checkpoint Auto-Save**:
   - Skips rows that already have a cached `Execution ID` or are already marked `SUCCESS`.
   - Auto-saves the workbook every `25` rows (configurable) and includes a **Stop Current Run** button.
4. **Supports Both Basic Auth & Bearer PAT (Masked Windows Security Prompt, RAM-Only)**:
   - Credentials are entered via Windows' native masked credential dialog (`CredUIPromptForWindowsCredentialsW`), kept strictly in RAM, never written to Excel cells, and cleared on **Logout** or when Excel closes.
5. **Optional Cycle Filter, Auto-Split Oversized Text & Word-to-PDF Normalizer, Execution Result Updater**:
   - Filter Zephyr executions by Cycle Name if a test case belongs to multiple cycles.
   - Automatically splits oversized text files (`.txt`, `.log`, `.csv`, `.json`, `.xml`, `.sql`, `.html`) cleanly along line boundaries under `Max File Size (MB)` into `_normalized_parts\`, and converts oversized `.doc`/`.docx` files to PDF (or multi-part PDFs). Set `Max File Size (MB)` to `0` if your Jira server permits larger files without splitting.
   - Optionally set `PASS` / `FAIL` / `WIP` / `BLOCKED` / `NO CHANGE` + Execution Comment on upload.

---

## How to Create the Excel Tool on Your Office Laptop

### Option A — 1-Click Auto-Build (Fastest)
1. In Excel, go to **File → Options → Trust Center → Trust Center Settings → Macro Settings** and check **Trust access to the VBA project object model** *(you can uncheck it again after building)*.
2. Double-click **`Create-Excel-Tool.bat`** inside `bulk-evidence-uploader/`.
3. Open the newly generated **`BulkEvidenceUploader.xlsm`** and click **Enable Content**.

### Option B — 30-Second Manual Import (If Corporate IT Policy Blocks Auto-Build)
1. Open Excel → **Blank Workbook** → Save As **`BulkEvidenceUploader.xlsm`** (*Excel Macro-Enabled Workbook*).
2. Press **`Alt + F11`** to open the VBA Editor.
3. Click **File → Import File...** and import all files inside `bulk-evidence-uploader/vba/`:
   - `modGlobals.bas`
   - `modAuth.bas`
   - `modHttpJson.bas`
   - `modJiraSearch.bas`
   - `modEvidenceMatcher.bas`
   - `modZephyr.bas`
   - `modNormalize.bas`
   - `modUploader.bas`
   - `modGuideSheet.bas`
   - `modWorkbookSetup.bas`
4. Close the VBA Editor (`Alt + Q`), press **`Alt + F8`**, select **`InitializeWorkbookLayout`**, and click **Run**.
   - This automatically creates and formats all 5 sheets: **`HowToUse`**, **`Config`**, **`EvidenceUpload`**, **`UnmatchedFiles`**, and **`RunLog`**, along with KPI formulas, dropdowns, conditional formatting, and all clickable workflow buttons!
   - *(Tip: To add/refresh ONLY the `HowToUse` sheet in an already-configured workbook without resetting your `Config` values, run **`CreateHowToUseSheet`** via `Alt + F8`.)*
5. Press `Ctrl + S` to save.

---

## Step-by-Step Usage Workflow

On the **`Config`** sheet:
1. Fill in **Jira Base URL** (`B4`), **Auth Type** (`Basic` or `Bearer`, `B5`), **JQL Query** (`B6`), and click **Browse Folder...** to pick your **Evidence Folder Path** (`B7`).
   - *(Optional)* Set **Zephyr Cycle Filter** (`B9`) if your test cases appear in multiple cycles, or **Default Execution Result** (`B13`, e.g. `PASS`).
2. Click **`1. Login to Jira`** → enter credentials (RAM only) and verify login.
3. Click **`2. Fetch Test Cases (JQL)`** → populates `EvidenceUpload` with all matching Test Case Keys, numeric Issue IDs, and Summaries.
4. Click **`3. Match Evidence Files`** → scans your folder and fills `# Files` and `Evidence File Path(s)` right in front of every matching Jira ticket (check `UnmatchedFiles` for any filename typos).
5. Click **`4. Fetch Execution IDs`** → retrieves Zephyr Execution IDs for all matched rows (skips rows without files and caches results with checkpoint auto-save).
6. *(Optional)* Click **`5. Normalize >Limit Files`** → pre-converts oversized Word docs to PDF/split PDFs and pre-splits oversized text files into `_normalized_parts\`. *(Note: Step 6 also auto-splits oversized `.txt`/`.log`/`.csv`/`.json`/`.xml` files on the fly!)*
7. Click **`6. Bulk Upload Evidences`** → uploads all matched files per ticket to Zephyr (`POST /rest/zapi/latest/attachment?entityId=...&entityType=Execution`) and optionally updates execution status & comments. Re-click anytime to safely resume if paused or rate-limited!
