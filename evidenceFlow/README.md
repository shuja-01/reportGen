# EvidenceFlow — Excel VBA Test Evidence Automation Suite

An all-in-one Excel VBA toolkit helping QA testers capture screenshots live while executing tests, organize test evidences by Jira Issue folder, generate formatted Word (`.docx`) evidence documents automatically, normalize oversized documents (`> 2 MB`) to PDF/multi-part PDFs, and upload evidences directly to Jira/Zephyr Data Center.

---

## Included Modules (3 Complete Workflows)

1. **Evidence Creator** (`modEvidenceCreator.bas` + `frmEvidenceCreator` / `EvidenceCreator` tab)
   - Pick a Root Evidence Folder and enter a Jira Issue Key (e.g., `TMRW-12345`).
   - Automatically creates `<RootFolder>\<JiraKey>\<JiraKey>_Evidence_yyyyMMdd_HHmmss.docx`.
   - **1-Key Instant Full-Screen Capture**: Once a session starts, simply press **`F8`** anywhere on your laptop (even inside Chrome/App with Excel minimized) — it captures the full screen, plays a subtle confirmation beep, and automatically appends it to the Word doc! *(You can still use `Win + Shift + S` + **Add Screenshot** for cropped regions, or change the key in `Config!B5`.)*
2. **Manual Test Execution** (`modManualApi.bas`, `modManualSession.bas` + `frmManualExecution` / `ManualExecution` tab)
   - Authenticate to Jira, fetch the Jira Issue ID & Zephyr Execution ID, and start a live execution session.
   - **1-Key Instant Capture & Live Upload**: Press **`F8`** anywhere on your laptop (even with Excel minimized) to capture the full screen and upload it straight to Zephyr (`POST /rest/zapi/latest/attachment?entityId=...&entityType=Execution`) automatically! *(Or use `Win + Shift + S` + **Upload Clipboard Now** for cropped snips.)*
   - On **Stop Execution**, optionally mark Zephyr Execution as **PASS** / **FAIL** (with comment) and compile all captured session screenshots + notes into one consolidated **Word (`.docx`) evidence document**.
3. **Bulk Evidence Uploader** (`modUpload.bas`, `modNormalize.bas`, `modZephyr.bas`, `modEvidenceResult.bas` + `frmCredentials` / `EvidenceUpload` tab)
   - Loads all Jira Issue subfolders from your Root Folder into `EvidenceUpload`.
   - Normalizes oversized `.doc`/`.docx` files (`> 2 MB`) into PDF/2-page split PDFs and splits oversized text files (`.txt`, `.log`, `.csv`, `.json`, `.xml`, `.sql`) into `_part_*` files.
   - Fetches Zephyr Execution IDs, uploads all files per issue folder, and updates Execution Result (`PASS`, `FAIL`, `NO CHANGE`) + Execution Comment.
4. **AI Evidence Relevance Analysis** (`modAiConfig.bas`, `modDocExtractor.bas`, `modTestSteps.bas`, `modAiReview.bas`, `modAiSheet.bas` + `AIAnalysis` tab)
   - Admin sets `ADMIN_AI_BASE_URL`, `ADMIN_AI_MODEL`, and `ADMIN_AI_API_KEY` **once** inside `modAiConfig.bas`, then password-locks the VBA project (`Tools → VBAProject Properties → Protection → Lock project for viewing`) so testers never see or enter the API key.
   - Fetches each test case's Jira Summary/Scenario and **Zephyr Test Steps** (`GET /rest/zapi/latest/teststep/{issueId}`, cached once per ticket).
   - Audits **all evidence types** using 100% built-in Office/Windows only: **Screenshots** (`.jpg`/`.png`/`.bmp`/`.gif`), **Text/Logs/API data** (`.txt`/`.log`/`.csv`/`.json`/`.xml`/`.sql`), **Word docs** (`.doc`/`.docx` — extracts both text AND up to 3 embedded screenshots!), **PDFs** (text + embedded images), and **Excel workbooks** (`.xlsx`/`.xls` — read-only table preview across up to 5 sheets).
   - Automatically reviews evidences on **Stop Execution** and **Bulk Upload** (or anytime via **Run Batch AI Review**), logging verdicts, scores, matched steps, reasons, and gaps into **`AIAnalysis`**.

---

## How to Configure on Your Office Laptop

### Option A — 1-Click Auto-Build with Native Floating UserForms (Recommended)
1. In Excel, go to **File → Options → Trust Center → Trust Center Settings → Macro Settings** and check **Trust access to the VBA project object model** *(you can uncheck it again after building)*.
2. Double-click **`Create-EvidenceFlow.bat`** inside `evidenceFlow/`.
3. Open the newly created **`EvidenceFlow.xlsm`** → click **Enable Content**.
4. Go to **`Config`** tab → enter your corporate Jira Base URL in **`B1`** (no trailing slash) → save (`Ctrl + S`).
5. Go to **`Start`** tab and launch any of the 3 workflows!

### Option B — Manual Import (If Corporate IT Policy Blocks VBA Project Trust)
Zero `.frm`/`.frx` import errors! Every `.bas` module compiles cleanly on its own and provides built-in worksheet consoles (`EvidenceCreator`, `ManualExecution`, `EvidenceUpload`) + native masked Windows Security password prompts:
1. Open Excel → **Blank Workbook** → Save As **`EvidenceFlow.xlsm`** (*Excel Macro-Enabled Workbook*).
2. Press **`Alt + F11`** to open the VBA Editor.
3. Click **File → Import File...** and import all 20 `.bas` files inside `evidenceFlow\vba\`:
   - `modGlobals.bas`
   - `modAuth.bas`
   - `modClipboard.bas`
   - `modHotkeyCapture.bas`
   - `modCreatorMark.bas`
   - `modEvidenceCreator.bas`
   - `modEvidenceResult.bas`
   - `modManualApi.bas`
   - `modManualSession.bas`
   - `modZephyr.bas`
   - `modNormalize.bas`
   - `modUpload.bas`
   - `modAiConfig.bas`
   - `modDocExtractor.bas`
   - `modTestSteps.bas`
   - `modAiReview.bas`
   - `modAiSheet.bas`
   - `modSheetActions.bas`
   - `modGuideSheet.bas`
   - `modWorkbookSetup.bas`
4. *(Optional)* Double-click **`ThisWorkbook`** in the VBA Project Explorer and paste the contents of `evidenceFlow\forms\ThisWorkbook_code.txt` so closing Excel prompts you safely if an Evidence Creator session is still open.
5. Click **Debug → Compile VBAProject** (should compile with zero errors).
6. Press **`Alt + Q`** → press **`Alt + F8`** → select **`InitializeEvidenceFlowWorkbook`** → click **Run**.
7. Set your corporate Jira URL in **`Config!B1`** → press **`Ctrl + S`** to save!

---

## Workbook Tabs Created
- **`Start`**: Main dashboard with 1-click launchers for all 3 modules, Guide, Config, and Version Info.
- **`Config`**: Global settings (`B1` = Jira Base URL, `B2` = Max File Size MB, `B3` = Default Root Folder, `B4` = API Pacing).
- **`EvidenceUpload`**: Bulk uploader table (`A`: Issue Key, `B`: Folder Path, `C`: Execution ID, `D`: Status, `E`: Details, `F`: Execution Result, `G`: Execution Comment).
- **`EvidenceCreator`**: Direct worksheet console for live Word evidence capture.
- **`ManualExecution`**: Direct worksheet console for live Zephyr screenshot upload & end-of-test Word doc creation.
- **`HowToUse`**: Built-in visual guide documenting every sheet and workflow.
