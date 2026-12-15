# IDM Verification V2

Interactive QA API Test Generator, Concurrent Runner, and Response Inspector built with Streamlit.

It helps QA verify ESB/IDM endpoints without manually crafting payloads or opening Excel files just to see what passed or failed.

---

## Features

- **Two Input Modes**
  - **IDM Excel (`.xlsx` / `.xlsm`)**: Auto-discovers the spec worksheet and column bands (`GENERIC ESB ORCHESTRATOR`, `ESB GENERIC PARAMETER`, `GATEWAY TRANSLATOR LAYER`), extracts `Input` & `Output` rules, parses `Length` & OpenAPI `Definitions`, reads `iExchange LOV List Values`, and extracts or auto-synthesizes a valid base Request JSON.
  - **Raw Request JSON**: Paste or upload any Request JSON (no Excel required) to automatically extract `$.path` rules, inferred data types, and lengths.
- **Smart Positive & Negative Test Generation**
  - **Positive**: Happy Path (all fields) and Mandatory-Only (omits optional fields), plus **Response Schema Audit** against IDM `Output` rules.
  - **Negative**: Header protocol checks (`CIMB-APIKey`, `Request-ID`, `CIMB-Timestamp`, `Content-Type`) and exact-path field mutations (`Missing Mandatory`, `Empty / Null`, `Invalid Data Type`, `Minimum Length`, `Maximum Length` at `max + 1`, `Format / Regex`, `Error LOV Mapping`).
- **Interactive In-App Inspector**
  - Filter results by `SUCCESS` / `FAIL`, scenario, mutation type, or search text.
  - Click any row to inspect **Mutation Diff**, **Sent Request** (headers + pretty JSON/XML + **Copy as cURL**), **Actual Response** (HTTP status, latency `ms`, headers, pretty JSON/XML), and **Response Schema Audit**.
  - **Re-run This Case** or **Re-run Failed Only** in place, or export a styled multi-sheet `.xlsx` report.

---

## Quick Start (Local)

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# Linux:   source .venv/bin/activate

pip install -r requirements.txt
streamlit run IDM_Verification.py --server.port 8001
```

---

## Deploying to Offline RHEL VM (Port 8001)

1. **Create & transfer offline wheels** (on a machine with internet, matching Python 3.9 on RHEL):
   ```powershell
   pip download -r requirements.txt -d wheels --platform manylinux2014_x86_64 --python-version 3.9 --only-binary=:all:
   tar -czf wheels.tar.gz wheels
   ```
   Copy the project and `wheels.tar.gz` to the RHEL server (e.g. `/home/applsupport/idm-verification/IDM-Verification_V2/`).

2. **Install offline into `.venv` on RHEL**:
   ```bash
   cd /home/applsupport/idm-verification/IDM-Verification_V2
   python3 -m venv .venv
   source .venv/bin/activate
   tar -xzvf wheels.tar.gz
   pip install --no-index --find-links=./wheels -r requirements.txt
   ```

3. **Open port 8001** (if `firewalld` is active):
   ```bash
   sudo firewall-cmd --permanent --add-port=8001/tcp
   sudo firewall-cmd --reload
   ```

4. **Run in background with `nohup`**:
   ```bash
   nohup /home/applsupport/idm-verification/IDM-Verification_V2/.venv/bin/python -m streamlit run IDM_Verification.py \
     --server.port 8001 \
     --server.address 0.0.0.0 \
     --server.headless true \
     > streamlit.log 2>&1 &

   tail -f streamlit.log
   ```
   Open in browser: `http://<RHEL_VM_IP>:8001`

5. **Stop the background process**:
   ```bash
   pkill -f "streamlit run IDM_Verification.py"
   ```

---

## How to Use (QA Workflow)

### Step 1 — Choose Input & Configure Endpoint (Sidebar)
1. **Source Type**:
   - Choose **IDM Excel (.xlsx)** and upload your spec file. Optionally switch **Spec Layer Band** (`AUTO`, `GENERIC`, or `GATEWAY`) or **Worksheet**.
   - Or choose **Raw Request JSON**, paste/upload a JSON payload, and click **Parse JSON into Test Rules**.
2. **Endpoint & Execution**:
   - Pick an **Environment Preset** from `presets.json` (`Custom`, `DEV`, `SIT`, `UAT`) and verify the **Target Service URL**.
   - Set **Method** (`POST` / `GET` / `PUT`), **Threads** (concurrency `1–20`), **Timeout**, and **SSL Verification** (or enable **Dry-Run** to simulate locally).
3. **Auth & Request Headers**:
   - Enter `CIMB-APIKey` and `Request-ID` (or keep **Auto-generate UUID Request-ID per call** checked). `CIMB-Timestamp` is generated live per request in WIB (`+07:00`).

### Step 2 — Review Rules & Base Payload (`1️⃣ Spec Rules & Base Payload`)
- Edit **Base Request Headers** or **Base Request Payload** directly.
- If the workbook has no sample JSON (or invalid JSON), click **✨ Auto-Synthesize JSON from Spec** to generate one from `Input` paths and `Example` values.
- Use the **Input Field Rules** table to toggle `Include`, change `M/O`, adjust `Min Len` / `Max Len`, or add `Pattern` / `LOV ID`.

### Step 3 — Preview & Run (`2️⃣ Generated Test Cases`)
- Select which **Scenario Categories** to generate.
- Uncheck `Include` on any case you want to skip, or edit `Expected HTTP` / `Expected Code` / `Expected Desc`.
- Expand **Pre-Run Payload & cURL Preview** to inspect the exact mutated payload before sending.
- Click **🚀 Run Selected Test Cases**.

### Step 4 — Inspect Results (`3️⃣ Execution Results & Inspector`)
- View **Total / Success / Fail / Pass Rate / Avg Latency** at the top.
- Filter by `Result` (`FAIL` / `SUCCESS`), `Scenario`, `Mutation`, or search text.
- Click any row in the results table to view its **Mutation Diff**, **Sent Request**, **cURL**, **Actual Response**, and **Response Schema Audit** side by side.
- Use **🔄 Re-run This Case** or **🔄 Re-run Failed Only** after fixing an issue, or click **📥 Download Styled Excel (.xlsx)** for sign-off evidence.

---

## Environment Presets (`presets.json`)

Edit `presets.json` to customize default URLs, SSL behavior, and timeouts for `DEV`, `SIT`, `UAT`, or `Custom`.

---

## Running Unit Tests

```bash
python -m unittest discover -s tests -v
```
