# CarsPlus v3.43.1 & PPSR-B2G Background Windows RPA Worker

Background Python RPA worker that monitors `test@valleyauctions.com.au` via IMAP every 30 seconds and automates:

1. **Email Monitoring & Extraction** — Ignores non-vehicle mail, extracts Vendor/Dealer Name, Account Key, VIN (17-char ISO 3779), Rego, Year, Make, Model, Style, Colour, and Purchase Price (Regex + optional OpenAI-compatible LLM), and flags missing mandatory fields (`VIN` or `Account Key`) for manual review.
2. **Step 1: CarsPlus Pickup Booking** (`pywinauto`, `backend="win32"`) — Connects to `CarsPlus - Valley Motor Auctions Pty Ltd - v3.43.1`, triggers **Daily Jobs > Pickup > Pickups** (`Ctrl+U`), sets `Account Type=DEALER`, `Division=VEHICLES`, `Category=VEHICLE`, `Purch./Cons.=PURCHASE`, enters `Account Key` (or searches via `Find By: Dealers by Name`), populates row 1 of **Vehicle Details**, saves, and captures the generated **MTA No (Stock No)**.
3. **Step 2: PPSR Check (`New PPSR Batch` & B2G Web Portal)** — Runs **Daily Jobs > PPSR - WOVR > New PPSR Batch** (`Batch Type=ITEMS RECEIVED` -> `Get Batch` -> verifies `NOT CHECKED` -> `OK`), automates `http://192.168.199.12/PPSR/PPSR-Batch.aspx?BatchNum=<BatchNo>` via Playwright (ensures `Send` checkbox is ticked -> clicks `Send Batch` -> waits for `PPSRBatchResult.aspx` -> verifies `PPSR Status == CLEARED` and `WOVR Status == CLEAR` -> captures compliance screenshot), and returns to CarsPlus (**Process REVS Reply** / **PPSR - Batch Details**) to sync `CLEARED` back to the vehicle record.
4. **Step 3: Payment Approval (`Alter Payment Status`)** — **Only** when `PPSR Status == CLEARED` and `WOVR Status == CLEAR`, searches by MTA No (or Rego), verifies `Tax Invoice \ Statutory Documents Received = YES`, `Stat Dec Received = YES`, `Dispute = NO`, and `PPSR Status = CLEARED`, clicks `Update`, confirms `WITHHOLD` -> `OK TO PAY`, and clicks `OK`. Otherwise leaves `WITHHOLD` and emails an alert.

---

## Windows Installation & Setup

```powershell
# 1. Create and activate virtual environment (Windows, Python 3.10+)
python -m venv .venv
.\.venv\Scripts\Activate.ps1

# 2. Install dependencies and Playwright Chromium browser
pip install -r requirements.txt
playwright install chromium
```

### Configure `config.env`

1. Open `config.env` and verify the mailbox address spelling:
   - Expected: `test@valleyauctions.com.au` (avoid typo `valleyauctins.com.au` — the worker warns at startup if that typo is present).
2. Set `IMAP_HOST`, `IMAP_USER`, `IMAP_PASSWORD`, and `ALERT_EMAIL_TO` (plus SMTP settings for `WITHHOLD` / manual-review alerts).
3. Copy `vendor_map.example.json` to `vendor_map.json` (and update `VENDOR_MAP_FILE=./vendor_map.json`) to map frequent dealer names directly to CarsPlus `AccountKey` codes.

---

## Safe Verification Before Live Execution

### 1. Inspect CarsPlus v3.43.1 Win32 Controls (Recommended)
With `CarsPlus - Valley Motor Auctions Pty Ltd - v3.43.1` open on Windows, dump its Win32 control tree:
```powershell
python bot_worker.py --config config.env --inspect-ui
```
If any Delphi control captions or class names differ on your CarsPlus workstation, create `ui_selectors.json` overriding keys from `DEFAULT_UI_SELECTORS` in `bot_worker.py` and set `UI_SELECTORS_FILE=./ui_selectors.json` in `config.env`.

### 2. Run in Dry-Run Mode First (`DRY_RUN=true`)
Test against a sample `.eml` file without touching CarsPlus or marking inbox mail as read:
```powershell
python bot_worker.py --config config.env --dry-run --test-email sample_intake.eml
```
Test one real IMAP poll cycle in dry-run mode (uses `BODY.PEEK[]` so emails remain `UNSEEN`):
```powershell
python bot_worker.py --config config.env --dry-run --once
```

### 3. Optional: Attach Playwright to the Browser Opened by CarsPlus
If you prefer Playwright to attach to the Chromium/Edge window launched by CarsPlus instead of opening `PPSR-Batch.aspx?BatchNum=<BatchNo>` directly, launch Chrome/Edge with:
```powershell
msedge.exe --remote-debugging-port=9222
```
and set `PLAYWRIGHT_CDP_URL=http://127.0.0.1:9222` in `config.env`.

---

## Running as a Background Windows Worker

Once dry-run logs look accurate, set `DRY_RUN=false` in `config.env` (or pass `--live`).

> **Important:** Because `pywinauto` automates the active Windows desktop session, the worker **must run inside the same logged-in interactive desktop session** where CarsPlus v3.43.1 is running (do **not** run as a Session 0 Windows Service).

Recommended ways to run in the background inside the logged-in desktop session:

1. **Windowless background Python (`pythonw.exe`):**
   ```powershell
   Start-Process -FilePath ".\.venv\Scripts\pythonw.exe" -ArgumentList "bot_worker.py --config config.env --live" -WorkingDirectory "$PWD"
   ```
2. **Windows Task Scheduler:**
   - Trigger: *At log on* (for the CarsPlus operator user).
   - Security option: *Run only when user is logged on*.
   - Action: `C:\path\to\.venv\Scripts\pythonw.exe` with arguments `bot_worker.py --config config.env --live` and *Start in* set to the repo folder.

Logs rotate automatically in `./logs/bot_worker.log`, PPSR evidence screenshots are saved in `./logs/ppsr_evidence/`, and idempotency/audit state is stored in `./data/rpa_state.db`.

---

## Running Automated Tests

```bash
pytest -v test_bot_worker.py
```
