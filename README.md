<p align="center">
  <h1 align="center">GSTR-2B Automation</h1>
  <p align="center">
    <strong>Bulk GSTR-2B Download & Email Automation for Chartered Accountants</strong>
  </p>
  <p align="center">
    <a href="#features">Features</a> &middot;
    <a href="#architecture">Architecture</a> &middot;
    <a href="#getting-started">Getting Started</a> &middot;
    <a href="#configuration">Configuration</a> &middot;
    <a href="#usage">Usage</a> &middot;
    <a href="#project-structure">Project Structure</a> &middot;
    <a href="#troubleshooting">Troubleshooting</a> &middot;
    <a href="#license">License</a>
  </p>
  <p align="center">
    <img src="https://img.shields.io/badge/python-3.10%2B-blue?style=for-the-badge&logo=python&logoColor=white" alt="Python 3.10+">
    <img src="https://img.shields.io/badge/playwright-browser-green?style=for-the-badge&logo=microsoft-edge&logoColor=white" alt="Playwright">
    <img src="https://img.shields.io/badge/openpyxl-excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white" alt="OpenPyXL">
    <img src="https://img.shields.io/badge/license-MIT-orange?style=for-the-badge" alt="MIT License">
  </p>
</p>

---

## Overview

**GSTR-2B Automation** is a comprehensive desktop application purpose-built for **Chartered Accountants** who need to download GSTR-2B reconciliation data for hundreds of clients from the Indian GST Portal every month.

Instead of manually logging in for each client, solving CAPTCHAs, navigating the portal, downloading files, organizing them into folders, and emailing them — this tool reduces the entire workflow to a **single click per client** (just solve the CAPTCHA).

> **Built for scale:** Designed to handle 350+ clients in a single batch run, with detailed reporting, error recovery, and automatic email dispatch.

---

## Features

| Feature | Description |
|---|---|
| **Smart Login** | Automatically navigates to the GST portal and fills credentials. You only solve the CAPTCHA. |
| **API-First Downloads** | Extracts session cookies from the browser and downloads data via GST APIs using `curl_cffi` — 10x faster than UI clicks. |
| **Portal-Grade Excel** | Converts raw JSON into beautifully formatted `.xlsx` files that are identical to the official GST portal downloads — colors, headers, merges, and all. |
| **Auto Email** | Sends each client their GSTR-2B file via Gmail with customizable subject and body templates. |
| **IMS Detection** | Automatically detects if the "Compute GSTR-2B" step hasn't been completed on the IMS dashboard, and flags the client cleanly instead of crashing. |
| **Run Reports** | Generates a color-coded Excel summary after every batch — green for success, amber for IMS required, red for failures. |
| **Desktop GUI** | Clean native interface built with `pywebview` to select Financial Year, Quarter, or specific Month before starting the batch. |
| **Auto File Management** | Downloaded files are automatically organized into `CLIENT_NAME/GST_RETURNS/FY_YYYY_YY/GSTR_2B/` folder structure. |
| **Duplicate Detection** | SHA-256 hash comparison prevents re-downloading identical files. |
| **Comprehensive Logging** | Rotating log files, per-client CSV audit trail, and console output with timestamps. |

---

## Architecture

```
+----------------------------------------------------------+
|                  Desktop GUI (pywebview)                 |
|            Select FY / Quarter / Month -> Fetch          |
+-----------------------------+----------------------------+
                              |
                              v
+----------------------------------------------------------+
|                  Orchestrator (main.py)                  |
|   Reads client list -> Loops -> Coordinates all steps    |
+---------+----------+----------+----------+---------+-----+
          |          |          |          |         |
          v          v          v          v         v
     +--------+ +--------+ +--------+ +--------+ +-------+
     |Browser | |  API   | | Excel  | | Email  | | File  |
     | Login  | |Download| |Convert | |Dispatch| |Manager|
     |        | |        | |        | |        | |       |
     |Playwrgt| |curl_cfi| |openpyxl| |yagmail | |SHA-256|
     |+CAPTCHA| |  +TLS  | | +style | | +Gmail | |+organz|
     +--------+ +--------+ +--------+ +--------+ +-------+
```

### How a Single Client is Processed

```
1. Browser opens GST login page, credentials auto-filled
2. User solves CAPTCHA and clicks Login
3. Session cookies extracted from browser, browser context closed
4. API call via curl_cffi to check GSTR-2B availability (IMS pre-check)
5. API call to download GSTR-2B JSON data
6. JSON converted to portal-format Excel (.xlsx)
7. File moved to client's organized folder
8. Email sent to client with the Excel attachment
9. Result logged (CSV + console + run report)
```

---

## Getting Started

### Prerequisites

| Requirement | Details |
|---|---|
| **Python** | 3.10 or higher |
| **OS** | Windows 10/11 (primary), macOS/Linux (untested) |
| **Browser** | Chromium (auto-installed by Playwright) |
| **Gmail** | App Password required for email automation ([Generate here](https://myaccount.google.com/apppasswords)) |

### Installation

```bash
# 1. Clone the repository
git clone https://github.com/your-username/gstr2b-automation.git
cd gstr2b-automation

# 2. Create a virtual environment
python -m venv venv
venv\Scripts\activate        # Windows
# source venv/bin/activate   # macOS/Linux

# 3. Install dependencies
pip install -r requirements.txt

# 4. Install Chromium for Playwright
playwright install chromium
```

---

## Configuration

### Step 1: Environment Variables

Copy the template and fill in your credentials:

```bash
cp .env.example .env
```

Edit `.env`:

```env
GMAIL_USER=your-email@gmail.com
GMAIL_APP_PASSWORD=xxxx xxxx xxxx xxxx
```

| Variable | Required | Description |
|---|---|---|
| `GMAIL_USER` | Yes | Your Gmail address for sending emails |
| `GMAIL_APP_PASSWORD` | Yes | Gmail App Password ([Generate](https://myaccount.google.com/apppasswords)) |
| `EXCEL_PATH` | No | Path to client register Excel (default: `./data/working/GST_REGISTER.xlsx`) |
| `BASE_CLIENTS_PATH` | No | Root folder for client downloads (default: `./data/clients`) |

### Step 2: Client Register Excel

Place your client register at `data/working/GST_REGISTER.xlsx` with the following columns:

| Column | Required | Example | Description |
|---|---|---|---|
| `CLIENT_NAME` | Yes | `RADHARANI` | Display name for the client |
| `CLIENT_ID` | Yes | `24ABCDE1234F1Z5` | GSTIN / Registration Number |
| `USERNAME` | Yes | `gst_user` | GST portal login username |
| `PASSWORD` | Yes | `********` | GST portal login password |
| `MAIL_ID` | Yes | `client@email.com` | Client email for sending GSTR-2B |
| `RUN` | Yes | `Y` / `N` | `Y` = process this client, `N` = skip |

> **Important:** The Excel file contains sensitive credentials and is **never tracked by Git**. Keep it secure.

---

## Usage

### Launch the Desktop App

```bash
python src/app/desktop_app.py
```

### Desktop Interface

1. **Select the Excel file** containing your client register
2. **Choose the download period:**
   - Financial Year only — downloads all 12 months
   - Financial Year + Quarter — downloads 3 months
   - Financial Year + Quarter + Month — downloads 1 specific month
3. **Toggle email automation** (optional) — customize subject/body if needed
4. **Click Fetch** — the batch begins

### What Happens Next

For each client marked `RUN=Y`:

| Step | What Happens | User Action |
|---|---|---|
| 1 | Browser opens, credentials auto-filled | Solve CAPTCHA, click Login |
| 2 | Session extracted, browser closes | None (automatic) |
| 3 | GSTR-2B downloaded via API | None (automatic) |
| 4 | Excel file generated and saved | None (automatic) |
| 5 | Email sent to client | None (automatic) |

### Build Standalone Executable

```bash
python build.py
# Output: dist/GSTR2B_Automation/
```

---

## Project Structure

```
gstr2b-automation/
|
|-- src/
|   |-- app/
|   |   |-- desktop_app.py          # pywebview desktop GUI entry point
|   |
|   |-- core/
|   |   |-- config.py               # Centralized configuration (env vars)
|   |   |-- main.py                 # Batch orchestrator
|   |   |-- gst_portal.py           # Playwright browser automation
|   |   |-- gst_api.py              # curl_cffi API client
|   |   |-- json_to_excel.py        # JSON to portal-format Excel converter
|   |   |-- email_sender.py         # Gmail dispatch via yagmail
|   |   |-- file_manager.py         # FY logic, folder operations, dedup
|   |   |-- run_log.py              # Logging + CSV audit trail
|   |   |-- run_report.py           # Post-run Excel summary generator
|   |   |-- folders.py              # Client folder structure creator
|   |
|   |-- frontend/
|       |-- frontend.html           # Desktop UI layout
|       |-- frontend.css            # Styling
|       |-- frontend.js             # UI logic and API bridge
|
|-- data/                           # Git-ignored, local data only
|   |-- clients/                    # Downloaded GSTR-2B files per client
|   |-- working/                    # Client register Excel
|
|-- logs/                           # Git-ignored, runtime logs
|
|-- .env                            # Git-ignored, your credentials
|-- .env.example                    # Template for credentials
|-- .gitignore                      # Privacy rules
|-- build.py                        # PyInstaller build script
|-- requirements.txt                # Python dependencies
|-- LICENSE                         # MIT License
|-- README.md                       # This file
```

---

## Troubleshooting

<details>
<summary><strong>"No module named 'loguru'"</strong></summary>

Your virtual environment isn't activated, or the dependencies weren't installed.

```bash
venv\Scripts\activate
pip install -r requirements.txt
```
</details>

<details>
<summary><strong>"MergedCell object attribute 'value' is read-only"</strong></summary>

This is an `openpyxl` internal limitation. The application includes an automatic monkey-patch to handle this. If you still see it, ensure you are running the latest version of the code.
</details>

<details>
<summary><strong>Client flagged as "IMS_REQUIRED"</strong></summary>

The GSTR-2B for this client hasn't been generated yet because the IMS step is pending. To fix:

1. Log in to the GST portal manually for this client
2. Go to **Services > Returns > Invoice Management System (IMS)**
3. Review invoices, then click **"Compute GSTR-2B"**
4. Re-run the automation
</details>

<details>
<summary><strong>CAPTCHA timeout (2 minutes exceeded)</strong></summary>

The script waits up to 2 minutes for you to solve the CAPTCHA. If you miss it, the client is skipped and logged as `LOGIN_FAIL`. Simply re-run with that client's `RUN` column set to `Y`.
</details>

<details>
<summary><strong>"GSTR-2B not available for this period"</strong></summary>

The GST portal hasn't generated the GSTR-2B for this period yet. This typically happens if:
- The client hasn't filed GSTR-3B for the previous period
- The GSTR-2B cut-off date hasn't passed yet
- The filing deadline for the period hasn't arrived
</details>

---

## Security and Privacy

- **Credentials are never committed to Git** — Gmail passwords and client data are loaded from `.env` files and local Excel sheets, both of which are in `.gitignore`.
- **Session cookies are ephemeral** — extracted from the browser, used for API calls, and discarded after each client.
- **No cloud storage** — all data stays on your local machine. Nothing is uploaded anywhere.

---

## Contributing

Contributions are welcome. If you'd like to improve this tool:

1. Fork the repository
2. Create a feature branch (`git checkout -b feature/amazing-feature`)
3. Commit your changes (`git commit -m 'Add amazing feature'`)
4. Push to the branch (`git push origin feature/amazing-feature`)
5. Open a Pull Request

---

## License

This project is licensed under the **MIT License** — see the [LICENSE](LICENSE) file for details.

---

## Disclaimer

This is an independent, third-party automation tool. It is **not** affiliated with, endorsed by, or connected to the **Goods and Services Tax Network (GSTN)** or the **Government of India**.

Use this tool responsibly and ensure compliance with the GST portal's terms of service. The authors are not responsible for any misuse or consequences arising from the use of this software.

---

<p align="center">
  <sub>Built for CAs who value their time</sub>
</p>
