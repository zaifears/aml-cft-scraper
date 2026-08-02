# 🕵️‍♂️ AML/CFT Scraper Utility

> **A high-speed, stealth-enabled browser automation utility built to streamline Anti-Money Laundering & Combating the Financing of Terrorism (AML/CFT) investigations.**

---

This tool autonomously navigates complex, dynamic e-commerce and "Diamond Top-up" platforms to extract illicitly used personal bKash payment gateway numbers. It logs transaction types, captures synchronized forensic screenshots, and outputs a clean Excel database for rapid compliance review.

---

## ✨ Features

- **🥷 Stealth Navigation**  
  Utilizes **Playwright** to bypass basic anti-bot protections (like Cloudflare) and interact with complex Single Page Applications (SPAs), accordions, and iframes.

- **⚡ Concurrent Batch Processing**  
  Uses `ThreadPoolExecutor` to scan multiple high-risk URLs simultaneously, reducing manual investigation time from minutes per site to seconds per batch.

- **📸 Forensic Evidence Collection**  
  Automatically captures and names screenshots at crucial transaction steps (*Homepage*, *Gateway Trigger*, and *Final Number Reveal*).

- **📊 Automated Data Pipeline**  
  Compiles extracted mobile numbers, host URLs, and transaction types into a dynamically generated, thread-locked Excel database (`openpyxl`).

- **🔑 Manual Authentication Bridge**  
  Features a manual-login capability to pause the automation thread, allowing investigators to securely bypass CAPTCHAs or authenticate accounts before resuming headless extraction.

---

## 🚀 Setup & Installation (For Developers)

If you want to run this script directly from the source code, follow these steps:

### 📋 Prerequisites

- **Python 3.9+**
- **Microsoft Edge** browser installed on your machine.

### ⚙️ Installation

1. **Clone the repository:**
   ```bash
   git clone https://github.com/zaifears/aml-cft-scraper.git
   cd aml-cft-scraper
   ```

2. **Create and activate a virtual environment:**
   - **Windows (PowerShell):**
     ```powershell
     python -m venv .venv
     .venv\Scripts\activate
     ```
   - **Mac/Linux:**
     ```bash
     python -m venv .venv
     source .venv/bin/activate
     ```

3. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

4. **Install Playwright browsers:**
   ```bash
   playwright install chromium
   ```

### ▶️ Running the App

Run the script to launch the Tkinter GUI:
```bash
python bkash_pgw.py
```

---

## 📦 How to Compile to a Standalone Executable (`.exe`)

To share this tool with non-technical team members or run it on restricted office laptops without needing Python installed, you can compile it into a single `.exe` file using PyInstaller.

1. **Ensure your virtual environment is activated.**

2. **Install PyInstaller:**
   ```bash
   pip install pyinstaller
   ```

3. **Run the build command:**
   > **Note:** This command bundles the Playwright driver directly into the executable so it works seamlessly on other machines.
   ```powershell
   pyinstaller --onefile --windowed --add-data ".venv\Lib\site-packages\playwright\driver;playwright\driver" bkash_pgw.py
   ```

4. **Locate your output:**
   Once the process completes, navigate to the newly created `dist/` folder. Your standalone application is **`bkash_pgw.exe`**. You can move this file anywhere on your computer (e.g., your Desktop) and double-click to run it.

---

## 🖥️ How to Use the Tool

1. **Launch:** Open `bkash_pgw.exe` (or run `python bkash_pgw.py`).
2. **Dashboard:** Paste your target URLs into the text box (*exactly one URL per line*).
3. **Select Mode:**
   - **Run In Background (Checked):** Runs silently for maximum speed.
   - **Run In Background (Unchecked):** Microsoft Edge will physically open, allowing you to watch the tool navigate.
   - **Manual Login (Optional):** If a target site requires a Google login or has a strict CAPTCHA, click **Manual Login Mode**. This opens the first URL in a visible window alongside the Playwright Inspector. Complete your login manually, close the Inspector, and your session will be saved.
4. **Start:** Click **Start Processing**.

---

## 📂 Outputs

The tool generates its outputs in the exact same directory where the script or `.exe` is located:

- 📊 **`bkash_pgw_tracker.xlsx`**: An Excel file summarizing the scanned websites, mobile numbers, transaction types, and execution comments.
  > ⚠️ **Important:** Ensure this file is closed in Excel before running the tool, or it will fail due to file write permissions.

- 🖼️ **`screenshots/` folder**: Contains 3 images per successful scan (*Homepage*, *PGW*, *Number*), named specifically after the extracted mobile number.

---

## ⚠️ Disclaimer

> **Notice:** This tool was built strictly to optimize personal investigation workflows for authorized AML/CFT compliance monitoring. It is designed to interact only with publicly accessible or authorized endpoints to detect Terms of Service violations.
