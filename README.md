📊 AI-Powered Excel Automation & Analytics Workbook
Eliminating manual data processing in spreadsheets by embedding LLM capabilities directly into native Excel formulas via custom VBA.

📌 Executive Summary & Business Value
Data analysts frequently lose hours exporting CSVs, cleaning unstructured text, and running repetitive classification or summarization tasks across external tools. This macro-enabled workbook (project.xlsm) bridges that gap by connecting Microsoft Excel directly to an external AI API.

By turning AI prompts into reusable custom worksheet functions (UDFs), analysts can enrich datasets, categorize qualitative feedback, and generate automated insights dynamically at scale without leaving the spreadsheet environment.

<img width="1317" height="699" alt="dashboard" src="https://github.com/user-attachments/assets/bbc64586-3ddc-447a-ad1e-5290188097cc" />







🏗️ Technical Architecture & Workflow
+-------------------+      +-----------------------+      +--------------------+
|   Excel Sheet     | ---> |   Custom VBA Module   | ---> |   External AI API  |
| (Raw Data + UDFs) | <--- | (HTTP POST & Parsing) | <--- |   (JSON Response)  |
+-------------------+      +-----------------------+      +--------------------+
### Key Features & Engineering Highlights
* **Native Formula Integration:** Engineered custom User-Defined Functions (UDFs) in VBA to execute LLM API calls directly within standard Excel cells alongside native analytical formulas (`IF`, `VLOOKUP`, `INDEX/MATCH`).
* **Automated Batch Processing:** Leveraged Excel's native calculation engine to dynamically enrich, clean, and categorize unstructured text across multi-row datasets without external scripts or CSV exports.
* **Zero-Dependency Architecture:** Built entirely using native Windows COM/HTTP libraries (`MSXML2.XMLHTTP`) and custom JSON parsing, eliminating external server overhead, Python runtime dependencies, or third-party add-ins.

---

## 🛠️ Tech Stack & Prerequisites
* **Core Technologies:** Microsoft Excel, VBA (Visual Basic for Applications), REST APIs, JSON Parsing, `MSXML2.XMLHTTP`
* **Environment:** Windows OS (Desktop Excel with macro execution enabled)
* **Authentication:** Active API key from a supported LLM provider

---

## 📁 Repository Structure

```text
├── src/
│   └── Module1.bas       # Core VBA source code (UDFs, HTTP POST requests, JSON parsing)
├── project.xlsm          # Macro-enabled Excel workbook with pre-configured API setup
└── README.md             # Project documentation and execution guide

---
## 🚀 Setup & Execution

1. **Download the Repository:**
   Download `project.xlsm` from this repository.
2. **Unblock Windows Security Flag:**
   Right-click `project.xlsm` > select **Properties** > check **Unblock** > click **OK** *(permits Windows to execute local macros)*.
3. **Enable Macros:**
   Open `project.xlsm` in Microsoft Excel and click **Enable Content** on the security banner.
4. **Configure API Key:**
   Navigate to cell **`B1`** and replace `YOUR_API_KEY_HERE` with your personal API key.
5. **Run & Recalculate:**
   Press **`Ctrl + Alt + F9`** to trigger a full workbook recalculation and execute the custom AI functions.

---

## 🔒 Security & Cost Governance
* **Credential Hygiene:** Always reset cell `B1` back to `YOUR_API_KEY_HERE` before committing changes to avoid exposing live API keys in version control.
* **API Spend Control:** Once data enrichment completes, lock outputs via **Paste as Values** (`Ctrl + Shift + V`) to prevent redundant API calls during subsequent workbook recalculations[cite: 1].
