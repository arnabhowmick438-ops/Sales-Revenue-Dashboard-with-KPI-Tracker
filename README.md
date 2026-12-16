# 📊 AI-Powered Excel Automation & Analytics Workbook

> **Eliminating manual data processing in spreadsheets by embedding LLM capabilities directly into native Excel formulas via custom VBA.**
>
> ---

## 📊 Project Overview

| Details | Information |
|---|---|
| Project Type | Advanced Excel + VBA |
| Dataset | 500 sales order records (Jan 2024 – Dec 2025) |
| Tools | Excel, Pivot Tables, VBA Macros, Google Gemini API |
| Dashboard | 4 KPI Cards (Sales, Profit, Margin %, Quantity) |
| Charts | 9 Charts |
| Filters | 3 Interactive Slicers (Month, Region, Year) |
| Macro Buttons | 4 (Gemini Assistant, Refresh, Reset, Full Screen) |
| AI Feature | Ask questions about the sales data using Gemini |

## 🖼️ Dashboard Preview

<img width="1317" height="699" alt="dashboard" src="https://github.com/user-attachments/assets/70a2d99c-bb47-4ca7-808a-f80bd77c1bed" />

### Key KPIs

<img width="827" height="79" alt="kpi" src="https://github.com/user-attachments/assets/e9857e51-24d1-4387-a4e9-2945d38f9b7d" />

### Slicers, Charts and Macro Buttons

<table>
  <tr>
    <td width="22%" valign="top" align="center">
      <b>Slicers</b><br><br>
      <img width="100%" alt="slicers" src="https://github.com/user-attachments/assets/27d3e52a-a058-4c00-a9a2-065619ee64d3" />
    </td>
    <td width="78%" valign="top" align="center">
      <b>Charts</b><br><br>
      <img width="100%" alt="charts" src="https://github.com/user-attachments/assets/2be5a4e2-5f97-43bc-913f-70a659e10fa8" />
      <br><br>
      <b>Macro Buttons</b><br><br>
      <img width="100%" alt="macros" src="https://github.com/user-attachments/assets/945b0f00-8c38-4da2-a8d2-675ba2bcce44" />
    </td>
  </tr>
</table>

---

## 📌 Executive Summary & Business Value
Data analysts frequently lose hours exporting CSVs, cleaning unstructured text, and running repetitive classification or summarization tasks across external tools. This macro-enabled workbook (`Project.xlsm`) bridges that gap by connecting Microsoft Excel directly to an external AI API.

By turning AI prompts into reusable custom worksheet functions (UDFs), analysts can enrich datasets, categorize qualitative feedback, and generate automated insights dynamically at scale without leaving the spreadsheet environment.

---


## 🏗️ Technical Architecture & Workflow

```text
+-------------------+      +-----------------------+      +--------------------+
|   Excel Sheet     | ---> |   Custom VBA Module   | ---> |   External AI API  |
| (Raw Data + UDFs) | <--- | (HTTP POST & Parsing) | <--- |   (JSON Response)  |
+-------------------+      +-----------------------+      +--------------------+
```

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
├── Module1.bas           # Core VBA source code (UDFs, HTTP POST requests, JSON parsing)
├── Project.xlsm          # Macro-enabled Excel workbook with pre-configured API setup
├── dashboard.png         # Dashboard screenshot
└── README.md             # Project documentation and execution guide
```

---
## 🚀 Setup & Execution

1. **Download the Repository:**
   Download `Project.xlsm` from this repository.
2. **Unblock Windows Security Flag:**
   Right-click `Project.xlsm` > select **Properties** > check **Unblock** > click **OK** *(permits Windows to execute local macros)*.
3. **Enable Macros:**
   Open `Project.xlsm` in Microsoft Excel and click **Enable Content** on the security banner.
4. **Configure API Key:**
   On the **CONFIG** sheet, go to cell **`B2`** and replace `YOUR_API_KEY_HERE` with your personal API key.
5. **Run & Recalculate:**
   On the **AI Assistant** sheet, type a question in cell **`B3`** and click **ASK GEMINI**.

---

## 🔒 Security & Cost Governance
* **Credential Hygiene:** Always reset cell **CONFIG `B2`** back to `YOUR_API_KEY_HERE` before committing changes to avoid exposing live API keys in version control.
* **API Spend Control:** Once data enrichment completes, lock outputs via **Paste as Values** (`Ctrl + Shift + V`) to prevent redundant API calls during subsequent workbook recalculations.
