# Report Automation

An automated Python tool designed to streamline project reporting workflows. The script extracts core project metadata from a standardized Excel spreadsheet and dynamically injects it into a Microsoft Word document template. 

By eliminating the manual copy-paste workflow, this tool ensures absolute data consistency, prevents document formatting breakage, and automatically applies regional standard formatting to numbers and dates.

---

## 🎯 Purpose & Key Features

* **Zero Layout Breakage:** Uses a robust search-and-replace routine at the paragraph level, completely avoiding Word's native text run fragmentation issues.
* **Auto-Formatting Pipeline:** * Converts standard database timestamps or raw strings into localized dates (`DD/MM/YYYY`).
  * Transforms raw numerical values into standard Brazilian Real currency format (`R$ 1.500,00`).
* **Fail-Safe Validation:** Protects data integrity by ensuring the input folder contains exactly the files required before initiating changes. If extra background spreadsheets or documents are present, it stops immediately.
* **Automatic Version Tracking:** Every generated report is written with a unique system timestamp prefix (`YYYY-MM-DD_HH-MM-SS`), ensuring a clear historical audit trail without overwriting previous work.

---

## 📂 Repository Structure

The automation script must be executed from the project root folder. The workspace expects the following layout:

```text
report-automation/
│
├── 01_input_files/          # Drop zone for your workspace inputs
│   ├── projeto_123456.xlsx  # EXACTLY ONE Excel source file
│   └── template.docx        # EXACTLY ONE Word Template file
│
├── 02_output_files/         # Storage folder for generated reports
│
├── .gitignore               # Excludes hidden Office lockfiles and cache files from Git
├── README.md                # Repository documentation
├── report_automation.py     # Core Python automation pipeline script
└── requirements.txt         # Required third-party software packages