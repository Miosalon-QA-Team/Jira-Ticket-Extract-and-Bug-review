# Jira Ticket Automation Workspace

Automated workspace for Atlassian Jira Cloud (MIOS project) to sync customer support tickets into Excel reports and generate structured weekly Bug Review meeting documents.

---

## 📂 Workspace Folder Structure

```text
Jira - Sheet updation Automation/
├── common_inputs/                  # Shared configuration & credentials
│   ├── Credentials                 # Jira API credentials & domain (ignored by Git)
│   └── config.properties          # Date range filters & reviewer names
│
├── excel_inputs/                   # Excel sync specifications, inputs & outputs
│   ├── Issue                       # Original business requirements for Excel sync
│   ├── Jira_Excel_Automation_Analysis.md # Technical feasibility analysis
│   └── Jira status VX.xlsx         # Generated versioned Excel spreadsheets (ignored by Git)
│
├── review_document_inputs/         # Bug Review meeting documents & templates
│   ├── Bug review requirement     # Master guidelines & formatting template
│   └── Bug_Review_*.md             # Generated Bug Review reports
│
├── scripts/                        # Python automation scripts
│   ├── sync_jira_excel.py          # Jira to Excel synchronization script
│   └── generate_bug_review.py      # Bug Review document generator
│
└── project_setup/                  # Setup, dependencies & documentation
    ├── .gitignore                  # Git ignore rules (configured via core.excludesfile)
    ├── README.md                   # Full documentation & execution guide
    └── requirements.txt            # Python library dependencies
```

---

## 🛠️ Setup Instructions

### 1. Prerequisites
Ensure **Python 3.9+** is installed on your system.

### 2. Install Dependencies
```bash
pip install -r project_setup/requirements.txt
```

### 3. Credentials Configuration
Create or verify your [common_inputs/Credentials](file:///Users/vinothpandian/Documents/Jira%20-%20Sheet%20updation%20Automation/common_inputs/Credentials) file:
```text
Jira Login credentials:
User Name: your-email@waffor.com
passward: your_password_here

Domain: https://your-domain.atlassian.net

API Key: ATATT3xFfGF0p...
```
*(The scripts read the subdomain from the `Domain` field and authenticate via the `API Key`)*.

---

## 🚀 How to Run

### 1. Synchronize Jira to Excel Spreadsheet
* **Using [common_inputs/config.properties](file:///Users/vinothpandian/Documents/Jira%20-%20Sheet%20updation%20Automation/common_inputs/config.properties):**
  Edit `START_DATE`, `END_DATE`, `ENGINEER_NAME`, and `QA_NAME`, then run:
  ```bash
  python3 scripts/sync_jira_excel.py
  ```
* **Using Command-line Date Overrides:**
  ```bash
  python3 scripts/sync_jira_excel.py --start-date 2026-11-01 --end-date 2026-11-15
  ```
  *Output is saved automatically as versioned files (e.g. `Jira status V1.xlsx`, `Jira status V2.xlsx`) inside [excel_inputs/](file:///Users/vinothpandian/Documents/Jira%20-%20Sheet%20updation%20Automation/excel_inputs/).*

---

### 2. Generate Bug Review Meeting Document
* **Using [common_inputs/config.properties](file:///Users/vinothpandian/Documents/Jira%20-%20Sheet%20updation%20Automation/common_inputs/config.properties) dates:**
  ```bash
  python3 scripts/generate_bug_review.py
  ```
* **Using Custom Date Range via CLI:**
  ```bash
  python3 scripts/generate_bug_review.py --start-date 2026-11-09 --end-date 2026-11-15
  ```
  *Output documents are saved directly into [review_document_inputs/](file:///Users/vinothpandian/Documents/Jira%20-%20Sheet%20updation%20Automation/review_document_inputs/).*
