<div align="center">

# 👥 Users Data Processing & Outlook Database System

## CSV → Excel Automation • Data Cleansing • SQLite Persistence

[![Category](https://img.shields.io/badge/Category-Data%20Processing-blue)](https://pandas.pydata.org/)
[![Category](https://img.shields.io/badge/Category-Data%20Cleansing-purple)](https://en.wikipedia.org/wiki/Data_cleansing)
[![Category](https://img.shields.io/badge/Category-Database%20Automation-green)](https://www.sqlite.org/index.html)
[![Language](https://img.shields.io/badge/Language-Python-yellow)](https://www.python.org/)
[![Input](https://img.shields.io/badge/Input-CSV-orange)](https://datatracker.ietf.org/doc/html/rfc4180)
[![Output](https://img.shields.io/badge/Output-Excel%20%26%20SQLite-brightgreen)](https://www.sqlite.org/)

*Automated pipeline for user data extraction, normalization, enrichment, and database storage*

</div>

---

<div align="center">

## 🏢 Project Overview

[![Overview](https://img.shields.io/badge/Overview-ETL%20Pipeline-blue)](https://en.wikipedia.org/wiki/Extract,_transform,_load)
[![Domain](https://img.shields.io/badge/Domain-User%20Directory%20Management-purple)](https://en.wikipedia.org/wiki/Identity_management)

</div>

This project is a **Python-based ETL system** that processes raw **CSV user exports**, transforms them into **clean Excel datasets**, normalizes **department names and personal names**, and finally persists the data into a **SQLite database**.

It is designed for:
- 👨‍💼 User directory management
- 🗂️ Organizational data normalization
- 🗄️ Local analytical databases
- 📊 Reporting-ready Excel outputs

---

## ⚙️ Key Capabilities

> 🔗 **Official References**
>
> * **ETL (Extract–Transform–Load)** — Wikipedia  
> * **SQLite Database Engine** — SQLite.org  
> * **CSV Format (RFC 4180)** — IETF  

### 🔧 Processing Features

* **[CSV ingestion](https://pandas.pydata.org/docs/reference/api/pandas.read_csv.html)** with error-tolerant parsing
* **Automated Excel generation** using **[openpyxl](https://openpyxl.readthedocs.io/)**
* **Department name normalization** via controlled mapping dictionary
* **Personal name restructuring** (surname / firstname / patronymic logic)
* **Unicode & locale-aware text normalization**
* **Incremental Excel sheet creation by date**
* **SQLite database creation & persistence**
* **Duplicate-safe inserts** using unique constraints
* **Audit-friendly logging via console output**

---

## 📂 Project Structure

```text
├── input_file/
│   └── users_cbu.uz_YYYY-MM-DD.csv   # Raw input CSV
│
├── output_file/
│   └── users_data.xlsx               # Processed Excel output
│
├── data_extraction.py                # CSV → Excel logic
├── data_filtering.py                 # Department & name normalization
├── database.py                       # SQLite DB logic
├── main.py                           # Orchestration script
└── README.md
```

## 🖥️ Execution Environment

### 🐍 Python
- **[Python ≥ 3.9](https://www.python.org/)**

### 💻 Operating Systems
- **[Windows](https://www.microsoft.com/windows)**
- **[Linux](https://www.kernel.org/)**
- **[macOS](https://www.apple.com/macos/)**

---

### 📦 Core Libraries

| Library | Purpose                    | Official Documentation |
|--------|----------------------------|------------------------|
| pandas | Data processing             | [pandas.pydata.org](https://pandas.pydata.org/) |
| openpyxl | Excel IO & formatting     | [openpyxl.readthedocs.io](https://openpyxl.readthedocs.io/) |
| sqlite3 | Embedded database          | [Python sqlite3 docs](https://docs.python.org/3/library/sqlite3.html) |
| os | File system handling            | [Python os module docs](https://docs.python.org/3/library/os.html) |


---

## ▶️ How to Run

### 1️⃣ Prepare Input File

Place your CSV file in:
```text
input_file/users_cbu.uz_YYYY-MM-DD.csv
```

⚠️ **CSV must be semicolon-separated (`;`)**

---

### 2️⃣ Configure Processing Date

In `main.py`:

```python
date_input = '2025-12-05'
```

This value controls:
- Excel sheet name
- Database filename
- Processing scope

---

### 3️⃣ Run the Pipeline

```bash
python main.py
```

## 🔄 Processing Workflow

### 1️⃣ Extraction
- CSV loaded with encoding safety
- Invalid rows skipped automatically

### 2️⃣ Transformation
- Department names mapped to official canonical names
- Full names reordered:
  - Handles patronymics (`o‘g‘li`, `qizi`)
  - Detects surname by linguistic suffixes
- Empty and malformed values cleaned

### 3️⃣ Loading
- Excel file updated or appended
- SQLite database created per execution date
- Records inserted with deduplication

---

## 🗄️ SQLite Database Schema

**Table:** `users_outlook_data`

Key fields include:
- `unique_email` (unique constraint)
- `full_name`
- `description` (department)
- `authentication` (LDAP / OAuth / Internal)
- `role`
- `groups`
- `item_limit`, `disk_size_limit_kb`
- `last_login_utc`
- `publish_in_gal`

### 📌 Database file:
```text
users_data_YYYY_MM_DD.db
```

## 📊 Output Artifacts

### 🟦 Excel File
- One sheet per execution date
- Clean, normalized, reporting-ready

### 🟩 SQLite Database
- Query-ready relational storage
- Suitable for dashboards & analysis tools

---

## ⚠️ Important Notes
- Department mappings are deterministic and explicit
- New department variants require mapping updates
- CSV column names must match expected schema
- Database insert uses `INSERT OR IGNORE` for safety

---

## 👨‍💻 Intended Users
- IT administrators
- Data analysts
- HR / user directory teams
- Compliance & audit units

---

<div align="center">

## 👨‍💻 Made By

[![GitHub](https://img.shields.io/badge/GitHub-Outlook%20Data%20Filtering-blue?logo=github)](https://github.com/qaxramoncbu)

</div>
