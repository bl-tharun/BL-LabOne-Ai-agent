# BL-LabOne-Ai-agent

## 1. Project Overview

BL-LabOne is an internal application designed to manage employee information, organizational structure, project activities, and task tracking across BridgeLabz CoE Labs.

### Technology Stack

| Component | Technology |
|---|---|
| Backend Framework | FastAPI |
| Programming Language | Python 3.12 |
| Database | TiDB Cloud (MySQL compatible) |
| ORM | SQLAlchemy |
| Data Processing | Pandas |
| Excel Processing | OpenPyXL |
| API Documentation | Swagger UI |
| Database Driver | PyMySQL |

---

## 2. Project Structure

```text
BL-LabOne-Ai-agent/
│
├── app/
│   ├── main.py
│   │
│   ├── database/
│   │   └── database.py
│   │
│   ├── routes/
│   │   └── team_import.py
│   │
│   └── services/
│       └── team_import_service.py
│
├── tests/
│   └── test_team_import_service.py
│
├── .env                  # Database configuration (not committed)
├── .gitignore
├── requirements.txt
└── README.md
```

---

## 3. Team Sheet Import

**Supported File Formats:**
- `.xlsx`
- `.csv`

### Expected Excel / CSV Columns

| Column | Required | Format / Rules |
|---|---|---|
| `email` | Yes | Unique per file, max 254 chars, `@bridgelabz.com` domain; used to match existing users on re-import |
| `full_name` | Yes | Max 160 characters |
| `designation` | Yes | Designation name or code |
| `location` | Yes | Location name or code |
| `coe_lab` | Yes | CoE lab code or name |
| `manager_email` | Conditional | `@bridgelabz.com` email; required for active people whose designation requires a manager (may be blank for top-level roles such as CEO) |
| `qualification` | Yes | Max 160 characters |
| `branch` | Yes | Max 160 characters |
| `total_exp_months` | Yes | Whole number between `0` and `720` |
| `joined_on` | Yes | Valid date in `DD/MM/YYYY` format (e.g. `03/04/2024`) |
| `base_code` | No | Optional column; left empty (`NULL`) when omitted or blank |

### Processing Rules

1. Validates file extension (`.csv` or `.xlsx`), headers (empty, duplicate, missing required columns), and duplicate emails inside the sheet.
2. Validates every row for field lengths, `@bridgelabz.com` email domain, experience range, explicit day-first (`DD/MM/YYYY`) or ISO (`YYYY-MM-DD`) joining dates, and reference lookups (`designation`, `location`, `coe_lab`).
3. Supports re-import: matches existing users by `email` and updates their fields (`updated`) instead of rejecting duplicates, while inserting new users (`created`).
4. Resolves `manager_email` in a second pass after all rows are processed, enforcing that every active person whose designation requires a manager has an active, strictly higher-ranked manager with no reporting loops.
5. Isolates database errors per row via savepoints so a single invalid record does not abort the entire import.

---

## 4. Database Configuration

The application uses TiDB Cloud as its database. Database connection details are maintained in the root `.env` file.

### Environment Variables

Create a `.env` file in the project root:

```env
TIDB_HOST=
TIDB_PORT=4000
TIDB_USER=
TIDB_PASSWORD=
TIDB_DATABASE=labone_db
```

**Important:**
- Keep database credentials inside `.env`.
- Never commit `.env` or real `.xlsx`/`.csv` team sheets to GitHub.

---

## 5. Local Development Setup

### Prerequisites

- Python 3.12
- Git
- TiDB Cloud database access

### Setup & Run

```cmd
python -m venv env
env\Scripts\activate
python -m pip install -r requirements.txt
python -m uvicorn app.main:app --reload
```

### Run Unit Tests

```cmd
python -m unittest discover -s tests -v
```

### API Documentation

```text
http://127.0.0.1:8000/docs
```
