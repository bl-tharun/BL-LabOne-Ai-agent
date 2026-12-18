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
├── .github/
│   └── workflows/
│       └── ci.yml
├── app/
│   ├── main.py
│   ├── core/
│   │   ├── auth.py
│   │   └── exceptions.py
│   ├── database/
│   │   └── database.py
│   ├── routes/
│   │   └── team_import.py
│   └── services/
│       └── team_import_service.py
├── tests/
│   ├── test_team_import_unit.py
│   └── test_team_import_tidb.py
├── .env                  # Environment configuration (not committed)
├── .gitignore
├── requirements.txt
└── README.md
```

---

## 3. Team Sheet Import API

All import endpoints require `Authorization: Bearer <token>`, verified via the backend `GET /api/v1/me` endpoint, and are restricted to users with `designation.rank > 50` (configurable via `MIN_IMPORT_RANK`; `401` if missing/invalid token, `403` if rank <= 50, `503` if backend unreachable). Non-CEO uploaders may only import/update people ranked strictly below themselves, cannot modify C-level accounts, and are constrained to their own `locationId` and `coeLabId` scope. Errors are returned as `application/problem+json` (`type`, `title`, `status`, `detail`).

- `POST /api/v1/imports/team-sheet` — Uploads a `.csv` (UTF-8) or `.xlsx` file (max 5 MB) and returns `201 Created` with the import `id`, row counts, and per-row results.
- `GET /api/v1/imports/{id}` — Fetches the stored `import_job` summary and rejected row details (`404` if not found).

### Expected Excel / CSV Columns

| Column | Required Header | Cell Rules |
|---|---|---|
| `email` | Yes | Mandatory, unique per file, max 254 chars, `@bridgelabz.com` domain; matches existing users on re-import |
| `full_name` | Yes | Mandatory, max 160 characters |
| `designation` | Yes | Mandatory, designation name or code |
| `location` | Yes | Mandatory, location name or code |
| `coe_lab` | Yes | CoE lab code or name; cell may be blank (`NULL`), unknown lab is rejected |
| `manager_email` | Yes | `@bridgelabz.com` email; required for active people whose designation is not `CEO` |
| `qualification` | Yes | Mandatory, max 160 characters |
| `branch` | Yes | Mandatory, max 160 characters |
| `total_exp_months` | Yes | Mandatory, whole number between `0` and `720` |
| `joined_on` | Yes | Mandatory, explicit date in `DD/MM/YYYY` (e.g. `03/04/2024`) or ISO `YYYY-MM-DD` (e.g. `2024-04-03`) |
| `base_code` | No | Optional column; max 40 characters, stored uppercase (`NULL` when omitted or blank on create) |

### Processing Rules

1. Validates file size (<= 5 MB), extension (`.csv` or `.xlsx`), UTF-8 CSV / valid XLSX readability, headers (empty, duplicate, missing required columns), and duplicate emails inside the sheet (`skip_blank_lines=False` preserves row numbers).
2. Validates every row for field lengths, `@bridgelabz.com` email domain, experience range, explicit `DD/MM/YYYY` or `YYYY-MM-DD` joining dates, and reference lookups (`designation`, `location`, `coe_lab`).
3. Supports re-import: matches existing users by `email` and updates changed fields (`updated`) without creating duplicates, skipping unchanged rows.
4. Resolves `manager_email` in a second pass: enforces that active non-CEO people have an `ACTIVE` manager with strictly higher `designation.nrank`, rejects reporting loops, and rejects designation changes that would demote a manager to or below any active direct report's post-sheet rank.
5. Saves each employee's profile, `manager_id`, and `audit_log` row (`CREATE` / `UPDATE`) atomically inside a single savepoint per row, and records every upload in `import_job` (even when all rows are rejected).

---

## 4. Environment Configuration

Create a `.env` file in the project root. **TiDB Cloud requires TLS**, so set `TIDB_SSL_CA` to the CA bundle path relative to the project root.

```env
TIDB_HOST=
TIDB_PORT=4000
TIDB_USER=
TIDB_PASSWORD=
TIDB_DATABASE=labone_db
TIDB_SSL_CA=isrgrootx1.pem

BACKEND_BASE_URL=<your-java-backend-url>
CORS_ORIGINS=https://bl-labone-frontend.onrender.com,http://localhost:5173
MIN_IMPORT_RANK=50
```

**Important:**
- Keep database credentials and CA certificates inside `.env` / outside git.
- Never commit `.env` or real `.xlsx`/`.csv` team sheets to GitHub.

---

## 5. Local Development Setup

```cmd
python -m venv env
env\Scripts\activate
python -m pip install -r requirements.txt
python -m uvicorn app.main:app --reload
```

### Run Tests

Unit tests (offline):
```cmd
python -m unittest discover -s tests -p "test_*_unit.py" -v
```

TiDB migration integration tests (requires a running TiDB instance and `BL-LabOne-Backend` migrations):
```cmd
set RUN_TIDB_TESTS=1
set BACKEND_MIGRATIONS_DIR=..\BL-LabOne-Backend\src\main\resources\db\migration
set DATABASE_URL=mysql+pymysql://root@127.0.0.1:4000/labone_db
python -m unittest discover -s tests -v
```

### API Documentation

```text
http://127.0.0.1:8000/docs
```
