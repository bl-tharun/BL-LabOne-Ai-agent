import asyncio
import importlib
import json
import os
from pathlib import Path
import re
import unittest
from unittest.mock import MagicMock, patch

from sqlalchemy import create_engine, text
from sqlalchemy.orm import sessionmaker


RUN_TIDB_TESTS = os.getenv("RUN_TIDB_TESTS") == "1"

BASE_HEADERS = [
    "email",
    "full_name",
    "designation",
    "location",
    "coe_lab",
    "manager_email",
    "qualification",
    "branch",
    "total_exp_months",
    "joined_on",
]


def _flyway_sort_key(path: Path):
    match = re.match(r"^V([\d_.]+)__", path.name)
    if not match:
        return (1, path.name)
    parts = [int(p) for p in re.split(r"[._]", match.group(1)) if p.isdigit()]
    return (0, parts, path.name)


def _split_sql_statements(sql_text: str):
    """Split a migration script into statements while respecting quotes and comments."""
    statements = []
    current = []
    in_single = False
    in_double = False
    in_line_comment = False
    in_block_comment = False
    i = 0
    length = len(sql_text)

    while i < length:
        ch = sql_text[i]
        nxt = sql_text[i + 1] if i + 1 < length else ""

        if in_line_comment:
            if ch == "\n":
                in_line_comment = False
            i += 1
            continue

        if in_block_comment:
            if ch == "*" and nxt == "/":
                in_block_comment = False
                i += 2
            else:
                i += 1
            continue

        if not in_single and not in_double:
            if ch == "-" and nxt == "-":
                in_line_comment = True
                i += 2
                continue
            if ch == "#":
                in_line_comment = True
                i += 1
                continue
            if ch == "/" and nxt == "*":
                in_block_comment = True
                i += 2
                continue

        if ch == "'" and not in_double:
            if in_single and nxt == "'":
                current.append("''")
                i += 2
                continue
            in_single = not in_single
        elif ch == '"' and not in_single:
            in_double = not in_double
        elif ch == ";" and not in_single and not in_double:
            stmt = "".join(current).strip()
            if stmt:
                statements.append(stmt)
            current = []
            i += 1
            continue

        current.append(ch)
        i += 1

    tail = "".join(current).strip()
    if tail:
        statements.append(tail)
    return statements


def _asgi_request(app, method, path, headers=None, body=b""):
    raw_headers = [
        (k.lower().encode("latin-1"), v.encode("latin-1"))
        for k, v in (headers or {}).items()
    ]
    scope = {
        "type": "http",
        "asgi": {"version": "3.0"},
        "http_version": "1.1",
        "method": method.upper(),
        "path": path,
        "raw_path": path.encode("latin-1"),
        "query_string": b"",
        "headers": raw_headers,
        "client": ("10.0.0.5", 50000),
        "server": ("testserver", 80),
        "scheme": "http",
    }

    sent = False
    status_code = 500
    resp_headers = {}
    chunks = []

    async def receive():
        nonlocal sent
        if not sent:
            sent = True
            return {"type": "http.request", "body": body, "more_body": False}
        return {"type": "http.disconnect"}

    async def send(message):
        nonlocal status_code, resp_headers
        if message["type"] == "http.response.start":
            status_code = message["status"]
            resp_headers = {
                k.decode("latin-1").lower(): v.decode("latin-1")
                for k, v in message.get("headers", [])
            }
        elif message["type"] == "http.response.body":
            chunks.append(message.get("body", b""))

    asyncio.run(app(scope, receive, send))
    return status_code, resp_headers, b"".join(chunks)


def _multipart_csv(filename, rows):
    csv_text = "\n".join(
        ",".join("" if cell is None else str(cell) for cell in row)
        for row in rows
    )
    boundary = "----TiDBTestBoundary"
    body = (
        f"--{boundary}\r\n"
        f'Content-Disposition: form-data; name="file"; filename="{filename}"\r\n'
        "Content-Type: text/csv\r\n\r\n"
        f"{csv_text}\r\n"
        f"--{boundary}--\r\n"
    ).encode("utf-8")
    return body, f"multipart/form-data; boundary={boundary}"


@unittest.skipUnless(
    RUN_TIDB_TESTS,
    "Set RUN_TIDB_TESTS=1, TIDB_TEST_URL and BACKEND_MIGRATIONS_DIR to run TiDB integration tests.",
)
class TestTeamImportTiDB(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        # Own variable, never DATABASE_URL: these tests drop and rebuild the whole database.
        db_url = os.environ["TIDB_TEST_URL"]
        migrations_dir = Path(os.environ["BACKEND_MIGRATIONS_DIR"])
        if not migrations_dir.is_dir():
            raise RuntimeError(f"BACKEND_MIGRATIONS_DIR not found: {migrations_dir}")

        base_url, db_name = db_url.rsplit("/", 1)
        if not db_name.endswith("_test"):
            raise RuntimeError(
                f"Refusing to run: database '{db_name}' must end in _test, because these tests delete its data."
            )
        admin_engine = create_engine(base_url, future=True)
        with admin_engine.begin() as conn:
            conn.execute(text(f"DROP DATABASE IF EXISTS `{db_name}`"))
            conn.execute(text(f"CREATE DATABASE `{db_name}`"))
        admin_engine.dispose()
        # The app under test reads DATABASE_URL when app.database is reloaded below.
        os.environ["DATABASE_URL"] = db_url

        cls.engine = create_engine(db_url, hide_parameters=True, future=True)
        cls.Session = sessionmaker(bind=cls.engine, autoflush=False, autocommit=False)

        migration_files = sorted(migrations_dir.glob("*.sql"), key=_flyway_sort_key)
        if not migration_files:
            raise RuntimeError(f"No .sql migration files found in {migrations_dir}")

        with cls.engine.begin() as conn:
            for sql_file in migration_files:
                for stmt in _split_sql_statements(sql_file.read_text(encoding="utf-8")):
                    conn.execute(text(stmt))

        import app.main as main_mod
        import app.database.database as db_mod
        importlib.reload(db_mod)
        importlib.reload(main_mod)
        cls.app = main_mod.app

    @classmethod
    def tearDownClass(cls):
        cls.engine.dispose()

    def setUp(self):
        self.db = self.Session()
        with self.engine.begin() as conn:
            conn.execute(text("SET FOREIGN_KEY_CHECKS = 0"))
            for table in ("audit_log", "import_job", "app_user", "coe_lab", "location"):
                conn.execute(text(f"DELETE FROM {table}"))
            conn.execute(text("SET FOREIGN_KEY_CHECKS = 1"))

            # Ensure reference data exists (insert ignore if migrations already seeded designations).
            conn.execute(text("""
                INSERT IGNORE INTO designation (code, name, nrank, home_view, logs_time) VALUES
                ('ASE', 'Associate Software Engineer', '10', 'my-day', 1),
                ('SE', 'Software Engineer', '20', 'my-day', 1),
                ('SSE', 'Senior Software Engineer', '30', 'my-day', 1),
                ('MODULE_LEAD', 'Module Lead', '50', 'my-day', 1),
                ('ENG_LEAD', 'Engineering Lead', '60', 'approvals', 0),
                ('COE_HEAD', 'Centre of Excellence Lab Head', '70', 'approvals', 0),
                ('CEO', 'Chief Executive Officer', '100', 'overview', 0)
            """))
            conn.execute(text("""
                INSERT INTO location (id, code, name) VALUES
                ('loc-1', 'BLR', 'Bengaluru'),
                ('loc-2', 'MUM', 'Mumbai')
            """))
            conn.execute(text("""
                INSERT INTO coe_lab (id, code, name, university, location_id) VALUES
                ('lab-1', 'COE_AI', 'AI CoE Lab', 'Test University', 'loc-1')
            """))
            conn.execute(text("""
                INSERT INTO app_user (
                    id, email, full_name, designation_code, location_id, status
                ) VALUES
                ('ceo-actor-id', 'ceo@bridgelabz.com', 'Chief Exec', 'CEO', 'loc-1', 'ACTIVE'),
                ('coehead-actor-id', 'coehead@bridgelabz.com', 'CoE Head', 'COE_HEAD', 'loc-1', 'ACTIVE'),
                ('eng-actor-id', 'eng@bridgelabz.com', 'Engineer User', 'SE', 'loc-1', 'ACTIVE')
            """))

    def tearDown(self):
        self.db.close()

    def _mock_me(self, user_id, designation_code, rank=None, scope=None):
        resp = MagicMock()
        desig = {"code": designation_code}
        if rank is not None:
            desig["rank"] = rank
        resp.read.return_value = json.dumps({
            "id": user_id,
            "designation": desig,
            "scope": scope or {},
        }).encode("utf-8")
        cm = MagicMock()
        cm.__enter__.return_value = resp
        return patch("urllib.request.urlopen", return_value=cm)

    def test_auth_401_403_and_ceo_201_with_audit_and_import_job(self):
        # 401 when missing token
        status, _, _ = _asgi_request(self.app, "POST", "/api/v1/imports/team-sheet")
        self.assertEqual(status, 401)

        rows = [
            BASE_HEADERS + ["base_code"],
            ["lead@bridgelabz.com", "Lead One", "Module Lead", "Bengaluru", "", "ceo@bridgelabz.com", "M.Tech", "CS", 60, "03/04/2024", "blr"],
            ["dev@bridgelabz.com", "Dev One", "Software Engineer", "Mumbai", "COE_AI", "lead@bridgelabz.com", "B.E", "IT", 18, "2024-04-03", ""],
            ["badlab@bridgelabz.com", "Bad Lab", "Software Engineer", "Mumbai", "NO_SUCH_LAB", "lead@bridgelabz.com", "B.E", "IT", 12, "03/04/2024", ""],
        ]
        body, ctype = _multipart_csv("team.csv", rows)

        # 403 when signed in as engineer
        with self._mock_me("eng-actor-id", "SE"):
            status, _, _ = _asgi_request(
                self.app,
                "POST",
                "/api/v1/imports/team-sheet",
                headers={"Authorization": "Bearer eng-tok", "Content-Type": ctype},
                body=body,
            )
        self.assertEqual(status, 403)

        # 201 when signed in as CEO
        with self._mock_me("ceo-actor-id", "CEO"):
            status, _, raw = _asgi_request(
                self.app,
                "POST",
                "/api/v1/imports/team-sheet",
                headers={
                    "Authorization": "Bearer ceo-tok",
                    "Content-Type": ctype,
                    "X-Request-ID": "req-tidb-1",
                    "X-Forwarded-For": "10.0.0.1, 203.0.113.10",
                },
                body=body,
            )
        self.assertEqual(status, 201)
        data = json.loads(raw.decode("utf-8"))
        job_id = data["id"]
        self.assertEqual(data["rows_created"], 2)
        self.assertEqual(data["rows_updated"], 0)
        self.assertEqual(data["rows_rejected"], 1)

        # Blank coe_lab saved as NULL; base_code saved uppercase.
        lead = self.db.execute(
            text("SELECT * FROM app_user WHERE email = 'lead@bridgelabz.com'")
        ).mappings().one()
        self.assertIsNone(lead["coe_lab_id"])
        self.assertEqual(lead["base_code"], "BLR")

        # Audit log rows written for created users with camelCase JSON.
        audits = self.db.execute(
            text("SELECT * FROM audit_log ORDER BY id")
        ).mappings().all()
        self.assertEqual(len(audits), 2)
        self.assertEqual(audits[0]["actor_id"], "ceo-actor-id")
        self.assertEqual(audits[0]["action"], "CREATE")
        self.assertEqual(audits[0]["entity_type"], "app_user")
        self.assertEqual(audits[0]["request_id"], "req-tidb-1")
        self.assertEqual(audits[0]["ip_address"], "203.0.113.10")
        after_json = json.loads(audits[0]["after_data"]) if isinstance(audits[0]["after_data"], str) else audits[0]["after_data"]
        self.assertIn("fullName", after_json)
        self.assertIn("designationCode", after_json)

        # GET /api/v1/imports/{id} returns saved import_job.
        with self._mock_me("ceo-actor-id", "CEO"):
            g_status, _, g_raw = _asgi_request(
                self.app,
                "GET",
                f"/api/v1/imports/{job_id}",
                headers={"Authorization": "Bearer ceo-tok"},
            )
        self.assertEqual(g_status, 200)
        job_data = json.loads(g_raw.decode("utf-8"))
        self.assertEqual(set(job_data), set(data))
        self.assertEqual(job_data["id"], job_id)
        self.assertEqual(job_data["rows_rejected"], 1)
        self.assertEqual(
            job_data["records"],
            [r for r in data["records"] if r["status"] == "rejected"],
        )

        # Re-importing identical rows skips unchanged users (0 updated, no new audit_log).
        unchanged_rows = rows[:3]
        u_body, u_ctype = _multipart_csv("reimport.csv", unchanged_rows)
        with self._mock_me("ceo-actor-id", "CEO"):
            u_status, _, u_raw = _asgi_request(
                self.app,
                "POST",
                "/api/v1/imports/team-sheet",
                headers={"Authorization": "Bearer ceo-tok", "Content-Type": u_ctype},
                body=u_body,
            )
        self.assertEqual(u_status, 201)
        u_data = json.loads(u_raw.decode("utf-8"))
        self.assertEqual(u_data["rows_updated"], 0)
        audit_count = self.db.execute(text("SELECT COUNT(*) FROM audit_log")).scalar()
        self.assertEqual(audit_count, 2)

    def test_rank_equal_lower_demotion_and_all_rejected_import_job(self):
        # Seed Module Lead (50) with an active SSE (30) report.
        with self.engine.begin() as conn:
            conn.execute(text("""
                INSERT INTO app_user (
                    id, email, full_name, designation_code, location_id, manager_id, status
                ) VALUES
                ('ml-id', 'ml@bridgelabz.com', 'Mod Lead', 'MODULE_LEAD', 'loc-1', 'ceo-actor-id', 'ACTIVE'),
                ('sse-id', 'sse@bridgelabz.com', 'Senior Eng', 'SSE', 'loc-1', 'ml-id', 'ACTIVE'),
                ('ase-id', 'ase@bridgelabz.com', 'Assoc Eng', 'ASE', 'loc-1', 'ml-id', 'ACTIVE')
            """))

        rows = [
            BASE_HEADERS,
            # Manager ranked below person (SE 20 -> ASE 10)
            ["below@bridgelabz.com", "Below Mgr", "Software Engineer", "Bengaluru", "", "ase@bridgelabz.com", "B.E", "CS", 10, "03/04/2024"],
            # Manager same rank (SE 20 -> SE 20)
            ["same@bridgelabz.com", "Same Rank", "Software Engineer", "Bengaluru", "", "eng@bridgelabz.com", "B.E", "CS", 10, "03/04/2024"],
            # Demotion below active SSE report (MODULE_LEAD 50 -> SE 20, while SSE 30 reports to ml)
            ["ml@bridgelabz.com", "Mod Lead New Name", "Software Engineer", "Bengaluru", "", "ceo@bridgelabz.com", "M.Tech", "CS", 60, "03/04/2024"],
        ]
        body, ctype = _multipart_csv("all_bad.csv", rows)

        with self._mock_me("ceo-actor-id", "CEO"):
            status, _, raw = _asgi_request(
                self.app,
                "POST",
                "/api/v1/imports/team-sheet",
                headers={"Authorization": "Bearer ceo-tok", "Content-Type": ctype},
                body=body,
            )
        self.assertEqual(status, 201)
        data = json.loads(raw.decode("utf-8"))
        self.assertEqual(data["rows_created"], 0)
        self.assertEqual(data["rows_updated"], 0)
        self.assertEqual(data["rows_rejected"], 3)

        # Rejected update left ml@bridgelabz.com completely unchanged in app_user.
        ml = self.db.execute(
            text("SELECT full_name, designation_code FROM app_user WHERE id = 'ml-id'")
        ).mappings().one()
        self.assertEqual(ml["full_name"], "Mod Lead")
        self.assertEqual(ml["designation_code"], "MODULE_LEAD")

        # import_job still saved even when every row was rejected.
        job = self.db.execute(
            text("SELECT * FROM import_job WHERE id = :id"),
            {"id": data["id"]},
        ).mappings().one()
        self.assertEqual(job["rows_rejected"], 3)
        self.assertEqual(self.db.execute(text("SELECT COUNT(*) FROM audit_log")).scalar(), 0)

    def test_coe_head_cannot_import(self):
        rows = [
            BASE_HEADERS,
            ["inscope@bridgelabz.com", "In Scope", "Software Engineer", "Bengaluru", "COE_AI", "coehead@bridgelabz.com", "B.E", "CS", 12, "03/04/2024"],
        ]
        body, ctype = _multipart_csv("coehead.csv", rows)

        scope = {"level": "COE_LAB_AND_REPORTING_LINE", "locationId": "loc-1", "coeLabId": "lab-1"}
        with self._mock_me("coehead-actor-id", "COE_HEAD", rank=70, scope=scope):
            status, _, _ = _asgi_request(
                self.app,
                "POST",
                "/api/v1/imports/team-sheet",
                headers={"Authorization": "Bearer coehead-tok", "Content-Type": ctype},
                body=body,
            )
        self.assertEqual(status, 403)
        self.assertEqual(
            self.db.execute(text("SELECT COUNT(*) FROM app_user WHERE email = 'inscope@bridgelabz.com'")).scalar(),
            0,
        )
        self.assertEqual(self.db.execute(text("SELECT COUNT(*) FROM import_job")).scalar(), 0)


if __name__ == "__main__":
    unittest.main()
