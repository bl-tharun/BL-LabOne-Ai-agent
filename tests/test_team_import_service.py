import io
import unittest
from datetime import date
from unittest.mock import patch

import openpyxl
from fastapi import HTTPException, UploadFile
from sqlalchemy import create_engine, text
from sqlalchemy.exc import DataError
from sqlalchemy.orm import sessionmaker

from app.routes.team_import import upload_team_file
from app.services.team_import_service import process_employee_file


def make_csv_upload(filename, rows):
    """Create an in-memory CSV UploadFile from a list of rows."""
    lines = [",".join("" if cell is None else str(cell) for cell in row) for row in rows]
    buf = io.BytesIO("\n".join(lines).encode("utf-8"))
    return UploadFile(filename=filename, file=buf)


def make_xlsx_upload(filename, rows):
    """Create an in-memory XLSX UploadFile from a list of rows."""
    wb = openpyxl.Workbook()
    ws = wb.active
    for row in rows:
        ws.append(row)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return UploadFile(filename=filename, file=buf)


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


class TestTeamImportService(unittest.TestCase):
    def setUp(self):
        self.engine = create_engine("sqlite:///:memory:", future=True)
        self.Session = sessionmaker(bind=self.engine, autoflush=False, autocommit=False)
        self.db = self.Session()

        with self.engine.begin() as conn:
            conn.execute(text("""
                CREATE TABLE designation (
                    code TEXT PRIMARY KEY,
                    name TEXT NOT NULL,
                    rank INTEGER NOT NULL,
                    requires_manager INTEGER NOT NULL
                )
            """))
            conn.execute(text("""
                CREATE TABLE location (
                    id TEXT PRIMARY KEY,
                    code TEXT NOT NULL,
                    name TEXT NOT NULL
                )
            """))
            conn.execute(text("""
                CREATE TABLE coe_lab (
                    id TEXT PRIMARY KEY,
                    code TEXT NOT NULL,
                    name TEXT NOT NULL,
                    location_id TEXT
                )
            """))
            conn.execute(text("""
                CREATE TABLE app_user (
                    id TEXT PRIMARY KEY,
                    email TEXT UNIQUE NOT NULL,
                    full_name TEXT NOT NULL,
                    designation_code TEXT NOT NULL,
                    location_id TEXT NOT NULL,
                    coe_lab_id TEXT NOT NULL,
                    base_code TEXT,
                    qualification TEXT NOT NULL,
                    branch TEXT NOT NULL,
                    total_exp_months INTEGER NOT NULL,
                    joined_on DATE NOT NULL,
                    manager_id TEXT,
                    is_active INTEGER NOT NULL DEFAULT 1,
                    CHECK (full_name != 'DB_FAIL_TRIGGER')
                )
            """))

            conn.execute(text("""
                INSERT INTO designation (code, name, rank, requires_manager) VALUES
                ('CEO', 'CEO', 1, 0),
                ('MGR', 'Engineering Manager', 2, 1),
                ('ENG', 'Software Engineer', 3, 1)
            """))
            conn.execute(text("""
                INSERT INTO location (id, code, name) VALUES
                ('loc-1', 'BLR', 'Bengaluru'),
                ('loc-2', 'MUM', 'Mumbai')
            """))
            # Bengaluru has multiple labs; Mumbai has zero labs (tests independent coe_lab lookup).
            conn.execute(text("""
                INSERT INTO coe_lab (id, code, name, location_id) VALUES
                ('lab-1', 'COE_AI', 'AI CoE Lab', 'loc-1'),
                ('lab-2', 'COE_JAVA', 'Java CoE Lab', 'loc-1')
            """))

    def tearDown(self):
        self.db.close()
        self.engine.dispose()

    def test_import_with_forward_manager_and_day_first_dates(self):
        # Row 2 references Row 3 as manager; Row 3 references Row 4 (CEO).
        rows = [
            BASE_HEADERS,
            [
                "dev@bridgelabz.com", "Dev One", "Software Engineer", "Mumbai",
                "COE_AI", "mgr@bridgelabz.com", "B.Tech", "CS", 24, "03/04/2024",
            ],
            [
                "mgr@bridgelabz.com", "Manager One", "Engineering Manager", "Bengaluru",
                "Java CoE Lab", "ceo@bridgelabz.com", "M.Tech", "IT", 60, "05/05/2023",
            ],
            [
                "ceo@bridgelabz.com", "CEO One", "CEO", "Bengaluru",
                "COE_AI", "", "MBA", "Management", 180, "01/01/2020",
            ],
        ]
        result = process_employee_file(make_csv_upload("team.csv", rows), self.db)

        self.assertEqual(result["total_records"], 3)
        self.assertEqual(result["created"], 3)
        self.assertEqual(result["updated"], 0)
        self.assertEqual(result["rejected"], 0)
        self.assertEqual([r["status"] for r in result["records"]], ["created", "created", "created"])

        users = {
            r["email"]: r
            for r in self.db.execute(text("SELECT * FROM app_user")).mappings().all()
        }
        self.assertEqual(users["dev@bridgelabz.com"]["joined_on"], "2024-04-03")
        self.assertEqual(users["dev@bridgelabz.com"]["manager_id"], users["mgr@bridgelabz.com"]["id"])
        self.assertEqual(users["mgr@bridgelabz.com"]["manager_id"], users["ceo@bridgelabz.com"]["id"])
        self.assertIsNone(users["ceo@bridgelabz.com"]["manager_id"])
        self.assertIsNone(users["dev@bridgelabz.com"]["base_code"])
        self.assertEqual(users["mgr@bridgelabz.com"]["coe_lab_id"], "lab-2")

    def test_reimport_updates_existing_without_duplicates(self):
        initial_rows = [
            BASE_HEADERS,
            [
                "ceo@bridgelabz.com", "CEO One", "CEO", "Bengaluru",
                "COE_AI", "", "MBA", "Management", 180, "01/01/2020",
            ],
            [
                "alice@bridgelabz.com", "Alice", "Software Engineer", "Bengaluru",
                "COE_AI", "ceo@bridgelabz.com", "B.E", "ECE", 12, "03/04/2024",
            ],
        ]
        res1 = process_employee_file(make_xlsx_upload("team.xlsx", initial_rows), self.db)
        self.assertEqual(res1["created"], 2)

        alice_before = self.db.execute(
            text("SELECT id FROM app_user WHERE email = 'alice@bridgelabz.com'")
        ).scalar()

        # Re-import with updated designation, location, coe_lab, experience, and optional base_code.
        updated_rows = [
            BASE_HEADERS + ["base_code"],
            [
                "ceo@bridgelabz.com", "CEO One", "CEO", "Bengaluru",
                "COE_AI", "", "MBA", "Management", 180, "01/01/2020", "HQ",
            ],
            [
                "alice@bridgelabz.com", "Alice Updated", "Engineering Manager", "Mumbai",
                "COE_JAVA", "ceo@bridgelabz.com", "M.Tech", "CS", 36, "13/04/2024", "BASE_MUM",
            ],
        ]
        res2 = process_employee_file(make_csv_upload("team.csv", updated_rows), self.db)
        self.assertEqual(res2["created"], 0)
        self.assertEqual(res2["updated"], 2)
        self.assertEqual(res2["rejected"], 0)
        self.assertEqual([r["status"] for r in res2["records"]], ["updated", "updated"])

        alice_after = self.db.execute(
            text("SELECT * FROM app_user WHERE email = 'alice@bridgelabz.com'")
        ).mappings().one()
        self.assertEqual(alice_after["id"], alice_before)
        self.assertEqual(alice_after["full_name"], "Alice Updated")
        self.assertEqual(alice_after["designation_code"], "MGR")
        self.assertEqual(alice_after["location_id"], "loc-2")
        self.assertEqual(alice_after["coe_lab_id"], "lab-2")
        self.assertEqual(alice_after["total_exp_months"], 36)
        self.assertEqual(alice_after["joined_on"], "2024-04-13")
        self.assertEqual(alice_after["base_code"], "BASE_MUM")

        count = self.db.execute(text("SELECT COUNT(*) FROM app_user")).scalar()
        self.assertEqual(count, 2)

    def test_validation_rejects_bad_rows_individually(self):
        rows = [
            BASE_HEADERS,
            [
                "ceo@bridgelabz.com", "CEO One", "CEO", "Bengaluru",
                "COE_AI", "", "MBA", "Management", 180, "01/01/2020",
            ],
            # Month-first date 04/13/2024 -> invalid
            [
                "bad_date@bridgelabz.com", "Bad Date", "Software Engineer", "Bengaluru",
                "COE_AI", "ceo@bridgelabz.com", "B.E", "CS", 10, "04/13/2024",
            ],
            # Over-long qualification (> 160 chars) & non-company email
            [
                "external@gmail.com", "External User", "Software Engineer", "Bengaluru",
                "COE_AI", "ceo@bridgelabz.com", "Q" * 161, "CS", 10, "03/04/2024",
            ],
            # Out-of-bounds experience
            [
                "bad_exp@bridgelabz.com", "Bad Exp", "Software Engineer", "Bengaluru",
                "COE_AI", "ceo@bridgelabz.com", "B.E", "CS", 999, "03/04/2024",
            ],
            # Valid row must still succeed!
            [
                "good@bridgelabz.com", "Good User", "Software Engineer", "Bengaluru",
                "COE_AI", "ceo@bridgelabz.com", "B.E", "CS", 0, "03/04/2024",
            ],
        ]
        result = process_employee_file(make_csv_upload("mixed.csv", rows), self.db)

        self.assertEqual(result["created"], 2)
        self.assertEqual(result["rejected"], 3)
        by_email = {r["email"]: r for r in result["records"]}
        self.assertEqual(by_email["ceo@bridgelabz.com"]["status"], "created")
        self.assertEqual(by_email["good@bridgelabz.com"]["status"], "created")
        self.assertEqual(by_email["bad_date@bridgelabz.com"]["status"], "rejected")
        self.assertEqual(by_email["external@gmail.com"]["status"], "rejected")
        self.assertEqual(by_email["bad_exp@bridgelabz.com"]["status"], "rejected")

    def test_manager_hierarchy_active_rank_and_loop_checks(self):
        # Pre-seed an inactive manager and a CEO in DB.
        with self.engine.begin() as conn:
            conn.execute(text("""
                INSERT INTO app_user (
                    id, email, full_name, designation_code, location_id, coe_lab_id,
                    qualification, branch, total_exp_months, joined_on, manager_id, is_active
                ) VALUES
                ('u-ceo', 'ceo@bridgelabz.com', 'CEO', 'CEO', 'loc-1', 'lab-1', 'MBA', 'Mgmt', 120, '2020-01-01', NULL, 1),
                ('u-inactive', 'oldmgr@bridgelabz.com', 'Inactive Mgr', 'MGR', 'loc-1', 'lab-1', 'B.Tech', 'CS', 80, '2021-01-01', 'u-ceo', 0)
            """))

        rows = [
            BASE_HEADERS,
            # Missing required manager
            [
                "nomgr@bridgelabz.com", "No Manager", "Software Engineer", "Bengaluru",
                "COE_AI", "", "B.E", "CS", 12, "03/04/2024",
            ],
            # Inactive manager
            [
                "inactmgr@bridgelabz.com", "Inactive Mgr Target", "Software Engineer", "Bengaluru",
                "COE_AI", "oldmgr@bridgelabz.com", "B.E", "CS", 12, "03/04/2024",
            ],
            # Equal-rank manager (Engineer -> Engineer)
            [
                "peer1@bridgelabz.com", "Peer One", "Software Engineer", "Bengaluru",
                "COE_AI", "ceo@bridgelabz.com", "B.E", "CS", 24, "03/04/2024",
            ],
            [
                "peer2@bridgelabz.com", "Peer Two", "Software Engineer", "Bengaluru",
                "COE_AI", "peer1@bridgelabz.com", "B.E", "CS", 12, "03/04/2024",
            ],
            # Reporting loop across two Managers (rank check allows Mgr->Eng, so test Mgr->Mgr?
            # Wait: Mgr->Mgr is rejected by equal rank, so let's test loop via existing DB user!)
        ]
        result = process_employee_file(make_csv_upload("mgr_rules.csv", rows), self.db)
        by_email = {r["email"]: r for r in result["records"]}
        self.assertEqual(by_email["nomgr@bridgelabz.com"]["status"], "rejected")
        self.assertEqual(by_email["inactmgr@bridgelabz.com"]["status"], "rejected")
        self.assertEqual(by_email["peer1@bridgelabz.com"]["status"], "created")
        self.assertEqual(by_email["peer2@bridgelabz.com"]["status"], "rejected")

    def test_reporting_loop_across_sheet_and_db(self):
        # Existing DB user 'mgr_db@bridgelabz.com' currently points to 'eng_sheet@bridgelabz.com' (inconsistent legacy DB state),
        # and sheet tries to point 'eng_sheet@bridgelabz.com' -> 'mgr_db@bridgelabz.com', creating a cycle.
        with self.engine.begin() as conn:
            conn.execute(text("""
                INSERT INTO app_user (
                    id, email, full_name, designation_code, location_id, coe_lab_id,
                    qualification, branch, total_exp_months, joined_on, manager_id, is_active
                ) VALUES
                ('u-eng', 'eng_sheet@bridgelabz.com', 'Eng', 'ENG', 'loc-1', 'lab-1', 'B.E', 'CS', 12, '2023-01-01', NULL, 1),
                ('u-mgr', 'mgr_db@bridgelabz.com', 'Mgr', 'MGR', 'loc-1', 'lab-1', 'M.Tech', 'CS', 60, '2021-01-01', 'u-eng', 1)
            """))

        rows = [
            BASE_HEADERS,
            [
                "eng_sheet@bridgelabz.com", "Eng", "Software Engineer", "Bengaluru",
                "COE_AI", "mgr_db@bridgelabz.com", "B.E", "CS", 12, "01/01/2023",
            ],
        ]
        result = process_employee_file(make_csv_upload("loop.csv", rows), self.db)
        self.assertEqual(result["rejected"], 1)
        self.assertIn("Reporting loop", result["records"][0]["message"][0])

    def test_db_error_per_row_fallback_isolates_single_bad_row(self):
        rows = [
            BASE_HEADERS,
            [
                "ceo@bridgelabz.com", "CEO One", "CEO", "Bengaluru",
                "COE_AI", "", "MBA", "Management", 180, "01/01/2020",
            ],
            [
                "bad_db@bridgelabz.com", "DB_FAIL_TRIGGER", "Software Engineer", "Bengaluru",
                "COE_AI", "ceo@bridgelabz.com", "B.E", "CS", 12, "03/04/2024",
            ],
            [
                "good_db@bridgelabz.com", "Good DB Row", "Software Engineer", "Bengaluru",
                "COE_AI", "ceo@bridgelabz.com", "B.E", "CS", 12, "03/04/2024",
            ],
        ]
        result = process_employee_file(make_csv_upload("db_err.csv", rows), self.db)

        self.assertEqual(result["created"], 2)
        self.assertEqual(result["rejected"], 1)
        by_email = {r["email"]: r for r in result["records"]}
        self.assertEqual(by_email["ceo@bridgelabz.com"]["status"], "created")
        self.assertEqual(by_email["good_db@bridgelabz.com"]["status"], "created")
        self.assertEqual(by_email["bad_db@bridgelabz.com"]["status"], "rejected")

    def test_route_rejects_invalid_extension_without_dot(self):
        bad_file = UploadFile(filename="csv", file=io.BytesIO(b"a,b"))
        with self.assertRaises(HTTPException) as ctx:
            upload_team_file(file=bad_file, db=self.db)
        self.assertEqual(ctx.exception.status_code, 400)

    def test_in_sheet_cycle_detected_even_without_rank_column(self):
        engine_no_rank = create_engine("sqlite:///:memory:", future=True)
        SessionNoRank = sessionmaker(bind=engine_no_rank, autoflush=False, autocommit=False)
        db_no_rank = SessionNoRank()
        try:
            with engine_no_rank.begin() as conn:
                conn.execute(text("CREATE TABLE designation (code TEXT PRIMARY KEY, name TEXT NOT NULL)"))
                conn.execute(text("CREATE TABLE location (id TEXT PRIMARY KEY, code TEXT NOT NULL, name TEXT NOT NULL)"))
                conn.execute(text("CREATE TABLE coe_lab (id TEXT PRIMARY KEY, code TEXT NOT NULL, name TEXT NOT NULL, location_id TEXT)"))
                conn.execute(text("""
                    CREATE TABLE app_user (
                        id TEXT PRIMARY KEY,
                        email TEXT UNIQUE NOT NULL,
                        full_name TEXT NOT NULL,
                        designation_code TEXT NOT NULL,
                        location_id TEXT NOT NULL,
                        coe_lab_id TEXT NOT NULL,
                        base_code TEXT,
                        qualification TEXT NOT NULL,
                        branch TEXT NOT NULL,
                        total_exp_months INTEGER NOT NULL,
                        joined_on DATE NOT NULL,
                        manager_id TEXT
                    )
                """))
                conn.execute(text("INSERT INTO designation VALUES ('MGR', 'Manager')"))
                conn.execute(text("INSERT INTO location VALUES ('loc-1', 'BLR', 'Bengaluru')"))
                conn.execute(text("INSERT INTO coe_lab VALUES ('lab-1', 'COE_AI', 'AI CoE Lab', 'loc-1')"))

            rows = [
                BASE_HEADERS,
                ["a@bridgelabz.com", "A", "Manager", "Bengaluru", "COE_AI", "b@bridgelabz.com", "B.E", "CS", 12, "03/04/2024"],
                ["b@bridgelabz.com", "B", "Manager", "Bengaluru", "COE_AI", "c@bridgelabz.com", "B.E", "CS", 12, "03/04/2024"],
                ["c@bridgelabz.com", "C", "Manager", "Bengaluru", "COE_AI", "a@bridgelabz.com", "B.E", "CS", 12, "03/04/2024"],
            ]
            result = process_employee_file(make_csv_upload("cycle.csv", rows), db_no_rank)
            self.assertEqual(result["rejected"], 3)
            self.assertTrue(all("Reporting loop" in r["message"][0] for r in result["records"]))
        finally:
            db_no_rank.close()
            engine_no_rank.dispose()

    def test_dependent_pruned_when_new_manager_fails_db_write(self):
        rows = [
            BASE_HEADERS,
            ["ceo@bridgelabz.com", "CEO", "CEO", "Bengaluru", "COE_AI", "", "MBA", "Mgmt", 120, "01/01/2020"],
            ["mgr@bridgelabz.com", "DB_FAIL_TRIGGER", "Engineering Manager", "Bengaluru", "COE_AI", "ceo@bridgelabz.com", "M.Tech", "CS", 60, "01/01/2021"],
            ["eng@bridgelabz.com", "Eng", "Software Engineer", "Bengaluru", "COE_AI", "mgr@bridgelabz.com", "B.E", "CS", 12, "03/04/2024"],
        ]
        result = process_employee_file(make_csv_upload("prune.csv", rows), self.db)
        by_email = {r["email"]: r for r in result["records"]}
        self.assertEqual(by_email["ceo@bridgelabz.com"]["status"], "created")
        self.assertEqual(by_email["mgr@bridgelabz.com"]["status"], "rejected")
        self.assertEqual(by_email["eng@bridgelabz.com"]["status"], "rejected")
        count = self.db.execute(text("SELECT COUNT(*) FROM app_user")).scalar()
        self.assertEqual(count, 1)

    def test_header_errors_raise_value_error(self):
        with self.assertRaises(ValueError):
            process_employee_file(
                make_csv_upload("missing.csv", [["email", "full_name"], ["a@bridgelabz.com", "A"]]),
                self.db,
            )
        with self.assertRaises(ValueError):
            process_employee_file(
                make_csv_upload("dup.csv", [BASE_HEADERS + ["email"], ["a"] * 11]),
                self.db,
            )

    def test_data_error_in_db_fallback_reports_single_bad_row(self):
        from app.services.team_import_service import _execute_batch_with_fallback

        orig_execute = self.db.execute

        def fake_execute(stmt, params=None, *args, **kwargs):
            if isinstance(params, list):
                raise DataError("stmt", params, Exception("data too long"))
            if isinstance(params, dict) and params.get("email") == "bad@bridgelabz.com":
                raise DataError("stmt", params, Exception("data too long"))
            return orig_execute(stmt, params, *args, **kwargs)

        query = text("SELECT :email AS email")
        rows = [{"email": "good@bridgelabz.com"}, {"email": "bad@bridgelabz.com"}]
        with patch.object(self.db, "execute", side_effect=fake_execute):
            succeeded, rejected = _execute_batch_with_fallback(
                self.db, query, rows, lambda r: r["email"]
            )
        self.assertEqual(succeeded, {"good@bridgelabz.com"})
        self.assertIn("bad@bridgelabz.com", rejected)


if __name__ == "__main__":
    unittest.main()
