import asyncio
import importlib
import io
import json
import logging
import os
import unittest
from datetime import date
from unittest.mock import MagicMock, patch
import urllib.error

import openpyxl
from fastapi import UploadFile
from sqlalchemy.exc import DataError

from app.services.team_import_service import (
    MAX_FILE_SIZE_BYTES,
    _validate_actor_row_permissions,
    parse_joined_on,
    persist_employees,
    read_employee_file,
    resolve_and_validate_managers,
    validate_employee,
)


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


def _make_refs():
    return {
        "designations_by_name": {
            "chief executive officer": "CEO",
            "software engineer": "SE",
        },
        "designations_by_code_lookup": {"ceo": "CEO", "se": "SE"},
        "designations_by_code": {
            "CEO": {"code": "CEO", "name": "Chief Executive Officer", "nrank": 100, "requires_manager": False},
            "SE": {"code": "SE", "name": "Software Engineer", "nrank": 20, "requires_manager": True},
        },
        "locations_by_name": {"bengaluru": {"id": "loc-1", "code": "BLR", "name": "Bengaluru"}},
        "locations_by_code": {"blr": {"id": "loc-1", "code": "BLR", "name": "Bengaluru"}},
        "coe_labs_by_code": {"coe_ai": {"id": "lab-1", "code": "COE_AI", "name": "AI CoE Lab"}},
        "coe_labs_by_name": {"ai coe lab": {"id": "lab-1", "code": "COE_AI", "name": "AI CoE Lab"}},
    }


def _asgi_request(app, method, path, headers=None, body=b""):
    """Send an HTTP request directly to an ASGI app without requiring httpx."""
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
        "client": ("127.0.0.1", 50000),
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


def _multipart_upload(field_name, filename, content_bytes, content_type="text/csv"):
    boundary = "----TestBoundary12345"
    body = (
        f"--{boundary}\r\n"
        f'Content-Disposition: form-data; name="{field_name}"; filename="{filename}"\r\n'
        f"Content-Type: {content_type}\r\n\r\n"
    ).encode("utf-8") + content_bytes + f"\r\n--{boundary}--\r\n".encode("utf-8")
    return body, f"multipart/form-data; boundary={boundary}"


class TestTeamImportUnit(unittest.TestCase):
    def test_parse_joined_on_accepts_dmy_and_iso_and_rejects_mdy(self):
        self.assertEqual(parse_joined_on("03/04/2024"), date(2024, 4, 3))
        self.assertEqual(parse_joined_on("2024-04-03"), date(2024, 4, 3))
        with self.assertRaises(ValueError):
            parse_joined_on("04/13/2024")
        with self.assertRaises(ValueError):
            parse_joined_on("03-04-2024")

    def test_validate_employee_blank_and_unknown_coe_lab_and_base_code(self):
        refs = _make_refs()
        base_row = {
            "email": "dev@bridgelabz.com",
            "full_name": "Dev One",
            "designation": "Software Engineer",
            "location": "Bengaluru",
            "coe_lab": None,
            "manager_email": "ceo@bridgelabz.com",
            "qualification": "B.Tech",
            "branch": "CS",
            "total_exp_months": 12,
            "joined_on": "03/04/2024",
            "base_code": "blr_01",
        }

        # Blank coe_lab is allowed -> coe_lab_id is None; base_code uppercased.
        errs, resolved = validate_employee(base_row, refs, has_base_code_col=True)
        self.assertEqual(errs, [])
        self.assertIsNone(resolved["coe_lab_id"])
        self.assertEqual(resolved["base_code"], "BLR_01")

        # Unknown coe_lab is rejected.
        bad_lab = dict(base_row, coe_lab="UNKNOWN_LAB")
        errs, _ = validate_employee(bad_lab, refs, has_base_code_col=True)
        self.assertTrue(any("Unknown CoE lab" in e for e in errs))

        # base_code > 40 chars is rejected.
        long_base = dict(base_row, base_code="B" * 41)
        errs, _ = validate_employee(long_base, refs, has_base_code_col=True)
        self.assertTrue(any("base_code must be at most 40" in e for e in errs))

    def test_read_employee_file_preserves_csv_blank_lines_and_handles_bad_files(self):
        # Blank line on row 3 means second person is row 4.
        csv_text = (
            ",".join(BASE_HEADERS)
            + "\n"
            + "a@bridgelabz.com,A,CEO,Bengaluru,, ,MBA,Mgmt,10,03/04/2024\n"
            + ",,,,,,,,,\n"
            + "b@bridgelabz.com,B,SE,Bengaluru,,a@bridgelabz.com,B.E,CS,10,2024-04-03\n"
        )
        df, _ = read_employee_file(
            UploadFile(filename="team.csv", file=io.BytesIO(csv_text.encode("utf-8")))
        )
        # Row index 1 in df corresponds to spreadsheet row 3 (blank), index 2 -> row 4.
        self.assertEqual(len(df), 3)
        self.assertEqual(df.iloc[2]["email"], "b@bridgelabz.com")

        # Non-UTF-8 CSV raises ValueError.
        with self.assertRaises(ValueError) as ctx:
            read_employee_file(
                UploadFile(filename="bad.csv", file=io.BytesIO(b"\xff\xfe\x00\x00"))
            )
        self.assertIn("UTF-8", str(ctx.exception))

        # Corrupt XLSX raises ValueError.
        with self.assertRaises(ValueError) as ctx:
            read_employee_file(
                UploadFile(filename="bad.xlsx", file=io.BytesIO(b"not-a-zip-file"))
            )
        self.assertIn("corrupted", str(ctx.exception).lower())

        # Over 5 MB raises ValueError.
        oversize = b"a" * (MAX_FILE_SIZE_BYTES + 1)
        with self.assertRaises(ValueError) as ctx:
            read_employee_file(
                UploadFile(filename="big.csv", file=io.BytesIO(oversize))
            )
        self.assertIn("5 MB", str(ctx.exception))

    def test_logging_does_not_leak_email_or_sql_parameters(self):
        mock_db = MagicMock()
        mock_db.begin_nested.side_effect = DataError(
            "INSERT INTO app_user ...",
            {"email": "secret.person@bridgelabz.com", "full_name": "Secret Name"},
            Exception("Data too long"),
        )
        candidates = [
            {
                "row": 7,
                "email": "secret.person@bridgelabz.com",
                "action": "create",
                "is_active": True,
                "data": {
                    "email": "secret.person@bridgelabz.com",
                    "full_name": "Secret Name",
                    "designation_code": "SE",
                    "location_id": "loc-1",
                    "coe_lab_id": None,
                    "qualification": "B.Tech",
                    "branch": "CS",
                    "total_exp_months": 12,
                    "joined_on": date(2024, 4, 3),
                    "manager_email": None,
                },
            }
        ]
        with self.assertLogs("app.services.team_import_service", level=logging.WARNING) as logs:
            created, updated, unchanged, rejections = persist_employees(
                mock_db,
                candidates,
                {},
                False,
                "actor-1",
                "req-1",
                "127.0.0.1",
            )
        self.assertEqual(created, set())
        self.assertEqual(updated, set())
        self.assertEqual(unchanged, set())
        self.assertIn("secret.person@bridgelabz.com", rejections)
        joined_logs = "\n".join(logs.output)
        self.assertIn("row 7", joined_logs)
        self.assertIn("DataError", joined_logs)
        self.assertNotIn("secret.person@bridgelabz.com", joined_logs)
        self.assertNotIn("Secret Name", joined_logs)

    def test_nrank_comparison_and_demotion_below_active_report(self):
        refs = {
            "designations_by_code": {
                "ASE": {"code": "ASE", "name": "Associate Software Engineer", "nrank": 10, "requires_manager": True},
                "SE": {"code": "SE", "name": "Software Engineer", "nrank": 20, "requires_manager": True},
                "SSE": {"code": "SSE", "name": "Senior Software Engineer", "nrank": 30, "requires_manager": True},
                "MODULE_LEAD": {"code": "MODULE_LEAD", "name": "Module Lead", "nrank": 50, "requires_manager": True},
                "CEO": {"code": "CEO", "name": "Chief Executive Officer", "nrank": 100, "requires_manager": False},
            }
        }
        existing_users = {
            "ceo@bridgelabz.com": {"id": "u-ceo", "email": "ceo@bridgelabz.com", "designation_code": "CEO", "manager_id": None, "is_active": True},
            "ase@bridgelabz.com": {"id": "u-ase", "email": "ase@bridgelabz.com", "designation_code": "ASE", "manager_id": "u-ceo", "is_active": True},
            "se@bridgelabz.com": {"id": "u-se", "email": "se@bridgelabz.com", "designation_code": "SE", "manager_id": "u-ceo", "is_active": True},
            "ml@bridgelabz.com": {"id": "u-ml", "email": "ml@bridgelabz.com", "designation_code": "MODULE_LEAD", "manager_id": "u-ceo", "is_active": True},
        }
        candidates = [
            {
                "row": 2,
                "email": "lower@bridgelabz.com",
                "action": "create",
                "is_active": True,
                "data": {"designation_code": "SE", "manager_email": "ase@bridgelabz.com"},
            },
            {
                "row": 3,
                "email": "equal@bridgelabz.com",
                "action": "create",
                "is_active": True,
                "data": {"designation_code": "SE", "manager_email": "se@bridgelabz.com"},
            },
            {
                "row": 4,
                "email": "ml@bridgelabz.com",
                "action": "update",
                "is_active": True,
                "data": {"designation_code": "SE", "manager_email": "ceo@bridgelabz.com"},
            },
        ]
        active_reports = {
            "u-ml": [{"id": "u-sse", "email": "sse@bridgelabz.com", "designation_code": "SSE"}]
        }
        mock_db = MagicMock()
        with patch("app.services.team_import_service.get_active_direct_reports", return_value=active_reports), patch(
            "app.services.team_import_service._load_db_ancestor_chains"
        ):
            valid, rejected = resolve_and_validate_managers(mock_db, candidates, existing_users, refs)

        self.assertEqual(valid, [])
        self.assertIn("lower@bridgelabz.com", rejected)
        self.assertIn("equal@bridgelabz.com", rejected)
        self.assertIn("ml@bridgelabz.com", rejected)
        self.assertIn("active report ranks equal or higher", rejected["ml@bridgelabz.com"][0])

    def test_auth_problem_json_cors_and_status_codes(self):
        env_vars = {
            "TIDB_HOST": "localhost",
            "TIDB_USER": "root",
            "TIDB_PASSWORD": "pw",
            "TIDB_DATABASE": "labone_db",
            "BACKEND_BASE_URL": "http://backend.local",
            "CORS_ORIGINS": "http://localhost:5173",
        }
        with patch.dict(os.environ, env_vars, clear=False):
            import app.main as main_mod
            importlib.reload(main_mod)
            app = main_mod.app

            mock_db = MagicMock()
            from app.database.database import get_db
            app.dependency_overrides[get_db] = lambda: mock_db
            try:
                # 1. Missing token -> 401 Problem JSON + CORS header
                status, headers, raw = _asgi_request(
                    app,
                    "GET",
                    "/api/v1/imports/job-1",
                    headers={"Origin": "http://localhost:5173"},
                )
                self.assertEqual(status, 401)
                self.assertEqual(headers.get("access-control-allow-origin"), "http://localhost:5173")
                self.assertTrue(headers.get("content-type", "").startswith("application/problem+json"))
                body = json.loads(raw.decode("utf-8"))
                self.assertEqual(set(body.keys()), {"type", "title", "status", "detail"})
                self.assertEqual(body["status"], 401)

                # 2. Signed-in non-CEO engineer (rank 20 <= 50) -> 403 Problem JSON
                eng_resp = MagicMock()
                eng_resp.read.return_value = json.dumps({
                    "id": "eng-1",
                    "designation": {"code": "SE", "rank": 20},
                }).encode("utf-8")
                eng_cm = MagicMock()
                eng_cm.__enter__.return_value = eng_resp
                with patch("urllib.request.urlopen", return_value=eng_cm):
                    status, _, raw = _asgi_request(
                        app,
                        "GET",
                        "/api/v1/imports/job-1",
                        headers={"Authorization": "Bearer eng-token"},
                    )
                self.assertEqual(status, 403)
                self.assertEqual(json.loads(raw.decode("utf-8"))["status"], 403)

                # 3. Backend unreachable -> 503 Problem JSON
                with patch(
                    "urllib.request.urlopen",
                    side_effect=urllib.error.URLError("connection refused"),
                ):
                    status, _, raw = _asgi_request(
                        app,
                        "GET",
                        "/api/v1/imports/job-1",
                        headers={"Authorization": "Bearer any-token"},
                    )
                self.assertEqual(status, 503)
                self.assertEqual(json.loads(raw.decode("utf-8"))["status"], 503)

                # 4. Signed-in CEO + missing job -> 404 Problem JSON
                ceo_resp = MagicMock()
                ceo_resp.read.return_value = json.dumps({
                    "id": "ceo-1",
                    "designation": {"code": "CEO", "rank": 100},
                }).encode("utf-8")
                ceo_cm = MagicMock()
                ceo_cm.__enter__.return_value = ceo_resp
                with patch("urllib.request.urlopen", return_value=ceo_cm), patch(
                    "app.routes.team_import.get_import_job", return_value=None
                ):
                    status, _, raw = _asgi_request(
                        app,
                        "GET",
                        "/api/v1/imports/missing-id",
                        headers={"Authorization": "Bearer ceo-token"},
                    )
                self.assertEqual(status, 404)
                self.assertEqual(json.loads(raw.decode("utf-8"))["status"], 404)

                # 5. Signed-in CEO upload -> 201 with id
                body_bytes, content_type = _multipart_upload(
                    "file",
                    "team.csv",
                    b",".join(b.encode() for b in BASE_HEADERS) + b"\n",
                )
                with patch("urllib.request.urlopen", return_value=ceo_cm), patch(
                    "app.routes.team_import.process_employee_file",
                    return_value={"id": "job-123", "rows_created": 1},
                ):
                    status, _, raw = _asgi_request(
                        app,
                        "POST",
                        "/api/v1/imports/team-sheet",
                        headers={
                            "Authorization": "Bearer ceo-token",
                            "Content-Type": content_type,
                        },
                        body=body_bytes,
                    )
                self.assertEqual(status, 201)
                self.assertEqual(json.loads(raw.decode("utf-8"))["id"], "job-123")

                # 6. Signed-in CoE Head allowed to upload (201) and view own import (200),
                #    but blocked from viewing another user's import (403).
                coe_head_resp = MagicMock()
                coe_head_resp.read.return_value = json.dumps({
                    "id": "coe-head-1",
                    "designation": {"code": "COE_HEAD", "rank": 70},
                    "scope": {"level": "COE_LAB_AND_REPORTING_LINE", "locationId": "loc-1", "coeLabId": "lab-1"},
                }).encode("utf-8")
                coe_head_cm = MagicMock()
                coe_head_cm.__enter__.return_value = coe_head_resp
                with patch("urllib.request.urlopen", return_value=coe_head_cm), patch(
                    "app.routes.team_import.process_employee_file",
                    return_value={"id": "job-456", "rows_created": 1},
                ):
                    status, _, raw = _asgi_request(
                        app,
                        "POST",
                        "/api/v1/imports/team-sheet",
                        headers={
                            "Authorization": "Bearer coe-head-token",
                            "Content-Type": content_type,
                        },
                        body=body_bytes,
                    )
                self.assertEqual(status, 201)

                with patch("urllib.request.urlopen", return_value=coe_head_cm), patch(
                    "app.routes.team_import.get_import_job",
                    return_value={"id": "job-other", "uploaded_by": "ceo-1"},
                ):
                    status, _, _ = _asgi_request(
                        app,
                        "GET",
                        "/api/v1/imports/job-other",
                        headers={"Authorization": "Bearer coe-head-token"},
                    )
                self.assertEqual(status, 403)
            finally:
                app.dependency_overrides.clear()

    def test_non_ceo_uploader_rank_and_scope_permissions(self):
        refs = {
            "designations_by_code": {
                "SE": {"code": "SE", "name": "Software Engineer", "nrank": 20},
                "COE_HEAD": {"code": "COE_HEAD", "name": "CoE Head", "nrank": 70},
                "COO": {"code": "COO", "name": "Chief Operating Officer", "nrank": 80},
                "CEO": {"code": "CEO", "name": "Chief Executive Officer", "nrank": 100},
            }
        }
        actor = {
            "id": "coe-head-1",
            "designation_code": "COE_HEAD",
            "designation_rank": 70,
            "scope": {"level": "COE_LAB_AND_REPORTING_LINE", "location_id": "loc-1", "coe_lab_id": "lab-1"},
        }
        valid_row = {
            "designation_code": "SE",
            "location_id": "loc-1",
            "coe_lab_id": "lab-1",
        }
        self.assertEqual(_validate_actor_row_permissions(actor, valid_row, None, refs), [])

        # Out-of-scope location & blank CoE lab rejected for scoped CoE Head.
        out_of_scope = {"designation_code": "SE", "location_id": "loc-2", "coe_lab_id": None}
        errs = _validate_actor_row_permissions(actor, out_of_scope, None, refs)
        self.assertTrue(any("location" in e.lower() for e in errs))
        self.assertTrue(any("coe lab" in e.lower() for e in errs))

        # Equal rank or C-level target rejected.
        equal_rank = {"designation_code": "COE_HEAD", "location_id": "loc-1", "coe_lab_id": "lab-1"}
        self.assertTrue(_validate_actor_row_permissions(actor, equal_rank, None, refs))
        c_level = {"designation_code": "COO", "location_id": "loc-1", "coe_lab_id": "lab-1"}
        self.assertTrue(_validate_actor_row_permissions(actor, c_level, None, refs))

        # CEO bypasses non-CEO restrictions.
        ceo_actor = {"id": "ceo-1", "designation_code": "CEO", "designation_rank": 100, "scope": {}}
        self.assertEqual(_validate_actor_row_permissions(ceo_actor, c_level, None, refs), [])


if __name__ == "__main__":
    unittest.main()
