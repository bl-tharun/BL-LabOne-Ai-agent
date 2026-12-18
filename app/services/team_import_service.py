import io
import json
import logging
import math
import re
import uuid
import zipfile
from collections import Counter, defaultdict, deque
from datetime import date, datetime

import pandas as pd
from openpyxl.utils.exceptions import InvalidFileException
from sqlalchemy import bindparam, text
from sqlalchemy.exc import SQLAlchemyError


logger = logging.getLogger(__name__)

# Columns expected in the uploaded Excel or CSV file.
REQUIRED_COLUMNS = [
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

# Optional columns accepted when present in the sheet.
OPTIONAL_COLUMNS = [
    "base_code",
]

# coe_lab and manager_email headers are required, while their cell values may be blank.
MANDATORY_CELL_COLUMNS = [
    column
    for column in REQUIRED_COLUMNS
    if column not in {"manager_email", "coe_lab"}
]

ALLOWED_EMAIL_DOMAIN = "bridgelabz.com"
MAX_EMAIL_LENGTH = 254
MAX_TEXT_FIELD_LENGTH = 160
MAX_BASE_CODE_LENGTH = 40
MAX_TOTAL_EXP_MONTHS = 720  # 60 years
MAX_FILE_SIZE_BYTES = 5 * 1024 * 1024  # 5 MB

EMAIL_PATTERN = re.compile(r"[^@\s]+@[^@\s]+\.[^@\s]+")
DATE_DMY_PATTERN = re.compile(r"^\d{2}/\d{2}/\d{4}$")
DATE_ISO_PATTERN = re.compile(r"^\d{4}-\d{2}-\d{2}$")

QUERY_BATCH_SIZE = 500
ACTIVE_STATUS = "ACTIVE"
CEO_CODE = "CEO"
C_LEVEL_DESIGNATIONS = {"CEO", "COO", "CTO"}


def clean_value(value):
    """Convert empty cells to None and remove extra spaces."""
    if pd.isna(value):
        return None

    if isinstance(value, str):
        value = value.strip()
        return value if value else None

    return value


def read_employee_file(upload_file):
    """Read the first Excel sheet or CSV file, enforcing size, encoding, and headers."""
    upload_file.file.seek(0)
    raw_bytes = upload_file.file.read(MAX_FILE_SIZE_BYTES + 1)

    if len(raw_bytes) > MAX_FILE_SIZE_BYTES:
        raise ValueError("File size exceeds the 5 MB limit.")

    if not raw_bytes:
        raise ValueError("The uploaded file is empty.")

    buffer = io.BytesIO(raw_bytes)
    filename_lower = (upload_file.filename or "").lower()

    if filename_lower.endswith(".csv"):
        try:
            df = pd.read_csv(
                buffer,
                header=None,
                dtype=object,
                encoding="utf-8-sig",
                skip_blank_lines=False,
            )
        except UnicodeDecodeError as exc:
            raise ValueError(
                "The uploaded CSV file must be UTF-8 encoded."
            ) from exc
        except (pd.errors.EmptyDataError, pd.errors.ParserError, ValueError) as exc:
            raise ValueError(
                "The uploaded CSV file is unreadable or malformed."
            ) from exc
    else:
        try:
            df = pd.read_excel(
                buffer,
                header=None,
                dtype=object,
                engine="openpyxl",
            )
        except (
            zipfile.BadZipFile,
            InvalidFileException,
            EOFError,
            OSError,
            ValueError,
        ) as exc:
            raise ValueError(
                "The uploaded XLSX file is corrupted or invalid."
            ) from exc

    if df.empty or df.dropna(how="all").empty:
        raise ValueError("The uploaded file is empty.")

    # Read the first row as column headers so duplicate headers can be detected.
    headers = [
        str(clean_value(value) or "").strip().lower()
        for value in df.iloc[0].tolist()
    ]

    if any(not header for header in headers):
        raise ValueError("The file contains an empty column name.")

    duplicate_headers = [
        header for header, count in Counter(headers).items() if count > 1
    ]

    if duplicate_headers:
        raise ValueError(
            f"Duplicate column names found: {', '.join(duplicate_headers)}"
        )

    missing_columns = [
        column for column in REQUIRED_COLUMNS if column not in headers
    ]

    if missing_columns:
        raise ValueError(
            f"Missing required columns: {', '.join(missing_columns)}"
        )

    present_optional_columns = [
        column for column in OPTIONAL_COLUMNS if column in headers
    ]
    selected_columns = REQUIRED_COLUMNS + present_optional_columns

    df = df.iloc[1:].copy()
    df.columns = headers
    df = df[selected_columns]

    return df, present_optional_columns


def validate_email_value(raw_email, field_name="email"):
    """Normalize and validate an email address length, format, and domain."""
    email = str(raw_email).strip().lower()
    errors = []

    if len(email) > MAX_EMAIL_LENGTH:
        errors.append(
            f"{field_name} must be at most {MAX_EMAIL_LENGTH} characters"
        )

    if not EMAIL_PATTERN.fullmatch(email):
        errors.append(f"Invalid {field_name} format")
    elif email.rsplit("@", 1)[-1] != ALLOWED_EMAIL_DOMAIN:
        errors.append(
            f"{field_name} must be on the @{ALLOWED_EMAIL_DOMAIN} domain"
        )

    return email, errors


def parse_total_exp_months(raw_value):
    """Parse total experience months as a non-negative integer within bounds."""
    if isinstance(raw_value, bool):
        raise ValueError

    experience = float(raw_value)
    if not math.isfinite(experience) or not experience.is_integer():
        raise ValueError

    months = int(experience)
    if months < 0 or months > MAX_TOTAL_EXP_MONTHS:
        raise ValueError

    return months


def parse_joined_on(raw_value):
    """Parse joining dates explicitly using DD/MM/YYYY or ISO YYYY-MM-DD."""
    if isinstance(raw_value, (pd.Timestamp, datetime)):
        if pd.isna(raw_value):
            raise ValueError
        return raw_value.date()

    if isinstance(raw_value, date):
        return raw_value

    if not isinstance(raw_value, str):
        raise ValueError

    text_value = raw_value.strip()

    if DATE_DMY_PATTERN.fullmatch(text_value):
        return datetime.strptime(text_value, "%d/%m/%Y").date()

    if DATE_ISO_PATTERN.fullmatch(text_value):
        return datetime.strptime(text_value, "%Y-%m-%d").date()

    raise ValueError


def _normalize_date_str(value):
    """Normalize a date or ISO date string to YYYY-MM-DD string."""
    if value is None:
        return None
    if isinstance(value, (datetime, date)):
        return value.isoformat()[:10]
    return str(value)[:10]


def _user_row_to_dict(row):
    """Convert an app_user DB mapping row into a normalized dictionary."""
    email_key = str(row["email"]).strip().lower()
    status = str(row["status"]).strip().upper()
    return {
        "id": row["id"],
        "email": email_key,
        "full_name": row["full_name"],
        "designation_code": row["designation_code"],
        "location_id": row["location_id"],
        "coe_lab_id": row["coe_lab_id"],
        "base_code": row["base_code"],
        "manager_id": row["manager_id"],
        "qualification": row["qualification"],
        "branch": row["branch"],
        "total_exp_months": (
            int(row["total_exp_months"])
            if row["total_exp_months"] is not None
            else None
        ),
        "joined_on": _normalize_date_str(row["joined_on"]),
        "status": status,
        "is_active": status == ACTIVE_STATUS,
    }


def get_users_by_emails(db, emails):
    """Fetch existing app_user records matching lower-cased emails."""
    users = {}
    if not emails:
        return users

    email_list = list(emails)
    query = text("""
        SELECT
            id,
            email,
            full_name,
            designation_code,
            location_id,
            coe_lab_id,
            base_code,
            manager_id,
            qualification,
            branch,
            total_exp_months,
            joined_on,
            status
        FROM app_user
        WHERE email IN :emails
    """).bindparams(bindparam("emails", expanding=True))

    for start in range(0, len(email_list), QUERY_BATCH_SIZE):
        batch = email_list[start:start + QUERY_BATCH_SIZE]
        rows = db.execute(query, {"emails": batch}).mappings().all()
        for row in rows:
            user = _user_row_to_dict(row)
            users[user["email"]] = user

    return users


def get_users_by_ids(db, user_ids):
    """Fetch existing app_user records by primary key id."""
    users = {}
    if not user_ids:
        return users

    id_list = list(user_ids)
    query = text("""
        SELECT
            id,
            email,
            full_name,
            designation_code,
            location_id,
            coe_lab_id,
            base_code,
            manager_id,
            qualification,
            branch,
            total_exp_months,
            joined_on,
            status
        FROM app_user
        WHERE id IN :ids
    """).bindparams(bindparam("ids", expanding=True))

    for start in range(0, len(id_list), QUERY_BATCH_SIZE):
        batch = id_list[start:start + QUERY_BATCH_SIZE]
        rows = db.execute(query, {"ids": batch}).mappings().all()
        for row in rows:
            user = _user_row_to_dict(row)
            users[user["id"]] = user

    return users


def get_active_direct_reports(db, manager_ids):
    """Fetch active direct reports for the given manager IDs."""
    reports_by_manager = defaultdict(list)
    if not manager_ids:
        return reports_by_manager

    id_list = list(manager_ids)
    query = text("""
        SELECT id, email, designation_code, manager_id, status
        FROM app_user
        WHERE manager_id IN :manager_ids
          AND status = :active_status
    """).bindparams(bindparam("manager_ids", expanding=True))

    for start in range(0, len(id_list), QUERY_BATCH_SIZE):
        batch = id_list[start:start + QUERY_BATCH_SIZE]
        rows = db.execute(
            query,
            {"manager_ids": batch, "active_status": ACTIVE_STATUS},
        ).mappings().all()
        for row in rows:
            reports_by_manager[row["manager_id"]].append({
                "id": row["id"],
                "email": str(row["email"]).strip().lower(),
                "designation_code": row["designation_code"],
            })

    return reports_by_manager


def get_reference_data(db):
    """Load designation, location, and CoE lab reference data once."""
    designation_rows = db.execute(text("""
        SELECT code, name, nrank
        FROM designation
    """)).mappings().all()

    location_rows = db.execute(text("""
        SELECT id, code, name
        FROM location
    """)).mappings().all()

    coe_lab_rows = db.execute(text("""
        SELECT id, code, name
        FROM coe_lab
    """)).mappings().all()

    designations_by_name = {}
    designations_by_code_lookup = {}
    designations_by_code = {}

    for row in designation_rows:
        code = str(row["code"]).strip()
        name = str(row["name"]).strip()
        nrank = int(str(row["nrank"]).strip())

        info = {
            "code": code,
            "name": name,
            "nrank": nrank,
            "requires_manager": code.upper() != CEO_CODE,
        }
        designations_by_code[code] = info
        designations_by_name[name.lower()] = code
        designations_by_code_lookup[code.lower()] = code

    locations_by_name = {}
    locations_by_code = {}
    for row in location_rows:
        loc_info = {"id": row["id"], "code": row["code"], "name": row["name"]}
        locations_by_name[str(row["name"]).strip().lower()] = loc_info
        if row["code"] is not None:
            locations_by_code[str(row["code"]).strip().lower()] = loc_info

    coe_labs_by_code = {}
    coe_labs_by_name = {}
    for row in coe_lab_rows:
        lab_info = {"id": row["id"], "code": row["code"], "name": row["name"]}
        if row["code"] is not None:
            coe_labs_by_code[str(row["code"]).strip().lower()] = lab_info
        if row["name"] is not None:
            coe_labs_by_name[str(row["name"]).strip().lower()] = lab_info

    return {
        "designations_by_name": designations_by_name,
        "designations_by_code_lookup": designations_by_code_lookup,
        "designations_by_code": designations_by_code,
        "locations_by_name": locations_by_name,
        "locations_by_code": locations_by_code,
        "coe_labs_by_code": coe_labs_by_code,
        "coe_labs_by_name": coe_labs_by_name,
    }


def validate_employee(employee, refs, has_base_code_col):
    """Validate one employee row and resolve reference IDs."""
    errors = []

    for column in MANDATORY_CELL_COLUMNS:
        if employee.get(column) is None:
            errors.append(f"{column} is required")

    if errors:
        return errors, None

    email, email_errors = validate_email_value(employee["email"], "email")
    errors.extend(email_errors)

    full_name = str(employee["full_name"]).strip()
    if len(full_name) > MAX_TEXT_FIELD_LENGTH:
        errors.append(
            f"full_name must be at most {MAX_TEXT_FIELD_LENGTH} characters"
        )

    qualification = str(employee["qualification"]).strip()
    if len(qualification) > MAX_TEXT_FIELD_LENGTH:
        errors.append(
            f"qualification must be at most {MAX_TEXT_FIELD_LENGTH} characters"
        )

    branch = str(employee["branch"]).strip()
    if len(branch) > MAX_TEXT_FIELD_LENGTH:
        errors.append(
            f"branch must be at most {MAX_TEXT_FIELD_LENGTH} characters"
        )

    base_code = None
    if has_base_code_col and employee.get("base_code") is not None:
        base_code = str(employee["base_code"]).strip().upper()
        if len(base_code) > MAX_BASE_CODE_LENGTH:
            errors.append(
                f"base_code must be at most {MAX_BASE_CODE_LENGTH} characters"
            )

    designation_key = str(employee["designation"]).strip().lower()
    designation_code = (
        refs["designations_by_name"].get(designation_key)
        or refs["designations_by_code_lookup"].get(designation_key)
    )
    if not designation_code:
        errors.append(f"Unknown designation: {employee['designation']}")

    location_key = str(employee["location"]).strip().lower()
    location = (
        refs["locations_by_name"].get(location_key)
        or refs["locations_by_code"].get(location_key)
    )
    if not location:
        errors.append(f"Unknown location: {employee['location']}")

    coe_lab_id = None
    if employee.get("coe_lab") is not None:
        coe_lab_key = str(employee["coe_lab"]).strip().lower()
        coe_lab = (
            refs["coe_labs_by_code"].get(coe_lab_key)
            or refs["coe_labs_by_name"].get(coe_lab_key)
        )
        if not coe_lab:
            errors.append(f"Unknown CoE lab: {employee['coe_lab']}")
        else:
            coe_lab_id = coe_lab["id"]

    try:
        total_exp_months = parse_total_exp_months(employee["total_exp_months"])
    except (TypeError, ValueError):
        errors.append(
            f"total_exp_months must be a whole number between 0 and {MAX_TOTAL_EXP_MONTHS}"
        )
        total_exp_months = None

    try:
        joined_on = parse_joined_on(employee["joined_on"])
    except (TypeError, ValueError):
        errors.append(
            "joined_on must be a valid date in DD/MM/YYYY or YYYY-MM-DD format"
        )
        joined_on = None

    manager_email = None
    if employee.get("manager_email") is not None:
        manager_email, mgr_errors = validate_email_value(
            employee["manager_email"], "manager_email"
        )
        errors.extend(mgr_errors)
        if not mgr_errors and manager_email == email:
            errors.append("An employee cannot be their own manager")

    if errors:
        return errors, None

    resolved_data = {
        "email": email,
        "full_name": full_name,
        "designation_code": designation_code,
        "location_id": location["id"],
        "coe_lab_id": coe_lab_id,
        "qualification": qualification,
        "branch": branch,
        "total_exp_months": total_exp_months,
        "joined_on": joined_on,
        "manager_email": manager_email,
    }
    if has_base_code_col:
        resolved_data["base_code"] = base_code

    return [], resolved_data


def _load_db_ancestor_chains(db, seed_user_ids, db_users_by_id):
    """Load DB ancestors along manager_id chains to support cycle detection."""
    frontier = {uid for uid in seed_user_ids if uid and uid not in db_users_by_id}
    while frontier:
        fetched = get_users_by_ids(db, frontier)
        db_users_by_id.update(fetched)
        next_frontier = set()
        for user in fetched.values():
            mgr_id = user.get("manager_id")
            if mgr_id and mgr_id not in db_users_by_id:
                next_frontier.add(mgr_id)
        frontier = next_frontier


def resolve_and_validate_managers(db, candidates, existing_users_by_email, refs):
    """Second pass: resolve managers, check nrank/status/demotions, and reject loops."""
    designations_by_code = refs["designations_by_code"]

    # Fetch any managers who exist in app_user but were not part of the sheet.
    manager_emails = {
        c["data"]["manager_email"]
        for c in candidates
        if c["data"]["manager_email"] is not None
    }
    missing_mgr_emails = manager_emails - set(existing_users_by_email.keys())
    if missing_mgr_emails:
        existing_users_by_email.update(
            get_users_by_emails(db, missing_mgr_emails)
        )

    # Fetch active direct reports for updated existing users (for demotion checks).
    updated_user_ids = {
        existing_users_by_email[c["email"]]["id"]
        for c in candidates
        if c["action"] == "update"
    }
    reports_by_manager_id = get_active_direct_reports(db, updated_user_ids)

    candidates_by_email = {c["email"]: c for c in candidates}
    rejected_by_email = {}

    def reject_candidate(email, reason):
        candidates_by_email.pop(email, None)
        rejected_by_email[email] = [reason]

    # Iteratively validate direct manager rules & demotion constraints until fixed point.
    changed = True
    while changed:
        changed = False
        for email in list(candidates_by_email.keys()):
            cand = candidates_by_email[email]
            data = cand["data"]
            desig = designations_by_code[data["designation_code"]]
            mgr_email = data["manager_email"]

            if cand["is_active"] and desig["requires_manager"] and not mgr_email:
                reject_candidate(
                    email,
                    f"manager_email is required for designation {desig['name']}",
                )
                changed = True
                continue

            # If an existing person's designation changes, check against their active reports
            # using the reports' post-sheet designations and manager assignments.
            if cand["action"] == "update":
                existing_user = existing_users_by_email[email]
                if data["designation_code"] != existing_user["designation_code"]:
                    active_reports = reports_by_manager_id.get(
                        existing_user["id"], []
                    )
                    demotion_error = None
                    for report in active_reports:
                        report_email = report["email"]
                        if report_email in candidates_by_email:
                            report_cand = candidates_by_email[report_email]
                            if not report_cand["is_active"]:
                                continue
                            if report_cand["data"]["manager_email"] != email:
                                continue
                            report_desig_code = report_cand["data"]["designation_code"]
                        else:
                            report_desig_code = report["designation_code"]

                        report_desig = designations_by_code[report_desig_code]
                        if desig["nrank"] <= report_desig["nrank"]:
                            demotion_error = (
                                f"Cannot change designation to {desig['name']}: "
                                f"active report ranks equal or higher ({report_desig['name']})"
                            )
                            break

                    if demotion_error:
                        reject_candidate(email, demotion_error)
                        changed = True
                        continue

            if not mgr_email:
                continue

            if mgr_email in candidates_by_email:
                mgr_cand = candidates_by_email[mgr_email]
                mgr_active = mgr_cand["is_active"]
                mgr_desig_code = mgr_cand["data"]["designation_code"]
            elif mgr_email in existing_users_by_email:
                mgr_db = existing_users_by_email[mgr_email]
                mgr_active = mgr_db["is_active"]
                mgr_desig_code = mgr_db["designation_code"]
            else:
                reject_candidate(email, f"Manager not found: {mgr_email}")
                changed = True
                continue

            if not mgr_active:
                reject_candidate(email, f"Manager is not active: {mgr_email}")
                changed = True
                continue

            mgr_desig = designations_by_code[mgr_desig_code]
            if mgr_desig["nrank"] <= desig["nrank"]:
                reject_candidate(
                    email,
                    f"Manager {mgr_email} ({mgr_desig['name']}) must have a higher rank than {desig['name']}",
                )
                changed = True

    # Detect reporting loops across both sheet updates and pre-existing DB rows.
    db_users_by_id = {
        user["id"]: user for user in existing_users_by_email.values()
    }
    seed_ids = {
        user["manager_id"]
        for user in existing_users_by_email.values()
        if user.get("manager_id")
    }
    _load_db_ancestor_chains(db, seed_ids, db_users_by_id)

    for start_email in list(candidates_by_email.keys()):
        if start_email not in candidates_by_email:
            continue

        visited_path = []
        visited_set = set()
        node_key = ("email", start_email)

        while node_key is not None:
            if node_key in visited_set:
                cycle_start = visited_path.index(node_key)
                cycle_nodes = visited_path[cycle_start:]
                cycle_emails = {
                    val for kind, val in cycle_nodes if kind == "email"
                }
                for kind, val in cycle_nodes:
                    if kind == "id" and val in db_users_by_id:
                        cycle_emails.add(db_users_by_id[val]["email"])

                for cyc_email in list(cycle_emails):
                    if cyc_email in candidates_by_email:
                        reject_candidate(
                            cyc_email,
                            f"Reporting loop detected involving {cyc_email}",
                        )
                if (
                    not (cycle_emails & set(candidates_by_email))
                    and start_email in candidates_by_email
                ):
                    reject_candidate(
                        start_email,
                        f"Reporting loop detected in management chain for {start_email}",
                    )
                break

            visited_set.add(node_key)
            visited_path.append(node_key)

            kind, val = node_key
            if kind == "email":
                if val in candidates_by_email:
                    next_email = candidates_by_email[val]["data"]["manager_email"]
                    node_key = ("email", next_email) if next_email else None
                elif val in existing_users_by_email:
                    next_id = existing_users_by_email[val].get("manager_id")
                    node_key = ("id", next_id) if next_id else None
                else:
                    node_key = None
            else:
                db_user = db_users_by_id.get(val)
                if not db_user:
                    node_key = None
                elif db_user["email"] in candidates_by_email:
                    node_key = ("email", db_user["email"])
                else:
                    next_id = db_user.get("manager_id")
                    node_key = ("id", next_id) if next_id else None

    # Prune any remaining candidates whose in-sheet manager was rejected in loop detection.
    changed = True
    while changed:
        changed = False
        for email in list(candidates_by_email.keys()):
            mgr_email = candidates_by_email[email]["data"]["manager_email"]
            if (
                mgr_email
                and mgr_email not in candidates_by_email
                and mgr_email not in existing_users_by_email
            ):
                reject_candidate(email, f"Manager not found: {mgr_email}")
                changed = True

    remaining = [
        cand for cand in candidates if cand["email"] in candidates_by_email
    ]
    return remaining, rejected_by_email


def _topological_sort_candidates(candidates):
    """Order DAG candidates so managers are persisted before their reports."""
    by_email = {c["email"]: c for c in candidates}
    children = defaultdict(list)
    in_degree = {c["email"]: 0 for c in candidates}

    for cand in candidates:
        mgr_email = cand["data"]["manager_email"]
        if mgr_email and mgr_email in by_email:
            children[mgr_email].append(cand["email"])
            in_degree[cand["email"]] += 1

    queue = deque(
        cand["email"] for cand in candidates if in_degree[cand["email"]] == 0
    )
    ordered = []

    while queue:
        email = queue.popleft()
        ordered.append(by_email[email])
        for child_email in children[email]:
            in_degree[child_email] -= 1
            if in_degree[child_email] == 0:
                queue.append(child_email)

    return ordered


def _audit_snapshot(
    *,
    email,
    full_name,
    designation_code,
    location_id,
    coe_lab_id,
    base_code,
    manager_id,
    qualification,
    branch,
    total_exp_months,
    joined_on,
    status,
):
    """Build a camelCase audit snapshot matching the People API fields."""
    return {
        "email": email,
        "fullName": full_name,
        "designationCode": designation_code,
        "locationId": location_id,
        "coeLabId": coe_lab_id,
        "baseCode": base_code,
        "managerId": manager_id,
        "qualification": qualification,
        "branch": branch,
        "totalExpMonths": total_exp_months,
        "joinedOn": _normalize_date_str(joined_on),
        "status": status,
    }


def persist_employees(
    db,
    valid_candidates,
    existing_users_by_email,
    has_base_code_col,
    actor_id,
    request_id,
    ip_address,
):
    """Persist each employee, manager_id, and audit_log inside one savepoint per row."""
    ordered_candidates = _topological_sort_candidates(valid_candidates)

    ids_by_email = {
        email: info["id"] for email, info in existing_users_by_email.items()
    }
    created_emails = set()
    updated_emails = set()
    unchanged_emails = set()
    rejections = {}

    insert_user_query = text("""
        INSERT INTO app_user (
            id,
            email,
            full_name,
            designation_code,
            location_id,
            coe_lab_id,
            base_code,
            manager_id,
            qualification,
            branch,
            total_exp_months,
            joined_on,
            status
        )
        VALUES (
            :id,
            :email,
            :full_name,
            :designation_code,
            :location_id,
            :coe_lab_id,
            :base_code,
            :manager_id,
            :qualification,
            :branch,
            :total_exp_months,
            :joined_on,
            :status
        )
    """)

    base_code_set = ",\n            base_code = :base_code" if has_base_code_col else ""
    update_user_query = text(f"""
        UPDATE app_user
        SET
            full_name = :full_name,
            designation_code = :designation_code,
            location_id = :location_id,
            coe_lab_id = :coe_lab_id{base_code_set},
            manager_id = :manager_id,
            qualification = :qualification,
            branch = :branch,
            total_exp_months = :total_exp_months,
            joined_on = :joined_on
        WHERE id = :id
    """)

    insert_audit_query = text("""
        INSERT INTO audit_log (
            actor_id,
            action,
            entity_type,
            entity_id,
            subject_user_id,
            summary,
            before_data,
            after_data,
            request_id,
            ip_address
        )
        VALUES (
            :actor_id,
            :action,
            :entity_type,
            :entity_id,
            :subject_user_id,
            :summary,
            :before_data,
            :after_data,
            :request_id,
            :ip_address
        )
    """)

    for cand in ordered_candidates:
        email = cand["email"]
        data = cand["data"]
        mgr_email = data["manager_email"]

        if mgr_email is not None and mgr_email not in ids_by_email:
            rejections[email] = [f"Manager could not be persisted: {mgr_email}"]
            continue

        manager_id = ids_by_email[mgr_email] if mgr_email else None

        if cand["action"] == "update":
            existing = existing_users_by_email[email]
            user_id = existing["id"]
            effective_base_code = (
                data["base_code"] if has_base_code_col else existing["base_code"]
            )
            before_snapshot = _audit_snapshot(
                email=existing["email"],
                full_name=existing["full_name"],
                designation_code=existing["designation_code"],
                location_id=existing["location_id"],
                coe_lab_id=existing["coe_lab_id"],
                base_code=existing["base_code"],
                manager_id=existing["manager_id"],
                qualification=existing["qualification"],
                branch=existing["branch"],
                total_exp_months=existing["total_exp_months"],
                joined_on=existing["joined_on"],
                status=existing["status"],
            )
            after_snapshot = _audit_snapshot(
                email=email,
                full_name=data["full_name"],
                designation_code=data["designation_code"],
                location_id=data["location_id"],
                coe_lab_id=data["coe_lab_id"],
                base_code=effective_base_code,
                manager_id=manager_id,
                qualification=data["qualification"],
                branch=data["branch"],
                total_exp_months=data["total_exp_months"],
                joined_on=data["joined_on"],
                status=existing["status"],
            )

            if before_snapshot == after_snapshot:
                unchanged_emails.add(email)
                continue

            params = {
                "id": user_id,
                "full_name": data["full_name"],
                "designation_code": data["designation_code"],
                "location_id": data["location_id"],
                "coe_lab_id": data["coe_lab_id"],
                "manager_id": manager_id,
                "qualification": data["qualification"],
                "branch": data["branch"],
                "total_exp_months": data["total_exp_months"],
                "joined_on": data["joined_on"],
            }
            if has_base_code_col:
                params["base_code"] = data["base_code"]

            audit_params = {
                "actor_id": actor_id,
                "action": "UPDATE",
                "entity_type": "app_user",
                "entity_id": user_id,
                "subject_user_id": user_id,
                "summary": "Updated user via team sheet import",
                "before_data": json.dumps(before_snapshot),
                "after_data": json.dumps(after_snapshot),
                "request_id": request_id,
                "ip_address": ip_address,
            }

            try:
                with db.begin_nested():
                    db.execute(update_user_query, params)
                    db.execute(insert_audit_query, audit_params)
                updated_emails.add(email)
            except SQLAlchemyError as error:
                logger.warning(
                    "Database rejected row %d (%s)",
                    cand["row"],
                    type(error).__name__,
                )
                if data["designation_code"] != existing["designation_code"]:
                    ids_by_email.pop(email, None)
                rejections[email] = ["Database rejected this record."]
        else:
            user_id = str(uuid.uuid4())
            effective_base_code = data.get("base_code") if has_base_code_col else None
            after_snapshot = _audit_snapshot(
                email=email,
                full_name=data["full_name"],
                designation_code=data["designation_code"],
                location_id=data["location_id"],
                coe_lab_id=data["coe_lab_id"],
                base_code=effective_base_code,
                manager_id=manager_id,
                qualification=data["qualification"],
                branch=data["branch"],
                total_exp_months=data["total_exp_months"],
                joined_on=data["joined_on"],
                status=ACTIVE_STATUS,
            )

            params = {
                "id": user_id,
                "email": email,
                "full_name": data["full_name"],
                "designation_code": data["designation_code"],
                "location_id": data["location_id"],
                "coe_lab_id": data["coe_lab_id"],
                "base_code": effective_base_code,
                "manager_id": manager_id,
                "qualification": data["qualification"],
                "branch": data["branch"],
                "total_exp_months": data["total_exp_months"],
                "joined_on": data["joined_on"],
                "status": ACTIVE_STATUS,
            }

            audit_params = {
                "actor_id": actor_id,
                "action": "CREATE",
                "entity_type": "app_user",
                "entity_id": user_id,
                "subject_user_id": user_id,
                "summary": "Created user via team sheet import",
                "before_data": None,
                "after_data": json.dumps(after_snapshot),
                "request_id": request_id,
                "ip_address": ip_address,
            }

            try:
                with db.begin_nested():
                    db.execute(insert_user_query, params)
                    db.execute(insert_audit_query, audit_params)
                ids_by_email[email] = user_id
                created_emails.add(email)
            except SQLAlchemyError as error:
                logger.warning(
                    "Database rejected row %d (%s)",
                    cand["row"],
                    type(error).__name__,
                )
                rejections[email] = ["Database rejected this record."]

    return created_emails, updated_emails, unchanged_emails, rejections


def _save_import_job(
    db,
    *,
    job_id,
    file_name,
    uploaded_by,
    rows_read,
    rows_created,
    rows_updated,
    rows_rejected,
    rejected_records,
):
    """Persist one import_job summary row for the upload."""
    errors_payload = [
        {
            "row": item["row"],
            "email": item["email"],
            "messages": item["message"],
        }
        for item in rejected_records
    ]

    db.execute(
        text("""
            INSERT INTO import_job (
                id,
                file_name,
                uploaded_by,
                rows_read,
                rows_created,
                rows_updated,
                rows_rejected,
                errors
            )
            VALUES (
                :id,
                :file_name,
                :uploaded_by,
                :rows_read,
                :rows_created,
                :rows_updated,
                :rows_rejected,
                :errors
            )
        """),
        {
            "id": job_id,
            "file_name": (file_name or "upload")[:255],
            "uploaded_by": uploaded_by,
            "rows_read": rows_read,
            "rows_created": rows_created,
            "rows_updated": rows_updated,
            "rows_rejected": rows_rejected,
            "errors": json.dumps(errors_payload),
        },
    )


def get_import_job(db, import_id):
    """Fetch an import_job record by ID, or return None if not found."""
    row = db.execute(
        text("""
            SELECT
                id,
                file_name,
                uploaded_by,
                rows_read,
                rows_created,
                rows_updated,
                rows_rejected,
                errors,
                created_at
            FROM import_job
            WHERE id = :id
        """),
        {"id": import_id},
    ).mappings().first()

    if not row:
        return None

    errors = row["errors"]
    if isinstance(errors, str):
        errors = json.loads(errors)

    created_at = row["created_at"]
    if isinstance(created_at, datetime):
        created_at = created_at.isoformat()

    return {
        "id": row["id"],
        "file_name": row["file_name"],
        "uploaded_by": row["uploaded_by"],
        "rows_read": row["rows_read"],
        "rows_created": row["rows_created"],
        "rows_updated": row["rows_updated"],
        "rows_rejected": row["rows_rejected"],
        "errors": errors or [],
        "created_at": created_at,
    }


def _validate_actor_row_permissions(actor, resolved_data, existing_user, refs):
    """Enforce uploader rank and location/CoE lab scope for non-CEO managers."""
    if not actor:
        return []

    actor_code = str(actor.get("designation_code") or "").strip().upper()
    if actor_code == CEO_CODE:
        return []

    designations_by_code = refs["designations_by_code"]
    actor_rank = actor.get("designation_rank")
    if actor_rank is None:
        actor_desig = designations_by_code.get(actor_code)
        actor_rank = actor_desig["nrank"] if actor_desig else None

    if actor_rank is None:
        return ["Unable to verify uploader rank."]

    errors = []
    target_code = resolved_data["designation_code"]
    target_desig = designations_by_code[target_code]

    if target_code.upper() in C_LEVEL_DESIGNATIONS:
        errors.append("Only the CEO can import or update C-level designations")
    elif target_desig["nrank"] >= actor_rank:
        errors.append(
            "You cannot assign a designation equal to or higher than your own rank"
        )

    if existing_user:
        if existing_user["id"] == actor.get("id"):
            errors.append("You cannot modify your own account via bulk import")

        existing_code = str(existing_user["designation_code"]).strip().upper()
        existing_desig = designations_by_code.get(existing_code)
        if existing_code in C_LEVEL_DESIGNATIONS or (
            existing_desig and existing_desig["nrank"] >= actor_rank
        ):
            errors.append(
                "You cannot modify an employee ranked equal to or higher than your own rank"
            )

    scope = actor.get("scope") or {}
    scoped_location_id = scope.get("location_id")
    if scoped_location_id is not None:
        if resolved_data["location_id"] != scoped_location_id:
            errors.append("Employee location is outside your permitted scope")
        elif (
            existing_user
            and existing_user.get("location_id") is not None
            and existing_user["location_id"] != scoped_location_id
        ):
            errors.append("Existing employee is outside your location scope")

    scoped_coe_lab_id = scope.get("coe_lab_id")
    if scoped_coe_lab_id is not None:
        if resolved_data["coe_lab_id"] != scoped_coe_lab_id:
            errors.append(
                "Employee CoE lab must match your permitted CoE lab scope"
            )
        elif (
            existing_user
            and existing_user.get("coe_lab_id") is not None
            and existing_user["coe_lab_id"] != scoped_coe_lab_id
        ):
            errors.append("Existing employee is outside your CoE lab scope")

    return errors


def process_employee_file(
    upload_file,
    db,
    *,
    actor_id,
    request_id,
    ip_address,
    actor=None,
):
    """Validate the uploaded file, resolve references and managers, audit, and record import_job."""
    df, present_optional_columns = read_employee_file(upload_file)
    has_base_code_col = "base_code" in present_optional_columns
    all_columns = REQUIRED_COLUMNS + present_optional_columns

    employees = []
    for row_number, row in enumerate(df.to_dict(orient="records"), start=2):
        employee = {
            column: clean_value(row.get(column))
            for column in all_columns
        }
        if all(value is None for value in employee.values()):
            continue

        employees.append({
            "row_number": row_number,
            "employee": employee,
        })

    if not employees:
        raise ValueError("The uploaded file does not contain employee records.")

    email_counts = Counter(
        str(item["employee"]["email"]).strip().lower()
        for item in employees
        if item["employee"]["email"] is not None
    )
    duplicate_upload_emails = {
        email for email, count in email_counts.items() if count > 1
    }

    uploaded_emails = set(email_counts.keys())
    existing_users = get_users_by_emails(db, uploaded_emails)
    refs = get_reference_data(db)

    pass1_valid = []
    results = []

    for item in employees:
        row_number = item["row_number"]
        employee = item["employee"]
        email = (
            str(employee["email"]).strip().lower()
            if employee["email"] is not None
            else None
        )

        errors = []
        if email and email in duplicate_upload_emails:
            errors.append("Duplicate email in uploaded file")

        validation_errors, resolved_data = validate_employee(
            employee, refs, has_base_code_col
        )
        errors.extend(validation_errors)

        if not errors:
            existing_user = existing_users.get(email)
            errors.extend(
                _validate_actor_row_permissions(
                    actor, resolved_data, existing_user, refs
                )
            )
        else:
            existing_user = existing_users.get(email)

        if errors:
            results.append({
                "row": row_number,
                "email": email,
                "status": "rejected",
                "message": errors,
            })
            continue

        pass1_valid.append({
            "row": row_number,
            "email": email,
            "action": "update" if existing_user else "create",
            "is_active": existing_user["is_active"] if existing_user else True,
            "data": resolved_data,
        })

    final_valid, pass2_rejections = resolve_and_validate_managers(
        db, pass1_valid, existing_users, refs
    )

    for cand in pass1_valid:
        if cand["email"] in pass2_rejections:
            results.append({
                "row": cand["row"],
                "email": cand["email"],
                "status": "rejected",
                "message": pass2_rejections[cand["email"]],
            })

    created_emails = set()
    updated_emails = set()
    unchanged_emails = set()
    db_rejections = {}

    if final_valid:
        created_emails, updated_emails, unchanged_emails, db_rejections = (
            persist_employees(
                db,
                final_valid,
                existing_users,
                has_base_code_col,
                actor_id,
                request_id,
                ip_address,
            )
        )

    for cand in final_valid:
        email = cand["email"]
        if email in created_emails:
            results.append({
                "row": cand["row"],
                "email": email,
                "status": "created",
                "message": "Employee created successfully",
            })
        elif email in updated_emails:
            results.append({
                "row": cand["row"],
                "email": email,
                "status": "updated",
                "message": "Employee updated successfully",
            })
        elif email in unchanged_emails:
            results.append({
                "row": cand["row"],
                "email": email,
                "status": "unchanged",
                "message": "No changes detected",
            })
        else:
            results.append({
                "row": cand["row"],
                "email": email,
                "status": "rejected",
                "message": db_rejections.get(
                    email, ["Employee could not be saved"]
                ),
            })

    results.sort(key=lambda item: item["row"])

    rows_created = sum(1 for item in results if item["status"] == "created")
    rows_updated = sum(1 for item in results if item["status"] == "updated")
    rejected_records = [item for item in results if item["status"] == "rejected"]
    rows_rejected = len(rejected_records)
    rows_read = len(employees)

    job_id = str(uuid.uuid4())
    _save_import_job(
        db,
        job_id=job_id,
        file_name=upload_file.filename,
        uploaded_by=actor_id,
        rows_read=rows_read,
        rows_created=rows_created,
        rows_updated=rows_updated,
        rows_rejected=rows_rejected,
        rejected_records=rejected_records,
    )
    db.commit()

    return {
        "id": job_id,
        "file_name": upload_file.filename,
        "uploaded_by": actor_id,
        "rows_read": rows_read,
        "rows_created": rows_created,
        "rows_updated": rows_updated,
        "rows_rejected": rows_rejected,
        "total_records": len(results),
        "created": rows_created,
        "updated": rows_updated,
        "successful": rows_created + rows_updated,
        "rejected": rows_rejected,
        "records": results,
    }
