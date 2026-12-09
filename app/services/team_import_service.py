import logging
import math
import re
import uuid
from collections import Counter
from datetime import date, datetime

import pandas as pd
from sqlalchemy import bindparam, inspect, text
from sqlalchemy.exc import SQLAlchemyError


logger = logging.getLogger(__name__)

# Columns expected in the uploaded Excel or CSV file.
REQUIRED_COLUMNS = [
    "email",
    "full_name",
    "designation",
    "location",
    # "coe_lab",
    # "manager_email",
    "qualification",
    "branch",
    "total_exp_months",
    "joined_on",
]

# Optional columns accepted when present in the sheet.
OPTIONAL_COLUMNS = [
    "base_code",
]

# manager_email may be blank for top-level designations (e.g. CEO).
MANDATORY_CELL_COLUMNS = [
    column for column in REQUIRED_COLUMNS if column != "manager_email"
]

ALLOWED_EMAIL_DOMAIN = "bridgelabz.com"
MAX_EMAIL_LENGTH = 254
MAX_TEXT_FIELD_LENGTH = 160
MAX_BASE_CODE_LENGTH = 64
MAX_TOTAL_EXP_MONTHS = 720  # 60 years

EMAIL_PATTERN = re.compile(r"[^@\s]+@[^@\s]+\.[^@\s]+")
DATE_DMY_PATTERN = re.compile(r"^\d{2}/\d{2}/\d{4}$")
DATE_ISO_PATTERN = re.compile(r"^\d{4}-\d{2}-\d{2}$")

QUERY_BATCH_SIZE = 500


def clean_value(value):
    """Convert empty cells to None and remove extra spaces."""
    if pd.isna(value):
        return None

    if isinstance(value, str):
        value = value.strip()
        return value if value else None

    return value


def read_employee_file(upload_file):
    """Read the first Excel sheet or CSV file and validate headers."""
    upload_file.file.seek(0)

    if upload_file.filename.lower().endswith(".csv"):
        df = pd.read_csv(
            upload_file.file,
            header=None,
            dtype=object,
            encoding="utf-8-sig",
        )
    else:
        df = pd.read_excel(
            upload_file.file,
            header=None,
            dtype=object,
            engine="openpyxl",
        )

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

    # if DATE_ISO_PATTERN.fullmatch(text_value):
    #     return datetime.strptime(text_value, "%Y-%m-%d").date()

    raise ValueError


def _first_present(columns, candidates):
    """Return the first candidate column name present in the table."""
    for candidate in candidates:
        if candidate in columns:
            return candidate
    return None


def get_table_schema_info(db):
    """Inspect relevant columns on app_user and designation tables."""
    inspector = inspect(db.get_bind())
    app_user_cols = {
        col["name"] for col in inspector.get_columns("app_user")
    }
    designation_cols = {
        col["name"] for col in inspector.get_columns("designation")
    }

    return {
        "has_manager_id": "manager_id" in app_user_cols,
        "active_column": _first_present(
            app_user_cols, ("is_active", "status")
        ),
        "rank_column": _first_present(
            designation_cols,
            ("rank", "hierarchy_level", "level", "sort_order"),
        ),
        "requires_manager_column": _first_present(
            designation_cols,
            ("requires_manager", "needs_manager", "has_manager"),
        ),
    }


def _row_is_active(row, active_column):
    """Determine whether an app_user row is active."""
    if active_column is None:
        return True

    value = row.get(active_column)
    if value is None:
        return True

    if active_column == "status":
        return str(value).strip().upper() == "ACTIVE"

    return bool(value)


def get_users_by_emails(db, emails, schema_info):
    """Fetch existing app_user records matching lower-cased emails."""
    users = {}
    if not emails:
        return users

    select_cols = ["id", "email", "designation_code"]
    if schema_info["has_manager_id"]:
        select_cols.append("manager_id")
    if schema_info["active_column"]:
        select_cols.append(schema_info["active_column"])

    email_list = list(emails)
    query = text(f"""
        SELECT {', '.join(select_cols)}
        FROM app_user
        WHERE email IN :emails
    """).bindparams(bindparam("emails", expanding=True))

    for start in range(0, len(email_list), QUERY_BATCH_SIZE):
        batch = email_list[start:start + QUERY_BATCH_SIZE]
        rows = db.execute(query, {"emails": batch}).mappings().all()
        for row in rows:
            email_key = str(row["email"]).strip().lower()
            users[email_key] = {
                "id": row["id"],
                "email": email_key,
                "designation_code": row["designation_code"],
                "manager_id": (
                    row["manager_id"] if schema_info["has_manager_id"] else None
                ),
                "is_active": _row_is_active(
                    row, schema_info["active_column"]
                ),
            }

    return users


def get_users_by_ids(db, user_ids, schema_info):
    """Fetch existing app_user records by primary key id."""
    users = {}
    if not user_ids:
        return users

    select_cols = ["id", "email", "designation_code"]
    if schema_info["has_manager_id"]:
        select_cols.append("manager_id")
    if schema_info["active_column"]:
        select_cols.append(schema_info["active_column"])

    id_list = list(user_ids)
    query = text(f"""
        SELECT {', '.join(select_cols)}
        FROM app_user
        WHERE id IN :ids
    """).bindparams(bindparam("ids", expanding=True))

    for start in range(0, len(id_list), QUERY_BATCH_SIZE):
        batch = id_list[start:start + QUERY_BATCH_SIZE]
        rows = db.execute(query, {"ids": batch}).mappings().all()
        for row in rows:
            users[row["id"]] = {
                "id": row["id"],
                "email": str(row["email"]).strip().lower(),
                "designation_code": row["designation_code"],
                "manager_id": (
                    row["manager_id"] if schema_info["has_manager_id"] else None
                ),
                "is_active": _row_is_active(
                    row, schema_info["active_column"]
                ),
            }

    return users


def _parse_requires_manager(row, req_col):
    """Infer whether a designation requires a manager."""
    if req_col is not None and row.get(req_col) is not None:
        return bool(row[req_col])

    code = str(row["code"]).strip().upper()
    name = str(row["name"]).strip().upper()
    return code != "CEO" and name != "CEO"


def _infer_rank_direction(designations_by_code):
    """Return True if smaller numeric rank means higher authority (e.g. CEO=1)."""
    ranked = [
        info for info in designations_by_code.values()
        if info["rank"] is not None
    ]
    if len(ranked) < 2:
        return True

    top_levels = [info["rank"] for info in ranked if not info["requires_manager"]]
    other_levels = [info["rank"] for info in ranked if info["requires_manager"]]

    if top_levels and other_levels:
        return min(top_levels) < max(other_levels)

    return True


def get_reference_data(db, schema_info):
    """Load designation, location, and CoE lab reference data once."""
    designation_rows = db.execute(text("""
        SELECT *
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

    rank_col = schema_info["rank_column"]
    req_col = schema_info["requires_manager_column"]

    designations_by_name = {}
    designations_by_code_lookup = {}
    designations_by_code = {}

    for row in designation_rows:
        code = row["code"]
        name = row["name"]
        rank_val = row.get(rank_col) if rank_col else None
        requires_mgr = _parse_requires_manager(row, req_col)

        info = {
            "code": code,
            "name": name,
            "rank": float(rank_val) if rank_val is not None else None,
            "requires_manager": requires_mgr,
        }
        designations_by_code[code] = info
        designations_by_name[str(name).strip().lower()] = code
        designations_by_code_lookup[str(code).strip().lower()] = code

    higher_rank_is_lower_number = _infer_rank_direction(designations_by_code)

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
        "higher_rank_is_lower_number": higher_rank_is_lower_number,
        "locations_by_name": locations_by_name,
        "locations_by_code": locations_by_code,
        "coe_labs_by_code": coe_labs_by_code,
        "coe_labs_by_name": coe_labs_by_name,
    }


def _is_ranked_higher(manager_rank, employee_rank, higher_rank_is_lower_number):
    """Return True if manager_rank represents strictly higher authority."""
    if manager_rank is None or employee_rank is None:
        return True

    if higher_rank_is_lower_number:
        return manager_rank < employee_rank

    return manager_rank > employee_rank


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
        base_code = str(employee["base_code"]).strip()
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

    # coe_lab_key = str(employee["coe_lab"]).strip().lower()
    # coe_lab = (
    #     refs["coe_labs_by_code"].get(coe_lab_key)
    #     or refs["coe_labs_by_name"].get(coe_lab_key)
    # )
    # if not coe_lab:
    #     errors.append(f"Unknown CoE lab: {employee['coe_lab']}")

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
            "joined_on must be a valid date in DD/MM/YYYY format"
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
        "coe_lab_id": coe_lab["id"],
        "qualification": qualification,
        "branch": branch,
        "total_exp_months": total_exp_months,
        "joined_on": joined_on,
        "manager_email": manager_email,
    }
    if has_base_code_col:
        resolved_data["base_code"] = base_code

    return [], resolved_data


def _load_db_ancestor_chains(db, seed_user_ids, db_users_by_id, schema_info):
    """Load DB ancestors along manager_id chains to support cycle detection."""
    if not schema_info["has_manager_id"]:
        return

    frontier = {uid for uid in seed_user_ids if uid and uid not in db_users_by_id}
    while frontier:
        fetched = get_users_by_ids(db, frontier, schema_info)
        db_users_by_id.update(fetched)
        next_frontier = set()
        for user in fetched.values():
            mgr_id = user.get("manager_id")
            if mgr_id and mgr_id not in db_users_by_id:
                next_frontier.add(mgr_id)
        frontier = next_frontier


def resolve_and_validate_managers(
    db,
    candidates,
    existing_users_by_email,
    refs,
    schema_info,
):
    """Second pass: resolve manager_email and enforce active, rank, and loop rules."""
    designations_by_code = refs["designations_by_code"]
    higher_rank_is_lower_number = refs["higher_rank_is_lower_number"]

    # Fetch any managers who exist in app_user but were not part of the sheet.
    manager_emails = {
        c["data"]["manager_email"]
        for c in candidates
        if c["data"]["manager_email"] is not None
    }
    missing_mgr_emails = manager_emails - set(existing_users_by_email.keys())
    if missing_mgr_emails:
        existing_users_by_email.update(
            get_users_by_emails(db, missing_mgr_emails, schema_info)
        )

    candidates_by_email = {c["email"]: c for c in candidates}
    rejected_by_email = {}

    def reject_candidate(email, reason):
        candidates_by_email.pop(email, None)
        rejected_by_email[email] = [reason]

    # Iteratively validate direct manager rules until fixed point.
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

            mgr_desig = designations_by_code.get(mgr_desig_code)
            if mgr_desig and not _is_ranked_higher(
                mgr_desig["rank"],
                desig["rank"],
                higher_rank_is_lower_number,
            ):
                reject_candidate(
                    email,
                    f"Manager {mgr_email} ({mgr_desig['name']}) must be ranked higher than {desig['name']}",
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
    _load_db_ancestor_chains(db, seed_ids, db_users_by_id, schema_info)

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
                if not (cycle_emails & set(candidates_by_email)) and start_email in candidates_by_email:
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


def _execute_batch_with_fallback(db, query, rows, row_key_fn):
    """Execute a statement in batch, falling back to per-row savepoints on DB errors."""
    if not rows:
        return set(), {}

    try:
        with db.begin_nested():
            db.execute(query, rows)
        return {row_key_fn(row) for row in rows}, {}

    except SQLAlchemyError as error:
        logger.warning("Batch database operation failed; retrying records individually")
        
    # except SQLAlchemyError:
    #     logger.warning("Database rejected an individual employee record")
    #     rejected[key] = ["Database rejected this record."]

    succeeded = set()
    rejected = {}

    for row in rows:
        key = row_key_fn(row)
        try:
            with db.begin_nested():
                db.execute(query, row)
            succeeded.add(key)

        except SQLAlchemyError as error:
            logger.warning("Database rejected record %s: %s", key, error)
            rejected[key] = ["Database rejected this record."]

    return succeeded, rejected


def persist_employees(
    db,
    valid_candidates,
    existing_users_by_email,
    has_base_code_col,
    schema_info,
):
    """Persist new/updated employees (Pass 1) and resolve manager_id links (Pass 2)."""
    insert_records = []
    update_records = []
    candidate_by_email = {c["email"]: c for c in valid_candidates}

    for cand in valid_candidates:
        data = cand["data"]
        email = cand["email"]

        if cand["action"] == "update":
            row = {
                "id": existing_users_by_email[email]["id"],
                "email": email,
                "full_name": data["full_name"],
                "designation_code": data["designation_code"],
                "location_id": data["location_id"],
                "coe_lab_id": data["coe_lab_id"],
                "qualification": data["qualification"],
                "branch": data["branch"],
                "total_exp_months": data["total_exp_months"],
                "joined_on": data["joined_on"],
            }
            if has_base_code_col:
                row["base_code"] = data["base_code"]
            update_records.append(row)
        else:
            row = {
                "id": str(uuid.uuid4()),
                "email": email,
                "full_name": data["full_name"],
                "designation_code": data["designation_code"],
                "location_id": data["location_id"],
                "coe_lab_id": data["coe_lab_id"],
                "base_code": data.get("base_code") if has_base_code_col else None,
                "qualification": data["qualification"],
                "branch": data["branch"],
                "total_exp_months": data["total_exp_months"],
                "joined_on": data["joined_on"],
            }
            insert_records.append(row)

    insert_query = text("""
        INSERT INTO app_user (
            id,
            email,
            full_name,
            designation_code,
            location_id,
            coe_lab_id,
            base_code,
            qualification,
            branch,
            total_exp_months,
            joined_on
        )
        VALUES (
            :id,
            :email,
            :full_name,
            :designation_code,
            :location_id,
            :coe_lab_id,
            :base_code,
            :qualification,
            :branch,
            :total_exp_months,
            :joined_on
        )
    """)

    base_code_set = ",\n            base_code = :base_code" if has_base_code_col else ""
    update_query = text(f"""
        UPDATE app_user
        SET
            full_name = :full_name,
            designation_code = :designation_code,
            location_id = :location_id,
            coe_lab_id = :coe_lab_id{base_code_set},
            qualification = :qualification,
            branch = :branch,
            total_exp_months = :total_exp_months,
            joined_on = :joined_on
        WHERE id = :id
    """)

    inserted_emails, insert_rejections = _execute_batch_with_fallback(
        db, insert_query, insert_records, lambda r: r["email"]
    )
    updated_emails, update_rejections = _execute_batch_with_fallback(
        db, update_query, update_records, lambda r: r["email"]
    )

    rejections = {}
    rejections.update(insert_rejections)
    rejections.update(update_rejections)

    ids_by_email = {
        email: info["id"] for email, info in existing_users_by_email.items()
    }
    for row in insert_records:
        if row["email"] in inserted_emails:
            ids_by_email[row["email"]] = row["id"]

    # Pass 2: assign manager_id now that all Pass 1 rows exist in app_user.
    if schema_info["has_manager_id"]:
        persisted_emails = inserted_emails | updated_emails

        # Prune rows whose newly-created manager failed Pass 1 DB persistence.
        pruned = True
        while pruned:
            pruned = False
            for email in list(persisted_emails):
                cand = candidate_by_email[email]
                mgr_email = cand["data"]["manager_email"]
                if mgr_email is not None and mgr_email not in ids_by_email:
                    rejections[email] = [
                        f"Manager could not be persisted: {mgr_email}"
                    ]
                    persisted_emails.discard(email)
                    removed_id = ids_by_email.pop(email, None)
                    if email in inserted_emails:
                        inserted_emails.discard(email)
                        if removed_id is not None:
                            with db.begin_nested():
                                db.execute(
                                    text("DELETE FROM app_user WHERE id = :id"),
                                    {"id": removed_id},
                                )
                    else:
                        updated_emails.discard(email)
                    pruned = True

        manager_updates = [
            {
                "email": email,
                "id": ids_by_email[email],
                "manager_id": (
                    ids_by_email[candidate_by_email[email]["data"]["manager_email"]]
                    if candidate_by_email[email]["data"]["manager_email"]
                    else None
                ),
            }
            for email in persisted_emails
        ]

        manager_query = text("""
            UPDATE app_user
            SET manager_id = :manager_id
            WHERE id = :id
        """)
        mgr_ok, mgr_rejections = _execute_batch_with_fallback(
            db, manager_query, manager_updates, lambda r: r["email"]
        )

        for email, reason in mgr_rejections.items():
            rejections[email] = reason
            if email in inserted_emails:
                inserted_emails.discard(email)
                with db.begin_nested():
                    db.execute(
                        text("DELETE FROM app_user WHERE id = :id"),
                        {"id": ids_by_email[email]},
                    )
            else:
                updated_emails.discard(email)

    db.commit()
    return inserted_emails, updated_emails, rejections


def process_employee_file(upload_file, db):
    """Validate the uploaded file, resolve references and managers, and upsert employees."""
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
    schema_info = get_table_schema_info(db)
    existing_users = get_users_by_emails(db, uploaded_emails, schema_info)
    refs = get_reference_data(db, schema_info)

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

        if errors:
            results.append({
                "row": row_number,
                "email": email,
                "status": "rejected",
                "message": errors,
            })
            continue

        existing_user = existing_users.get(email)
        pass1_valid.append({
            "row": row_number,
            "email": email,
            "action": "update" if existing_user else "create",
            "is_active": existing_user["is_active"] if existing_user else True,
            "data": resolved_data,
        })

    final_valid, pass2_rejections = resolve_and_validate_managers(
        db, pass1_valid, existing_users, refs, schema_info
    )

    for cand in pass1_valid:
        if cand["email"] in pass2_rejections:
            results.append({
                "row": cand["row"],
                "email": cand["email"],
                "status": "rejected",
                "message": pass2_rejections[cand["email"]],
            })

    inserted_emails = set()
    updated_emails = set()
    db_rejections = {}

    if final_valid:
        inserted_emails, updated_emails, db_rejections = persist_employees(
            db, final_valid, existing_users, has_base_code_col, schema_info
        )

    for cand in final_valid:
        email = cand["email"]
        if email in inserted_emails:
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

    created_count = sum(1 for item in results if item["status"] == "created")
    updated_count = sum(1 for item in results if item["status"] == "updated")
    rejected_count = sum(1 for item in results if item["status"] == "rejected")

    return {
        "total_records": len(results),
        "created": created_count,
        "updated": updated_count,
        "successful": created_count + updated_count,
        "rejected": rejected_count,
        "records": results,
    }
