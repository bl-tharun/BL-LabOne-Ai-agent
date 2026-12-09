
import re
import uuid
from collections import Counter

import pandas as pd
from sqlalchemy import bindparam, text
from sqlalchemy.exc import IntegrityError


# Columns expected in the uploaded Excel or CSV file
REQUIRED_COLUMNS = [
    "email",
    "full_name",
    "designation",
    "location",
    "qualification",
    "branch",
    "total_exp_months",
    "joined_on",
]


def clean_value(value):
    """Convert empty cells to None and remove extra spaces."""
    if pd.isna(value):
        return None

    if isinstance(value, str):
        value = value.strip()
        return value if value else None

    return value


def read_employee_file(upload_file):
    """Read the first sheet of Excel or the contents of a CSV file."""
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

    # Ignore additional columns and keep only the required ones.
    df = df.iloc[1:].copy()
    df.columns = headers
    df = df[REQUIRED_COLUMNS]

    return df


def get_existing_emails(db, emails):
    """Find uploaded email addresses that already exist in app_user."""
    existing_emails = set()

    if not emails:
        return existing_emails

    # Query in batches to avoid very large IN clauses.
    email_list = list(emails)

    query = text("""
        SELECT LOWER(TRIM(email)) AS email
        FROM app_user
        WHERE LOWER(TRIM(email)) IN :emails
    """).bindparams(bindparam("emails", expanding=True))

    for start in range(0, len(email_list), 500):
        batch = email_list[start:start + 500]

        rows = db.execute(query, {"emails": batch}).fetchall()

        existing_emails.update(row.email for row in rows)

    return existing_emails


def get_reference_data(db):
    """Load designation, location and CoE lab references from the database."""

    designation_rows = db.execute(text("""
        SELECT code, name
        FROM designation
    """)).mappings().all()

    location_rows = db.execute(text("""
        SELECT id, code, name
        FROM location
    """)).mappings().all()

    coe_lab_rows = db.execute(text("""
        SELECT id, code, name, location_id
        FROM coe_lab
    """)).mappings().all()

    designations = {
        str(row["name"]).strip().lower(): row["code"]
        for row in designation_rows
    }

    locations = {
        str(row["name"]).strip().lower(): {
            "id": row["id"],
            "code": row["code"],
        }
        for row in location_rows
    }

    # A location can have more than one CoE lab.
    coe_labs_by_location = {}

    for row in coe_lab_rows:
        coe_labs_by_location.setdefault(row["location_id"], []).append({
            "id": row["id"],
            "code": row["code"],
            "name": row["name"],
        })

    return designations, locations, coe_labs_by_location


def validate_employee(
    employee,
    designations,
    locations,
    coe_labs_by_location,
):
    """Validate one employee row and resolve its database references."""
    errors = []

    # Check mandatory values.
    for column in REQUIRED_COLUMNS:
        if employee.get(column) is None:
            errors.append(f"{column} is required")

    if errors:
        return errors, None

    email = str(employee["email"]).strip().lower()

    # Basic email format validation.
    if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email):
        errors.append("Invalid email format")

    # Match designation using its name.
    designation_name = str(employee["designation"]).strip().lower()
    designation_code = designations.get(designation_name)

    if not designation_code:
        errors.append(f"Unknown designation: {employee['designation']}")

    # Match location using its name.
    location_name = str(employee["location"]).strip().lower()
    location = locations.get(location_name)

    if not location:
        errors.append(f"Unknown location: {employee['location']}")
        return errors, None

    # Find the CoE lab linked to this location.
    coe_labs = coe_labs_by_location.get(location["id"], [])

    if not coe_labs:
        errors.append(
            f"No CoE lab is mapped to location: {employee['location']}"
        )
        return errors, None

    if len(coe_labs) > 1:
        errors.append(
            f"Multiple CoE labs are mapped to location: {employee['location']}. "
            "A selection rule is required."
        )
        return errors, None

    coe_lab = coe_labs[0]

    # Validate total experience as a non-negative whole number.
    try:
        experience = float(employee["total_exp_months"])

        if not experience.is_integer() or experience < 0:
            raise ValueError

        total_exp_months = int(experience)

    except (TypeError, ValueError):
        errors.append("total_exp_months must be a non-negative whole number")
        total_exp_months = None

    # Validate and convert the joining date.
    try:
        joined_on = pd.to_datetime(
            employee["joined_on"],
            errors="raise",
        ).date()

    except (TypeError, ValueError):
        errors.append("joined_on must be a valid date")
        joined_on = None

    if errors:
        return errors, None

    resolved_data = {
        "email": email,
        "full_name": str(employee["full_name"]).strip(),
        "designation_code": designation_code,
        "location_id": location["id"],
        "coe_lab_id": coe_lab["id"],

        # Assumption: app_user.base_code comes from coe_lab.code.
        "base_code": coe_lab["code"],

        "qualification": str(employee["qualification"]).strip(),
        "branch": str(employee["branch"]).strip(),
        "total_exp_months": total_exp_months,
        "joined_on": joined_on,
    }

    return [], resolved_data


def insert_employees(db, valid_records):
    """Insert valid employees in one batch, then retry individually if needed."""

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

    # Generate a UUID for every new employee.
    for record in valid_records:
        record["id"] = str(uuid.uuid4())

    try:
        # Fast path: insert all valid employees together.
        db.execute(insert_query, valid_records)
        db.commit()

        return (
            {record["email"] for record in valid_records},
            {},
        )

    except IntegrityError:
        # If a database constraint rejects the batch, retry each row
        # separately so that successful rows can still be inserted.
        db.rollback()

    successful_emails = set()
    rejected_emails = {}

    for record in valid_records:
        try:
            with db.begin_nested():
                db.execute(insert_query, record)

            successful_emails.add(record["email"])

        except IntegrityError:
            rejected_emails[record["email"]] = (
                "Database constraint rejected this record."
            )

    db.commit()

    return successful_emails, rejected_emails


def process_employee_file(upload_file, db):
    """Validate the uploaded file, check references and insert employees."""

    df = read_employee_file(upload_file)

    # Convert rows to normal Python values.
    employees = []

    for row_number, row in enumerate(
        df.to_dict(orient="records"),
        start=2,
    ):
        employee = {
            column: clean_value(row.get(column))
            for column in REQUIRED_COLUMNS
        }

        # Ignore completely empty rows.
        if all(value is None for value in employee.values()):
            continue

        employees.append({
            "row_number": row_number,
            "employee": employee,
        })

    if not employees:
        raise ValueError("The uploaded file does not contain employee records.")

    # Find duplicate emails inside the uploaded file.
    email_counts = Counter(
        str(item["employee"]["email"]).strip().lower()
        for item in employees
        if item["employee"]["email"] is not None
    )

    duplicate_upload_emails = {
        email for email, count in email_counts.items() if count > 1
    }

    # Check which emails are already present in the database.
    uploaded_emails = {
        str(item["employee"]["email"]).strip().lower()
        for item in employees
        if item["employee"]["email"] is not None
    }

    existing_emails = get_existing_emails(db, uploaded_emails)

    # Load reference tables once, not once for every employee.
    designations, locations, coe_labs_by_location = get_reference_data(db)

    valid_records = []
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

        if email and email in existing_emails:
            errors.append("Email already exists in the database")

        validation_errors, resolved_data = validate_employee(
            employee,
            designations,
            locations,
            coe_labs_by_location,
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

        valid_records.append({
            "row": row_number,
            "email": email,
            "data": resolved_data,
        })

    # Insert only rows that passed validation.
    insert_data = [item["data"] for item in valid_records]

    inserted_emails = set()
    database_rejections = {}

    if insert_data:
        inserted_emails, database_rejections = insert_employees(
            db,
            insert_data,
        )

    # Build the final result for every valid candidate.
    for item in valid_records:
        email = item["email"]

        if email in inserted_emails:
            results.append({
                "row": item["row"],
                "email": email,
                "status": "success",
                "message": "Employee imported successfully",
            })
        else:
            results.append({
                "row": item["row"],
                "email": email,
                "status": "rejected",
                "message": database_rejections.get(
                    email,
                    "Employee could not be inserted",
                ),
            })

    # Keep the original spreadsheet row order.
    results.sort(key=lambda item: item["row"])

    successful = sum(
        1 for item in results if item["status"] == "success"
    )
    rejected = len(results) - successful

    return {
        "total_records": len(results),
        "successful": successful,
        "rejected": rejected,
        "records": results,
    }
