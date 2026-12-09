import logging
from pathlib import Path

from fastapi import APIRouter, Depends, File, HTTPException, UploadFile
from sqlalchemy.orm import Session

from app.database.database import get_db
from app.services.team_import_service import process_employee_file


router = APIRouter(
    prefix="/team-import",
    tags=["Team Import"],
)

logger = logging.getLogger(__name__)


@router.post("/upload")
def upload_team_file(
    file: UploadFile = File(...),
    db: Session = Depends(get_db),
):
    """Upload an Excel or CSV file and import or update employee records."""

    if not file.filename:
        raise HTTPException(
            status_code=400,
            detail="Please select a file.",
        )

    file_extension = Path(file.filename).suffix.lower()

    if file_extension not in {".csv", ".xlsx"}:
        raise HTTPException(
            status_code=400,
            detail="Only CSV and XLSX files are supported.",
        )

    try:
        return process_employee_file(file, db)

    except ValueError as error:
        raise HTTPException(
            status_code=400,
            detail=str(error),
        )

    except Exception:
        db.rollback()
        logger.exception("Team import failed")

        raise HTTPException(
            status_code=500,
            detail="Something went wrong while importing employees.",
        )

    finally:
        file.file.close()
