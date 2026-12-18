import logging
import uuid
from pathlib import Path

from fastapi import APIRouter, Depends, File, HTTPException, Request, UploadFile
from sqlalchemy.orm import Session

from app.core.auth import require_import_access
from app.database.database import get_db
from app.services.team_import_service import get_import_job, process_employee_file


router = APIRouter(
    prefix="/api/v1/imports",
    tags=["Team Import"],
)

logger = logging.getLogger(__name__)


def _extract_client_ip(request: Request) -> str | None:
    """Extract the client IP that Render's proxy added to X-Forwarded-For, or the peer address."""
    forwarded = request.headers.get("X-Forwarded-For")
    if forwarded:
        # The proxy appends the real client last; earlier entries come from the caller and can be faked.
        ip = forwarded.rsplit(",", 1)[-1].strip()
    elif request.client:
        ip = request.client.host
    else:
        return None
    return ip[:45] if ip else None


@router.post("/team-sheet", status_code=201)
def upload_team_file(
    request: Request,
    file: UploadFile = File(...),
    current_user: dict = Depends(require_import_access),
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

    request_id = (
        (request.headers.get("X-Request-ID") or "").strip()[:100]
        or str(uuid.uuid4())
    )
    ip_address = _extract_client_ip(request)

    try:
        return process_employee_file(
            file,
            db,
            actor_id=current_user["id"],
            request_id=request_id,
            ip_address=ip_address,
        )

    except ValueError as error:
        raise HTTPException(
            status_code=400,
            detail=str(error),
        )

    except Exception as error:
        db.rollback()
        logger.error("Team import failed (%s)", type(error).__name__)

        raise HTTPException(
            status_code=500,
            detail="Something went wrong while importing employees.",
        )

    finally:
        file.file.close()


@router.get("/{import_id}")
def fetch_import_job(
    import_id: str,
    current_user: dict = Depends(require_import_access),
    db: Session = Depends(get_db),
):
    """Fetch the summary and rejected rows of a previously uploaded team sheet import."""
    job = get_import_job(db, import_id)
    if not job:
        raise HTTPException(
            status_code=404,
            detail="Import job not found.",
        )

    return job
