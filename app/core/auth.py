import json
import os
import urllib.error
import urllib.request

from fastapi import HTTPException, Security
from fastapi.security import HTTPAuthorizationCredentials, HTTPBearer


DEFAULT_MIN_IMPORT_RANK = os.getenv('MIN_IMPORT_RANK')

bearer_scheme = HTTPBearer(auto_error=False)


def _get_backend_base_url() -> str:
    """Read and validate the configured backend base URL."""
    base_url = (os.getenv("BACKEND_BASE_URL") or "").strip().rstrip("/")
    if not base_url:
        raise HTTPException(
            status_code=503,
            detail="Backend authentication service is not configured.",
        )
    return base_url


def get_min_import_rank() -> int:
    """Return the minimum exclusive rank required to use team sheet import."""
    raw = os.getenv("MIN_IMPORT_RANK")
    if raw is None or not raw.strip():
        return DEFAULT_MIN_IMPORT_RANK
    return int(raw.strip())


def require_import_access(
    credentials: HTTPAuthorizationCredentials | None = Security(bearer_scheme),
) -> dict:
    """Verify caller via /api/v1/me and enforce import designation permission."""
    if (
        not credentials
        or credentials.scheme.lower() != "bearer"
        or not credentials.credentials.strip()
    ):
        raise HTTPException(status_code=401, detail="Authentication required.")

    token = credentials.credentials.strip()
    backend_url = _get_backend_base_url()
    me_url = f"{backend_url}/api/v1/me"

    req = urllib.request.Request(
        me_url,
        headers={
            "Authorization": f"Bearer {token}",
            "Accept": "application/json",
        },
        method="GET",
    )

    try:
        with urllib.request.urlopen(req, timeout=10) as resp:
            payload = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        if exc.code in (401, 403):
            raise HTTPException(
                status_code=401,
                detail="Invalid or expired authentication token.",
            )
        raise HTTPException(
            status_code=503,
            detail="Backend authentication service returned an error.",
        )
    except (urllib.error.URLError, TimeoutError, OSError, ValueError):
        raise HTTPException(
            status_code=503,
            detail="Backend authentication service is unreachable.",
        )

    user_id = payload.get("id")
    designation = payload.get("designation") or {}
    designation_code = (
        designation.get("code")
        if isinstance(designation, dict)
        else payload.get("designationCode")
    )
    designation_rank = (
        designation.get("rank") if isinstance(designation, dict) else None
    )

    if not user_id:
        raise HTTPException(
            status_code=401,
            detail="Invalid user identity returned by authentication service.",
        )

    normalized_code = str(designation_code or "").strip().upper()
    parsed_rank = int(designation_rank) if designation_rank is not None else None
    min_rank = get_min_import_rank()

    if parsed_rank is None or parsed_rank <= min_rank:
        raise HTTPException(
            status_code=403,
            detail=f"Only users with rank above {min_rank} can import or view team sheets.",
        )

    raw_scope = payload.get("scope") or {}
    scope = {
        "level": raw_scope.get("level") if isinstance(raw_scope, dict) else None,
        "location_id": (
            raw_scope.get("locationId") if isinstance(raw_scope, dict) else None
        ),
        "coe_lab_id": (
            raw_scope.get("coeLabId") if isinstance(raw_scope, dict) else None
        ),
    }

    return {
        "id": str(user_id),
        "designation_code": normalized_code,
        "designation_rank": parsed_rank,
        "scope": scope,
    }


# Backward-compatible alias.
require_ceo = require_import_access
