import json
import os
import urllib.error
import urllib.request

from fastapi import HTTPException, Security
from fastapi.security import HTTPAuthorizationCredentials, HTTPBearer


CEO_CODE = "CEO"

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


def require_import_access(
    credentials: HTTPAuthorizationCredentials | None = Security(bearer_scheme),
) -> dict:
    """Verify the caller via /api/v1/me and allow only the CEO (US-02)."""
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
    if not user_id:
        raise HTTPException(
            status_code=401,
            detail="Invalid user identity returned by authentication service.",
        )

    if str(designation_code or "").strip().upper() != CEO_CODE:
        raise HTTPException(
            status_code=403,
            detail="Only the CEO can import or view team sheets.",
        )

    return {"id": str(user_id)}
