from http import HTTPStatus

from fastapi import HTTPException, Request
from fastapi.exceptions import RequestValidationError
from fastapi.responses import JSONResponse


PROBLEM_MEDIA_TYPE = "application/problem+json"


def _status_title(status_code: int) -> str:
    """Return the standard HTTP reason phrase for a status code."""
    try:
        return HTTPStatus(status_code).phrase
    except ValueError:
        return "Error"


def problem_response(
    status_code: int,
    detail: str,
    title: str | None = None,
    problem_type: str = "about:blank",
) -> JSONResponse:
    """Build an RFC 7807 Problem Details JSON response."""
    return JSONResponse(
        status_code=status_code,
        media_type=PROBLEM_MEDIA_TYPE,
        content={
            "type": problem_type,
            "title": title or _status_title(status_code),
            "status": status_code,
            "detail": detail,
        },
    )


def register_exception_handlers(app) -> None:
    """Register Problem JSON handlers on the FastAPI application."""

    @app.exception_handler(HTTPException)
    async def http_exception_handler(_request: Request, exc: HTTPException):
        detail = exc.detail if isinstance(exc.detail, str) else str(exc.detail)
        return problem_response(status_code=exc.status_code, detail=detail)

    @app.exception_handler(RequestValidationError)
    async def validation_exception_handler(
        _request: Request, exc: RequestValidationError
    ):
        first_err = exc.errors()[0] if exc.errors() else {}
        detail = first_err.get("msg", "Request validation failed.")
        return problem_response(status_code=400, detail=detail)

    @app.exception_handler(Exception)
    async def unhandled_exception_handler(_request: Request, _exc: Exception):
        return problem_response(
            status_code=500,
            detail="An unexpected internal error occurred.",
        )
