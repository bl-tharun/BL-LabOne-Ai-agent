import os
from pathlib import Path

from dotenv import load_dotenv
from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware

from app.core.exceptions import register_exception_handlers
from app.routes.team_import import router as team_import_router

load_dotenv(Path(__file__).resolve().parents[1] / ".env")


def _parse_cors_origins() -> list[str]:
    """Read comma-separated allowed frontend origins from CORS_ORIGINS."""
    raw = os.getenv("CORS_ORIGINS") or os.getenv("FRONTEND_ORIGIN") or ""
    return [origin.strip().rstrip("/") for origin in raw.split(",") if origin.strip()]


app = FastAPI(
    title="BL-LabOne API",
    description="Employee, Project, Task and Resource Management System",
    version="1.0.0",
)

cors_origins = _parse_cors_origins()
if cors_origins:
    app.add_middleware(
        CORSMiddleware,
        allow_origins=cors_origins,
        allow_credentials=True,
        allow_methods=["*"],
        allow_headers=["*"],
    )

register_exception_handlers(app)


@app.get("/")
def home():
    return {
        "message": "Welcome to BL-LabOne API",
        "status": "Running",
    }


app.include_router(team_import_router)
