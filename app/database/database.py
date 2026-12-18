import os
from pathlib import Path

from dotenv import load_dotenv
from sqlalchemy import create_engine
from sqlalchemy.engine import URL
from sqlalchemy.orm import sessionmaker

# Load environment variables from the project root.
BASE_DIR = Path(__file__).resolve().parents[2]
load_dotenv(BASE_DIR / ".env")

DATABASE_URL_OVERRIDE = os.getenv("DATABASE_URL")

if DATABASE_URL_OVERRIDE:
    DATABASE_URL = DATABASE_URL_OVERRIDE
    connect_args = {}
else:
    TIDB_HOST = os.getenv("TIDB_HOST")
    TIDB_PORT = os.getenv("TIDB_PORT", "4000")
    TIDB_USER = os.getenv("TIDB_USER")
    TIDB_PASSWORD = os.getenv("TIDB_PASSWORD")
    TIDB_DATABASE = os.getenv("TIDB_DATABASE")
    TIDB_SSL_CA = os.getenv("TIDB_SSL_CA")

    if not all([TIDB_HOST, TIDB_USER, TIDB_PASSWORD, TIDB_DATABASE]):
        raise ValueError("Missing TiDB connection details in .env")

    DATABASE_URL = URL.create(
        drivername="mysql+pymysql",
        username=TIDB_USER,
        password=TIDB_PASSWORD,
        host=TIDB_HOST,
        port=int(TIDB_PORT),
        database=TIDB_DATABASE,
    )

    # Configure TLS when a CA certificate is provided.
    connect_args = {}
    if TIDB_SSL_CA:
        ca_path = BASE_DIR / TIDB_SSL_CA
        if not ca_path.is_file():
            raise FileNotFoundError(f"TiDB CA certificate not found: {ca_path}")

        connect_args["ssl"] = {
            "ca": str(ca_path),
            "check_hostname": True,
        }

# Create the database engine without exposing bound parameter values in logs.
engine = create_engine(
    DATABASE_URL,
    connect_args=connect_args,
    pool_pre_ping=True,
    pool_recycle=3600,
    hide_parameters=True,
)

# Create database sessions for API requests.
SessionLocal = sessionmaker(
    bind=engine,
    autoflush=False,
    autocommit=False,
)


def get_db():
    """Provide a database session and close it after the request."""
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()
