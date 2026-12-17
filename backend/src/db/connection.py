"""
Module: connection.py
Description: This module sets up the database connection and session management for the application.
"""

import os
import logging
import sqlite3
from collections.abc import Generator
from sqlalchemy import event, inspect, text
from sqlalchemy.engine import Engine
from sqlmodel import Session, SQLModel, create_engine

logger = logging.getLogger(__name__)

# Default to local SQLite for development; swap to Postgres in production via env variables
DATABASE_URL = os.getenv("DATABASE_URL", "sqlite:///hospital_schedule.db")

# connect_args={"check_same_thread": False} is strictly required ONLY for SQLite
connect_args = {"check_same_thread": False} if DATABASE_URL.startswith(
    "sqlite") else {}


@event.listens_for(Engine, "connect")
def set_sqlite_pragma(dbapi_connection, connection_record):
    """Enable foreign key constraints for SQLite connections."""
    if isinstance(dbapi_connection, sqlite3.Connection):
        cursor = dbapi_connection.cursor()
        cursor.execute("PRAGMA foreign_keys=ON")
        cursor.close()


engine = create_engine(
    DATABASE_URL,
    echo=False,
    connect_args=connect_args,
)


def _ensure_invitation_multi_use_columns() -> None:
    """Adds max_uses and used_count columns to existing invitation tables if missing."""
    existing_cols = {
        col["name"] for col in inspect(engine).get_columns("invitation")
    }
    with engine.begin() as conn:
        if "max_uses" not in existing_cols:
            conn.execute(
                text(
                    "ALTER TABLE invitation ADD COLUMN max_uses INTEGER NOT NULL DEFAULT 1"
                )
            )
        if "used_count" not in existing_cols:
            conn.execute(
                text(
                    "ALTER TABLE invitation ADD COLUMN used_count INTEGER NOT NULL DEFAULT 0"
                )
            )

def _ensure_doctor_trainee_column() -> None:
    """Adds is_trainee to exinsting doctor table if missing."""
    existing_cols = {
        col["name"] for col in inspect(engine).get_columns("doctor")
    }

    with engine.begin() as conn:
        if "is_trainee" not in existing_cols:
            conn.execute(
                text(
                    "ALTER TABLE doctor ADD COLUMN is_trainee BOOLEAN NOT NULL DEFAULT FALSE"
                )
            )

def init_db() -> None:
    """
    Physically creates the tables in the target database if they do not exist.
    """
    from src.db.schemas import ScheduleConfig  # pylint: disable=unused-import
    from src.department.models import Department  # pylint: disable=unused-import
    from src.team.models import Team  # pylint: disable=unused-import
    from src.doctor.models import Doctor, DoctorPosition, DoctorPreAssignment, DoctorUnavailability  # pylint: disable=unused-import
    from src.shift.models import Shift, ShiftAssignment  # pylint: disable=unused-import
    from src.position.models import Position  # pylint: disable=unused-import
    from src.user.models import User  # pylint: disable=unused-import
    from src.auth.models import Invitation, RefreshSession  # pylint: disable=unused-import
    from src.schedule.models import ScheduleDraft, ScheduleGenerationJob  # pylint: disable=unused-import

    SQLModel.metadata.create_all(engine)
    _ensure_invitation_multi_use_columns()
    _ensure_doctor_trainee_column()
    logger.info("Database initialized")


def get_session() -> Generator[Session, None, None]:
    """Dependency provider for FastAPI routes to yield an isolated database session.

    Ensures that sessions are safely closed after a request finishes, preventing
    connection leaks.
    """
    with Session(engine) as session:
        yield session
