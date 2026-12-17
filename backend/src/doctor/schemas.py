"""Pydantic request/response schemas for the `doctor` feature.

These DTOs are intentionally separate from the DB `SQLModel` types to
allow evolution of API contracts independently of the persistence schema.
They are configured with `from_attributes = True` so SQLModel/ORM instances can
be returned directly from FastAPI endpoints when convenient.
"""

from __future__ import annotations

from typing import Optional
import uuid
import datetime
from pydantic import BaseModel, ConfigDict

from sqlmodel import Field

# ─── Doctor ───────────────────────────────────────────────


class DoctorBase(BaseModel):
    """
    Shared doctor fields used by create/update/read DTOs

    Fields:
    - `name`: doctor's name
    - `department_id`: uuid of the department that the doctor belongs to
    - `team_id`: uuid of the team that the doctor belongs to (optional)
    """

    name: str
    department_id: uuid.UUID
    team_id: Optional[uuid.UUID] = None
    is_trainee: bool = False


class DoctorCreate(BaseModel):
    """
    Schema for doctor creation requests
    Use this DTO as the request body for POST /doctors.
    """
    name: str
    team_id: Optional[uuid.UUID] = None
    is_trainee: bool = False

    model_config = ConfigDict(extra="forbid")


class DoctorUpdate(BaseModel):
    """
    Schema for partial doctor updates.

    All fields are optional so the client can PATCH a subset of attributes.
    """

    name: Optional[str] = None
    team_id: Optional[uuid.UUID] = None
    is_trainee: Optional[bool] = None

    model_config = ConfigDict(extra="forbid")


class DoctorRead(DoctorBase):
    """Schema returned to admins for doctor resources.

    Extends `DoctorBase` with read-only metadata populated by the
    persistence layer (IDs, timestamps, and sync flags).
    `from_attributes = True` allows creating this model from ORM/SQLModel objects
    via `model_validate` or by returning ORM instances directly from FastAPI
    endpoints when `response_model` is set to this class.
    """

    id: uuid.UUID
    created_at: datetime.datetime
    updated_at: datetime.datetime
    is_deleted: bool = False
    sync_status: bool = False
    position_ids: list[uuid.UUID] = Field(default_factory=list)
    linked_user_id: Optional[uuid.UUID] = None
    linked_user_email: Optional[str] = None

    model_config = ConfigDict(from_attributes=True)


class DepartmentDoctorUserRead(BaseModel):
    """Summary schema for active DOCTOR accounts in a department."""

    id: uuid.UUID
    full_name: str
    email: str
    doctor_id: uuid.UUID

    model_config = ConfigDict(from_attributes=True)


class DoctorLinkUserRequest(BaseModel):
    """Request schema for linking an existing DOCTOR User account to a Doctor card."""

    user_id: uuid.UUID

    model_config = ConfigDict(extra="forbid")


class DoctorRosterRead(BaseModel):
    """
    Reduced Schema returned to department members for doctor resources.
    """

    id: uuid.UUID
    name: str
    department_id: uuid.UUID
    team_id: Optional[uuid.UUID] = None

    model_config = ConfigDict(from_attributes=True)

# ─── DoctorUnavailability ────────────────────────────────


class DoctorUnavailabilityBase(BaseModel):
    """
    Shared doctor unavailability fields used by create/update/read DTOs

    Fields:
    - `doctor_id`: doctor's id
    - `date`: date that the doctor is unavailable
    """

    doctor_id: uuid.UUID
    date: datetime.date


class DoctorUnavailabilityCreate(BaseModel):
    """
    Schema for the creation of doctor unavailabilities

    Use this DTO as the request body for POST /doctors/{id}/unavailabilities
    doctor_id comes from the path, not the body.
    """
    date: datetime.date


class DoctorUnavailabilityRead(DoctorUnavailabilityBase):
    """
    Schema returned to clients for doctor unavailability resources.
    """
    id: uuid.UUID

    created_at: datetime.datetime
    updated_at: datetime.datetime
    sync_status: bool = False
    is_deleted: bool = False

    model_config = ConfigDict(from_attributes=True)


# ─── DoctorPreAssignment ─────────────────────────────────


class DoctorPreAssignmentBase(BaseModel):
    """
    Shared doctor pre assignment fields used by create/update/read DTOs

    Fields:
    - `doctor_id`: doctor's id
    - `shift_id`: shift's id
    - `date`: date that the doctor is unavailable
    """
    doctor_id: uuid.UUID
    shift_id: uuid.UUID
    date: datetime.date


class DoctorPreAssignmentCreate(BaseModel):
    """POST /doctors/{id}/preassignments

    doctor_id comes from the path, not the body.
    """
    shift_id: uuid.UUID
    date: datetime.date


class DoctorPreAssignmentRead(DoctorPreAssignmentBase):
    """
    Schema returned to clients for doctor pre assignment resources.
    """
    id: uuid.UUID
    created_at: datetime.datetime
    updated_at: datetime.datetime
    is_deleted: bool = False
    sync_status: bool = False

    model_config = ConfigDict(from_attributes=True)


# ─── DoctorPosition ──────────────────────────────────────


class DoctorPositionBase(BaseModel):
    """
    Shared doctor pre assignment fields used by create/update/read DTOs

    Fields:
    - `doctor_id`: doctor's id
    - `position_id`: position's id
    """
    doctor_id: uuid.UUID
    position_id: uuid.UUID


class DoctorPositionCreate(BaseModel):
    """POST /doctors/{id}/positions

    doctor_id comes from the path, not the body.
    """
    position_id: uuid.UUID


class DoctorPositionRead(DoctorPositionBase):
    """
    Schema returned to clients for doctor position resources.
    """
    id: uuid.UUID
    created_at: datetime.datetime
    updated_at: datetime.datetime
    is_deleted: bool = False
    sync_status: bool = False

    model_config = ConfigDict(from_attributes=True)
