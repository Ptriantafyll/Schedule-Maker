"""
Schedule repository module for database operations on schedule drafts.
"""

import datetime
from typing import Optional
import uuid
from sqlmodel import Session, select, not_, desc
from src.schedule.models import ScheduleDraft, ScheduleGenerationJob


def create_schedule_draft(session: Session, draft: ScheduleDraft) -> ScheduleDraft:
    """
    Persists a new ScheduleDraft into the database.
    """
    session.add(draft)
    session.commit()
    session.refresh(draft)
    return draft


def get_schedule_draft_by_id(
    session: Session,
    draft_id: uuid.UUID,
) -> Optional[ScheduleDraft]:
    """
    Retrieves an active (non-deleted) ScheduleDraft by its UUID.
    """
    draft = session.get(ScheduleDraft, draft_id)
    if draft and not draft.is_deleted:
        return draft
    return None


def get_schedule_draft_for_department_month(
    session: Session,
    department_id: uuid.UUID,
    target_month: str,
) -> Optional[ScheduleDraft]:
    """
    Retrieves the most recent active ScheduleDraft for a given department and target month.
    """
    statement = (
        select(ScheduleDraft)
        .where(
            ScheduleDraft.department_id == department_id,
            ScheduleDraft.target_month == target_month,
            not_(ScheduleDraft.is_deleted),
            ScheduleDraft.status != "one_time"
        )
        .order_by(desc(ScheduleDraft.created_at))
    )
    return session.exec(statement).first()


def soft_delete_schedule_draft(
    session: Session,
    draft_id: uuid.UUID,
) -> bool:
    """
    Soft-deletes an active ScheduleDraft by setting is_deleted=True.
    """
    draft = session.get(ScheduleDraft, draft_id)
    if draft and not draft.is_deleted:
        draft.is_deleted = True
        session.add(draft)
        session.commit()
        return True
    return False


def list_schedules_for_department(
    session: Session,
    department_id: uuid.UUID,
    published_only: bool = False,
) -> list[ScheduleDraft]:
    """
    Retrieves all active ScheduleDraft records for a department,
    ordered by target_month descending (newest month first).
    """
    statement = select(ScheduleDraft).where(
        ScheduleDraft.department_id == department_id,
        not_(ScheduleDraft.is_deleted),
        ScheduleDraft.status != "one_time"
    ).order_by(
        desc(ScheduleDraft.target_month),
        desc(ScheduleDraft.created_at)
    )

    if published_only:
        statement = statement.where(ScheduleDraft.status == "published")

    return list(session.exec(statement).all())


def update_schedule_draft_status(
    session: Session,
    draft: ScheduleDraft,
    status: str,
    commit: bool = True,
) -> ScheduleDraft:
    """
    Updates the status and updated_at timestamp of a ScheduleDraft.
    If commit=True, commits and refreshes; otherwise flushes.
    """
    draft.status = status
    draft.updated_at = datetime.datetime.now(datetime.timezone.utc)
    session.add(draft)
    if commit:
        session.commit()
        session.refresh(draft)
    else:
        session.flush()
    return draft


def create_generation_job(
    session: Session,
    job: ScheduleGenerationJob,
) -> ScheduleGenerationJob:
    """Persists a new ScheduleGenerationJob record."""
    session.add(job)
    session.commit()
    session.refresh(job)
    return job


def get_generation_job_by_id(
    session: Session,
    job_id: uuid.UUID,
) -> Optional[ScheduleGenerationJob]:
    """Retrieves an active (non-deleted) ScheduleGenerationJob by UUID."""
    job = session.get(ScheduleGenerationJob, job_id)
    if job and not job.is_deleted:
        return job
    return None


def get_active_generation_job_for_department_month(
    session: Session,
    department_id: uuid.UUID,
    target_month: str,
) -> Optional[ScheduleGenerationJob]:
    """Returns the active pending/running generation job for a department and month, if any."""
    statement = (
        select(ScheduleGenerationJob)
        .where(
            ScheduleGenerationJob.department_id == department_id,
            ScheduleGenerationJob.target_month == target_month,
            ScheduleGenerationJob.status.in_(["pending", "running"]),
            not_(ScheduleGenerationJob.is_deleted),
        )
        .order_by(desc(ScheduleGenerationJob.created_at))
    )
    return session.exec(statement).first()


def update_generation_job(
    session: Session,
    job: ScheduleGenerationJob,
) -> ScheduleGenerationJob:
    """Commits updates to a ScheduleGenerationJob record."""
    job.updated_at = datetime.datetime.now(datetime.timezone.utc)
    session.add(job)
    session.commit()
    session.refresh(job)
    return job


def fail_stale_generation_jobs(session: Session) -> int:
    """Marks any pending or running generation jobs as failed (e.g., after server restart)."""
    statement = select(ScheduleGenerationJob).where(
        ScheduleGenerationJob.status.in_(["pending", "running"]),
        not_(ScheduleGenerationJob.is_deleted),
    )
    stale_jobs = list(session.exec(statement).all())
    if not stale_jobs:
        return 0

    now = datetime.datetime.now(datetime.timezone.utc)
    for job in stale_jobs:
        job.status = "failed"
        job.error_message = "Server restarted while schedule generation was in progress."
        job.completed_at = now
        job.updated_at = now
        session.add(job)
    session.commit()
    return len(stale_jobs)
