"""Unit tests for the schedule controller layer."""

import io
import uuid
import pytest
from openpyxl import Workbook
from fastapi import HTTPException
from src.user.models import User as UserModel, UserRole
from src.schedule.models import ScheduleDraft, ScheduleGenerationJob
from src.schedule import repository as schedule_repository
from src.schedule.controllers import (
    get_schedule_draft_controller,
    get_schedule_draft_for_department_month_controller,
    generate_schedule_from_excel_controller,
    export_schedule_draft_controller,
)


def _create_test_workbook_bytes(doctor_rows: list[dict]) -> bytes:
    """Helper to generate an in-memory .xlsx file with a Doctors sheet."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Doctors"
    if doctor_rows:
        headers = list(doctor_rows[0].keys())
        if "Trainee" not in headers:
            headers.append("Trainee")
        ws.append(headers)
        for row in doctor_rows:
            ws.append([row.get(h) for h in headers])
    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()


def test_get_schedule_draft_controller_success(session, department_factory):
    """Verify controller fetches an existing draft via repository."""
    dept = department_factory()
    draft = ScheduleDraft(
        department_id=dept.id,
        target_month="2026-11",
        source_filename="test.xlsx",
        total_duties=5,
        solver_status="OPTIMAL",
        assignments=[],
    )
    saved = schedule_repository.create_schedule_draft(session, draft)

    result = get_schedule_draft_controller(draft_id=saved.id, session=session)
    assert result.id == saved.id
    assert result.department_id == dept.id


def test_get_schedule_draft_controller_not_found_raises_404(session):
    """Verify controller raises HTTPException(404) when draft is not found."""
    fake_id = uuid.uuid4()
    with pytest.raises(HTTPException) as exc_info:
        get_schedule_draft_controller(draft_id=fake_id, session=session)

    assert exc_info.value.status_code == 404

    assert "not found" in exc_info.value.detail.lower()


def test_get_schedule_draft_for_department_month_controller_success(session, department_factory):
    """Verify controller fetches active draft for department and month."""
    dept = department_factory()
    draft = ScheduleDraft(
        department_id=dept.id,
        target_month="2026-11",
        source_filename="test.xlsx",
        total_duties=5,
        solver_status="OPTIMAL",
        assignments=[],
    )
    saved = schedule_repository.create_schedule_draft(session, draft)

    result = get_schedule_draft_for_department_month_controller(
        department_id=dept.id,
        target_month="2026-11",
        session=session,
    )
    assert result.id == saved.id


def test_get_schedule_draft_for_department_month_not_found_raises_404(session):
    """Verify controller raises 404 when no draft exists for department and month."""
    fake_id = uuid.uuid4()
    with pytest.raises(HTTPException) as exc_info:
        get_schedule_draft_for_department_month_controller(
            department_id=fake_id,
            target_month="2026-11",
            session=session,
        )

    assert exc_info.value.status_code == 404



def test_generate_schedule_controller_translates_value_error_to_400(session):
    """Verify controller translates service ValueError into HTTPException(400)."""
    fake_id = uuid.uuid4()
    file_bytes = _create_test_workbook_bytes([{"Name": "Dr. House", "Email": "house@hospital.org", "Position": "ER"}])

    with pytest.raises(HTTPException) as exc_info:
        generate_schedule_from_excel_controller(
            session=session,
            file_bytes=file_bytes,
            department_id=fake_id,
            target_month="2026-11",
            source_filename="roster.xlsx",
        )

    assert exc_info.value.status_code == 400
    assert "Department not found" in exc_info.value.detail


def test_generate_schedule_controller_success(session, department_factory):
    """Verify controller successfully generates and returns a draft."""
    dept = department_factory()
    doctor_rows = [
        {"Name": "Dr. Gregory House", "Email": "house@hospital.org", "Position": "ER", "Team": "Alpha"},
        {"Name": "Dr. Allison Cameron", "Email": "cameron@hospital.org", "Position": "ER", "Team": "Alpha"},
        {"Name": "Dr. Eric Foreman", "Email": "foreman@hospital.org", "Position": "ER", "Team": "Alpha"},
        {"Name": "Dr. Robert Chase", "Email": "chase@hospital.org", "Position": "ER", "Team": "Beta"},
        {"Name": "Dr. James Wilson", "Email": "wilson@hospital.org", "Position": "ER", "Team": "Beta"},
        {"Name": "Dr. Lisa Cuddy", "Email": "cuddy@hospital.org", "Position": "ER", "Team": "Beta"},
    ]
    file_bytes = _create_test_workbook_bytes(doctor_rows)

    result = generate_schedule_from_excel_controller(
        session=session,
        file_bytes=file_bytes,
        department_id=dept.id,
        target_month="2026-11",
        source_filename="november_roster.xlsx",
    )

    assert result.id is not None
    assert result.department_id == dept.id
    assert result.target_month == "2026-11"
    assert result.source_filename == "november_roster.xlsx"
    assert result.mode == "excel"
    assert result.status in ("pending", "running", "succeeded")


def test_generate_schedule_controller_rejects_non_excel_filename(session, department_factory):
    """Verify controller rejects filenames not ending with .xlsx."""
    dept = department_factory()
    with pytest.raises(HTTPException) as exc_info:
        generate_schedule_from_excel_controller(
            session=session,
            file_bytes=b"fake-bytes",
            target_month="2026-11",
            department_id=dept.id,
            filename="data.csv",
        )

    assert exc_info.value.status_code == 400
    assert "Only .xlsx files are supported" in exc_info.value.detail


def test_generate_schedule_controller_rejects_cross_department_access(
    session,
    department_factory,
    user_factory,
):
    """Verify controller rejects generating schedule for a foreign department."""
    dept_a = department_factory()
    dept_b = department_factory()
    admin_a = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept_a.id)

    with pytest.raises(HTTPException) as exc_info:
        generate_schedule_from_excel_controller(
            session=session,
            file_bytes=b"fake-bytes",
            target_month="2026-11",
            department_id=dept_b.id,
            current_user=admin_a,
            filename="roster.xlsx",
        )

    assert exc_info.value.status_code == 403
    assert "Cannot access schedules for another department" in exc_info.value.detail


def test_get_schedule_draft_controller_rejects_cross_department_access(
    session,
    department_factory,
    user_factory,
):
    """Verify controller rejects fetching schedule draft for a foreign department."""
    dept_a = department_factory()
    dept_b = department_factory()
    viewer_a = user_factory(role=UserRole.VIEWER, department_id=dept_a.id)

    with pytest.raises(HTTPException) as exc_info:
        get_schedule_draft_for_department_month_controller(
            session=session,
            target_month="2026-11",
            department_id=dept_b.id,
            current_user=viewer_a,
        )

    assert exc_info.value.status_code == 403
    assert "Cannot access schedules for another department" in exc_info.value.detail


def test_controller_rejects_user_with_missing_department_scope(session):
    """Verify controller rejects non-super admin users without a department_id."""
    admin_no_dept = UserModel(
        id=uuid.uuid4(),
        email="nodept@test.com",
        full_name="No Dept User",
        role=UserRole.DEPARTMENT_ADMIN,
        department_id=None,
    )

    with pytest.raises(HTTPException) as exc_info:
        get_schedule_draft_for_department_month_controller(
            session=session,
            target_month="2026-11",
            current_user=admin_no_dept,
        )

    assert exc_info.value.status_code == 403
    assert "Invalid account scope" in exc_info.value.detail


def test_controller_super_admin_requires_department_id(
    session,
    user_factory,
):
    """Verify Super Admin must provide an explicit department_id."""
    super_admin = user_factory(role=UserRole.SUPER_ADMIN, department_id=None)

    with pytest.raises(HTTPException) as exc_info:
        get_schedule_draft_for_department_month_controller(
            session=session,
            target_month="2026-11",
            current_user=super_admin,
            department_id=None,
        )

    assert exc_info.value.status_code == 400
    assert "Department ID is required for Super Admin" in exc_info.value.detail


def test_export_schedule_draft_controller_success(session, department_factory):
    """Verify controller loads draft and exports Excel bytes with filename."""
    dept = department_factory()
    draft = ScheduleDraft(
        department_id=dept.id,
        target_month="2026-11",
        source_filename="november_roster.xlsx",
        total_duties=0,
        solver_status="OPTIMAL",
        assignments=[],
    )
    saved = schedule_repository.create_schedule_draft(session, draft)

    file_bytes, filename = export_schedule_draft_controller(
        session=session,
        draft_id=saved.id,
        department_id=dept.id,
    )

    assert isinstance(file_bytes, bytes)
    assert len(file_bytes) > 0
    assert filename == "schedule_2026-11.xlsx"


def test_export_schedule_draft_controller_not_found_raises_404(session):
    """Verify controller raises 404 when draft_id does not exist."""
    fake_id = uuid.uuid4()
    with pytest.raises(HTTPException) as exc_info:
        export_schedule_draft_controller(
            session=session,
            draft_id=fake_id,
        )

    assert exc_info.value.status_code == 404

    assert "not found" in exc_info.value.detail.lower()


def test_export_schedule_draft_controller_rejects_cross_department_access(
    session,
    department_factory,
    user_factory,
):
    """Verify controller rejects export when user belongs to a different department."""
    dept_a = department_factory()
    dept_b = department_factory()
    viewer_a = user_factory(role=UserRole.VIEWER, department_id=dept_a.id)

    draft_b = ScheduleDraft(
        department_id=dept_b.id,
        target_month="2026-11",
        source_filename="test.xlsx",
        total_duties=0,
        solver_status="OPTIMAL",
        assignments=[],
    )
    saved_b = schedule_repository.create_schedule_draft(session, draft_b)

    with pytest.raises(HTTPException) as exc_info:
        export_schedule_draft_controller(
            session=session,
            draft_id=saved_b.id,
            current_user=viewer_a,
        )

    assert exc_info.value.status_code == 403
    assert "Cannot access schedules for another department" in exc_info.value.detail


def test_list_schedules_for_department_repository_sorting_and_filtering(session, department_factory):
    """Verify repository lists non-deleted drafts sorted newest target_month first."""
    dept_a = department_factory()
    dept_b = department_factory()

    draft_oct = ScheduleDraft(
        department_id=dept_a.id,
        target_month="2026-10",
        source_filename="oct.xlsx",
        status="published",
    )
    draft_nov = ScheduleDraft(
        department_id=dept_a.id,
        target_month="2026-11",
        source_filename="nov.xlsx",
        status="draft",
    )
    draft_deleted = ScheduleDraft(
        department_id=dept_a.id,
        target_month="2026-12",
        source_filename="dec.xlsx",
        is_deleted=True,
    )
    draft_other_dept = ScheduleDraft(
        department_id=dept_b.id,
        target_month="2026-11",
        source_filename="dept_b.xlsx",
    )

    for d in [draft_oct, draft_nov, draft_deleted, draft_other_dept]:
        schedule_repository.create_schedule_draft(session, d)

    results = schedule_repository.list_schedules_for_department(session, dept_a.id)

    assert len(results) == 2
    assert results[0].target_month == "2026-11"
    assert results[1].target_month == "2026-10"


def test_list_schedules_controller_rejects_cross_department_access(session, department_factory, user_factory):
    """Verify controller enforces department boundary."""
    from src.schedule.controllers import list_schedules_controller

    dept_a = department_factory()
    dept_b = department_factory()
    user_a = user_factory(role=UserRole.VIEWER, department_id=dept_a.id)

    with pytest.raises(HTTPException) as exc_info:
        list_schedules_controller(
            session=session,
            department_id=dept_b.id,
            current_user=user_a,
        )
    assert exc_info.value.status_code == 403


def test_get_target_month_controller_rejects_cross_department_access(
    session,
    department_factory,
    user_factory,
):
    """Verify controller enforces department boundary."""
    from src.schedule.controllers import get_target_month_controller

    dept_a = department_factory()
    dept_b = department_factory()
    user_a = user_factory(role=UserRole.VIEWER, department_id=dept_a.id)

    with pytest.raises(HTTPException) as exc_info:
        get_target_month_controller(
            session=session,
            department_id=dept_b.id,
            current_user=user_a,
        )
    assert exc_info.value.status_code == 403






def test_generate_schedule_from_roster_controller_success(
    monkeypatch, session, department_factory, user_factory
):
    """Verify controller resolves department, delegates to enqueue service, and returns job."""
    from src.schedule.controllers import generate_schedule_from_roster_controller

    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)

    fake_job = ScheduleGenerationJob(
        department_id=dept.id,
        target_month="2026-11",
        mode="roster",
        source_filename="Current Department Roster",
        status="pending",
    )

    monkeypatch.setattr(
        "src.schedule.service.enqueue_schedule_generation_from_roster",
        lambda **kwargs: fake_job,
    )

    result = generate_schedule_from_roster_controller(
        session=session,
        target_month="2026-11",
        department_id=dept.id,
        current_user=admin,
    )

    assert result.id == fake_job.id
    assert result.department_id == dept.id
    assert result.mode == "roster"
    assert result.status == "pending"


def test_generate_schedule_from_roster_controller_translates_value_error_to_400(
    monkeypatch, session, department_factory, user_factory
):
    """Verify controller translates service ValueError into HTTPException(400)."""
    from src.schedule.controllers import generate_schedule_from_roster_controller

    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)

    def _mock_service_failure(**kwargs):
        raise ValueError("Position 'ICU' has no eligible doctors assigned.")

    monkeypatch.setattr(
        "src.schedule.service.enqueue_schedule_generation_from_roster",
        _mock_service_failure,
    )

    with pytest.raises(HTTPException) as exc_info:
        generate_schedule_from_roster_controller(
            session=session,
            target_month="2026-11",
            department_id=dept.id,
            current_user=admin,
        )

    assert exc_info.value.status_code == 400
    assert "Position 'ICU' has no eligible doctors assigned." in exc_info.value.detail


def test_generate_schedule_from_roster_controller_rejects_cross_department_access(
    session, department_factory, user_factory
):
    """Verify controller enforces department boundary for Department Admin."""
    from src.schedule.controllers import generate_schedule_from_roster_controller

    dept_a = department_factory()
    dept_b = department_factory()
    admin_a = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept_a.id)

    with pytest.raises(HTTPException) as exc_info:
        generate_schedule_from_roster_controller(
            session=session,
            target_month="2026-11",
            department_id=dept_b.id,
            current_user=admin_a,
        )

    assert exc_info.value.status_code == 403
    assert "Cannot access schedules for another department" in exc_info.value.detail


def test_generate_schedule_from_roster_controller_super_admin_requires_department_id(
    session, user_factory
):
    """Verify Super Admin cannot generate without providing a department_id."""
    from src.schedule.controllers import generate_schedule_from_roster_controller

    super_admin = user_factory(role=UserRole.SUPER_ADMIN, department_id=None)

    with pytest.raises(HTTPException) as exc_info:
        generate_schedule_from_roster_controller(
            session=session,
            target_month="2026-11",
            department_id=None,
            current_user=super_admin,
        )

    assert exc_info.value.status_code == 400
    assert "Department ID is required for Super Admin" in exc_info.value.detail


def test_list_schedules_for_department_published_only_excludes_drafts(
    session,
    department_factory,
):
    """Verify repository published_only=True returns only status='published' rows."""
    dept = department_factory()
    published = schedule_repository.create_schedule_draft(
        session,
        ScheduleDraft(
            department_id=dept.id,
            target_month="2026-10",
            source_filename="oct.xlsx",
            status="published",
        ),
    )
    schedule_repository.create_schedule_draft(
        session,
        ScheduleDraft(
            department_id=dept.id,
            target_month="2026-11",
            source_filename="nov.xlsx",
            status="draft",
        ),
    )

    results = schedule_repository.list_schedules_for_department(
        session,
        dept.id,
        published_only=True,
    )

    assert [item.id for item in results] == [published.id]


@pytest.mark.parametrize("role", [UserRole.DOCTOR, UserRole.VIEWER])
def test_list_schedules_controller_hides_drafts_from_non_admins(
    session,
    department_factory,
    doctor_factory,
    user_factory,
    role,
):
    """Verify controller returns only published schedules for DOCTOR and VIEWER."""
    from src.schedule.controllers import list_schedules_controller

    dept = department_factory()
    doc_id = doctor_factory(department_id=dept.id).id if role == UserRole.DOCTOR else None
    user = user_factory(role=role, department_id=dept.id, doctor_id=doc_id)

    published = schedule_repository.create_schedule_draft(
        session,
        ScheduleDraft(
            department_id=dept.id,
            target_month="2026-10",
            source_filename="oct.xlsx",
            status="published",
        ),
    )
    schedule_repository.create_schedule_draft(
        session,
        ScheduleDraft(
            department_id=dept.id,
            target_month="2026-11",
            source_filename="nov.xlsx",
            status="draft",
        ),
    )

    results = list_schedules_controller(
        session=session,
        department_id=dept.id,
        current_user=user,
    )

    assert [item.id for item in results] == [published.id]


@pytest.mark.parametrize("role", [UserRole.DOCTOR, UserRole.VIEWER])
def test_export_schedule_draft_controller_blocks_unpublished_for_non_admins(
    session,
    department_factory,
    doctor_factory,
    user_factory,
    role,
):
    """Verify controller raises 404 when DOCTOR or VIEWER tries to export an unpublished draft."""
    dept = department_factory()
    doc_id = doctor_factory(department_id=dept.id).id if role == UserRole.DOCTOR else None
    user = user_factory(role=role, department_id=dept.id, doctor_id=doc_id)

    unpublished = schedule_repository.create_schedule_draft(
        session,
        ScheduleDraft(
            department_id=dept.id,
            target_month="2026-11",
            source_filename="nov.xlsx",
            total_duties=0,
            solver_status="OPTIMAL",
            status="draft",
            assignments=[],
        ),
    )

    with pytest.raises(HTTPException) as exc_info:
        export_schedule_draft_controller(
            session=session,
            draft_id=unpublished.id,
            current_user=user,
        )

    assert exc_info.value.status_code == 404


def test_get_schedule_generation_job_controller_returns_job_with_draft(
    session, department_factory, user_factory
):
    """Verify job controller returns embedded draft when job succeeded and enforces tenant scope."""
    from src.schedule.controllers import get_schedule_generation_job_controller

    dept = department_factory()
    other_dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    other_admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=other_dept.id)

    draft = schedule_repository.create_schedule_draft(
        session,
        ScheduleDraft(
            department_id=dept.id,
            target_month="2026-11",
            source_filename="Current Department Roster",
            total_duties=5,
            solver_status="OPTIMAL",
            assignments=[],
        ),
    )
    job = schedule_repository.create_generation_job(
        session,
        ScheduleGenerationJob(
            department_id=dept.id,
            target_month="2026-11",
            mode="roster",
            source_filename="Current Department Roster",
            status="succeeded",
            draft_id=draft.id,
        ),
    )

    res = get_schedule_generation_job_controller(
        session=session, job_id=job.id, current_user=admin
    )
    assert res.id == job.id
    assert res.status == "succeeded"
    assert res.draft is not None
    assert res.draft.id == draft.id

    with pytest.raises(HTTPException) as exc_info:
        get_schedule_generation_job_controller(
            session=session, job_id=job.id, current_user=other_admin
        )
    assert exc_info.value.status_code == 403

    with pytest.raises(HTTPException) as not_found_exc:
        get_schedule_generation_job_controller(
            session=session, job_id=uuid.uuid4(), current_user=admin
        )
    assert not_found_exc.value.status_code == 404


def test_get_active_generation_job_controller(
    session, department_factory, user_factory
):
    """Verify active job controller returns active job or None and enforces department access."""
    from src.schedule.controllers import get_active_generation_job_controller

    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)

    assert get_active_generation_job_controller(
        session=session, target_month="2026-11", department_id=dept.id, current_user=admin
    ) is None

    job = schedule_repository.create_generation_job(
        session,
        ScheduleGenerationJob(
            department_id=dept.id,
            target_month="2026-11",
            mode="roster",
            source_filename="Current Department Roster",
            status="running",
        ),
    )

    active = get_active_generation_job_controller(
        session=session, target_month="2026-11", department_id=dept.id, current_user=admin
    )
    assert active is not None
    assert active.id == job.id


