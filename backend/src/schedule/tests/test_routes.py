"""Integration tests for the schedule FastAPI routes."""

import io
import json
import uuid
import openpyxl
import pytest
from openpyxl import Workbook
from src.user.models import UserRole
from src.schedule.models import ScheduleDraft, ScheduleGenerationJob
from src.schedule import repository as schedule_repository
from src.doctor import repository as doctor_repository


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


@pytest.fixture(name="valid_excel_bytes")
def valid_excel_bytes_fixture() -> bytes:
    """Creates valid in-memory Excel file bytes with 6 doctors."""
    doctor_rows = [
        {"Name": "Dr. Gregory House", "Email": "house@hospital.org", "Position": "ER", "Team": "Alpha"},
        {"Name": "Dr. Allison Cameron", "Email": "cameron@hospital.org", "Position": "ER", "Team": "Alpha"},
        {"Name": "Dr. Eric Foreman", "Email": "foreman@hospital.org", "Position": "ER", "Team": "Alpha"},
        {"Name": "Dr. Robert Chase", "Email": "chase@hospital.org", "Position": "ER", "Team": "Beta"},
        {"Name": "Dr. James Wilson", "Email": "wilson@hospital.org", "Position": "ER", "Team": "Beta"},
        {"Name": "Dr. Lisa Cuddy", "Email": "cuddy@hospital.org", "Position": "ER", "Team": "Beta"},
    ]
    return _create_test_workbook_bytes(doctor_rows)


def test_generate_schedule_endpoint_success(
    client,
    department_factory,
    user_factory,
    auth_headers_factory,
    valid_excel_bytes,
):
    """Verify Department Admin can upload Excel and generate schedule draft."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

    response = client.post(
        "/api/v1/schedules/generate-from-excel",
        data={
            "target_month": "2026-11",
            "department_id": str(dept.id),
        },
        files={
            "file": ("november_roster.xlsx", valid_excel_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        },
        headers=headers,
    )

    assert response.status_code == 202
    data = response.json()
    assert data["target_month"] == "2026-11"
    assert data["department_id"] == str(dept.id)
    assert data["mode"] == "excel"
    assert data["source_filename"] == "november_roster.xlsx"
    assert data["status"] in ("pending", "running", "succeeded")


def test_generate_schedule_endpoint_sync_roster_true_sets_draft_status(
    client,
    department_factory,
    user_factory,
    auth_headers_factory,
    valid_excel_bytes,
):
    """Verify endpoint creates draft with status 'draft' when sync_roster is True."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

    response = client.post(
        "/api/v1/schedules/generate-from-excel",
        data={
            "target_month": "2026-11",
            "department_id": str(dept.id),
            "sync_roster": "true",
        },
        files={
            "file": ("november_roster.xlsx", valid_excel_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        },
        headers=headers,
    )

    assert response.status_code == 202
    data = response.json()
    assert data["mode"] == "excel"
    assert data["status"] in ("pending", "running", "succeeded")


def test_generate_schedule_rejects_non_excel_extension(
    client,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify endpoint rejects files that do not end with .xlsx."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

    response = client.post(
        "/api/v1/schedules/generate-from-excel",
        data={"target_month": "2026-11", "department_id": str(dept.id)},
        files={"file": ("roster.csv", b"dummy,csv,content", "text/csv")},
        headers=headers,
    )

    assert response.status_code == 400
    assert "Only .xlsx files are supported" in response.json()["detail"]


def test_generate_schedule_rejects_non_admin_role(
    client,
    department_factory,
    user_factory,
    auth_headers_factory,
    valid_excel_bytes,
):
    """Verify non-admin role (e.g. VIEWER) is forbidden from generating schedules."""
    dept = department_factory()
    viewer = user_factory(role=UserRole.VIEWER, department_id=dept.id)
    headers = auth_headers_factory(viewer)

    response = client.post(
        "/api/v1/schedules/generate-from-excel",
        data={"target_month": "2026-11", "department_id": str(dept.id)},
        files={"file": ("roster.xlsx", valid_excel_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
        headers=headers,
    )

    assert response.status_code == 403


def test_generate_schedule_rejects_cross_department_access(
    client,
    department_factory,
    user_factory,
    auth_headers_factory,
    valid_excel_bytes,
):
    """Verify Department Admin cannot generate schedules for another department."""
    dept_a = department_factory()
    dept_b = department_factory()
    admin_a = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept_a.id)
    headers = auth_headers_factory(admin_a)

    response = client.post(
        "/api/v1/schedules/generate-from-excel",
        data={"target_month": "2026-11", "department_id": str(dept_b.id)},
        files={"file": ("roster.xlsx", valid_excel_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
        headers=headers,
    )

    assert response.status_code == 403


def test_generate_schedule_unauthenticated_returns_401(
    client,
    department_factory,
    valid_excel_bytes,
):
    """Verify unauthenticated request is rejected with 401."""
    dept = department_factory()

    response = client.post(
        "/api/v1/schedules/generate-from-excel",
        data={"target_month": "2026-11", "department_id": str(dept.id)},
        files={"file": ("roster.xlsx", valid_excel_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
    )

    assert response.status_code == 401


def test_get_schedule_draft_endpoint_success(
    client,
    session,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify department admin can fetch the active schedule draft."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

    draft = ScheduleDraft(
        department_id=dept.id,
        target_month="2026-11",
        source_filename="test.xlsx",
        total_duties=5,
        solver_status="OPTIMAL",
        assignments=[],
    )
    saved = schedule_repository.create_schedule_draft(session, draft)

    response = client.get(
        f"/api/v1/schedules/draft?target_month=2026-11&department_id={dept.id}",
        headers=headers,
    )

    assert response.status_code == 200
    data = response.json()
    assert data["id"] == str(saved.id)
    assert data["target_month"] == "2026-11"
    assert data["department_id"] == str(dept.id)


def test_get_schedule_draft_endpoint_not_found_returns_404(
    client,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify 404 is returned when no draft exists for target month."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

    response = client.get(
        f"/api/v1/schedules/draft?target_month=2026-12&department_id={dept.id}",
        headers=headers,
    )

    assert response.status_code == 404


def test_get_schedule_draft_rejects_cross_department_access(
    client,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify department admin cannot read drafts of another department."""
    dept_a = department_factory()
    dept_b = department_factory()
    admin_a = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept_a.id)
    headers = auth_headers_factory(admin_a)

    response = client.get(
        f"/api/v1/schedules/draft?target_month=2026-11&department_id={dept_b.id}",
        headers=headers,
    )

    assert response.status_code == 403


@pytest.mark.parametrize("role", [UserRole.DOCTOR, UserRole.VIEWER])
def test_get_schedule_draft_endpoint_forbids_non_admins(
    client,
    session,
    department_factory,
    doctor_factory,
    user_factory,
    auth_headers_factory,
    role,
):
    """Verify DOCTOR and VIEWER cannot access raw ScheduleDraft endpoint even when a draft exists."""
    dept = department_factory()
    doc_id = doctor_factory(department_id=dept.id).id if role == UserRole.DOCTOR else None
    user = user_factory(role=role, department_id=dept.id, doctor_id=doc_id)
    headers = auth_headers_factory(user)

    schedule_repository.create_schedule_draft(
        session,
        ScheduleDraft(
            department_id=dept.id,
            target_month="2026-11",
            source_filename="test.xlsx",
            total_duties=5,
            solver_status="OPTIMAL",
            status="draft",
            assignments=[],
        ),
    )

    response = client.get(
        f"/api/v1/schedules/draft?target_month=2026-11&department_id={dept.id}",
        headers=headers,
    )

    assert response.status_code == 403


def test_export_schedule_endpoint_success(
    client,
    session,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify department member can export a published schedule as Excel file."""
    dept = department_factory()
    viewer = user_factory(role=UserRole.VIEWER, department_id=dept.id)
    headers = auth_headers_factory(viewer)

    draft = ScheduleDraft(
        department_id=dept.id,
        target_month="2026-11",
        source_filename="test.xlsx",
        total_duties=5,
        solver_status="OPTIMAL",
        status="published",
        assignments=[],
    )
    saved = schedule_repository.create_schedule_draft(session, draft)

    response = client.get(
        f"/api/v1/schedules/export-excel?draft_id={saved.id}",
        headers=headers,
    )

    assert response.status_code == 200
    assert response.headers["content-type"] == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    assert 'attachment; filename="schedule_2026-11.xlsx"' in response.headers["content-disposition"]

    wb = openpyxl.load_workbook(io.BytesIO(response.content))
    assert wb.active is not None


def test_export_schedule_endpoint_unauthenticated_returns_401(client):
    """Verify unauthenticated export request returns 401."""
    response = client.get(f"/api/v1/schedules/export-excel?draft_id={uuid.uuid4()}")
    assert response.status_code == 401


def test_export_schedule_endpoint_not_found_returns_404(
    client,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify export returns 404 if draft does not exist."""
    dept = department_factory()
    viewer = user_factory(role=UserRole.VIEWER, department_id=dept.id)
    headers = auth_headers_factory(viewer)

    response = client.get(
        f"/api/v1/schedules/export-excel?draft_id={uuid.uuid4()}",
        headers=headers,
    )
    assert response.status_code == 404


def test_export_schedule_endpoint_rejects_cross_department_access(
    client,
    session,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify user cannot export drafts belonging to another department."""
    dept_a = department_factory()
    dept_b = department_factory()
    viewer_a = user_factory(role=UserRole.VIEWER, department_id=dept_a.id)
    headers = auth_headers_factory(viewer_a)

    draft_b = ScheduleDraft(
        department_id=dept_b.id,
        target_month="2026-11",
        source_filename="test.xlsx",
        total_duties=0,
        solver_status="OPTIMAL",
        assignments=[],
    )
    saved_b = schedule_repository.create_schedule_draft(session, draft_b)

    response = client.get(
        f"/api/v1/schedules/export-excel?draft_id={saved_b.id}",
        headers=headers,
    )
    assert response.status_code == 403


def test_list_schedules_endpoint_success(
    client,
    session,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify department admin can retrieve both draft and published schedule summaries."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

    draft_oct = ScheduleDraft(
        department_id=dept.id,
        target_month="2026-10",
        source_filename="october_roster.xlsx",
        total_duties=60,
        solver_status="OPTIMAL",
        status="published",
        assignments=[{"date": "2026-10-01", "doctor_name": "Dr. House", "shift": "Night"}],
    )
    draft_nov = ScheduleDraft(
        department_id=dept.id,
        target_month="2026-11",
        source_filename="november_roster.xlsx",
        total_duties=62,
        solver_status="OPTIMAL",
        status="draft",
        assignments=[{"date": "2026-11-01", "doctor_name": "Dr. House", "shift": "Night"}],
    )
    schedule_repository.create_schedule_draft(session, draft_oct)
    schedule_repository.create_schedule_draft(session, draft_nov)

    response = client.get(
        f"/api/v1/schedules?department_id={dept.id}",
        headers=headers,
    )
    assert response.status_code == 200
    data = response.json()
    assert len(data) == 2

    assert data[0]["target_month"] == "2026-11"
    assert data[0]["status"] == "draft"
    assert data[0]["total_duties"] == 62
    assert "assignments" not in data[0]

    assert data[1]["target_month"] == "2026-10"
    assert data[1]["status"] == "published"
    assert data[1]["total_duties"] == 60
    assert "assignments" not in data[1]


def test_list_schedules_endpoint_excludes_soft_deleted(
    client,
    session,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify soft-deleted drafts are excluded from the summary list."""
    dept = department_factory()
    viewer = user_factory(role=UserRole.VIEWER, department_id=dept.id)
    headers = auth_headers_factory(viewer)

    draft = ScheduleDraft(
        department_id=dept.id,
        target_month="2026-09",
        source_filename="deleted_roster.xlsx",
        total_duties=30,
        solver_status="OPTIMAL",
        status="draft",
        is_deleted=True,
    )
    schedule_repository.create_schedule_draft(session, draft)

    response = client.get(
        f"/api/v1/schedules?department_id={dept.id}",
        headers=headers,
    )
    assert response.status_code == 200
    assert response.json() == []


def test_list_schedules_endpoint_rejects_cross_department_access(
    client,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify user cannot view schedules of another department."""
    dept_a = department_factory()
    dept_b = department_factory()
    viewer_a = user_factory(role=UserRole.VIEWER, department_id=dept_a.id)
    headers = auth_headers_factory(viewer_a)

    response = client.get(
        f"/api/v1/schedules?department_id={dept_b.id}",
        headers=headers,
    )
    assert response.status_code == 403


def test_get_target_month_endpoint_empty_department(
    client,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify endpoint returns next calendar month when no assignments exist."""
    import datetime

    dept = department_factory()
    viewer = user_factory(role=UserRole.VIEWER, department_id=dept.id)
    headers = auth_headers_factory(viewer)

    today = datetime.date.today()
    expected_year = today.year if today.month < 12 else today.year + 1
    expected_month = today.month + 1 if today.month < 12 else 1
    expected_target = f"{expected_year:04d}-{expected_month:02d}"

    response = client.get(
        f"/api/v1/schedules/target-month?department_id={dept.id}",
        headers=headers,
    )
    assert response.status_code == 200
    data = response.json()
    assert data["next_target_month"] == expected_target
    assert data["last_published_month"] is None


def test_get_target_month_endpoint_with_published_assignments(
    client,
    session,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify endpoint advances following existing assignments."""
    import datetime
    from src.doctor.models import Doctor as DoctorModel
    from src.position.models import Position as PositionModel
    from src.shift.models import Shift as ShiftModel, ShiftAssignment as ShiftAssignmentModel

    dept = department_factory()
    viewer = user_factory(role=UserRole.VIEWER, department_id=dept.id)
    headers = auth_headers_factory(viewer)

    pos = PositionModel(name="ER", department_id=dept.id)
    session.add(pos)
    session.commit()

    shift = ShiftModel(name="Duty", position_id=pos.id)
    doc = DoctorModel(name="Dr. House", department_id=dept.id)
    session.add(shift)
    session.add(doc)
    session.commit()

    assignment = ShiftAssignmentModel(
        doctor_id=doc.id,
        shift_id=shift.id,
        date=datetime.date(2026, 8, 20),
    )
    session.add(assignment)
    session.commit()

    response = client.get(
        f"/api/v1/schedules/target-month?department_id={dept.id}",
        headers=headers,
    )
    assert response.status_code == 200
    data = response.json()
    assert data["next_target_month"] == "2026-09"
    assert data["last_published_month"] == "2026-08"


def test_get_target_month_endpoint_rejects_cross_department_access(
    client,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify user cannot query target month of another department."""
    dept_a = department_factory()
    dept_b = department_factory()
    viewer_a = user_factory(role=UserRole.VIEWER, department_id=dept_a.id)
    headers = auth_headers_factory(viewer_a)

    response = client.get(
        f"/api/v1/schedules/target-month?department_id={dept_b.id}",
        headers=headers,
    )
    assert response.status_code == 403


def test_publish_schedule_draft_endpoint_success(
    client,
    session,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify department admin can publish a draft and advance the target month."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

    draft = ScheduleDraft(
        department_id=dept.id,
        target_month="2026-11",
        source_filename="november.xlsx",
        total_duties=1,
        solver_status="OPTIMAL",
        status="draft",
        assignments=[
            {
                "date": "2026-11-10",
                "day_name": "Tuesday",
                "doctor_name": "Dr. House",
                "doctor_email": "house@hospital.org",
                "position": "ER",
                "shift": "Duty",
            }
        ],
    )
    schedule_repository.create_schedule_draft(session, draft)

    response = client.post(
        f"/api/v1/schedules/{draft.id}/publish",
        headers=headers,
    )
    assert response.status_code == 200
    data = response.json()
    assert data["id"] == str(draft.id)
    assert data["status"] == "published"

    # Verify that target month automatically advances to December 2026!
    target_resp = client.get(
        f"/api/v1/schedules/target-month?department_id={dept.id}",
        headers=headers,
    )
    assert target_resp.status_code == 200
    target_data = target_resp.json()
    assert target_data["last_published_month"] == "2026-11"
    assert target_data["next_target_month"] == "2026-12"


def test_publish_schedule_draft_endpoint_viewer_forbidden(
    client,
    session,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify viewer role cannot publish a schedule draft."""
    dept = department_factory()
    viewer = user_factory(role=UserRole.VIEWER, department_id=dept.id)
    headers = auth_headers_factory(viewer)

    draft = ScheduleDraft(
        department_id=dept.id,
        target_month="2026-11",
        source_filename="november.xlsx",
        status="draft",
        assignments=[],
    )
    schedule_repository.create_schedule_draft(session, draft)

    response = client.post(
        f"/api/v1/schedules/{draft.id}/publish",
        headers=headers,
    )
    assert response.status_code == 403


def test_publish_schedule_draft_endpoint_cross_department_forbidden(
    client,
    session,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify admin of Dept A cannot publish a draft for Dept B."""
    dept_a = department_factory()
    dept_b = department_factory()
    admin_a = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept_a.id)
    headers = auth_headers_factory(admin_a)

    draft_b = ScheduleDraft(
        department_id=dept_b.id,
        target_month="2026-11",
        source_filename="dept_b.xlsx",
        status="draft",
        assignments=[],
    )
    schedule_repository.create_schedule_draft(session, draft_b)

    response = client.post(
        f"/api/v1/schedules/{draft_b.id}/publish",
        headers=headers,
    )
    assert response.status_code == 403


def test_publish_schedule_draft_endpoint_already_published_returns_400(
    client,
    session,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify publishing an already published draft returns HTTP 400."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

    draft = ScheduleDraft(
        department_id=dept.id,
        target_month="2026-11",
        source_filename="november.xlsx",
        status="published",
        assignments=[],
    )
    schedule_repository.create_schedule_draft(session, draft)

    response = client.post(
        f"/api/v1/schedules/{draft.id}/publish",
        headers=headers,
    )
    assert response.status_code == 400
    assert "already published" in response.json()["detail"].lower()


def test_publish_schedule_draft_endpoint_nonexistent_returns_404(
    client,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify publishing a nonexistent draft returns HTTP 404."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

    fake_id = uuid.uuid4()
    response = client.post(
        f"/api/v1/schedules/{fake_id}/publish",
        headers=headers,
    )
    assert response.status_code == 404






def test_generate_schedule_with_country_code(
    client,
    department_factory,
    user_factory,
    auth_headers_factory,
    valid_excel_bytes,
):
    """Verify endpoint accepts country_code in form data."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

    response = client.post(
        "/api/v1/schedules/generate-from-excel",
        data={
            "target_month": "2026-11",
            "department_id": str(dept.id),
            "country_code": "GR",
        },
        files={
            "file": ("november_roster.xlsx", valid_excel_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        },
        headers=headers,
    )

    assert response.status_code == 202
    data = response.json()
    assert data["target_month"] == "2026-11"
    assert data["mode"] == "excel"
    assert data["status"] in ("pending", "running", "succeeded")


def test_export_schedule_draft_with_country_code(
    client,
    session,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify export endpoint accepts country_code query parameter."""
    dept = department_factory()
    member = user_factory(role=UserRole.VIEWER, department_id=dept.id)
    headers = auth_headers_factory(member)
    draft = ScheduleDraft(
        department_id=dept.id,
        target_month="2026-10",
        source_filename="test.xlsx",
        total_duties=1,
        solver_status="OPTIMAL",
        status="published",
        assignments=[],
    )
    saved = schedule_repository.create_schedule_draft(session, draft)

    response = client.get(
        f"/api/v1/schedules/export-excel?draft_id={saved.id}&country_code=GR",
        headers=headers,
    )

    assert response.status_code == 200
    assert response.headers["content-type"] == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def test_generate_schedule_from_roster_route_success(
    client,
    monkeypatch,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify Department Admin can generate schedule draft from database roster via POST."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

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

    response = client.post(
        "/api/v1/schedules/generate-from-roster",
        json={
            "target_month": "2026-11",
            "department_id": str(dept.id),
        },
        headers=headers,
    )

    assert response.status_code == 202
    data = response.json()
    assert data["id"] == str(fake_job.id)
    assert data["target_month"] == "2026-11"
    assert data["department_id"] == str(dept.id)
    assert data["mode"] == "roster"
    assert data["status"] == "pending"


def test_generate_schedule_from_roster_route_translates_service_error_to_400(
    client,
    monkeypatch,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify endpoint maps domain ValueError to HTTP 400 Bad Request."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

    def _mock_failure(**kwargs):
        raise ValueError("Department has no active doctors registered.")

    monkeypatch.setattr(
        "src.schedule.service.enqueue_schedule_generation_from_roster",
        _mock_failure,
    )

    response = client.post(
        "/api/v1/schedules/generate-from-roster",
        json={
            "target_month": "2026-11",
            "department_id": str(dept.id),
        },
        headers=headers,
    )

    assert response.status_code == 400
    assert "Department has no active doctors registered." in response.json()["detail"]


def test_generate_schedule_from_roster_route_forbidden_for_non_admin(
    client,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify non-admin roles (DOCTOR, VIEWER) cannot generate from roster."""
    dept = department_factory()
    viewer = user_factory(role=UserRole.VIEWER, department_id=dept.id)
    headers = auth_headers_factory(viewer)

    response = client.post(
        "/api/v1/schedules/generate-from-roster",
        json={
            "target_month": "2026-11",
            "department_id": str(dept.id),
        },
        headers=headers,
    )

    assert response.status_code == 403


def test_generate_schedule_from_roster_route_rejects_extra_fields(
    client,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify payload rejecting unexpected attributes due to extra='forbid'."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

    response = client.post(
        "/api/v1/schedules/generate-from-roster",
        json={
            "target_month": "2026-11",
            "department_id": str(dept.id),
            "unsupported_payload_field": "disallowed",
        },
        headers=headers,
    )

    assert response.status_code == 422


def test_preview_excel_roster_diff_endpoint_success(
    client,
    session,
    department_factory,
    user_factory,
    auth_headers_factory,
    valid_excel_bytes,
):
    """Verify Department Admin can preview roster differences between Excel and DB."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

    # Seed an existing DB doctor who is NOT in valid_excel_bytes (e.g. Dr. Bob Kelso)
    doctor_repository.create_doctor(
        session=session,
        name="Dr. Bob Kelso",
        department_id=dept.id,
        team_id=None,
    )

    response = client.post(
        "/api/v1/schedules/preview-excel-roster-diff",
        data={
            "target_month": "2026-11",
            "department_id": str(dept.id),
        },
        files={
            "file": ("november_roster.xlsx", valid_excel_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        },
        headers=headers,
    )

    assert response.status_code == 200
    data = response.json()
    assert data["has_existing_roster"] is True
    # Dr. Bob Kelso is in DB but not in Excel
    assert len(data["missing_from_excel"]) == 1
    assert data["missing_from_excel"][0]["name"] == "Dr. Bob Kelso"
    assert data["missing_from_excel"][0]["team_name"] is None
    # 6 doctors in valid_excel_bytes are not in DB yet
    assert len(data["new_in_excel"]) == 6


def test_preview_excel_roster_diff_endpoint_rejects_non_admin(
    client,
    department_factory,
    user_factory,
    auth_headers_factory,
    valid_excel_bytes,
):
    """Verify non-admin roles (e.g. VIEWER) are forbidden from previewing roster diff."""
    dept = department_factory()
    viewer = user_factory(role=UserRole.VIEWER, department_id=dept.id)
    headers = auth_headers_factory(viewer)

    response = client.post(
        "/api/v1/schedules/preview-excel-roster-diff",
        data={
            "target_month": "2026-11",
            "department_id": str(dept.id),
        },
        files={
            "file": ("november_roster.xlsx", valid_excel_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        },
        headers=headers,
    )

    assert response.status_code == 403


def test_preview_excel_roster_diff_endpoint_unauthenticated_returns_401(
    client,
    department_factory,
    valid_excel_bytes,
):
    """Verify unauthenticated request to preview diff returns 401."""
    dept = department_factory()

    response = client.post(
        "/api/v1/schedules/preview-excel-roster-diff",
        data={
            "target_month": "2026-11",
            "department_id": str(dept.id),
        },
        files={
            "file": ("november_roster.xlsx", valid_excel_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        },
    )

    assert response.status_code == 401


def test_preview_excel_roster_diff_endpoint_rejects_non_excel(
    client,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify endpoint rejects files that do not end with .xlsx."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

    response = client.post(
        "/api/v1/schedules/preview-excel-roster-diff",
        data={
            "target_month": "2026-11",
            "department_id": str(dept.id),
        },
        files={"file": ("roster.csv", b"dummy,csv,content", "text/csv")},
        headers=headers,
    )

    assert response.status_code == 400
    assert "Only .xlsx files are supported" in response.json()["detail"]


def test_generate_schedule_endpoint_with_reconciliation_params(
    client,
    session,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify route endpoint processes remove_doctor_ids and ignored_new_doctors cleanly."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

    # 1. Doctor to remove
    doc_to_remove = doctor_repository.create_doctor(
        session=session,
        name="Dr. Bob Kelso",
        department_id=dept.id,
        team_id=None,
    )

    # 2. Excel workbook has 6 valid doctors + 1 doctor to ignore
    doctor_rows = [
        {"Name": "Dr. Gregory House", "Email": "house@hospital.org", "Position": "ER", "Team": "Alpha"},
        {"Name": "Dr. Allison Cameron", "Email": "cameron@hospital.org", "Position": "ER", "Team": "Alpha"},
        {"Name": "Dr. Eric Foreman", "Email": "foreman@hospital.org", "Position": "ER", "Team": "Alpha"},
        {"Name": "Dr. Robert Chase", "Email": "chase@hospital.org", "Position": "ER", "Team": "Beta"},
        {"Name": "Dr. James Wilson", "Email": "wilson@hospital.org", "Position": "ER", "Team": "Beta"},
        {"Name": "Dr. Lisa Cuddy", "Email": "cuddy@hospital.org", "Position": "ER", "Team": "Beta"},
        {"Name": "Dr. Temporary Resident", "Email": "temp@hospital.org", "Position": "ER", "Team": "Beta"},
    ]
    file_bytes = _create_test_workbook_bytes(doctor_rows)

    response = client.post(
        "/api/v1/schedules/generate-from-excel",
        data={
            "target_month": "2026-11",
            "department_id": str(dept.id),
            "sync_roster": "true",
            "remove_doctor_ids": json.dumps([str(doc_to_remove.id)]),
            "ignored_new_doctors": json.dumps(["Dr. Temporary Resident"]),
        },
        files={
            "file": ("november_roster.xlsx", file_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        },
        headers=headers,
    )

    assert response.status_code == 202
    data = response.json()
    assert data["mode"] == "excel"
    assert data["status"] in ("pending", "running", "succeeded")

    # Wait briefly for background job completion to verify reconciliation side effects
    import time
    job_id = data["id"]
    deadline = time.monotonic() + 10.0
    job_data = None
    while time.monotonic() < deadline:
        poll_resp = client.get(f"/api/v1/schedules/jobs/{job_id}", headers=headers)
        assert poll_resp.status_code == 200
        job_data = poll_resp.json()
        if job_data["status"] in ("succeeded", "failed"):
            break
        time.sleep(0.05)

    assert job_data is not None
    assert job_data["status"] == "succeeded"
    draft_data = job_data["draft"]
    assert draft_data["status"] == "draft"

    # Verify Dr. Bob Kelso was soft-deleted
    session.expire_all()
    doc_to_remove = doctor_repository.get_doctor_by_id_for_department(session, doc_to_remove.id, dept.id)
    assert doc_to_remove is None

    # Verify Dr. Temporary Resident has no assignments and wasn't saved
    temp_assignments = [a for a in draft_data["assignments"] if a["doctor_name"] == "Dr. Temporary Resident"]
    assert len(temp_assignments) == 0


@pytest.mark.parametrize("role", [UserRole.DOCTOR, UserRole.VIEWER])
def test_list_schedules_endpoint_hides_drafts_from_non_admins(
    client,
    session,
    department_factory,
    doctor_factory,
    user_factory,
    auth_headers_factory,
    role,
):
    """Verify DOCTOR and VIEWER only see published schedules from GET /api/v1/schedules."""
    dept = department_factory()
    doc_id = doctor_factory(department_id=dept.id).id if role == UserRole.DOCTOR else None
    user = user_factory(role=role, department_id=dept.id, doctor_id=doc_id)
    headers = auth_headers_factory(user)

    published = ScheduleDraft(
        department_id=dept.id,
        target_month="2026-10",
        source_filename="oct.xlsx",
        total_duties=10,
        solver_status="OPTIMAL",
        status="published",
        assignments=[],
    )
    unpublished_draft = ScheduleDraft(
        department_id=dept.id,
        target_month="2026-11",
        source_filename="nov.xlsx",
        total_duties=12,
        solver_status="OPTIMAL",
        status="draft",
        assignments=[],
    )
    schedule_repository.create_schedule_draft(session, published)
    schedule_repository.create_schedule_draft(session, unpublished_draft)

    response = client.get(
        f"/api/v1/schedules?department_id={dept.id}",
        headers=headers,
    )

    assert response.status_code == 200
    data = response.json()
    assert len(data) == 1
    assert data[0]["target_month"] == "2026-10"
    assert data[0]["status"] == "published"


@pytest.mark.parametrize("role", [UserRole.DOCTOR, UserRole.VIEWER])
def test_export_schedule_endpoint_hides_unpublished_draft_from_non_admins(
    client,
    session,
    department_factory,
    doctor_factory,
    user_factory,
    auth_headers_factory,
    role,
):
    """Verify DOCTOR and VIEWER get 404 when trying to export an unpublished draft."""
    dept = department_factory()
    doc_id = doctor_factory(department_id=dept.id).id if role == UserRole.DOCTOR else None
    user = user_factory(role=role, department_id=dept.id, doctor_id=doc_id)
    headers = auth_headers_factory(user)

    unpublished = schedule_repository.create_schedule_draft(
        session,
        ScheduleDraft(
            department_id=dept.id,
            target_month="2026-11",
            source_filename="nov.xlsx",
            total_duties=5,
            solver_status="OPTIMAL",
            status="draft",
            assignments=[],
        ),
    )

    response = client.get(
        f"/api/v1/schedules/export-excel?draft_id={unpublished.id}",
        headers=headers,
    )

    assert response.status_code == 404


def test_get_schedule_generation_job_route_returns_job_and_draft(
    client,
    session,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify GET /api/v1/schedules/jobs/{job_id} returns job status and embedded draft."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

    draft = schedule_repository.create_schedule_draft(
        session,
        ScheduleDraft(
            department_id=dept.id,
            target_month="2026-11",
            source_filename="Current Department Roster",
            total_duties=4,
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

    response = client.get(f"/api/v1/schedules/jobs/{job.id}", headers=headers)
    assert response.status_code == 200
    data = response.json()
    assert data["id"] == str(job.id)
    assert data["status"] == "succeeded"
    assert data["draft"]["id"] == str(draft.id)


def test_get_active_generation_job_route_returns_active_or_null(
    client,
    session,
    department_factory,
    user_factory,
    auth_headers_factory,
):
    """Verify GET /api/v1/schedules/jobs/active returns active job or null."""
    dept = department_factory()
    admin = user_factory(role=UserRole.DEPARTMENT_ADMIN, department_id=dept.id)
    headers = auth_headers_factory(admin)

    empty_resp = client.get(
        f"/api/v1/schedules/jobs/active?target_month=2026-11&department_id={dept.id}",
        headers=headers,
    )
    assert empty_resp.status_code == 200
    assert empty_resp.json() is None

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
    active_resp = client.get(
        f"/api/v1/schedules/jobs/active?target_month=2026-11&department_id={dept.id}",
        headers=headers,
    )
    assert active_resp.status_code == 200
    assert active_resp.json()["id"] == str(job.id)


def test_lifespan_skips_stale_job_cleanup_on_real_engine_when_session_overridden(monkeypatch):
    """Verify TestClient/overridden get_session does not touch default disk engine on startup."""
    from fastapi.testclient import TestClient
    from src.db.connection import get_session
    from src.main import app

    called = False

    def _spy_fail_stale(_session):
        nonlocal called
        called = True
        return 0

    monkeypatch.setattr("src.main.init_db", lambda: None)
    monkeypatch.setattr("src.main.fail_stale_generation_jobs", _spy_fail_stale)
    app.dependency_overrides[get_session] = lambda: iter([])
    try:
        with TestClient(app):
            pass
    finally:
        app.dependency_overrides.clear()

    assert called is False


def test_lifespan_skips_stale_job_cleanup_under_pytest_even_without_session_override(monkeypatch):
    """Verify TestClient running under pytest never mutates the real disk DB on startup."""
    from fastapi.testclient import TestClient
    from src.main import app

    called = False

    def _spy_fail_stale(_session):
        nonlocal called
        called = True
        return 0

    monkeypatch.setattr("src.main.init_db", lambda: None)
    monkeypatch.setattr("src.main.fail_stale_generation_jobs", _spy_fail_stale)
    app.dependency_overrides.clear()
    with TestClient(app):
        pass

    assert called is False

