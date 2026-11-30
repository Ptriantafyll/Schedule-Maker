# Asynchronous Schedule Generation Jobs & Polling

## 1. Overview

Solving a monthly hospital roster with Google OR-Tools CP-SAT can take tens of seconds (up to the configured solver time limit). To prevent HTTP request timeouts across browsers, reverse proxies, and mobile clients—and to prevent duplicate solves from repeated clicks—schedule generation runs **asynchronously** backed by a persistent job ticket in the database (`schedule_generation_job`).

- Generation endpoints validate inputs synchronously, create (or reuse) a job record, enqueue solving in a background worker pool, and immediately return **`202 Accepted`**.
- The frontend polls `GET /api/v1/schedules/jobs/{job_id}` on a fixed **2-second** interval until the job reaches a terminal state (`succeeded` or `failed`).

---

## 2. Database Schema (`schedule_generation_job`)

Defined by `ScheduleGenerationJob` in `backend/src/schedule/models.py` (inheriting `id`, `created_at`, `updated_at`, and `is_deleted` from `SyncBase`):

| Column | Type | Description |
| :--- | :--- | :--- |
| `department_id` | UUID (FK → `department.id`) | Tenant/department owning the job (indexed) |
| `target_month` | String (`YYYY-MM`) | Target month being solved (indexed) |
| `mode` | String | `"roster"` or `"excel"` |
| `source_filename` | String | `"Current Department Roster"` or uploaded `.xlsx` filename |
| `status` | String | `"pending"`, `"running"`, `"succeeded"`, or `"failed"` (indexed) |
| `draft_id` | UUID (nullable FK → `schedule_draft.id`) | Linked `ScheduleDraft` row once solving succeeds |
| `error_message` | String (nullable) | Failure reason (cleared to `NULL` on `"succeeded"`) |
| `started_at` | DateTime (UTC, nullable) | When a worker thread started solving |
| `completed_at` | DateTime (UTC, nullable) | When the job transitioned to `"succeeded"` or `"failed"` |

---

## 3. API Endpoints

Defined in `backend/src/schedule/routes.py` under `/api/v1/schedules`:

| Method & Path | Response | Purpose |
| :--- | :--- | :--- |
| `POST /generate-from-roster` | `202 Accepted` (`ScheduleGenerationJobRead`) | Validates DB roster and enqueues/deduplicates a `"roster"` job |
| `POST /generate-from-excel` | `202 Accepted` (`ScheduleGenerationJobRead`) | Parses uploaded `.xlsx` workbook and enqueues/deduplicates an `"excel"` job |
| `GET /jobs/active?target_month=...` | `200 OK` (`ScheduleGenerationJobRead \| None`) | Returns the latest `"pending"` or `"running"` job for the department + month |
| `GET /jobs/{job_id}` | `200 OK` (`ScheduleGenerationJobRead`) | Returns current job state; embeds `draft` (`ScheduleDraftRead`) when `draft_id` is set |

---

## 4. End-to-End Flow & Why Logs Show `GET /jobs/{job_id}` Every 2 Seconds

```mermaid
sequenceDiagram
    autonumber
    participant UI as Flutter Frontend
    participant API as FastAPI Route / Controller
    participant Service as Schedule Service & ThreadPool
    participant DB as SQLite / PostgreSQL

    UI->>API: POST /api/v1/schedules/generate-from-roster
    API->>Service: enqueue_schedule_generation_from_roster(...)
    Service->>DB: Check active job for (department_id, target_month)
    alt Active pending/running job exists
        DB-->>Service: Existing ScheduleGenerationJob
    else No active job
        Service->>DB: Insert ScheduleGenerationJob (status="pending")
        Service->>Service: _generation_executor.submit(_run_generation_job)
    end
    API-->>UI: 202 Accepted (ScheduleGenerationJobRead)

    par Background worker thread
        Service->>DB: Update status="running", started_at=now
        Service->>Service: Solve CP-SAT & persist ScheduleDraft
        Service->>DB: Update status="succeeded", draft_id=draft.id, error_message=NULL
    and Client polling loop (every 2s)
        loop While status is pending or running
            UI->>API: GET /api/v1/schedules/jobs/{job_id}
            API->>DB: Read ScheduleGenerationJob (+ ScheduleDraft if draft_id set)
            API-->>UI: 200 OK (status="running" ... then "succeeded" + draft)
        end
    end
```

### Key Behaviors

1. **Deduplication per department + month** (`backend/src/schedule/service.py`):
   - `enqueue_schedule_generation_from_roster` and `enqueue_schedule_generation_from_excel` acquire `_job_enqueue_lock` and call `get_active_generation_job_for_department_month`.
   - If a `"pending"` or `"running"` job already exists for that `(department_id, target_month)`, the endpoint returns the existing job instead of queuing another CP-SAT solve.

2. **Background execution** (`_run_generation_job`):
   - `_generation_executor` (`ThreadPoolExecutor(max_workers=2)`) runs `_run_generation_job` in its own dedicated `Session(bind)`.
   - Input validation (roster assembly / Excel parsing) runs synchronously during the `POST` request so invalid inputs fail fast with `400 Bad Request` before creating a job.
   - Once the solver finishes, the worker persists the `ScheduleDraft`, sets `status="succeeded"`, links `draft_id`, clears `error_message=None`, and sets `completed_at`. If an exception occurs, the session rolls back and marks the job `"failed"` with `error_message`.

3. **Why `GET /api/v1/schedules/jobs/{job_id}` appears every 2 seconds in server logs**:
   - Standard REST HTTP is request-response only; the backend does not push notifications over WebSockets or SSE.
   - When the `202` response has an active job (`pending` or `running`), `ScheduleGenerationController` (`frontend/lib/features/admin/presentation/controllers/schedule_generation_controller.dart`) starts a `Timer` using `scheduleGenerationPollIntervalProvider` (`Duration(seconds: 2)`).
   - Each timer tick sends `GET /api/v1/schedules/jobs/{job_id}` (one ~8 ms `200 OK` log entry). Polling stops automatically as soon as the job returns `"succeeded"` (with the embedded `draft`) or `"failed"`, or after 3 consecutive transient network errors.

4. **Resuming after reload / tab switches**:
   - On dashboard initialization or month selection, the frontend calls `GET /api/v1/schedules/jobs/active`. If a solve is still in progress, the UI resumes the 2-second polling loop with the original `started_at` timestamp.

5. **Server restart recovery** (`fail_stale_generation_jobs` in `backend/src/main.py` & `backend/src/schedule/repository.py`):
   - Because background worker threads live in memory, any job still `"pending"` or `"running"` when the server process stops can never finish in that process.
   - During FastAPI `lifespan` startup (skipped automatically under `pytest`), `fail_stale_generation_jobs` marks orphaned `"pending"`/`"running"` jobs as `"failed"` with `"Server restarted while schedule generation was in progress."`.
   - Note for local dev: running `uvicorn src.main:app --reload` restarts the worker whenever any watched `.py` file is saved, which triggers this cleanup if a solve is mid-flight.
