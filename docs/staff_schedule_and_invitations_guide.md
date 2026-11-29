# Staff Invitations, Role-Aware Dashboard & Published Schedule Guide

Operational and developer guide for the **Doctors Screen (Tab 0 Dashboard & Tab 1 Published Schedule)**, **Requests Placeholder (Tab 2)**, **Role-Aware Navigation Shell**, and **Admin Staff Invitations & Doctor-User Linking** flows.

---

## 1. Role-Aware Navigation Flow

Authentication and entry routing flow through [`main.dart`](../frontend/lib/main.dart) → [`AuthGate`](../frontend/lib/features/auth/presentation/widgets/auth_gate.dart) → [`HomeShell`](../frontend/lib/shared/screens/home_shell.dart):

1. Unauthenticated users see `LoginScreen` (or `SignupScreen`). Once login succeeds, `AuthGate` transitions to `HomeShell` (no route push needed).
2. `HomeShell.initState()` inspects `currentUserProvider` and chooses the landing tab and data loaders by role (while [`AdminView`](../frontend/lib/features/admin/presentation/widgets/admin_view.dart) owns Tab 3 draft hydration):

| Role (`UserRole`) | Landing Tab | Bottom Nav Tabs Visible | AppBar Title | Startup Data Loaded |
| :--- | :--- | :--- | :--- | :--- |
| **`doctor`** | Tab 0 (`Dashboard`) | `Dashboard`, `Schedule`, `Requests` | `MedShift` | `DashboardController` + `PublishedScheduleController` |
| **`viewer`** | Tab 0 (`Dashboard`) | `Dashboard`, `Schedule`, `Requests` | `MedShift` | `DashboardController` + `PublishedScheduleController` |
| **`departmentAdmin`** | Tab 3 (`Admin`) | `Dashboard`, `Schedule`, `Requests`, `Admin` | `MedShift Admin` | Admin draft control plane + `DashboardController` + `PublishedScheduleController` |
| **`superAdmin`** (`departmentId == null`) | Tab 3 (`Admin`) | `Dashboard`, `Schedule`, `Requests`, `Admin` | `MedShift Admin` | Admin draft control plane only (Tab 0 & Tab 1 skip departmental API calls) |

> **Security & Backend Boundary**: Schedule drafts (`GET /api/v1/schedules/draft` and `GET /api/v1/schedules`) are restricted to `require_department_admin`. Non-admins (`doctor`, `viewer`) never trigger draft endpoints and only read finalized assignments from relational `ShiftAssignment` records.

---

## 2. Screen & Use-Case Guides

### Use Case A: Admin Staff Invitations & Doctor-User Linking (`RosterManagementScreen`)

Located in [`roster_management_screen.dart`](../frontend/lib/features/admin/presentation/screens/roster_management_screen.dart) and [`roster_dialogs.dart`](../frontend/lib/features/admin/presentation/widgets/roster_dialogs.dart):

1. **1-to-1 Doctor Invite**:
   - On an unlinked `_DoctorCard` with no active invite (`No Account` pill), tap **Invite** to generate a single-use token bound to that `doctor_id`.
   - Copy the `raw_token` from the generated token dialog and share it with the doctor for onboarding on `SignupScreen`.
2. **Bulk Multi-Doctor Invite**:
   - Tap **Bulk Invite** in the Doctors section header, enter `Number of Doctors (max_uses)`, and generate a reusable department invite token (`role = doctor`, `doctor_id = null`, `max_uses = N`).
   - When a doctor signs up with a bulk token, the backend automatically links their user account to an unlinked `Doctor` card in that department if their normalized full name (`First Last`) uniquely matches `Doctor.name`.
3. **Revoke Pending Invite**:
   - Pending 1-to-1 invites show an `Invite Pending` badge with a **Revoke** button; active bulk invites appear as removable `InputChip` badges showing remaining uses (`used_count / max_uses`). Both revoke via `DELETE /api/v1/invitations/{invitation_id}`.
4. **Manual Doctor-User Linking (`Link User`)**:
   - If a registered doctor account wasn't auto-matched during signup, tap **Link User** on an unlinked `_DoctorCard` to fetch registered department doctor users (`GET /api/v1/auth/department-doctors`) and bind the account via `POST /api/v1/doctors/{doctor_id}/link-user`.

---

### Use Case B: Tab 0 — Staff Dashboard (`DashboardView`)

Implemented in [`dashboard_view.dart`](../frontend/lib/features/dashboard/presentation/widgets/dashboard_view.dart) and backed by [`DashboardController`](../frontend/lib/features/dashboard/presentation/controllers/dashboard_controller.dart):

- **For `doctor` users (`_DoctorDashboardView`)**:
  1. **Month Status Card**: Shows the active `YYYY-MM` month and a **`Published`** or **`Awaiting Publication`** badge.
  2. **Next Shift Hero Card**: Highlights the doctor's earliest shift from today onward (`positionName`, `date`, `shiftName`) with a dynamic countdown pill (**`Today`**, **`Tomorrow`**, or **`In X days`**), or **`No upcoming shifts scheduled`** when none remain.
  3. **Monthly Workload & Profile Cards** (always displayed even before month publication):
     - **`Total Duties`** & **`Weekend Duties`** counts for the logged-in doctor.
     - **`Team & Positions`** showing the doctor's team name and eligible position pills (resolved from `GET /api/v1/doctors/roster` and `GET /api/v1/doctors/{doctor_id}/position`).
  4. **Upcoming Shifts Card**: Shows up to 3 upcoming shifts chronologically plus a **View Full Schedule** button that switches straight to Tab 1 (`Schedule`).
- **For `departmentAdmin` and `viewer` users (`_DepartmentOverviewView`)**:
  - Displays the active month publication status badge, **`Total Monthly Duties`**, **`Roster Headcount`**, and a **`Today on Duty`** list of all department shifts scheduled for today.
- **For `superAdmin` (`departmentId == null`)**:
  - `DashboardController` exits cleanly without calling departmental endpoints and Tab 0 displays a departmental notice card.
- Pull-to-refresh (`RefreshIndicator`) reloads dashboard metrics; errors display a **Retry** card.

---

### Use Case C: Tab 1 — Published Monthly Schedule (`PublishedScheduleView`)

Implemented in [`published_schedule_view.dart`](../frontend/lib/features/schedule/presentation/widgets/published_schedule_view.dart) and backed by [`PublishedScheduleController`](../frontend/lib/features/schedule/presentation/controllers/published_schedule_controller.dart):

- **Initial Month Selection**: Loads `publishedMonths` (`GET /api/v1/shifts/published-months`). Defaults to the current `YYYY-MM` month if published; otherwise falls back to the latest published month (`publishedMonths.first`), or shows **`No Published Schedule`** if none exist yet.
- **Month Switcher**: Left/Right chevron buttons (`Previous month` / `Next month`) step through `publishedMonths`, and tapping the month title opens a dropdown menu when multiple months are published.
- **Role-Aware Filter (`doctor` only)**: A `SegmentedButton` (**`All Shifts`** | **`My Shifts`**) filters calendar shift dots, the selected-day panel, and the monthly shift list to `assignment.doctorId == currentUser.doctorId`. If `My Shifts` has no matches in a published month, a **Show All Shifts** button restores the full view. (`departmentAdmin` and `viewer` always see department-wide shifts.)
- **Interactive Calendar & List**:
  - Mon–Sun 7-column read-only calendar grid with dot indicators (`+N` badge when a day has more than 3 shifts).
  - Tapping any day updates the **`Shifts on YYYY-MM-DD`** panel below the grid.
  - Below the calendar card, **`Monthly Shifts`** / **`My Monthly Shifts`** lists all matching assignments chronologically with date, doctor name, position, shift name, and `Weekend` tag.

---

### Use Case D: Tab 2 — Shift Requests Placeholder (`RequestsPlaceholderView`)

Implemented in [`requests_placeholder_view.dart`](../frontend/lib/features/schedule/presentation/widgets/requests_placeholder_view.dart):

- Displays a read-only Material 3 placeholder card explaining that **Unavailability & Shift-Swap Requests** (`Mark unavailable dates`, `Propose shift swaps`, `Track admin approval`) will be available in a future update once the backend request workflow endpoints are mounted.

---

## 3. Architecture & File Map

### Frontend (`frontend/lib/`)
- **Core Helpers**:
  - [`api_client.dart`](../frontend/lib/core/network/api_client.dart): `ApiClientListExtension.fetchList` shared list-fetching helper.
  - [`api_exception.dart`](../frontend/lib/core/network/api_exception.dart): `extractApiErrorMessage` shared error extractor.
- **Dashboard & Shared Schedule Data Layer (`features/dashboard/`)**:
  - [`published_assignment.dart`](../frontend/lib/features/dashboard/domain/models/published_assignment.dart): `PublishedAssignment` model (`isWeekend`, `PublishedAssignment.sortByDate`).
  - [`published_assignment_dto.dart`](../frontend/lib/features/dashboard/data/dtos/published_assignment_dto.dart): JSON parser for `ShiftAssignmentRead`.
  - [`dashboard_remote_data_source.dart`](../frontend/lib/features/dashboard/data/datasources/dashboard_remote_data_source.dart) & [`dashboard_repository.dart`](../frontend/lib/features/dashboard/data/repositories/dashboard_repository.dart): Shared read layer for published months, published assignments, doctor roster, doctor positions, teams, and positions.
  - [`dashboard_state.dart`](../frontend/lib/features/dashboard/presentation/state/dashboard_state.dart), [`dashboard_controller.dart`](../frontend/lib/features/dashboard/presentation/controllers/dashboard_controller.dart), [`dashboard_view.dart`](../frontend/lib/features/dashboard/presentation/widgets/dashboard_view.dart).
- **Published Schedule & Requests (`features/schedule/`)**:
  - [`published_schedule_state.dart`](../frontend/lib/features/schedule/presentation/state/published_schedule_state.dart) (`ScheduleFilter`, `filteredAssignments`, `selectedDayAssignments`).
  - [`published_schedule_controller.dart`](../frontend/lib/features/schedule/presentation/controllers/published_schedule_controller.dart).
  - [`published_schedule_view.dart`](../frontend/lib/features/schedule/presentation/widgets/published_schedule_view.dart) & [`requests_placeholder_view.dart`](../frontend/lib/features/schedule/presentation/widgets/requests_placeholder_view.dart).
- **Shell & Admin (`shared/` & `features/admin/`)**:
  - [`home_shell.dart`](../frontend/lib/shared/screens/home_shell.dart): Role-aware 4-tab shell (`BottomNavBar` + `DashboardView` / `PublishedScheduleView` / `RequestsPlaceholderView` / `AdminView`).
  - [`admin_view.dart`](../frontend/lib/features/admin/presentation/widgets/admin_view.dart): Tab 3 schedule generation, Excel upload/export, and publish control plane.
  - [`roster_management_screen.dart`](../frontend/lib/features/admin/presentation/screens/roster_management_screen.dart) & [`roster_dialogs.dart`](../frontend/lib/features/admin/presentation/widgets/roster_dialogs.dart): Invitation generation, revocation, and user linking UI.

### Verified Backend Endpoints
- `GET /api/v1/shifts/published-months` (`require_department_member`) → descending `YYYY-MM` list.
- `GET /api/v1/shifts/assignments?target_month=YYYY-MM` (`require_department_member`) → enriched `ShiftAssignmentRead` list from relational `ShiftAssignment` rows.
- `GET /api/v1/doctors/roster` (`require_department_member`) → member-safe doctor roster (`id`, `name`, `department_id`, `team_id`).
- `GET /api/v1/doctors/{doctor_id}/position` (`require_department_member`) → doctor's eligible position mappings.
- `GET /api/v1/teams/` & `GET /api/v1/positions/` (`require_department_member`) → department teams and positions.
- `GET /api/v1/schedules/draft` & `GET /api/v1/schedules` (`require_department_admin`) → admin-only solver draft access.
- `POST /api/v1/invitations/`, `GET /api/v1/invitations/`, `DELETE /api/v1/invitations/{id}` (`require_department_admin`) → single & bulk invites (`max_uses`, `used_count`, `revoked_at`).
- `GET /api/v1/auth/department-doctors` & `POST /api/v1/doctors/{doctor_id}/link-user` (`require_department_admin`) → user listing and manual doctor-user linking.

---

## 4. Verification

From `frontend/`:
```powershell
flutter analyze
flutter test -j 1 test/features/dashboard/ test/features/schedule/ test/features/admin/
flutter test -j 1
```
*(Use `-j 1` on Windows to avoid parallel Dart VM isolate crashes during large widget test runs.)*
