// ignore: unused_import
import 'package:intl/intl.dart' as intl;
import 'app_localizations.dart';

// ignore_for_file: type=lint

/// The translations for English (`en`).
class AppLocalizationsEn extends AppLocalizations {
  AppLocalizationsEn([String locale = 'en']) : super(locale);

  @override
  String get appTitle => 'EV-Imeria';

  @override
  String get language => 'Language';

  @override
  String get englishShort => 'EN';

  @override
  String get greekShort => 'ΕΛ';

  @override
  String get weekdayMon => 'Mon';

  @override
  String get weekdayTue => 'Tue';

  @override
  String get weekdayWed => 'Wed';

  @override
  String get weekdayThu => 'Thu';

  @override
  String get weekdayFri => 'Fri';

  @override
  String get weekdaySat => 'Sat';

  @override
  String get weekdaySun => 'Sun';

  @override
  String get roleSuperAdmin => 'Super Admin';

  @override
  String get roleDepartmentAdmin => 'Department Admin';

  @override
  String get roleDoctor => 'Doctor';

  @override
  String get roleViewer => 'Viewer';

  @override
  String get guest => 'Guest';

  @override
  String get notSignedIn => 'Not signed in';

  @override
  String get roleLabel => 'Role';

  @override
  String get darkMode => 'Dark Mode';

  @override
  String get logOut => 'Log Out';

  @override
  String get navDashboard => 'Dashboard';

  @override
  String get navSchedule => 'Schedule';

  @override
  String get navRequests => 'Requests';

  @override
  String get navAdmin => 'Admin';

  @override
  String get brandTitle => 'EV-Imeria';

  @override
  String get adminBrandTitle => 'EV-Imeria Admin';

  @override
  String get clinicalSchedulingSubtitle => 'Clinical Scheduling & Management';

  @override
  String get emailLabel => 'Email';

  @override
  String get emailRequired => 'Email is required';

  @override
  String get emailInvalid => 'Please enter a valid email address';

  @override
  String get passwordLabel => 'Password';

  @override
  String get passwordRequired => 'Password is required';

  @override
  String get staffLogin => 'Staff Login';

  @override
  String get forgotPassword => 'Forgot Password?';

  @override
  String get passwordResetTitle => 'Password Reset';

  @override
  String get passwordResetComingSoon => 'Password reset is coming soon.';

  @override
  String get ok => 'OK';

  @override
  String get loginToDashboard => 'Login to Dashboard';

  @override
  String get newStaffMember => 'New staff member?';

  @override
  String get completeOnboarding => 'Complete Onboarding Registration';

  @override
  String get completeRegistration => 'Complete Registration';

  @override
  String get invitationTokenLabel => 'Invitation token';

  @override
  String get invitationTokenRequired => 'Invitation token is required';

  @override
  String get firstNameLabel => 'First Name';

  @override
  String get firstNameRequired => 'First name is required';

  @override
  String get lastNameLabel => 'Last Name';

  @override
  String get lastNameRequired => 'Last name is required';

  @override
  String get passwordMinLength => 'Password must be at least 8 characters';

  @override
  String get activateAccount => 'Activate Account';

  @override
  String get accountActivatedSuccess =>
      'Account activated successfully! Please sign in.';

  @override
  String get alreadyHaveAccount => 'Already have an active account?';

  @override
  String get signInToDashboard => 'Sign in to Dashboard';

  @override
  String get fallbackDashboardTitle => 'Dashboard';

  @override
  String authenticatedAs(String name) {
    return 'Authenticated: $name';
  }

  @override
  String get draft => 'Draft';

  @override
  String get published => 'Published';

  @override
  String get selectTargetMonth => 'Select target month';

  @override
  String get heroDescription =>
      'Algorithm is primed with all staff requests, leave approvals, and coverage requirements. Generation runs in the background and updates automatically.';

  @override
  String get generateSchedule => 'Generate Schedule';

  @override
  String get manageRoster => 'Manage Roster';

  @override
  String get scheduleDueDate => 'Schedule Due Date';

  @override
  String daysLeftCount(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count Days Left',
      one: '1 Day Left',
    );
    return '$_temp0';
  }

  @override
  String get pendingApprovals => 'Pending Approvals';

  @override
  String get actionRequiredBeforeSolve => 'Action required before solve';

  @override
  String get staffPoolAndCapacity => 'Staff Pool & Capacity';

  @override
  String doctorsCountLabel(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count Doctors',
      one: '1 Doctor',
    );
    return '$_temp0';
  }

  @override
  String shiftsToAssignCount(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count Shifts to Assign',
      one: '1 Shift to Assign',
    );
    return '$_temp0';
  }

  @override
  String get coverageBottlenecks => 'Coverage Bottlenecks';

  @override
  String tightDaysCount(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count Tight Days',
      one: '1 Tight Day',
    );
    return '$_temp0';
  }

  @override
  String previewRosterDiffFailed(String error) {
    return 'Failed to preview roster diff: $error';
  }

  @override
  String get saveScheduleDialogTitle => 'Save Schedule';

  @override
  String get scheduleExportedSuccess => 'Schedule exported successfully';

  @override
  String get publishScheduleTitle => 'Publish Schedule';

  @override
  String publishScheduleConfirmMessage(String month) {
    return 'Are you sure you want to publish the schedule for $month? Once published, assignments will be visible to all staff.';
  }

  @override
  String get cancel => 'Cancel';

  @override
  String get publish => 'Publish';

  @override
  String schedulePublishedForMonth(String month) {
    return 'Schedule for $month published successfully.';
  }

  @override
  String get currentRosterSourceLabel => 'current roster';

  @override
  String scheduleGeneratedFrom(String source) {
    return 'Schedule generated from $source';
  }

  @override
  String get dismissError => 'Dismiss error';

  @override
  String get draftPreviewCanvas => 'Draft Preview Canvas';

  @override
  String get calendarViewTooltip => 'Calendar View';

  @override
  String get tableViewTooltip => 'Table View';

  @override
  String get draftScheduleGenerated => 'Draft Schedule Generated';

  @override
  String get awaitingGeneration => 'Awaiting Generation';

  @override
  String get awaitingGenerationSubtitle =>
      'Click \"Generate Schedule\" above or import an Excel spreadsheet to produce optimized monthly assignments.';

  @override
  String generatingScheduleInBackground(int elapsedSeconds) {
    return 'Generating schedule in the background... (${elapsedSeconds}s elapsed)';
  }

  @override
  String get oneTimeExportOnlyTooltip =>
      'One-time Excel schedules are for export only';

  @override
  String get scheduleAlreadyPublishedTooltip => 'Schedule is already published';

  @override
  String get exportToExcel => 'Export to Excel';

  @override
  String get optimalSolverTooltip =>
      'Mathematically optimal schedule within solver tolerance.';

  @override
  String get feasibleSolverTooltip =>
      'Valid schedule returned early after reaching the solver plateau or time limit.';

  @override
  String dutiesCount(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count Duties',
      one: '1 Duty',
    );
    return '$_temp0';
  }

  @override
  String get noShiftAssignmentsFound => 'No shift assignments found';

  @override
  String get columnDate => 'Date';

  @override
  String get columnDay => 'Day';

  @override
  String get columnDoctor => 'Doctor';

  @override
  String get columnPosition => 'Position';

  @override
  String get columnShift => 'Shift';

  @override
  String assignmentsForDate(String date) {
    return 'Assignments for $date';
  }

  @override
  String get noShiftsForDate => 'No shifts assigned for this date';

  @override
  String assignmentSubtitle(String position, String shift) {
    return '$position • $shift Shift';
  }

  @override
  String get selectGenerationMode => 'Select Generation Mode';

  @override
  String get currentDepartmentRoster => 'Current Department Roster';

  @override
  String get currentRosterDescription =>
      'Generate using in-app doctors and approved unavailabilities.';

  @override
  String get importFromExcel => 'Import from Excel (.xlsx)';

  @override
  String get importFromExcelDescription =>
      'Upload a workbook containing doctor rosters and unavailabilities.';

  @override
  String get importScheduleWorkbook => 'Import Schedule Workbook';

  @override
  String get excelUploadSubtitle =>
      'Select an Excel (.xlsx) file containing doctor rosters and unavailabilities.';

  @override
  String get clickToSelectXlsx => 'Click to select .xlsx file';

  @override
  String get syncRosterCheckboxTitle =>
      'Sync department roster with this spreadsheet';

  @override
  String get syncRosterCheckboxSubtitle =>
      'Update your department permanent roster from this file. When unchecked, creates a one-time export schedule.';

  @override
  String get reconcileRosterChanges => 'Reconcile Roster Changes';

  @override
  String get reconcileRosterIntro =>
      'We detected roster differences between the spreadsheet and your department database. Choose how to handle each doctor below before generating the schedule:';

  @override
  String get confirmAndGenerate => 'Confirm & Generate';

  @override
  String missingFromSpreadsheetCount(int count) {
    return 'Missing from Spreadsheet ($count)';
  }

  @override
  String get missingDoctorsHelp =>
      'These doctors exist in your department database but were not found in the spreadsheet. Choose whether to keep them in the roster or remove them.';

  @override
  String teamWithName(String teamName) {
    return 'Team $teamName';
  }

  @override
  String get teamless => 'Teamless';

  @override
  String get keep => 'Keep';

  @override
  String get remove => 'Remove';

  @override
  String newInSpreadsheetCount(int count) {
    return 'New in Spreadsheet ($count)';
  }

  @override
  String get newDoctorsHelp =>
      'These doctors were found in the spreadsheet but are not yet in your department. Choose whether to add them to your roster or skip them.';

  @override
  String get add => 'Add';

  @override
  String get skip => 'Skip';

  @override
  String get departmentRoster => 'Department Roster';

  @override
  String get refreshRosterTooltip => 'Refresh roster';

  @override
  String positionsCountLabel(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count Positions',
      one: '1 Position',
    );
    return '$_temp0';
  }

  @override
  String shiftsCountLabel(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count Shifts',
      one: '1 Shift',
    );
    return '$_temp0';
  }

  @override
  String teamsCountLabel(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count Teams',
      one: '1 Team',
    );
    return '$_temp0';
  }

  @override
  String get doctorsSectionTitle => 'Doctors';

  @override
  String get addDoctor => 'Add Doctor';

  @override
  String get bulkInvite => 'Bulk Invite';

  @override
  String get noDoctorsAddedEmpty => 'No doctors added to this department yet.';

  @override
  String get positionsAndShiftsSectionTitle => 'Positions & Shifts';

  @override
  String get addPosition => 'Add Position';

  @override
  String get noPositionsAddedEmpty =>
      'Add a position to define shifts and duty days.';

  @override
  String get teamsSectionTitle => 'Teams';

  @override
  String get addTeam => 'Add Team';

  @override
  String get noTeamsAddedEmpty =>
      'No teams yet. Doctors without a team are scheduled individually.';

  @override
  String get activeAccount => 'Active Account';

  @override
  String get invitePending => 'Invite Pending';

  @override
  String get revoke => 'Revoke';

  @override
  String get noAccount => 'No Account';

  @override
  String get invite => 'Invite';

  @override
  String get linkUser => 'Link User';

  @override
  String bulkInviteUsedLabel(int used, int max) {
    return 'Bulk Invite: $used/$max used';
  }

  @override
  String get revokeBulkInvitationTooltip => 'Revoke bulk invitation';

  @override
  String get noTeam => 'No Team';

  @override
  String get noPositionsAssigned => 'No positions assigned';

  @override
  String get datesButton => 'Dates';

  @override
  String get noShiftsConfigured => 'No shifts configured';

  @override
  String shiftDoctorsLabel(int count) {
    return '$count doc(s)';
  }

  @override
  String get dayOffSuffix => ' · Day off';

  @override
  String get addShift => 'Add Shift';

  @override
  String teamDoctorsCount(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count doctors',
      one: '1 doctor',
    );
    return '$_temp0';
  }

  @override
  String editNameTooltip(String name) {
    return 'Edit $name';
  }

  @override
  String deleteNameTooltip(String name) {
    return 'Delete $name';
  }

  @override
  String renameNameTooltip(String name) {
    return 'Rename $name';
  }

  @override
  String teamDoctorsModalTitle(String teamName) {
    return '$teamName — Doctors';
  }

  @override
  String get teamCreated => 'Team created.';

  @override
  String get teamUpdated => 'Team updated.';

  @override
  String get teamDeleted => 'Team deleted.';

  @override
  String get positionCreated => 'Position created.';

  @override
  String get positionUpdated => 'Position updated.';

  @override
  String get positionDeleted => 'Position deleted.';

  @override
  String get shiftCreated => 'Shift created.';

  @override
  String get shiftUpdated => 'Shift updated.';

  @override
  String get shiftDeleted => 'Shift deleted.';

  @override
  String get doctorAdded => 'Doctor added.';

  @override
  String get doctorUpdated => 'Doctor updated.';

  @override
  String get doctorRemoved => 'Doctor removed.';

  @override
  String get invitationRevoked => 'Invitation revoked.';

  @override
  String get accountLinked => 'Account linked.';

  @override
  String get removeDoctorTitle => 'Remove Doctor';

  @override
  String removeDoctorConfirmMessage(String name) {
    return 'Remove \"$name\" from the department roster? Any linked user account remains active.';
  }

  @override
  String get deletePositionTitle => 'Delete Position';

  @override
  String deletePositionConfirmMessage(String name) {
    return 'Delete \"$name\"? This also removes its shifts, doctor eligibility links, and upcoming pre-assignments.';
  }

  @override
  String get deleteShiftTitle => 'Delete Shift';

  @override
  String deleteShiftConfirmMessage(String name) {
    return 'Delete \"$name\"? Upcoming pre-assignments for this shift will also be removed.';
  }

  @override
  String get deleteTeamTitle => 'Delete Team';

  @override
  String deleteTeamConfirmMessage(String name) {
    return 'Delete \"$name\"? Assigned doctors will remain active without a team.';
  }

  @override
  String get save => 'Save';

  @override
  String get delete => 'Delete';

  @override
  String get close => 'Close';

  @override
  String get done => 'Done';

  @override
  String get fieldRequired => 'Required';

  @override
  String get renameTeam => 'Rename Team';

  @override
  String get teamNameLabel => 'Team Name';

  @override
  String get teamNameHint => 'e.g. Cardiology Alpha';

  @override
  String get teamDoctorsTitle => 'Team Doctors';

  @override
  String get editTeamDoctors => 'Edit Team Doctors';

  @override
  String get editPosition => 'Edit Position';

  @override
  String get positionNameLabel => 'Position Name';

  @override
  String get positionNameHint => 'e.g. Emergency Room';

  @override
  String get activeDutyDays => 'Active Duty Days';

  @override
  String get selectAtLeastOneDutyDay => 'Select at least one duty day.';

  @override
  String get eligibleDoctorsTitle => 'Eligible Doctors';

  @override
  String get editEligibleDoctors => 'Edit Eligible Doctors';

  @override
  String get noDoctorsInRosterYet => 'No doctors in roster yet.';

  @override
  String get editShift => 'Edit Shift';

  @override
  String get shiftNameLabel => 'Shift Name';

  @override
  String get shiftNameHint => 'e.g. Night';

  @override
  String get doctorsPerShiftLabel => 'Doctors Per Shift';

  @override
  String get enterWholeNumberMinOne => 'Enter a whole number >= 1';

  @override
  String get grantsDayOff => 'Grants Day Off';

  @override
  String get grantsDayOffSubtitle => 'Doctor receives next day off';

  @override
  String get editDoctor => 'Edit Doctor';

  @override
  String get doctorNameLabel => 'Doctor Name';

  @override
  String get doctorNameHint => 'e.g. Dr. Panos';

  @override
  String get teamFieldLabel => 'Team';

  @override
  String get trainee => 'Trainee';

  @override
  String get traineeSubtitle =>
      'Must be paired with a non-trainee on every shift';

  @override
  String get eligiblePositionsLabel => 'Eligible Positions';

  @override
  String get createPositionsFirstHint =>
      'Create positions first to assign eligibility.';

  @override
  String scheduleDatesTitle(String name) {
    return 'Schedule Dates — $name';
  }

  @override
  String get unavailableDates => 'Unavailable Dates';

  @override
  String get selectUnavailableDates => 'Select Unavailable Dates';

  @override
  String get addDates => 'Add Dates';

  @override
  String get noUnavailableDates => 'No unavailable dates.';

  @override
  String removeUnavailabilityTooltip(String date) {
    return 'Remove unavailability $date';
  }

  @override
  String get preAssignments => 'Pre-Assignments';

  @override
  String get selectPreAssignmentDates => 'Select Pre-Assignment Dates';

  @override
  String get assignDates => 'Assign Dates';

  @override
  String get noPreAssignments => 'No pre-assignments.';

  @override
  String removePreAssignmentTooltip(String date) {
    return 'Remove pre-assignment $date';
  }

  @override
  String get previousMonthTooltip => 'Previous month';

  @override
  String get nextMonthTooltip => 'Next month';

  @override
  String addCountButton(int count) {
    return 'Add ($count)';
  }

  @override
  String get bulkStaffInvite => 'Bulk Staff Invite';

  @override
  String get numberOfDoctorsLabel => 'Number of Doctors (1–100)';

  @override
  String get enterNumberBetween1And100 => 'Enter a number between 1 and 100';

  @override
  String get generate => 'Generate';

  @override
  String get invitationTokenCopied => 'Invitation token copied.';

  @override
  String get singleUseInvitation => 'Single-use invitation';

  @override
  String singleUseInvitationFor(String name) {
    return 'Single-use invitation for $name';
  }

  @override
  String bulkInvitationUses(int count) {
    return 'Bulk invitation · $count uses';
  }

  @override
  String get staffInvitationCreated => 'Staff Invitation Created';

  @override
  String get saveOrCopyTokenHint =>
      'Save or copy this token now — it is shown only once.';

  @override
  String get copyToken => 'Copy Token';

  @override
  String linkUserTitle(String name) {
    return 'Link User — $name';
  }

  @override
  String get noRegisteredDoctorAccounts =>
      'No registered doctor accounts found.';

  @override
  String currentlyOnDoctorCard(String name) {
    return 'Currently on: $name';
  }

  @override
  String get awaitingPublication => 'Awaiting Publication';

  @override
  String get currentMonth => 'Current Month';

  @override
  String get retry => 'Retry';

  @override
  String get weekendBadge => 'Weekend';

  @override
  String get assignedDoctorFallback => 'Assigned Doctor';

  @override
  String get departmentRequiredDashboardNotice =>
      'Select or manage a department to view schedule metrics.';

  @override
  String get totalDuties => 'Total Duties';

  @override
  String get weekendDuties => 'Weekend Duties';

  @override
  String get nextShift => 'Next Shift';

  @override
  String get noUpcomingShiftsScheduled => 'No upcoming shifts scheduled';

  @override
  String get assignedDuty => 'Assigned Duty';

  @override
  String get countdownToday => 'Today';

  @override
  String get countdownTomorrow => 'Tomorrow';

  @override
  String countdownInDays(int days) {
    return 'In $days days';
  }

  @override
  String get teamAndPositions => 'Team & Positions';

  @override
  String teamWithPrefix(String teamName) {
    return 'Team: $teamName';
  }

  @override
  String get unassignedTeam => 'Unassigned';

  @override
  String get noEligiblePositionsAssigned => 'No eligible positions assigned';

  @override
  String get upcomingShifts => 'Upcoming Shifts';

  @override
  String get upcomingShiftsEmptyHint =>
      'Your upcoming shifts for this month will appear here once published.';

  @override
  String get viewFullSchedule => 'View Full Schedule';

  @override
  String get totalMonthlyDuties => 'Total Monthly Duties';

  @override
  String get rosterHeadcount => 'Roster Headcount';

  @override
  String get todayOnDuty => 'Today on Duty';

  @override
  String get noShiftsScheduledToday => 'No shifts scheduled for today.';

  @override
  String get departmentRequiredScheduleNotice =>
      'Select or manage a department to view published schedules.';

  @override
  String get allShifts => 'All Shifts';

  @override
  String get myShifts => 'My Shifts';

  @override
  String get noPublishedSchedule => 'No Published Schedule';

  @override
  String get thisMonthFallback => 'this month';

  @override
  String noPublishedScheduleForMonth(String month) {
    return 'No schedule has been published for $month yet.';
  }

  @override
  String get noShiftsScheduled => 'No Shifts Scheduled';

  @override
  String noPersonalShiftsForMonth(String month) {
    return 'No personal shifts match this filter for $month.';
  }

  @override
  String noAssignmentsForMonth(String month) {
    return 'No assignments found for $month.';
  }

  @override
  String get showAllShifts => 'Show All Shifts';

  @override
  String get myMonthlyShifts => 'My Monthly Shifts';

  @override
  String get monthlyShifts => 'Monthly Shifts';

  @override
  String get selectPublishedMonthTooltip => 'Select published month';

  @override
  String calendarDaySemanticsLabel(String date, int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count shifts',
      one: '1 shift',
    );
    return '$date, $_temp0';
  }

  @override
  String shiftsOnDate(String date) {
    return 'Shifts on $date';
  }

  @override
  String get noShiftsAssignedForDate => 'No shifts assigned for this date.';

  @override
  String get shiftRequestsTitle => 'Shift Requests';

  @override
  String get shiftRequestsComingSoon =>
      'Unavailability & Shift-Swap Requests will be available in the next update.';

  @override
  String get markUnavailableDates => 'Mark unavailable dates';

  @override
  String get proposeShiftSwaps => 'Propose shift swaps';

  @override
  String get trackAdminApproval => 'Track admin approval';
}
