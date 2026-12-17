import 'dart:async';

import 'package:flutter/foundation.dart';
import 'package:flutter/widgets.dart';
import 'package:flutter_localizations/flutter_localizations.dart';
import 'package:intl/intl.dart' as intl;

import 'app_localizations_el.dart';
import 'app_localizations_en.dart';

// ignore_for_file: type=lint

/// Callers can lookup localized strings with an instance of AppLocalizations
/// returned by `AppLocalizations.of(context)`.
///
/// Applications need to include `AppLocalizations.delegate()` in their app's
/// `localizationDelegates` list, and the locales they support in the app's
/// `supportedLocales` list. For example:
///
/// ```dart
/// import 'l10n/app_localizations.dart';
///
/// return MaterialApp(
///   localizationsDelegates: AppLocalizations.localizationsDelegates,
///   supportedLocales: AppLocalizations.supportedLocales,
///   home: MyApplicationHome(),
/// );
/// ```
///
/// ## Update pubspec.yaml
///
/// Please make sure to update your pubspec.yaml to include the following
/// packages:
///
/// ```yaml
/// dependencies:
///   # Internationalization support.
///   flutter_localizations:
///     sdk: flutter
///   intl: any # Use the pinned version from flutter_localizations
///
///   # Rest of dependencies
/// ```
///
/// ## iOS Applications
///
/// iOS applications define key application metadata, including supported
/// locales, in an Info.plist file that is built into the application bundle.
/// To configure the locales supported by your app, you’ll need to edit this
/// file.
///
/// First, open your project’s ios/Runner.xcworkspace Xcode workspace file.
/// Then, in the Project Navigator, open the Info.plist file under the Runner
/// project’s Runner folder.
///
/// Next, select the Information Property List item, select Add Item from the
/// Editor menu, then select Localizations from the pop-up menu.
///
/// Select and expand the newly-created Localizations item then, for each
/// locale your application supports, add a new item and select the locale
/// you wish to add from the pop-up menu in the Value field. This list should
/// be consistent with the languages listed in the AppLocalizations.supportedLocales
/// property.
abstract class AppLocalizations {
  AppLocalizations(String locale)
    : localeName = intl.Intl.canonicalizedLocale(locale.toString());

  final String localeName;

  static AppLocalizations? of(BuildContext context) {
    return Localizations.of<AppLocalizations>(context, AppLocalizations);
  }

  static const LocalizationsDelegate<AppLocalizations> delegate =
      _AppLocalizationsDelegate();

  /// A list of this localizations delegate along with the default localizations
  /// delegates.
  ///
  /// Returns a list of localizations delegates containing this delegate along with
  /// GlobalMaterialLocalizations.delegate, GlobalCupertinoLocalizations.delegate,
  /// and GlobalWidgetsLocalizations.delegate.
  ///
  /// Additional delegates can be added by appending to this list in
  /// MaterialApp. This list does not have to be used at all if a custom list
  /// of delegates is preferred or required.
  static const List<LocalizationsDelegate<dynamic>> localizationsDelegates =
      <LocalizationsDelegate<dynamic>>[
        delegate,
        GlobalMaterialLocalizations.delegate,
        GlobalCupertinoLocalizations.delegate,
        GlobalWidgetsLocalizations.delegate,
      ];

  /// A list of this localizations delegate's supported locales.
  static const List<Locale> supportedLocales = <Locale>[
    Locale('el'),
    Locale('en'),
  ];

  /// No description provided for @appTitle.
  ///
  /// In en, this message translates to:
  /// **'EV-Imeria'**
  String get appTitle;

  /// No description provided for @language.
  ///
  /// In en, this message translates to:
  /// **'Language'**
  String get language;

  /// No description provided for @englishShort.
  ///
  /// In en, this message translates to:
  /// **'EN'**
  String get englishShort;

  /// No description provided for @greekShort.
  ///
  /// In en, this message translates to:
  /// **'ΕΛ'**
  String get greekShort;

  /// No description provided for @weekdayMon.
  ///
  /// In en, this message translates to:
  /// **'Mon'**
  String get weekdayMon;

  /// No description provided for @weekdayTue.
  ///
  /// In en, this message translates to:
  /// **'Tue'**
  String get weekdayTue;

  /// No description provided for @weekdayWed.
  ///
  /// In en, this message translates to:
  /// **'Wed'**
  String get weekdayWed;

  /// No description provided for @weekdayThu.
  ///
  /// In en, this message translates to:
  /// **'Thu'**
  String get weekdayThu;

  /// No description provided for @weekdayFri.
  ///
  /// In en, this message translates to:
  /// **'Fri'**
  String get weekdayFri;

  /// No description provided for @weekdaySat.
  ///
  /// In en, this message translates to:
  /// **'Sat'**
  String get weekdaySat;

  /// No description provided for @weekdaySun.
  ///
  /// In en, this message translates to:
  /// **'Sun'**
  String get weekdaySun;

  /// No description provided for @roleSuperAdmin.
  ///
  /// In en, this message translates to:
  /// **'Super Admin'**
  String get roleSuperAdmin;

  /// No description provided for @roleDepartmentAdmin.
  ///
  /// In en, this message translates to:
  /// **'Department Admin'**
  String get roleDepartmentAdmin;

  /// No description provided for @roleDoctor.
  ///
  /// In en, this message translates to:
  /// **'Doctor'**
  String get roleDoctor;

  /// No description provided for @roleViewer.
  ///
  /// In en, this message translates to:
  /// **'Viewer'**
  String get roleViewer;

  /// No description provided for @guest.
  ///
  /// In en, this message translates to:
  /// **'Guest'**
  String get guest;

  /// No description provided for @notSignedIn.
  ///
  /// In en, this message translates to:
  /// **'Not signed in'**
  String get notSignedIn;

  /// No description provided for @roleLabel.
  ///
  /// In en, this message translates to:
  /// **'Role'**
  String get roleLabel;

  /// No description provided for @darkMode.
  ///
  /// In en, this message translates to:
  /// **'Dark Mode'**
  String get darkMode;

  /// No description provided for @logOut.
  ///
  /// In en, this message translates to:
  /// **'Log Out'**
  String get logOut;

  /// No description provided for @navDashboard.
  ///
  /// In en, this message translates to:
  /// **'Dashboard'**
  String get navDashboard;

  /// No description provided for @navSchedule.
  ///
  /// In en, this message translates to:
  /// **'Schedule'**
  String get navSchedule;

  /// No description provided for @navRequests.
  ///
  /// In en, this message translates to:
  /// **'Requests'**
  String get navRequests;

  /// No description provided for @navAdmin.
  ///
  /// In en, this message translates to:
  /// **'Admin'**
  String get navAdmin;

  /// No description provided for @brandTitle.
  ///
  /// In en, this message translates to:
  /// **'EV-Imeria'**
  String get brandTitle;

  /// No description provided for @adminBrandTitle.
  ///
  /// In en, this message translates to:
  /// **'EV-Imeria Admin'**
  String get adminBrandTitle;

  /// No description provided for @clinicalSchedulingSubtitle.
  ///
  /// In en, this message translates to:
  /// **'Clinical Scheduling & Management'**
  String get clinicalSchedulingSubtitle;

  /// No description provided for @emailLabel.
  ///
  /// In en, this message translates to:
  /// **'Email'**
  String get emailLabel;

  /// No description provided for @emailRequired.
  ///
  /// In en, this message translates to:
  /// **'Email is required'**
  String get emailRequired;

  /// No description provided for @emailInvalid.
  ///
  /// In en, this message translates to:
  /// **'Please enter a valid email address'**
  String get emailInvalid;

  /// No description provided for @passwordLabel.
  ///
  /// In en, this message translates to:
  /// **'Password'**
  String get passwordLabel;

  /// No description provided for @passwordRequired.
  ///
  /// In en, this message translates to:
  /// **'Password is required'**
  String get passwordRequired;

  /// No description provided for @staffLogin.
  ///
  /// In en, this message translates to:
  /// **'Staff Login'**
  String get staffLogin;

  /// No description provided for @forgotPassword.
  ///
  /// In en, this message translates to:
  /// **'Forgot Password?'**
  String get forgotPassword;

  /// No description provided for @passwordResetTitle.
  ///
  /// In en, this message translates to:
  /// **'Password Reset'**
  String get passwordResetTitle;

  /// No description provided for @passwordResetComingSoon.
  ///
  /// In en, this message translates to:
  /// **'Password reset is coming soon.'**
  String get passwordResetComingSoon;

  /// No description provided for @ok.
  ///
  /// In en, this message translates to:
  /// **'OK'**
  String get ok;

  /// No description provided for @loginToDashboard.
  ///
  /// In en, this message translates to:
  /// **'Login to Dashboard'**
  String get loginToDashboard;

  /// No description provided for @newStaffMember.
  ///
  /// In en, this message translates to:
  /// **'New staff member?'**
  String get newStaffMember;

  /// No description provided for @completeOnboarding.
  ///
  /// In en, this message translates to:
  /// **'Complete Onboarding Registration'**
  String get completeOnboarding;

  /// No description provided for @completeRegistration.
  ///
  /// In en, this message translates to:
  /// **'Complete Registration'**
  String get completeRegistration;

  /// No description provided for @invitationTokenLabel.
  ///
  /// In en, this message translates to:
  /// **'Invitation token'**
  String get invitationTokenLabel;

  /// No description provided for @invitationTokenRequired.
  ///
  /// In en, this message translates to:
  /// **'Invitation token is required'**
  String get invitationTokenRequired;

  /// No description provided for @firstNameLabel.
  ///
  /// In en, this message translates to:
  /// **'First Name'**
  String get firstNameLabel;

  /// No description provided for @firstNameRequired.
  ///
  /// In en, this message translates to:
  /// **'First name is required'**
  String get firstNameRequired;

  /// No description provided for @lastNameLabel.
  ///
  /// In en, this message translates to:
  /// **'Last Name'**
  String get lastNameLabel;

  /// No description provided for @lastNameRequired.
  ///
  /// In en, this message translates to:
  /// **'Last name is required'**
  String get lastNameRequired;

  /// No description provided for @passwordMinLength.
  ///
  /// In en, this message translates to:
  /// **'Password must be at least 8 characters'**
  String get passwordMinLength;

  /// No description provided for @activateAccount.
  ///
  /// In en, this message translates to:
  /// **'Activate Account'**
  String get activateAccount;

  /// No description provided for @accountActivatedSuccess.
  ///
  /// In en, this message translates to:
  /// **'Account activated successfully! Please sign in.'**
  String get accountActivatedSuccess;

  /// No description provided for @alreadyHaveAccount.
  ///
  /// In en, this message translates to:
  /// **'Already have an active account?'**
  String get alreadyHaveAccount;

  /// No description provided for @signInToDashboard.
  ///
  /// In en, this message translates to:
  /// **'Sign in to Dashboard'**
  String get signInToDashboard;

  /// No description provided for @fallbackDashboardTitle.
  ///
  /// In en, this message translates to:
  /// **'Dashboard'**
  String get fallbackDashboardTitle;

  /// No description provided for @authenticatedAs.
  ///
  /// In en, this message translates to:
  /// **'Authenticated: {name}'**
  String authenticatedAs(String name);

  /// No description provided for @draft.
  ///
  /// In en, this message translates to:
  /// **'Draft'**
  String get draft;

  /// No description provided for @published.
  ///
  /// In en, this message translates to:
  /// **'Published'**
  String get published;

  /// No description provided for @selectTargetMonth.
  ///
  /// In en, this message translates to:
  /// **'Select target month'**
  String get selectTargetMonth;

  /// No description provided for @heroDescription.
  ///
  /// In en, this message translates to:
  /// **'Algorithm is primed with all staff requests, leave approvals, and coverage requirements. Generation runs in the background and updates automatically.'**
  String get heroDescription;

  /// No description provided for @generateSchedule.
  ///
  /// In en, this message translates to:
  /// **'Generate Schedule'**
  String get generateSchedule;

  /// No description provided for @manageRoster.
  ///
  /// In en, this message translates to:
  /// **'Manage Roster'**
  String get manageRoster;

  /// No description provided for @scheduleDueDate.
  ///
  /// In en, this message translates to:
  /// **'Schedule Due Date'**
  String get scheduleDueDate;

  /// No description provided for @daysLeftCount.
  ///
  /// In en, this message translates to:
  /// **'{count, plural, =1{1 Day Left} other{{count} Days Left}}'**
  String daysLeftCount(int count);

  /// No description provided for @pendingApprovals.
  ///
  /// In en, this message translates to:
  /// **'Pending Approvals'**
  String get pendingApprovals;

  /// No description provided for @actionRequiredBeforeSolve.
  ///
  /// In en, this message translates to:
  /// **'Action required before solve'**
  String get actionRequiredBeforeSolve;

  /// No description provided for @staffPoolAndCapacity.
  ///
  /// In en, this message translates to:
  /// **'Staff Pool & Capacity'**
  String get staffPoolAndCapacity;

  /// No description provided for @doctorsCountLabel.
  ///
  /// In en, this message translates to:
  /// **'{count, plural, =1{1 Doctor} other{{count} Doctors}}'**
  String doctorsCountLabel(int count);

  /// No description provided for @shiftsToAssignCount.
  ///
  /// In en, this message translates to:
  /// **'{count, plural, =1{1 Shift to Assign} other{{count} Shifts to Assign}}'**
  String shiftsToAssignCount(int count);

  /// No description provided for @coverageBottlenecks.
  ///
  /// In en, this message translates to:
  /// **'Coverage Bottlenecks'**
  String get coverageBottlenecks;

  /// No description provided for @tightDaysCount.
  ///
  /// In en, this message translates to:
  /// **'{count, plural, =1{1 Tight Day} other{{count} Tight Days}}'**
  String tightDaysCount(int count);

  /// No description provided for @previewRosterDiffFailed.
  ///
  /// In en, this message translates to:
  /// **'Failed to preview roster diff: {error}'**
  String previewRosterDiffFailed(String error);

  /// No description provided for @saveScheduleDialogTitle.
  ///
  /// In en, this message translates to:
  /// **'Save Schedule'**
  String get saveScheduleDialogTitle;

  /// No description provided for @scheduleExportedSuccess.
  ///
  /// In en, this message translates to:
  /// **'Schedule exported successfully'**
  String get scheduleExportedSuccess;

  /// No description provided for @publishScheduleTitle.
  ///
  /// In en, this message translates to:
  /// **'Publish Schedule'**
  String get publishScheduleTitle;

  /// No description provided for @publishScheduleConfirmMessage.
  ///
  /// In en, this message translates to:
  /// **'Are you sure you want to publish the schedule for {month}? Once published, assignments will be visible to all staff.'**
  String publishScheduleConfirmMessage(String month);

  /// No description provided for @cancel.
  ///
  /// In en, this message translates to:
  /// **'Cancel'**
  String get cancel;

  /// No description provided for @publish.
  ///
  /// In en, this message translates to:
  /// **'Publish'**
  String get publish;

  /// No description provided for @schedulePublishedForMonth.
  ///
  /// In en, this message translates to:
  /// **'Schedule for {month} published successfully.'**
  String schedulePublishedForMonth(String month);

  /// No description provided for @currentRosterSourceLabel.
  ///
  /// In en, this message translates to:
  /// **'current roster'**
  String get currentRosterSourceLabel;

  /// No description provided for @scheduleGeneratedFrom.
  ///
  /// In en, this message translates to:
  /// **'Schedule generated from {source}'**
  String scheduleGeneratedFrom(String source);

  /// No description provided for @dismissError.
  ///
  /// In en, this message translates to:
  /// **'Dismiss error'**
  String get dismissError;

  /// No description provided for @draftPreviewCanvas.
  ///
  /// In en, this message translates to:
  /// **'Draft Preview Canvas'**
  String get draftPreviewCanvas;

  /// No description provided for @calendarViewTooltip.
  ///
  /// In en, this message translates to:
  /// **'Calendar View'**
  String get calendarViewTooltip;

  /// No description provided for @tableViewTooltip.
  ///
  /// In en, this message translates to:
  /// **'Table View'**
  String get tableViewTooltip;

  /// No description provided for @draftScheduleGenerated.
  ///
  /// In en, this message translates to:
  /// **'Draft Schedule Generated'**
  String get draftScheduleGenerated;

  /// No description provided for @awaitingGeneration.
  ///
  /// In en, this message translates to:
  /// **'Awaiting Generation'**
  String get awaitingGeneration;

  /// No description provided for @awaitingGenerationSubtitle.
  ///
  /// In en, this message translates to:
  /// **'Click \"Generate Schedule\" above or import an Excel spreadsheet to produce optimized monthly assignments.'**
  String get awaitingGenerationSubtitle;

  /// No description provided for @generatingScheduleInBackground.
  ///
  /// In en, this message translates to:
  /// **'Generating schedule in the background... ({elapsedSeconds}s elapsed)'**
  String generatingScheduleInBackground(int elapsedSeconds);

  /// No description provided for @oneTimeExportOnlyTooltip.
  ///
  /// In en, this message translates to:
  /// **'One-time Excel schedules are for export only'**
  String get oneTimeExportOnlyTooltip;

  /// No description provided for @scheduleAlreadyPublishedTooltip.
  ///
  /// In en, this message translates to:
  /// **'Schedule is already published'**
  String get scheduleAlreadyPublishedTooltip;

  /// No description provided for @exportToExcel.
  ///
  /// In en, this message translates to:
  /// **'Export to Excel'**
  String get exportToExcel;

  /// No description provided for @optimalSolverTooltip.
  ///
  /// In en, this message translates to:
  /// **'Mathematically optimal schedule within solver tolerance.'**
  String get optimalSolverTooltip;

  /// No description provided for @feasibleSolverTooltip.
  ///
  /// In en, this message translates to:
  /// **'Valid schedule returned early after reaching the solver plateau or time limit.'**
  String get feasibleSolverTooltip;

  /// No description provided for @dutiesCount.
  ///
  /// In en, this message translates to:
  /// **'{count, plural, =1{1 Duty} other{{count} Duties}}'**
  String dutiesCount(int count);

  /// No description provided for @noShiftAssignmentsFound.
  ///
  /// In en, this message translates to:
  /// **'No shift assignments found'**
  String get noShiftAssignmentsFound;

  /// No description provided for @columnDate.
  ///
  /// In en, this message translates to:
  /// **'Date'**
  String get columnDate;

  /// No description provided for @columnDay.
  ///
  /// In en, this message translates to:
  /// **'Day'**
  String get columnDay;

  /// No description provided for @columnDoctor.
  ///
  /// In en, this message translates to:
  /// **'Doctor'**
  String get columnDoctor;

  /// No description provided for @columnPosition.
  ///
  /// In en, this message translates to:
  /// **'Position'**
  String get columnPosition;

  /// No description provided for @columnShift.
  ///
  /// In en, this message translates to:
  /// **'Shift'**
  String get columnShift;

  /// No description provided for @assignmentsForDate.
  ///
  /// In en, this message translates to:
  /// **'Assignments for {date}'**
  String assignmentsForDate(String date);

  /// No description provided for @noShiftsForDate.
  ///
  /// In en, this message translates to:
  /// **'No shifts assigned for this date'**
  String get noShiftsForDate;

  /// No description provided for @assignmentSubtitle.
  ///
  /// In en, this message translates to:
  /// **'{position} • {shift} Shift'**
  String assignmentSubtitle(String position, String shift);

  /// No description provided for @selectGenerationMode.
  ///
  /// In en, this message translates to:
  /// **'Select Generation Mode'**
  String get selectGenerationMode;

  /// No description provided for @currentDepartmentRoster.
  ///
  /// In en, this message translates to:
  /// **'Current Department Roster'**
  String get currentDepartmentRoster;

  /// No description provided for @currentRosterDescription.
  ///
  /// In en, this message translates to:
  /// **'Generate using in-app doctors and approved unavailabilities.'**
  String get currentRosterDescription;

  /// No description provided for @importFromExcel.
  ///
  /// In en, this message translates to:
  /// **'Import from Excel (.xlsx)'**
  String get importFromExcel;

  /// No description provided for @importFromExcelDescription.
  ///
  /// In en, this message translates to:
  /// **'Upload a workbook containing doctor rosters and unavailabilities.'**
  String get importFromExcelDescription;

  /// No description provided for @importScheduleWorkbook.
  ///
  /// In en, this message translates to:
  /// **'Import Schedule Workbook'**
  String get importScheduleWorkbook;

  /// No description provided for @excelUploadSubtitle.
  ///
  /// In en, this message translates to:
  /// **'Select an Excel (.xlsx) file containing doctor rosters and unavailabilities.'**
  String get excelUploadSubtitle;

  /// No description provided for @clickToSelectXlsx.
  ///
  /// In en, this message translates to:
  /// **'Click to select .xlsx file'**
  String get clickToSelectXlsx;

  /// No description provided for @syncRosterCheckboxTitle.
  ///
  /// In en, this message translates to:
  /// **'Sync department roster with this spreadsheet'**
  String get syncRosterCheckboxTitle;

  /// No description provided for @syncRosterCheckboxSubtitle.
  ///
  /// In en, this message translates to:
  /// **'Update your department permanent roster from this file. When unchecked, creates a one-time export schedule.'**
  String get syncRosterCheckboxSubtitle;

  /// No description provided for @reconcileRosterChanges.
  ///
  /// In en, this message translates to:
  /// **'Reconcile Roster Changes'**
  String get reconcileRosterChanges;

  /// No description provided for @reconcileRosterIntro.
  ///
  /// In en, this message translates to:
  /// **'We detected roster differences between the spreadsheet and your department database. Choose how to handle each doctor below before generating the schedule:'**
  String get reconcileRosterIntro;

  /// No description provided for @confirmAndGenerate.
  ///
  /// In en, this message translates to:
  /// **'Confirm & Generate'**
  String get confirmAndGenerate;

  /// No description provided for @missingFromSpreadsheetCount.
  ///
  /// In en, this message translates to:
  /// **'Missing from Spreadsheet ({count})'**
  String missingFromSpreadsheetCount(int count);

  /// No description provided for @missingDoctorsHelp.
  ///
  /// In en, this message translates to:
  /// **'These doctors exist in your department database but were not found in the spreadsheet. Choose whether to keep them in the roster or remove them.'**
  String get missingDoctorsHelp;

  /// No description provided for @teamWithName.
  ///
  /// In en, this message translates to:
  /// **'Team {teamName}'**
  String teamWithName(String teamName);

  /// No description provided for @teamless.
  ///
  /// In en, this message translates to:
  /// **'Teamless'**
  String get teamless;

  /// No description provided for @keep.
  ///
  /// In en, this message translates to:
  /// **'Keep'**
  String get keep;

  /// No description provided for @remove.
  ///
  /// In en, this message translates to:
  /// **'Remove'**
  String get remove;

  /// No description provided for @newInSpreadsheetCount.
  ///
  /// In en, this message translates to:
  /// **'New in Spreadsheet ({count})'**
  String newInSpreadsheetCount(int count);

  /// No description provided for @newDoctorsHelp.
  ///
  /// In en, this message translates to:
  /// **'These doctors were found in the spreadsheet but are not yet in your department. Choose whether to add them to your roster or skip them.'**
  String get newDoctorsHelp;

  /// No description provided for @add.
  ///
  /// In en, this message translates to:
  /// **'Add'**
  String get add;

  /// No description provided for @skip.
  ///
  /// In en, this message translates to:
  /// **'Skip'**
  String get skip;

  /// No description provided for @departmentRoster.
  ///
  /// In en, this message translates to:
  /// **'Department Roster'**
  String get departmentRoster;

  /// No description provided for @refreshRosterTooltip.
  ///
  /// In en, this message translates to:
  /// **'Refresh roster'**
  String get refreshRosterTooltip;

  /// No description provided for @positionsCountLabel.
  ///
  /// In en, this message translates to:
  /// **'{count, plural, =1{1 Position} other{{count} Positions}}'**
  String positionsCountLabel(int count);

  /// No description provided for @shiftsCountLabel.
  ///
  /// In en, this message translates to:
  /// **'{count, plural, =1{1 Shift} other{{count} Shifts}}'**
  String shiftsCountLabel(int count);

  /// No description provided for @teamsCountLabel.
  ///
  /// In en, this message translates to:
  /// **'{count, plural, =1{1 Team} other{{count} Teams}}'**
  String teamsCountLabel(int count);

  /// No description provided for @doctorsSectionTitle.
  ///
  /// In en, this message translates to:
  /// **'Doctors'**
  String get doctorsSectionTitle;

  /// No description provided for @addDoctor.
  ///
  /// In en, this message translates to:
  /// **'Add Doctor'**
  String get addDoctor;

  /// No description provided for @bulkInvite.
  ///
  /// In en, this message translates to:
  /// **'Bulk Invite'**
  String get bulkInvite;

  /// No description provided for @noDoctorsAddedEmpty.
  ///
  /// In en, this message translates to:
  /// **'No doctors added to this department yet.'**
  String get noDoctorsAddedEmpty;

  /// No description provided for @positionsAndShiftsSectionTitle.
  ///
  /// In en, this message translates to:
  /// **'Positions & Shifts'**
  String get positionsAndShiftsSectionTitle;

  /// No description provided for @addPosition.
  ///
  /// In en, this message translates to:
  /// **'Add Position'**
  String get addPosition;

  /// No description provided for @noPositionsAddedEmpty.
  ///
  /// In en, this message translates to:
  /// **'Add a position to define shifts and duty days.'**
  String get noPositionsAddedEmpty;

  /// No description provided for @teamsSectionTitle.
  ///
  /// In en, this message translates to:
  /// **'Teams'**
  String get teamsSectionTitle;

  /// No description provided for @addTeam.
  ///
  /// In en, this message translates to:
  /// **'Add Team'**
  String get addTeam;

  /// No description provided for @noTeamsAddedEmpty.
  ///
  /// In en, this message translates to:
  /// **'No teams yet. Doctors without a team are scheduled individually.'**
  String get noTeamsAddedEmpty;

  /// No description provided for @activeAccount.
  ///
  /// In en, this message translates to:
  /// **'Active Account'**
  String get activeAccount;

  /// No description provided for @invitePending.
  ///
  /// In en, this message translates to:
  /// **'Invite Pending'**
  String get invitePending;

  /// No description provided for @revoke.
  ///
  /// In en, this message translates to:
  /// **'Revoke'**
  String get revoke;

  /// No description provided for @noAccount.
  ///
  /// In en, this message translates to:
  /// **'No Account'**
  String get noAccount;

  /// No description provided for @invite.
  ///
  /// In en, this message translates to:
  /// **'Invite'**
  String get invite;

  /// No description provided for @linkUser.
  ///
  /// In en, this message translates to:
  /// **'Link User'**
  String get linkUser;

  /// No description provided for @bulkInviteUsedLabel.
  ///
  /// In en, this message translates to:
  /// **'Bulk Invite: {used}/{max} used'**
  String bulkInviteUsedLabel(int used, int max);

  /// No description provided for @revokeBulkInvitationTooltip.
  ///
  /// In en, this message translates to:
  /// **'Revoke bulk invitation'**
  String get revokeBulkInvitationTooltip;

  /// No description provided for @noTeam.
  ///
  /// In en, this message translates to:
  /// **'No Team'**
  String get noTeam;

  /// No description provided for @noPositionsAssigned.
  ///
  /// In en, this message translates to:
  /// **'No positions assigned'**
  String get noPositionsAssigned;

  /// No description provided for @datesButton.
  ///
  /// In en, this message translates to:
  /// **'Dates'**
  String get datesButton;

  /// No description provided for @noShiftsConfigured.
  ///
  /// In en, this message translates to:
  /// **'No shifts configured'**
  String get noShiftsConfigured;

  /// No description provided for @shiftDoctorsLabel.
  ///
  /// In en, this message translates to:
  /// **'{count} doc(s)'**
  String shiftDoctorsLabel(int count);

  /// No description provided for @dayOffSuffix.
  ///
  /// In en, this message translates to:
  /// **' · Day off'**
  String get dayOffSuffix;

  /// No description provided for @addShift.
  ///
  /// In en, this message translates to:
  /// **'Add Shift'**
  String get addShift;

  /// No description provided for @teamDoctorsCount.
  ///
  /// In en, this message translates to:
  /// **'{count, plural, =1{1 doctor} other{{count} doctors}}'**
  String teamDoctorsCount(int count);

  /// No description provided for @editNameTooltip.
  ///
  /// In en, this message translates to:
  /// **'Edit {name}'**
  String editNameTooltip(String name);

  /// No description provided for @deleteNameTooltip.
  ///
  /// In en, this message translates to:
  /// **'Delete {name}'**
  String deleteNameTooltip(String name);

  /// No description provided for @renameNameTooltip.
  ///
  /// In en, this message translates to:
  /// **'Rename {name}'**
  String renameNameTooltip(String name);

  /// No description provided for @teamDoctorsModalTitle.
  ///
  /// In en, this message translates to:
  /// **'{teamName} — Doctors'**
  String teamDoctorsModalTitle(String teamName);

  /// No description provided for @teamCreated.
  ///
  /// In en, this message translates to:
  /// **'Team created.'**
  String get teamCreated;

  /// No description provided for @teamUpdated.
  ///
  /// In en, this message translates to:
  /// **'Team updated.'**
  String get teamUpdated;

  /// No description provided for @teamDeleted.
  ///
  /// In en, this message translates to:
  /// **'Team deleted.'**
  String get teamDeleted;

  /// No description provided for @positionCreated.
  ///
  /// In en, this message translates to:
  /// **'Position created.'**
  String get positionCreated;

  /// No description provided for @positionUpdated.
  ///
  /// In en, this message translates to:
  /// **'Position updated.'**
  String get positionUpdated;

  /// No description provided for @positionDeleted.
  ///
  /// In en, this message translates to:
  /// **'Position deleted.'**
  String get positionDeleted;

  /// No description provided for @shiftCreated.
  ///
  /// In en, this message translates to:
  /// **'Shift created.'**
  String get shiftCreated;

  /// No description provided for @shiftUpdated.
  ///
  /// In en, this message translates to:
  /// **'Shift updated.'**
  String get shiftUpdated;

  /// No description provided for @shiftDeleted.
  ///
  /// In en, this message translates to:
  /// **'Shift deleted.'**
  String get shiftDeleted;

  /// No description provided for @doctorAdded.
  ///
  /// In en, this message translates to:
  /// **'Doctor added.'**
  String get doctorAdded;

  /// No description provided for @doctorUpdated.
  ///
  /// In en, this message translates to:
  /// **'Doctor updated.'**
  String get doctorUpdated;

  /// No description provided for @doctorRemoved.
  ///
  /// In en, this message translates to:
  /// **'Doctor removed.'**
  String get doctorRemoved;

  /// No description provided for @invitationRevoked.
  ///
  /// In en, this message translates to:
  /// **'Invitation revoked.'**
  String get invitationRevoked;

  /// No description provided for @accountLinked.
  ///
  /// In en, this message translates to:
  /// **'Account linked.'**
  String get accountLinked;

  /// No description provided for @removeDoctorTitle.
  ///
  /// In en, this message translates to:
  /// **'Remove Doctor'**
  String get removeDoctorTitle;

  /// No description provided for @removeDoctorConfirmMessage.
  ///
  /// In en, this message translates to:
  /// **'Remove \"{name}\" from the department roster? Any linked user account remains active.'**
  String removeDoctorConfirmMessage(String name);

  /// No description provided for @deletePositionTitle.
  ///
  /// In en, this message translates to:
  /// **'Delete Position'**
  String get deletePositionTitle;

  /// No description provided for @deletePositionConfirmMessage.
  ///
  /// In en, this message translates to:
  /// **'Delete \"{name}\"? This also removes its shifts, doctor eligibility links, and upcoming pre-assignments.'**
  String deletePositionConfirmMessage(String name);

  /// No description provided for @deleteShiftTitle.
  ///
  /// In en, this message translates to:
  /// **'Delete Shift'**
  String get deleteShiftTitle;

  /// No description provided for @deleteShiftConfirmMessage.
  ///
  /// In en, this message translates to:
  /// **'Delete \"{name}\"? Upcoming pre-assignments for this shift will also be removed.'**
  String deleteShiftConfirmMessage(String name);

  /// No description provided for @deleteTeamTitle.
  ///
  /// In en, this message translates to:
  /// **'Delete Team'**
  String get deleteTeamTitle;

  /// No description provided for @deleteTeamConfirmMessage.
  ///
  /// In en, this message translates to:
  /// **'Delete \"{name}\"? Assigned doctors will remain active without a team.'**
  String deleteTeamConfirmMessage(String name);

  /// No description provided for @save.
  ///
  /// In en, this message translates to:
  /// **'Save'**
  String get save;

  /// No description provided for @delete.
  ///
  /// In en, this message translates to:
  /// **'Delete'**
  String get delete;

  /// No description provided for @close.
  ///
  /// In en, this message translates to:
  /// **'Close'**
  String get close;

  /// No description provided for @done.
  ///
  /// In en, this message translates to:
  /// **'Done'**
  String get done;

  /// No description provided for @fieldRequired.
  ///
  /// In en, this message translates to:
  /// **'Required'**
  String get fieldRequired;

  /// No description provided for @renameTeam.
  ///
  /// In en, this message translates to:
  /// **'Rename Team'**
  String get renameTeam;

  /// No description provided for @teamNameLabel.
  ///
  /// In en, this message translates to:
  /// **'Team Name'**
  String get teamNameLabel;

  /// No description provided for @teamNameHint.
  ///
  /// In en, this message translates to:
  /// **'e.g. Cardiology Alpha'**
  String get teamNameHint;

  /// No description provided for @teamDoctorsTitle.
  ///
  /// In en, this message translates to:
  /// **'Team Doctors'**
  String get teamDoctorsTitle;

  /// No description provided for @editTeamDoctors.
  ///
  /// In en, this message translates to:
  /// **'Edit Team Doctors'**
  String get editTeamDoctors;

  /// No description provided for @editPosition.
  ///
  /// In en, this message translates to:
  /// **'Edit Position'**
  String get editPosition;

  /// No description provided for @positionNameLabel.
  ///
  /// In en, this message translates to:
  /// **'Position Name'**
  String get positionNameLabel;

  /// No description provided for @positionNameHint.
  ///
  /// In en, this message translates to:
  /// **'e.g. Emergency Room'**
  String get positionNameHint;

  /// No description provided for @activeDutyDays.
  ///
  /// In en, this message translates to:
  /// **'Active Duty Days'**
  String get activeDutyDays;

  /// No description provided for @selectAtLeastOneDutyDay.
  ///
  /// In en, this message translates to:
  /// **'Select at least one duty day.'**
  String get selectAtLeastOneDutyDay;

  /// No description provided for @eligibleDoctorsTitle.
  ///
  /// In en, this message translates to:
  /// **'Eligible Doctors'**
  String get eligibleDoctorsTitle;

  /// No description provided for @editEligibleDoctors.
  ///
  /// In en, this message translates to:
  /// **'Edit Eligible Doctors'**
  String get editEligibleDoctors;

  /// No description provided for @noDoctorsInRosterYet.
  ///
  /// In en, this message translates to:
  /// **'No doctors in roster yet.'**
  String get noDoctorsInRosterYet;

  /// No description provided for @editShift.
  ///
  /// In en, this message translates to:
  /// **'Edit Shift'**
  String get editShift;

  /// No description provided for @shiftNameLabel.
  ///
  /// In en, this message translates to:
  /// **'Shift Name'**
  String get shiftNameLabel;

  /// No description provided for @shiftNameHint.
  ///
  /// In en, this message translates to:
  /// **'e.g. Night'**
  String get shiftNameHint;

  /// No description provided for @doctorsPerShiftLabel.
  ///
  /// In en, this message translates to:
  /// **'Doctors Per Shift'**
  String get doctorsPerShiftLabel;

  /// No description provided for @enterWholeNumberMinOne.
  ///
  /// In en, this message translates to:
  /// **'Enter a whole number >= 1'**
  String get enterWholeNumberMinOne;

  /// No description provided for @grantsDayOff.
  ///
  /// In en, this message translates to:
  /// **'Grants Day Off'**
  String get grantsDayOff;

  /// No description provided for @grantsDayOffSubtitle.
  ///
  /// In en, this message translates to:
  /// **'Doctor receives next day off'**
  String get grantsDayOffSubtitle;

  /// No description provided for @editDoctor.
  ///
  /// In en, this message translates to:
  /// **'Edit Doctor'**
  String get editDoctor;

  /// No description provided for @doctorNameLabel.
  ///
  /// In en, this message translates to:
  /// **'Doctor Name'**
  String get doctorNameLabel;

  /// No description provided for @doctorNameHint.
  ///
  /// In en, this message translates to:
  /// **'e.g. Dr. Panos'**
  String get doctorNameHint;

  /// No description provided for @teamFieldLabel.
  ///
  /// In en, this message translates to:
  /// **'Team'**
  String get teamFieldLabel;

  /// No description provided for @trainee.
  ///
  /// In en, this message translates to:
  /// **'Trainee'**
  String get trainee;

  /// No description provided for @traineeSubtitle.
  ///
  /// In en, this message translates to:
  /// **'Must be paired with a non-trainee on every shift'**
  String get traineeSubtitle;

  /// No description provided for @eligiblePositionsLabel.
  ///
  /// In en, this message translates to:
  /// **'Eligible Positions'**
  String get eligiblePositionsLabel;

  /// No description provided for @createPositionsFirstHint.
  ///
  /// In en, this message translates to:
  /// **'Create positions first to assign eligibility.'**
  String get createPositionsFirstHint;

  /// No description provided for @scheduleDatesTitle.
  ///
  /// In en, this message translates to:
  /// **'Schedule Dates — {name}'**
  String scheduleDatesTitle(String name);

  /// No description provided for @unavailableDates.
  ///
  /// In en, this message translates to:
  /// **'Unavailable Dates'**
  String get unavailableDates;

  /// No description provided for @selectUnavailableDates.
  ///
  /// In en, this message translates to:
  /// **'Select Unavailable Dates'**
  String get selectUnavailableDates;

  /// No description provided for @addDates.
  ///
  /// In en, this message translates to:
  /// **'Add Dates'**
  String get addDates;

  /// No description provided for @noUnavailableDates.
  ///
  /// In en, this message translates to:
  /// **'No unavailable dates.'**
  String get noUnavailableDates;

  /// No description provided for @removeUnavailabilityTooltip.
  ///
  /// In en, this message translates to:
  /// **'Remove unavailability {date}'**
  String removeUnavailabilityTooltip(String date);

  /// No description provided for @preAssignments.
  ///
  /// In en, this message translates to:
  /// **'Pre-Assignments'**
  String get preAssignments;

  /// No description provided for @selectPreAssignmentDates.
  ///
  /// In en, this message translates to:
  /// **'Select Pre-Assignment Dates'**
  String get selectPreAssignmentDates;

  /// No description provided for @assignDates.
  ///
  /// In en, this message translates to:
  /// **'Assign Dates'**
  String get assignDates;

  /// No description provided for @noPreAssignments.
  ///
  /// In en, this message translates to:
  /// **'No pre-assignments.'**
  String get noPreAssignments;

  /// No description provided for @removePreAssignmentTooltip.
  ///
  /// In en, this message translates to:
  /// **'Remove pre-assignment {date}'**
  String removePreAssignmentTooltip(String date);

  /// No description provided for @previousMonthTooltip.
  ///
  /// In en, this message translates to:
  /// **'Previous month'**
  String get previousMonthTooltip;

  /// No description provided for @nextMonthTooltip.
  ///
  /// In en, this message translates to:
  /// **'Next month'**
  String get nextMonthTooltip;

  /// No description provided for @addCountButton.
  ///
  /// In en, this message translates to:
  /// **'Add ({count})'**
  String addCountButton(int count);

  /// No description provided for @bulkStaffInvite.
  ///
  /// In en, this message translates to:
  /// **'Bulk Staff Invite'**
  String get bulkStaffInvite;

  /// No description provided for @numberOfDoctorsLabel.
  ///
  /// In en, this message translates to:
  /// **'Number of Doctors (1–100)'**
  String get numberOfDoctorsLabel;

  /// No description provided for @enterNumberBetween1And100.
  ///
  /// In en, this message translates to:
  /// **'Enter a number between 1 and 100'**
  String get enterNumberBetween1And100;

  /// No description provided for @generate.
  ///
  /// In en, this message translates to:
  /// **'Generate'**
  String get generate;

  /// No description provided for @invitationTokenCopied.
  ///
  /// In en, this message translates to:
  /// **'Invitation token copied.'**
  String get invitationTokenCopied;

  /// No description provided for @singleUseInvitation.
  ///
  /// In en, this message translates to:
  /// **'Single-use invitation'**
  String get singleUseInvitation;

  /// No description provided for @singleUseInvitationFor.
  ///
  /// In en, this message translates to:
  /// **'Single-use invitation for {name}'**
  String singleUseInvitationFor(String name);

  /// No description provided for @bulkInvitationUses.
  ///
  /// In en, this message translates to:
  /// **'Bulk invitation · {count} uses'**
  String bulkInvitationUses(int count);

  /// No description provided for @staffInvitationCreated.
  ///
  /// In en, this message translates to:
  /// **'Staff Invitation Created'**
  String get staffInvitationCreated;

  /// No description provided for @saveOrCopyTokenHint.
  ///
  /// In en, this message translates to:
  /// **'Save or copy this token now — it is shown only once.'**
  String get saveOrCopyTokenHint;

  /// No description provided for @copyToken.
  ///
  /// In en, this message translates to:
  /// **'Copy Token'**
  String get copyToken;

  /// No description provided for @linkUserTitle.
  ///
  /// In en, this message translates to:
  /// **'Link User — {name}'**
  String linkUserTitle(String name);

  /// No description provided for @noRegisteredDoctorAccounts.
  ///
  /// In en, this message translates to:
  /// **'No registered doctor accounts found.'**
  String get noRegisteredDoctorAccounts;

  /// No description provided for @currentlyOnDoctorCard.
  ///
  /// In en, this message translates to:
  /// **'Currently on: {name}'**
  String currentlyOnDoctorCard(String name);

  /// No description provided for @awaitingPublication.
  ///
  /// In en, this message translates to:
  /// **'Awaiting Publication'**
  String get awaitingPublication;

  /// No description provided for @currentMonth.
  ///
  /// In en, this message translates to:
  /// **'Current Month'**
  String get currentMonth;

  /// No description provided for @retry.
  ///
  /// In en, this message translates to:
  /// **'Retry'**
  String get retry;

  /// No description provided for @weekendBadge.
  ///
  /// In en, this message translates to:
  /// **'Weekend'**
  String get weekendBadge;

  /// No description provided for @assignedDoctorFallback.
  ///
  /// In en, this message translates to:
  /// **'Assigned Doctor'**
  String get assignedDoctorFallback;

  /// No description provided for @departmentRequiredDashboardNotice.
  ///
  /// In en, this message translates to:
  /// **'Select or manage a department to view schedule metrics.'**
  String get departmentRequiredDashboardNotice;

  /// No description provided for @totalDuties.
  ///
  /// In en, this message translates to:
  /// **'Total Duties'**
  String get totalDuties;

  /// No description provided for @weekendDuties.
  ///
  /// In en, this message translates to:
  /// **'Weekend Duties'**
  String get weekendDuties;

  /// No description provided for @nextShift.
  ///
  /// In en, this message translates to:
  /// **'Next Shift'**
  String get nextShift;

  /// No description provided for @noUpcomingShiftsScheduled.
  ///
  /// In en, this message translates to:
  /// **'No upcoming shifts scheduled'**
  String get noUpcomingShiftsScheduled;

  /// No description provided for @assignedDuty.
  ///
  /// In en, this message translates to:
  /// **'Assigned Duty'**
  String get assignedDuty;

  /// No description provided for @countdownToday.
  ///
  /// In en, this message translates to:
  /// **'Today'**
  String get countdownToday;

  /// No description provided for @countdownTomorrow.
  ///
  /// In en, this message translates to:
  /// **'Tomorrow'**
  String get countdownTomorrow;

  /// No description provided for @countdownInDays.
  ///
  /// In en, this message translates to:
  /// **'In {days} days'**
  String countdownInDays(int days);

  /// No description provided for @teamAndPositions.
  ///
  /// In en, this message translates to:
  /// **'Team & Positions'**
  String get teamAndPositions;

  /// No description provided for @teamWithPrefix.
  ///
  /// In en, this message translates to:
  /// **'Team: {teamName}'**
  String teamWithPrefix(String teamName);

  /// No description provided for @unassignedTeam.
  ///
  /// In en, this message translates to:
  /// **'Unassigned'**
  String get unassignedTeam;

  /// No description provided for @noEligiblePositionsAssigned.
  ///
  /// In en, this message translates to:
  /// **'No eligible positions assigned'**
  String get noEligiblePositionsAssigned;

  /// No description provided for @upcomingShifts.
  ///
  /// In en, this message translates to:
  /// **'Upcoming Shifts'**
  String get upcomingShifts;

  /// No description provided for @upcomingShiftsEmptyHint.
  ///
  /// In en, this message translates to:
  /// **'Your upcoming shifts for this month will appear here once published.'**
  String get upcomingShiftsEmptyHint;

  /// No description provided for @viewFullSchedule.
  ///
  /// In en, this message translates to:
  /// **'View Full Schedule'**
  String get viewFullSchedule;

  /// No description provided for @totalMonthlyDuties.
  ///
  /// In en, this message translates to:
  /// **'Total Monthly Duties'**
  String get totalMonthlyDuties;

  /// No description provided for @rosterHeadcount.
  ///
  /// In en, this message translates to:
  /// **'Roster Headcount'**
  String get rosterHeadcount;

  /// No description provided for @todayOnDuty.
  ///
  /// In en, this message translates to:
  /// **'Today on Duty'**
  String get todayOnDuty;

  /// No description provided for @noShiftsScheduledToday.
  ///
  /// In en, this message translates to:
  /// **'No shifts scheduled for today.'**
  String get noShiftsScheduledToday;

  /// No description provided for @departmentRequiredScheduleNotice.
  ///
  /// In en, this message translates to:
  /// **'Select or manage a department to view published schedules.'**
  String get departmentRequiredScheduleNotice;

  /// No description provided for @allShifts.
  ///
  /// In en, this message translates to:
  /// **'All Shifts'**
  String get allShifts;

  /// No description provided for @myShifts.
  ///
  /// In en, this message translates to:
  /// **'My Shifts'**
  String get myShifts;

  /// No description provided for @noPublishedSchedule.
  ///
  /// In en, this message translates to:
  /// **'No Published Schedule'**
  String get noPublishedSchedule;

  /// No description provided for @thisMonthFallback.
  ///
  /// In en, this message translates to:
  /// **'this month'**
  String get thisMonthFallback;

  /// No description provided for @noPublishedScheduleForMonth.
  ///
  /// In en, this message translates to:
  /// **'No schedule has been published for {month} yet.'**
  String noPublishedScheduleForMonth(String month);

  /// No description provided for @noShiftsScheduled.
  ///
  /// In en, this message translates to:
  /// **'No Shifts Scheduled'**
  String get noShiftsScheduled;

  /// No description provided for @noPersonalShiftsForMonth.
  ///
  /// In en, this message translates to:
  /// **'No personal shifts match this filter for {month}.'**
  String noPersonalShiftsForMonth(String month);

  /// No description provided for @noAssignmentsForMonth.
  ///
  /// In en, this message translates to:
  /// **'No assignments found for {month}.'**
  String noAssignmentsForMonth(String month);

  /// No description provided for @showAllShifts.
  ///
  /// In en, this message translates to:
  /// **'Show All Shifts'**
  String get showAllShifts;

  /// No description provided for @myMonthlyShifts.
  ///
  /// In en, this message translates to:
  /// **'My Monthly Shifts'**
  String get myMonthlyShifts;

  /// No description provided for @monthlyShifts.
  ///
  /// In en, this message translates to:
  /// **'Monthly Shifts'**
  String get monthlyShifts;

  /// No description provided for @selectPublishedMonthTooltip.
  ///
  /// In en, this message translates to:
  /// **'Select published month'**
  String get selectPublishedMonthTooltip;

  /// No description provided for @calendarDaySemanticsLabel.
  ///
  /// In en, this message translates to:
  /// **'{date}, {count, plural, =1{1 shift} other{{count} shifts}}'**
  String calendarDaySemanticsLabel(String date, int count);

  /// No description provided for @shiftsOnDate.
  ///
  /// In en, this message translates to:
  /// **'Shifts on {date}'**
  String shiftsOnDate(String date);

  /// No description provided for @noShiftsAssignedForDate.
  ///
  /// In en, this message translates to:
  /// **'No shifts assigned for this date.'**
  String get noShiftsAssignedForDate;

  /// No description provided for @shiftRequestsTitle.
  ///
  /// In en, this message translates to:
  /// **'Shift Requests'**
  String get shiftRequestsTitle;

  /// No description provided for @shiftRequestsComingSoon.
  ///
  /// In en, this message translates to:
  /// **'Unavailability & Shift-Swap Requests will be available in the next update.'**
  String get shiftRequestsComingSoon;

  /// No description provided for @markUnavailableDates.
  ///
  /// In en, this message translates to:
  /// **'Mark unavailable dates'**
  String get markUnavailableDates;

  /// No description provided for @proposeShiftSwaps.
  ///
  /// In en, this message translates to:
  /// **'Propose shift swaps'**
  String get proposeShiftSwaps;

  /// No description provided for @trackAdminApproval.
  ///
  /// In en, this message translates to:
  /// **'Track admin approval'**
  String get trackAdminApproval;
}

class _AppLocalizationsDelegate
    extends LocalizationsDelegate<AppLocalizations> {
  const _AppLocalizationsDelegate();

  @override
  Future<AppLocalizations> load(Locale locale) {
    return SynchronousFuture<AppLocalizations>(lookupAppLocalizations(locale));
  }

  @override
  bool isSupported(Locale locale) =>
      <String>['el', 'en'].contains(locale.languageCode);

  @override
  bool shouldReload(_AppLocalizationsDelegate old) => false;
}

AppLocalizations lookupAppLocalizations(Locale locale) {
  // Lookup logic when only language code is specified.
  switch (locale.languageCode) {
    case 'el':
      return AppLocalizationsEl();
    case 'en':
      return AppLocalizationsEn();
  }

  throw FlutterError(
    'AppLocalizations.delegate failed to load unsupported locale "$locale". This is likely '
    'an issue with the localizations generation tool. Please file an issue '
    'on GitHub with a reproducible sample app and the gen-l10n configuration '
    'that was used.',
  );
}
