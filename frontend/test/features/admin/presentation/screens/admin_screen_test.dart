import 'dart:typed_data';
// ignore: depend_on_referenced_packages
import 'package:cross_file/cross_file.dart';
import 'package:file_picker/file_picker.dart';
import 'package:flutter/material.dart';
import 'package:frontend/features/admin/presentation/controllers/schedule_generation_controller.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:flutter_test/flutter_test.dart';
import 'package:frontend/features/admin/data/repositories/schedule_draft_repository.dart';
import 'package:frontend/features/admin/domain/models/excel_roster_diff.dart';
import 'package:frontend/features/admin/domain/models/schedule_draft.dart';
import 'package:frontend/features/admin/presentation/widgets/roster_reconciliation_dialog.dart';
import 'package:frontend/features/admin/presentation/screens/admin_screen.dart';
import 'package:frontend/features/auth/domain/models/user.dart';
import 'package:frontend/features/auth/domain/models/user_role.dart';
import 'package:frontend/features/auth/presentation/controllers/auth_controller.dart';
import 'package:frontend/features/admin/presentation/widgets/admin_hero_card.dart';
import 'package:frontend/features/admin/presentation/widgets/draft_preview_canvas.dart';
import 'package:frontend/features/admin/presentation/widgets/excel_upload_dialog.dart';
import 'package:frontend/features/admin/presentation/widgets/generation_mode_dialog.dart';
import 'package:frontend/core/network/api_exception.dart';
import 'package:frontend/features/admin/domain/models/roster_doctor.dart';
import 'package:frontend/features/admin/domain/models/roster_position.dart';
import 'package:frontend/features/admin/domain/models/roster_team.dart';
import 'package:frontend/features/admin/domain/models/schedule_summary.dart';
import 'package:frontend/features/admin/domain/models/target_month_info.dart';
import 'package:frontend/features/dashboard/data/repositories/dashboard_repository.dart';
import 'package:frontend/features/dashboard/domain/models/published_assignment.dart';
import 'package:frontend/features/dashboard/presentation/widgets/dashboard_view.dart';
import 'package:frontend/features/schedule/presentation/widgets/published_schedule_view.dart';
import 'package:frontend/features/schedule/presentation/widgets/requests_placeholder_view.dart';
import 'package:frontend/shared/widgets/bottom_nav_bar.dart';
import 'package:frontend/shared/widgets/profile_drawer.dart';

base class FakePlatformFile extends PlatformFile {
  FakePlatformFile({
    required this.name,
    this.fileSize = 1024,
  });

  @override
  final String name;
  final int fileSize;

  @override
  Uri get uri => Uri.file(name);

  @override
  XFile get xFile => XFile(name);

  @override
  int? lengthSync() => fileSize;

  @override
  Future<int?> length() async => fileSize;

  @override
  Future<Uint8List> readAsBytes() async => Uint8List(0);

  @override
  Stream<Uint8List> readAsByteStream() => const Stream.empty();
}

class FakeAdminScheduleDraftRepository implements ScheduleDraftRepository {
  ScheduleDraft? draftToReturn;
  List<int> exportBytesToReturn = [1, 2, 3];
  Object? errorToThrow;
  int getActiveDraftCallCount = 0;
  int exportExcelCallCount = 0;
  int generateFromExcelCallCount = 0;
  int generateFromRosterCallCount = 0;
  int publishScheduleDraftCallCount = 0;
  int previewExcelRosterDiffCallCount = 0;
  List<ScheduleSummary> historyToReturn = const [];

  ExcelRosterDiff? diffToReturn;
  bool? capturedSyncRoster;
  List<String>? capturedRemoveDoctorIds;
  List<String>? capturedIgnoredNewDoctors;

  @override
  Future<ScheduleDraft> generateFromExcel({
    required PlatformFile file,
    required String targetMonth,
    String? departmentId,
    String? countryCode,
    bool syncRoster = false,
    List<String>? removeDoctorIds,
    List<String>? ignoredNewDoctors,
  }) async {
    generateFromExcelCallCount++;
    capturedSyncRoster = syncRoster;
    capturedRemoveDoctorIds = removeDoctorIds;
    capturedIgnoredNewDoctors = ignoredNewDoctors;
    if (errorToThrow != null) throw errorToThrow!;
    return draftToReturn ?? _createSampleDraft();
  }

  @override
  Future<ExcelRosterDiff> previewExcelRosterDiff({
    required PlatformFile file,
    required String targetMonth,
    String? departmentId,
    String? countryCode,
  }) async {
    previewExcelRosterDiffCallCount++;
    if (errorToThrow != null) throw errorToThrow!;
    return diffToReturn ?? const ExcelRosterDiff(hasExistingRoster: false);
  }

  @override
  Future<ScheduleDraft?> getActiveDraft({
    required String targetMonth,
    String? departmentId,
  }) async {
    getActiveDraftCallCount++;
    if (errorToThrow != null) throw errorToThrow!;
    return draftToReturn;
  }

  String? capturedDraftId;

  @override
  Future<List<int>> exportExcel({
    required String draftId,
  }) async {
    exportExcelCallCount++;
    capturedDraftId = draftId;
    return exportBytesToReturn;
  }

  @override
  Future<ScheduleDraft> generateFromRoster({
    required String targetMonth,
    String? departmentId,
    String? countryCode,
  }) async {
    generateFromRosterCallCount++;
    if (errorToThrow != null) throw errorToThrow!;
    return draftToReturn ?? _createSampleDraft();
  }

  @override
  Future<List<ScheduleSummary>> fetchScheduleHistory({String? departmentId}) async {
    return historyToReturn;
  }

  @override
  Future<TargetMonthInfo> fetchTargetMonthInfo({String? departmentId}) async {
    return const TargetMonthInfo(nextTargetMonth: '2026-11');
  }

  @override
  Future<ScheduleDraft> publishScheduleDraft({required String draftId}) async {
    publishScheduleDraftCallCount++;
    if (errorToThrow != null) throw errorToThrow!;
    return draftToReturn ?? _createSampleDraft();
  }

  static ScheduleDraft _createSampleDraft() {
    return ScheduleDraft(
      id: 'draft-101',
      departmentId: 'dept-er',
      targetMonth: '2026-11',
      sourceFilename: 'november_roster.xlsx',
      totalDuties: 28,
      solverStatus: 'OPTIMAL',
      status: 'draft',
      assignments: const [
        ScheduleAssignment(
          date: '2026-11-01',
          dayName: 'Sunday',
          doctorName: 'Dr. Gregory House',
          doctorEmail: 'house@hospital.org',
          position: 'ER',
          shift: 'Night',
        ),
      ],
      unavailabilities: const {},
      createdAt: DateTime.parse('2026-11-01T08:00:00.000Z'),
      updatedAt: DateTime.parse('2026-11-01T08:00:00.000Z'),
    );
  }
}

class FakeAdminDashboardRepository implements DashboardRepository {
  List<String> publishedMonthsToReturn = const ['2026-11'];
  List<PublishedAssignment> assignmentsToReturn = const [
    PublishedAssignment(
      id: 'assign-1',
      doctorId: 'doc-1',
      shiftId: 'shift-1',
      date: '2099-11-15',
      doctorName: 'Dr. Gregory House',
      positionId: 'pos-1',
      positionName: 'ER',
      shiftName: 'Night',
    ),
  ];
  List<RosterDoctor> rosterToReturn = const [
    RosterDoctor(
      id: 'doc-1',
      name: 'Dr. Gregory House',
      departmentId: 'dept-er',
      teamId: 'team-1',
      positionIds: [],
    ),
  ];
  List<String> doctorPositionIdsToReturn = const ['pos-1'];
  List<RosterTeam> teamsToReturn = const [
    RosterTeam(id: 'team-1', name: 'Diagnostics', departmentId: 'dept-er'),
  ];
  List<RosterPosition> positionsToReturn = const [
    RosterPosition(
      id: 'pos-1',
      name: 'ER',
      departmentId: 'dept-er',
      dutyDays: [0, 1, 2, 3, 4, 5, 6],
    ),
  ];

  @override
  Future<List<PublishedAssignment>> fetchPublishedAssignments({
    required String targetMonth,
  }) async => assignmentsToReturn;

  @override
  Future<List<RosterDoctor>> fetchDoctorRoster() async => rosterToReturn;

  @override
  Future<List<RosterTeam>> fetchTeams() async => teamsToReturn;

  @override
  Future<List<RosterPosition>> fetchPositions() async => positionsToReturn;

  @override
  Future<List<String>> fetchPublishedMonths() async => publishedMonthsToReturn;

  @override
  Future<List<String>> fetchDoctorPositionIds({
    required String doctorId,
  }) async => doctorPositionIdsToReturn;
}

void main() {
  const testAdmin = User(
    id: 'adm-101',
    email: 'admin@hospital.org',
    fullName: 'Dr. Gregory House',
    role: UserRole.departmentAdmin,
    departmentId: 'dept-er',
  );

  const testDoctor = User(
    id: 'doc-user-101',
    email: 'house@hospital.org',
    fullName: 'Dr. Gregory House',
    role: UserRole.doctor,
    departmentId: 'dept-er',
    doctorId: 'doc-1',
  );

  const testViewer = User(
    id: 'view-user-101',
    email: 'viewer@hospital.org',
    fullName: 'Hospital Viewer',
    role: UserRole.viewer,
    departmentId: 'dept-er',
  );

  Widget createWidgetUnderTest({
    User? user = testAdmin,
    ScheduleDraftRepository? repository,
    DashboardRepository? dashboardRepository,
    Future<String?> Function({
      required String fileName,
      required List<int> bytes,
    })? onSaveFile,
    Future<PlatformFile?> Function()? onPickExcelFile,
  }) {
    return ProviderScope(
      overrides: [
        currentUserProvider.overrideWithValue(user),
        scheduleDraftRepositoryProvider.overrideWithValue(
          repository ?? FakeAdminScheduleDraftRepository(),
        ),
        dashboardRepositoryProvider.overrideWithValue(
          dashboardRepository ?? FakeAdminDashboardRepository(),
        ),
      ],
      child: MaterialApp(
        home: AdminScreen(
          onSaveFile: onSaveFile ??
              ({required fileName, required bytes}) async =>
                  '/downloads/$fileName',
          onPickExcelFile: onPickExcelFile,
        ),
      ),
    );
  }

  group('AdminScreen Scaffold & Shell Tests', () {
    testWidgets('renders AppBar with branding, profile avatar, and notification icon', (tester) async {
      await tester.pumpWidget(createWidgetUnderTest());
      await tester.pumpAndSettle();

      expect(find.text('MedShift Admin'), findsOneWidget);
      expect(
        find.descendant(of: find.byType(AppBar), matching: find.byType(CircleAvatar)),
        findsOneWidget,
      );
      expect(
        find.byWidgetPredicate(
          (widget) => widget is Icon && (widget.icon == Icons.notifications_none || widget.icon == Icons.notifications_outlined || widget.icon == Icons.notifications),
        ),
        findsOneWidget,
      );
      expect(find.byType(BottomNavBar), findsOneWidget);
    });

    testWidgets('tapping circular profile avatar opens drawer showing admin full name', (tester) async {
      await tester.pumpWidget(createWidgetUnderTest());
      await tester.pumpAndSettle();

      // Initially drawer is closed
      expect(find.byType(ProfileDrawer), findsNothing);

      // Tap profile avatar in AppBar
      final avatarFinder = find.descendant(of: find.byType(AppBar), matching: find.byType(CircleAvatar));
      expect(avatarFinder, findsOneWidget);
      await tester.tap(avatarFinder);
      await tester.pumpAndSettle();

      // Drawer should now be open
      expect(find.byType(ProfileDrawer), findsOneWidget);
      expect(find.text('Dr. Gregory House'), findsOneWidget);
    });

    testWidgets('tapping bottom navigation tabs updates selected tab', (tester) async {
      await tester.pumpWidget(createWidgetUnderTest());
      await tester.pumpAndSettle();

      // Tap Schedule tab
      await tester.tap(find.text('Schedule'));
      await tester.pumpAndSettle();

      // Tap Dashboard tab
      await tester.tap(find.text('Dashboard'));
      await tester.pumpAndSettle();

      // Tap Admin tab
      await tester.tap(find.text('Admin'));
      await tester.pumpAndSettle();
    });

    testWidgets('tapping Generate Schedule button opens GenerationModeDialog', (tester) async {
      await tester.pumpWidget(createWidgetUnderTest());
      await tester.pumpAndSettle();

      expect(find.byType(GenerationModeDialog), findsNothing);

      await tester.tap(find.text('Generate Schedule'));
      await tester.pumpAndSettle();

      expect(find.byType(GenerationModeDialog), findsOneWidget);
      expect(find.text('Select Generation Mode'), findsOneWidget);
    });

    testWidgets('selecting Current Department Roster generates schedule and updates canvas and snackbar', (tester) async {
      await tester.pumpWidget(createWidgetUnderTest());
      await tester.pumpAndSettle();

      // Initially in awaiting generation state
      expect(find.text('Awaiting Generation'), findsOneWidget);
      expect(find.text('Draft Schedule Generated'), findsNothing);

      // Tap Generate Schedule on Hero Card
      await tester.tap(find.text('Generate Schedule'));
      await tester.pumpAndSettle();

      // Select Current Department Roster
      await tester.tap(find.text('Current Department Roster'));
      await tester.pumpAndSettle();

      // Draft canvas should now display the solved draft
      expect(find.text('OPTIMAL'), findsOneWidget);
      expect(find.text('Dr. Gregory House'), findsOneWidget);
      expect(find.text('Awaiting Generation'), findsNothing);

      // SnackBar should be displayed
      expect(find.text('Schedule generated from current roster'), findsOneWidget);
    });

    testWidgets('displays error SnackBar when roster generation fails', (tester) async {
      final fakeRepo = FakeAdminScheduleDraftRepository()
        ..errorToThrow = Exception("Position 'ICU' has no eligible doctors assigned.");

      await tester.pumpWidget(createWidgetUnderTest(repository: fakeRepo));
      await tester.pumpAndSettle();

      await tester.tap(find.text('Generate Schedule'));
      await tester.pumpAndSettle();

      await tester.tap(find.text('Current Department Roster'));
      await tester.pumpAndSettle();

      expect(find.text("Exception: Position 'ICU' has no eligible doctors assigned."), findsOneWidget);
    });

    testWidgets('selecting Import from Excel opens ExcelUploadDialog', (tester) async {
      await tester.pumpWidget(createWidgetUnderTest());
      await tester.pumpAndSettle();

      expect(find.byType(ExcelUploadDialog), findsNothing);

      // Tap Generate Schedule on Hero Card
      await tester.tap(find.text('Generate Schedule'));
      await tester.pumpAndSettle();

      // Select Import from Excel (.xlsx)
      await tester.tap(find.text('Import from Excel (.xlsx)'));
      await tester.pumpAndSettle();

      // ExcelUploadDialog should be displayed
      expect(find.byType(ExcelUploadDialog), findsOneWidget);
      expect(find.text('Import Schedule Workbook'), findsOneWidget);

      // Cancel Excel dialog
      await tester.tap(find.text('Cancel'));
      await tester.pumpAndSettle();

      expect(find.byType(ExcelUploadDialog), findsNothing);
    });

    testWidgets('generating from Excel with syncRoster false generates directly as one-time schedule', (tester) async {
      final fakeRepo = FakeAdminScheduleDraftRepository();
      final testFile = FakePlatformFile(name: 'november_roster.xlsx');

      await tester.pumpWidget(createWidgetUnderTest(
        repository: fakeRepo,
        onPickExcelFile: () async => testFile,
      ));
      await tester.pumpAndSettle();

      await tester.tap(find.text('Generate Schedule'));
      await tester.pumpAndSettle();

      await tester.tap(find.text('Import from Excel (.xlsx)'));
      await tester.pumpAndSettle();

      await tester.tap(find.text('Click to select .xlsx file'));
      await tester.pumpAndSettle();

      final dialogGenerateBtn = find.descendant(
        of: find.byType(ExcelUploadDialog),
        matching: find.widgetWithText(FilledButton, 'Generate Schedule'),
      );
      await tester.tap(dialogGenerateBtn);
      await tester.pumpAndSettle();

      expect(fakeRepo.generateFromExcelCallCount, equals(1));
      expect(fakeRepo.capturedSyncRoster, isFalse);
      expect(fakeRepo.capturedRemoveDoctorIds, isNull);
      expect(fakeRepo.capturedIgnoredNewDoctors, isNull);
      expect(find.text('Schedule generated from november_roster.xlsx'), findsOneWidget);
    });

    testWidgets('generating from Excel with syncRoster true and diff opens RosterReconciliationDialog and passes choices', (tester) async {
      final fakeRepo = FakeAdminScheduleDraftRepository();
      final testFile = FakePlatformFile(name: 'november_roster.xlsx');
      fakeRepo.diffToReturn = const ExcelRosterDiff(
        hasExistingRoster: true,
        missingFromExcel: [
          MissingDoctorDiffItem(id: 'doc-1', name: 'Dr. Bob Kelso'),
        ],
        newInExcel: [
          NewDoctorDiffItem(name: 'Dr. Allison Cameron', positions: ['ER']),
        ],
      );

      await tester.pumpWidget(createWidgetUnderTest(
        repository: fakeRepo,
        onPickExcelFile: () async => testFile,
      ));
      await tester.pumpAndSettle();

      await tester.tap(find.text('Generate Schedule'));
      await tester.pumpAndSettle();

      await tester.tap(find.text('Import from Excel (.xlsx)'));
      await tester.pumpAndSettle();

      await tester.tap(find.text('Click to select .xlsx file'));
      await tester.pumpAndSettle();

      await tester.tap(find.byType(CheckboxListTile));
      await tester.pumpAndSettle();

      final dialogGenerateBtn = find.descendant(
        of: find.byType(ExcelUploadDialog),
        matching: find.widgetWithText(FilledButton, 'Generate Schedule'),
      );
      await tester.tap(dialogGenerateBtn);
      await tester.pumpAndSettle();

      expect(find.byType(RosterReconciliationDialog), findsOneWidget);
      expect(fakeRepo.previewExcelRosterDiffCallCount, equals(1));

      // In RosterReconciliationDialog:
      await tester.ensureVisible(find.text('Remove').first);
      await tester.tap(find.text('Remove').first);
      await tester.pumpAndSettle();

      await tester.ensureVisible(find.text('Skip'));
      await tester.tap(find.text('Skip'));
      await tester.pumpAndSettle();

      await tester.ensureVisible(find.widgetWithText(FilledButton, 'Confirm & Generate'));
      await tester.tap(find.widgetWithText(FilledButton, 'Confirm & Generate'));
      await tester.pumpAndSettle();

      expect(fakeRepo.generateFromExcelCallCount, equals(1));
      expect(fakeRepo.capturedSyncRoster, isTrue);
      expect(fakeRepo.capturedRemoveDoctorIds, equals(['doc-1']));
      expect(fakeRepo.capturedIgnoredNewDoctors, equals(['Dr. Allison Cameron']));
      expect(find.text('Schedule generated from november_roster.xlsx'), findsOneWidget);
    });

    testWidgets('cancelling inside RosterReconciliationDialog aborts generation', (tester) async {
      final fakeRepo = FakeAdminScheduleDraftRepository();
      final testFile = FakePlatformFile(name: 'november_roster.xlsx');
      fakeRepo.diffToReturn = const ExcelRosterDiff(
        hasExistingRoster: true,
        missingFromExcel: [
          MissingDoctorDiffItem(id: 'doc-1', name: 'Dr. Bob Kelso'),
        ],
        newInExcel: [],
      );

      await tester.pumpWidget(createWidgetUnderTest(
        repository: fakeRepo,
        onPickExcelFile: () async => testFile,
      ));
      await tester.pumpAndSettle();

      await tester.tap(find.text('Generate Schedule'));
      await tester.pumpAndSettle();

      await tester.tap(find.text('Import from Excel (.xlsx)'));
      await tester.pumpAndSettle();

      await tester.tap(find.text('Click to select .xlsx file'));
      await tester.pumpAndSettle();

      await tester.tap(find.byType(CheckboxListTile));
      await tester.pumpAndSettle();

      final dialogGenerateBtn = find.descendant(
        of: find.byType(ExcelUploadDialog),
        matching: find.widgetWithText(FilledButton, 'Generate Schedule'),
      );
      await tester.tap(dialogGenerateBtn);
      await tester.pumpAndSettle();

      expect(find.byType(RosterReconciliationDialog), findsOneWidget);

      await tester.tap(find.text('Cancel'));
      await tester.pumpAndSettle();

      expect(find.byType(RosterReconciliationDialog), findsNothing);
      expect(fakeRepo.generateFromExcelCallCount, equals(0));
    });

    testWidgets('automatically loads active draft on startup for admin department and renders draft canvas', (tester) async {
      final fakeRepo = FakeAdminScheduleDraftRepository();
      fakeRepo.draftToReturn = FakeAdminScheduleDraftRepository._createSampleDraft();

      await tester.pumpWidget(createWidgetUnderTest(repository: fakeRepo));
      await tester.pumpAndSettle();

      expect(fakeRepo.getActiveDraftCallCount, equals(1));
      expect(find.text('OPTIMAL'), findsOneWidget);
      expect(find.text('Dr. Gregory House'), findsOneWidget);
      expect(find.text('Awaiting Generation'), findsNothing);
    });

    testWidgets('when no active draft exists on startup, canvas remains in awaiting generation state', (tester) async {
      final fakeRepo = FakeAdminScheduleDraftRepository();
      fakeRepo.draftToReturn = null;

      await tester.pumpWidget(createWidgetUnderTest(repository: fakeRepo));
      await tester.pumpAndSettle();

      expect(fakeRepo.getActiveDraftCallCount, equals(1));
      expect(find.text('Awaiting Generation'), findsOneWidget);
      expect(find.text('OPTIMAL'), findsNothing);
    });

    testWidgets('tapping Export to Excel on canvas invokes export draft', (tester) async {
      final fakeRepo = FakeAdminScheduleDraftRepository();
      fakeRepo.draftToReturn = FakeAdminScheduleDraftRepository._createSampleDraft();

      await tester.pumpWidget(createWidgetUnderTest(repository: fakeRepo));
      await tester.pumpAndSettle();

      final exportButtonFinder = find.widgetWithText(OutlinedButton, 'Export to Excel');
      expect(exportButtonFinder, findsOneWidget);

      await tester.ensureVisible(exportButtonFinder);
      await tester.pumpAndSettle();

      await tester.tap(exportButtonFinder);
      await tester.pumpAndSettle();

      expect(fakeRepo.exportExcelCallCount, equals(1));
      expect(fakeRepo.capturedDraftId, equals('draft-101'));
      expect(find.text('Schedule exported successfully'), findsOneWidget);
    });

    testWidgets('when active draft fetch fails with an error on startup, an error SnackBar is displayed', (tester) async {
      final fakeRepo = FakeAdminScheduleDraftRepository();
      fakeRepo.errorToThrow = const ApiException(
        type: ApiErrorType.server,
        message: 'Internal server error occurred',
        statusCode: 500,
      );

      await tester.pumpWidget(createWidgetUnderTest(repository: fakeRepo));
      await tester.pumpAndSettle();

      expect(find.text('Internal server error occurred'), findsOneWidget);
    });

    testWidgets('when Excel upload fails with error, an error SnackBar is displayed', (tester) async {
      final fakeRepo = FakeAdminScheduleDraftRepository();
      await tester.pumpWidget(createWidgetUnderTest(repository: fakeRepo));
      await tester.pumpAndSettle();

      fakeRepo.errorToThrow = const ApiException(
        type: ApiErrorType.validation,
        message: "Doctor 'Dr. Gregory House' cannot be pre-assigned on unavailable day(s): 2026-11-04",
        statusCode: 400,
      );

      final controller = ProviderScope.containerOf(tester.element(find.byType(AdminScreen)))
          .read(scheduleGenerationControllerProvider.notifier);

      await controller.generateFromExcel(
        FakePlatformFile(name: 'schedule_maker_template.xlsx'),
      );
      await tester.pumpAndSettle();

      expect(
        find.text("Doctor 'Dr. Gregory House' cannot be pre-assigned on unavailable day(s): 2026-11-04"),
        findsOneWidget,
      );
    });

    testWidgets('selecting month from popup menu loads draft for selected month', (tester) async {
      final fakeRepo = FakeAdminScheduleDraftRepository();
      fakeRepo.historyToReturn = [
        ScheduleSummary(
          id: 's-100',
          departmentId: 'dept-er',
          targetMonth: '2026-10',
          status: 'published',
          totalDuties: 28,
          solverStatus: 'OPTIMAL',
          sourceFilename: 'oct.xlsx',
          createdAt: DateTime.parse('2026-10-01T00:00:00Z'),
          updatedAt: DateTime.parse('2026-10-01T00:00:00Z'),
        ),
      ];

      await tester.pumpWidget(createWidgetUnderTest(repository: fakeRepo));
      await tester.pumpAndSettle();

      // Open popup menu on Hero Card
      await tester.tap(find.byType(PopupMenuButton<String>));
      await tester.pumpAndSettle();

      // Tap October in popup
      await tester.tap(find.text('2026-10'));
      await tester.pumpAndSettle();

      // getActiveDraft should have been called twice (startup + October selection)
      expect(fakeRepo.getActiveDraftCallCount, equals(2));
    });

    testWidgets('tapping Publish Schedule shows confirmation dialog and publishes on confirm', (tester) async {
      final fakeRepo = FakeAdminScheduleDraftRepository();
      fakeRepo.draftToReturn = FakeAdminScheduleDraftRepository._createSampleDraft();

      await tester.pumpWidget(createWidgetUnderTest(repository: fakeRepo));
      await tester.pumpAndSettle();

      final publishButtonFinder = find.widgetWithText(FilledButton, 'Publish Schedule');
      expect(publishButtonFinder, findsOneWidget);

      await tester.ensureVisible(publishButtonFinder);
      await tester.tap(publishButtonFinder);
      await tester.pumpAndSettle();

      // Dialog should be visible
      expect(find.byType(AlertDialog), findsOneWidget);
      expect(find.text('Publish Schedule'), findsNWidgets(2)); // Button + Dialog Title

      // Tap Cancel first
      await tester.tap(find.text('Cancel'));
      await tester.pumpAndSettle();
      expect(fakeRepo.publishScheduleDraftCallCount, equals(0));

      // Tap Publish button again, then Confirm
      await tester.tap(publishButtonFinder);
      await tester.pumpAndSettle();

      final confirmButtonFinder = find.descendant(
        of: find.byType(AlertDialog),
        matching: find.text('Publish'),
      );
      await tester.tap(confirmButtonFinder);
      await tester.pumpAndSettle();

      expect(fakeRepo.publishScheduleDraftCallCount, equals(1));
      expect(find.textContaining('published successfully'), findsOneWidget);
    });
  });

  group('AdminScreen Role-Aware Shell Tests', () {
    testWidgets('doctor hides Admin tab, skips admin draft calls, and opens Tab 0', (
      tester,
    ) async {
      final draftRepo = FakeAdminScheduleDraftRepository();

      await tester.pumpWidget(
        createWidgetUnderTest(
          user: testDoctor,
          repository: draftRepo,
        ),
      );
      await tester.pumpAndSettle();

      expect(find.text('Dashboard'), findsOneWidget);
      expect(find.text('Schedule'), findsOneWidget);
      expect(find.text('Requests'), findsOneWidget);
      expect(find.text('Admin'), findsNothing);
      expect(find.byType(DashboardView), findsOneWidget);
      expect(find.byType(AdminHeroCard), findsNothing);
      expect(find.byType(DraftPreviewCanvas), findsNothing);
      expect(draftRepo.getActiveDraftCallCount, equals(0));
    });

    testWidgets('viewer hides Admin tab, skips admin draft calls, and opens Tab 0', (
      tester,
    ) async {
      final draftRepo = FakeAdminScheduleDraftRepository();

      await tester.pumpWidget(
        createWidgetUnderTest(
          user: testViewer,
          repository: draftRepo,
        ),
      );
      await tester.pumpAndSettle();

      expect(find.text('Dashboard'), findsOneWidget);
      expect(find.text('Admin'), findsNothing);
      expect(find.byType(DashboardView), findsOneWidget);
      expect(find.byType(AdminHeroCard), findsNothing);
      expect(find.byType(DraftPreviewCanvas), findsNothing);
      expect(draftRepo.getActiveDraftCallCount, equals(0));
    });

    testWidgets('departmentAdmin keeps Admin tab and switches between Tab 0 and Tab 3', (
      tester,
    ) async {
      await tester.pumpWidget(createWidgetUnderTest(user: testAdmin));
      await tester.pumpAndSettle();

      expect(find.text('Admin'), findsOneWidget);
      expect(find.byType(AdminHeroCard), findsOneWidget);

      await tester.tap(find.text('Dashboard'));
      await tester.pumpAndSettle();

      expect(find.byType(DashboardView), findsOneWidget);
      expect(find.byType(AdminHeroCard), findsNothing);

      await tester.tap(find.text('Admin'));
      await tester.pumpAndSettle();

      expect(find.byType(AdminHeroCard), findsOneWidget);
      expect(find.byType(DashboardView), findsNothing);
    });

    testWidgets('View Full Schedule on Tab 0 switches to populated PublishedScheduleView on Tab 1', (
      tester,
    ) async {
      await tester.pumpWidget(createWidgetUnderTest(user: testDoctor));
      await tester.pumpAndSettle();

      await tester.ensureVisible(find.text('View Full Schedule'));
      await tester.tap(find.text('View Full Schedule'));
      await tester.pumpAndSettle();

      expect(find.byType(PublishedScheduleView), findsOneWidget);
      expect(find.text('2026-11'), findsOneWidget);
      expect(find.text('My Shifts'), findsOneWidget);
      expect(find.text('Dr. Gregory House'), findsAtLeastNWidgets(1));
    });

    testWidgets('Schedule and Requests bottom nav tabs render PublishedScheduleView and RequestsPlaceholderView', (
      tester,
    ) async {
      await tester.pumpWidget(createWidgetUnderTest(user: testViewer));
      await tester.pumpAndSettle();

      await tester.tap(find.text('Schedule'));
      await tester.pumpAndSettle();
      expect(find.byType(PublishedScheduleView), findsOneWidget);

      await tester.tap(find.text('Requests'));
      await tester.pumpAndSettle();
      expect(find.byType(RequestsPlaceholderView), findsOneWidget);
      expect(find.text('Shift Requests'), findsOneWidget);
    });
  });
}
