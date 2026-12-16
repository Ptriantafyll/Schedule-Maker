import 'dart:typed_data';
// ignore: depend_on_referenced_packages
import 'package:cross_file/cross_file.dart';
import 'package:file_picker/file_picker.dart';
import 'package:flutter/material.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:flutter_test/flutter_test.dart';
import 'package:frontend/core/network/api_exception.dart';
import 'package:frontend/features/admin/data/repositories/schedule_draft_repository.dart';
import 'package:frontend/features/admin/domain/models/excel_roster_diff.dart';
import 'package:frontend/features/admin/domain/models/schedule_draft.dart';
import 'package:frontend/features/admin/domain/models/schedule_generation_job.dart';
import 'package:frontend/features/admin/domain/models/schedule_summary.dart';
import 'package:frontend/features/admin/domain/models/target_month_info.dart';
import 'package:frontend/features/admin/presentation/widgets/admin_view.dart';
import 'package:frontend/features/admin/presentation/widgets/draft_preview_canvas.dart';
import 'package:frontend/features/admin/presentation/widgets/excel_upload_dialog.dart';
import 'package:frontend/features/admin/presentation/widgets/generation_mode_dialog.dart';
import 'package:frontend/features/admin/presentation/widgets/roster_reconciliation_dialog.dart';
import 'package:frontend/features/admin/presentation/controllers/schedule_generation_controller.dart';
import 'package:frontend/features/auth/domain/models/user.dart';
import 'package:frontend/features/auth/domain/models/user_role.dart';
import 'package:frontend/features/auth/presentation/controllers/auth_controller.dart';
import 'package:frontend/l10n/l10n.dart';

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

class FakeAdminViewScheduleDraftRepository implements ScheduleDraftRepository {
  ScheduleDraft? draftToReturn;
  ScheduleGenerationJob? initialJobToReturn;
  ScheduleGenerationJob? activeJobToReturn;
  final List<ScheduleGenerationJob> pollJobResponses = [];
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
  String? capturedDraftId;

  ScheduleGenerationJob _completedJob({
    required String mode,
    required String sourceFilename,
  }) {
    final draft = draftToReturn ?? _createSampleDraft();
    return ScheduleGenerationJob(
      id: 'job-101',
      departmentId: draft.departmentId,
      targetMonth: draft.targetMonth,
      mode: mode,
      sourceFilename: sourceFilename,
      status: 'succeeded',
      draftId: draft.id,
      draft: draft,
      createdAt: draft.createdAt,
      completedAt: draft.createdAt,
    );
  }

  @override
  Future<ScheduleGenerationJob> generateFromExcel({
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
    return initialJobToReturn ??
        _completedJob(mode: 'excel', sourceFilename: file.name);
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

  @override
  Future<List<int>> exportExcel({required String draftId}) async {
    exportExcelCallCount++;
    capturedDraftId = draftId;
    return exportBytesToReturn;
  }

  @override
  Future<ScheduleGenerationJob> generateFromRoster({
    required String targetMonth,
    String? departmentId,
    String? countryCode,
  }) async {
    generateFromRosterCallCount++;
    if (errorToThrow != null) throw errorToThrow!;
    return initialJobToReturn ??
        _completedJob(
          mode: 'roster',
          sourceFilename: 'Current Department Roster',
        );
  }

  @override
  Future<ScheduleGenerationJob> getGenerationJob({required String jobId}) async {
    if (errorToThrow != null) throw errorToThrow!;
    if (pollJobResponses.isNotEmpty) {
      return pollJobResponses.removeAt(0);
    }
    return _completedJob(
      mode: 'roster',
      sourceFilename: 'Current Department Roster',
    );
  }

  @override
  Future<ScheduleGenerationJob?> getActiveGenerationJob({
    required String targetMonth,
    String? departmentId,
  }) async {
    if (errorToThrow != null) throw errorToThrow!;
    return activeJobToReturn;
  }

  @override
  Future<List<ScheduleSummary>> fetchScheduleHistory({
    String? departmentId,
  }) async => historyToReturn;

  @override
  Future<TargetMonthInfo> fetchTargetMonthInfo({
    String? departmentId,
  }) async => const TargetMonthInfo(nextTargetMonth: '2026-11');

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

void main() {
  const testAdmin = User(
    id: 'adm-101',
    email: 'admin@hospital.org',
    fullName: 'Dr. Gregory House',
    role: UserRole.departmentAdmin,
    departmentId: 'dept-er',
  );

  ProviderContainer createContainer({
    User? user = testAdmin,
    ScheduleDraftRepository? repository,
  }) {
    final container = ProviderContainer(
      overrides: [
        currentUserProvider.overrideWithValue(user),
        scheduleDraftRepositoryProvider.overrideWithValue(
          repository ?? FakeAdminViewScheduleDraftRepository(),
        ),
        scheduleGenerationPollIntervalProvider.overrideWithValue(
          const Duration(milliseconds: 20),
        ),
      ],
    );
    addTearDown(container.dispose);
    return container;
  }

  Widget wrapInApp({
    required ProviderContainer container,
    required Widget child,
    Locale? locale,
  }) {
    return UncontrolledProviderScope(
      key: locale == null ? null : ValueKey(locale),
      container: container,
      child: MaterialApp(
        locale: locale,
        supportedLocales: AppLocalizations.supportedLocales,
        localizationsDelegates: AppLocalizations.localizationsDelegates,
        home: Scaffold(body: child),
      ),
    );
  }

  group('AdminView Tests', () {
    testWidgets(
      'automatically loads active draft on startup and skips redundant reload on remount',
      (tester) async {
        final fakeRepo = FakeAdminViewScheduleDraftRepository()
          ..draftToReturn =
              FakeAdminViewScheduleDraftRepository._createSampleDraft();
        final container = createContainer(repository: fakeRepo);

        await tester.pumpWidget(
          wrapInApp(container: container, child: const AdminView()),
        );
        await tester.pumpAndSettle();

        expect(fakeRepo.getActiveDraftCallCount, equals(1));
        expect(find.text('OPTIMAL'), findsOneWidget);
        expect(find.text('Dr. Gregory House'), findsOneWidget);
        expect(find.text('Awaiting Generation'), findsNothing);

        // Simulate switching away from Admin tab and back within same ProviderContainer
        await tester.pumpWidget(
          wrapInApp(container: container, child: const SizedBox.shrink()),
        );
        await tester.pumpAndSettle();

        await tester.pumpWidget(
          wrapInApp(container: container, child: const AdminView()),
        );
        await tester.pumpAndSettle();

        expect(fakeRepo.getActiveDraftCallCount, equals(1));
        expect(find.text('OPTIMAL'), findsOneWidget);
      },
    );

    testWidgets('when no active draft exists on startup, canvas remains in awaiting generation state', (
      tester,
    ) async {
      final fakeRepo = FakeAdminViewScheduleDraftRepository()
        ..draftToReturn = null;
      final container = createContainer(repository: fakeRepo);

      await tester.pumpWidget(
        wrapInApp(container: container, child: const AdminView()),
      );
      await tester.pumpAndSettle();

      expect(fakeRepo.getActiveDraftCallCount, equals(1));
      expect(find.text('Awaiting Generation'), findsOneWidget);
      expect(find.text('OPTIMAL'), findsNothing);
    });

    testWidgets('when active draft fetch fails with an error on startup, an error SnackBar is displayed', (
      tester,
    ) async {
      final fakeRepo = FakeAdminViewScheduleDraftRepository()
        ..errorToThrow = const ApiException(
          type: ApiErrorType.server,
          message: 'Internal server error occurred',
          statusCode: 500,
        );
      final container = createContainer(repository: fakeRepo);

      await tester.pumpWidget(
        wrapInApp(container: container, child: const AdminView()),
      );
      await tester.pumpAndSettle();

      expect(find.text('Internal server error occurred'), findsOneWidget);
    });

    testWidgets('selecting month from popup menu loads draft for selected month', (
      tester,
    ) async {
      final fakeRepo = FakeAdminViewScheduleDraftRepository()
        ..historyToReturn = [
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
      final container = createContainer(repository: fakeRepo);

      await tester.pumpWidget(
        wrapInApp(container: container, child: const AdminView()),
      );
      await tester.pumpAndSettle();

      await tester.tap(find.byType(PopupMenuButton<String>));
      await tester.pumpAndSettle();

      await tester.tap(find.text('2026-10'));
      await tester.pumpAndSettle();

      expect(fakeRepo.getActiveDraftCallCount, equals(2));
    });

    testWidgets('tapping Generate Schedule button opens GenerationModeDialog', (
      tester,
    ) async {
      final container = createContainer();
      await tester.pumpWidget(
        wrapInApp(container: container, child: const AdminView()),
      );
      await tester.pumpAndSettle();

      expect(find.byType(GenerationModeDialog), findsNothing);

      await tester.tap(find.text('Generate Schedule'));
      await tester.pumpAndSettle();

      expect(find.byType(GenerationModeDialog), findsOneWidget);
      expect(find.text('Select Generation Mode'), findsOneWidget);
    });

    testWidgets(
      'selecting Current Department Roster generates schedule and updates canvas and snackbar',
      (tester) async {
        final container = createContainer();
        await tester.pumpWidget(
          wrapInApp(container: container, child: const AdminView()),
        );
        await tester.pumpAndSettle();

        expect(find.text('Awaiting Generation'), findsOneWidget);

        await tester.tap(find.text('Generate Schedule'));
        await tester.pumpAndSettle();

        await tester.tap(find.text('Current Department Roster'));
        await tester.pumpAndSettle();

        expect(find.text('OPTIMAL'), findsOneWidget);
        expect(find.text('Dr. Gregory House'), findsOneWidget);
        expect(find.text('Awaiting Generation'), findsNothing);
        expect(
          find.text('Schedule generated from current roster'),
          findsOneWidget,
        );
      },
    );

    testWidgets('displays error SnackBar when roster generation fails', (
      tester,
    ) async {
      final fakeRepo = FakeAdminViewScheduleDraftRepository();
      final container = createContainer(repository: fakeRepo);

      await tester.pumpWidget(
        wrapInApp(container: container, child: const AdminView()),
      );
      await tester.pumpAndSettle();

      fakeRepo.errorToThrow = Exception(
        "Position 'ICU' has no eligible doctors assigned.",
      );

      await tester.tap(find.text('Generate Schedule'));
      await tester.pumpAndSettle();

      await tester.tap(find.text('Current Department Roster'));
      await tester.pumpAndSettle();

      expect(
        find.text("Exception: Position 'ICU' has no eligible doctors assigned."),
        findsOneWidget,
      );
    });

    testWidgets('selecting Import from Excel opens ExcelUploadDialog', (
      tester,
    ) async {
      final container = createContainer();
      await tester.pumpWidget(
        wrapInApp(container: container, child: const AdminView()),
      );
      await tester.pumpAndSettle();

      await tester.tap(find.text('Generate Schedule'));
      await tester.pumpAndSettle();

      await tester.tap(find.text('Import from Excel (.xlsx)'));
      await tester.pumpAndSettle();

      expect(find.byType(ExcelUploadDialog), findsOneWidget);
      expect(find.text('Import Schedule Workbook'), findsOneWidget);

      await tester.tap(find.text('Cancel'));
      await tester.pumpAndSettle();

      expect(find.byType(ExcelUploadDialog), findsNothing);
    });

    testWidgets(
      'generating from Excel with syncRoster false generates directly as one-time schedule',
      (tester) async {
        final fakeRepo = FakeAdminViewScheduleDraftRepository();
        final testFile = FakePlatformFile(name: 'november_roster.xlsx');
        final container = createContainer(repository: fakeRepo);

        await tester.pumpWidget(
          wrapInApp(
            container: container,
            child: AdminView(onPickExcelFile: () async => testFile),
          ),
        );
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
        expect(
          find.text('Schedule generated from november_roster.xlsx'),
          findsOneWidget,
        );
      },
    );

    testWidgets(
      'generating from Excel with syncRoster true and diff opens RosterReconciliationDialog and passes choices',
      (tester) async {
        final fakeRepo = FakeAdminViewScheduleDraftRepository()
          ..diffToReturn = const ExcelRosterDiff(
            hasExistingRoster: true,
            missingFromExcel: [
              MissingDoctorDiffItem(id: 'doc-1', name: 'Dr. Bob Kelso'),
            ],
            newInExcel: [
              NewDoctorDiffItem(name: 'Dr. Allison Cameron', positions: ['ER']),
            ],
          );
        final testFile = FakePlatformFile(name: 'november_roster.xlsx');
        final container = createContainer(repository: fakeRepo);

        await tester.pumpWidget(
          wrapInApp(
            container: container,
            child: AdminView(onPickExcelFile: () async => testFile),
          ),
        );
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

        await tester.ensureVisible(find.text('Remove').first);
        await tester.tap(find.text('Remove').first);
        await tester.pumpAndSettle();

        await tester.ensureVisible(find.text('Skip'));
        await tester.tap(find.text('Skip'));
        await tester.pumpAndSettle();

        await tester.ensureVisible(
          find.widgetWithText(FilledButton, 'Confirm & Generate'),
        );
        await tester.tap(find.widgetWithText(FilledButton, 'Confirm & Generate'));
        await tester.pumpAndSettle();

        expect(fakeRepo.generateFromExcelCallCount, equals(1));
        expect(fakeRepo.capturedSyncRoster, isTrue);
        expect(fakeRepo.capturedRemoveDoctorIds, equals(['doc-1']));
        expect(
          fakeRepo.capturedIgnoredNewDoctors,
          equals(['Dr. Allison Cameron']),
        );
        expect(
          find.text('Schedule generated from november_roster.xlsx'),
          findsOneWidget,
        );
      },
    );

    testWidgets(
      'cancelling inside RosterReconciliationDialog aborts generation',
      (tester) async {
        final fakeRepo = FakeAdminViewScheduleDraftRepository()
          ..diffToReturn = const ExcelRosterDiff(
            hasExistingRoster: true,
            missingFromExcel: [
              MissingDoctorDiffItem(id: 'doc-1', name: 'Dr. Bob Kelso'),
            ],
            newInExcel: [],
          );
        final testFile = FakePlatformFile(name: 'november_roster.xlsx');
        final container = createContainer(repository: fakeRepo);

        await tester.pumpWidget(
          wrapInApp(
            container: container,
            child: AdminView(onPickExcelFile: () async => testFile),
          ),
        );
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
      },
    );

    testWidgets('when Excel upload fails with error, an error SnackBar is displayed', (
      tester,
    ) async {
      final fakeRepo = FakeAdminViewScheduleDraftRepository();
      final container = createContainer(repository: fakeRepo);

      await tester.pumpWidget(
        wrapInApp(container: container, child: const AdminView()),
      );
      await tester.pumpAndSettle();

      fakeRepo.errorToThrow = const ApiException(
        type: ApiErrorType.validation,
        message:
            "Doctor 'Dr. Gregory House' cannot be pre-assigned on unavailable day(s): 2026-11-04",
        statusCode: 400,
      );

      await container
          .read(scheduleGenerationControllerProvider.notifier)
          .generateFromExcel(FakePlatformFile(name: 'schedule_maker_template.xlsx'));
      await tester.pumpAndSettle();

      expect(
        find.text(
          "Doctor 'Dr. Gregory House' cannot be pre-assigned on unavailable day(s): 2026-11-04",
        ),
        findsOneWidget,
      );
    });

    testWidgets('tapping Export to Excel on canvas invokes export draft', (
      tester,
    ) async {
      final fakeRepo = FakeAdminViewScheduleDraftRepository()
        ..draftToReturn =
            FakeAdminViewScheduleDraftRepository._createSampleDraft();
      final container = createContainer(repository: fakeRepo);

      await tester.pumpWidget(
        wrapInApp(
          container: container,
          child: AdminView(
            onSaveFile: ({required fileName, required bytes}) async =>
                '/downloads/$fileName',
          ),
        ),
      );
      await tester.pumpAndSettle();

      final exportButtonFinder = find.widgetWithText(
        OutlinedButton,
        'Export to Excel',
      );
      expect(exportButtonFinder, findsOneWidget);

      await tester.ensureVisible(exportButtonFinder);
      await tester.pumpAndSettle();

      await tester.tap(exportButtonFinder);
      await tester.pumpAndSettle();

      expect(fakeRepo.exportExcelCallCount, equals(1));
      expect(fakeRepo.capturedDraftId, equals('draft-101'));
      expect(find.text('Schedule exported successfully'), findsOneWidget);
    });

    testWidgets(
      'tapping Publish Schedule shows confirmation dialog and publishes on confirm',
      (tester) async {
        final fakeRepo = FakeAdminViewScheduleDraftRepository()
          ..draftToReturn =
              FakeAdminViewScheduleDraftRepository._createSampleDraft();
        final container = createContainer(repository: fakeRepo);

        await tester.pumpWidget(
          wrapInApp(container: container, child: const AdminView()),
        );
        await tester.pumpAndSettle();

        final publishButtonFinder = find.widgetWithText(
          FilledButton,
          'Publish Schedule',
        );
        expect(publishButtonFinder, findsOneWidget);

        await tester.ensureVisible(publishButtonFinder);
        await tester.tap(publishButtonFinder);
        await tester.pumpAndSettle();

        expect(find.byType(AlertDialog), findsOneWidget);
        expect(find.text('Publish Schedule'), findsNWidgets(2));

        await tester.tap(find.text('Cancel'));
        await tester.pumpAndSettle();
        expect(fakeRepo.publishScheduleDraftCallCount, equals(0));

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

        // Greek publish dialog & confirmation snackbar
        final elContainer = createContainer(
          repository: FakeAdminViewScheduleDraftRepository()
            ..draftToReturn =
                FakeAdminViewScheduleDraftRepository._createSampleDraft(),
        );
        await tester.pumpWidget(
          wrapInApp(
            container: elContainer,
            locale: const Locale('el'),
            child: const AdminView(),
          ),
        );
        await tester.pumpAndSettle();

        final elPublishBtn = find.descendant(
          of: find.byType(DraftPreviewCanvas),
          matching: find.byType(FilledButton),
        );
        await tester.ensureVisible(elPublishBtn);
        await tester.tap(elPublishBtn);
        await tester.pumpAndSettle();

        expect(find.text('Δημοσίευση Προγράμματος'), findsAtLeastNWidgets(1));
        expect(find.text('Ακύρωση'), findsOneWidget);
        await tester.tap(find.text('Δημοσίευση'));
        await tester.pumpAndSettle();
        expect(
          find.text('Το πρόγραμμα για 2026-11 δημοσιεύτηκε επιτυχώς.'),
          findsOneWidget,
        );
      },
    );

    testWidgets(
      'displays inline dismissible error banner and allows dismissing it',
      (tester) async {
        final fakeRepo = FakeAdminViewScheduleDraftRepository()
          ..errorToThrow = const ApiException(
            type: ApiErrorType.server,
            message: 'Persistent error banner message',
            statusCode: 500,
          );
        final container = createContainer(repository: fakeRepo);

        await tester.pumpWidget(
          wrapInApp(
            container: container,
            locale: const Locale('el'),
            child: const AdminView(),
          ),
        );
        await tester.pumpAndSettle();

        expect(find.text('Persistent error banner message'), findsOneWidget);
        await tester.tap(find.byTooltip('Απόρριψη σφάλματος'));
        await tester.pumpAndSettle();

        expect(find.text('Persistent error banner message'), findsNothing);
      },
    );

    testWidgets(
      'resumes active background job on startup and updates UI when polling finishes',
      (tester) async {
        final now = DateTime.parse('2026-11-01T08:00:00.000Z');
        final sampleDraft = FakeAdminViewScheduleDraftRepository._createSampleDraft();
        final fakeRepo = FakeAdminViewScheduleDraftRepository()
          ..activeJobToReturn = ScheduleGenerationJob(
            id: 'job-bg-1',
            departmentId: 'dept-er',
            targetMonth: '2026-11',
            mode: 'roster',
            sourceFilename: 'Current Department Roster',
            status: 'running',
            createdAt: now,
            startedAt: now,
          )
          ..pollJobResponses.add(
            ScheduleGenerationJob(
              id: 'job-bg-1',
              departmentId: 'dept-er',
              targetMonth: '2026-11',
              mode: 'roster',
              sourceFilename: 'Current Department Roster',
              status: 'succeeded',
              draftId: sampleDraft.id,
              draft: sampleDraft,
              createdAt: now,
              completedAt: now,
            ),
          );
        final container = createContainer(repository: fakeRepo);

        await tester.pumpWidget(
          wrapInApp(container: container, child: const AdminView()),
        );
        await tester.pump();
        await tester.pump();

        expect(find.textContaining('Generating schedule in the background'), findsOneWidget);

        await tester.pump(const Duration(milliseconds: 50));
        await tester.pumpAndSettle();

        expect(find.text('OPTIMAL'), findsOneWidget);
        expect(find.text('Dr. Gregory House'), findsOneWidget);
        expect(find.text('Schedule generated from current roster'), findsOneWidget);
      },
    );
  });
}
