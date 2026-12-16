import 'package:file_picker/file_picker.dart';
import 'package:flutter/material.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:flutter_test/flutter_test.dart';
import 'package:frontend/core/localization/locale_provider.dart';
import 'package:frontend/features/admin/data/repositories/schedule_draft_repository.dart';
import 'package:frontend/features/admin/domain/models/excel_roster_diff.dart';
import 'package:frontend/features/admin/domain/models/roster_doctor.dart';
import 'package:frontend/features/admin/domain/models/roster_position.dart';
import 'package:frontend/features/admin/domain/models/roster_team.dart';
import 'package:frontend/features/admin/domain/models/schedule_draft.dart';
import 'package:frontend/features/admin/domain/models/schedule_generation_job.dart';
import 'package:frontend/features/admin/domain/models/schedule_summary.dart';
import 'package:frontend/features/admin/domain/models/target_month_info.dart';
import 'package:frontend/features/admin/presentation/widgets/admin_hero_card.dart';
import 'package:frontend/features/admin/presentation/widgets/draft_preview_canvas.dart';
import 'package:frontend/features/auth/domain/models/user.dart';
import 'package:frontend/features/auth/domain/models/user_role.dart';
import 'package:frontend/features/auth/presentation/controllers/auth_controller.dart';
import 'package:frontend/features/dashboard/data/repositories/dashboard_repository.dart';
import 'package:frontend/features/dashboard/domain/models/published_assignment.dart';
import 'package:frontend/features/dashboard/presentation/widgets/dashboard_view.dart';
import 'package:frontend/features/schedule/presentation/widgets/published_schedule_view.dart';
import 'package:frontend/features/schedule/presentation/widgets/requests_placeholder_view.dart';
import 'package:frontend/l10n/l10n.dart';
import 'package:frontend/shared/screens/home_shell.dart';
import 'package:frontend/shared/widgets/bottom_nav_bar.dart';
import 'package:frontend/shared/widgets/profile_drawer.dart';

class _FakeLocaleStorage implements LocaleStorage {
  @override
  Future<void> clearLanguageCode() async {}

  @override
  Future<String?> readLanguageCode() async => null;

  @override
  Future<void> saveLanguageCode(String code) async {}
}

class FakeShellScheduleDraftRepository implements ScheduleDraftRepository {
  int getActiveDraftCallCount = 0;

  static ScheduleDraft _sampleDraft() {
    return ScheduleDraft(
      id: 'draft-101',
      departmentId: 'dept-er',
      targetMonth: '2026-11',
      sourceFilename: 'november_roster.xlsx',
      totalDuties: 28,
      solverStatus: 'OPTIMAL',
      status: 'draft',
      assignments: const [],
      unavailabilities: const {},
      createdAt: DateTime.parse('2026-11-01T08:00:00.000Z'),
      updatedAt: DateTime.parse('2026-11-01T08:00:00.000Z'),
    );
  }

  @override
  Future<ScheduleDraft?> getActiveDraft({
    required String targetMonth,
    String? departmentId,
  }) async {
    getActiveDraftCallCount++;
    return _sampleDraft();
  }

  @override
  Future<List<ScheduleSummary>> fetchScheduleHistory({
    String? departmentId,
  }) async => const [];

  @override
  Future<TargetMonthInfo> fetchTargetMonthInfo({
    String? departmentId,
  }) async => const TargetMonthInfo(nextTargetMonth: '2026-11');

  @override
  Future<List<int>> exportExcel({required String draftId}) async => const [];

  @override
  Future<ScheduleGenerationJob> generateFromExcel({
    required PlatformFile file,
    required String targetMonth,
    String? departmentId,
    String? countryCode,
    bool syncRoster = false,
    List<String>? removeDoctorIds,
    List<String>? ignoredNewDoctors,
  }) => throw UnimplementedError();

  @override
  Future<ScheduleGenerationJob> generateFromRoster({
    required String targetMonth,
    String? departmentId,
    String? countryCode,
  }) => throw UnimplementedError();

  @override
  Future<ScheduleGenerationJob> getGenerationJob({required String jobId}) =>
      throw UnimplementedError();

  @override
  Future<ScheduleGenerationJob?> getActiveGenerationJob({
    required String targetMonth,
    String? departmentId,
  }) async => null;

  @override
  Future<ExcelRosterDiff> previewExcelRosterDiff({
    required PlatformFile file,
    required String targetMonth,
    String? departmentId,
    String? countryCode,
  }) => throw UnimplementedError();

  @override
  Future<ScheduleDraft> publishScheduleDraft({required String draftId}) =>
      throw UnimplementedError();
}

class FakeShellDashboardRepository implements DashboardRepository {
  @override
  Future<List<PublishedAssignment>> fetchPublishedAssignments({
    required String targetMonth,
  }) async => const [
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

  @override
  Future<List<RosterDoctor>> fetchDoctorRoster() async => const [
    RosterDoctor(
      id: 'doc-1',
      name: 'Dr. Gregory House',
      departmentId: 'dept-er',
      teamId: 'team-1',
      positionIds: [],
    ),
  ];

  @override
  Future<List<RosterTeam>> fetchTeams() async => const [
    RosterTeam(id: 'team-1', name: 'Diagnostics', departmentId: 'dept-er'),
  ];

  @override
  Future<List<RosterPosition>> fetchPositions() async => const [
    RosterPosition(
      id: 'pos-1',
      name: 'ER',
      departmentId: 'dept-er',
      dutyDays: [0, 1, 2, 3, 4, 5, 6],
    ),
  ];

  @override
  Future<List<String>> fetchPublishedMonths() async => const ['2026-11'];

  @override
  Future<List<String>> fetchDoctorPositionIds({
    required String doctorId,
  }) async => const ['pos-1'];
}

void main() {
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

  const testAdmin = User(
    id: 'adm-101',
    email: 'admin@hospital.org',
    fullName: 'Dr. Gregory House',
    role: UserRole.departmentAdmin,
    departmentId: 'dept-er',
  );

  Widget createShell({
    required User user,
    FakeShellScheduleDraftRepository? draftRepository,
    Locale? locale,
  }) {
    return ProviderScope(
      overrides: [
        currentUserProvider.overrideWithValue(user),
        localeStorageProvider.overrideWithValue(_FakeLocaleStorage()),
        scheduleDraftRepositoryProvider.overrideWithValue(
          draftRepository ?? FakeShellScheduleDraftRepository(),
        ),
        dashboardRepositoryProvider.overrideWithValue(
          FakeShellDashboardRepository(),
        ),
      ],
      child: MaterialApp(
        locale: locale,
        supportedLocales: AppLocalizations.supportedLocales,
        localizationsDelegates: AppLocalizations.localizationsDelegates,
        home: const HomeShell(),
      ),
    );
  }

  group('HomeShell Tests', () {
    testWidgets(
      'doctor hides Admin tab, skips admin draft calls, and opens Tab 0',
      (tester) async {
        final draftRepo = FakeShellScheduleDraftRepository();

        await tester.pumpWidget(
          createShell(user: testDoctor, draftRepository: draftRepo),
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
      },
    );

    testWidgets(
      'renders AppBar with branding, profile avatar, and notification icon for admin',
      (tester) async {
        await tester.pumpWidget(createShell(user: testAdmin));
        await tester.pumpAndSettle();

        expect(find.text('EV-Imeria Admin'), findsOneWidget);
        expect(
          find.descendant(
            of: find.byType(AppBar),
            matching: find.byType(CircleAvatar),
          ),
          findsOneWidget,
        );
        expect(
          find.byWidgetPredicate(
            (widget) =>
                widget is Icon &&
                (widget.icon == Icons.notifications_none ||
                    widget.icon == Icons.notifications_outlined ||
                    widget.icon == Icons.notifications),
          ),
          findsOneWidget,
        );
        expect(find.byType(BottomNavBar), findsOneWidget);

        await tester.pumpWidget(
          createShell(user: testAdmin, locale: const Locale('el')),
        );
        await tester.pumpAndSettle();

        expect(find.text('ΕΥ-Ημερία admin'), findsOneWidget);
        expect(find.text('Αρχική'), findsOneWidget);
        expect(find.text('Πρόγραμμα'), findsOneWidget);
        expect(find.text('Αιτήματα'), findsOneWidget);
        expect(find.text('Διαχείριση'), findsOneWidget);
      },
    );

    testWidgets(
      'tapping circular profile avatar opens drawer showing user full name',
      (tester) async {
        await tester.pumpWidget(createShell(user: testAdmin));
        await tester.pumpAndSettle();

        expect(find.byType(ProfileDrawer), findsNothing);

        final avatarFinder = find.descendant(
          of: find.byType(AppBar),
          matching: find.byType(CircleAvatar),
        );
        await tester.tap(avatarFinder);
        await tester.pumpAndSettle();

        expect(find.byType(ProfileDrawer), findsOneWidget);
        expect(find.text('Dr. Gregory House'), findsAtLeastNWidgets(1));
      },
    );

    testWidgets(
      'viewer hides Admin tab, skips admin draft calls, and opens Tab 0',
      (tester) async {
        final draftRepo = FakeShellScheduleDraftRepository();

        await tester.pumpWidget(
          createShell(user: testViewer, draftRepository: draftRepo),
        );
        await tester.pumpAndSettle();

        expect(find.text('Dashboard'), findsOneWidget);
        expect(find.text('Admin'), findsNothing);
        expect(find.byType(DashboardView), findsOneWidget);
        expect(find.byType(AdminHeroCard), findsNothing);
        expect(find.byType(DraftPreviewCanvas), findsNothing);
        expect(draftRepo.getActiveDraftCallCount, equals(0));
      },
    );

    testWidgets(
      'departmentAdmin keeps Admin tab, switches between Tab 0 and Tab 3, and skips duplicate draft reload',
      (tester) async {
        final draftRepo = FakeShellScheduleDraftRepository();

        await tester.pumpWidget(
          createShell(user: testAdmin, draftRepository: draftRepo),
        );
        await tester.pumpAndSettle();

        expect(find.text('Admin'), findsOneWidget);
        expect(find.byType(AdminHeroCard), findsOneWidget);
        expect(draftRepo.getActiveDraftCallCount, equals(1));

        await tester.tap(find.text('Dashboard'));
        await tester.pumpAndSettle();

        expect(find.byType(DashboardView), findsOneWidget);
        expect(find.byType(AdminHeroCard), findsNothing);

        await tester.tap(find.text('Admin'));
        await tester.pumpAndSettle();

        expect(find.byType(AdminHeroCard), findsOneWidget);
        expect(find.byType(DashboardView), findsNothing);
        expect(draftRepo.getActiveDraftCallCount, equals(1));
      },
    );

    testWidgets(
      'View Full Schedule on Tab 0 switches to populated PublishedScheduleView on Tab 1',
      (tester) async {
        await tester.pumpWidget(createShell(user: testDoctor));
        await tester.pumpAndSettle();

        await tester.ensureVisible(find.text('View Full Schedule'));
        await tester.tap(find.text('View Full Schedule'));
        await tester.pumpAndSettle();

        expect(find.byType(PublishedScheduleView), findsOneWidget);
        expect(find.text('2026-11'), findsOneWidget);
        expect(find.text('My Shifts'), findsOneWidget);
        expect(find.text('Dr. Gregory House'), findsAtLeastNWidgets(1));
      },
    );

    testWidgets(
      'Schedule and Requests bottom nav tabs render PublishedScheduleView and RequestsPlaceholderView',
      (tester) async {
        await tester.pumpWidget(createShell(user: testViewer));
        await tester.pumpAndSettle();

        await tester.tap(find.text('Schedule'));
        await tester.pumpAndSettle();
        expect(find.byType(PublishedScheduleView), findsOneWidget);

        await tester.tap(find.text('Requests'));
        await tester.pumpAndSettle();
        expect(find.byType(RequestsPlaceholderView), findsOneWidget);
        expect(find.text('Shift Requests'), findsOneWidget);
      },
    );
  });
}
