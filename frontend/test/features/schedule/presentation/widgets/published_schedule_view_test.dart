import 'package:flutter/material.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:flutter_test/flutter_test.dart';
import 'package:frontend/features/auth/domain/models/user.dart';
import 'package:frontend/features/auth/domain/models/user_role.dart';
import 'package:frontend/features/auth/presentation/controllers/auth_controller.dart';
import 'package:frontend/features/dashboard/domain/models/published_assignment.dart';
import 'package:frontend/features/schedule/presentation/controllers/published_schedule_controller.dart';
import 'package:frontend/features/schedule/presentation/widgets/published_schedule_view.dart';
import 'package:frontend/l10n/l10n.dart';

class _StubPublishedScheduleController extends PublishedScheduleController {
  _StubPublishedScheduleController(this.initialState);

  final PublishedScheduleState initialState;
  String? capturedSelectMonth;
  int retryCalls = 0;

  @override
  PublishedScheduleState build() => initialState;

  @override
  Future<void> loadInitialSchedule({DateTime? now}) async {
    retryCalls++;
  }

  @override
  Future<void> selectMonth(String targetMonth) async {
    capturedSelectMonth = targetMonth;
    state = state.copyWith(selectedMonth: targetMonth, selectedDay: 1);
  }

  @override
  void setFilter(ScheduleFilter filter) {
    state = state.copyWith(filter: filter);
  }

  @override
  void selectDay(int day) {
    state = state.copyWith(selectedDay: day);
  }
}

void main() {
  const doctorUser = User(
    id: 'user-doc-1',
    email: 'alice@hospital.org',
    fullName: 'Dr. Alice',
    role: UserRole.doctor,
    departmentId: 'dept-1',
    doctorId: 'doc-1',
  );

  const viewerUser = User(
    id: 'user-view-1',
    email: 'viewer@hospital.org',
    fullName: 'Dept Viewer',
    role: UserRole.viewer,
    departmentId: 'dept-1',
  );

  const superAdminUser = User(
    id: 'user-sa-1',
    email: 'root@hospital.org',
    fullName: 'Super Admin',
    role: UserRole.superAdmin,
  );

  const sampleAssignments = [
    PublishedAssignment(
      id: 'a-1',
      doctorId: 'doc-1',
      shiftId: 's-1',
      date: '2026-11-10',
      doctorName: 'Dr. Alice',
      positionId: 'p-1',
      positionName: 'Emergency',
      shiftName: 'Day',
    ),
    PublishedAssignment(
      id: 'a-2',
      doctorId: 'doc-2',
      shiftId: 's-2',
      date: '2026-11-14',
      doctorName: 'Dr. Bob',
      positionId: 'p-2',
      positionName: 'ICU',
      shiftName: 'Night',
    ),
  ];

  Widget createWidgetUnderTest({
    required User user,
    required _StubPublishedScheduleController controller,
    Locale? locale,
  }) {
    return ProviderScope(
      key: locale == null ? null : ValueKey(locale),
      overrides: [
        currentUserProvider.overrideWithValue(user),
        publishedScheduleControllerProvider.overrideWith(() => controller),
      ],
      child: MaterialApp(
        locale: locale,
        localizationsDelegates: locale == null
            ? null
            : AppLocalizations.localizationsDelegates,
        supportedLocales: locale == null
            ? const [Locale('en')]
            : AppLocalizations.supportedLocales,
        home: const Scaffold(body: PublishedScheduleView()),
      ),
    );
  }

  group('PublishedScheduleView', () {
    testWidgets('shows All Shifts / My Shifts toggle for doctor and filters day & list views', (
      tester,
    ) async {
      tester.view.physicalSize = const Size(360, 800);
      tester.view.devicePixelRatio = 1.0;
      addTearDown(tester.view.reset);

      final denseDayAssignments = [
        ...sampleAssignments,
        for (var i = 3; i <= 5; i++)
          PublishedAssignment(
            id: 'a-$i',
            doctorId: 'doc-$i',
            shiftId: 's-$i',
            date: '2026-11-14',
            doctorName: 'Dr. Extra $i',
            positionId: 'p-1',
            positionName: 'Emergency',
            shiftName: 'Night',
          ),
      ];
      final controller = _StubPublishedScheduleController(
        PublishedScheduleState(
          publishedMonths: const ['2026-11', '2026-10'],
          selectedMonth: '2026-11',
          isMonthPublished: true,
          assignments: denseDayAssignments,
          selectedDay: 14,
          currentDoctorId: 'doc-1',
        ),
      );

      await tester.pumpWidget(
        createWidgetUnderTest(user: doctorUser, controller: controller),
      );
      await tester.pumpAndSettle();

      expect(find.text('2026-11'), findsOneWidget);
      expect(find.text('Published'), findsOneWidget);
      expect(find.text('All Shifts'), findsOneWidget);
      expect(find.text('My Shifts'), findsOneWidget);
      expect(find.text('Shifts on 2026-11-14'), findsOneWidget);
      expect(find.text('Dr. Bob'), findsAtLeastNWidgets(1));
      expect(
        find.byKey(const ValueKey('pub_shift_dot_2026-11-14_3')),
        findsOneWidget,
      );

      // Switch to My Shifts: Dr. Bob disappears from day 14 & list
      await tester.tap(find.text('My Shifts'));
      await tester.pumpAndSettle();
      expect(find.text('Dr. Bob'), findsNothing);

      // Tap day 10 on calendar to view Dr. Alice's shift on 2026-11-10
      await tester.tap(find.byKey(const ValueKey('pub_cal_day_10')));
      await tester.pumpAndSettle();
      expect(find.text('Shifts on 2026-11-10'), findsOneWidget);
      expect(find.text('Dr. Alice'), findsAtLeastNWidgets(1));

      final greekController = _StubPublishedScheduleController(
        PublishedScheduleState(
          publishedMonths: const ['2026-11', '2026-10'],
          selectedMonth: '2026-11',
          isMonthPublished: true,
          assignments: denseDayAssignments,
          selectedDay: 14,
          currentDoctorId: 'doc-1',
        ),
      );
      await tester.pumpWidget(
        createWidgetUnderTest(
          user: doctorUser,
          controller: greekController,
          locale: const Locale('el'),
        ),
      );
      await tester.pumpAndSettle();

      expect(find.text('Δημοσιευμένο'), findsOneWidget);
      expect(find.text('Όλες οι Βάρδιες'), findsOneWidget);
      expect(find.text('Οι Βάρδιές μου'), findsOneWidget);
      for (final day in const ['Δευ', 'Τρί', 'Τετ', 'Πέμ', 'Παρ', 'Σάβ', 'Κυρ']) {
        expect(find.text(day), findsOneWidget);
      }
      expect(find.text('Βάρδιες στις 2026-11-14'), findsOneWidget);
      expect(find.text('Μηνιαίες Βάρδιες'), findsOneWidget);
      expect(tester.takeException(), isNull);
    });

    testWidgets('hides All Shifts / My Shifts toggle for viewer role', (
      tester,
    ) async {
      final controller = _StubPublishedScheduleController(
        const PublishedScheduleState(
          publishedMonths: ['2026-11'],
          selectedMonth: '2026-11',
          isMonthPublished: true,
          assignments: sampleAssignments,
          selectedDay: 10,
        ),
      );

      await tester.pumpWidget(
        createWidgetUnderTest(user: viewerUser, controller: controller),
      );
      await tester.pumpAndSettle();

      expect(find.text('All Shifts'), findsNothing);
      expect(find.text('My Shifts'), findsNothing);
      expect(find.text('Dr. Alice'), findsAtLeastNWidgets(1));
    });

    testWidgets('tapping previous month chevron switches to older published month', (
      tester,
    ) async {
      final controller = _StubPublishedScheduleController(
        const PublishedScheduleState(
          publishedMonths: ['2026-11', '2026-10'],
          selectedMonth: '2026-11',
          isMonthPublished: true,
          assignments: sampleAssignments,
          selectedDay: 10,
        ),
      );

      await tester.pumpWidget(
        createWidgetUnderTest(user: doctorUser, controller: controller),
      );
      await tester.pumpAndSettle();

      await tester.tap(find.byTooltip('Previous month'));
      await tester.pumpAndSettle();

      expect(controller.capturedSelectMonth, '2026-10');

      await tester.pumpWidget(
        createWidgetUnderTest(
          user: doctorUser,
          controller: _StubPublishedScheduleController(
            const PublishedScheduleState(
              publishedMonths: ['2026-11', '2026-10'],
              selectedMonth: '2026-11',
              isMonthPublished: true,
              assignments: sampleAssignments,
              selectedDay: 10,
            ),
          ),
          locale: const Locale('el'),
        ),
      );
      await tester.pumpAndSettle();

      expect(find.byTooltip('Προηγούμενος μήνας'), findsOneWidget);
      expect(find.byTooltip('Επιλογή δημοσιευμένου μήνα'), findsOneWidget);
    });

    testWidgets('shows Show All Shifts recovery button when My Shifts has no matches', (
      tester,
    ) async {
      final controller = _StubPublishedScheduleController(
        PublishedScheduleState(
          publishedMonths: const ['2026-11'],
          selectedMonth: '2026-11',
          isMonthPublished: true,
          assignments: [sampleAssignments[1]],
          filter: ScheduleFilter.myShifts,
          selectedDay: 14,
          currentDoctorId: 'doc-1',
        ),
      );

      await tester.pumpWidget(
        createWidgetUnderTest(user: doctorUser, controller: controller),
      );
      await tester.pumpAndSettle();

      expect(find.text('Show All Shifts'), findsOneWidget);
      await tester.ensureVisible(find.text('Show All Shifts'));
      await tester.tap(find.text('Show All Shifts'));
      await tester.pumpAndSettle();

      expect(find.text('Dr. Bob'), findsAtLeastNWidgets(1));

      await tester.pumpWidget(
        createWidgetUnderTest(
          user: doctorUser,
          controller: _StubPublishedScheduleController(
            PublishedScheduleState(
              publishedMonths: const ['2026-11'],
              selectedMonth: '2026-11',
              isMonthPublished: true,
              assignments: [sampleAssignments[1]],
              filter: ScheduleFilter.myShifts,
              selectedDay: 14,
              currentDoctorId: 'doc-1',
            ),
          ),
          locale: const Locale('el'),
        ),
      );
      await tester.pumpAndSettle();

      expect(find.text('Δεν Υπάρχουν Βάρδιες'), findsOneWidget);
      expect(find.text('Εμφάνιση Όλων των Βαρδιών'), findsOneWidget);
    });

    testWidgets('renders unpublished empty state when month is not published', (
      tester,
    ) async {
      await tester.pumpWidget(
        createWidgetUnderTest(
          user: doctorUser,
          controller: _StubPublishedScheduleController(
            const PublishedScheduleState(
              selectedMonth: '2026-11',
              isMonthPublished: false,
            ),
          ),
        ),
      );
      await tester.pumpAndSettle();

      expect(find.text('No Published Schedule'), findsOneWidget);

      await tester.pumpWidget(
        createWidgetUnderTest(
          user: doctorUser,
          controller: _StubPublishedScheduleController(
            const PublishedScheduleState(
              selectedMonth: '2026-11',
              isMonthPublished: false,
            ),
          ),
          locale: const Locale('el'),
        ),
      );
      await tester.pumpAndSettle();

      expect(find.text('Δεν Υπάρχει Δημοσιευμένο Πρόγραμμα'), findsOneWidget);
    });

    testWidgets('renders department notice for superAdmin without departmentId', (
      tester,
    ) async {
      await tester.pumpWidget(
        createWidgetUnderTest(
          user: superAdminUser,
          controller: _StubPublishedScheduleController(
            const PublishedScheduleState(),
          ),
        ),
      );
      await tester.pumpAndSettle();

      expect(
        find.textContaining('Select or manage a department'),
        findsOneWidget,
      );

      await tester.pumpWidget(
        createWidgetUnderTest(
          user: superAdminUser,
          controller: _StubPublishedScheduleController(
            const PublishedScheduleState(),
          ),
          locale: const Locale('el'),
        ),
      );
      await tester.pumpAndSettle();

      expect(
        find.textContaining('Επιλέξτε ή διαχειριστείτε ένα τμήμα'),
        findsOneWidget,
      );
    });

    testWidgets('renders error message and triggers retry on error', (
      tester,
    ) async {
      final errorController = _StubPublishedScheduleController(
        const PublishedScheduleState(errorMessage: 'Schedule unavailable'),
      );
      await tester.pumpWidget(
        createWidgetUnderTest(user: doctorUser, controller: errorController),
      );
      await tester.pumpAndSettle();

      expect(find.text('Schedule unavailable'), findsOneWidget);
      await tester.tap(find.text('Retry'));
      await tester.pumpAndSettle();
      expect(errorController.retryCalls, 1);

      await tester.pumpWidget(
        createWidgetUnderTest(
          user: doctorUser,
          controller: _StubPublishedScheduleController(
            const PublishedScheduleState(errorMessage: 'Schedule unavailable'),
          ),
          locale: const Locale('el'),
        ),
      );
      await tester.pumpAndSettle();

      expect(find.text('Επανάληψη'), findsOneWidget);
    });
  });
}
