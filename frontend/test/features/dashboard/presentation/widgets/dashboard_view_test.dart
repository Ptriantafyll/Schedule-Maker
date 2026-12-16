import 'package:flutter/material.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:flutter_test/flutter_test.dart';
import 'package:frontend/features/auth/domain/models/user.dart';
import 'package:frontend/features/auth/domain/models/user_role.dart';
import 'package:frontend/features/auth/presentation/controllers/auth_controller.dart';
import 'package:frontend/features/dashboard/domain/models/published_assignment.dart';
import 'package:frontend/features/dashboard/presentation/controllers/dashboard_controller.dart';
import 'package:frontend/features/dashboard/presentation/widgets/dashboard_view.dart';
import 'package:frontend/l10n/l10n.dart';

class _StubDashboardController extends DashboardController {
  _StubDashboardController(this.initialState);

  final DashboardState initialState;

  @override
  DashboardState build() => initialState;

  @override
  Future<void> loadDashboard({DateTime? now}) async {}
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

  Widget createWidgetUnderTest({
    required User user,
    required DashboardState state,
    VoidCallback? onViewFullSchedule,
    DateTime? now,
    Locale? locale,
  }) {
    return ProviderScope(
      overrides: [
        currentUserProvider.overrideWithValue(user),
        dashboardControllerProvider.overrideWith(
          () => _StubDashboardController(state),
        ),
      ],
      child: MaterialApp(
        locale: locale,
        localizationsDelegates: locale == null
            ? null
            : AppLocalizations.localizationsDelegates,
        supportedLocales: locale == null
            ? const [Locale('en')]
            : AppLocalizations.supportedLocales,
        home: Scaffold(
          body: DashboardView(
            onViewFullSchedule: onViewFullSchedule,
            now: now,
          ),
        ),
      ),
    );
  }

  group('DashboardView', () {
    testWidgets('renders DoctorDashboardView metrics, next shift countdown, and action', (
      tester,
    ) async {
      var viewFullScheduleTapped = false;
      const nextShift = PublishedAssignment(
        id: 'a-1',
        doctorId: 'doc-1',
        shiftId: 's-1',
        date: '2026-11-11',
        doctorName: 'Dr. Alice',
        positionId: 'p-1',
        positionName: 'Emergency',
        shiftName: 'Night',
      );
      const secondShift = PublishedAssignment(
        id: 'a-2',
        doctorId: 'doc-1',
        shiftId: 's-2',
        date: '2026-11-14',
        doctorName: 'Dr. Alice',
        positionId: 'p-2',
        positionName: 'ICU',
        shiftName: 'Day',
      );

      await tester.pumpWidget(
        createWidgetUnderTest(
          user: doctorUser,
          now: DateTime(2026, 11, 10),
          onViewFullSchedule: () => viewFullScheduleTapped = true,
          state: const DashboardState(
            targetMonth: '2026-11',
            isMonthPublished: true,
            nextShift: nextShift,
            upcomingShifts: [nextShift, secondShift],
            totalDutiesCount: 5,
            weekendDutiesCount: 2,
            teamName: 'Alpha Team',
            eligiblePositionNames: ['Emergency', 'ICU'],
            rosterHeadcount: 12,
          ),
        ),
      );
      await tester.pumpAndSettle();

      expect(find.text('Published'), findsOneWidget);
      expect(find.text('Tomorrow'), findsOneWidget);
      expect(find.textContaining('Emergency'), findsAtLeastNWidgets(1));
      expect(find.textContaining('Night'), findsAtLeastNWidgets(1));
      expect(find.text('2026-11-11'), findsAtLeastNWidgets(1));
      expect(find.text('5'), findsOneWidget);
      expect(find.text('2'), findsOneWidget);
      expect(find.textContaining('Alpha Team'), findsOneWidget);
      expect(find.text('2026-11-14'), findsOneWidget);

      await tester.ensureVisible(find.text('View Full Schedule'));
      await tester.tap(find.text('View Full Schedule'));
      await tester.pumpAndSettle();

      expect(viewFullScheduleTapped, isTrue);

      await tester.pumpWidget(
        createWidgetUnderTest(
          user: doctorUser,
          now: DateTime(2026, 11, 10),
          onViewFullSchedule: () {},
          locale: const Locale('el'),
          state: const DashboardState(
            targetMonth: '2026-11',
            isMonthPublished: true,
            nextShift: nextShift,
            upcomingShifts: [nextShift, secondShift],
            totalDutiesCount: 5,
            weekendDutiesCount: 2,
            teamName: 'Alpha Team',
            eligiblePositionNames: ['Emergency', 'ICU'],
            rosterHeadcount: 12,
          ),
        ),
      );
      await tester.pumpAndSettle();

      expect(find.text('Δημοσιευμένο'), findsOneWidget);
      expect(find.text('Επόμενη Βάρδια'), findsOneWidget);
      expect(find.text('Αύριο'), findsOneWidget);
      expect(find.text('Συνολικές Εφημερίες'), findsOneWidget);
      expect(find.text('Εφημερίες Σαβ/Κυρ'), findsOneWidget);
      expect(find.text('Ομάδα & Θέσεις'), findsOneWidget);
      expect(find.text('Ομάδα: Alpha Team'), findsOneWidget);
      expect(find.text('Προσεχείς Βάρδιες'), findsOneWidget);
      expect(find.text('Προβολή Πλήρους Προγράμματος'), findsOneWidget);
    });

    testWidgets('shows Awaiting Publication and empty next-shift state for doctor', (
      tester,
    ) async {
      await tester.pumpWidget(
        createWidgetUnderTest(
          user: doctorUser,
          now: DateTime(2026, 11, 10),
          state: const DashboardState(
            targetMonth: '2026-11',
            isMonthPublished: false,
            teamName: 'Alpha Team',
            eligiblePositionNames: ['Emergency'],
          ),
        ),
      );
      await tester.pumpAndSettle();

      expect(find.text('Awaiting Publication'), findsOneWidget);
      expect(find.text('No upcoming shifts scheduled'), findsOneWidget);
      expect(find.textContaining('Alpha Team'), findsOneWidget);

      await tester.pumpWidget(
        createWidgetUnderTest(
          user: doctorUser,
          now: DateTime(2026, 11, 10),
          locale: const Locale('el'),
          state: const DashboardState(
            targetMonth: '2026-11',
            isMonthPublished: false,
            teamName: 'Alpha Team',
            eligiblePositionNames: ['Emergency'],
          ),
        ),
      );
      await tester.pumpAndSettle();

      expect(find.text('Αναμονή Δημοσίευσης'), findsOneWidget);
      expect(find.text('Δεν υπάρχουν προσεχείς βάρδιες'), findsOneWidget);
    });

    testWidgets('renders DepartmentOverviewView Today on Duty and metrics for viewer', (
      tester,
    ) async {
      const todayShift = PublishedAssignment(
        id: 'a-today',
        doctorId: 'doc-2',
        shiftId: 's-1',
        date: '2026-11-10',
        doctorName: 'Dr. Bob',
        positionId: 'p-1',
        positionName: 'Emergency',
        shiftName: 'Day',
      );

      await tester.pumpWidget(
        createWidgetUnderTest(
          user: viewerUser,
          now: DateTime(2026, 11, 10),
          state: const DashboardState(
            targetMonth: '2026-11',
            isMonthPublished: true,
            todayAssignments: [todayShift],
            totalDutiesCount: 18,
            rosterHeadcount: 9,
          ),
        ),
      );
      await tester.pumpAndSettle();

      expect(find.text('Published'), findsOneWidget);
      expect(find.text('Today on Duty'), findsOneWidget);
      expect(find.text('Dr. Bob'), findsOneWidget);
      expect(find.textContaining('Emergency'), findsOneWidget);
      expect(find.text('18'), findsOneWidget);
      expect(find.text('9'), findsOneWidget);

      await tester.pumpWidget(
        createWidgetUnderTest(
          user: viewerUser,
          now: DateTime(2026, 11, 10),
          locale: const Locale('el'),
          state: const DashboardState(
            targetMonth: '2026-11',
            isMonthPublished: true,
            todayAssignments: [todayShift],
            totalDutiesCount: 18,
            rosterHeadcount: 9,
          ),
        ),
      );
      await tester.pumpAndSettle();

      expect(find.text('Συνολικές Εφημερίες Μήνα'), findsOneWidget);
      expect(find.text('Δύναμη Προσωπικού'), findsOneWidget);
      expect(find.text('Σήμερα σε Εφημερία'), findsOneWidget);
    });

    testWidgets('shows department notice for superAdmin without departmentId', (
      tester,
    ) async {
      await tester.pumpWidget(
        createWidgetUnderTest(
          user: superAdminUser,
          state: const DashboardState(),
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
          locale: const Locale('el'),
          state: const DashboardState(),
        ),
      );
      await tester.pumpAndSettle();

      expect(
        find.textContaining('Επιλέξτε ή διαχειριστείτε ένα τμήμα'),
        findsOneWidget,
      );
    });

    testWidgets('shows error message when errorMessage is present', (tester) async {
      await tester.pumpWidget(
        createWidgetUnderTest(
          user: doctorUser,
          state: const DashboardState(errorMessage: 'Failed to load dashboard'),
        ),
      );
      await tester.pumpAndSettle();

      expect(find.text('Failed to load dashboard'), findsOneWidget);

      await tester.pumpWidget(
        createWidgetUnderTest(
          user: doctorUser,
          locale: const Locale('el'),
          state: const DashboardState(errorMessage: 'Failed to load dashboard'),
        ),
      );
      await tester.pumpAndSettle();

      expect(find.text('Επανάληψη'), findsOneWidget);
    });
  });
}
