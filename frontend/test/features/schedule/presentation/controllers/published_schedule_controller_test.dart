import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:flutter_test/flutter_test.dart';
import 'package:frontend/core/network/api_exception.dart';
import 'package:frontend/features/admin/domain/models/roster_doctor.dart';
import 'package:frontend/features/admin/domain/models/roster_position.dart';
import 'package:frontend/features/admin/domain/models/roster_team.dart';
import 'package:frontend/features/auth/domain/models/user.dart';
import 'package:frontend/features/auth/domain/models/user_role.dart';
import 'package:frontend/features/auth/presentation/controllers/auth_controller.dart';
import 'package:frontend/features/dashboard/data/repositories/dashboard_repository.dart';
import 'package:frontend/features/dashboard/domain/models/published_assignment.dart';
import 'package:frontend/features/schedule/presentation/controllers/published_schedule_controller.dart';

class FakeScheduleDashboardRepository implements DashboardRepository {
  List<String> publishedMonthsToReturn = const [];
  Map<String, List<PublishedAssignment>> assignmentsByMonth = const {};
  Exception? exceptionToThrow;

  int fetchPublishedMonthsCalls = 0;
  int fetchAssignmentsCalls = 0;
  String? capturedTargetMonth;

  @override
  Future<List<String>> fetchPublishedMonths() async {
    fetchPublishedMonthsCalls++;
    if (exceptionToThrow != null) throw exceptionToThrow!;
    return publishedMonthsToReturn;
  }

  @override
  Future<List<PublishedAssignment>> fetchPublishedAssignments({
    required String targetMonth,
  }) async {
    fetchAssignmentsCalls++;
    capturedTargetMonth = targetMonth;
    if (exceptionToThrow != null) throw exceptionToThrow!;
    return assignmentsByMonth[targetMonth] ?? const [];
  }

  @override
  Future<List<RosterDoctor>> fetchDoctorRoster() async => const [];

  @override
  Future<List<String>> fetchDoctorPositionIds({
    required String doctorId,
  }) async => const [];

  @override
  Future<List<RosterTeam>> fetchTeams() async => const [];

  @override
  Future<List<RosterPosition>> fetchPositions() async => const [];
}

void main() {
  late FakeScheduleDashboardRepository fakeRepository;

  const doctorUser = User(
    id: 'user-1',
    email: 'alice@hospital.org',
    fullName: 'Dr. Alice',
    role: UserRole.doctor,
    departmentId: 'dept-1',
    doctorId: 'doc-1',
  );

  const novAssignments = [
    PublishedAssignment(
      id: 'a-2',
      doctorId: 'doc-2',
      shiftId: 's-1',
      date: '2026-11-14',
      doctorName: 'Dr. Bob',
      positionId: 'p-1',
      positionName: 'Emergency',
      shiftName: 'Night',
    ),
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
      id: 'a-3',
      doctorId: 'doc-1',
      shiftId: 's-2',
      date: '2026-11-14',
      doctorName: 'Dr. Alice',
      positionId: 'p-2',
      positionName: 'ICU',
      shiftName: 'Day',
    ),
  ];

  const octAssignments = [
    PublishedAssignment(
      id: 'a-oct-1',
      doctorId: 'doc-1',
      shiftId: 's-1',
      date: '2026-10-05',
      doctorName: 'Dr. Alice',
      positionId: 'p-1',
      positionName: 'Emergency',
      shiftName: 'Day',
    ),
  ];

  ProviderContainer createContainer({required User? user}) {
    final container = ProviderContainer(
      overrides: [
        dashboardRepositoryProvider.overrideWithValue(fakeRepository),
        currentUserProvider.overrideWithValue(user),
      ],
    );
    addTearDown(container.dispose);
    return container;
  }

  setUp(() {
    fakeRepository = FakeScheduleDashboardRepository()
      ..publishedMonthsToReturn = const ['2026-11', '2026-10']
      ..assignmentsByMonth = const {
        '2026-11': novAssignments,
        '2026-10': octAssignments,
      };
  });

  group('PublishedScheduleController', () {
    test('loadInitialSchedule loads current month when published and selects today', () async {
      final container = createContainer(user: doctorUser);

      await container
          .read(publishedScheduleControllerProvider.notifier)
          .loadInitialSchedule(now: DateTime(2026, 11, 14));

      final state = container.read(publishedScheduleControllerProvider);
      expect(state.isLoading, isFalse);
      expect(state.errorMessage, isNull);
      expect(state.selectedMonth, '2026-11');
      expect(state.isMonthPublished, isTrue);
      expect(state.publishedMonths, const ['2026-11', '2026-10']);
      expect(state.assignments.map((a) => a.id).toList(), ['a-1', 'a-2', 'a-3']);
      expect(state.selectedDay, 14);
      expect(state.currentDoctorId, 'doc-1');
      expect(state.selectedDayAssignments.map((a) => a.id).toList(), [
        'a-2',
        'a-3',
      ]);
    });

    test('loadInitialSchedule falls back to latest published month when current month is unpublished', () async {
      fakeRepository.publishedMonthsToReturn = const ['2026-10'];
      final container = createContainer(user: doctorUser);

      await container
          .read(publishedScheduleControllerProvider.notifier)
          .loadInitialSchedule(now: DateTime(2026, 11, 14));

      final state = container.read(publishedScheduleControllerProvider);
      expect(state.selectedMonth, '2026-10');
      expect(state.isMonthPublished, isTrue);
      expect(state.selectedDay, 1);
      expect(state.assignments.map((a) => a.id).toList(), ['a-oct-1']);
      expect(fakeRepository.capturedTargetMonth, '2026-10');
    });

    test('loadInitialSchedule handles empty publishedMonths cleanly without fetching assignments', () async {
      fakeRepository.publishedMonthsToReturn = const [];
      final container = createContainer(user: doctorUser);

      await container
          .read(publishedScheduleControllerProvider.notifier)
          .loadInitialSchedule(now: DateTime(2026, 11, 14));

      final state = container.read(publishedScheduleControllerProvider);
      expect(state.selectedMonth, '2026-11');
      expect(state.isMonthPublished, isFalse);
      expect(state.assignments, isEmpty);
      expect(state.selectedDay, 14);
      expect(fakeRepository.fetchAssignmentsCalls, 0);
    });

    test('selectMonth switches month, fetches assignments, and resets selectedDay to 1', () async {
      final container = createContainer(user: doctorUser);
      final notifier =
          container.read(publishedScheduleControllerProvider.notifier);

      await notifier.loadInitialSchedule(now: DateTime(2026, 11, 14));
      await notifier.selectMonth('2026-10');

      final state = container.read(publishedScheduleControllerProvider);
      expect(state.selectedMonth, '2026-10');
      expect(state.isMonthPublished, isTrue);
      expect(state.selectedDay, 1);
      expect(state.assignments.map((a) => a.id).toList(), ['a-oct-1']);
      expect(fakeRepository.capturedTargetMonth, '2026-10');
    });

    test('setFilter toggles All Shifts vs My Shifts and selectDay filters day assignments', () async {
      final container = createContainer(user: doctorUser);
      final notifier =
          container.read(publishedScheduleControllerProvider.notifier);

      await notifier.loadInitialSchedule(now: DateTime(2026, 11, 14));
      notifier.setFilter(ScheduleFilter.myShifts);

      var state = container.read(publishedScheduleControllerProvider);
      expect(state.filter, ScheduleFilter.myShifts);
      expect(state.filteredAssignments.map((a) => a.id).toList(), ['a-1', 'a-3']);
      expect(state.selectedDayAssignments.map((a) => a.id).toList(), ['a-3']);

      notifier.selectDay(10);
      state = container.read(publishedScheduleControllerProvider);
      expect(state.selectedDay, 10);
      expect(state.selectedDayAssignments.map((a) => a.id).toList(), ['a-1']);

      notifier.setFilter(ScheduleFilter.allShifts);
      state = container.read(publishedScheduleControllerProvider);
      expect(state.filteredAssignments.length, 3);
    });

    test('does nothing when user is null or superAdmin without departmentId', () async {
      const superAdmin = User(
        id: 'user-sa',
        email: 'root@hospital.org',
        fullName: 'Super Admin',
        role: UserRole.superAdmin,
      );

      for (final user in <User?>[null, superAdmin]) {
        final container = createContainer(user: user);
        await container
            .read(publishedScheduleControllerProvider.notifier)
            .loadInitialSchedule(now: DateTime(2026, 11, 14));

        expect(fakeRepository.fetchPublishedMonthsCalls, 0);
        expect(fakeRepository.fetchAssignmentsCalls, 0);
      }
    });

    test('sets errorMessage and stops loading on ApiException', () async {
      fakeRepository.exceptionToThrow = const ApiException(
        type: ApiErrorType.server,
        statusCode: 500,
        message: 'Failed to load published schedule',
      );
      final container = createContainer(user: doctorUser);

      await container
          .read(publishedScheduleControllerProvider.notifier)
          .loadInitialSchedule(now: DateTime(2026, 11, 14));

      final state = container.read(publishedScheduleControllerProvider);
      expect(state.isLoading, isFalse);
      expect(state.errorMessage, 'Failed to load published schedule');
    });
  });
}
