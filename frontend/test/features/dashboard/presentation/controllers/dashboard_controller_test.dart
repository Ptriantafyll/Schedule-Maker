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
import 'package:frontend/features/dashboard/presentation/controllers/dashboard_controller.dart';

class FakeDashboardRepository implements DashboardRepository {
  List<String> publishedMonthsToReturn = const [];
  List<PublishedAssignment> assignmentsToReturn = const [];
  List<RosterDoctor> rosterToReturn = const [];
  List<String> doctorPositionIdsToReturn = const [];
  List<RosterTeam> teamsToReturn = const [];
  List<RosterPosition> positionsToReturn = const [];

  Exception? exceptionToThrow;

  int fetchPublishedMonthsCalls = 0;
  int fetchAssignmentsCalls = 0;
  int fetchRosterCalls = 0;
  int fetchDoctorPositionIdsCalls = 0;
  String? capturedTargetMonth;
  String? capturedDoctorId;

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
    return assignmentsToReturn;
  }

  @override
  Future<List<RosterDoctor>> fetchDoctorRoster() async {
    fetchRosterCalls++;
    if (exceptionToThrow != null) throw exceptionToThrow!;
    return rosterToReturn;
  }

  @override
  Future<List<String>> fetchDoctorPositionIds({
    required String doctorId,
  }) async {
    fetchDoctorPositionIdsCalls++;
    capturedDoctorId = doctorId;
    if (exceptionToThrow != null) throw exceptionToThrow!;
    return doctorPositionIdsToReturn;
  }

  @override
  Future<List<RosterTeam>> fetchTeams() async {
    if (exceptionToThrow != null) throw exceptionToThrow!;
    return teamsToReturn;
  }

  @override
  Future<List<RosterPosition>> fetchPositions() async {
    if (exceptionToThrow != null) throw exceptionToThrow!;
    return positionsToReturn;
  }
}

void main() {
  late FakeDashboardRepository fakeRepository;

  const teams = [
    RosterTeam(id: 'team-1', name: 'Alpha Team', departmentId: 'dept-1'),
    RosterTeam(id: 'team-2', name: 'Beta Team', departmentId: 'dept-1'),
  ];

  const positions = [
    RosterPosition(
      id: 'pos-1',
      name: 'Emergency',
      departmentId: 'dept-1',
      dutyDays: [0, 1, 2, 3, 4, 5, 6],
    ),
    RosterPosition(
      id: 'pos-2',
      name: 'ICU',
      departmentId: 'dept-1',
      dutyDays: [0, 1, 2, 3, 4],
    ),
    RosterPosition(
      id: 'pos-3',
      name: 'Ward',
      departmentId: 'dept-1',
      dutyDays: [0, 1, 2, 3, 4],
    ),
  ];

  const roster = [
    RosterDoctor(
      id: 'doc-1',
      name: 'Dr. Alice',
      departmentId: 'dept-1',
      teamId: 'team-1',
      positionIds: [],
    ),
    RosterDoctor(
      id: 'doc-2',
      name: 'Dr. Bob',
      departmentId: 'dept-1',
      teamId: 'team-2',
      positionIds: [],
    ),
  ];

  // November 2026:
  // 2026-11-07 = Saturday (past if now is 2026-11-10)
  // 2026-11-10 = Tuesday (today)
  // 2026-11-14 = Saturday (upcoming weekend)
  // 2026-11-18 = Wednesday (upcoming weekday)
  const assignments = [
    PublishedAssignment(
      id: 'a-4',
      doctorId: 'doc-1',
      shiftId: 'shift-1',
      date: '2026-11-18',
      doctorName: 'Dr. Alice',
      positionId: 'pos-2',
      positionName: 'ICU',
      shiftName: 'Day',
    ),
    PublishedAssignment(
      id: 'a-1',
      doctorId: 'doc-1',
      shiftId: 'shift-1',
      date: '2026-11-07',
      doctorName: 'Dr. Alice',
      positionId: 'pos-1',
      positionName: 'Emergency',
      shiftName: 'Night',
    ),
    PublishedAssignment(
      id: 'a-2',
      doctorId: 'doc-2',
      shiftId: 'shift-1',
      date: '2026-11-10',
      doctorName: 'Dr. Bob',
      positionId: 'pos-1',
      positionName: 'Emergency',
      shiftName: 'Day',
    ),
    PublishedAssignment(
      id: 'a-3',
      doctorId: 'doc-1',
      shiftId: 'shift-2',
      date: '2026-11-14',
      doctorName: 'Dr. Alice',
      positionId: 'pos-1',
      positionName: 'Emergency',
      shiftName: 'Night',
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
    fakeRepository = FakeDashboardRepository()
      ..publishedMonthsToReturn = const ['2026-11', '2026-10']
      ..assignmentsToReturn = assignments
      ..rosterToReturn = roster
      ..doctorPositionIdsToReturn = const ['pos-1', 'pos-2']
      ..teamsToReturn = teams
      ..positionsToReturn = positions;
  });

  group('DashboardController', () {
    test('computes doctor metrics, sorted shifts, team, and positions', () async {
      const doctorUser = User(
        id: 'user-1',
        email: 'alice@hospital.org',
        fullName: 'Dr. Alice',
        role: UserRole.doctor,
        departmentId: 'dept-1',
        doctorId: 'doc-1',
      );
      final container = createContainer(user: doctorUser);

      await container
          .read(dashboardControllerProvider.notifier)
          .loadDashboard(now: DateTime(2026, 11, 10));

      final state = container.read(dashboardControllerProvider);
      expect(state.isLoading, isFalse);
      expect(state.errorMessage, isNull);
      expect(state.targetMonth, '2026-11');
      expect(state.isMonthPublished, isTrue);
      expect(state.publishedMonths, const ['2026-11', '2026-10']);
      expect(fakeRepository.capturedTargetMonth, '2026-11');
      expect(fakeRepository.capturedDoctorId, 'doc-1');

      // Doctor-scoped metrics sorted chronologically
      expect(state.myAssignments.map((a) => a.id).toList(), [
        'a-1',
        'a-3',
        'a-4',
      ]);
      expect(state.nextShift?.id, 'a-3');
      expect(state.upcomingShifts.map((a) => a.id).toList(), ['a-3', 'a-4']);
      expect(state.totalDutiesCount, 3);
      expect(state.weekendDutiesCount, 2);
      expect(state.teamName, 'Alpha Team');
      expect(state.eligiblePositionNames, const ['Emergency', 'ICU']);
      expect(state.rosterHeadcount, 2);
    });

    test('computes department overview metrics for departmentAdmin and viewer', () async {
      for (final role in [UserRole.departmentAdmin, UserRole.viewer]) {
        final user = User(
          id: 'user-admin',
          email: 'staff@hospital.org',
          fullName: 'Staff User',
          role: role,
          departmentId: 'dept-1',
        );
        final container = createContainer(user: user);

        await container
            .read(dashboardControllerProvider.notifier)
            .loadDashboard(now: DateTime(2026, 11, 10));

        final state = container.read(dashboardControllerProvider);
        expect(state.isLoading, isFalse);
        expect(state.errorMessage, isNull);
        expect(state.targetMonth, '2026-11');
        expect(state.isMonthPublished, isTrue);
        expect(state.todayAssignments.map((a) => a.id).toList(), ['a-2']);
        expect(state.totalDutiesCount, 4);
        expect(state.rosterHeadcount, 2);
        expect(state.myAssignments, isEmpty);
        expect(state.nextShift, isNull);
        expect(fakeRepository.fetchDoctorPositionIdsCalls, 0);
      }
    });

    test('skips assignments fetch when target month is not published yet', () async {
      fakeRepository.publishedMonthsToReturn = const ['2026-10'];
      const doctorUser = User(
        id: 'user-1',
        email: 'alice@hospital.org',
        fullName: 'Dr. Alice',
        role: UserRole.doctor,
        departmentId: 'dept-1',
        doctorId: 'doc-1',
      );
      final container = createContainer(user: doctorUser);

      await container
          .read(dashboardControllerProvider.notifier)
          .loadDashboard(now: DateTime(2026, 11, 10));

      final state = container.read(dashboardControllerProvider);
      expect(state.isLoading, isFalse);
      expect(state.errorMessage, isNull);
      expect(state.targetMonth, '2026-11');
      expect(state.isMonthPublished, isFalse);
      expect(state.assignments, isEmpty);
      expect(state.myAssignments, isEmpty);
      expect(state.nextShift, isNull);
      expect(state.totalDutiesCount, 0);
      expect(state.teamName, 'Alpha Team');
      expect(state.eligiblePositionNames, const ['Emergency', 'ICU']);
      expect(fakeRepository.fetchAssignmentsCalls, 0);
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
            .read(dashboardControllerProvider.notifier)
            .loadDashboard(now: DateTime(2026, 11, 10));

        final state = container.read(dashboardControllerProvider);
        expect(state.isLoading, isFalse);
        expect(state.errorMessage, isNull);
        expect(fakeRepository.fetchPublishedMonthsCalls, 0);
        expect(fakeRepository.fetchAssignmentsCalls, 0);
        expect(fakeRepository.fetchRosterCalls, 0);
      }
    });

    test('sets errorMessage and stops loading on ApiException', () async {
      fakeRepository.exceptionToThrow = const ApiException(
        type: ApiErrorType.server,
        statusCode: 500,
        message: 'Dashboard unavailable',
      );
      const doctorUser = User(
        id: 'user-1',
        email: 'alice@hospital.org',
        fullName: 'Dr. Alice',
        role: UserRole.doctor,
        departmentId: 'dept-1',
        doctorId: 'doc-1',
      );
      final container = createContainer(user: doctorUser);

      await container
          .read(dashboardControllerProvider.notifier)
          .loadDashboard(now: DateTime(2026, 11, 10));

      final state = container.read(dashboardControllerProvider);
      expect(state.isLoading, isFalse);
      expect(state.errorMessage, 'Dashboard unavailable');
    });
  });
}
