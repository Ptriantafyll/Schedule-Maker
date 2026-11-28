import 'package:flutter_test/flutter_test.dart';
import 'package:frontend/core/network/api_exception.dart';
import 'package:frontend/features/admin/domain/models/roster_doctor.dart';
import 'package:frontend/features/admin/domain/models/roster_position.dart';
import 'package:frontend/features/admin/domain/models/roster_team.dart';
import 'package:frontend/features/dashboard/data/datasources/dashboard_remote_data_source.dart';
import 'package:frontend/features/dashboard/data/repositories/dashboard_repository.dart';
import 'package:frontend/features/dashboard/domain/models/published_assignment.dart';

class FakeDashboardRemoteDataSource implements DashboardRemoteDataSource {
  List<String> monthsToReturn = const [];
  List<PublishedAssignment> assignmentsToReturn = const [];
  List<RosterDoctor> rosterToReturn = const [];
  List<String> positionIdsToReturn = const [];
  List<RosterTeam> teamsToReturn = const [];
  List<RosterPosition> positionsToReturn = const [];

  String? capturedTargetMonth;
  String? capturedDoctorId;
  ApiException? exceptionToThrow;

  @override
  Future<List<String>> fetchPublishedMonths() async {
    if (exceptionToThrow != null) throw exceptionToThrow!;
    return monthsToReturn;
  }

  @override
  Future<List<PublishedAssignment>> fetchPublishedAssignments({
    required String targetMonth,
  }) async {
    capturedTargetMonth = targetMonth;
    if (exceptionToThrow != null) throw exceptionToThrow!;
    return assignmentsToReturn;
  }

  @override
  Future<List<RosterDoctor>> fetchDoctorRoster() async {
    if (exceptionToThrow != null) throw exceptionToThrow!;
    return rosterToReturn;
  }

  @override
  Future<List<String>> fetchDoctorPositionIds({
    required String doctorId,
  }) async {
    capturedDoctorId = doctorId;
    if (exceptionToThrow != null) throw exceptionToThrow!;
    return positionIdsToReturn;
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
  late FakeDashboardRemoteDataSource fakeRemoteDataSource;
  late DashboardRepository repository;

  setUp(() {
    fakeRemoteDataSource = FakeDashboardRemoteDataSource();
    repository = DashboardRepositoryImpl(
      remoteDataSource: fakeRemoteDataSource,
    );
  });

  test('fetchPublishedMonths delegates to remote data source', () async {
    fakeRemoteDataSource.monthsToReturn = const ['2026-12', '2026-11'];

    final result = await repository.fetchPublishedMonths();

    expect(result, const ['2026-12', '2026-11']);
  });

  test('fetchPublishedAssignments delegates targetMonth and returns assignments', () async {
    const assignments = [
      PublishedAssignment(
        id: 'assign-1',
        doctorId: 'doc-1',
        shiftId: 'shift-1',
        date: '2026-11-14',
        doctorName: 'Dr. Alice',
        positionId: 'pos-1',
        positionName: 'Emergency',
        shiftName: 'Night',
      ),
    ];
    fakeRemoteDataSource.assignmentsToReturn = assignments;

    final result = await repository.fetchPublishedAssignments(
      targetMonth: '2026-11',
    );

    expect(fakeRemoteDataSource.capturedTargetMonth, '2026-11');
    expect(result, assignments);
  });

  test('fetchDoctorRoster delegates to remote data source', () async {
    const doctors = [
      RosterDoctor(
        id: 'doc-1',
        name: 'Dr. Alice',
        departmentId: 'dept-1',
        teamId: 'team-1',
        positionIds: [],
      ),
    ];
    fakeRemoteDataSource.rosterToReturn = doctors;

    final result = await repository.fetchDoctorRoster();

    expect(result, doctors);
  });

  test('fetchDoctorPositionIds delegates doctorId and returns position IDs', () async {
    fakeRemoteDataSource.positionIdsToReturn = const ['pos-1', 'pos-2'];

    final result = await repository.fetchDoctorPositionIds(doctorId: 'doc-1');

    expect(fakeRemoteDataSource.capturedDoctorId, 'doc-1');
    expect(result, const ['pos-1', 'pos-2']);
  });

  test('fetchTeams delegates to remote data source', () async {
    const teams = [
      RosterTeam(
        id: 'team-1',
        name: 'Blue Team',
        departmentId: 'dept-1',
      ),
    ];
    fakeRemoteDataSource.teamsToReturn = teams;

    final result = await repository.fetchTeams();

    expect(result, teams);
  });

  test('fetchPositions delegates to remote data source', () async {
    const positions = [
      RosterPosition(
        id: 'pos-1',
        name: 'Emergency',
        departmentId: 'dept-1',
        dutyDays: [0, 1, 2, 3, 4, 5, 6],
      ),
    ];
    fakeRemoteDataSource.positionsToReturn = positions;

    final result = await repository.fetchPositions();

    expect(result, positions);
  });

  test('propagates ApiException thrown by remote data source', () async {
    fakeRemoteDataSource.exceptionToThrow = const ApiException(
      type: ApiErrorType.server,
      statusCode: 500,
      message: 'Backend unavailable',
    );

    await expectLater(
      () => repository.fetchPublishedMonths(),
      throwsA(isA<ApiException>()),
    );
  });
}
