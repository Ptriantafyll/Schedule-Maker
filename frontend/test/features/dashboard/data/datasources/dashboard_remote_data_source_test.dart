import 'package:dio/dio.dart';
import 'package:flutter_test/flutter_test.dart';
import 'package:frontend/core/network/api_client.dart';
import 'package:frontend/core/network/api_exception.dart';
import 'package:frontend/features/admin/domain/models/roster_doctor.dart';
import 'package:frontend/features/admin/domain/models/roster_position.dart';
import 'package:frontend/features/admin/domain/models/roster_team.dart';
import 'package:frontend/features/dashboard/data/datasources/dashboard_remote_data_source.dart';
import 'package:frontend/features/dashboard/domain/models/published_assignment.dart';

class FakeApiClient implements ApiClient {
  String? capturedMethod;
  String? capturedPath;
  Map<String, dynamic>? capturedQueryParams;
  Object? nextResponseData;
  ApiException? exceptionToThrow;

  @override
  Future<Response<T>> get<T>(
    String path, {
    Map<String, dynamic>? queryParameters,
    bool requiresAuth = true,
    ResponseType? responseType,
  }) async {
    capturedMethod = 'GET';
    capturedPath = path;
    capturedQueryParams = queryParameters;
    if (exceptionToThrow != null) throw exceptionToThrow!;
    return Response<T>(
      data: nextResponseData as T,
      statusCode: 200,
      requestOptions: RequestOptions(path: path),
    );
  }

  @override
  Future<Response<T>> post<T>(
    String path, {
    Object? data,
    Map<String, dynamic>? queryParameters,
    String? contentType,
    bool requiresAuth = true,
  }) => throw UnimplementedError();

  @override
  Future<Response<T>> patch<T>(
    String path, {
    Object? data,
    Map<String, dynamic>? queryParameters,
    String? contentType,
    bool requiresAuth = true,
  }) => throw UnimplementedError();

  @override
  Future<Response<T>> delete<T>(
    String path, {
    Object? data,
    Map<String, dynamic>? queryParameters,
    String? contentType,
    bool requiresAuth = true,
  }) => throw UnimplementedError();
}

void main() {
  late FakeApiClient fakeApiClient;
  late DashboardRemoteDataSource dataSource;

  setUp(() {
    fakeApiClient = FakeApiClient();
    dataSource = DashboardRemoteDataSource(fakeApiClient);
  });

  group('fetchPublishedMonths', () {
    test('calls GET /api/v1/shifts/published-months and parses month strings', () async {
      fakeApiClient.nextResponseData = ['2026-12', '2026-11'];

      final months = await dataSource.fetchPublishedMonths();

      expect(fakeApiClient.capturedMethod, 'GET');
      expect(fakeApiClient.capturedPath, '/api/v1/shifts/published-months');
      expect(months, ['2026-12', '2026-11']);
    });

    test('propagates ApiException on error', () async {
      fakeApiClient.exceptionToThrow = const ApiException(
        type: ApiErrorType.server,
        statusCode: 500,
        message: 'Server error',
      );

      await expectLater(
        () => dataSource.fetchPublishedMonths(),
        throwsA(isA<ApiException>()),
      );
    });
  });

  group('fetchPublishedAssignments', () {
    test(
      'calls GET /api/v1/shifts/assignments with target_month query param and parses assignments',
      () async {
        fakeApiClient.nextResponseData = [
          {
            'id': 'assign-1',
            'doctor_id': 'doc-1',
            'shift_id': 'shift-1',
            'date': '2026-11-14',
            'doctor_name': 'Dr. Alice',
            'position_id': 'pos-1',
            'position_name': 'Emergency',
            'shift_name': 'Night',
          },
        ];

        final assignments = await dataSource.fetchPublishedAssignments(
          targetMonth: '2026-11',
        );

        expect(fakeApiClient.capturedMethod, 'GET');
        expect(fakeApiClient.capturedPath, '/api/v1/shifts/assignments');
        expect(fakeApiClient.capturedQueryParams, {'target_month': '2026-11'});
        expect(assignments, const [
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
        ]);
      },
    );

    test('propagates ApiException on error', () async {
      fakeApiClient.exceptionToThrow = const ApiException(
        type: ApiErrorType.notFound,
        statusCode: 404,
        message: 'No published schedule found',
      );

      await expectLater(
        () => dataSource.fetchPublishedAssignments(targetMonth: '2026-11'),
        throwsA(isA<ApiException>()),
      );
    });
  });

  group('fetchDoctorRoster', () {
    test('calls GET /api/v1/doctors/roster and maps items to RosterDoctor', () async {
      fakeApiClient.nextResponseData = [
        {
          'id': 'doc-1',
          'name': 'Dr. Alice',
          'department_id': 'dept-1',
          'team_id': 'team-1',
        },
        {
          'id': 'doc-2',
          'name': 'Dr. Bob',
          'department_id': 'dept-1',
          'team_id': null,
        },
      ];

      final doctors = await dataSource.fetchDoctorRoster();

      expect(fakeApiClient.capturedMethod, 'GET');
      expect(fakeApiClient.capturedPath, '/api/v1/doctors/roster');
      expect(doctors, const [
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
          teamId: null,
          positionIds: [],
        ),
      ]);
    });
  });

  group('fetchDoctorPositionIds', () {
    test('calls GET /api/v1/doctors/doc-1/position and extracts position_id strings', () async {
      fakeApiClient.nextResponseData = [
        {
          'id': 'dp-1',
          'doctor_id': 'doc-1',
          'position_id': 'pos-1',
        },
        {
          'id': 'dp-2',
          'doctor_id': 'doc-1',
          'position_id': 'pos-2',
        },
      ];

      final positionIds = await dataSource.fetchDoctorPositionIds(
        doctorId: 'doc-1',
      );

      expect(fakeApiClient.capturedMethod, 'GET');
      expect(fakeApiClient.capturedPath, '/api/v1/doctors/doc-1/position');
      expect(positionIds, ['pos-1', 'pos-2']);
    });

    test('throws FormatException when position_id is missing or not a string', () async {
      fakeApiClient.nextResponseData = [
        {'id': 'dp-1', 'doctor_id': 'doc-1'},
      ];

      await expectLater(
        () => dataSource.fetchDoctorPositionIds(doctorId: 'doc-1'),
        throwsA(isA<FormatException>()),
      );
    });
  });

  group('fetchTeams', () {
    test('calls GET /api/v1/teams/ and parses RosterTeam list', () async {
      fakeApiClient.nextResponseData = [
        {
          'id': 'team-1',
          'name': 'Blue Team',
          'department_id': 'dept-1',
        },
      ];

      final teams = await dataSource.fetchTeams();

      expect(fakeApiClient.capturedMethod, 'GET');
      expect(fakeApiClient.capturedPath, '/api/v1/teams/');
      expect(teams, const [
        RosterTeam(
          id: 'team-1',
          name: 'Blue Team',
          departmentId: 'dept-1',
        ),
      ]);
    });
  });

  group('fetchPositions', () {
    test('calls GET /api/v1/positions/ and parses RosterPosition list', () async {
      fakeApiClient.nextResponseData = [
        {
          'id': 'pos-1',
          'name': 'Emergency',
          'department_id': 'dept-1',
          'duty_days': [0, 1, 2, 3, 4, 5, 6],
        },
      ];

      final positions = await dataSource.fetchPositions();

      expect(fakeApiClient.capturedMethod, 'GET');
      expect(fakeApiClient.capturedPath, '/api/v1/positions/');
      expect(positions, const [
        RosterPosition(
          id: 'pos-1',
          name: 'Emergency',
          departmentId: 'dept-1',
          dutyDays: [0, 1, 2, 3, 4, 5, 6],
        ),
      ]);
    });
  });
}
