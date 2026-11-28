import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:frontend/core/network/api_client.dart';
import 'package:frontend/features/admin/data/dtos/roster_doctor_dto.dart';
import 'package:frontend/features/admin/data/dtos/roster_position_dto.dart';
import 'package:frontend/features/admin/data/dtos/roster_team_dto.dart';
import 'package:frontend/features/admin/domain/models/roster_doctor.dart';
import 'package:frontend/features/admin/domain/models/roster_position.dart';
import 'package:frontend/features/admin/domain/models/roster_team.dart';
import 'package:frontend/features/dashboard/domain/models/published_assignment.dart';
import 'package:frontend/features/dashboard/data/dtos/published_assignment_dto.dart';

final dashboardRemoteDataSourceProvider = Provider<DashboardRemoteDataSource>((
  ref,
) {
  final apiClient = ref.watch(apiClientProvider);
  return DashboardRemoteDataSource(apiClient);
});

class DashboardRemoteDataSource {
  DashboardRemoteDataSource(this._apiClient);

  final ApiClient _apiClient;

  Future<List<PublishedAssignment>> fetchPublishedAssignments({
    required String targetMonth,
  }) => _apiClient.fetchList(
    '/api/v1/shifts/assignments',
    (json) => PublishedAssignmentDto.fromJson(json).toDomain(),
    queryParameters: {'target_month': targetMonth},
  );

  Future<List<RosterDoctor>> fetchDoctorRoster() => _apiClient.fetchList(
    '/api/v1/doctors/roster',
    (json) => RosterDoctorDto.fromJson(json).toDomain(),
  );

  Future<List<RosterTeam>> fetchTeams() => _apiClient.fetchList(
    '/api/v1/teams/',
    (json) => RosterTeamDto.fromJson(json).toDomain(),
  );

  Future<List<RosterPosition>> fetchPositions() => _apiClient.fetchList(
    '/api/v1/positions/',
    (json) => RosterPositionDto.fromJson(json).toDomain(),
  );

  Future<List<String>> fetchPublishedMonths() async {
    final response = await _apiClient.get<List<dynamic>>(
      '/api/v1/shifts/published-months',
    );
    final rawList = response.data ?? const <dynamic>[];

    return rawList.map((item) => item as String).toList();
  }

  Future<List<String>> fetchDoctorPositionIds({required String doctorId}) =>
      _apiClient.fetchList('/api/v1/doctors/$doctorId/position', (json) {
        final positionId = json['position_id'];
        if (positionId is! String) {
          throw const FormatException(
            'Missing required "position_id" in doctor position JSON',
          );
        }
        return positionId;
      });
}
