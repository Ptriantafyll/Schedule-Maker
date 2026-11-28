import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:frontend/features/admin/domain/models/roster_doctor.dart';
import 'package:frontend/features/admin/domain/models/roster_position.dart';
import 'package:frontend/features/admin/domain/models/roster_team.dart';
import 'package:frontend/features/dashboard/data/datasources/dashboard_remote_data_source.dart';
import 'package:frontend/features/dashboard/domain/models/published_assignment.dart';

final dashboardRepositoryProvider = Provider<DashboardRepository>((ref) {
  final remoteDatasource = ref.watch(dashboardRemoteDataSourceProvider);
  return DashboardRepositoryImpl(remoteDataSource: remoteDatasource);
});

abstract class DashboardRepository {
  Future<List<PublishedAssignment>> fetchPublishedAssignments({
    required String targetMonth,
  });

  Future<List<RosterDoctor>> fetchDoctorRoster();

  Future<List<RosterTeam>> fetchTeams();

  Future<List<RosterPosition>> fetchPositions();

  Future<List<String>> fetchPublishedMonths();

  Future<List<String>> fetchDoctorPositionIds({required String doctorId});
}

class DashboardRepositoryImpl implements DashboardRepository {
  DashboardRepositoryImpl({required this.remoteDataSource});

  final DashboardRemoteDataSource remoteDataSource;

  @override
  Future<List<PublishedAssignment>> fetchPublishedAssignments({
    required String targetMonth,
  }) => remoteDataSource.fetchPublishedAssignments(targetMonth: targetMonth);

  @override
  Future<List<RosterDoctor>> fetchDoctorRoster() =>
      remoteDataSource.fetchDoctorRoster();

  @override
  Future<List<RosterTeam>> fetchTeams() => remoteDataSource.fetchTeams();

  @override
  Future<List<RosterPosition>> fetchPositions() =>
      remoteDataSource.fetchPositions();

  @override
  Future<List<String>> fetchPublishedMonths() =>
      remoteDataSource.fetchPublishedMonths();

  @override
  Future<List<String>> fetchDoctorPositionIds({required String doctorId}) =>
      remoteDataSource.fetchDoctorPositionIds(doctorId: doctorId);
}
