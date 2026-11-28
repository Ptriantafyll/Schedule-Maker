import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:frontend/core/network/api_exception.dart';
import 'package:frontend/features/admin/domain/models/roster_doctor.dart';
import 'package:frontend/features/admin/domain/models/roster_position.dart';
import 'package:frontend/features/admin/domain/models/roster_team.dart';
import 'package:frontend/features/auth/domain/models/user.dart';
import 'package:frontend/features/auth/domain/models/user_role.dart';
import 'package:frontend/features/auth/presentation/controllers/auth_controller.dart';
import 'package:frontend/features/dashboard/data/repositories/dashboard_repository.dart';
import 'package:frontend/features/dashboard/domain/models/published_assignment.dart';
import 'package:frontend/features/dashboard/presentation/state/dashboard_state.dart';

export 'package:frontend/features/dashboard/presentation/state/dashboard_state.dart';

class DashboardController extends Notifier<DashboardState> {
  @override
  DashboardState build() => const DashboardState();

  List<PublishedAssignment> _myAssignments(
    List<PublishedAssignment> assignments,
    User currentUser,
  ) {
    if (currentUser.doctorId != null) {
      return [...assignments.where((x) => x.doctorId == currentUser.doctorId)];
    }
    return [];
  }

  String? _resolveTeamName(
    String? doctorId,
    List<RosterDoctor> roster,
    List<RosterTeam> teams,
  ) {
    if (doctorId == null) return null;

    String? teamId;
    for (final doctor in roster) {
      if (doctor.id == doctorId) {
        teamId = doctor.teamId;
        break;
      }
    }

    if (teamId == null) return null;
    for (final team in teams) {
      if (team.id == teamId) return team.name;
    }

    return null;
  }

  List<String> _resolvePositionNames(
    List<String> positionIds,
    List<RosterPosition> positions,
  ) {
    if (positionIds.isEmpty) return const [];
    final byId = {for (final pos in positions) pos.id: pos.name};
    return [
      for (final id in positionIds)
        if (byId.containsKey(id)) byId[id]!,
    ];
  }

  Future<void> loadDashboard({DateTime? now}) async {
    final currentUser = ref.read(currentUserProvider);
    if (currentUser == null ||
        !currentUser.role.requiresDepartment ||
        currentUser.departmentId == null) {
      return;
    }

    // shortcut: substring ISO format assumes 4-digit year (1000..9999).
    final isoDate = (now ?? DateTime.now()).toIso8601String();
    final targetMonth = isoDate.substring(0, 7);
    final todayKey = isoDate.substring(0, 10);

    state = state.copyWith(isLoading: true, clearError: true);
    try {
      final repo = ref.read(dashboardRepositoryProvider);
      final results = await Future.wait([
        repo.fetchPublishedMonths(),
        repo.fetchDoctorRoster(),
        repo.fetchPositions(),
        repo.fetchTeams(),
        currentUser.role == UserRole.doctor && currentUser.doctorId != null
            ? repo.fetchDoctorPositionIds(doctorId: currentUser.doctorId!)
            : Future.value(const <String>[]),
      ]);
      final publishedMonths = results[0] as List<String>;
      final roster = results[1] as List<RosterDoctor>;
      final positions = results[2] as List<RosterPosition>;
      final teams = results[3] as List<RosterTeam>;
      final doctorPositionIds = results[4] as List<String>;

      final isMonthPublished = publishedMonths.contains(targetMonth);
      final assignments = isMonthPublished
          ? PublishedAssignment.sortByDate(
              await repo.fetchPublishedAssignments(targetMonth: targetMonth),
            )
          : const <PublishedAssignment>[];

      final myAssignments = _myAssignments(assignments, currentUser);
      final upcomingShifts = myAssignments
          .where((a) => a.date.compareTo(todayKey) >= 0)
          .toList();
      final nextShift = upcomingShifts.isNotEmpty ? upcomingShifts.first : null;
      final todayAssignments = assignments
          .where((a) => a.date == todayKey)
          .toList();
      final teamName = _resolveTeamName(currentUser.doctorId, roster, teams);
      final eligiblePositionNames = _resolvePositionNames(
        doctorPositionIds,
        positions,
      );

      state = state.copyWith(
        targetMonth: targetMonth,
        isMonthPublished: isMonthPublished,
        publishedMonths: publishedMonths,
        assignments: assignments,
        myAssignments: myAssignments,
        nextShift: nextShift,
        clearNextShift: nextShift == null,
        upcomingShifts: upcomingShifts,
        todayAssignments: todayAssignments,
        totalDutiesCount: currentUser.role == UserRole.doctor
            ? myAssignments.length
            : assignments.length,
        weekendDutiesCount: myAssignments.where((a) => a.isWeekend).length,
        teamName: teamName,
        clearTeamName: teamName == null,
        eligiblePositionNames: eligiblePositionNames,
        rosterHeadcount: roster.length,
      );
    } catch (e) {
      state = state.copyWith(errorMessage: extractApiErrorMessage(e));
    } finally {
      state = state.copyWith(isLoading: false);
    }
  }
}

final dashboardControllerProvider =
    NotifierProvider<DashboardController, DashboardState>(
      DashboardController.new,
    );
