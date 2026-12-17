import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:frontend/core/network/api_exception.dart';
import 'package:frontend/features/admin/data/repositories/roster_repository.dart';
import 'package:frontend/features/admin/domain/models/roster_doctor.dart';
import 'package:frontend/features/admin/domain/models/roster_position.dart';
import 'package:frontend/features/admin/domain/models/roster_shift.dart';
import 'package:frontend/features/admin/domain/models/roster_team.dart';
import 'package:frontend/features/admin/domain/models/staff_invitation.dart';
import 'package:frontend/features/admin/presentation/state/roster_management_state.dart';

export 'package:frontend/features/admin/presentation/state/roster_management_state.dart';

class RosterManagementController extends Notifier<RosterManagementState> {
  @override
  RosterManagementState build() => const RosterManagementState();

  Future<bool> _mutate(
    Future<void> Function(RosterRepository repo) action,
  ) async {
    state = state.copyWith(isSaving: true, clearError: true);
    try {
      await action(ref.read(rosterRepositoryProvider));
      return true;
    } catch (e) {
      state = state.copyWith(errorMessage: extractApiErrorMessage(e));
      return false;
    } finally {
      state = state.copyWith(isSaving: false);
    }
  }

  Future<void> loadRoster() async {
    state = state.copyWith(isLoading: true, clearError: true);
    try {
      final repo = ref.read(rosterRepositoryProvider);
      final results = await Future.wait([
        repo.fetchTeams(),
        repo.fetchPositions(),
        repo.fetchShifts(),
        repo.fetchDoctors(),
        repo.fetchInvitations(),
      ]);
      state = state.copyWith(
        teams: results[0] as List<RosterTeam>,
        positions: results[1] as List<RosterPosition>,
        shifts: results[2] as List<RosterShift>,
        doctors: results[3] as List<RosterDoctor>,
        invitations: results[4] as List<StaffInvitation>,
      );
    } catch (e) {
      state = state.copyWith(errorMessage: extractApiErrorMessage(e));
    } finally {
      state = state.copyWith(isLoading: false);
    }
  }

  // ── Teams ──

  Future<bool> createTeam({
    required String name,
    List<String> doctorIds = const [],
  }) => _mutate((repo) async {
    final created = await repo.createTeam(name: name);
    final updatedDoctors = <String, RosterDoctor>{};
    try {
      for (final docId in doctorIds) {
        updatedDoctors[docId] = await repo.updateDoctor(
          doctorId: docId,
          teamId: created.id,
        );
      }
    } finally {
      state = state.copyWith(
        teams: [...state.teams, created],
        doctors: [
          for (final doc in state.doctors) updatedDoctors[doc.id] ?? doc,
        ],
      );
    }
  });

  Future<bool> setDoctorTeamMembership({
    required String doctorId,
    required String teamId,
    required bool isMember,
  }) => _mutate((repo) async {
    final updated = await repo.updateDoctor(
      doctorId: doctorId,
      teamId: isMember ? teamId : null,
      clearTeam: !isMember,
    );
    state = state.copyWith(
      doctors: [
        for (final doc in state.doctors) doc.id == doctorId ? updated : doc,
      ],
    );
  });

  Future<bool> updateTeam({required String teamId, required String name}) =>
      _mutate((repo) async {
        final updated = await repo.updateTeam(teamId: teamId, name: name);
        state = state.copyWith(
          teams: [for (final t in state.teams) t.id == teamId ? updated : t],
        );
      });

  Future<bool> deleteTeam({required String teamId}) => _mutate((repo) async {
    await repo.deleteTeam(teamId: teamId);
    state = state.copyWith(
      teams: state.teams.where((t) => t.id != teamId).toList(),
      doctors: [
        for (final doc in state.doctors)
          doc.teamId == teamId ? doc.copyWith(clearTeam: true) : doc,
      ],
    );
  });

  // ── Positions ──

  Future<bool> createPosition({
    required String name,
    required List<int> dutyDays,
    List<String> eligibleDoctorIds = const [],
  }) => _mutate((repo) async {
    final created = await repo.createPosition(name: name, dutyDays: dutyDays);
    final assignedDoctors = <String>{};
    try {
      for (final docId in eligibleDoctorIds) {
        await repo.assignPositionToDoctor(
          doctorId: docId,
          positionId: created.id,
        );
        assignedDoctors.add(docId);
      }
    } finally {
      state = state.copyWith(
        positions: [...state.positions, created],
        doctors: [
          for (final doc in state.doctors)
            assignedDoctors.contains(doc.id) &&
                    !doc.positionIds.contains(created.id)
                ? doc.copyWith(positionIds: [...doc.positionIds, created.id])
                : doc,
        ],
      );
    }
  });

  Future<bool> setDoctorPositionEligibility({
    required String doctorId,
    required String positionId,
    required bool isEligible,
  }) => _mutate((repo) async {
    if (isEligible) {
      await repo.assignPositionToDoctor(
        doctorId: doctorId,
        positionId: positionId,
      );
    } else {
      await repo.removePositionFromDoctor(
        doctorId: doctorId,
        positionId: positionId,
      );
    }
    state = state.copyWith(
      doctors: [
        for (final doc in state.doctors)
          if (doc.id == doctorId)
            doc.copyWith(
              positionIds: isEligible
                  ? (doc.positionIds.contains(positionId)
                        ? doc.positionIds
                        : [...doc.positionIds, positionId])
                  : doc.positionIds.where((id) => id != positionId).toList(),
            )
          else
            doc,
      ],
    );
  });

  Future<bool> updatePosition({
    required String positionId,
    String? name,
    List<int>? dutyDays,
  }) => _mutate((repo) async {
    final updated = await repo.updatePosition(
      positionId: positionId,
      name: name,
      dutyDays: dutyDays,
    );
    state = state.copyWith(
      positions: [
        for (final p in state.positions) p.id == positionId ? updated : p,
      ],
    );
  });

  Future<bool> deletePosition({required String positionId}) => _mutate((
    repo,
  ) async {
    await repo.deletePosition(positionId: positionId);
    final removedShiftIds = state.shifts
        .where((s) => s.positionId == positionId)
        .map((s) => s.id)
        .toSet();
    state = state.copyWith(
      positions: state.positions.where((p) => p.id != positionId).toList(),
      shifts: state.shifts.where((s) => s.positionId != positionId).toList(),
      selectedDoctorPreAssignments: state.selectedDoctorPreAssignments
          .where((pa) => !removedShiftIds.contains(pa.shiftId))
          .toList(),
      doctors: [
        for (final doc in state.doctors)
          doc.positionIds.contains(positionId)
              ? doc.copyWith(
                  positionIds: doc.positionIds
                      .where((id) => id != positionId)
                      .toList(),
                )
              : doc,
      ],
    );
  });

  // ── Shifts ──

  Future<bool> createShift({
    required String positionId,
    required String name,
    int doctorsPerShift = 1,
    bool grantsDayOff = false,
  }) => _mutate((repo) async {
    final created = await repo.createShift(
      positionId: positionId,
      name: name,
      doctorsPerShift: doctorsPerShift,
      grantsDayOff: grantsDayOff,
    );
    state = state.copyWith(shifts: [...state.shifts, created]);
  });

  Future<bool> updateShift({
    required String shiftId,
    String? name,
    int? doctorsPerShift,
    bool? grantsDayOff,
  }) => _mutate((repo) async {
    final updated = await repo.updateShift(
      shiftId: shiftId,
      name: name,
      doctorsPerShift: doctorsPerShift,
      grantsDayOff: grantsDayOff,
    );
    state = state.copyWith(
      shifts: [for (final s in state.shifts) s.id == shiftId ? updated : s],
    );
  });

  Future<bool> deleteShift({required String shiftId}) => _mutate((repo) async {
    await repo.deleteShift(shiftId: shiftId);
    state = state.copyWith(
      shifts: state.shifts.where((s) => s.id != shiftId).toList(),
      selectedDoctorPreAssignments: state.selectedDoctorPreAssignments
          .where((pa) => pa.shiftId != shiftId)
          .toList(),
    );
  });

  // ── Doctors & Position Eligibility ──

  Future<bool> createDoctor({
    required String name,
    String? teamId,
    bool isTrainee = false,
    List<String> positionIds = const [],
  }) => _mutate((repo) async {
    final created = await repo.createDoctor(
      name: name,
      teamId: teamId,
      isTrainee: isTrainee,
    );
    final assigned = <String>[];
    try {
      for (final posId in positionIds) {
        await repo.assignPositionToDoctor(
          doctorId: created.id,
          positionId: posId,
        );
        assigned.add(posId);
      }
    } finally {
      state = state.copyWith(
        doctors: [
          ...state.doctors,
          created.copyWith(positionIds: assigned),
        ],
      );
    }
  });

  Future<bool> updateDoctor({
    required RosterDoctor existingDoctor,
    required String name,
    required String? teamId,
    required List<String> positionIds,
    bool? isTrainee,
  }) => _mutate((repo) async {
    final clearTeam = existingDoctor.teamId != null && teamId == null;
    final teamChanged = existingDoctor.teamId != teamId;
    final nameChanged = existingDoctor.name != name;
    final isTraineeChanged =
        isTrainee != null && existingDoctor.isTrainee != isTrainee;

    var latest = existingDoctor;
    final syncedPositions = <String>{...existingDoctor.positionIds};
    try {
      if (nameChanged || teamChanged || isTraineeChanged) {
        latest = await repo.updateDoctor(
          doctorId: existingDoctor.id,
          name: nameChanged ? name : null,
          teamId: !clearTeam && teamChanged ? teamId : null,
          clearTeam: clearTeam,
          isTrainee: isTraineeChanged ? isTrainee : null,
        );
      }

      final existingSet = existingDoctor.positionIds.toSet();
      final targetSet = positionIds.toSet();
      for (final posId in targetSet.difference(existingSet)) {
        await repo.assignPositionToDoctor(
          doctorId: existingDoctor.id,
          positionId: posId,
        );
        syncedPositions.add(posId);
      }
      for (final posId in existingSet.difference(targetSet)) {
        await repo.removePositionFromDoctor(
          doctorId: existingDoctor.id,
          positionId: posId,
        );
        syncedPositions.remove(posId);
      }
    } finally {
      state = state.copyWith(
        doctors: [
          for (final d in state.doctors)
            d.id == existingDoctor.id
                ? latest.copyWith(positionIds: syncedPositions.toList())
                : d,
        ],
      );
    }
  });

  Future<bool> deleteDoctor({required String doctorId}) =>
      _mutate((repo) async {
        await repo.deleteDoctor(doctorId: doctorId);
        state = state.copyWith(
          doctors: state.doctors.where((d) => d.id != doctorId).toList(),
        );
      });

  // ── Doctor Unavailabilities & Pre-Assignments ──

  Future<void> loadDoctorDates(String doctorId) async {
    state = state.copyWith(
      isLoadingDates: true,
      clearError: true,
      selectedDoctorUnavailabilities: const [],
      selectedDoctorPreAssignments: const [],
    );
    try {
      final repo = ref.read(rosterRepositoryProvider);
      final unavailFuture = repo.fetchDoctorUnavailabilities(
        doctorId: doctorId,
      );
      final preAssignFuture = repo.fetchDoctorPreAssignments(
        doctorId: doctorId,
      );
      final unavailabilities = await unavailFuture;
      final preAssignments = await preAssignFuture;
      state = state.copyWith(
        selectedDoctorUnavailabilities: unavailabilities,
        selectedDoctorPreAssignments: preAssignments,
      );
    } catch (e) {
      state = state.copyWith(errorMessage: extractApiErrorMessage(e));
    } finally {
      state = state.copyWith(isLoadingDates: false);
    }
  }

  Future<bool> addDoctorUnavailabilities({
    required String doctorId,
    required List<String> dates,
  }) => _mutate((repo) async {
    final existingDates = state.selectedDoctorUnavailabilities
        .map((u) => u.date)
        .toSet();
    for (final date in dates) {
      if (existingDates.contains(date)) continue;
      final created = await repo.addDoctorUnavailability(
        doctorId: doctorId,
        date: date,
      );
      existingDates.add(date);
      state = state.copyWith(
        selectedDoctorUnavailabilities: [
          ...state.selectedDoctorUnavailabilities,
          created,
        ],
      );
    }
  });

  Future<bool> removeDoctorUnavailability({
    required String doctorId,
    required String unavailabilityId,
  }) => _mutate((repo) async {
    await repo.removeDoctorUnavailability(
      doctorId: doctorId,
      unavailabilityId: unavailabilityId,
    );
    state = state.copyWith(
      selectedDoctorUnavailabilities: state.selectedDoctorUnavailabilities
          .where((u) => u.id != unavailabilityId)
          .toList(),
    );
  });

  Future<bool> addDoctorPreAssignments({
    required String doctorId,
    required String shiftId,
    required List<String> dates,
  }) => _mutate((repo) async {
    final existingDates = state.selectedDoctorPreAssignments
        .map((pa) => pa.date)
        .toSet();
    for (final date in dates) {
      if (existingDates.contains(date)) continue;
      final created = await repo.addDoctorPreAssignment(
        doctorId: doctorId,
        shiftId: shiftId,
        date: date,
      );
      existingDates.add(date);
      state = state.copyWith(
        selectedDoctorPreAssignments: [
          ...state.selectedDoctorPreAssignments,
          created,
        ],
      );
    }
  });

  Future<bool> removeDoctorPreAssignment({
    required String doctorId,
    required String preAssignmentId,
  }) => _mutate((repo) async {
    await repo.removeDoctorPreAssignment(
      doctorId: doctorId,
      preAssignmentId: preAssignmentId,
    );
    state = state.copyWith(
      selectedDoctorPreAssignments: state.selectedDoctorPreAssignments
          .where((pa) => pa.id != preAssignmentId)
          .toList(),
    );
  });

  Future<CreatedStaffInvitation?> createStaffInvitation({
    String role = 'doctor',
    String? doctorId,
    int maxUses = 1,
  }) async {
    state = state.copyWith(isSaving: true, clearError: true);
    try {
      final repo = ref.read(rosterRepositoryProvider);
      final created = await repo.createStaffInvitation(
        role: role,
        doctorId: doctorId,
        maxUses: maxUses,
      );
      final invitations = await repo.fetchInvitations();
      state = state.copyWith(invitations: invitations);
      return created;
    } catch (e) {
      state = state.copyWith(errorMessage: extractApiErrorMessage(e));
      return null;
    } finally {
      state = state.copyWith(isSaving: false);
    }
  }

  Future<bool> revokeInvitation({required String invitationId}) =>
      _mutate((repo) async {
        final revoked = await repo.revokeInvitation(invitationId: invitationId);

        state = state.copyWith(
          invitations: [
            for (final inv in state.invitations)
              inv.id == invitationId ? revoked : inv,
          ],
        );
      });

  Future<void> loadDepartmentDoctorUsers() async {
    state = state.copyWith(isLoadingDoctorUsers: true, clearError: true);
    try {
      final users = await ref
          .read(rosterRepositoryProvider)
          .fetchDepartmentDoctorUsers();
      state = state.copyWith(departmentDoctorUsers: users);
    } catch (e) {
      state = state.copyWith(errorMessage: extractApiErrorMessage(e));
    } finally {
      state = state.copyWith(isLoadingDoctorUsers: false);
    }
  }

  Future<bool> linkDoctorToUser({
    required String doctorId,
    required String userId,
  }) => _mutate((repo) async {
    await repo.linkDoctorToUser(doctorId: doctorId, userId: userId);
    final results = await Future.wait([
      repo.fetchDoctors(),
      repo.fetchInvitations(),
    ]);
    state = state.copyWith(
      doctors: results[0] as List<RosterDoctor>,
      invitations: results[1] as List<StaffInvitation>,
    );
  });
}

final rosterManagementControllerProvider =
    NotifierProvider<RosterManagementController, RosterManagementState>(
      RosterManagementController.new,
    );
