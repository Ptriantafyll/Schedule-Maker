import 'package:flutter/foundation.dart';
import 'package:frontend/features/admin/domain/models/department_doctor_user.dart';
import 'package:frontend/features/admin/domain/models/doctor_pre_assignment.dart';
import 'package:frontend/features/admin/domain/models/doctor_unavailability.dart';
import 'package:frontend/features/admin/domain/models/roster_doctor.dart';
import 'package:frontend/features/admin/domain/models/roster_position.dart';
import 'package:frontend/features/admin/domain/models/roster_shift.dart';
import 'package:frontend/features/admin/domain/models/roster_team.dart';
import 'package:frontend/features/admin/domain/models/staff_invitation.dart';

class RosterManagementState {
  const RosterManagementState({
    this.isLoading = false,
    this.isSaving = false,
    this.isLoadingDates = false,
    this.errorMessage,
    this.teams = const [],
    this.positions = const [],
    this.shifts = const [],
    this.doctors = const [],
    this.selectedDoctorUnavailabilities = const [],
    this.selectedDoctorPreAssignments = const [],
    this.isLoadingDoctorUsers = false,
    this.invitations = const [],
    this.departmentDoctorUsers = const [],
  });

  final bool isLoading;
  final bool isSaving;
  final bool isLoadingDates;
  final bool isLoadingDoctorUsers;
  final String? errorMessage;
  final List<RosterTeam> teams;
  final List<RosterPosition> positions;
  final List<RosterShift> shifts;
  final List<RosterDoctor> doctors;
  final List<DoctorUnavailability> selectedDoctorUnavailabilities;
  final List<DoctorPreAssignment> selectedDoctorPreAssignments;
  final List<StaffInvitation> invitations;
  final List<DepartmentDoctorUser> departmentDoctorUsers;

  RosterManagementState copyWith({
    bool? isLoading,
    bool? isSaving,
    bool? isLoadingDates,
    bool? isLoadingDoctorUsers,
    String? errorMessage,
    bool clearError = false,
    List<RosterTeam>? teams,
    List<RosterPosition>? positions,
    List<RosterShift>? shifts,
    List<RosterDoctor>? doctors,
    List<DoctorUnavailability>? selectedDoctorUnavailabilities,
    List<DoctorPreAssignment>? selectedDoctorPreAssignments,
    List<StaffInvitation>? invitations,
    List<DepartmentDoctorUser>? departmentDoctorUsers,
  }) {
    return RosterManagementState(
      isLoading: isLoading ?? this.isLoading,
      isSaving: isSaving ?? this.isSaving,
      isLoadingDates: isLoadingDates ?? this.isLoadingDates,
      isLoadingDoctorUsers: isLoadingDoctorUsers ?? this.isLoadingDoctorUsers,
      errorMessage: clearError ? null : (errorMessage ?? this.errorMessage),
      teams: teams ?? this.teams,
      positions: positions ?? this.positions,
      shifts: shifts ?? this.shifts,
      doctors: doctors ?? this.doctors,
      selectedDoctorUnavailabilities:
          selectedDoctorUnavailabilities ?? this.selectedDoctorUnavailabilities,
      selectedDoctorPreAssignments:
          selectedDoctorPreAssignments ?? this.selectedDoctorPreAssignments,
      invitations: invitations ?? this.invitations,
      departmentDoctorUsers:
          departmentDoctorUsers ?? this.departmentDoctorUsers,
    );
  }

  @override
  bool operator ==(Object other) {
    if (identical(this, other)) return true;

    return other is RosterManagementState &&
        other.isLoading == isLoading &&
        other.isSaving == isSaving &&
        other.isLoadingDates == isLoadingDates &&
        other.isLoadingDoctorUsers == isLoadingDoctorUsers &&
        other.errorMessage == errorMessage &&
        listEquals(other.teams, teams) &&
        listEquals(other.positions, positions) &&
        listEquals(other.shifts, shifts) &&
        listEquals(other.doctors, doctors) &&
        listEquals(
          other.selectedDoctorUnavailabilities,
          selectedDoctorUnavailabilities,
        ) &&
        listEquals(
          other.selectedDoctorPreAssignments,
          selectedDoctorPreAssignments,
        ) &&
        listEquals(other.invitations, invitations) &&
        listEquals(other.departmentDoctorUsers, departmentDoctorUsers);
  }

  @override
  int get hashCode => Object.hash(
    isLoading,
    isSaving,
    isLoadingDates,
    isLoadingDoctorUsers,
    errorMessage,
    Object.hashAll(teams),
    Object.hashAll(positions),
    Object.hashAll(shifts),
    Object.hashAll(doctors),
    Object.hashAll(selectedDoctorUnavailabilities),
    Object.hashAll(selectedDoctorPreAssignments),
    Object.hashAll(invitations),
    Object.hashAll(departmentDoctorUsers),
  );
}
