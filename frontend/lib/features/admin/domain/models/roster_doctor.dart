import 'package:flutter/foundation.dart';

class RosterDoctor {
  const RosterDoctor({
    required this.id,
    required this.name,
    required this.departmentId,
    this.teamId,
    required this.positionIds,
    this.linkedUserId,
    this.linkedUserEmail,
    this.isTrainee = false,
  });

  final String id;
  final String name;
  final String departmentId;
  final String? teamId;
  final List<String> positionIds;
  final String? linkedUserId;
  final String? linkedUserEmail;
  final bool isTrainee;

  @override
  bool operator ==(Object other) {
    if (identical(this, other)) return true;

    return other is RosterDoctor &&
        other.id == id &&
        other.name == name &&
        other.departmentId == departmentId &&
        other.teamId == teamId &&
        other.linkedUserId == linkedUserId &&
        other.linkedUserEmail == linkedUserEmail &&
        other.isTrainee == isTrainee &&
        listEquals(other.positionIds, positionIds);
  }

  @override
  int get hashCode => Object.hash(
    id,
    name,
    departmentId,
    teamId,
    Object.hashAll(positionIds),
    linkedUserId,
    linkedUserEmail,
    isTrainee,
  );

  @override
  String toString() =>
      'RosterDoctor(id: $id, name: $name, departmentId: $departmentId, teamId: $teamId, positionIds: $positionIds, linkedUserId: $linkedUserId, linkedUserEmail: $linkedUserEmail, isTrainee: $isTrainee)';

  RosterDoctor copyWith({
    String? id,
    String? name,
    String? departmentId,
    String? teamId,
    bool clearTeam = false,
    List<String>? positionIds,
    String? linkedUserId,
    String? linkedUserEmail,
    bool? isTrainee,
  }) {
    return RosterDoctor(
      id: id ?? this.id,
      name: name ?? this.name,
      departmentId: departmentId ?? this.departmentId,
      teamId: clearTeam ? null : (teamId ?? this.teamId),
      positionIds: positionIds ?? this.positionIds,
      linkedUserId: linkedUserId ?? this.linkedUserId,
      linkedUserEmail: linkedUserEmail ?? this.linkedUserEmail,
      isTrainee: isTrainee ?? this.isTrainee,
    );
  }
}
