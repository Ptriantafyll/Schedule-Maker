import 'package:flutter/foundation.dart';
import 'package:frontend/features/dashboard/domain/models/published_assignment.dart';

class DashboardState {
  const DashboardState({
    this.isLoading = false,
    this.errorMessage,
    this.targetMonth = '',
    this.isMonthPublished = false,
    this.publishedMonths = const [],
    this.assignments = const [],
    this.myAssignments = const [],
    this.nextShift,
    this.upcomingShifts = const [],
    this.todayAssignments = const [],
    this.totalDutiesCount = 0,
    this.weekendDutiesCount = 0,
    this.teamName,
    this.eligiblePositionNames = const [],
    this.rosterHeadcount = 0,
  });

  final bool isLoading;
  final String? errorMessage;
  final String targetMonth;
  final bool isMonthPublished;
  final List<String> publishedMonths;
  final List<PublishedAssignment> assignments;
  final List<PublishedAssignment> myAssignments;
  final PublishedAssignment? nextShift;
  final List<PublishedAssignment> upcomingShifts;
  final List<PublishedAssignment> todayAssignments;
  final int totalDutiesCount;
  final int weekendDutiesCount;
  final String? teamName;
  final List<String> eligiblePositionNames;
  final int rosterHeadcount;

  DashboardState copyWith({
    bool? isLoading,
    String? errorMessage,
    bool clearError = false,
    String? targetMonth,
    bool? isMonthPublished,
    List<String>? publishedMonths,
    List<PublishedAssignment>? assignments,
    List<PublishedAssignment>? myAssignments,
    PublishedAssignment? nextShift,
    bool clearNextShift = false,
    List<PublishedAssignment>? upcomingShifts,
    List<PublishedAssignment>? todayAssignments,
    int? totalDutiesCount,
    int? weekendDutiesCount,
    String? teamName,
    bool clearTeamName = false,
    List<String>? eligiblePositionNames,
    int? rosterHeadcount,
  }) {
    return DashboardState(
      isLoading: isLoading ?? this.isLoading,
      errorMessage: clearError ? null : (errorMessage ?? this.errorMessage),
      targetMonth: targetMonth ?? this.targetMonth,
      isMonthPublished: isMonthPublished ?? this.isMonthPublished,
      publishedMonths: publishedMonths ?? this.publishedMonths,
      assignments: assignments ?? this.assignments,
      myAssignments: myAssignments ?? this.myAssignments,
      nextShift: clearNextShift ? null : (nextShift ?? this.nextShift),
      upcomingShifts: upcomingShifts ?? this.upcomingShifts,
      todayAssignments: todayAssignments ?? this.todayAssignments,
      totalDutiesCount: totalDutiesCount ?? this.totalDutiesCount,
      weekendDutiesCount: weekendDutiesCount ?? this.weekendDutiesCount,
      teamName: clearTeamName ? null : (teamName ?? this.teamName),
      eligiblePositionNames:
          eligiblePositionNames ?? this.eligiblePositionNames,
      rosterHeadcount: rosterHeadcount ?? this.rosterHeadcount,
    );
  }

  @override
  bool operator ==(Object other) {
    if (identical(this, other)) return true;

    return other is DashboardState &&
        other.isLoading == isLoading &&
        other.errorMessage == errorMessage &&
        other.targetMonth == targetMonth &&
        other.isMonthPublished == isMonthPublished &&
        listEquals(other.publishedMonths, publishedMonths) &&
        listEquals(other.assignments, assignments) &&
        listEquals(other.myAssignments, myAssignments) &&
        other.nextShift == nextShift &&
        listEquals(other.upcomingShifts, upcomingShifts) &&
        listEquals(other.todayAssignments, todayAssignments) &&
        other.totalDutiesCount == totalDutiesCount &&
        other.weekendDutiesCount == weekendDutiesCount &&
        other.teamName == teamName &&
        listEquals(other.eligiblePositionNames, eligiblePositionNames) &&
        other.rosterHeadcount == rosterHeadcount;
  }

  @override
  int get hashCode => Object.hash(
    isLoading,
    errorMessage,
    targetMonth,
    isMonthPublished,
    Object.hashAll(publishedMonths),
    Object.hashAll(assignments),
    Object.hashAll(myAssignments),
    nextShift,
    Object.hashAll(upcomingShifts),
    Object.hashAll(todayAssignments),
    totalDutiesCount,
    weekendDutiesCount,
    teamName,
    Object.hashAll(eligiblePositionNames),
    rosterHeadcount,
  );
}
