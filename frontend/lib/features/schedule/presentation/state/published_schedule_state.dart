import 'package:flutter/foundation.dart';
import 'package:frontend/features/dashboard/domain/models/published_assignment.dart';

enum ScheduleFilter { allShifts, myShifts }

class PublishedScheduleState {
  const PublishedScheduleState({
    this.isLoading = false,
    this.errorMessage,
    this.publishedMonths = const [],
    this.selectedMonth = '',
    this.isMonthPublished = false,
    this.assignments = const [],
    this.filter = ScheduleFilter.allShifts,
    this.selectedDay,
    this.currentDoctorId,
  });

  final bool isLoading;
  final String? errorMessage;
  final List<String> publishedMonths;
  final String selectedMonth;
  final bool isMonthPublished;
  final List<PublishedAssignment> assignments;
  final ScheduleFilter filter;
  final int? selectedDay;
  final String? currentDoctorId;

  List<PublishedAssignment> get filteredAssignments {
    if (filter == ScheduleFilter.myShifts && currentDoctorId != null) {
      return assignments
          .where((a) => a.doctorId == currentDoctorId)
          .toList();
    }
    return assignments;
  }

  List<PublishedAssignment> get selectedDayAssignments {
    final day = selectedDay;
    if (day == null || selectedMonth.isEmpty) return const [];
    final dateKey = '$selectedMonth-${day.toString().padLeft(2, '0')}';
    return filteredAssignments.where((a) => a.date == dateKey).toList();
  }

  PublishedScheduleState copyWith({
    bool? isLoading,
    String? errorMessage,
    bool clearError = false,
    List<String>? publishedMonths,
    String? selectedMonth,
    bool? isMonthPublished,
    List<PublishedAssignment>? assignments,
    ScheduleFilter? filter,
    int? selectedDay,
    bool clearSelectedDay = false,
    String? currentDoctorId,
    bool clearDoctorId = false,
  }) {
    return PublishedScheduleState(
      isLoading: isLoading ?? this.isLoading,
      errorMessage: clearError ? null : (errorMessage ?? this.errorMessage),
      publishedMonths: publishedMonths ?? this.publishedMonths,
      selectedMonth: selectedMonth ?? this.selectedMonth,
      isMonthPublished: isMonthPublished ?? this.isMonthPublished,
      assignments: assignments ?? this.assignments,
      filter: filter ?? this.filter,
      selectedDay: clearSelectedDay ? null : (selectedDay ?? this.selectedDay),
      currentDoctorId: clearDoctorId
          ? null
          : (currentDoctorId ?? this.currentDoctorId),
    );
  }

  @override
  bool operator ==(Object other) {
    if (identical(this, other)) return true;

    return other is PublishedScheduleState &&
        other.isLoading == isLoading &&
        other.errorMessage == errorMessage &&
        listEquals(other.publishedMonths, publishedMonths) &&
        other.selectedMonth == selectedMonth &&
        other.isMonthPublished == isMonthPublished &&
        listEquals(other.assignments, assignments) &&
        other.filter == filter &&
        other.selectedDay == selectedDay &&
        other.currentDoctorId == currentDoctorId;
  }

  @override
  int get hashCode => Object.hash(
    isLoading,
    errorMessage,
    Object.hashAll(publishedMonths),
    selectedMonth,
    isMonthPublished,
    Object.hashAll(assignments),
    filter,
    selectedDay,
    currentDoctorId,
  );
}
