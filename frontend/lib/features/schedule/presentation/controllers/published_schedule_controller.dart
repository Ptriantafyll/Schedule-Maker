import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:frontend/core/network/api_exception.dart';
import 'package:frontend/features/auth/presentation/controllers/auth_controller.dart';
import 'package:frontend/features/dashboard/data/repositories/dashboard_repository.dart';
import 'package:frontend/features/dashboard/domain/models/published_assignment.dart';
import 'package:frontend/features/schedule/presentation/state/published_schedule_state.dart';

export 'package:frontend/features/schedule/presentation/state/published_schedule_state.dart';

class PublishedScheduleController extends Notifier<PublishedScheduleState> {
  @override
  PublishedScheduleState build() => const PublishedScheduleState();

  Future<void> _runLoad(
    Future<void> Function(DashboardRepository repo) action,
  ) async {
    state = state.copyWith(isLoading: true, clearError: true);
    try {
      await action(ref.read(dashboardRepositoryProvider));
    } catch (e) {
      state = state.copyWith(errorMessage: extractApiErrorMessage(e));
    } finally {
      state = state.copyWith(isLoading: false);
    }
  }

  Future<List<PublishedAssignment>> _fetchSortedAssignments(
    DashboardRepository repo,
    String targetMonth,
    bool isPublished,
  ) async {
    if (!isPublished) return const [];
    return PublishedAssignment.sortByDate(
      await repo.fetchPublishedAssignments(targetMonth: targetMonth),
    );
  }

  Future<void> loadInitialSchedule({DateTime? now}) async {
    final user = ref.read(currentUserProvider);
    if (user == null ||
        !user.role.requiresDepartment ||
        user.departmentId == null) {
      return;
    }

    await _runLoad((repo) async {
      final publishedMonths = await repo.fetchPublishedMonths();
      // shortcut: substring ISO format assumes 4-digit year (1000..9999).
      final referenceDate = now ?? DateTime.now();
      final currentMonth = referenceDate.toIso8601String().substring(0, 7);
      final selectedMonth = publishedMonths.contains(currentMonth)
          ? currentMonth
          : (publishedMonths.isNotEmpty
                ? publishedMonths.first
                : currentMonth);
      final isPublished = publishedMonths.contains(selectedMonth);
      final assignments = await _fetchSortedAssignments(
        repo,
        selectedMonth,
        isPublished,
      );

      state = state.copyWith(
        publishedMonths: publishedMonths,
        selectedMonth: selectedMonth,
        isMonthPublished: isPublished,
        assignments: assignments,
        selectedDay: selectedMonth == currentMonth ? referenceDate.day : 1,
        currentDoctorId: user.doctorId,
        clearDoctorId: user.doctorId == null,
      );
    });
  }

  Future<void> selectMonth(String targetMonth) async {
    await _runLoad((repo) async {
      final isPublished = state.publishedMonths.contains(targetMonth);
      final assignments = await _fetchSortedAssignments(
        repo,
        targetMonth,
        isPublished,
      );

      state = state.copyWith(
        selectedMonth: targetMonth,
        isMonthPublished: isPublished,
        assignments: assignments,
        selectedDay: 1,
      );
    });
  }

  void setFilter(ScheduleFilter filter) {
    state = state.copyWith(filter: filter);
  }

  void selectDay(int day) {
    state = state.copyWith(selectedDay: day);
  }
}

final publishedScheduleControllerProvider =
    NotifierProvider<PublishedScheduleController, PublishedScheduleState>(
      PublishedScheduleController.new,
    );
