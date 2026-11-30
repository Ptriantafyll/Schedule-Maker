import 'dart:async';
import 'package:file_picker/file_picker.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:frontend/core/network/api_exception.dart';
import 'package:frontend/features/admin/data/repositories/schedule_draft_repository.dart';
import 'package:frontend/features/admin/domain/models/excel_roster_diff.dart';
import 'package:frontend/features/admin/domain/models/schedule_draft.dart';
import 'package:frontend/features/admin/domain/models/schedule_generation_job.dart';
import 'package:frontend/features/admin/presentation/state/schedule_generation_state.dart';

export 'package:frontend/features/admin/presentation/state/schedule_generation_state.dart';

final scheduleGenerationPollIntervalProvider = Provider<Duration>(
  (ref) => const Duration(seconds: 5),
);

class ScheduleGenerationController extends Notifier<ScheduleGenerationState> {
  Timer? _pollTimer;
  int _pollToken = 0;
  int _consecutivePollErrors = 0;

  @override
  ScheduleGenerationState build() {
    ref.onDispose(_cancelPolling);
    return const ScheduleGenerationState(isLoadingDashboard: true);
  }

  void _cancelPolling() {
    _pollToken++;
    _pollTimer?.cancel();
    _pollTimer = null;
    _consecutivePollErrors = 0;
  }

  Future<void> _handleJobResponse(
    ScheduleGenerationJob job, {
    required String source,
    String? departmentId,
  }) async {
    if (!job.isActive) {
      await _applyCompletedJob(job, source: source, departmentId: departmentId);
      return;
    }

    _cancelPolling();
    final token = _pollToken;
    state = state.copyWith(
      status: GenerationStatus.solving,
      activeJobId: job.id,
      solvingStartedAt: job.startedAt ?? job.createdAt,
      clearError: true,
    );
    _scheduleNextPoll(
      token: token,
      jobId: job.id,
      source: source,
      departmentId: departmentId,
    );
  }

  void _scheduleNextPoll({
    required int token,
    required String jobId,
    required String source,
    String? departmentId,
  }) {
    final interval = ref.read(scheduleGenerationPollIntervalProvider);
    _pollTimer?.cancel();
    _pollTimer = Timer(interval, () {
      _pollOnce(
        token: token,
        jobId: jobId,
        source: source,
        departmentId: departmentId,
      );
    });
  }

  Future<void> _pollOnce({
    required int token,
    required String jobId,
    required String source,
    String? departmentId,
  }) async {
    if (token != _pollToken) return;
    try {
      final repository = ref.read(scheduleDraftRepositoryProvider);
      final job = await repository.getGenerationJob(jobId: jobId);
      if (token != _pollToken) return;
      _consecutivePollErrors = 0;

      if (job.isActive) {
        _scheduleNextPoll(
          token: token,
          jobId: jobId,
          source: source,
          departmentId: departmentId,
        );
        return;
      }

      await _applyCompletedJob(job, source: source, departmentId: departmentId);
    } catch (e) {
      if (token != _pollToken) return;
      _consecutivePollErrors++;
      if (_consecutivePollErrors < 3) {
        _scheduleNextPoll(
          token: token,
          jobId: jobId,
          source: source,
          departmentId: departmentId,
        );
        return;
      }
      _cancelPolling();
      state = state.copyWith(
        status: GenerationStatus.error,
        errorMessage: extractApiErrorMessage(e),
        clearActiveJob: true,
      );
    }
  }

  Future<void> _applyCompletedJob(
    ScheduleGenerationJob job, {
    required String source,
    String? departmentId,
  }) async {
    _cancelPolling();
    if (job.isSucceeded) {
      final repository = ref.read(scheduleDraftRepositoryProvider);
      final draft =
          job.draft ??
          await repository.getActiveDraft(
            targetMonth: job.targetMonth,
            departmentId: departmentId,
          );
      var history = state.scheduleHistory;
      try {
        history = await repository.fetchScheduleHistory(
          departmentId: departmentId,
        );
      } catch (_) {}

      state = state.copyWith(
        status: GenerationStatus.success,
        draft: draft,
        source: source.isNotEmpty ? source : job.sourceFilename,
        generatedAt: draft?.createdAt ?? job.completedAt ?? DateTime.now(),
        scheduleHistory: history,
        clearActiveJob: true,
        clearError: true,
      );
      return;
    }

    state = state.copyWith(
      status: GenerationStatus.error,
      errorMessage: job.errorMessage ?? 'Schedule generation failed.',
      clearActiveJob: true,
    );
  }

  Future<void> loadActiveDraft({
    required String targetMonth,
    String? departmentId,
  }) async {
    state = state.copyWith(clearError: true);

    try {
      final repository = ref.read(scheduleDraftRepositoryProvider);
      final draft = await repository.getActiveDraft(
        targetMonth: targetMonth,
        departmentId: departmentId,
      );
      _applyLoadedDraft(draft);
    } catch (e) {
      state = state.copyWith(
        status: GenerationStatus.error,
        errorMessage: extractApiErrorMessage(e),
        clearDraft: true,
      );
    }
  }

  Future<void> _loadDraftOrResumeActiveJob({
    required String targetMonth,
    String? departmentId,
  }) async {
    final repository = ref.read(scheduleDraftRepositoryProvider);
    final activeJob = await repository.getActiveGenerationJob(
      targetMonth: targetMonth,
      departmentId: departmentId,
    );
    if (activeJob != null && activeJob.isActive) {
      await _handleJobResponse(
        activeJob,
        source: activeJob.sourceFilename,
        departmentId: departmentId,
      );
      return;
    }

    await loadActiveDraft(
      targetMonth: targetMonth,
      departmentId: departmentId,
    );
  }

  void _applyLoadedDraft(ScheduleDraft? draft) {
    if (draft == null) {
      state = state.copyWith(status: GenerationStatus.idle, clearDraft: true);
      return;
    }

    state = state.copyWith(
      status: GenerationStatus.success,
      draft: draft,
      source: draft.sourceFilename.isNotEmpty
          ? draft.sourceFilename
          : 'Active Draft',
      generatedAt: draft.createdAt,
    );
  }

  Future<void> generateFromExcel(
    PlatformFile file, {
    String? targetMonth,
    String? departmentId,
    bool syncRoster = false,
    List<String>? removeDoctorIds,
    List<String>? ignoredNewDoctors,
  }) async {
    _cancelPolling();
    state = state.copyWith(
      status: GenerationStatus.solving,
      solvingStartedAt: DateTime.now(),
      clearError: true,
    );

    final effectiveTargetMonth = (targetMonth != null && targetMonth.isNotEmpty)
        ? targetMonth
        : (state.selectedMonth.isNotEmpty ? state.selectedMonth : '2026-11');

    try {
      final repository = ref.read(scheduleDraftRepositoryProvider);
      final job = await repository.generateFromExcel(
        file: file,
        targetMonth: effectiveTargetMonth,
        departmentId: departmentId,
        syncRoster: syncRoster,
        removeDoctorIds: removeDoctorIds,
        ignoredNewDoctors: ignoredNewDoctors,
      );
      await _handleJobResponse(
        job,
        source: file.name,
        departmentId: departmentId,
      );
    } catch (e) {
      state = state.copyWith(
        status: GenerationStatus.error,
        errorMessage: extractApiErrorMessage(e),
        clearDraft: true,
        clearActiveJob: true,
      );
    }
  }

  Future<ExcelRosterDiff> previewExcelRosterDiff(
    PlatformFile file, {
    String? targetMonth,
    String? departmentId,
  }) async {
    final effectiveTargetMonth = (targetMonth != null && targetMonth.isNotEmpty)
        ? targetMonth
        : (state.selectedMonth.isNotEmpty ? state.selectedMonth : '2026-11');

    final repository = ref.read(scheduleDraftRepositoryProvider);
    return await repository.previewExcelRosterDiff(
      file: file,
      targetMonth: effectiveTargetMonth,
      departmentId: departmentId,
    );
  }

  Future<List<int>?> exportCurrentDraft({
    String? draftId,
    required String targetMonth,
    String? departmentId,
  }) async {
    final effectiveDraftId = draftId ?? state.draft?.id;
    if (effectiveDraftId == null) {
      state = state.copyWith(
        status: GenerationStatus.error,
        errorMessage: 'No active schedule draft to export.',
      );
      return null;
    }

    state = state.copyWith(isExporting: true, clearError: true);

    try {
      final repository = ref.read(scheduleDraftRepositoryProvider);
      return await repository.exportExcel(draftId: effectiveDraftId);
    } catch (e) {
      state = state.copyWith(
        status: GenerationStatus.error,
        errorMessage: extractApiErrorMessage(e),
      );
      return null;
    } finally {
      state = state.copyWith(isExporting: false);
    }
  }

  Future<void> generateFromCurrentRoster({
    String? targetMonth,
    String? departmentId,
    String? countryCode,
  }) async {
    _cancelPolling();
    state = state.copyWith(
      status: GenerationStatus.solving,
      solvingStartedAt: DateTime.now(),
      clearError: true,
    );

    final effectiveTargetMonth = (targetMonth != null && targetMonth.isNotEmpty)
        ? targetMonth
        : (state.selectedMonth.isNotEmpty ? state.selectedMonth : '2026-11');

    try {
      final repository = ref.read(scheduleDraftRepositoryProvider);
      final job = await repository.generateFromRoster(
        targetMonth: effectiveTargetMonth,
        countryCode: countryCode,
        departmentId: departmentId,
      );

      await _handleJobResponse(
        job,
        source: 'Current Department Roster',
        departmentId: departmentId,
      );
    } catch (e) {
      state = state.copyWith(
        status: GenerationStatus.error,
        errorMessage: extractApiErrorMessage(e),
        clearActiveJob: true,
      );
    }
  }

  Future<void> initializeDashboard({String? departmentId}) async {
    state = state.copyWith(isLoadingDashboard: true, clearError: true);
    try {
      final repository = ref.read(scheduleDraftRepositoryProvider);
      final targetMonthInfo = await repository.fetchTargetMonthInfo(
        departmentId: departmentId,
      );
      final history = await repository.fetchScheduleHistory(
        departmentId: departmentId,
      );

      state = state.copyWith(
        targetMonthInfo: targetMonthInfo,
        selectedMonth: targetMonthInfo.nextTargetMonth,
        scheduleHistory: history,
      );

      await _loadDraftOrResumeActiveJob(
        targetMonth: targetMonthInfo.nextTargetMonth,
        departmentId: departmentId,
      );
    } catch (e) {
      state = state.copyWith(
        status: GenerationStatus.error,
        errorMessage: extractApiErrorMessage(e),
      );
    } finally {
      state = state.copyWith(isLoadingDashboard: false);
    }
  }

  Future<void> publishCurrentDraft({String? departmentId}) async {
    final draftId = state.draft?.id;
    if (draftId == null) {
      state = state.copyWith(
        status: GenerationStatus.error,
        errorMessage: 'No active schedule draft to publish.',
      );
      return;
    }

    state = state.copyWith(isPublishing: true, clearError: true);

    try {
      final repository = ref.read(scheduleDraftRepositoryProvider);
      final publishedDraft = await repository.publishScheduleDraft(
        draftId: draftId,
      );
      state = state.copyWith(draft: publishedDraft);

      final targetMonthInfo = await repository.fetchTargetMonthInfo(
        departmentId: departmentId,
      );
      final history = await repository.fetchScheduleHistory(
        departmentId: departmentId,
      );
      state = state.copyWith(
        targetMonthInfo: targetMonthInfo,
        scheduleHistory: history,
      );
    } catch (e) {
      state = state.copyWith(
        status: GenerationStatus.error,
        errorMessage: extractApiErrorMessage(e),
      );
    } finally {
      state = state.copyWith(isPublishing: false);
    }
  }

  Future<void> selectMonth(String targetMonth, {String? departmentId}) async {
    _cancelPolling();
    state = state.copyWith(
      isLoadingDashboard: true,
      selectedMonth: targetMonth,
      clearActiveJob: true,
    );
    try {
      await _loadDraftOrResumeActiveJob(
        targetMonth: targetMonth,
        departmentId: departmentId,
      );
    } catch (e) {
      state = state.copyWith(
        status: GenerationStatus.error,
        errorMessage: extractApiErrorMessage(e),
      );
    } finally {
      state = state.copyWith(isLoadingDashboard: false);
    }
  }

  void dismissError() {
    if (state.status == GenerationStatus.error) {
      state = state.copyWith(
        status: state.draft != null
            ? GenerationStatus.success
            : GenerationStatus.idle,
        clearError: true,
      );
    }
  }

  void reset() {
    _cancelPolling();
    state = const ScheduleGenerationState();
  }
}

final scheduleGenerationControllerProvider =
    NotifierProvider<ScheduleGenerationController, ScheduleGenerationState>(
      ScheduleGenerationController.new,
    );
