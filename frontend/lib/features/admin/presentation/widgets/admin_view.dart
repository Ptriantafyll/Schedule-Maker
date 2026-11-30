import 'dart:typed_data';
import 'package:file_picker/file_picker.dart';
import 'package:flutter/material.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:frontend/features/admin/presentation/controllers/schedule_generation_controller.dart';
import 'package:frontend/features/admin/presentation/screens/roster_management_screen.dart';
import 'package:frontend/features/admin/presentation/widgets/admin_hero_card.dart';
import 'package:frontend/features/admin/presentation/widgets/draft_preview_canvas.dart';
import 'package:frontend/features/admin/presentation/widgets/excel_upload_dialog.dart';
import 'package:frontend/features/admin/presentation/widgets/generation_mode_dialog.dart';
import 'package:frontend/features/admin/presentation/widgets/roster_reconciliation_dialog.dart';
import 'package:frontend/features/auth/presentation/controllers/auth_controller.dart';

class AdminView extends ConsumerStatefulWidget {
  const AdminView({
    super.key,
    this.onSaveFile,
    this.onPickExcelFile,
  });

  final Future<String?> Function({
    required String fileName,
    required List<int> bytes,
  })? onSaveFile;

  final Future<PlatformFile?> Function()? onPickExcelFile;

  @override
  ConsumerState<AdminView> createState() => _AdminViewState();
}

class _AdminViewState extends ConsumerState<AdminView> {
  @override
  void initState() {
    super.initState();
    WidgetsBinding.instance.addPostFrameCallback((_) {
      if (!mounted) return;
      final genState = ref.read(scheduleGenerationControllerProvider);
      if (genState.targetMonthInfo != null ||
          genState.status == GenerationStatus.error) {
        return;
      }
      final user = ref.read(currentUserProvider);
      ref
          .read(scheduleGenerationControllerProvider.notifier)
          .initializeDashboard(departmentId: user?.departmentId);
    });
  }

  Future<void> _handleGeneratePressed() async {
    final mode = await showDialog<GenerationMode>(
      context: context,
      builder: (_) => const GenerationModeDialog(),
    );

    if (!mounted || mode == null) return;

    if (mode == GenerationMode.currentRoster) {
      await _generateFromCurrentRoster();
      return;
    }

    if (mode == GenerationMode.excelUpload) {
      await _generateFromExcelUpload();
    }
  }

  Future<void> _generateFromCurrentRoster() async {
    final user = ref.read(currentUserProvider);
    final genState = ref.read(scheduleGenerationControllerProvider);

    await ref
        .read(scheduleGenerationControllerProvider.notifier)
        .generateFromCurrentRoster(
          targetMonth: genState.selectedMonth,
          departmentId: user?.departmentId,
        );
  }

  Future<void> _generateFromExcelUpload() async {
    final selection = await showDialog<ExcelUploadSelection>(
      context: context,
      builder: (_) => ExcelUploadDialog(onPickFile: widget.onPickExcelFile),
    );

    if (!mounted || selection == null) return;

    final user = ref.read(currentUserProvider);
    final genState = ref.read(scheduleGenerationControllerProvider);
    final targetMonth = genState.selectedMonth;
    final departmentId = user?.departmentId;

    List<String>? removeDoctorIds;
    List<String>? ignoredNewDoctors;

    if (selection.syncRoster) {
      try {
        final diff = await ref
            .read(scheduleGenerationControllerProvider.notifier)
            .previewExcelRosterDiff(
              selection.file,
              targetMonth: targetMonth,
              departmentId: departmentId,
            );

        if (!mounted) return;

        if (diff.requiresReconciliation) {
          final choices = await showDialog<RosterReconciliationChoices>(
            context: context,
            builder: (_) => RosterReconciliationDialog(diff: diff),
          );

          if (!mounted || choices == null) return;

          removeDoctorIds = choices.removeDoctorIds;
          ignoredNewDoctors = choices.ignoredNewDoctors;
        }
      } catch (e) {
        if (!mounted) return;
        ScaffoldMessenger.of(context).showSnackBar(
          SnackBar(
            content: Text('Failed to preview roster diff: ${e.toString()}'),
            backgroundColor: Theme.of(context).colorScheme.error,
          ),
        );
        return;
      }
    }

    await ref
        .read(scheduleGenerationControllerProvider.notifier)
        .generateFromExcel(
          selection.file,
          targetMonth: targetMonth,
          departmentId: departmentId,
          syncRoster: selection.syncRoster,
          removeDoctorIds: removeDoctorIds,
          ignoredNewDoctors: ignoredNewDoctors,
        );
  }

  Future<void> _handleExportPressed() async {
    final user = ref.read(currentUserProvider);
    final genState = ref.read(scheduleGenerationControllerProvider);
    final targetMonth = genState.draft?.targetMonth ?? genState.selectedMonth;
    final bytes = await ref
        .read(scheduleGenerationControllerProvider.notifier)
        .exportCurrentDraft(
          draftId: genState.draft?.id,
          targetMonth: targetMonth,
          departmentId: user?.departmentId,
        );

    if (!mounted || bytes == null) return;

    final fileName = 'schedule_$targetMonth.xlsx';
    final savedPath = widget.onSaveFile != null
        ? await widget.onSaveFile!(fileName: fileName, bytes: bytes)
        : await FilePicker.saveFile(
            dialogTitle: 'Save Schedule',
            fileName: fileName,
            bytes: Uint8List.fromList(bytes),
            type: FileType.custom,
            allowedExtensions: const ['xlsx'],
          );

    if (!mounted) return;

    if (savedPath != null) {
      ScaffoldMessenger.of(context).showSnackBar(
        const SnackBar(content: Text('Schedule exported successfully')),
      );
    }
  }

  Future<void> _handlePublishPressed() async {
    final genState = ref.read(scheduleGenerationControllerProvider);
    final targetMonth = genState.selectedMonth;

    final confirmed = await showDialog<bool>(
      context: context,
      builder: (dialogContext) {
        return AlertDialog(
          title: const Text('Publish Schedule'),
          content: Text(
            'Are you sure you want to publish the schedule for ${genState.selectedMonth}? Once published, assignments will be visible to all staff.',
          ),
          actions: [
            TextButton(
              onPressed: () => Navigator.of(dialogContext).pop(false),
              child: const Text('Cancel'),
            ),
            FilledButton(
              onPressed: () => Navigator.of(dialogContext).pop(true),
              child: const Text('Publish'),
            ),
          ],
        );
      },
    );

    if (!mounted || confirmed != true) return;

    final user = ref.read(currentUserProvider);
    await ref
        .read(scheduleGenerationControllerProvider.notifier)
        .publishCurrentDraft(departmentId: user?.departmentId);

    if (!mounted) return;

    final nextState = ref.read(scheduleGenerationControllerProvider);
    if (nextState.status == GenerationStatus.success) {
      ScaffoldMessenger.of(context).showSnackBar(
        SnackBar(
          content: Text('Schedule for $targetMonth published successfully.'),
        ),
      );
    }
  }

  @override
  Widget build(BuildContext context) {
    ref.listen<ScheduleGenerationState>(scheduleGenerationControllerProvider, (
      previous,
      next,
    ) {
      if (previous?.status == GenerationStatus.solving &&
          next.status == GenerationStatus.success &&
          next.source.isNotEmpty) {
        final label = next.source == 'Current Department Roster'
            ? 'current roster'
            : next.source;
        ScaffoldMessenger.of(context).showSnackBar(
          SnackBar(content: Text('Schedule generated from $label')),
        );
      }
    });

    final genState = ref.watch(scheduleGenerationControllerProvider);
    final availableMonths = <String>{
      if (genState.targetMonthInfo != null)
        genState.targetMonthInfo!.nextTargetMonth,
      ...genState.scheduleHistory.map((s) => s.targetMonth),
    }.toList();

    return SingleChildScrollView(
      child: Column(
        crossAxisAlignment: CrossAxisAlignment.center,
        children: [
          Padding(
            padding: const EdgeInsets.symmetric(horizontal: 20),
            child: AdminHeroCard(
              targetMonth: genState.selectedMonth,
              isPublished: genState.isPublished,
              availableMonths: availableMonths,
              onMonthSelected: (month) {
                final user = ref.read(currentUserProvider);
                ref
                    .read(scheduleGenerationControllerProvider.notifier)
                    .selectMonth(month, departmentId: user?.departmentId);
              },
              onGeneratePressed: _handleGeneratePressed,
              onManageRosterPressed: () {
                Navigator.of(context).push(
                  MaterialPageRoute<void>(
                    builder: (_) => const RosterManagementScreen(),
                  ),
                );
              },
              isGenerating: genState.isSolving,
              isLoading: genState.isLoadingDashboard,
            ),
          ),
          if (genState.status == GenerationStatus.error &&
              genState.errorMessage != null) ...[
            const SizedBox(height: 10),
            Padding(
              padding: const EdgeInsets.symmetric(horizontal: 20),
              child: Card(
                color: Theme.of(context).colorScheme.errorContainer,
                child: Padding(
                  padding: const EdgeInsets.symmetric(
                    horizontal: 16,
                    vertical: 12,
                  ),
                  child: Row(
                    children: [
                      Icon(
                        Icons.error_outline,
                        color: Theme.of(context).colorScheme.onErrorContainer,
                      ),
                      const SizedBox(width: 12),
                      Expanded(
                        child: Text(
                          genState.errorMessage!,
                          style: TextStyle(
                            color:
                                Theme.of(context).colorScheme.onErrorContainer,
                          ),
                        ),
                      ),
                      IconButton(
                        icon: const Icon(Icons.close),
                        tooltip: 'Dismiss error',
                        onPressed: () {
                          ref
                              .read(
                                scheduleGenerationControllerProvider.notifier,
                              )
                              .dismissError();
                        },
                      ),
                    ],
                  ),
                ),
              ),
            ),
          ],
          const SizedBox(height: 10),
          Padding(
            padding: const EdgeInsets.symmetric(horizontal: 20),
            child: DraftPreviewCanvas(
              isGenerated: genState.isGenerated,
              draft: genState.draft,
              isExporting: genState.isExporting,
              onExportPressed: _handleExportPressed,
              isPublishing: genState.isPublishing,
              onPublishPressed: _handlePublishPressed,
              isLoading: genState.isLoadingDashboard,
              isSolving: genState.isSolving,
              solvingStartedAt: genState.solvingStartedAt,
            ),
          ),
        ],
      ),
    );
  }
}
