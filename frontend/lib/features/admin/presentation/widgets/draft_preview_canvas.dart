import 'dart:async';
import 'package:flutter/material.dart';
import 'package:frontend/features/admin/domain/models/schedule_draft.dart';
import 'package:frontend/l10n/l10n.dart';
import 'package:intl/intl.dart';
import 'package:skeletonizer/skeletonizer.dart';

enum CanvasViewMode { calendar, table }

class DraftPreviewCanvas extends StatefulWidget {
  const DraftPreviewCanvas({
    super.key,
    this.isGenerated = false,
    this.draft,
    this.isExporting = false,
    this.onExportPressed,
    this.generatedContent,
    this.isPublishing = false,
    this.onPublishPressed,
    this.isLoading = false,
    this.isSolving = false,
    this.solvingStartedAt,
  });

  final bool isGenerated;
  final ScheduleDraft? draft;
  final bool isExporting;
  final VoidCallback? onExportPressed;
  final Widget? generatedContent;
  final bool isPublishing;
  final VoidCallback? onPublishPressed;
  final bool isLoading;
  final bool isSolving;
  final DateTime? solvingStartedAt;

  @override
  State<DraftPreviewCanvas> createState() => _DraftPreviewCanvasState();
}

class _DraftPreviewCanvasState extends State<DraftPreviewCanvas> {
  CanvasViewMode _viewMode = CanvasViewMode.calendar;
  int _selectedDay = 1;
  Timer? _elapsedTimer;

  @override
  void initState() {
    super.initState();
    _syncElapsedTimer();
  }

  @override
  void didUpdateWidget(covariant DraftPreviewCanvas oldWidget) {
    super.didUpdateWidget(oldWidget);
    if (oldWidget.isSolving != widget.isSolving) {
      _syncElapsedTimer();
    }
  }

  @override
  void dispose() {
    _elapsedTimer?.cancel();
    super.dispose();
  }

  void _syncElapsedTimer() {
    _elapsedTimer?.cancel();
    _elapsedTimer = null;
    if (widget.isSolving) {
      _elapsedTimer = Timer.periodic(const Duration(seconds: 1), (_) {
        if (mounted) setState(() {});
      });
    }
  }

  Widget _buildSolvingBanner(ThemeData theme) {
    final l10n = context.l10n;
    final elapsedSeconds = widget.solvingStartedAt != null
        ? DateTime.now()
            .difference(widget.solvingStartedAt!)
            .inSeconds
            .clamp(0, 3600)
        : 0;
    return Container(
      width: double.infinity,
      color: theme.colorScheme.primaryContainer.withValues(alpha: 0.35),
      padding: const EdgeInsets.symmetric(horizontal: 16, vertical: 12),
      child: Column(
        crossAxisAlignment: CrossAxisAlignment.start,
        children: [
          Row(
            children: [
              const SizedBox(
                width: 16,
                height: 16,
                child: CircularProgressIndicator(strokeWidth: 2),
              ),
              const SizedBox(width: 10),
              Expanded(
                child: Text(
                  l10n.generatingScheduleInBackground(elapsedSeconds),
                  style: theme.textTheme.bodyMedium?.copyWith(
                    fontWeight: FontWeight.w600,
                  ),
                ),
              ),
            ],
          ),
          const SizedBox(height: 8),
          const LinearProgressIndicator(),
        ],
      ),
    );
  }
  static final _skeletonDraft = ScheduleDraft(
    id: 'skeleton',
    targetMonth: '2026-11',
    status: 'draft',
    sourceFilename: 'Schedule Template.xlsx',
    totalDuties: 45,
    solverStatus: 'OPTIMAL',
    assignments: List.generate(
      15,
      (i) => ScheduleAssignment(
        date: '2026-11-${(i + 1).toString().padLeft(2, '0')}',
        dayName: 'Mon',
        doctorName: 'Dr. Gregory House',
        doctorEmail: 'gregory.house@hospital.org',
        position: 'Emergency',
        shift: 'Day',
      ),
    ),
    unavailabilities: const {},
    createdAt: DateTime(2026, 11, 1),
    updatedAt: DateTime(2026, 11, 1),
    departmentId: '1234',
  );

  Widget _buildPublishButton({bool isCompact = false}) {
    final l10n = context.l10n;
    final isAlreadyPublished = widget.draft?.isPublished ?? false;
    final isOneTime = widget.draft?.isOneTime ?? false;
    final isEnabled =
        !widget.isLoading &&
        !widget.isPublishing &&
        !isAlreadyPublished &&
        !isOneTime;
    final onPressed = isEnabled ? widget.onPublishPressed : null;

    final String tooltipMessage;
    if (isOneTime) {
      tooltipMessage = l10n.oneTimeExportOnlyTooltip;
    } else if (isAlreadyPublished) {
      tooltipMessage = l10n.scheduleAlreadyPublishedTooltip;
    } else {
      tooltipMessage = l10n.publishScheduleTitle;
    }

    if (isCompact) {
      if (widget.isPublishing) {
        return const SizedBox(
          width: 24,
          height: 24,
          child: CircularProgressIndicator(strokeWidth: 2),
        );
      }
      return IconButton(
        onPressed: onPressed,
        tooltip: tooltipMessage,
        icon: const Icon(Icons.cloud_upload_outlined),
      );
    }

    return Tooltip(
      message: tooltipMessage,
      child: FilledButton.icon(
        icon: widget.isPublishing
            ? const SizedBox(
                width: 14,
                height: 14,
                child: CircularProgressIndicator(
                  strokeWidth: 2,
                  color: Colors.white,
                ),
              )
            : const Icon(Icons.cloud_upload_outlined, size: 18),
        onPressed: onPressed,
        label: Text(l10n.publishScheduleTitle),
      ),
    );
  }

  Widget _buildExportButton({bool isCompact = false}) {
    final l10n = context.l10n;
    if (isCompact) {
      if (widget.isExporting) {
        return const SizedBox(
          width: 24,
          height: 24,
          child: CircularProgressIndicator(strokeWidth: 2),
        );
      }
      return IconButton(
        onPressed: widget.isLoading ? null : widget.onExportPressed,
        tooltip: l10n.exportToExcel,
        icon: const Icon(Icons.file_download_outlined),
      );
    }

    return OutlinedButton.icon(
      onPressed: (widget.isLoading || widget.isExporting)
          ? null
          : widget.onExportPressed,
      label: Text(l10n.exportToExcel),
      icon: widget.isExporting
          ? const SizedBox(
              width: 14,
              height: 14,
              child: CircularProgressIndicator(strokeWidth: 2),
            )
          : const Icon(Icons.file_download_outlined, size: 18),
    );
  }

  Widget _buildSummaryBar(ThemeData theme, ScheduleDraft draft) {
    final l10n = context.l10n;
    final isOptimal = draft.solverStatus.toUpperCase() == 'OPTIMAL';
    final badgeBg = widget.isLoading
        ? theme.colorScheme.surfaceContainerHighest
        : (isOptimal
              ? Colors.green.withValues(alpha: 0.15)
              : Colors.amber.shade50);
    final badgeBorder = widget.isLoading
        ? theme.colorScheme.outlineVariant
        : (isOptimal ? Colors.green.shade600 : Colors.amber.shade700);
    final badgeText = widget.isLoading
        ? theme.colorScheme.onSurfaceVariant
        : (isOptimal ? Colors.green.shade800 : Colors.amber.shade900);

    return Padding(
      padding: const EdgeInsets.symmetric(horizontal: 16, vertical: 12),
      child: Wrap(
        spacing: 12,
        runSpacing: 8,
        crossAxisAlignment: WrapCrossAlignment.center,
        children: [
          Tooltip(
            message: isOptimal
                ? l10n.optimalSolverTooltip
                : l10n.feasibleSolverTooltip,
            child: Container(
              padding: const EdgeInsets.symmetric(horizontal: 10, vertical: 4),
              decoration: BoxDecoration(
                color: badgeBg,
                borderRadius: BorderRadius.circular(16),
                border: Border.all(color: badgeBorder),
              ),
              child: Text(
                draft.solverStatus,
                style: theme.textTheme.labelMedium?.copyWith(
                  color: badgeText,
                  fontWeight: FontWeight.bold,
                ),
              ),
            ),
          ),
          Text(
            l10n.dutiesCount(draft.totalDuties),
            style: theme.textTheme.bodyMedium?.copyWith(
              fontWeight: FontWeight.w600,
            ),
          ),
          if (draft.sourceFilename.isNotEmpty)
            Text(
              draft.sourceFilename,
              style: theme.textTheme.bodySmall?.copyWith(
                color: theme.colorScheme.onSurfaceVariant,
              ),
            ),
        ],
      ),
    );
  }

  Widget _buildTable(ThemeData theme, ScheduleDraft draft) {
    final l10n = context.l10n;
    if (draft.assignments.isEmpty) {
      return Padding(
        padding: const EdgeInsets.all(24),
        child: Center(child: Text(l10n.noShiftAssignmentsFound)),
      );
    }

    final isGreek = Localizations.localeOf(context).languageCode == 'el';

    return SingleChildScrollView(
      scrollDirection: Axis.horizontal,
      child: DataTable(
        columns: [
          DataColumn(
            label: Text(
              l10n.columnDate,
              style: const TextStyle(fontWeight: FontWeight.bold),
            ),
          ),
          DataColumn(
            label: Text(
              l10n.columnDay,
              style: const TextStyle(fontWeight: FontWeight.bold),
            ),
          ),
          DataColumn(
            label: Text(
              l10n.columnDoctor,
              style: const TextStyle(fontWeight: FontWeight.bold),
            ),
          ),
          DataColumn(
            label: Text(
              l10n.columnPosition,
              style: const TextStyle(fontWeight: FontWeight.bold),
            ),
          ),
          DataColumn(
            label: Text(
              l10n.columnShift,
              style: const TextStyle(fontWeight: FontWeight.bold),
            ),
          ),
        ],
        rows: draft.assignments.map((assignment) {
          final parsedDate =
              isGreek ? DateTime.tryParse(assignment.date) : null;
          final dayLabel = parsedDate != null
              ? DateFormat.EEEE('el').format(parsedDate)
              : assignment.dayName;

          return DataRow(
            cells: [
              DataCell(Text(assignment.date)),
              DataCell(Text(dayLabel)),
              DataCell(Text(assignment.doctorName)),
              DataCell(Text(assignment.position)),
              DataCell(Text(assignment.shift)),
            ],
          );
        }).toList(),
      ),
    );
  }

  Widget _buildWeekdayHeader(ThemeData theme) {
    final weekdays = localizedWeekdayLabels(context.l10n);

    return Padding(
      padding: const EdgeInsets.only(bottom: 8),
      child: Row(
        children: weekdays.map((day) {
          return Expanded(
            child: Center(
              child: Text(
                day,
                style: theme.textTheme.labelMedium?.copyWith(
                  fontWeight: FontWeight.bold,
                  color: theme.colorScheme.onSurfaceVariant,
                ),
              ),
            ),
          );
        }).toList(),
      ),
    );
  }

  Widget _buildShiftDots(
    ThemeData theme,
    String dateString,
    List<ScheduleAssignment> assignments,
  ) {
    if (assignments.isEmpty) {
      return const SizedBox(height: 8);
    }

    final dotColor = widget.isLoading
        ? theme.colorScheme.outlineVariant.withValues(alpha: 0.5)
        : Colors.green;

    return Wrap(
      alignment: WrapAlignment.center,
      spacing: 2,
      runSpacing: 2,
      children: assignments.asMap().entries.map((entry) {
        return Container(
          key: ValueKey('shift_dot_${dateString}_${entry.key}'),
          width: 6,
          height: 6,
          decoration: BoxDecoration(color: dotColor, shape: BoxShape.circle),
        );
      }).toList(),
    );
  }

  Widget _buildDayCell(
    ThemeData theme,
    int year,
    int month,
    int day,
    List<ScheduleAssignment> dayAssignments,
  ) {
    final dateString =
        DateTime(year, month, day).toIso8601String().substring(0, 10);
    final isSelected = !widget.isLoading && _selectedDay == day;

    return InkWell(
      key: ValueKey('cal_day_$day'),
      borderRadius: BorderRadius.circular(8),
      onTap: widget.isLoading ? null : () => setState(() => _selectedDay = day),
      child: Container(
        decoration: BoxDecoration(
          borderRadius: BorderRadius.circular(8),
          color: isSelected
              ? theme.colorScheme.primaryContainer.withValues(alpha: 0.5)
              : null,
          border: Border.all(
            color: isSelected
                ? theme.colorScheme.primary
                : theme.colorScheme.outlineVariant.withValues(alpha: 0.4),
          ),
        ),
        padding: const EdgeInsets.symmetric(vertical: 4, horizontal: 2),
        child: Column(
          mainAxisAlignment: MainAxisAlignment.spaceBetween,
          children: [
            Text(
              '$day',
              style: theme.textTheme.bodyMedium?.copyWith(
                fontWeight: isSelected ? FontWeight.bold : FontWeight.normal,
                color: isSelected ? theme.colorScheme.primary : null,
              ),
            ),
            _buildShiftDots(theme, dateString, dayAssignments),
          ],
        ),
      ),
    );
  }

  Widget _buildSelectedDayDetails(
    ThemeData theme,
    String selectedDateString,
    List<ScheduleAssignment> assignments,
  ) {
    final l10n = context.l10n;
    return Container(
      width: double.infinity,
      padding: const EdgeInsets.all(16),
      decoration: BoxDecoration(
        color: theme.colorScheme.surfaceContainerLow,
        borderRadius: BorderRadius.circular(8),
      ),
      child: Column(
        crossAxisAlignment: CrossAxisAlignment.start,
        children: [
          Text(
            l10n.assignmentsForDate(selectedDateString),
            style: theme.textTheme.titleSmall?.copyWith(
              fontWeight: FontWeight.bold,
            ),
          ),
          const SizedBox(height: 8),
          if (assignments.isEmpty)
            Text(l10n.noShiftsForDate)
          else
            ...assignments.map((assignment) {
              return Card(
                elevation: 0,
                color: theme.colorScheme.surface,
                margin: const EdgeInsets.only(bottom: 6),
                child: ListTile(
                  dense: true,
                  leading: const CircleAvatar(
                    radius: 14,
                    child: Icon(Icons.person, size: 16),
                  ),
                  title: Text(
                    assignment.doctorName,
                    style: const TextStyle(fontWeight: FontWeight.bold),
                  ),
                  subtitle: Text(
                    l10n.assignmentSubtitle(
                      assignment.position,
                      assignment.shift,
                    ),
                  ),
                ),
              );
            }),
        ],
      ),
    );
  }

  Widget _buildGridItem(
    ThemeData theme,
    int year,
    int month,
    int index,
    int leadingBlanks,
    Map<String, List<ScheduleAssignment>> assignmentsByDate,
  ) {
    if (index < leadingBlanks) {
      return const SizedBox.shrink();
    }

    final day = index - leadingBlanks + 1;
    final dateString =
        DateTime(year, month, day).toIso8601String().substring(0, 10);
    final dayAssignments = assignmentsByDate[dateString] ?? const [];

    return _buildDayCell(theme, year, month, day, dayAssignments);
  }

  Widget _buildCalendarView(ThemeData theme, ScheduleDraft draft) {
    final parts = draft.targetMonth.split('-');
    final year = int.tryParse(parts[0]) ?? 2026;
    final month = int.tryParse(parts.length > 1 ? parts[1] : '11') ?? 11;

    final daysInMonth = DateTime(year, month + 1, 0).day;
    final firstWeekday = DateTime(year, month, 1).weekday;
    final leadingBlanks = firstWeekday - 1;

    final Map<String, List<ScheduleAssignment>> assignmentsByDate = {};
    for (final a in draft.assignments) {
      assignmentsByDate.putIfAbsent(a.date, () => []).add(a);
    }

    final selectedDateString =
        DateTime(year, month, _selectedDay).toIso8601String().substring(0, 10);
    final selectedDayAssignments =
        assignmentsByDate[selectedDateString] ?? const [];

    return Padding(
      padding: const EdgeInsets.all(16),
      child: Column(
        crossAxisAlignment: CrossAxisAlignment.stretch,
        children: [
          _buildWeekdayHeader(theme),
          GridView.builder(
            shrinkWrap: true,
            physics: const NeverScrollableScrollPhysics(),
            gridDelegate: const SliverGridDelegateWithFixedCrossAxisCount(
              crossAxisCount: 7,
              crossAxisSpacing: 4,
              mainAxisSpacing: 4,
              mainAxisExtent: 48,
            ),
            itemCount: leadingBlanks + daysInMonth,
            itemBuilder: (context, index) {
              return _buildGridItem(
                theme,
                year,
                month,
                index,
                leadingBlanks,
                assignmentsByDate,
              );
            },
          ),
          const SizedBox(height: 16),
          _buildSelectedDayDetails(
            theme,
            selectedDateString,
            selectedDayAssignments,
          ),
        ],
      ),
    );
  }

  Widget _buildEmptyState(BuildContext context) {
    final theme = Theme.of(context);
    final l10n = context.l10n;

    return Padding(
      padding: const EdgeInsets.symmetric(horizontal: 24, vertical: 56),
      child: Center(
        child: Column(
          mainAxisSize: MainAxisSize.min,
          children: [
            CircleAvatar(
              radius: 36,
              backgroundColor: theme.colorScheme.surfaceContainerHighest,
              child: Icon(
                Icons.calendar_month_outlined,
                size: 40,
                color: theme.colorScheme.onSurfaceVariant,
              ),
            ),
            const SizedBox(height: 16),
            Text(
              l10n.awaitingGeneration,
              style: theme.textTheme.titleMedium?.copyWith(
                fontWeight: FontWeight.bold,
              ),
            ),
            const SizedBox(height: 8),
            ConstrainedBox(
              constraints: const BoxConstraints(maxWidth: 420),
              child: Text(
                l10n.awaitingGenerationSubtitle,
                textAlign: TextAlign.center,
                style: theme.textTheme.bodyMedium?.copyWith(
                  color: theme.colorScheme.onSurfaceVariant,
                ),
              ),
            ),
          ],
        ),
      ),
    );
  }

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final l10n = context.l10n;
    final isSkeleton = widget.isLoading && widget.draft == null;
    final effectiveDraft = isSkeleton ? _skeletonDraft : widget.draft;
    final hasDraft = widget.isGenerated || effectiveDraft != null;

    return Skeletonizer(
      enabled: widget.isLoading,
      child: SizedBox(
        width: double.infinity,
        child: Card(
          elevation: 0,
          shape: RoundedRectangleBorder(
            borderRadius: BorderRadius.circular(12),
            side: BorderSide(
              color: theme.colorScheme.outlineVariant.withValues(alpha: 0.6),
            ),
          ),
          child: Column(
            crossAxisAlignment: CrossAxisAlignment.start,
            children: [
              Padding(
                padding: const EdgeInsets.symmetric(
                  horizontal: 16,
                  vertical: 8,
                ),
                child: LayoutBuilder(
                  builder: (context, constraints) {
                    final isCompact = constraints.maxWidth < 500;
                    return SizedBox(
                      width: double.infinity,
                      child: Wrap(
                        alignment: WrapAlignment.spaceBetween,
                        crossAxisAlignment: WrapCrossAlignment.center,
                        spacing: 8,
                        runSpacing: 8,
                        children: [
                          Text(
                            l10n.draftPreviewCanvas,
                            overflow: TextOverflow.ellipsis,
                            style: theme.textTheme.titleMedium?.copyWith(
                              fontWeight: FontWeight.bold,
                            ),
                          ),
                          Wrap(
                            spacing: 4,
                            runSpacing: 4,
                            crossAxisAlignment: WrapCrossAlignment.center,
                            children: [
                              if (hasDraft) ...[
                                _buildExportButton(isCompact: isCompact),
                                _buildPublishButton(isCompact: isCompact),
                              ],
                              IconButton(
                                isSelected: _viewMode == CanvasViewMode.calendar,
                                onPressed: widget.isLoading
                                    ? null
                                    : () => setState(
                                        () =>
                                            _viewMode = CanvasViewMode.calendar,
                                      ),
                                icon: const Icon(Icons.calendar_view_month),
                                tooltip: l10n.calendarViewTooltip,
                              ),
                              IconButton(
                                isSelected: _viewMode == CanvasViewMode.table,
                                onPressed: widget.isLoading
                                    ? null
                                    : () => setState(
                                        () => _viewMode = CanvasViewMode.table,
                                      ),
                                icon: const Icon(Icons.table_chart_outlined),
                                tooltip: l10n.tableViewTooltip,
                              ),
                            ],
                          ),
                        ],
                      ),
                    );
                  },
                ),
              ),
              const Divider(height: 1),
              if (widget.isSolving) ...[
                _buildSolvingBanner(theme),
                const Divider(height: 1),
              ],
              if (!hasDraft)
                _buildEmptyState(context)
              else if (effectiveDraft != null)
                Column(
                  crossAxisAlignment: CrossAxisAlignment.stretch,
                  children: [
                    _buildSummaryBar(theme, effectiveDraft),
                    const Divider(height: 1),
                    _viewMode == CanvasViewMode.table
                        ? _buildTable(theme, effectiveDraft)
                        : _buildCalendarView(theme, effectiveDraft),
                  ],
                )
              else
                Padding(
                  padding: const EdgeInsets.all(16),
                  child:
                      widget.generatedContent ??
                      Center(child: Text(l10n.draftScheduleGenerated)),
                ),
            ],
          ),
        ),
      ),
    );
  }
}
