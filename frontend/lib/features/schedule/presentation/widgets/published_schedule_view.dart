import 'package:flutter/material.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:frontend/features/auth/domain/models/user_role.dart';
import 'package:frontend/features/auth/presentation/controllers/auth_controller.dart';
import 'package:frontend/features/dashboard/domain/models/published_assignment.dart';
import 'package:frontend/features/schedule/presentation/controllers/published_schedule_controller.dart';
import 'package:frontend/l10n/l10n.dart';

class PublishedScheduleView extends ConsumerWidget {
  const PublishedScheduleView({super.key});

  @override
  Widget build(BuildContext context, WidgetRef ref) {
    final l10n = context.l10n;
    final user = ref.watch(currentUserProvider);
    final state = ref.watch(publishedScheduleControllerProvider);
    final notifier = ref.read(publishedScheduleControllerProvider.notifier);

    if (user != null &&
        (!user.role.requiresDepartment || user.departmentId == null)) {
      return _ScheduleNoticeCard(
        icon: Icons.info_outline,
        message: l10n.departmentRequiredScheduleNotice,
      );
    }

    if (state.isLoading) {
      return const Center(child: CircularProgressIndicator());
    }

    if (state.errorMessage != null) {
      return _ScheduleNoticeCard(
        icon: Icons.error_outline,
        isError: true,
        message: state.errorMessage!,
        actionLabel: l10n.retry,
        onAction: () => notifier.loadInitialSchedule(),
      );
    }

    final isDoctor = user?.role == UserRole.doctor;
    return RefreshIndicator(
      onRefresh: () => notifier.loadInitialSchedule(),
      child: SingleChildScrollView(
        physics: const AlwaysScrollableScrollPhysics(),
        padding: const EdgeInsets.symmetric(horizontal: 20, vertical: 16),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            _MonthHeaderCard(
              selectedMonth: state.selectedMonth,
              publishedMonths: state.publishedMonths,
              isPublished: state.isMonthPublished,
              onMonthSelected: notifier.selectMonth,
            ),
            if (isDoctor) ...[
              const SizedBox(height: 12),
              SegmentedButton<ScheduleFilter>(
                segments: [
                  ButtonSegment(
                    value: ScheduleFilter.allShifts,
                    label: Text(l10n.allShifts),
                  ),
                  ButtonSegment(
                    value: ScheduleFilter.myShifts,
                    label: Text(l10n.myShifts),
                  ),
                ],
                selected: {state.filter},
                onSelectionChanged: (selection) =>
                    notifier.setFilter(selection.first),
              ),
            ],
            const SizedBox(height: 12),
            if (!state.isMonthPublished)
              _ScheduleEmptyCard(
                title: l10n.noPublishedSchedule,
                subtitle: l10n.noPublishedScheduleForMonth(
                  state.selectedMonth.isNotEmpty
                      ? state.selectedMonth
                      : l10n.thisMonthFallback,
                ),
              )
            else if (state.filteredAssignments.isEmpty)
              _ScheduleEmptyCard(
                title: l10n.noShiftsScheduled,
                subtitle: state.filter == ScheduleFilter.myShifts &&
                        state.assignments.isNotEmpty
                    ? l10n.noPersonalShiftsForMonth(state.selectedMonth)
                    : l10n.noAssignmentsForMonth(state.selectedMonth),
                actionLabel: state.filter == ScheduleFilter.myShifts &&
                        state.assignments.isNotEmpty
                    ? l10n.showAllShifts
                    : null,
                onAction: () => notifier.setFilter(ScheduleFilter.allShifts),
              )
            else ...[
              _CalendarCard(
                selectedMonth: state.selectedMonth,
                selectedDay: state.selectedDay ?? 1,
                assignments: state.filteredAssignments,
                dayAssignments: state.selectedDayAssignments,
                currentDoctorId: state.currentDoctorId,
                onSelectDay: notifier.selectDay,
              ),
              const SizedBox(height: 12),
              _MonthlyShiftListCard(
                title: state.filter == ScheduleFilter.myShifts
                    ? l10n.myMonthlyShifts
                    : l10n.monthlyShifts,
                assignments: state.filteredAssignments,
                currentDoctorId: state.currentDoctorId,
              ),
            ],
          ],
        ),
      ),
    );
  }
}

class _MonthHeaderCard extends StatelessWidget {
  const _MonthHeaderCard({
    required this.selectedMonth,
    required this.publishedMonths,
    required this.isPublished,
    required this.onMonthSelected,
  });

  final String selectedMonth;
  final List<String> publishedMonths;
  final bool isPublished;
  final ValueChanged<String> onMonthSelected;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final colorScheme = theme.colorScheme;
    final l10n = context.l10n;
    final idx = publishedMonths.indexOf(selectedMonth);
    final prevMonth =
        (idx != -1 && idx + 1 < publishedMonths.length)
        ? publishedMonths[idx + 1]
        : null;
    final nextMonth = idx > 0 ? publishedMonths[idx - 1] : null;
    final displayMonth =
        selectedMonth.isNotEmpty ? selectedMonth : l10n.currentMonth;

    return Card(
      child: Padding(
        padding: const EdgeInsets.symmetric(horizontal: 12, vertical: 14),
        child: Wrap(
          alignment: WrapAlignment.spaceBetween,
          crossAxisAlignment: WrapCrossAlignment.center,
          spacing: 8,
          runSpacing: 8,
          children: [
            Row(
              mainAxisSize: MainAxisSize.min,
              children: [
                IconButton(
                  tooltip: l10n.previousMonthTooltip,
                  icon: const Icon(Icons.chevron_left),
                  onPressed: prevMonth == null
                      ? null
                      : () => onMonthSelected(prevMonth),
                ),
                if (publishedMonths.length > 1)
                  Flexible(
                    child: PopupMenuButton<String>(
                      tooltip: l10n.selectPublishedMonthTooltip,
                      initialValue: selectedMonth,
                      onSelected: onMonthSelected,
                      itemBuilder: (_) => [
                        for (final month in publishedMonths)
                          PopupMenuItem<String>(
                            value: month,
                            child: Row(
                              children: [
                                Text(month),
                                if (month == selectedMonth) ...[
                                  const Spacer(),
                                  const Icon(Icons.check, size: 18),
                                ],
                              ],
                            ),
                          ),
                      ],
                      child: Padding(
                        padding: const EdgeInsets.symmetric(
                          horizontal: 8,
                          vertical: 6,
                        ),
                        child: Row(
                          mainAxisSize: MainAxisSize.min,
                          children: [
                            Flexible(
                              child: Text(
                                displayMonth,
                                overflow: TextOverflow.ellipsis,
                                style: theme.textTheme.titleLarge?.copyWith(
                                  fontWeight: FontWeight.bold,
                                  color: colorScheme.onSurface,
                                ),
                              ),
                            ),
                            const SizedBox(width: 4),
                            const Icon(Icons.arrow_drop_down),
                          ],
                        ),
                      ),
                    ),
                  )
                else
                  Flexible(
                    child: Padding(
                      padding: const EdgeInsets.symmetric(horizontal: 8),
                      child: Text(
                        displayMonth,
                        overflow: TextOverflow.ellipsis,
                        style: theme.textTheme.titleLarge?.copyWith(
                          fontWeight: FontWeight.bold,
                          color: colorScheme.onSurface,
                        ),
                      ),
                    ),
                  ),
                IconButton(
                  tooltip: l10n.nextMonthTooltip,
                  icon: const Icon(Icons.chevron_right),
                  onPressed: nextMonth == null
                      ? null
                      : () => onMonthSelected(nextMonth),
                ),
              ],
            ),
            _StatusPill(isPublished: isPublished),
          ],
        ),
      ),
    );
  }
}

class _StatusPill extends StatelessWidget {
  const _StatusPill({required this.isPublished});

  final bool isPublished;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final colorScheme = theme.colorScheme;
    final isDark = theme.brightness == Brightness.dark;

    final bgColor = isPublished
        ? colorScheme.secondaryContainer
        : Colors.amber.withValues(alpha: 0.16);
    final borderColor = isPublished
        ? colorScheme.secondary.withValues(alpha: 0.4)
        : colorScheme.outlineVariant;
    final dotColor = isPublished ? colorScheme.secondary : Colors.amber.shade700;
    final textColor = isPublished
        ? colorScheme.onSecondaryContainer
        : (isDark ? Colors.amber.shade200 : Colors.amber.shade900);

    return Container(
      padding: const EdgeInsets.symmetric(horizontal: 10, vertical: 4),
      decoration: BoxDecoration(
        color: bgColor,
        borderRadius: BorderRadius.circular(16),
        border: Border.all(color: borderColor),
      ),
      child: Row(
        mainAxisSize: MainAxisSize.min,
        children: [
          Icon(Icons.circle, size: 8, color: dotColor),
          const SizedBox(width: 6),
          Text(
            isPublished
                ? context.l10n.published
                : context.l10n.awaitingPublication,
            style: TextStyle(
              color: textColor,
              fontSize: 12,
              fontWeight: FontWeight.w600,
            ),
          ),
        ],
      ),
    );
  }
}

class _CalendarCard extends StatelessWidget {
  const _CalendarCard({
    required this.selectedMonth,
    required this.selectedDay,
    required this.assignments,
    required this.dayAssignments,
    required this.currentDoctorId,
    required this.onSelectDay,
  });

  final String selectedMonth;
  final int selectedDay;
  final List<PublishedAssignment> assignments;
  final List<PublishedAssignment> dayAssignments;
  final String? currentDoctorId;
  final ValueChanged<int> onSelectDay;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final colorScheme = theme.colorScheme;
    final l10n = context.l10n;
    final now = DateTime.now();
    final parts = selectedMonth.split('-');
    final year = int.tryParse(parts[0]) ?? now.year;
    final month =
        parts.length > 1 ? (int.tryParse(parts[1]) ?? now.month) : now.month;

    final daysInMonth = DateTime(year, month + 1, 0).day;
    final leadingBlanks = DateTime(year, month, 1).weekday - 1;
    final assignmentsByDate = <String, List<PublishedAssignment>>{};
    for (final item in assignments) {
      assignmentsByDate.putIfAbsent(item.date, () => []).add(item);
    }

    final selectedDateString =
        DateTime(year, month, selectedDay).toIso8601String().substring(0, 10);

    return Card(
      child: Padding(
        padding: const EdgeInsets.all(16),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            const _WeekdayHeader(),
            GridView.builder(
              shrinkWrap: true,
              physics: const NeverScrollableScrollPhysics(),
              gridDelegate: const SliverGridDelegateWithFixedCrossAxisCount(
                crossAxisCount: 7,
                crossAxisSpacing: 4,
                mainAxisSpacing: 4,
                mainAxisExtent: 52,
              ),
              itemCount: leadingBlanks + daysInMonth,
              itemBuilder: (context, index) {
                if (index < leadingBlanks) return const SizedBox.shrink();
                final day = index - leadingBlanks + 1;
                final dateString = DateTime(year, month, day)
                    .toIso8601String()
                    .substring(0, 10);
                final count = assignmentsByDate[dateString]?.length ?? 0;
                final isSelected = day == selectedDay;

                return Semantics(
                  button: true,
                  selected: isSelected,
                  label: l10n.calendarDaySemanticsLabel(dateString, count),
                  child: InkWell(
                    key: ValueKey('pub_cal_day_$day'),
                    borderRadius: BorderRadius.circular(8),
                    onTap: () => onSelectDay(day),
                    child: Container(
                      padding: const EdgeInsets.symmetric(
                        vertical: 4,
                        horizontal: 2,
                      ),
                      decoration: BoxDecoration(
                        borderRadius: BorderRadius.circular(8),
                        color: isSelected
                            ? colorScheme.primaryContainer.withValues(
                                alpha: 0.5,
                              )
                            : null,
                        border: Border.all(
                          color: isSelected
                              ? colorScheme.primary
                              : colorScheme.outlineVariant.withValues(
                                  alpha: 0.45,
                                ),
                        ),
                      ),
                      child: Column(
                        mainAxisAlignment: MainAxisAlignment.spaceBetween,
                        children: [
                          Text(
                            '$day',
                            style: theme.textTheme.bodyMedium?.copyWith(
                              fontWeight: isSelected
                                  ? FontWeight.bold
                                  : FontWeight.normal,
                              color: isSelected
                                  ? colorScheme.primary
                                  : colorScheme.onSurface,
                            ),
                          ),
                          _DayShiftDots(
                            dateString: dateString,
                            count: count,
                          ),
                        ],
                      ),
                    ),
                  ),
                );
              },
            ),
            const SizedBox(height: 16),
            Container(
              padding: const EdgeInsets.all(12),
              decoration: BoxDecoration(
                color: colorScheme.surfaceContainerLow,
                borderRadius: BorderRadius.circular(10),
                border: Border.all(
                  color: colorScheme.outlineVariant.withValues(alpha: 0.6),
                ),
              ),
              child: Column(
                crossAxisAlignment: CrossAxisAlignment.stretch,
                children: [
                  Text(
                    l10n.shiftsOnDate(selectedDateString),
                    style: theme.textTheme.titleSmall?.copyWith(
                      fontWeight: FontWeight.bold,
                      color: colorScheme.onSurface,
                    ),
                  ),
                  const SizedBox(height: 8),
                  if (dayAssignments.isEmpty)
                    Text(
                      l10n.noShiftsAssignedForDate,
                      style: theme.textTheme.bodyMedium?.copyWith(
                        color: colorScheme.onSurfaceVariant,
                      ),
                    )
                  else
                    for (final item in dayAssignments) ...[
                      _ScheduleRowTile(
                        assignment: item,
                        isMine: currentDoctorId != null &&
                            item.doctorId == currentDoctorId,
                      ),
                      const SizedBox(height: 8),
                    ],
                ],
              ),
            ),
          ],
        ),
      ),
    );
  }
}

class _WeekdayHeader extends StatelessWidget {
  const _WeekdayHeader();

  @override
  Widget build(BuildContext context) {
    final weekdays = localizedWeekdayLabels(context.l10n);
    final style = Theme.of(context).textTheme.labelMedium?.copyWith(
      fontWeight: FontWeight.bold,
      color: Theme.of(context).colorScheme.onSurfaceVariant,
    );

    return Padding(
      padding: const EdgeInsets.only(bottom: 8),
      child: Row(
        children: [
          for (final day in weekdays)
            Expanded(
              child: Center(child: Text(day, style: style)),
            ),
        ],
      ),
    );
  }
}

class _DayShiftDots extends StatelessWidget {
  const _DayShiftDots({required this.dateString, required this.count});

  final String dateString;
  final int count;

  @override
  Widget build(BuildContext context) {
    if (count == 0) return const SizedBox(height: 8);

    return Wrap(
      alignment: WrapAlignment.center,
      spacing: 2,
      runSpacing: 2,
      children: [
        for (var i = 0; i < count; i++)
          Container(
            key: ValueKey('pub_shift_dot_${dateString}_$i'),
            width: 6,
            height: 6,
            decoration: const BoxDecoration(
              color: Colors.green,
              shape: BoxShape.circle,
            ),
          ),
      ],
    );
  }
}

class _MonthlyShiftListCard extends StatelessWidget {
  const _MonthlyShiftListCard({
    required this.title,
    required this.assignments,
    required this.currentDoctorId,
  });

  final String title;
  final List<PublishedAssignment> assignments;
  final String? currentDoctorId;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final colorScheme = theme.colorScheme;

    return Card(
      child: Padding(
        padding: const EdgeInsets.all(16),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            Text(
              title,
              style: theme.textTheme.titleMedium?.copyWith(
                fontWeight: FontWeight.w600,
                color: colorScheme.onSurface,
              ),
            ),
            const SizedBox(height: 12),
            for (final item in assignments) ...[
              _ScheduleRowTile(
                assignment: item,
                showDate: true,
                isMine: currentDoctorId != null &&
                    item.doctorId == currentDoctorId,
              ),
              const SizedBox(height: 8),
            ],
          ],
        ),
      ),
    );
  }
}

class _ScheduleRowTile extends StatelessWidget {
  const _ScheduleRowTile({
    required this.assignment,
    this.showDate = false,
    this.isMine = false,
  });

  final PublishedAssignment assignment;
  final bool showDate;
  final bool isMine;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final colorScheme = theme.colorScheme;
    final subtitleParts = [
      if (showDate) assignment.date,
      if (assignment.positionName != null) assignment.positionName!,
    ];

    return Container(
      padding: const EdgeInsets.symmetric(horizontal: 12, vertical: 10),
      decoration: BoxDecoration(
        color: isMine
            ? colorScheme.primaryContainer.withValues(alpha: 0.28)
            : colorScheme.surfaceContainerLow,
        borderRadius: BorderRadius.circular(10),
        border: Border.all(
          color: isMine
              ? colorScheme.primary.withValues(alpha: 0.4)
              : colorScheme.outlineVariant.withValues(alpha: 0.6),
        ),
      ),
      child: Row(
        children: [
          Expanded(
            child: Column(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                Text(
                  assignment.doctorName ?? context.l10n.assignedDoctorFallback,
                  style: theme.textTheme.bodyLarge?.copyWith(
                    fontWeight: FontWeight.w600,
                    color: colorScheme.onSurface,
                  ),
                ),
                if (subtitleParts.isNotEmpty) ...[
                  const SizedBox(height: 2),
                  Text(
                    subtitleParts.join(' • '),
                    style: theme.textTheme.bodySmall?.copyWith(
                      color: colorScheme.onSurfaceVariant,
                    ),
                  ),
                ],
              ],
            ),
          ),
          Wrap(
            spacing: 6,
            children: [
              if (assignment.isWeekend)
                _TagPill(label: context.l10n.weekendBadge),
              if (assignment.shiftName != null)
                _TagPill(label: assignment.shiftName!),
            ],
          ),
        ],
      ),
    );
  }
}

class _TagPill extends StatelessWidget {
  const _TagPill({required this.label});

  final String label;

  @override
  Widget build(BuildContext context) {
    final colorScheme = Theme.of(context).colorScheme;
    return Container(
      padding: const EdgeInsets.symmetric(horizontal: 8, vertical: 4),
      decoration: BoxDecoration(
        color: colorScheme.surfaceContainerHighest,
        borderRadius: BorderRadius.circular(12),
        border: Border.all(color: colorScheme.outlineVariant),
      ),
      child: Text(
        label,
        style: TextStyle(
          fontSize: 12,
          fontWeight: FontWeight.w500,
          color: colorScheme.onSurfaceVariant,
        ),
      ),
    );
  }
}

class _ScheduleEmptyCard extends StatelessWidget {
  const _ScheduleEmptyCard({
    required this.title,
    required this.subtitle,
    this.actionLabel,
    this.onAction,
  });

  final String title;
  final String subtitle;
  final String? actionLabel;
  final VoidCallback? onAction;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final colorScheme = theme.colorScheme;

    return Card(
      child: Padding(
        padding: const EdgeInsets.symmetric(horizontal: 20, vertical: 32),
        child: Column(
          children: [
            Icon(
              Icons.event_busy_outlined,
              size: 40,
              color: colorScheme.onSurfaceVariant,
            ),
            const SizedBox(height: 12),
            Text(
              title,
              style: theme.textTheme.titleMedium?.copyWith(
                fontWeight: FontWeight.w600,
                color: colorScheme.onSurface,
              ),
            ),
            const SizedBox(height: 6),
            Text(
              subtitle,
              textAlign: TextAlign.center,
              style: theme.textTheme.bodyMedium?.copyWith(
                color: colorScheme.onSurfaceVariant,
              ),
            ),
            if (actionLabel != null && onAction != null) ...[
              const SizedBox(height: 16),
              FilledButton.tonal(
                onPressed: onAction,
                child: Text(actionLabel!),
              ),
            ],
          ],
        ),
      ),
    );
  }
}

class _ScheduleNoticeCard extends StatelessWidget {
  const _ScheduleNoticeCard({
    required this.icon,
    required this.message,
    this.isError = false,
    this.actionLabel,
    this.onAction,
  });

  final IconData icon;
  final String message;
  final bool isError;
  final String? actionLabel;
  final VoidCallback? onAction;

  @override
  Widget build(BuildContext context) {
    final colorScheme = Theme.of(context).colorScheme;
    return Center(
      child: Padding(
        padding: const EdgeInsets.all(20),
        child: Card(
          child: Padding(
            padding: const EdgeInsets.all(20),
            child: Column(
              mainAxisSize: MainAxisSize.min,
              children: [
                Icon(
                  icon,
                  size: 32,
                  color: isError ? colorScheme.error : colorScheme.primary,
                ),
                const SizedBox(height: 12),
                Text(
                  message,
                  textAlign: TextAlign.center,
                  style: Theme.of(context).textTheme.bodyMedium?.copyWith(
                    color: colorScheme.onSurface,
                  ),
                ),
                if (actionLabel != null && onAction != null) ...[
                  const SizedBox(height: 16),
                  FilledButton.tonalIcon(
                    onPressed: onAction,
                    icon: const Icon(Icons.refresh),
                    label: Text(actionLabel!),
                  ),
                ],
              ],
            ),
          ),
        ),
      ),
    );
  }
}
