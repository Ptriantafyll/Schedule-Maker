import 'package:flutter/material.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:frontend/features/auth/domain/models/user_role.dart';
import 'package:frontend/features/auth/presentation/controllers/auth_controller.dart';
import 'package:frontend/features/dashboard/domain/models/published_assignment.dart';
import 'package:frontend/features/dashboard/presentation/controllers/dashboard_controller.dart';
import 'package:frontend/l10n/l10n.dart';

class DashboardView extends ConsumerWidget {
  const DashboardView({super.key, this.onViewFullSchedule, this.now});

  final VoidCallback? onViewFullSchedule;
  final DateTime? now;

  @override
  Widget build(BuildContext context, WidgetRef ref) {
    final user = ref.watch(currentUserProvider);
    final state = ref.watch(dashboardControllerProvider);

    if (user != null &&
        (!user.role.requiresDepartment || user.departmentId == null)) {
      return const _DepartmentRequiredNotice();
    }

    if (state.isLoading) {
      return const Center(child: CircularProgressIndicator());
    }

    if (state.errorMessage != null) {
      return _DashboardErrorCard(
        message: state.errorMessage!,
        onRetry: () => ref
            .read(dashboardControllerProvider.notifier)
            .loadDashboard(now: now),
      );
    }

    final isDoctor = user?.role == UserRole.doctor;
    return RefreshIndicator(
      onRefresh: () => ref
          .read(dashboardControllerProvider.notifier)
          .loadDashboard(now: now),
      child: SingleChildScrollView(
        physics: const AlwaysScrollableScrollPhysics(),
        padding: const EdgeInsets.symmetric(horizontal: 20, vertical: 16),
        child: isDoctor
            ? _DoctorDashboardView(
                state: state,
                now: now ?? DateTime.now(),
                onViewFullSchedule: onViewFullSchedule,
              )
            : _DepartmentOverviewView(state: state),
      ),
    );
  }
}

class _DepartmentRequiredNotice extends StatelessWidget {
  const _DepartmentRequiredNotice();

  @override
  Widget build(BuildContext context) {
    final colorScheme = Theme.of(context).colorScheme;
    return Center(
      child: Padding(
        padding: const EdgeInsets.all(20),
        child: Card(
          child: Padding(
            padding: const EdgeInsets.all(20),
            child: Row(
              children: [
                Icon(Icons.info_outline, color: colorScheme.primary),
                const SizedBox(width: 12),
                Expanded(
                  child: Text(
                    context.l10n.departmentRequiredDashboardNotice,
                    style: Theme.of(context).textTheme.bodyMedium?.copyWith(
                      color: colorScheme.onSurface,
                    ),
                  ),
                ),
              ],
            ),
          ),
        ),
      ),
    );
  }
}

class _DashboardErrorCard extends StatelessWidget {
  const _DashboardErrorCard({required this.message, required this.onRetry});

  final String message;
  final VoidCallback onRetry;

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
                Icon(Icons.error_outline, color: colorScheme.error, size: 32),
                const SizedBox(height: 12),
                Text(
                  message,
                  textAlign: TextAlign.center,
                  style: Theme.of(context).textTheme.bodyMedium?.copyWith(
                    color: colorScheme.onSurface,
                  ),
                ),
                const SizedBox(height: 16),
                FilledButton.tonalIcon(
                  onPressed: onRetry,
                  icon: const Icon(Icons.refresh),
                  label: Text(context.l10n.retry),
                ),
              ],
            ),
          ),
        ),
      ),
    );
  }
}

class _MonthStatusCard extends StatelessWidget {
  const _MonthStatusCard({
    required this.targetMonth,
    required this.isPublished,
  });

  final String targetMonth;
  final bool isPublished;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final colorScheme = theme.colorScheme;
    final displayMonth = targetMonth.isNotEmpty
        ? targetMonth
        : context.l10n.currentMonth;

    return Card(
      child: Padding(
        padding: const EdgeInsets.all(20),
        child: Row(
          mainAxisAlignment: MainAxisAlignment.spaceBetween,
          children: [
            Flexible(
              child: Text(
                displayMonth,
                style: theme.textTheme.headlineSmall?.copyWith(
                  fontWeight: FontWeight.bold,
                  color: colorScheme.onSurface,
                ),
              ),
            ),
            const SizedBox(width: 12),
            _StatusBadge(isPublished: isPublished),
          ],
        ),
      ),
    );
  }
}

class _StatusBadge extends StatelessWidget {
  const _StatusBadge({required this.isPublished});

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

class _DoctorDashboardView extends StatelessWidget {
  const _DoctorDashboardView({
    required this.state,
    required this.now,
    required this.onViewFullSchedule,
  });

  final DashboardState state;
  final DateTime now;
  final VoidCallback? onViewFullSchedule;

  @override
  Widget build(BuildContext context) {
    final l10n = context.l10n;
    final previewShifts = state.upcomingShifts.take(3).toList();

    return Column(
      crossAxisAlignment: CrossAxisAlignment.stretch,
      children: [
        _MonthStatusCard(
          targetMonth: state.targetMonth,
          isPublished: state.isMonthPublished,
        ),
        const SizedBox(height: 12),
        _NextShiftCard(nextShift: state.nextShift, now: now),
        const SizedBox(height: 12),
        _ResponsiveMetricRow(
          cards: [
            _StatCard(
              label: l10n.totalDuties,
              value: '${state.totalDutiesCount}',
              icon: Icons.event_available_outlined,
            ),
            _StatCard(
              label: l10n.weekendDuties,
              value: '${state.weekendDutiesCount}',
              icon: Icons.weekend_outlined,
            ),
            _TeamAndPositionsCard(
              teamName: state.teamName,
              positionNames: state.eligiblePositionNames,
            ),
          ],
        ),
        const SizedBox(height: 12),
        _UpcomingShiftsCard(
          shifts: previewShifts,
          onViewFullSchedule: onViewFullSchedule,
        ),
      ],
    );
  }
}

class _NextShiftCard extends StatelessWidget {
  const _NextShiftCard({required this.nextShift, required this.now});

  final PublishedAssignment? nextShift;
  final DateTime now;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final colorScheme = theme.colorScheme;
    final l10n = context.l10n;
    final shift = nextShift;

    return Card(
      shape: RoundedRectangleBorder(
        borderRadius: BorderRadius.circular(12),
        side: BorderSide(
          color: shift != null
              ? colorScheme.primary.withValues(alpha: 0.35)
              : colorScheme.outlineVariant.withValues(alpha: 0.6),
        ),
      ),
      child: Padding(
        padding: const EdgeInsets.all(20),
        child: shift == null
            ? Column(
                crossAxisAlignment: CrossAxisAlignment.start,
                children: [
                  Text(
                    l10n.nextShift,
                    style: theme.textTheme.titleMedium?.copyWith(
                      fontWeight: FontWeight.w600,
                      color: colorScheme.onSurface,
                    ),
                  ),
                  const SizedBox(height: 8),
                  Text(
                    l10n.noUpcomingShiftsScheduled,
                    style: theme.textTheme.bodyMedium?.copyWith(
                      color: colorScheme.onSurfaceVariant,
                    ),
                  ),
                ],
              )
            : Column(
                crossAxisAlignment: CrossAxisAlignment.start,
                children: [
                  Row(
                    mainAxisAlignment: MainAxisAlignment.spaceBetween,
                    children: [
                      Text(
                        l10n.nextShift,
                        style: theme.textTheme.titleMedium?.copyWith(
                          fontWeight: FontWeight.w600,
                          color: colorScheme.onSurface,
                        ),
                      ),
                      _CountdownPill(dateString: shift.date, now: now),
                    ],
                  ),
                  const SizedBox(height: 12),
                  Text(
                    shift.positionName ?? l10n.assignedDuty,
                    style: theme.textTheme.headlineSmall?.copyWith(
                      fontWeight: FontWeight.bold,
                      color: colorScheme.onSurface,
                    ),
                  ),
                  const SizedBox(height: 6),
                  Wrap(
                    spacing: 12,
                    runSpacing: 6,
                    crossAxisAlignment: WrapCrossAlignment.center,
                    children: [
                      Text(
                        shift.date,
                        style: theme.textTheme.bodyMedium?.copyWith(
                          color: colorScheme.onSurface,
                          fontWeight: FontWeight.w500,
                        ),
                      ),
                      if (shift.shiftName != null)
                        _MetaPill(label: shift.shiftName!),
                    ],
                  ),
                ],
              ),
      ),
    );
  }
}

class _CountdownPill extends StatelessWidget {
  const _CountdownPill({required this.dateString, required this.now});

  final String dateString;
  final DateTime now;

  @override
  Widget build(BuildContext context) {
    final parsed = DateTime.tryParse(dateString);
    if (parsed == null) return const SizedBox.shrink();

    // Normalize both dates to midnight so DST boundaries don't skew day counts.
    final today = DateTime(now.year, now.month, now.day);
    final shiftDay = DateTime(parsed.year, parsed.month, parsed.day);
    final diffDays = shiftDay.difference(today).inDays;

    final l10n = context.l10n;
    final label = switch (diffDays) {
      0 => l10n.countdownToday,
      1 => l10n.countdownTomorrow,
      _ => diffDays > 1 ? l10n.countdownInDays(diffDays) : dateString,
    };

    final colorScheme = Theme.of(context).colorScheme;
    final isToday = diffDays == 0;

    return Container(
      padding: const EdgeInsets.symmetric(horizontal: 10, vertical: 4),
      decoration: BoxDecoration(
        color: isToday ? colorScheme.primary : colorScheme.primaryContainer,
        borderRadius: BorderRadius.circular(16),
      ),
      child: Text(
        label,
        style: TextStyle(
          color: isToday
              ? colorScheme.onPrimary
              : colorScheme.onPrimaryContainer,
          fontSize: 12,
          fontWeight: FontWeight.w600,
        ),
      ),
    );
  }
}

class _TeamAndPositionsCard extends StatelessWidget {
  const _TeamAndPositionsCard({
    required this.teamName,
    required this.positionNames,
  });

  final String? teamName;
  final List<String> positionNames;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final colorScheme = theme.colorScheme;
    final l10n = context.l10n;

    return Card(
      child: Padding(
        padding: const EdgeInsets.all(16),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.start,
          children: [
            Row(
              children: [
                Icon(
                  Icons.groups_outlined,
                  size: 18,
                  color: colorScheme.primary,
                ),
                const SizedBox(width: 8),
                Expanded(
                  child: Text(
                    l10n.teamAndPositions,
                    style: theme.textTheme.labelLarge?.copyWith(
                      color: colorScheme.onSurfaceVariant,
                    ),
                  ),
                ),
              ],
            ),
            const SizedBox(height: 8),
            Text(
              l10n.teamWithPrefix(teamName ?? l10n.unassignedTeam),
              style: theme.textTheme.titleSmall?.copyWith(
                fontWeight: FontWeight.w600,
                color: colorScheme.onSurface,
              ),
            ),
            const SizedBox(height: 8),
            if (positionNames.isEmpty)
              Text(
                l10n.noEligiblePositionsAssigned,
                style: theme.textTheme.bodySmall?.copyWith(
                  color: colorScheme.onSurfaceVariant,
                ),
              )
            else
              Wrap(
                spacing: 8,
                runSpacing: 6,
                children: [
                  for (final name in positionNames) _MetaPill(label: name),
                ],
              ),
          ],
        ),
      ),
    );
  }
}

class _UpcomingShiftsCard extends StatelessWidget {
  const _UpcomingShiftsCard({
    required this.shifts,
    required this.onViewFullSchedule,
  });

  final List<PublishedAssignment> shifts;
  final VoidCallback? onViewFullSchedule;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final colorScheme = theme.colorScheme;
    final l10n = context.l10n;

    return Card(
      child: Padding(
        padding: const EdgeInsets.all(16),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            Text(
              l10n.upcomingShifts,
              style: theme.textTheme.titleMedium?.copyWith(
                fontWeight: FontWeight.w600,
                color: colorScheme.onSurface,
              ),
            ),
            const SizedBox(height: 12),
            if (shifts.isEmpty)
              Text(
                l10n.upcomingShiftsEmptyHint,
                style: theme.textTheme.bodyMedium?.copyWith(
                  color: colorScheme.onSurfaceVariant,
                ),
              )
            else
              for (final shift in shifts) ...[
                _AssignmentTile(
                  primaryText: shift.positionName ?? l10n.assignedDuty,
                  dateText: shift.date,
                  shiftName: shift.shiftName,
                  isWeekend: shift.isWeekend,
                ),
                const SizedBox(height: 8),
              ],
            if (onViewFullSchedule != null) ...[
              const SizedBox(height: 8),
              OutlinedButton.icon(
                onPressed: onViewFullSchedule,
                icon: const Icon(Icons.calendar_month_outlined),
                label: Text(l10n.viewFullSchedule),
              ),
            ],
          ],
        ),
      ),
    );
  }
}

class _DepartmentOverviewView extends StatelessWidget {
  const _DepartmentOverviewView({required this.state});

  final DashboardState state;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final colorScheme = theme.colorScheme;
    final l10n = context.l10n;

    return Column(
      crossAxisAlignment: CrossAxisAlignment.stretch,
      children: [
        _MonthStatusCard(
          targetMonth: state.targetMonth,
          isPublished: state.isMonthPublished,
        ),
        const SizedBox(height: 12),
        _ResponsiveMetricRow(
          cards: [
            _StatCard(
              label: l10n.totalMonthlyDuties,
              value: '${state.totalDutiesCount}',
              icon: Icons.calendar_today_outlined,
            ),
            _StatCard(
              label: l10n.rosterHeadcount,
              value: '${state.rosterHeadcount}',
              icon: Icons.badge_outlined,
            ),
          ],
        ),
        const SizedBox(height: 12),
        Card(
          child: Padding(
            padding: const EdgeInsets.all(16),
            child: Column(
              crossAxisAlignment: CrossAxisAlignment.stretch,
              children: [
                Text(
                  l10n.todayOnDuty,
                  style: theme.textTheme.titleMedium?.copyWith(
                    fontWeight: FontWeight.w600,
                    color: colorScheme.onSurface,
                  ),
                ),
                const SizedBox(height: 12),
                if (state.todayAssignments.isEmpty)
                  Text(
                    l10n.noShiftsScheduledToday,
                    style: theme.textTheme.bodyMedium?.copyWith(
                      color: colorScheme.onSurfaceVariant,
                    ),
                  )
                else
                  for (final assignment in state.todayAssignments) ...[
                    _AssignmentTile(
                      primaryText:
                          assignment.doctorName ?? l10n.assignedDoctorFallback,
                      subtitleText: assignment.positionName,
                      shiftName: assignment.shiftName,
                      isWeekend: assignment.isWeekend,
                    ),
                    const SizedBox(height: 8),
                  ],
              ],
            ),
          ),
        ),
      ],
    );
  }
}

class _ResponsiveMetricRow extends StatelessWidget {
  const _ResponsiveMetricRow({required this.cards});

  final List<Widget> cards;

  @override
  Widget build(BuildContext context) {
    return LayoutBuilder(
      builder: (context, constraints) {
        if (constraints.maxWidth > 650) {
          return IntrinsicHeight(
            child: Row(
              crossAxisAlignment: CrossAxisAlignment.stretch,
              children: [
                for (var i = 0; i < cards.length; i++) ...[
                  if (i > 0) const SizedBox(width: 12),
                  Expanded(child: cards[i]),
                ],
              ],
            ),
          );
        }

        return Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            for (var i = 0; i < cards.length; i++) ...[
              if (i > 0) const SizedBox(height: 12),
              cards[i],
            ],
          ],
        );
      },
    );
  }
}

class _StatCard extends StatelessWidget {
  const _StatCard({
    required this.label,
    required this.value,
    required this.icon,
  });

  final String label;
  final String value;
  final IconData icon;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final colorScheme = theme.colorScheme;

    return Card(
      child: Padding(
        padding: const EdgeInsets.all(16),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.start,
          children: [
            Row(
              children: [
                Icon(icon, size: 18, color: colorScheme.primary),
                const SizedBox(width: 8),
                Expanded(
                  child: Text(
                    label,
                    style: theme.textTheme.labelLarge?.copyWith(
                      color: colorScheme.onSurfaceVariant,
                    ),
                  ),
                ),
              ],
            ),
            const SizedBox(height: 8),
            Text(
              value,
              style: theme.textTheme.headlineMedium?.copyWith(
                fontWeight: FontWeight.bold,
                color: colorScheme.onSurface,
              ),
            ),
          ],
        ),
      ),
    );
  }
}

class _AssignmentTile extends StatelessWidget {
  const _AssignmentTile({
    required this.primaryText,
    this.subtitleText,
    this.dateText,
    this.shiftName,
    this.isWeekend = false,
  });

  final String primaryText;
  final String? subtitleText;
  final String? dateText;
  final String? shiftName;
  final bool isWeekend;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final colorScheme = theme.colorScheme;

    return Container(
      padding: const EdgeInsets.symmetric(horizontal: 12, vertical: 10),
      decoration: BoxDecoration(
        color: colorScheme.surfaceContainerLow,
        borderRadius: BorderRadius.circular(10),
        border: Border.all(
          color: colorScheme.outlineVariant.withValues(alpha: 0.6),
        ),
      ),
      child: Row(
        children: [
          Expanded(
            child: Column(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                Text(
                  primaryText,
                  style: theme.textTheme.bodyLarge?.copyWith(
                    fontWeight: FontWeight.w600,
                    color: colorScheme.onSurface,
                  ),
                ),
                if (subtitleText != null) ...[
                  const SizedBox(height: 2),
                  Text(
                    subtitleText!,
                    style: theme.textTheme.bodySmall?.copyWith(
                      color: colorScheme.onSurfaceVariant,
                    ),
                  ),
                ],
                if (dateText != null) ...[
                  const SizedBox(height: 2),
                  Text(
                    dateText!,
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
              if (isWeekend) _MetaPill(label: context.l10n.weekendBadge),
              if (shiftName != null) _MetaPill(label: shiftName!),
            ],
          ),
        ],
      ),
    );
  }
}

class _MetaPill extends StatelessWidget {
  const _MetaPill({required this.label});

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
