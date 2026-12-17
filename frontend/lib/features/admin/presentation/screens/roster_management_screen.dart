import 'package:flutter/gestures.dart';
import 'package:flutter/material.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:frontend/features/admin/domain/models/roster_doctor.dart';
import 'package:frontend/features/admin/domain/models/roster_position.dart';
import 'package:frontend/features/admin/domain/models/roster_shift.dart';
import 'package:frontend/features/admin/domain/models/roster_team.dart';
import 'package:frontend/features/admin/domain/models/staff_invitation.dart';
import 'package:frontend/features/admin/presentation/controllers/roster_management_controller.dart';
import 'package:frontend/features/admin/presentation/widgets/roster_dialogs.dart';
import 'package:frontend/l10n/l10n.dart';
import 'package:skeletonizer/skeletonizer.dart';

class RosterManagementScreen extends ConsumerStatefulWidget {
  const RosterManagementScreen({super.key});

  @override
  ConsumerState<RosterManagementScreen> createState() =>
      _RosterManagementScreenState();
}

class _RosterManagementScreenState
    extends ConsumerState<RosterManagementScreen> {
  static const _skeletonState = RosterManagementState(
    teams: [
      RosterTeam(id: 'sk-team', name: 'Cardiology Alpha', departmentId: 'sk'),
    ],
    positions: [
      RosterPosition(
        id: 'sk-pos',
        name: 'Emergency Room',
        departmentId: 'sk',
        dutyDays: [0, 1, 2, 3, 4],
      ),
    ],
    shifts: [
      RosterShift(
        id: 'sk-shift',
        name: 'Day Shift',
        positionId: 'sk-pos',
        doctorsPerShift: 2,
        grantsDayOff: true,
      ),
    ],
    doctors: [
      RosterDoctor(
        id: 'sk-doc-1',
        name: 'Dr. Gregory House',
        departmentId: 'sk',
        teamId: 'sk-team',
        positionIds: ['sk-pos'],
      ),
      RosterDoctor(
        id: 'sk-doc-2',
        name: 'Dr. Allison Cameron',
        departmentId: 'sk',
        teamId: 'sk-team',
        positionIds: ['sk-pos'],
      ),
    ],
  );

  @override
  void initState() {
    super.initState();
    WidgetsBinding.instance.addPostFrameCallback((_) {
      ref.read(rosterManagementControllerProvider.notifier).loadRoster();
    });
  }

  void _showSuccess(String message) {
    if (!mounted) return;
    ScaffoldMessenger.of(
      context,
    ).showSnackBar(SnackBar(content: Text(message)));
  }

  Future<void> _confirmDelete({
    required String title,
    required String message,
    required String successText,
    required Future<bool> Function(RosterManagementController notifier)
    onDelete,
  }) async {
    final confirmed = await showRosterConfirmDeleteDialog(
      context,
      title: title,
      message: message,
    );
    if (!confirmed || !mounted) return;

    final ok = await onDelete(
      ref.read(rosterManagementControllerProvider.notifier),
    );
    if (ok) _showSuccess(successText);
  }

  Future<void> _handleAddOrEditTeam({RosterTeam? existing}) async {
    final state = ref.read(rosterManagementControllerProvider);
    final result = await showRosterTeamDialog(
      context,
      initialTeam: existing,
      doctors: state.doctors,
      teams: state.teams,
    );
    if (result == null || !mounted) return;

    final notifier = ref.read(rosterManagementControllerProvider.notifier);
    final ok = existing == null
        ? await notifier.createTeam(
            name: result.name,
            doctorIds: result.doctorIds,
          )
        : await notifier.updateTeam(teamId: existing.id, name: result.name);
    if (ok && mounted) {
      final l10n = context.l10n;
      _showSuccess(existing == null ? l10n.teamCreated : l10n.teamUpdated);
    }
  }

  Future<void> _handleTeamDoctors(RosterTeam team) async {
    final l10n = context.l10n;
    final state = ref.read(rosterManagementControllerProvider);
    final notifier = ref.read(rosterManagementControllerProvider.notifier);
    await showRosterDoctorsChecklistDialog(
      context,
      title: l10n.teamDoctorsModalTitle(team.name),
      doctors: state.doctors,
      teams: state.teams,
      initialSelectedIds: {
        for (final doc in state.doctors)
          if (doc.teamId == team.id) doc.id,
      },
      onToggleDoctor: (doctorId, isMember) => notifier.setDoctorTeamMembership(
        doctorId: doctorId,
        teamId: team.id,
        isMember: isMember,
      ),
    );
  }

  Future<void> _handleAddOrEditPosition({RosterPosition? existing}) async {
    final state = ref.read(rosterManagementControllerProvider);
    final notifier = ref.read(rosterManagementControllerProvider.notifier);
    final result = await showRosterPositionDialog(
      context,
      initialPosition: existing,
      doctors: state.doctors,
      teams: state.teams,
      onToggleDoctor: existing == null
          ? null
          : (doctorId, isEligible) => notifier.setDoctorPositionEligibility(
              doctorId: doctorId,
              positionId: existing.id,
              isEligible: isEligible,
            ),
    );
    if (result == null || !mounted) return;

    final ok = existing == null
        ? await notifier.createPosition(
            name: result.name,
            dutyDays: result.dutyDays,
            eligibleDoctorIds: result.eligibleDoctorIds,
          )
        : await notifier.updatePosition(
            positionId: existing.id,
            name: result.name,
            dutyDays: result.dutyDays,
          );
    if (ok && mounted) {
      final l10n = context.l10n;
      _showSuccess(
        existing == null ? l10n.positionCreated : l10n.positionUpdated,
      );
    }
  }

  Future<void> _handleAddOrEditShift({
    required String positionId,
    RosterShift? existing,
  }) async {
    final result = await showRosterShiftDialog(context, initialShift: existing);
    if (result == null || !mounted) return;

    final notifier = ref.read(rosterManagementControllerProvider.notifier);
    final ok = existing == null
        ? await notifier.createShift(
            positionId: positionId,
            name: result.name,
            doctorsPerShift: result.doctorsPerShift,
            grantsDayOff: result.grantsDayOff,
          )
        : await notifier.updateShift(
            shiftId: existing.id,
            name: result.name,
            doctorsPerShift: result.doctorsPerShift,
            grantsDayOff: result.grantsDayOff,
          );
    if (ok && mounted) {
      final l10n = context.l10n;
      _showSuccess(existing == null ? l10n.shiftCreated : l10n.shiftUpdated);
    }
  }

  Future<void> _handleAddOrEditDoctor({
    RosterDoctor? existing,
    required List<RosterTeam> teams,
    required List<RosterPosition> positions,
  }) async {
    final result = await showRosterDoctorDialog(
      context,
      initialDoctor: existing,
      teams: teams,
      positions: positions,
    );
    if (result == null || !mounted) return;

    final notifier = ref.read(rosterManagementControllerProvider.notifier);
    final ok = existing == null
        ? await notifier.createDoctor(
            name: result.name,
            teamId: result.teamId,
            positionIds: result.positionIds,
            isTrainee: result.isTrainee,
          )
        : await notifier.updateDoctor(
            existingDoctor: existing,
            name: result.name,
            teamId: result.teamId,
            positionIds: result.positionIds,
            isTrainee: result.isTrainee,
          );
    if (ok && mounted) {
      final l10n = context.l10n;
      _showSuccess(existing == null ? l10n.doctorAdded : l10n.doctorUpdated);
    }
  }

  Future<void> _handleBulkInvitePressed() async {
    final maxUses = await showBulkInviteDialog(context);
    if (maxUses == null || !mounted) return;

    final created = await ref
        .read(rosterManagementControllerProvider.notifier)
        .createStaffInvitation(maxUses: maxUses);
    if (created != null && mounted) {
      await showGeneratedTokenDialog(context, invitation: created);
    }
  }

  Future<void> _handleInviteDoctor(RosterDoctor doctor) async {
    final created = await ref
        .read(rosterManagementControllerProvider.notifier)
        .createStaffInvitation(doctorId: doctor.id);
    if (created != null && mounted) {
      await showGeneratedTokenDialog(
        context,
        invitation: created,
        doctorName: doctor.name,
      );
    }
  }

  Future<void> _handleRevokeInvitation(String invitationId) async {
    final ok = await ref
        .read(rosterManagementControllerProvider.notifier)
        .revokeInvitation(invitationId: invitationId);
    if (ok && mounted) _showSuccess(context.l10n.invitationRevoked);
  }

  Future<void> _handleLinkUserPressed({
    required RosterDoctor doctor,
    required List<RosterDoctor> allDoctors,
  }) async {
    final userId = await showLinkDoctorUserDialog(
      context,
      doctor: doctor,
      allDoctors: allDoctors,
    );
    if (userId == null || !mounted) return;

    final ok = await ref
        .read(rosterManagementControllerProvider.notifier)
        .linkDoctorToUser(doctorId: doctor.id, userId: userId);
    if (ok && mounted) _showSuccess(context.l10n.accountLinked);
  }

  @override
  Widget build(BuildContext context) {
    ref.listen<RosterManagementState>(rosterManagementControllerProvider, (
      prev,
      next,
    ) {
      if (next.errorMessage != null &&
          next.errorMessage != prev?.errorMessage) {
        ScaffoldMessenger.of(context).showSnackBar(
          SnackBar(
            content: Text(next.errorMessage!),
            backgroundColor: Theme.of(context).colorScheme.error,
          ),
        );
      }
    });

    final l10n = context.l10n;
    final state = ref.watch(rosterManagementControllerProvider);
    final isSkeleton =
        state.isLoading &&
        state.doctors.isEmpty &&
        state.positions.isEmpty &&
        state.teams.isEmpty;
    final viewState = isSkeleton ? _skeletonState : state;
    final teamNames = {for (final t in viewState.teams) t.id: t.name};
    final posNames = {for (final p in viewState.positions) p.id: p.name};
    final activeDoctorInvites = <String, StaffInvitation>{
      for (final inv in viewState.invitations)
        if (inv.isActive && inv.doctorId != null) inv.doctorId!: inv,
    };
    final activeBulkInvites = [
      for (final inv in viewState.invitations)
        if (inv.isActive && inv.doctorId == null) inv,
    ];

    return ScrollConfiguration(
      behavior: ScrollConfiguration.of(context).copyWith(
        dragDevices: {
          PointerDeviceKind.touch,
          PointerDeviceKind.mouse,
          PointerDeviceKind.trackpad,
        },
      ),
      child: Scaffold(
        appBar: AppBar(
          title: Text(l10n.departmentRoster),
          actions: [
            IconButton(
              tooltip: l10n.refreshRosterTooltip,
              onPressed: state.isLoading
                  ? null
                  : () => ref
                        .read(rosterManagementControllerProvider.notifier)
                        .loadRoster(),
              icon: const Icon(Icons.refresh),
            ),
          ],
        ),
        body: Skeletonizer(
          enabled: state.isLoading,
          child: RefreshIndicator(
            onRefresh: () => ref
                .read(rosterManagementControllerProvider.notifier)
                .loadRoster(),
            child: ListView(
              padding: const EdgeInsets.symmetric(vertical: 16),
              children: [
                _OverviewBanner(state: viewState),
                const SizedBox(height: 20),
                _SectionHeader(
                  title: l10n.doctorsSectionTitle,
                  count: viewState.doctors.length,
                  actionLabel: l10n.addDoctor,
                  onAction: () => _handleAddOrEditDoctor(
                    teams: viewState.teams,
                    positions: viewState.positions,
                  ),
                  secondaryActionLabel: l10n.bulkInvite,
                  onSecondaryAction: _handleBulkInvitePressed,
                ),
                const SizedBox(height: 10),
                _HorizontalStrip(
                  height: 296,
                  itemCount: viewState.doctors.length,
                  emptyMessage: l10n.noDoctorsAddedEmpty,
                  itemBuilder: (context, index) {
                    final doctor = viewState.doctors[index];
                    final activeInvite = activeDoctorInvites[doctor.id];
                    return _DoctorCard(
                      doctor: doctor,
                      teamName: doctor.teamId != null
                          ? teamNames[doctor.teamId]
                          : null,
                      positionNames: [
                        for (final pid in doctor.positionIds)
                          if (posNames[pid] != null) posNames[pid]!,
                      ],
                      activeInvitation: activeInvite,
                      onInvitePressed: state.isSaving
                          ? null
                          : () => _handleInviteDoctor(doctor),
                      onRevokeInvitePressed:
                          (state.isSaving || activeInvite == null)
                          ? null
                          : () => _handleRevokeInvitation(activeInvite.id),
                      onLinkUserPressed: state.isSaving
                          ? null
                          : () => _handleLinkUserPressed(
                              doctor: doctor,
                              allDoctors: viewState.doctors,
                            ),
                      onDatesPressed: () => showDoctorDatesDialog(
                        context,
                        doctor: doctor,
                        shifts: viewState.shifts,
                        positions: viewState.positions,
                      ),
                      onEditPressed: () => _handleAddOrEditDoctor(
                        existing: doctor,
                        teams: viewState.teams,
                        positions: viewState.positions,
                      ),
                      onDeletePressed: () => _confirmDelete(
                        title: l10n.removeDoctorTitle,
                        message: l10n.removeDoctorConfirmMessage(doctor.name),
                        successText: l10n.doctorRemoved,
                        onDelete: (n) => n.deleteDoctor(doctorId: doctor.id),
                      ),
                    );
                  },
                ),
                if (activeBulkInvites.isNotEmpty) ...[
                  const SizedBox(height: 10),
                  Padding(
                    padding: const EdgeInsets.symmetric(horizontal: 20),
                    child: Wrap(
                      spacing: 8,
                      runSpacing: 6,
                      children: [
                        for (final inv in activeBulkInvites)
                          InputChip(
                            avatar: const Icon(
                              Icons.vpn_key_outlined,
                              size: 16,
                            ),
                            label: Text(
                              l10n.bulkInviteUsedLabel(
                                inv.usedCount,
                                inv.maxUses,
                              ),
                            ),
                            deleteButtonTooltipMessage:
                                l10n.revokeBulkInvitationTooltip,
                            onDeleted: state.isSaving
                                ? null
                                : () => _handleRevokeInvitation(inv.id),
                          ),
                      ],
                    ),
                  ),
                ],
                const SizedBox(height: 24),
                _SectionHeader(
                  title: l10n.positionsAndShiftsSectionTitle,
                  count: viewState.positions.length,
                  actionLabel: l10n.addPosition,
                  onAction: () => _handleAddOrEditPosition(),
                ),
                const SizedBox(height: 10),
                _HorizontalStrip(
                  height: 290,
                  itemCount: viewState.positions.length,
                  emptyMessage: l10n.noPositionsAddedEmpty,
                  itemBuilder: (context, index) {
                    final position = viewState.positions[index];
                    final posShifts = viewState.shifts
                        .where((s) => s.positionId == position.id)
                        .toList();
                    return _PositionCard(
                      position: position,
                      shifts: posShifts,
                      onEditPosition: () =>
                          _handleAddOrEditPosition(existing: position),
                      onDeletePosition: () => _confirmDelete(
                        title: l10n.deletePositionTitle,
                        message: l10n.deletePositionConfirmMessage(
                          position.name,
                        ),
                        successText: l10n.positionDeleted,
                        onDelete: (n) =>
                            n.deletePosition(positionId: position.id),
                      ),
                      onAddShift: () =>
                          _handleAddOrEditShift(positionId: position.id),
                      onEditShift: (shift) => _handleAddOrEditShift(
                        positionId: position.id,
                        existing: shift,
                      ),
                      onDeleteShift: (shift) => _confirmDelete(
                        title: l10n.deleteShiftTitle,
                        message: l10n.deleteShiftConfirmMessage(shift.name),
                        successText: l10n.shiftDeleted,
                        onDelete: (n) => n.deleteShift(shiftId: shift.id),
                      ),
                    );
                  },
                ),
                const SizedBox(height: 24),
                _SectionHeader(
                  title: l10n.teamsSectionTitle,
                  count: viewState.teams.length,
                  actionLabel: l10n.addTeam,
                  onAction: () => _handleAddOrEditTeam(),
                ),
                const SizedBox(height: 10),
                _HorizontalStrip(
                  height: 156,
                  itemCount: viewState.teams.length,
                  emptyMessage: l10n.noTeamsAddedEmpty,
                  itemBuilder: (context, index) {
                    final team = viewState.teams[index];
                    final count = viewState.doctors
                        .where((d) => d.teamId == team.id)
                        .length;
                    return _TeamCard(
                      team: team,
                      doctorCount: count,
                      onDoctorsPressed: () => _handleTeamDoctors(team),
                      onRenamePressed: () =>
                          _handleAddOrEditTeam(existing: team),
                      onDeletePressed: () => _confirmDelete(
                        title: l10n.deleteTeamTitle,
                        message: l10n.deleteTeamConfirmMessage(team.name),
                        successText: l10n.teamDeleted,
                        onDelete: (n) => n.deleteTeam(teamId: team.id),
                      ),
                    );
                  },
                ),
                const SizedBox(height: 24),
              ],
            ),
          ),
        ),
      ),
    );
  }
}

class _OverviewBanner extends StatelessWidget {
  const _OverviewBanner({required this.state});
  final RosterManagementState state;

  @override
  Widget build(BuildContext context) {
    final scheme = Theme.of(context).colorScheme;
    final l10n = context.l10n;
    return Padding(
      padding: const EdgeInsets.symmetric(horizontal: 20),
      child: Container(
        padding: const EdgeInsets.all(16),
        decoration: BoxDecoration(
          color: scheme.surfaceContainerLow,
          borderRadius: BorderRadius.circular(16),
          border: Border.all(color: scheme.outlineVariant),
        ),
        child: Wrap(
          spacing: 12,
          runSpacing: 8,
          crossAxisAlignment: WrapCrossAlignment.center,
          children: [
            _MetricPill(
              icon: Icons.medical_services_outlined,
              label: l10n.doctorsCountLabel(state.doctors.length),
            ),
            _MetricPill(
              icon: Icons.work_outline,
              label: l10n.positionsCountLabel(state.positions.length),
            ),
            _MetricPill(
              icon: Icons.schedule_outlined,
              label: l10n.shiftsCountLabel(state.shifts.length),
            ),
            _MetricPill(
              icon: Icons.groups_outlined,
              label: l10n.teamsCountLabel(state.teams.length),
            ),
          ],
        ),
      ),
    );
  }
}

class _MetricPill extends StatelessWidget {
  const _MetricPill({required this.icon, required this.label});
  final IconData icon;
  final String label;

  @override
  Widget build(BuildContext context) {
    final scheme = Theme.of(context).colorScheme;
    return Container(
      padding: const EdgeInsets.symmetric(horizontal: 10, vertical: 6),
      decoration: BoxDecoration(
        color: scheme.surface,
        borderRadius: BorderRadius.circular(20),
        border: Border.all(color: scheme.outlineVariant),
      ),
      child: Row(
        mainAxisSize: MainAxisSize.min,
        children: [
          Icon(icon, size: 16, color: scheme.primary),
          const SizedBox(width: 6),
          Text(label, style: Theme.of(context).textTheme.labelMedium),
        ],
      ),
    );
  }
}

class _SectionHeader extends StatelessWidget {
  const _SectionHeader({
    required this.title,
    required this.count,
    required this.actionLabel,
    required this.onAction,
    this.secondaryActionLabel,
    this.onSecondaryAction,
  });

  final String title;
  final int count;
  final String actionLabel;
  final VoidCallback onAction;
  final String? secondaryActionLabel;
  final VoidCallback? onSecondaryAction;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    return Padding(
      padding: const EdgeInsets.symmetric(horizontal: 20),
      child: Wrap(
        alignment: WrapAlignment.spaceBetween,
        crossAxisAlignment: WrapCrossAlignment.center,
        spacing: 8,
        runSpacing: 8,
        children: [
          Row(
            mainAxisSize: MainAxisSize.min,
            children: [
              Text(
                title,
                style: theme.textTheme.titleMedium?.copyWith(
                  fontWeight: FontWeight.w700,
                ),
              ),
              const SizedBox(width: 8),
              Container(
                padding: const EdgeInsets.symmetric(horizontal: 8, vertical: 2),
                decoration: BoxDecoration(
                  color: theme.colorScheme.secondaryContainer,
                  borderRadius: BorderRadius.circular(12),
                ),
                child: Text(
                  '$count',
                  style: theme.textTheme.labelSmall?.copyWith(
                    color: theme.colorScheme.onSecondaryContainer,
                    fontWeight: FontWeight.w700,
                  ),
                ),
              ),
            ],
          ),
          Wrap(
            spacing: 8,
            runSpacing: 8,
            children: [
              if (secondaryActionLabel != null && onSecondaryAction != null)
                OutlinedButton.icon(
                  onPressed: onSecondaryAction,
                  icon: const Icon(Icons.group_add_outlined, size: 18),
                  label: Text(secondaryActionLabel!),
                ),
              FilledButton.icon(
                onPressed: onAction,
                icon: const Icon(Icons.add, size: 18),
                label: Text(actionLabel),
              ),
            ],
          ),
        ],
      ),
    );
  }
}

class _HorizontalStrip extends StatelessWidget {
  const _HorizontalStrip({
    required this.height,
    required this.itemCount,
    required this.emptyMessage,
    required this.itemBuilder,
  });

  final double height;
  final int itemCount;
  final String emptyMessage;
  final IndexedWidgetBuilder itemBuilder;

  @override
  Widget build(BuildContext context) {
    if (itemCount == 0) {
      return Padding(
        padding: const EdgeInsets.symmetric(horizontal: 20),
        child: Card(
          elevation: 0,
          shape: RoundedRectangleBorder(
            borderRadius: BorderRadius.circular(16),
            side: BorderSide(
              color: Theme.of(context).colorScheme.outlineVariant,
            ),
          ),
          child: Padding(
            padding: const EdgeInsets.all(20),
            child: Text(
              emptyMessage,
              style: Theme.of(context).textTheme.bodyMedium?.copyWith(
                color: Theme.of(context).colorScheme.onSurfaceVariant,
              ),
            ),
          ),
        ),
      );
    }

    return SizedBox(
      height: height,
      child: ListView.separated(
        scrollDirection: Axis.horizontal,
        padding: const EdgeInsets.symmetric(horizontal: 20),
        itemCount: itemCount,
        separatorBuilder: (_, _) => const SizedBox(width: 12),
        itemBuilder: itemBuilder,
      ),
    );
  }
}

class _DoctorCard extends StatelessWidget {
  const _DoctorCard({
    required this.doctor,
    required this.teamName,
    required this.positionNames,
    this.activeInvitation,
    this.onInvitePressed,
    this.onRevokeInvitePressed,
    this.onLinkUserPressed,
    required this.onDatesPressed,
    required this.onEditPressed,
    required this.onDeletePressed,
  });

  final RosterDoctor doctor;
  final String? teamName;
  final List<String> positionNames;
  final StaffInvitation? activeInvitation;
  final VoidCallback? onInvitePressed;
  final VoidCallback? onRevokeInvitePressed;
  final VoidCallback? onLinkUserPressed;
  final VoidCallback onDatesPressed;
  final VoidCallback onEditPressed;
  final VoidCallback onDeletePressed;

  Widget _buildAccountRow(BuildContext context) {
    final theme = Theme.of(context);
    final scheme = theme.colorScheme;
    final l10n = context.l10n;

    if (doctor.linkedUserId != null) {
      return Row(
        children: [
          _StatusPill(
            label: l10n.activeAccount,
            backgroundColor: Colors.green.shade50,
            textColor: Colors.green.shade800,
          ),
          if (doctor.linkedUserEmail != null) ...[
            const SizedBox(width: 6),
            Expanded(
              child: Text(
                doctor.linkedUserEmail!,
                maxLines: 1,
                overflow: TextOverflow.ellipsis,
                style: theme.textTheme.labelSmall?.copyWith(
                  color: scheme.onSurfaceVariant,
                ),
              ),
            ),
          ],
        ],
      );
    }

    if (activeInvitation != null) {
      return Wrap(
        spacing: 4,
        runSpacing: 2,
        crossAxisAlignment: WrapCrossAlignment.center,
        children: [
          _StatusPill(
            label: l10n.invitePending,
            backgroundColor: Colors.amber.shade50,
            textColor: Colors.amber.shade900,
          ),
          TextButton(
            style: TextButton.styleFrom(
              visualDensity: VisualDensity.compact,
              padding: const EdgeInsets.symmetric(horizontal: 6),
            ),
            onPressed: onRevokeInvitePressed,
            child: Text(l10n.revoke),
          ),
        ],
      );
    }

    return Wrap(
      spacing: 4,
      runSpacing: 2,
      crossAxisAlignment: WrapCrossAlignment.center,
      children: [
        _StatusPill(
          label: l10n.noAccount,
          backgroundColor: scheme.surfaceContainerHighest,
          textColor: scheme.onSurfaceVariant,
        ),
        TextButton(
          style: TextButton.styleFrom(
            visualDensity: VisualDensity.compact,
            padding: const EdgeInsets.symmetric(horizontal: 6),
          ),
          onPressed: onInvitePressed,
          child: Text(l10n.invite),
        ),
        TextButton(
          style: TextButton.styleFrom(
            visualDensity: VisualDensity.compact,
            padding: const EdgeInsets.symmetric(horizontal: 6),
          ),
          onPressed: onLinkUserPressed,
          child: Text(l10n.linkUser),
        ),
      ],
    );
  }

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final scheme = theme.colorScheme;
    final l10n = context.l10n;
    final initial = doctor.name.isNotEmpty
        ? doctor.name.characters.first.toUpperCase()
        : '?';

    return SizedBox(
      width: 328,
      child: Card(
        elevation: 0,
        shape: RoundedRectangleBorder(
          borderRadius: BorderRadius.circular(16),
          side: BorderSide(color: scheme.outlineVariant),
        ),
        child: Padding(
          padding: const EdgeInsets.all(14),
          child: Column(
            crossAxisAlignment: CrossAxisAlignment.start,
            children: [
              Row(
                children: [
                  CircleAvatar(
                    radius: 18,
                    backgroundColor: scheme.primaryContainer,
                    child: Text(
                      initial,
                      style: TextStyle(
                        color: scheme.onPrimaryContainer,
                        fontWeight: FontWeight.w700,
                      ),
                    ),
                  ),
                  const SizedBox(width: 10),
                  Expanded(
                    child: Column(
                      crossAxisAlignment: CrossAxisAlignment.start,
                      children: [
                        Text(
                          doctor.name,
                          maxLines: 1,
                          overflow: TextOverflow.ellipsis,
                          style: theme.textTheme.titleSmall?.copyWith(
                            fontWeight: FontWeight.w700,
                          ),
                        ),
                        const SizedBox(height: 2),
                        Wrap(
                          spacing: 6,
                          runSpacing: 4,
                          children: [
                            Container(
                              padding: const EdgeInsets.symmetric(
                                horizontal: 8,
                                vertical: 2,
                              ),
                              decoration: BoxDecoration(
                                color: teamName != null
                                    ? scheme.secondaryContainer
                                    : scheme.surfaceContainerHighest,
                                borderRadius: BorderRadius.circular(8),
                              ),
                              child: Text(
                                teamName ?? l10n.noTeam,
                                style: theme.textTheme.labelSmall?.copyWith(
                                  color: teamName != null
                                      ? scheme.onSecondaryContainer
                                      : scheme.onSurfaceVariant,
                                ),
                              ),
                            ),

                            if (doctor.isTrainee)
                              Container(
                                padding: const EdgeInsets.symmetric(
                                  horizontal: 8,
                                  vertical: 2,
                                ),
                                decoration: BoxDecoration(
                                  color: scheme.tertiaryContainer,
                                  borderRadius: BorderRadius.circular(8),
                                ),
                                child: Text(
                                  l10n.trainee,
                                  maxLines: 1,
                                  softWrap: false,
                                  style: theme.textTheme.labelSmall?.copyWith(
                                    color: scheme.onTertiaryContainer,
                                  ),
                                ),
                              ),
                          ],
                        ),
                      ],
                    ),
                  ),
                ],
              ),
              const SizedBox(height: 12),
              Expanded(
                child: positionNames.isEmpty
                    ? Text(
                        l10n.noPositionsAssigned,
                        style: theme.textTheme.bodySmall?.copyWith(
                          color: scheme.onSurfaceVariant,
                        ),
                      )
                    : SingleChildScrollView(
                        child: Wrap(
                          spacing: 6,
                          runSpacing: 6,
                          children: [
                            for (final posName in positionNames)
                              Container(
                                padding: const EdgeInsets.symmetric(
                                  horizontal: 8,
                                  vertical: 4,
                                ),
                                decoration: BoxDecoration(
                                  color: scheme.surfaceContainerHighest,
                                  borderRadius: BorderRadius.circular(8),
                                ),
                                child: Text(
                                  posName,
                                  style: theme.textTheme.labelSmall,
                                ),
                              ),
                          ],
                        ),
                      ),
              ),
              const SizedBox(height: 8),
              _buildAccountRow(context),
              const SizedBox(height: 4),
              Row(
                children: [
                  Expanded(
                    child: Align(
                      alignment: Alignment.centerLeft,
                      child: OutlinedButton.icon(
                        style: OutlinedButton.styleFrom(
                          padding: const EdgeInsets.symmetric(horizontal: 12),
                        ),
                        onPressed: onDatesPressed,
                        icon: const Icon(Icons.event_note_outlined, size: 16),
                        label: Text(
                          l10n.datesButton,
                          overflow: TextOverflow.ellipsis,
                        ),
                      ),
                    ),
                  ),
                  const SizedBox(width: 4),
                  IconButton(
                    visualDensity: VisualDensity.compact,
                    tooltip: l10n.editNameTooltip(doctor.name),
                    icon: const Icon(Icons.edit_outlined),
                    onPressed: onEditPressed,
                  ),
                  IconButton(
                    visualDensity: VisualDensity.compact,
                    tooltip: l10n.deleteNameTooltip(doctor.name),
                    icon: Icon(Icons.delete_outline, color: scheme.error),
                    onPressed: onDeletePressed,
                  ),
                ],
              ),
            ],
          ),
        ),
      ),
    );
  }
}

class _StatusPill extends StatelessWidget {
  const _StatusPill({
    required this.label,
    required this.backgroundColor,
    required this.textColor,
  });

  final String label;
  final Color backgroundColor;
  final Color textColor;

  @override
  Widget build(BuildContext context) {
    return Container(
      padding: const EdgeInsets.symmetric(horizontal: 8, vertical: 3),
      decoration: BoxDecoration(
        color: backgroundColor,
        borderRadius: BorderRadius.circular(8),
      ),
      child: Text(
        label,
        style: Theme.of(context).textTheme.labelSmall?.copyWith(
          color: textColor,
          fontWeight: FontWeight.w600,
        ),
      ),
    );
  }
}

class _PositionCard extends StatelessWidget {
  const _PositionCard({
    required this.position,
    required this.shifts,
    required this.onEditPosition,
    required this.onDeletePosition,
    required this.onAddShift,
    required this.onEditShift,
    required this.onDeleteShift,
  });

  final RosterPosition position;
  final List<RosterShift> shifts;
  final VoidCallback onEditPosition;
  final VoidCallback onDeletePosition;
  final VoidCallback onAddShift;
  final ValueChanged<RosterShift> onEditShift;
  final ValueChanged<RosterShift> onDeleteShift;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final scheme = theme.colorScheme;
    final l10n = context.l10n;
    final weekdays = localizedWeekdayLabels(l10n);

    return SizedBox(
      width: 328,
      child: Card(
        elevation: 0,
        shape: RoundedRectangleBorder(
          borderRadius: BorderRadius.circular(16),
          side: BorderSide(color: scheme.outlineVariant),
        ),
        child: Padding(
          padding: const EdgeInsets.all(14),
          child: Column(
            crossAxisAlignment: CrossAxisAlignment.start,
            children: [
              Row(
                children: [
                  Expanded(
                    child: Text(
                      position.name,
                      maxLines: 1,
                      overflow: TextOverflow.ellipsis,
                      style: theme.textTheme.titleSmall?.copyWith(
                        fontWeight: FontWeight.w700,
                      ),
                    ),
                  ),
                  IconButton(
                    tooltip: l10n.editNameTooltip(position.name),
                    icon: const Icon(Icons.edit_outlined, size: 20),
                    onPressed: onEditPosition,
                  ),
                  IconButton(
                    tooltip: l10n.deleteNameTooltip(position.name),
                    icon: Icon(
                      Icons.delete_outline,
                      size: 20,
                      color: scheme.error,
                    ),
                    onPressed: onDeletePosition,
                  ),
                ],
              ),
              Wrap(
                spacing: 4,
                runSpacing: 4,
                children: [
                  for (final day in position.dutyDays)
                    if (day >= 0 && day < weekdays.length)
                      Container(
                        padding: const EdgeInsets.symmetric(
                          horizontal: 7,
                          vertical: 2,
                        ),
                        decoration: BoxDecoration(
                          color: scheme.primaryContainer,
                          borderRadius: BorderRadius.circular(6),
                        ),
                        child: Text(
                          weekdays[day],
                          style: theme.textTheme.labelSmall?.copyWith(
                            color: scheme.onPrimaryContainer,
                            fontWeight: FontWeight.w600,
                          ),
                        ),
                      ),
                ],
              ),
              const SizedBox(height: 10),
              Expanded(
                child: shifts.isEmpty
                    ? Center(
                        child: Text(
                          l10n.noShiftsConfigured,
                          style: theme.textTheme.bodySmall?.copyWith(
                            color: scheme.onSurfaceVariant,
                          ),
                        ),
                      )
                    : ListView.separated(
                        itemCount: shifts.length,
                        separatorBuilder: (_, _) => const SizedBox(height: 6),
                        itemBuilder: (context, index) {
                          final shift = shifts[index];
                          return Container(
                            padding: const EdgeInsets.symmetric(
                              horizontal: 10,
                              vertical: 6,
                            ),
                            decoration: BoxDecoration(
                              color: scheme.surfaceContainerLow,
                              borderRadius: BorderRadius.circular(10),
                            ),
                            child: Row(
                              children: [
                                Expanded(
                                  child: Column(
                                    crossAxisAlignment:
                                        CrossAxisAlignment.start,
                                    children: [
                                      Text(
                                        shift.name,
                                        style: theme.textTheme.bodyMedium
                                            ?.copyWith(
                                              fontWeight: FontWeight.w600,
                                            ),
                                      ),
                                      Text(
                                        '${l10n.shiftDoctorsLabel(shift.doctorsPerShift)}${shift.grantsDayOff ? l10n.dayOffSuffix : ''}',
                                        style: theme.textTheme.labelSmall
                                            ?.copyWith(
                                              color: scheme.onSurfaceVariant,
                                            ),
                                      ),
                                    ],
                                  ),
                                ),
                                IconButton(
                                  tooltip: l10n.editNameTooltip(shift.name),
                                  icon: const Icon(
                                    Icons.edit_outlined,
                                    size: 18,
                                  ),
                                  onPressed: () => onEditShift(shift),
                                ),
                                IconButton(
                                  tooltip: l10n.deleteNameTooltip(shift.name),
                                  icon: Icon(
                                    Icons.delete_outline,
                                    size: 18,
                                    color: scheme.error,
                                  ),
                                  onPressed: () => onDeleteShift(shift),
                                ),
                              ],
                            ),
                          );
                        },
                      ),
              ),
              const SizedBox(height: 8),
              SizedBox(
                width: double.infinity,
                child: OutlinedButton.icon(
                  onPressed: onAddShift,
                  icon: const Icon(Icons.add, size: 18),
                  label: Text(l10n.addShift),
                ),
              ),
            ],
          ),
        ),
      ),
    );
  }
}

class _TeamCard extends StatelessWidget {
  const _TeamCard({
    required this.team,
    required this.doctorCount,
    required this.onDoctorsPressed,
    required this.onRenamePressed,
    required this.onDeletePressed,
  });

  final RosterTeam team;
  final int doctorCount;
  final VoidCallback onDoctorsPressed;
  final VoidCallback onRenamePressed;
  final VoidCallback onDeletePressed;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final scheme = theme.colorScheme;
    final l10n = context.l10n;
    final countLabel = l10n.teamDoctorsCount(doctorCount);

    return SizedBox(
      width: 304,
      child: Card(
        elevation: 0,
        shape: RoundedRectangleBorder(
          borderRadius: BorderRadius.circular(16),
          side: BorderSide(color: scheme.outlineVariant),
        ),
        child: Padding(
          padding: const EdgeInsets.all(14),
          child: Column(
            crossAxisAlignment: CrossAxisAlignment.start,
            children: [
              Row(
                children: [
                  Container(
                    padding: const EdgeInsets.all(8),
                    decoration: BoxDecoration(
                      color: scheme.primaryContainer,
                      borderRadius: BorderRadius.circular(10),
                    ),
                    child: Icon(
                      Icons.groups_outlined,
                      size: 20,
                      color: scheme.onPrimaryContainer,
                    ),
                  ),
                  const SizedBox(width: 10),
                  Expanded(
                    child: Text(
                      team.name,
                      maxLines: 1,
                      overflow: TextOverflow.ellipsis,
                      style: theme.textTheme.titleSmall?.copyWith(
                        fontWeight: FontWeight.w700,
                      ),
                    ),
                  ),
                ],
              ),
              const SizedBox(height: 10),
              Text(
                countLabel,
                style: theme.textTheme.bodySmall?.copyWith(
                  color: scheme.onSurfaceVariant,
                ),
              ),
              const Spacer(),
              Row(
                children: [
                  OutlinedButton.icon(
                    onPressed: onDoctorsPressed,
                    icon: const Icon(Icons.people_outline, size: 16),
                    label: Text(l10n.doctorsSectionTitle),
                  ),
                  const Spacer(),
                  IconButton(
                    tooltip: l10n.renameNameTooltip(team.name),
                    icon: const Icon(Icons.edit_outlined),
                    onPressed: onRenamePressed,
                  ),
                  IconButton(
                    tooltip: l10n.deleteNameTooltip(team.name),
                    icon: Icon(Icons.delete_outline, color: scheme.error),
                    onPressed: onDeletePressed,
                  ),
                ],
              ),
            ],
          ),
        ),
      ),
    );
  }
}
