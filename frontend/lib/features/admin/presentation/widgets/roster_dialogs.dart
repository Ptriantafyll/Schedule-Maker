import 'package:flutter/material.dart';
import 'package:flutter/services.dart';
import 'package:frontend/features/admin/domain/models/staff_invitation.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:frontend/features/admin/domain/models/roster_doctor.dart';
import 'package:frontend/features/admin/domain/models/roster_position.dart';
import 'package:frontend/features/admin/domain/models/roster_shift.dart';
import 'package:frontend/features/admin/domain/models/roster_team.dart';
import 'package:frontend/features/admin/presentation/controllers/roster_management_controller.dart';
import 'package:frontend/l10n/l10n.dart';
import 'package:intl/intl.dart';

const List<String> kWeekdayLabels = [
  'Mon',
  'Tue',
  'Wed',
  'Thu',
  'Fri',
  'Sat',
  'Sun',
];

class _SelectableTile extends StatelessWidget {
  const _SelectableTile({
    required this.label,
    required this.selected,
    required this.onTap,
  });

  final String label;
  final bool selected;
  final VoidCallback onTap;

  @override
  Widget build(BuildContext context) {
    final scheme = Theme.of(context).colorScheme;
    return Material(
      color: selected ? scheme.primaryContainer : Colors.transparent,
      borderRadius: BorderRadius.circular(10),
      child: InkWell(
        borderRadius: BorderRadius.circular(10),
        onTap: onTap,
        child: DecoratedBox(
          decoration: BoxDecoration(
            borderRadius: BorderRadius.circular(10),
            border: Border.all(
              color: selected ? scheme.primary : scheme.outlineVariant,
            ),
          ),
          child: Center(
            child: Text(
              label,
              style: Theme.of(context).textTheme.labelLarge?.copyWith(
                color: selected ? scheme.onPrimaryContainer : scheme.onSurface,
                fontWeight: selected ? FontWeight.w700 : FontWeight.w500,
              ),
            ),
          ),
        ),
      ),
    );
  }
}

class _RosterFormDialog extends StatefulWidget {
  const _RosterFormDialog({
    required this.title,
    required this.formKey,
    required this.child,
    required this.onCancel,
    required this.onSave,
  });

  final String title;
  final GlobalKey<FormState> formKey;
  final Widget child;
  final VoidCallback onCancel;
  final VoidCallback onSave;

  @override
  State<_RosterFormDialog> createState() => _RosterFormDialogState();
}

class _RosterFormDialogState extends State<_RosterFormDialog> {
  final _scrollController = ScrollController();

  @override
  void dispose() {
    _scrollController.dispose();
    super.dispose();
  }

  @override
  Widget build(BuildContext context) {
    final l10n = context.l10n;
    return AlertDialog(
      insetPadding: const EdgeInsets.symmetric(horizontal: 16, vertical: 12),
      title: Text(widget.title),
      content: Form(
        key: widget.formKey,
        child: Scrollbar(
          controller: _scrollController,
          thumbVisibility: true,
          child: SingleChildScrollView(
            controller: _scrollController,
            padding: const EdgeInsets.only(top: 6, right: 8),
            child: widget.child,
          ),
        ),
      ),
      actions: [
        TextButton(onPressed: widget.onCancel, child: Text(l10n.cancel)),
        FilledButton(onPressed: widget.onSave, child: Text(l10n.save)),
      ],
    );
  }
}

class TeamFormResult {
  const TeamFormResult({required this.name, this.doctorIds = const []});
  final String name;
  final List<String> doctorIds;
}

class PositionFormResult {
  const PositionFormResult({
    required this.name,
    required this.dutyDays,
    this.eligibleDoctorIds = const [],
  });
  final String name;
  final List<int> dutyDays;
  final List<String> eligibleDoctorIds;
}

class ShiftFormResult {
  const ShiftFormResult({
    required this.name,
    required this.doctorsPerShift,
    required this.grantsDayOff,
  });
  final String name;
  final int doctorsPerShift;
  final bool grantsDayOff;
}

class DoctorFormResult {
  const DoctorFormResult({
    required this.name,
    required this.teamId,
    required this.positionIds,
    this.isTrainee = false,
  });
  final String name;
  final String? teamId;
  final List<String> positionIds;
  final bool isTrainee;
}

Future<bool> showRosterConfirmDeleteDialog(
  BuildContext context, {
  required String title,
  required String message,
}) async {
  final scheme = Theme.of(context).colorScheme;
  final result = await showDialog<bool>(
    context: context,
    builder: (dialogContext) {
      final dialogL10n = dialogContext.l10n;
      return AlertDialog(
        title: Text(title),
        content: Text(message),
        actions: [
          TextButton(
            onPressed: () => Navigator.of(dialogContext).pop(false),
            child: Text(dialogL10n.cancel),
          ),
          FilledButton(
            style: FilledButton.styleFrom(
              backgroundColor: scheme.error,
              foregroundColor: scheme.onError,
            ),
            onPressed: () => Navigator.of(dialogContext).pop(true),
            child: Text(dialogL10n.delete),
          ),
        ],
      );
    },
  );
  return result ?? false;
}

Future<TeamFormResult?> showRosterTeamDialog(
  BuildContext context, {
  RosterTeam? initialTeam,
  List<RosterDoctor> doctors = const [],
  List<RosterTeam> teams = const [],
}) {
  final formKey = GlobalKey<FormState>();
  final controller = TextEditingController(text: initialTeam?.name ?? '');
  final selectedDoctorIds = <String>{};

  return showDialog<TeamFormResult>(
    context: context,
    builder: (dialogContext) => StatefulBuilder(
      builder: (context, setState) {
        final l10n = context.l10n;
        return _RosterFormDialog(
          title: initialTeam == null ? l10n.addTeam : l10n.renameTeam,
          formKey: formKey,
          onCancel: () => Navigator.of(dialogContext).pop(),
          onSave: () {
            if (formKey.currentState!.validate()) {
              Navigator.of(dialogContext).pop(
                TeamFormResult(
                  name: controller.text.trim(),
                  doctorIds: selectedDoctorIds.toList(),
                ),
              );
            }
          },
          child: Column(
            mainAxisSize: MainAxisSize.min,
            crossAxisAlignment: CrossAxisAlignment.start,
            children: [
              TextFormField(
                controller: controller,
                decoration: InputDecoration(
                  labelText: l10n.teamNameLabel,
                  hintText: l10n.teamNameHint,
                  border: const OutlineInputBorder(),
                ),
                validator: (value) => (value == null || value.trim().isEmpty)
                    ? l10n.fieldRequired
                    : null,
              ),
              if (initialTeam == null) ...[
                const SizedBox(height: 16),
                OutlinedButton.icon(
                  onPressed: () async {
                    final updated = await showRosterDoctorsChecklistDialog(
                      context,
                      title: l10n.teamDoctorsTitle,
                      doctors: doctors,
                      teams: teams,
                      initialSelectedIds: selectedDoctorIds,
                    );
                    if (updated != null && context.mounted) {
                      setState(() {
                        selectedDoctorIds
                          ..clear()
                          ..addAll(updated);
                      });
                    }
                  },
                  icon: const Icon(Icons.people_outline, size: 18),
                  label: Text(l10n.editTeamDoctors),
                ),
              ],
            ],
          ),
        );
      },
    ),
  );
}

Future<PositionFormResult?> showRosterPositionDialog(
  BuildContext context, {
  RosterPosition? initialPosition,
  List<RosterDoctor> doctors = const [],
  List<RosterTeam> teams = const [],
  Future<bool> Function(String doctorId, bool isEligible)? onToggleDoctor,
}) {
  final formKey = GlobalKey<FormState>();
  final nameController = TextEditingController(
    text: initialPosition?.name ?? '',
  );
  final selectedDays = <int>{
    ...(initialPosition?.dutyDays ?? const <int>[]).where(
      (d) => d >= 0 && d < kWeekdayLabels.length,
    ),
  };
  final selectedDoctorIds = <String>{
    if (initialPosition != null)
      for (final doc in doctors)
        if (doc.positionIds.contains(initialPosition.id)) doc.id,
  };
  var showDaysError = false;

  return showDialog<PositionFormResult>(
    context: context,
    builder: (dialogContext) => StatefulBuilder(
      builder: (context, setState) {
        final scheme = Theme.of(context).colorScheme;
        final l10n = context.l10n;
        final weekdays = localizedWeekdayLabels(l10n);
        return _RosterFormDialog(
          title: initialPosition == null ? l10n.addPosition : l10n.editPosition,
          formKey: formKey,
          onCancel: () => Navigator.of(dialogContext).pop(),
          onSave: () {
            final validName = formKey.currentState!.validate();
            if (selectedDays.isEmpty) {
              setState(() => showDaysError = true);
              return;
            }
            if (validName) {
              final sorted = selectedDays.toList()..sort();
              Navigator.of(dialogContext).pop(
                PositionFormResult(
                  name: nameController.text.trim(),
                  dutyDays: sorted,
                  eligibleDoctorIds: selectedDoctorIds.toList(),
                ),
              );
            }
          },
          child: Column(
            mainAxisSize: MainAxisSize.min,
            crossAxisAlignment: CrossAxisAlignment.start,
            children: [
              TextFormField(
                controller: nameController,
                decoration: InputDecoration(
                  labelText: l10n.positionNameLabel,
                  hintText: l10n.positionNameHint,
                  border: const OutlineInputBorder(),
                ),
                validator: (v) =>
                    (v == null || v.trim().isEmpty) ? l10n.fieldRequired : null,
              ),
              const SizedBox(height: 16),
              Text(
                l10n.activeDutyDays,
                style: Theme.of(context).textTheme.labelLarge,
              ),
              const SizedBox(height: 8),
              for (var row = 0; row < 2; row++) ...[
                if (row > 0) const SizedBox(height: 6),
                Row(
                  children: [
                    for (var col = 0; col < 4; col++) ...[
                      if (col > 0) const SizedBox(width: 6),
                      Expanded(
                        child: (row * 4 + col) < weekdays.length
                            ? SizedBox(
                                height: 38,
                                child: _SelectableTile(
                                  label: weekdays[row * 4 + col],
                                  selected: selectedDays.contains(
                                    row * 4 + col,
                                  ),
                                  onTap: () {
                                    final day = row * 4 + col;
                                    setState(() {
                                      if (selectedDays.contains(day)) {
                                        selectedDays.remove(day);
                                      } else {
                                        selectedDays.add(day);
                                      }
                                      showDaysError = false;
                                    });
                                  },
                                ),
                              )
                            : const SizedBox(height: 38),
                      ),
                    ],
                  ],
                ),
              ],
              if (showDaysError) ...[
                const SizedBox(height: 8),
                Text(
                  l10n.selectAtLeastOneDutyDay,
                  style: TextStyle(color: scheme.error, fontSize: 12),
                ),
              ],
              const SizedBox(height: 16),
              OutlinedButton.icon(
                onPressed: () async {
                  final updated = await showRosterDoctorsChecklistDialog(
                    context,
                    title: l10n.eligibleDoctorsTitle,
                    doctors: doctors,
                    teams: teams,
                    initialSelectedIds: selectedDoctorIds,
                    onToggleDoctor: onToggleDoctor,
                  );
                  if (updated != null && context.mounted) {
                    setState(() {
                      selectedDoctorIds
                        ..clear()
                        ..addAll(updated);
                    });
                  }
                },
                icon: const Icon(Icons.people_outline, size: 18),
                label: Text(l10n.editEligibleDoctors),
              ),
            ],
          ),
        );
      },
    ),
  );
}

Future<List<String>?> showRosterDoctorsChecklistDialog(
  BuildContext context, {
  required String title,
  required List<RosterDoctor> doctors,
  required List<RosterTeam> teams,
  required Set<String> initialSelectedIds,
  Future<bool> Function(String doctorId, bool selected)? onToggleDoctor,
}) => showDialog<List<String>>(
  context: context,
  builder: (_) => _EligibleDoctorsDialog(
    title: title,
    doctors: doctors,
    teams: teams,
    initialSelectedIds: initialSelectedIds,
    onToggleDoctor: onToggleDoctor,
  ),
);

class _EligibleDoctorsDialog extends StatefulWidget {
  const _EligibleDoctorsDialog({
    required this.title,
    required this.doctors,
    required this.teams,
    required this.initialSelectedIds,
    this.onToggleDoctor,
  });

  final String title;
  final List<RosterDoctor> doctors;
  final List<RosterTeam> teams;
  final Set<String> initialSelectedIds;
  final Future<bool> Function(String doctorId, bool isEligible)? onToggleDoctor;

  @override
  State<_EligibleDoctorsDialog> createState() => _EligibleDoctorsDialogState();
}

class _EligibleDoctorsDialogState extends State<_EligibleDoctorsDialog> {
  final _scrollController = ScrollController();
  late final Set<String> _selectedIds = {...widget.initialSelectedIds};
  final _pendingIds = <String>{};

  @override
  void dispose() {
    _scrollController.dispose();
    super.dispose();
  }

  Future<void> _toggleDoctor(RosterDoctor doc, bool selected) async {
    final onToggle = widget.onToggleDoctor;
    if (onToggle == null) {
      setState(() {
        if (selected) {
          _selectedIds.add(doc.id);
        } else {
          _selectedIds.remove(doc.id);
        }
      });
      return;
    }

    setState(() => _pendingIds.add(doc.id));
    try {
      final ok = await onToggle(doc.id, selected);
      if (ok && mounted) {
        setState(() {
          if (selected) {
            _selectedIds.add(doc.id);
          } else {
            _selectedIds.remove(doc.id);
          }
        });
      }
    } finally {
      if (mounted) {
        setState(() => _pendingIds.remove(doc.id));
      }
    }
  }

  @override
  Widget build(BuildContext context) {
    final l10n = context.l10n;
    final teamNames = {for (final team in widget.teams) team.id: team.name};
    return AlertDialog(
      title: Text(widget.title),
      content: SizedBox(
        width: 400,
        child: widget.doctors.isEmpty
            ? Text(l10n.noDoctorsInRosterYet)
            : ConstrainedBox(
                constraints: const BoxConstraints(maxHeight: 320),
                child: Scrollbar(
                  controller: _scrollController,
                  thumbVisibility: true,
                  child: ListView.builder(
                    controller: _scrollController,
                    shrinkWrap: true,
                    itemCount: widget.doctors.length,
                    itemBuilder: (context, index) {
                      final doc = widget.doctors[index];
                      final teamName = doc.teamId == null
                          ? null
                          : teamNames[doc.teamId!];
                      return CheckboxListTile(
                        value: _selectedIds.contains(doc.id),
                        title: Text(doc.name),
                        subtitle: teamName != null ? Text(teamName) : null,
                        controlAffinity: ListTileControlAffinity.leading,
                        onChanged: _pendingIds.contains(doc.id)
                            ? null
                            : (checked) => _toggleDoctor(doc, checked ?? false),
                      );
                    },
                  ),
                ),
              ),
      ),
      actions: [
        FilledButton(
          onPressed: () => Navigator.of(context).pop(_selectedIds.toList()),
          child: Text(l10n.done),
        ),
      ],
    );
  }
}

Future<ShiftFormResult?> showRosterShiftDialog(
  BuildContext context, {
  RosterShift? initialShift,
}) {
  final formKey = GlobalKey<FormState>();
  final nameController = TextEditingController(text: initialShift?.name ?? '');
  final doctorsController = TextEditingController(
    text: (initialShift?.doctorsPerShift ?? 1).toString(),
  );
  var grantsDayOff = initialShift?.grantsDayOff ?? false;

  return showDialog<ShiftFormResult>(
    context: context,
    builder: (dialogContext) => StatefulBuilder(
      builder: (context, setState) {
        final l10n = context.l10n;
        return _RosterFormDialog(
          title: initialShift == null ? l10n.addShift : l10n.editShift,
          formKey: formKey,
          onCancel: () => Navigator.of(dialogContext).pop(),
          onSave: () {
            if (formKey.currentState!.validate()) {
              Navigator.of(dialogContext).pop(
                ShiftFormResult(
                  name: nameController.text.trim(),
                  doctorsPerShift: int.parse(doctorsController.text.trim()),
                  grantsDayOff: grantsDayOff,
                ),
              );
            }
          },
          child: Column(
            mainAxisSize: MainAxisSize.min,
            children: [
              TextFormField(
                controller: nameController,
                decoration: InputDecoration(
                  labelText: l10n.shiftNameLabel,
                  hintText: l10n.shiftNameHint,
                  border: const OutlineInputBorder(),
                ),
                validator: (v) =>
                    (v == null || v.trim().isEmpty) ? l10n.fieldRequired : null,
              ),
              const SizedBox(height: 12),
              TextFormField(
                controller: doctorsController,
                keyboardType: TextInputType.number,
                decoration: InputDecoration(
                  labelText: l10n.doctorsPerShiftLabel,
                  border: const OutlineInputBorder(),
                ),
                validator: (v) {
                  final parsed = int.tryParse((v ?? '').trim());
                  if (parsed == null || parsed <= 0) {
                    return l10n.enterWholeNumberMinOne;
                  }
                  return null;
                },
              ),
              const SizedBox(height: 8),
              SwitchListTile(
                contentPadding: EdgeInsets.zero,
                title: Text(l10n.grantsDayOff),
                subtitle: Text(l10n.grantsDayOffSubtitle),
                value: grantsDayOff,
                onChanged: (v) => setState(() => grantsDayOff = v),
              ),
            ],
          ),
        );
      },
    ),
  );
}

Future<DoctorFormResult?> showRosterDoctorDialog(
  BuildContext context, {
  RosterDoctor? initialDoctor,
  required List<RosterTeam> teams,
  required List<RosterPosition> positions,
}) {
  final formKey = GlobalKey<FormState>();
  final nameController = TextEditingController(text: initialDoctor?.name ?? '');
  String? selectedTeamId = initialDoctor?.teamId;
  final selectedPositions = <String>{
    ...(initialDoctor?.positionIds ?? const <String>[]),
  };
  var isTrainee = initialDoctor?.isTrainee ?? false;

  return showDialog<DoctorFormResult>(
    context: context,
    builder: (dialogContext) => StatefulBuilder(
      builder: (context, setState) {
        final l10n = context.l10n;
        return _RosterFormDialog(
          title: initialDoctor == null ? l10n.addDoctor : l10n.editDoctor,
          formKey: formKey,
          onCancel: () => Navigator.of(dialogContext).pop(),
          onSave: () {
            if (formKey.currentState!.validate()) {
              Navigator.of(dialogContext).pop(
                DoctorFormResult(
                  name: nameController.text.trim(),
                  teamId: selectedTeamId,
                  positionIds: selectedPositions.toList(),
                  isTrainee: isTrainee,
                ),
              );
            }
          },
          child: Column(
            mainAxisSize: MainAxisSize.min,
            crossAxisAlignment: CrossAxisAlignment.start,
            children: [
              TextFormField(
                controller: nameController,
                decoration: InputDecoration(
                  labelText: l10n.doctorNameLabel,
                  hintText: l10n.doctorNameHint,
                  border: const OutlineInputBorder(),
                ),
                validator: (v) =>
                    (v == null || v.trim().isEmpty) ? l10n.fieldRequired : null,
              ),
              const SizedBox(height: 12),
              DropdownButtonFormField<String?>(
                initialValue: teams.any((t) => t.id == selectedTeamId)
                    ? selectedTeamId
                    : null,
                decoration: InputDecoration(
                  labelText: l10n.teamFieldLabel,
                  border: const OutlineInputBorder(),
                ),
                items: [
                  DropdownMenuItem<String?>(
                    value: null,
                    child: Text(l10n.noTeam),
                  ),
                  for (final team in teams)
                    DropdownMenuItem<String?>(
                      value: team.id,
                      child: Text(team.name),
                    ),
                ],
                onChanged: (value) => setState(() => selectedTeamId = value),
              ),
              const SizedBox(height: 16),
              SwitchListTile(
                value: isTrainee,
                contentPadding: EdgeInsets.zero,
                title: Text(l10n.trainee),
                subtitle: Text(l10n.traineeSubtitle),
                onChanged: (value) => setState(() => isTrainee = value),
              ),
              const SizedBox(height: 16),
              Text(
                l10n.eligiblePositionsLabel,
                style: Theme.of(context).textTheme.labelLarge,
              ),
              const SizedBox(height: 8),
              if (positions.isEmpty)
                Text(
                  l10n.createPositionsFirstHint,
                  style: Theme.of(context).textTheme.bodySmall,
                )
              else
                Wrap(
                  spacing: 6,
                  runSpacing: 6,
                  children: [
                    for (final pos in positions)
                      FilterChip(
                        label: Text(pos.name),
                        selected: selectedPositions.contains(pos.id),
                        onSelected: (selected) {
                          setState(() {
                            if (selected) {
                              selectedPositions.add(pos.id);
                            } else {
                              selectedPositions.remove(pos.id);
                            }
                          });
                        },
                      ),
                  ],
                ),
            ],
          ),
        );
      },
    ),
  );
}

Future<void> showDoctorDatesDialog(
  BuildContext context, {
  required RosterDoctor doctor,
  required List<RosterShift> shifts,
  required List<RosterPosition> positions,
}) {
  return showDialog<void>(
    context: context,
    builder: (_) => _DoctorDatesDialog(
      doctor: doctor,
      shifts: shifts,
      positions: positions,
    ),
  );
}

class _DoctorDatesDialog extends ConsumerStatefulWidget {
  const _DoctorDatesDialog({
    required this.doctor,
    required this.shifts,
    required this.positions,
  });

  final RosterDoctor doctor;
  final List<RosterShift> shifts;
  final List<RosterPosition> positions;

  @override
  ConsumerState<_DoctorDatesDialog> createState() => _DoctorDatesDialogState();
}

class _DoctorDatesDialogState extends ConsumerState<_DoctorDatesDialog> {
  String? _selectedShiftId;

  @override
  void initState() {
    super.initState();
    if (widget.shifts.isNotEmpty) {
      _selectedShiftId = widget.shifts.first.id;
    }
    WidgetsBinding.instance.addPostFrameCallback((_) {
      ref
          .read(rosterManagementControllerProvider.notifier)
          .loadDoctorDates(widget.doctor.id);
    });
  }

  Future<List<String>?> _pickIsoDates({required String title}) {
    final now = DateTime.now();
    var month = DateTime(now.year, now.month);
    final selected = <String>{};

    return showDialog<List<String>>(
      context: context,
      builder: (dialogContext) => StatefulBuilder(
        builder: (context, setDialogState) {
          final l10n = context.l10n;
          final daysInMonth = DateUtils.getDaysInMonth(month.year, month.month);
          final monthLabel = DateFormat(
            'MMMM yyyy',
            Localizations.localeOf(context).toLanguageTag(),
          ).format(month);

          return AlertDialog(
            title: Text(title),
            content: SizedBox(
              width: 340,
              child: SingleChildScrollView(
                child: Column(
                  mainAxisSize: MainAxisSize.min,
                  crossAxisAlignment: CrossAxisAlignment.start,
                  children: [
                    Row(
                      mainAxisAlignment: MainAxisAlignment.spaceBetween,
                      children: [
                        IconButton(
                          tooltip: l10n.previousMonthTooltip,
                          icon: const Icon(Icons.chevron_left),
                          onPressed: () => setDialogState(() {
                            month = DateTime(month.year, month.month - 1);
                          }),
                        ),
                        Text(
                          monthLabel,
                          style: Theme.of(context).textTheme.titleSmall
                              ?.copyWith(fontWeight: FontWeight.w700),
                        ),
                        IconButton(
                          tooltip: l10n.nextMonthTooltip,
                          icon: const Icon(Icons.chevron_right),
                          onPressed: () => setDialogState(() {
                            month = DateTime(month.year, month.month + 1);
                          }),
                        ),
                      ],
                    ),
                    const SizedBox(height: 8),
                    GridView.builder(
                      shrinkWrap: true,
                      physics: const NeverScrollableScrollPhysics(),
                      itemCount: daysInMonth,
                      gridDelegate:
                          const SliverGridDelegateWithFixedCrossAxisCount(
                            crossAxisCount: 7,
                            mainAxisSpacing: 6,
                            crossAxisSpacing: 6,
                            mainAxisExtent: 38,
                          ),
                      itemBuilder: (context, index) {
                        final day = index + 1;
                        final iso = DateFormat(
                          'yyyy-MM-dd',
                        ).format(DateTime(month.year, month.month, day));
                        final isSelected = selected.contains(iso);

                        return _SelectableTile(
                          label: '$day',
                          selected: isSelected,
                          onTap: () {
                            setDialogState(() {
                              if (isSelected) {
                                selected.remove(iso);
                              } else {
                                selected.add(iso);
                              }
                            });
                          },
                        );
                      },
                    ),
                  ],
                ),
              ),
            ),
            actions: [
              TextButton(
                onPressed: () => Navigator.of(dialogContext).pop(),
                child: Text(l10n.cancel),
              ),
              FilledButton(
                onPressed: selected.isEmpty
                    ? null
                    : () {
                        final sorted = selected.toList()..sort();
                        Navigator.of(dialogContext).pop(sorted);
                      },
                child: Text(
                  selected.isEmpty
                      ? l10n.addDates
                      : l10n.addCountButton(selected.length),
                ),
              ),
            ],
          );
        },
      ),
    );
  }

  String _shiftLabel(String shiftId) {
    final shift = widget.shifts.where((s) => s.id == shiftId).firstOrNull;
    if (shift == null) return shiftId;
    final pos = widget.positions
        .where((p) => p.id == shift.positionId)
        .firstOrNull;
    return pos == null ? shift.name : '${pos.name} · ${shift.name}';
  }

  @override
  Widget build(BuildContext context) {
    final l10n = context.l10n;
    final state = ref.watch(rosterManagementControllerProvider);
    final notifier = ref.read(rosterManagementControllerProvider.notifier);
    final scheme = Theme.of(context).colorScheme;

    return AlertDialog(
      title: Text(l10n.scheduleDatesTitle(widget.doctor.name)),
      content: SizedBox(
        width: 420,
        child: state.isLoadingDates
            ? const SizedBox(
                height: 160,
                child: Center(child: CircularProgressIndicator()),
              )
            : SingleChildScrollView(
                child: Column(
                  mainAxisSize: MainAxisSize.min,
                  crossAxisAlignment: CrossAxisAlignment.start,
                  children: [
                    if (state.errorMessage != null) ...[
                      Container(
                        width: double.infinity,
                        padding: const EdgeInsets.all(10),
                        margin: const EdgeInsets.only(bottom: 12),
                        decoration: BoxDecoration(
                          color: scheme.errorContainer,
                          borderRadius: BorderRadius.circular(8),
                        ),
                        child: Text(
                          state.errorMessage!,
                          style: TextStyle(color: scheme.onErrorContainer),
                        ),
                      ),
                    ],
                    SizedBox(
                      width: double.infinity,
                      child: Wrap(
                        alignment: WrapAlignment.spaceBetween,
                        crossAxisAlignment: WrapCrossAlignment.center,
                        spacing: 8,
                        runSpacing: 4,
                        children: [
                          Text(
                            l10n.unavailableDates,
                            style: Theme.of(context).textTheme.titleSmall,
                          ),
                          TextButton.icon(
                            onPressed: state.isSaving
                                ? null
                                : () async {
                                    final dates = await _pickIsoDates(
                                      title: l10n.selectUnavailableDates,
                                    );
                                    if (dates != null && dates.isNotEmpty) {
                                      await notifier.addDoctorUnavailabilities(
                                        doctorId: widget.doctor.id,
                                        dates: dates,
                                      );
                                    }
                                  },
                            icon: const Icon(Icons.add, size: 18),
                            label: Text(l10n.addDates),
                          ),
                        ],
                      ),
                    ),
                    if (state.selectedDoctorUnavailabilities.isEmpty)
                      Text(l10n.noUnavailableDates)
                    else
                      Wrap(
                        spacing: 6,
                        runSpacing: 6,
                        children: [
                          for (final u in state.selectedDoctorUnavailabilities)
                            InputChip(
                              label: Text(u.date),
                              deleteButtonTooltipMessage: l10n
                                  .removeUnavailabilityTooltip(u.date),
                              onDeleted: state.isSaving
                                  ? null
                                  : () => notifier.removeDoctorUnavailability(
                                      doctorId: widget.doctor.id,
                                      unavailabilityId: u.id,
                                    ),
                            ),
                        ],
                      ),
                    const Divider(height: 24),
                    Text(
                      l10n.preAssignments,
                      style: Theme.of(context).textTheme.titleSmall,
                    ),
                    const SizedBox(height: 8),
                    if (widget.shifts.isNotEmpty)
                      Row(
                        children: [
                          Expanded(
                            child: DropdownButtonFormField<String>(
                              initialValue: _selectedShiftId,
                              isExpanded: true,
                              decoration: InputDecoration(
                                labelText: l10n.columnShift,
                                isDense: true,
                                border: const OutlineInputBorder(),
                              ),
                              items: [
                                for (final shift in widget.shifts)
                                  DropdownMenuItem<String>(
                                    value: shift.id,
                                    child: Text(
                                      _shiftLabel(shift.id),
                                      overflow: TextOverflow.ellipsis,
                                    ),
                                  ),
                              ],
                              onChanged: (v) =>
                                  setState(() => _selectedShiftId = v),
                            ),
                          ),
                          const SizedBox(width: 8),
                          FilledButton.tonal(
                            onPressed:
                                (state.isSaving || _selectedShiftId == null)
                                ? null
                                : () async {
                                    final dates = await _pickIsoDates(
                                      title: l10n.selectPreAssignmentDates,
                                    );
                                    if (dates != null && dates.isNotEmpty) {
                                      await notifier.addDoctorPreAssignments(
                                        doctorId: widget.doctor.id,
                                        shiftId: _selectedShiftId!,
                                        dates: dates,
                                      );
                                    }
                                  },
                            child: Text(l10n.assignDates),
                          ),
                        ],
                      ),
                    const SizedBox(height: 8),
                    if (state.selectedDoctorPreAssignments.isEmpty)
                      Text(l10n.noPreAssignments)
                    else
                      for (final pa in state.selectedDoctorPreAssignments)
                        ListTile(
                          dense: true,
                          contentPadding: EdgeInsets.zero,
                          title: Text(
                            '${pa.date} · ${_shiftLabel(pa.shiftId)}',
                          ),
                          trailing: IconButton(
                            tooltip: l10n.removePreAssignmentTooltip(pa.date),
                            icon: const Icon(Icons.delete_outline, size: 20),
                            onPressed: state.isSaving
                                ? null
                                : () => notifier.removeDoctorPreAssignment(
                                    doctorId: widget.doctor.id,
                                    preAssignmentId: pa.id,
                                  ),
                          ),
                        ),
                  ],
                ),
              ),
      ),
      actions: [
        TextButton(
          onPressed: () => Navigator.of(context).pop(),
          child: Text(l10n.close),
        ),
      ],
    );
  }
}

Future<int?> showBulkInviteDialog(BuildContext context) {
  final formKey = GlobalKey<FormState>();
  final controller = TextEditingController(text: '5');

  return showDialog<int>(
    context: context,
    builder: (dialogContext) {
      final dialogL10n = dialogContext.l10n;
      return AlertDialog(
        title: Text(dialogL10n.bulkStaffInvite),
        content: Form(
          key: formKey,
          child: TextFormField(
            controller: controller,
            keyboardType: TextInputType.number,
            decoration: InputDecoration(
              labelText: dialogL10n.numberOfDoctorsLabel,
              border: const OutlineInputBorder(),
            ),
            validator: (v) {
              final parsed = int.tryParse((v ?? '').trim());
              if (parsed == null || parsed < 1 || parsed > 100) {
                return dialogL10n.enterNumberBetween1And100;
              }
              return null;
            },
          ),
        ),
        actions: [
          TextButton(
            onPressed: () => Navigator.of(dialogContext).pop(),
            child: Text(dialogL10n.cancel),
          ),
          FilledButton(
            onPressed: () {
              if (formKey.currentState!.validate()) {
                Navigator.of(
                  dialogContext,
                ).pop(int.parse(controller.text.trim()));
              }
            },
            child: Text(dialogL10n.generate),
          ),
        ],
      );
    },
  );
}

Future<void> showGeneratedTokenDialog(
  BuildContext context, {
  required CreatedStaffInvitation invitation,
  String? doctorName,
}) {
  Future<void> copyToken() async {
    await Clipboard.setData(ClipboardData(text: invitation.rawToken));
    if (!context.mounted) return;
    ScaffoldMessenger.of(
      context,
    ).showSnackBar(SnackBar(content: Text(context.l10n.invitationTokenCopied)));
  }

  return showDialog<void>(
    context: context,
    builder: (dialogContext) {
      final scheme = Theme.of(dialogContext).colorScheme;
      final dialogL10n = dialogContext.l10n;
      final usageLabel = invitation.maxUses == 1
          ? (doctorName != null
                ? dialogL10n.singleUseInvitationFor(doctorName)
                : dialogL10n.singleUseInvitation)
          : dialogL10n.bulkInvitationUses(invitation.maxUses);
      return AlertDialog(
        title: Text(dialogL10n.staffInvitationCreated),
        content: ConstrainedBox(
          constraints: const BoxConstraints(maxWidth: 400),
          child: Column(
            mainAxisSize: MainAxisSize.min,
            crossAxisAlignment: CrossAxisAlignment.stretch,
            children: [
              Text(
                usageLabel,
                style: Theme.of(dialogContext).textTheme.bodyMedium,
              ),
              const SizedBox(height: 12),
              InkWell(
                borderRadius: BorderRadius.circular(8),
                onTap: copyToken,
                child: Container(
                  padding: const EdgeInsets.all(12),
                  decoration: BoxDecoration(
                    color: scheme.surfaceContainerHighest,
                    borderRadius: BorderRadius.circular(8),
                    border: Border.all(color: scheme.outlineVariant),
                  ),
                  child: SelectableText(
                    invitation.rawToken,
                    style: const TextStyle(fontFamily: 'monospace'),
                  ),
                ),
              ),
              const SizedBox(height: 8),
              Text(
                dialogL10n.saveOrCopyTokenHint,
                style: Theme.of(
                  dialogContext,
                ).textTheme.bodySmall?.copyWith(color: scheme.onSurfaceVariant),
              ),
            ],
          ),
        ),
        actions: [
          TextButton(
            onPressed: () => Navigator.of(dialogContext).pop(),
            child: Text(dialogL10n.close),
          ),
          FilledButton.icon(
            onPressed: copyToken,
            icon: const Icon(Icons.copy_outlined, size: 18),
            label: Text(dialogL10n.copyToken),
          ),
        ],
      );
    },
  );
}

Future<String?> showLinkDoctorUserDialog(
  BuildContext context, {
  required RosterDoctor doctor,
  required List<RosterDoctor> allDoctors,
}) {
  return showDialog<String>(
    context: context,
    builder: (_) =>
        _LinkDoctorUserDialog(doctor: doctor, allDoctors: allDoctors),
  );
}

class _LinkDoctorUserDialog extends ConsumerStatefulWidget {
  const _LinkDoctorUserDialog({required this.doctor, required this.allDoctors});

  final RosterDoctor doctor;
  final List<RosterDoctor> allDoctors;

  @override
  ConsumerState<_LinkDoctorUserDialog> createState() =>
      _LinkDoctorUserDialogState();
}

class _LinkDoctorUserDialogState extends ConsumerState<_LinkDoctorUserDialog> {
  @override
  void initState() {
    super.initState();
    WidgetsBinding.instance.addPostFrameCallback((_) {
      ref
          .read(rosterManagementControllerProvider.notifier)
          .loadDepartmentDoctorUsers();
    });
  }

  @override
  Widget build(BuildContext context) {
    final l10n = context.l10n;
    final state = ref.watch(rosterManagementControllerProvider);
    final doctorNames = {for (final d in widget.allDoctors) d.id: d.name};

    return AlertDialog(
      title: Text(l10n.linkUserTitle(widget.doctor.name)),
      content: SizedBox(
        width: 400,
        child: state.isLoadingDoctorUsers
            ? const SizedBox(
                height: 120,
                child: Center(child: CircularProgressIndicator()),
              )
            : state.departmentDoctorUsers.isEmpty
            ? Text(l10n.noRegisteredDoctorAccounts)
            : ConstrainedBox(
                constraints: const BoxConstraints(maxHeight: 320),
                child: ListView.separated(
                  shrinkWrap: true,
                  itemCount: state.departmentDoctorUsers.length,
                  separatorBuilder: (_, _) => const Divider(height: 1),
                  itemBuilder: (context, index) {
                    final user = state.departmentDoctorUsers[index];
                    final currentCardName = doctorNames[user.doctorId];
                    return ListTile(
                      leading: const CircleAvatar(
                        child: Icon(Icons.person_outline),
                      ),
                      title: Text(user.fullName),
                      subtitle: Column(
                        crossAxisAlignment: CrossAxisAlignment.start,
                        mainAxisSize: MainAxisSize.min,
                        children: [
                          Text(user.email),
                          if (currentCardName != null)
                            Text(l10n.currentlyOnDoctorCard(currentCardName)),
                        ],
                      ),
                      onTap: () => Navigator.of(context).pop(user.id),
                    );
                  },
                ),
              ),
      ),
      actions: [
        TextButton(
          onPressed: () => Navigator.of(context).pop(),
          child: Text(l10n.cancel),
        ),
      ],
    );
  }
}
