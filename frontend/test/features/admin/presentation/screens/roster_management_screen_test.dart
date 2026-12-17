import 'dart:async';

import 'package:flutter/material.dart';
import 'package:flutter/services.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:flutter_test/flutter_test.dart';
import 'package:intl/intl.dart';
import 'package:skeletonizer/skeletonizer.dart';
import 'package:frontend/core/network/api_exception.dart';
import 'package:frontend/features/admin/data/repositories/roster_repository.dart';
import 'package:frontend/features/admin/domain/models/department_doctor_user.dart';
import 'package:frontend/features/admin/domain/models/doctor_pre_assignment.dart';
import 'package:frontend/features/admin/domain/models/doctor_unavailability.dart';
import 'package:frontend/features/admin/domain/models/roster_doctor.dart';
import 'package:frontend/features/admin/domain/models/roster_position.dart';
import 'package:frontend/features/admin/domain/models/roster_shift.dart';
import 'package:frontend/features/admin/domain/models/roster_team.dart';
import 'package:frontend/features/admin/domain/models/staff_invitation.dart';
import 'package:frontend/features/admin/presentation/screens/roster_management_screen.dart';
import 'package:frontend/features/admin/presentation/widgets/admin_hero_card.dart';
import 'package:frontend/features/auth/domain/models/user_role.dart';
import 'package:frontend/l10n/l10n.dart';

import '../controllers/roster_management_controller_test.dart';

class _GatedFakeRosterRepository extends FakeRosterRepository {
  _GatedFakeRosterRepository(this.gate);

  final Completer<void> gate;

  @override
  Future<List<RosterTeam>> fetchTeams() async {
    await gate.future;
    return super.fetchTeams();
  }
}

void main() {
  late FakeRosterRepository fakeRepo;

  Widget buildScreen([RosterRepository? repo, Locale? locale]) {
    return ProviderScope(
      key: locale == null ? null : ValueKey(locale),
      overrides: [rosterRepositoryProvider.overrideWithValue(repo ?? fakeRepo)],
      child: MaterialApp(
        locale: locale,
        localizationsDelegates: locale == null
            ? null
            : AppLocalizations.localizationsDelegates,
        supportedLocales: locale == null
            ? const [Locale('en')]
            : AppLocalizations.supportedLocales,
        home: const RosterManagementScreen(),
      ),
    );
  }

  setUp(() {
    fakeRepo = FakeRosterRepository()
      ..teamsToReturn = [
        const RosterTeam(
          id: 'team-1',
          name: 'Team Alpha',
          departmentId: 'dept-1',
        ),
      ]
      ..positionsToReturn = [
        const RosterPosition(
          id: 'pos-1',
          name: 'ER',
          departmentId: 'dept-1',
          dutyDays: [0, 2, 4],
        ),
      ]
      ..shiftsToReturn = [
        const RosterShift(
          id: 'shift-1',
          name: 'Night',
          positionId: 'pos-1',
          doctorsPerShift: 2,
          grantsDayOff: true,
        ),
      ]
      ..doctorsToReturn = [
        const RosterDoctor(
          id: 'doc-1',
          name: 'Dr. Panos',
          departmentId: 'dept-1',
          teamId: 'team-1',
          positionIds: ['pos-1'],
        ),
        const RosterDoctor(
          id: 'doc-2',
          name: 'Dr. Elena',
          departmentId: 'dept-1',
          teamId: null,
          positionIds: [],
        ),
      ]
      ..unavailabilitiesToReturn = [
        const DoctorUnavailability(
          id: 'u-1',
          doctorId: 'doc-1',
          date: '2026-11-12',
        ),
      ]
      ..preAssignmentsToReturn = [
        const DoctorPreAssignment(
          id: 'pa-1',
          doctorId: 'doc-1',
          shiftId: 'shift-1',
          date: '2026-11-18',
        ),
      ];
  });

  testWidgets(
    'renders Doctors, Positions & Shifts, and Teams as horizontally scrollable sections',
    (tester) async {
      final loadGate = Completer<void>();
      final gatedRepo = _GatedFakeRosterRepository(loadGate)
        ..teamsToReturn = fakeRepo.teamsToReturn
        ..positionsToReturn = fakeRepo.positionsToReturn
        ..shiftsToReturn = fakeRepo.shiftsToReturn
        ..doctorsToReturn = fakeRepo.doctorsToReturn
        ..unavailabilitiesToReturn = fakeRepo.unavailabilitiesToReturn
        ..preAssignmentsToReturn = fakeRepo.preAssignmentsToReturn;

      await tester.pumpWidget(buildScreen(gatedRepo));
      await tester.pump();

      final skeletonFinder = find.byWidgetPredicate((w) => w is Skeletonizer);
      expect(skeletonFinder, findsOneWidget);
      expect(tester.widget<Skeletonizer>(skeletonFinder).enabled, isTrue);
      expect(find.byType(CircularProgressIndicator), findsNothing);

      loadGate.complete();
      await tester.pumpAndSettle();

      expect(tester.widget<Skeletonizer>(skeletonFinder).enabled, isFalse);

      // Doctor card details
      expect(find.text('Dr. Panos'), findsOneWidget);
      expect(find.text('Dr. Elena'), findsOneWidget);
      expect(find.text('No Team'), findsOneWidget);

      // Position & nested Shift card details
      expect(find.text('ER'), findsWidgets);
      expect(find.text('Night'), findsOneWidget);

      // Scroll down to bring Teams section into viewport (lazy ListView)
      final mainScrollable = find.byType(Scrollable).first;
      await tester.scrollUntilVisible(
        find.text('1 doctor'),
        250,
        scrollable: mainScrollable,
      );
      await tester.pumpAndSettle();

      // Team card details & all 3 horizontal carousels
      expect(find.text('Teams'), findsOneWidget);
      expect(find.text('Team Alpha'), findsWidgets);
      expect(find.text('1 doctor'), findsOneWidget);

      final horizontalLists = tester
          .widgetList<ListView>(find.byType(ListView))
          .where((lv) => lv.scrollDirection == Axis.horizontal)
          .toList();
      expect(horizontalLists.length, greaterThanOrEqualTo(2));

      // Verify Slice 4A Greek localization across AppBar, overview, cards & tooltips
      await tester.pumpWidget(buildScreen(fakeRepo, const Locale('el')));
      await tester.pumpAndSettle();

      expect(find.text('Δυναμικό Τμήματος'), findsOneWidget);
      expect(find.byTooltip('Ανανέωση δυναμικού'), findsOneWidget);
      expect(find.text('2 Ιατροί'), findsOneWidget);
      expect(find.text('1 Θέση'), findsOneWidget);
      expect(find.text('1 Βάρδια'), findsOneWidget);
      expect(find.text('1 Ομάδα'), findsOneWidget);

      expect(find.widgetWithText(FilledButton, 'Προσθήκη Ιατρού'), findsOneWidget);
      expect(find.widgetWithText(OutlinedButton, 'Μαζική Πρόσκληση'), findsOneWidget);
      expect(find.text('Χωρίς Ομάδα'), findsOneWidget);
      expect(find.text('Χωρίς ανατεθειμένες θέσεις'), findsOneWidget);
      expect(find.widgetWithText(OutlinedButton, 'Ημερομηνίες'), findsNWidgets(2));
      expect(find.byTooltip('Επεξεργασία Dr. Panos'), findsOneWidget);
      expect(find.byTooltip('Διαγραφή Dr. Panos'), findsOneWidget);

      expect(find.text('Θέσεις & Βάρδιες'), findsOneWidget);
      expect(find.widgetWithText(FilledButton, 'Προσθήκη Θέσης'), findsOneWidget);
      for (final day in const ['Δευ', 'Τετ', 'Παρ']) {
        expect(find.text(day), findsOneWidget);
      }
      expect(find.text('2 ιατροί · Ρεπό'), findsOneWidget);
      expect(find.widgetWithText(OutlinedButton, 'Προσθήκη Βάρδιας'), findsOneWidget);

      await tester.scrollUntilVisible(
        find.text('1 ιατρός'),
        250,
        scrollable: find.byType(Scrollable).first,
      );
      await tester.pumpAndSettle();

      expect(find.text('Ομάδες'), findsOneWidget);
      expect(find.widgetWithText(FilledButton, 'Προσθήκη Ομάδας'), findsOneWidget);
      expect(find.text('1 ιατρός'), findsOneWidget);
      expect(find.widgetWithText(OutlinedButton, 'Ιατροί'), findsOneWidget);
      expect(find.byTooltip('Μετονομασία Team Alpha'), findsOneWidget);
      expect(tester.takeException(), isNull);
    },
  );

  testWidgets('creates a team via AlertDialog and shows confirmation SnackBar', (
    tester,
  ) async {
    await tester.pumpWidget(buildScreen());
    await tester.pumpAndSettle();

    final addTeamBtn = find.widgetWithText(FilledButton, 'Add Team');
    await tester.scrollUntilVisible(
      addTeamBtn,
      250,
      scrollable: find.byType(Scrollable).first,
    );
    await tester.ensureVisible(addTeamBtn);
    await tester.pumpAndSettle();
    await tester.tap(addTeamBtn);
    await tester.pumpAndSettle();

    expect(find.byType(AlertDialog), findsOneWidget);
    await tester.enterText(find.byType(TextFormField).first, 'Team Beta');
    await tester.tap(find.widgetWithText(OutlinedButton, 'Edit Team Doctors'));
    await tester.pumpAndSettle();
    expect(find.byType(CheckboxListTile), findsNWidgets(2));
    await tester.tap(find.widgetWithText(CheckboxListTile, 'Dr. Elena'));
    await tester.pumpAndSettle();
    await tester.tap(find.widgetWithText(FilledButton, 'Done'));
    await tester.pumpAndSettle();
    await tester.tap(find.widgetWithText(FilledButton, 'Save'));
    await tester.pumpAndSettle();

    expect(find.text('Team Beta'), findsWidgets);
    expect(find.byType(SnackBar), findsOneWidget);
  });

  testWidgets('creates a position via AlertDialog with weekday chips validation', (
    tester,
  ) async {
    await tester.pumpWidget(buildScreen());
    await tester.pumpAndSettle();

    final addPosBtn = find.widgetWithText(FilledButton, 'Add Position');
    await tester.scrollUntilVisible(
      addPosBtn,
      200,
      scrollable: find.byType(Scrollable).first,
    );
    await tester.tap(addPosBtn);
    await tester.pumpAndSettle();

    await tester.enterText(find.byType(TextFormField).first, 'ICU');
    expect(
      tester.getSize(find.widgetWithText(InkWell, 'Mon')),
      tester.getSize(find.widgetWithText(InkWell, 'Wed')),
    );
    expect(
      tester.getSize(find.widgetWithText(InkWell, 'Mon')),
      tester.getSize(find.widgetWithText(InkWell, 'Fri')),
    );
    await tester.tap(find.widgetWithText(InkWell, 'Mon'));
    await tester.tap(find.widgetWithText(OutlinedButton, 'Edit Eligible Doctors'));
    await tester.pumpAndSettle();
    expect(find.byType(CheckboxListTile), findsNWidgets(2));
    await tester.tap(find.widgetWithText(CheckboxListTile, 'Dr. Elena'));
    await tester.pumpAndSettle();
    await tester.tap(find.widgetWithText(FilledButton, 'Done'));
    await tester.pumpAndSettle();
    await tester.tap(find.widgetWithText(FilledButton, 'Save'));
    await tester.pumpAndSettle();

    expect(find.text('ICU'), findsWidgets);
    expect(fakeRepo.assignedPositionIds, contains('pos-new'));

    // Verify Slice 4B Greek Position & Eligible Doctors dialogs
    await tester.pumpWidget(buildScreen(fakeRepo, const Locale('el')));
    await tester.pumpAndSettle();

    final elAddPosBtn = find.widgetWithText(FilledButton, 'Προσθήκη Θέσης');
    await tester.scrollUntilVisible(
      elAddPosBtn,
      200,
      scrollable: find.byType(Scrollable).first,
    );
    await tester.tap(elAddPosBtn);
    await tester.pumpAndSettle();

    expect(find.text('Όνομα Θέσης'), findsOneWidget);
    expect(find.text('Ενεργές Ημέρες Εφημερίας'), findsOneWidget);
    for (final day in const ['Δευ', 'Τρί', 'Πέμ']) {
      expect(find.widgetWithText(InkWell, day), findsOneWidget);
    }
    await tester.tap(
      find.widgetWithText(OutlinedButton, 'Επεξεργασία Επιλέξιμων Ιατρών'),
    );
    await tester.pumpAndSettle();
    expect(find.text('Επιλέξιμοι Ιατροί'), findsOneWidget);
    await tester.tap(find.widgetWithText(FilledButton, 'Ολοκλήρωση'));
    await tester.pumpAndSettle();
    await tester.tap(find.widgetWithText(TextButton, 'Ακύρωση'));
    await tester.pumpAndSettle();
  });

  testWidgets('adds a shift inside a position card via AlertDialog', (
    tester,
  ) async {
    await tester.pumpWidget(buildScreen());
    await tester.pumpAndSettle();

    final addShiftBtn = find.widgetWithText(OutlinedButton, 'Add Shift');
    await tester.scrollUntilVisible(
      addShiftBtn,
      200,
      scrollable: find.byType(Scrollable).first,
    );
    await tester.ensureVisible(addShiftBtn);
    await tester.pumpAndSettle();
    await tester.tap(addShiftBtn);
    await tester.pumpAndSettle();

    await tester.enterText(find.byType(TextFormField).first, 'Morning');
    await tester.tap(find.widgetWithText(FilledButton, 'Save'));
    await tester.pumpAndSettle();

    expect(find.text('Morning'), findsOneWidget);

    await tester.pumpWidget(buildScreen(fakeRepo, const Locale('el')));
    await tester.pumpAndSettle();

    final elAddShiftBtn = find.widgetWithText(OutlinedButton, 'Προσθήκη Βάρδιας');
    await tester.scrollUntilVisible(
      elAddShiftBtn,
      200,
      scrollable: find.byType(Scrollable).first,
    );
    await tester.ensureVisible(elAddShiftBtn);
    await tester.pumpAndSettle();
    await tester.tap(elAddShiftBtn);
    await tester.pumpAndSettle();

    expect(find.text('Όνομα Βάρδιας'), findsOneWidget);
    expect(find.text('Ιατροί ανά Βάρδια'), findsOneWidget);
    expect(find.text('Δίνει Ρεπό'), findsOneWidget);
    expect(
      find.text('Ο ιατρός παίρνει ρεπό την επόμενη ημέρα'),
      findsOneWidget,
    );
    await tester.tap(find.widgetWithText(TextButton, 'Ακύρωση'));
    await tester.pumpAndSettle();
  });

  testWidgets('opens Doctor Dates dialog showing unavailabilities and pre-assignments', (
    tester,
  ) async {
    await tester.pumpWidget(buildScreen());
    await tester.pumpAndSettle();

    final datesBtn = find.widgetWithText(OutlinedButton, 'Dates').first;
    await tester.ensureVisible(datesBtn);
    await tester.tap(datesBtn);
    await tester.pumpAndSettle();

    expect(find.text('Schedule Dates — Dr. Panos'), findsOneWidget);
    expect(find.text('2026-11-12'), findsOneWidget);
    expect(find.textContaining('2026-11-18'), findsOneWidget);

    // Verify Slice 4B Greek Doctor Dates dialog & Greek month header
    await tester.pumpWidget(buildScreen(fakeRepo, const Locale('el')));
    await tester.pumpAndSettle();

    final elDatesBtn = find.widgetWithText(OutlinedButton, 'Ημερομηνίες').first;
    await tester.ensureVisible(elDatesBtn);
    await tester.tap(elDatesBtn);
    await tester.pumpAndSettle();

    expect(find.text('Ημερομηνίες Προγράμματος — Dr. Panos'), findsOneWidget);
    expect(find.text('Μη Διαθέσιμες Ημερομηνίες'), findsOneWidget);
    expect(find.text('Προαναθέσεις'), findsOneWidget);
    expect(find.text('Ανάθεση Ημερομηνιών'), findsOneWidget);

    await tester.tap(find.widgetWithText(TextButton, 'Προσθήκη Ημερομηνιών'));
    await tester.pumpAndSettle();

    final now = DateTime.now();
    final expectedMonth = DateFormat(
      'MMMM yyyy',
      'el',
    ).format(DateTime(now.year, now.month));
    expect(find.text('Επιλογή Μη Διαθέσιμων Ημερομηνιών'), findsOneWidget);
    expect(find.text(expectedMonth), findsOneWidget);
    expect(find.byTooltip('Προηγούμενος μήνας'), findsOneWidget);
    expect(find.byTooltip('Επόμενος μήνας'), findsOneWidget);

    await tester.tap(find.widgetWithText(InkWell, '14'));
    await tester.pumpAndSettle();
    expect(find.widgetWithText(FilledButton, 'Προσθήκη (1)'), findsOneWidget);
    await tester.tap(find.widgetWithText(TextButton, 'Ακύρωση'));
    await tester.pumpAndSettle();
    await tester.tap(find.widgetWithText(TextButton, 'Κλείσιμο'));
    await tester.pumpAndSettle();
    expect(tester.takeException(), isNull);
  });

  testWidgets('confirms before deleting a team', (tester) async {
    await tester.pumpWidget(buildScreen());
    await tester.pumpAndSettle();

    final deleteTeamBtn = find.byTooltip('Delete Team Alpha');
    await tester.scrollUntilVisible(
      deleteTeamBtn,
      250,
      scrollable: find.byType(Scrollable).first,
    );
    await tester.tap(deleteTeamBtn);
    await tester.pumpAndSettle();

    expect(find.byType(AlertDialog), findsOneWidget);
    await tester.tap(find.widgetWithText(FilledButton, 'Delete'));
    await tester.pumpAndSettle();

    expect(find.text('Team Alpha'), findsNothing);
  });

  testWidgets('renames a team via Rename dialog and edits team doctors', (tester) async {
    await tester.pumpWidget(buildScreen());
    await tester.pumpAndSettle();

    final doctorsBtn = find.widgetWithText(OutlinedButton, 'Doctors');
    await tester.scrollUntilVisible(
      doctorsBtn,
      250,
      scrollable: find.byType(Scrollable).first,
    );
    await tester.ensureVisible(doctorsBtn);
    await tester.pumpAndSettle();
    await tester.tap(doctorsBtn);
    await tester.pumpAndSettle();

    expect(find.text('Team Alpha — Doctors'), findsOneWidget);
    expect(find.text('Team Alpha'), findsWidgets);

    await tester.tap(find.widgetWithText(CheckboxListTile, 'Dr. Panos'));
    await tester.pumpAndSettle();
    expect(fakeRepo.capturedClearTeam, isTrue);

    await tester.tap(find.widgetWithText(CheckboxListTile, 'Dr. Elena'));
    await tester.pumpAndSettle();
    expect(fakeRepo.capturedDoctorTeamId, 'team-1');

    await tester.tap(find.widgetWithText(FilledButton, 'Done'));
    await tester.pumpAndSettle();

    final renameBtn = find.byTooltip('Rename Team Alpha');
    await tester.ensureVisible(renameBtn);
    await tester.pumpAndSettle();
    await tester.tap(renameBtn);
    await tester.pumpAndSettle();

    expect(find.text('Rename Team'), findsOneWidget);
    await tester.enterText(find.byType(TextFormField).first, 'Team Prime');
    await tester.tap(find.widgetWithText(FilledButton, 'Save'));
    await tester.pumpAndSettle();

    expect(find.text('Team Prime'), findsWidgets);

    await tester.pumpWidget(buildScreen(fakeRepo, const Locale('el')));
    await tester.pumpAndSettle();

    final elDoctorsBtn = find.widgetWithText(OutlinedButton, 'Ιατροί');
    await tester.scrollUntilVisible(
      elDoctorsBtn,
      250,
      scrollable: find.byType(Scrollable).first,
    );
    await tester.ensureVisible(elDoctorsBtn);
    await tester.pumpAndSettle();
    await tester.tap(elDoctorsBtn);
    await tester.pumpAndSettle();
    expect(find.text('Team Prime — Ιατροί'), findsOneWidget);
    await tester.tap(find.widgetWithText(FilledButton, 'Ολοκλήρωση'));
    await tester.pumpAndSettle();

    final elRenameBtn = find.byTooltip('Μετονομασία Team Prime');
    await tester.ensureVisible(elRenameBtn);
    await tester.pumpAndSettle();
    await tester.tap(elRenameBtn);
    await tester.pumpAndSettle();
    expect(find.text('Μετονομασία Ομάδας'), findsOneWidget);
    expect(find.text('Όνομα Ομάδας'), findsOneWidget);
    await tester.tap(find.widgetWithText(TextButton, 'Ακύρωση'));
    await tester.pumpAndSettle();
  });

  testWidgets('adds, edits, and deletes a doctor via AlertDialogs', (
    tester,
  ) async {
    await tester.pumpWidget(buildScreen());
    await tester.pumpAndSettle();

    // Add Doctor
    await tester.tap(find.widgetWithText(FilledButton, 'Add Doctor'));
    await tester.pumpAndSettle();

    expect(find.text('Add Doctor'), findsNWidgets(2));
    expect(find.text('Trainee'), findsOneWidget);
    expect(
      find.text('Must be paired with a non-trainee on every shift'),
      findsOneWidget,
    );
    await tester.enterText(find.byType(TextFormField).first, 'Dr. Nikos');
    await tester.tap(find.widgetWithText(SwitchListTile, 'Trainee'));
    await tester.tap(find.widgetWithText(FilterChip, 'ER'));
    await tester.tap(find.widgetWithText(FilledButton, 'Save'));
    await tester.pumpAndSettle();

    expect(fakeRepo.capturedDoctorIsTrainee, isTrue);
    expect(find.text('Dr. Nikos'), findsOneWidget);
    expect(find.text('Trainee'), findsOneWidget);
    expect(tester.takeException(), isNull);

    // Edit Doctor (also toggle trainee on)
    await tester.tap(find.byTooltip('Edit Dr. Panos'));
    await tester.pumpAndSettle();

    expect(find.text('Edit Doctor'), findsOneWidget);
    await tester.enterText(find.byType(TextFormField).first, 'Dr. Panos Edited');
    await tester.tap(find.widgetWithText(SwitchListTile, 'Trainee'));
    await tester.tap(find.widgetWithText(FilledButton, 'Save'));
    await tester.pumpAndSettle();

    expect(find.text('Dr. Panos Edited'), findsOneWidget);
    expect(find.text('Trainee'), findsNWidgets(2));
    expect(tester.takeException(), isNull);

    // Delete Doctor
    await tester.tap(find.byTooltip('Delete Dr. Panos Edited'));
    await tester.pumpAndSettle();
    await tester.tap(find.widgetWithText(FilledButton, 'Delete'));
    await tester.pumpAndSettle();

    expect(find.text('Dr. Panos Edited'), findsNothing);
    expect(find.text('Trainee'), findsOneWidget);

    await tester.pumpWidget(buildScreen(fakeRepo, const Locale('el')));
    await tester.pumpAndSettle();

    expect(find.text('Εκπαιδευόμενος'), findsOneWidget);
    expect(tester.takeException(), isNull);

    await tester.tap(find.widgetWithText(FilledButton, 'Προσθήκη Ιατρού'));
    await tester.pumpAndSettle();
    expect(find.text('Όνομα Ιατρού'), findsOneWidget);
    expect(find.text('Ομάδα'), findsOneWidget);
    expect(
      find.text('Δεν εκτελεί εφημερίες χωρίς κάποιον έμπειρο'),
      findsOneWidget,
    );
    expect(find.text('Εκπαιδευόμενος'), findsWidgets);
    expect(find.text('Επιλέξιμες Θέσεις'), findsOneWidget);
    await tester.tap(find.widgetWithText(TextButton, 'Ακύρωση'));
    await tester.pumpAndSettle();

    await tester.tap(find.byTooltip('Διαγραφή Dr. Nikos'));
    await tester.pumpAndSettle();
    expect(find.text('Αφαίρεση Ιατρού'), findsOneWidget);
    expect(find.widgetWithText(FilledButton, 'Διαγραφή'), findsOneWidget);
    await tester.tap(find.widgetWithText(TextButton, 'Ακύρωση'));
    await tester.pumpAndSettle();
  });

  testWidgets(
    'validates position requires at least 1 duty day, edits and deletes position & shift',
    (tester) async {
      await tester.pumpWidget(buildScreen());
      await tester.pumpAndSettle();

      final addPosBtn = find.widgetWithText(FilledButton, 'Add Position');
      await tester.scrollUntilVisible(
        addPosBtn,
        200,
        scrollable: find.byType(Scrollable).first,
      );
      await tester.ensureVisible(addPosBtn);
      await tester.pumpAndSettle();
      await tester.tap(addPosBtn);
      await tester.pumpAndSettle();

      // Save without selecting any duty days -> shows inline error
      await tester.enterText(find.byType(TextFormField).first, 'Ward');
      await tester.tap(find.widgetWithText(FilledButton, 'Save'));
      await tester.pumpAndSettle();
      expect(find.text('Select at least one duty day.'), findsOneWidget);
      await tester.tap(find.widgetWithText(TextButton, 'Cancel'));
      await tester.pumpAndSettle();

      // Edit Shift
      final editShiftBtn = find.byTooltip('Edit Night');
      await tester.ensureVisible(editShiftBtn);
      await tester.pumpAndSettle();
      await tester.tap(editShiftBtn);
      await tester.pumpAndSettle();

      expect(find.text('Edit Shift'), findsOneWidget);
      expect(find.byType(Scrollbar), findsOneWidget);
      expect(
        tester
            .widgetList<EditableText>(find.byType(EditableText))
            .every((e) => !e.autofocus),
        isTrue,
      );
      await tester.enterText(find.byType(TextFormField).first, 'Late Night');
      await tester.tap(find.widgetWithText(FilledButton, 'Save'));
      await tester.pumpAndSettle();
      expect(find.text('Late Night'), findsOneWidget);

      // Delete Shift
      await tester.tap(find.byTooltip('Delete Late Night'));
      await tester.pumpAndSettle();
      await tester.tap(find.widgetWithText(FilledButton, 'Delete'));
      await tester.pumpAndSettle();
      expect(find.text('Late Night'), findsNothing);

      // Edit Position & toggle eligible doctors
      await tester.tap(find.byTooltip('Edit ER'));
      await tester.pumpAndSettle();
      expect(find.text('Edit Position'), findsOneWidget);

      await tester.tap(find.widgetWithText(OutlinedButton, 'Edit Eligible Doctors'));
      await tester.pumpAndSettle();
      expect(find.text('Eligible Doctors'), findsOneWidget);
      expect(find.text('Team Alpha'), findsWidgets);

      await tester.tap(find.widgetWithText(CheckboxListTile, 'Dr. Panos'));
      await tester.pumpAndSettle();
      expect(fakeRepo.removedPositionIds, contains('pos-1'));

      await tester.tap(find.widgetWithText(CheckboxListTile, 'Dr. Elena'));
      await tester.pumpAndSettle();
      expect(fakeRepo.assignedPositionIds, contains('pos-1'));

      await tester.tap(find.widgetWithText(FilledButton, 'Done'));
      await tester.pumpAndSettle();

      await tester.enterText(find.byType(TextFormField).first, 'ER Main');
      await tester.tap(find.widgetWithText(FilledButton, 'Save'));
      await tester.pumpAndSettle();
      expect(find.text('ER Main'), findsWidgets);

      // Delete Position
      await tester.tap(find.byTooltip('Delete ER Main'));
      await tester.pumpAndSettle();
      await tester.tap(find.widgetWithText(FilledButton, 'Delete'));
      await tester.pumpAndSettle();
      expect(find.text('ER Main'), findsNothing);
    },
  );

  testWidgets(
    'adds multiple dates at once and removes unavailability/pre-assignment inside Doctor Dates dialog',
    (tester) async {
      await tester.pumpWidget(buildScreen());
      await tester.pumpAndSettle();

      await tester.tap(find.widgetWithText(OutlinedButton, 'Dates').first);
      await tester.pumpAndSettle();

      // Add 2 unavailable days at once via the multi-day picker
      await tester.tap(find.widgetWithText(TextButton, 'Add Dates'));
      await tester.pumpAndSettle();
      await tester.tap(find.widgetWithText(InkWell, '14'));
      await tester.tap(find.widgetWithText(InkWell, '15'));
      await tester.pumpAndSettle();
      await tester.tap(find.widgetWithText(FilledButton, 'Add (2)'));
      await tester.pumpAndSettle();
      expect(fakeRepo.unavailabilitiesToReturn.length, 3);

      expect(find.text('2026-11-12'), findsOneWidget);
      await tester.tap(find.byTooltip('Remove unavailability 2026-11-12'));
      await tester.pumpAndSettle();
      expect(find.text('2026-11-12'), findsNothing);

      // Delete the pre-assignment via its trailing icon button
      await tester.tap(find.byTooltip('Remove pre-assignment 2026-11-18'));
      await tester.pumpAndSettle();
      expect(find.text('No pre-assignments.'), findsOneWidget);
    },
  );

  testWidgets('renders empty state messages and error SnackBar on API failure', (
    tester,
  ) async {
    fakeRepo
      ..doctorsToReturn = []
      ..positionsToReturn = []
      ..shiftsToReturn = []
      ..teamsToReturn = [];

    await tester.pumpWidget(buildScreen());
    await tester.pumpAndSettle();

    expect(
      find.text('No doctors added to this department yet.'),
      findsOneWidget,
    );
    expect(
      find.text('Add a position to define shifts and duty days.'),
      findsOneWidget,
    );

    // Trigger an error on Add Team
    fakeRepo.exceptionToThrow = const ApiException(
      type: ApiErrorType.validation,
      statusCode: 400,
      message: 'Duplicate team name',
    );
    final addTeamBtn = find.widgetWithText(FilledButton, 'Add Team');
    await tester.scrollUntilVisible(
      addTeamBtn,
      250,
      scrollable: find.byType(Scrollable).first,
    );
    await tester.ensureVisible(addTeamBtn);
    await tester.pumpAndSettle();
    await tester.tap(addTeamBtn);
    await tester.pumpAndSettle();
    await tester.enterText(find.byType(TextFormField).first, 'Dup');
    await tester.tap(find.widgetWithText(FilledButton, 'Save'));
    await tester.pumpAndSettle();

    expect(find.text('Duplicate team name'), findsOneWidget);

    await tester.pumpWidget(buildScreen(fakeRepo, const Locale('el')));
    await tester.pumpAndSettle();

    expect(
      find.text('Δεν έχουν προστεθεί ιατροί σε αυτό το τμήμα ακόμη.'),
      findsOneWidget,
    );
    expect(
      find.text(
        'Προσθέστε μια θέση για να ορίσετε βάρδιες και ημέρες εφημερίας.',
      ),
      findsOneWidget,
    );
    await tester.scrollUntilVisible(
      find.text(
        'Δεν υπάρχουν ομάδες ακόμη. Οι ιατροί χωρίς ομάδα προγραμματίζονται μεμονωμένα.',
      ),
      250,
      scrollable: find.byType(Scrollable).first,
    );
    expect(
      find.text(
        'Δεν υπάρχουν ομάδες ακόμη. Οι ιατροί χωρίς ομάδα προγραμματίζονται μεμονωμένα.',
      ),
      findsOneWidget,
    );
  });

  testWidgets('Manage Roster button pushes RosterManagementScreen', (
    tester,
  ) async {
    await tester.pumpWidget(
      ProviderScope(
        overrides: [rosterRepositoryProvider.overrideWithValue(fakeRepo)],
        child: MaterialApp(
          home: Builder(
            builder: (context) => Scaffold(
              body: AdminHeroCard(
                targetMonth: '2026-11',
                onGeneratePressed: () {},
                onManageRosterPressed: () {
                  Navigator.of(context).push(
                    MaterialPageRoute<void>(
                      builder: (_) => const RosterManagementScreen(),
                    ),
                  );
                },
              ),
            ),
          ),
        ),
      ),
    );
    await tester.pumpAndSettle();

    await tester.tap(find.widgetWithText(OutlinedButton, 'Manage Roster'));
    await tester.pumpAndSettle();

    expect(find.text('Department Roster'), findsOneWidget);
  });

  testWidgets('strips out-of-range legacy duty days when editing a position', (
    tester,
  ) async {
    fakeRepo.positionsToReturn = const [
      RosterPosition(
        id: 'pos-legacy',
        name: 'Legacy ER',
        departmentId: 'dept-1',
        dutyDays: [-1, 0, 7],
      ),
    ];

    await tester.pumpWidget(buildScreen());
    await tester.pumpAndSettle();

    final editBtn = find.byTooltip('Edit Legacy ER');
    await tester.scrollUntilVisible(
      editBtn,
      200,
      scrollable: find.byType(Scrollable).first,
    );
    await tester.ensureVisible(editBtn);
    await tester.pumpAndSettle();
    await tester.tap(editBtn);
    await tester.pumpAndSettle();

    await tester.tap(find.widgetWithText(FilledButton, 'Save'));
    await tester.pumpAndSettle();

    expect(fakeRepo.positionsToReturn.single.dutyDays, [0]);
  });

  testWidgets(
    'renders doctor account status badges and active bulk invite chip',
    (tester) async {
      final futureExpiry = DateTime.now().toUtc().add(const Duration(days: 7));
      fakeRepo
        ..doctorsToReturn = const [
          RosterDoctor(
            id: 'doc-1',
            name: 'Dr. Panos',
            departmentId: 'dept-1',
            teamId: 'team-1',
            positionIds: ['pos-1'],
            linkedUserId: 'usr-1',
            linkedUserEmail: 'panos@hospital.org',
          ),
          RosterDoctor(
            id: 'doc-2',
            name: 'Dr. Elena',
            departmentId: 'dept-1',
            positionIds: [],
          ),
          RosterDoctor(
            id: 'doc-3',
            name: 'Dr. Nikos',
            departmentId: 'dept-1',
            positionIds: [],
          ),
        ]
        ..invitationsToReturn = [
          StaffInvitation(
            id: 'inv-doc-2',
            role: UserRole.doctor,
            departmentId: 'dept-1',
            doctorId: 'doc-2',
            expiresAt: futureExpiry,
          ),
          StaffInvitation(
            id: 'inv-bulk-1',
            role: UserRole.doctor,
            departmentId: 'dept-1',
            doctorId: null,
            expiresAt: futureExpiry,
            maxUses: 5,
            usedCount: 2,
          ),
        ];

      await tester.pumpWidget(buildScreen());
      await tester.pumpAndSettle();

      expect(find.text('Active Account'), findsOneWidget);
      expect(find.text('panos@hospital.org'), findsOneWidget);
      expect(find.text('Invite Pending'), findsOneWidget);
      expect(find.text('No Account'), findsOneWidget);
      expect(find.text('Bulk Invite: 2/5 used'), findsOneWidget);

      await tester.pumpWidget(buildScreen(fakeRepo, const Locale('el')));
      await tester.pumpAndSettle();

      expect(find.text('Ενεργός Λογαριασμός'), findsOneWidget);
      expect(find.text('Εκκρεμής Πρόσκληση'), findsOneWidget);
      expect(find.widgetWithText(TextButton, 'Ανάκληση'), findsOneWidget);
      expect(find.text('Χωρίς Λογαριασμό'), findsOneWidget);
      expect(find.widgetWithText(TextButton, 'Πρόσκληση'), findsOneWidget);
      expect(find.widgetWithText(TextButton, 'Σύνδεση Χρήστη'), findsOneWidget);
      expect(find.text('Μαζική Πρόσκληση: 2/5 χρησιμοποιήθηκαν'), findsOneWidget);
      expect(find.byTooltip('Ανάκληση μαζικής πρόσκλησης'), findsOneWidget);
      expect(tester.takeException(), isNull);
    },
  );

  testWidgets(
    'creates 1-to-1 doctor invite, copies token, and revokes pending invite',
    (tester) async {
      String? copiedClipboardText;
      tester.binding.defaultBinaryMessenger.setMockMethodCallHandler(
        SystemChannels.platform,
        (call) async {
          if (call.method == 'Clipboard.setData') {
            copiedClipboardText = (call.arguments as Map)['text'] as String?;
          }
          return null;
        },
      );
      addTearDown(
        () => tester.binding.defaultBinaryMessenger.setMockMethodCallHandler(
          SystemChannels.platform,
          null,
        ),
      );

      fakeRepo.doctorsToReturn = const [
        RosterDoctor(
          id: 'doc-1',
          name: 'Dr. Panos',
          departmentId: 'dept-1',
          positionIds: ['pos-1'],
        ),
      ];

      await tester.pumpWidget(buildScreen());
      await tester.pumpAndSettle();

      await tester.tap(find.widgetWithText(TextButton, 'Invite'));
      await tester.pumpAndSettle();

      expect(find.text('Staff Invitation Created'), findsOneWidget);
      expect(find.text('raw-token-inv-11'), findsOneWidget);

      await tester.tap(find.widgetWithText(FilledButton, 'Copy Token'));
      await tester.pumpAndSettle();
      expect(copiedClipboardText, 'raw-token-inv-11');
      expect(find.text('Invitation token copied.'), findsOneWidget);

      await tester.tap(find.widgetWithText(TextButton, 'Close'));
      await tester.pumpAndSettle();

      expect(find.text('Invite Pending'), findsOneWidget);
      expect(find.widgetWithText(TextButton, 'Revoke'), findsOneWidget);

      await tester.tap(find.widgetWithText(TextButton, 'Revoke'));
      await tester.pumpAndSettle();

      expect(find.text('Invite Pending'), findsNothing);
      expect(find.text('No Account'), findsOneWidget);

      await tester.pumpWidget(buildScreen(fakeRepo, const Locale('el')));
      await tester.pumpAndSettle();

      await tester.tap(find.widgetWithText(TextButton, 'Πρόσκληση'));
      await tester.pumpAndSettle();

      expect(find.text('Η Πρόσκληση Δημιουργήθηκε'), findsOneWidget);
      await tester.tap(find.widgetWithText(FilledButton, 'Αντιγραφή Κωδικού'));
      await tester.pumpAndSettle();
      expect(find.text('Ο κωδικός πρόσκλησης αντιγράφηκε.'), findsOneWidget);
      await tester.tap(find.widgetWithText(TextButton, 'Κλείσιμο'));
      await tester.pumpAndSettle();
    },
  );

  testWidgets(
    'bulk invite validates max_uses, displays token dialog, and revokes via chip',
    (tester) async {
      await tester.pumpWidget(buildScreen());
      await tester.pumpAndSettle();

      await tester.tap(find.widgetWithText(OutlinedButton, 'Bulk Invite'));
      await tester.pumpAndSettle();

      expect(find.text('Bulk Staff Invite'), findsOneWidget);
      await tester.enterText(find.byType(TextFormField).first, '0');
      await tester.tap(find.widgetWithText(FilledButton, 'Generate'));
      await tester.pumpAndSettle();
      expect(find.text('Enter a number between 1 and 100'), findsOneWidget);

      await tester.enterText(find.byType(TextFormField).first, '4');
      await tester.tap(find.widgetWithText(FilledButton, 'Generate'));
      await tester.pumpAndSettle();

      expect(find.text('Staff Invitation Created'), findsOneWidget);
      expect(find.text('raw-token-inv-11'), findsOneWidget);

      await tester.tap(find.widgetWithText(TextButton, 'Close'));
      await tester.pumpAndSettle();

      expect(find.text('Bulk Invite: 0/4 used'), findsOneWidget);

      await tester.tap(find.byTooltip('Revoke bulk invitation'));
      await tester.pumpAndSettle();

      expect(find.text('Bulk Invite: 0/4 used'), findsNothing);

      await tester.pumpWidget(buildScreen(fakeRepo, const Locale('el')));
      await tester.pumpAndSettle();

      await tester.tap(find.widgetWithText(OutlinedButton, 'Μαζική Πρόσκληση'));
      await tester.pumpAndSettle();

      expect(find.text('Μαζική Πρόσκληση Προσωπικού'), findsOneWidget);
      expect(find.text('Αριθμός Ιατρών (1–100)'), findsOneWidget);
      await tester.enterText(find.byType(TextFormField).first, '0');
      await tester.tap(find.widgetWithText(FilledButton, 'Δημιουργία'));
      await tester.pumpAndSettle();
      expect(find.text('Εισάγετε αριθμό από 1 έως 100'), findsOneWidget);
      await tester.tap(find.widgetWithText(TextButton, 'Ακύρωση'));
      await tester.pumpAndSettle();
    },
  );

  testWidgets(
    'links registered doctor user to unlinked card via Link User dialog',
    (tester) async {
      fakeRepo
        ..doctorsToReturn = const [
          RosterDoctor(
            id: 'doc-1',
            name: 'Dr. Panos',
            departmentId: 'dept-1',
            positionIds: ['pos-1'],
          ),
          RosterDoctor(
            id: 'doc-dup',
            name: 'Panos Auto',
            departmentId: 'dept-1',
            positionIds: [],
            linkedUserId: 'usr-1',
            linkedUserEmail: 'panos@hospital.org',
          ),
        ]
        ..doctorUsersToReturn = const [
          DepartmentDoctorUser(
            id: 'usr-1',
            fullName: 'Panos Auto',
            email: 'panos@hospital.org',
            doctorId: 'doc-dup',
          ),
        ];

      await tester.pumpWidget(buildScreen());
      await tester.pumpAndSettle();

      await tester.tap(find.widgetWithText(TextButton, 'Link User').first);
      await tester.pumpAndSettle();

      expect(find.text('Link User — Dr. Panos'), findsOneWidget);
      expect(find.text('panos@hospital.org'), findsWidgets);

      await tester.tap(find.widgetWithText(ListTile, 'Panos Auto'));
      await tester.pumpAndSettle();

      expect(find.text('Panos Auto'), findsNothing);
      expect(find.text('Active Account'), findsOneWidget);
      expect(find.text('panos@hospital.org'), findsOneWidget);

      // Verify Slice 4B Greek Link User dialog
      fakeRepo
        ..doctorsToReturn = const [
          RosterDoctor(
            id: 'doc-1',
            name: 'Dr. Panos',
            departmentId: 'dept-1',
            positionIds: ['pos-1'],
          ),
          RosterDoctor(
            id: 'doc-dup',
            name: 'Panos Auto',
            departmentId: 'dept-1',
            positionIds: [],
            linkedUserId: 'usr-1',
            linkedUserEmail: 'panos@hospital.org',
          ),
        ]
        ..doctorUsersToReturn = const [
          DepartmentDoctorUser(
            id: 'usr-1',
            fullName: 'Panos Auto',
            email: 'panos@hospital.org',
            doctorId: 'doc-dup',
          ),
        ];
      await tester.pumpWidget(buildScreen(fakeRepo, const Locale('el')));
      await tester.pumpAndSettle();

      await tester.tap(find.widgetWithText(TextButton, 'Σύνδεση Χρήστη').first);
      await tester.pumpAndSettle();

      expect(find.text('Σύνδεση Χρήστη — Dr. Panos'), findsOneWidget);
      expect(find.text('Τρέχουσα κάρτα: Panos Auto'), findsOneWidget);
      await tester.tap(find.widgetWithText(TextButton, 'Ακύρωση'));
      await tester.pumpAndSettle();
    },
  );
}
