// ignore: unused_import
import 'package:intl/intl.dart' as intl;
import 'app_localizations.dart';

// ignore_for_file: type=lint

/// The translations for Modern Greek (`el`).
class AppLocalizationsEl extends AppLocalizations {
  AppLocalizationsEl([String locale = 'el']) : super(locale);

  @override
  String get appTitle => 'ΕΥ-Ημερία';

  @override
  String get language => 'Γλώσσα';

  @override
  String get englishShort => 'EN';

  @override
  String get greekShort => 'ΕΛ';

  @override
  String get weekdayMon => 'Δευ';

  @override
  String get weekdayTue => 'Τρί';

  @override
  String get weekdayWed => 'Τετ';

  @override
  String get weekdayThu => 'Πέμ';

  @override
  String get weekdayFri => 'Παρ';

  @override
  String get weekdaySat => 'Σάβ';

  @override
  String get weekdaySun => 'Κυρ';

  @override
  String get roleSuperAdmin => 'Υπερδιαχειριστής';

  @override
  String get roleDepartmentAdmin => 'Διαχειριστής Τμήματος';

  @override
  String get roleDoctor => 'Ιατρός';

  @override
  String get roleViewer => 'Επισκέπτης';

  @override
  String get guest => 'Επισκέπτης';

  @override
  String get notSignedIn => 'Χωρίς σύνδεση';

  @override
  String get roleLabel => 'Ρόλος';

  @override
  String get darkMode => 'Σκούρο Θέμα';

  @override
  String get logOut => 'Αποσύνδεση';

  @override
  String get navDashboard => 'Αρχική';

  @override
  String get navSchedule => 'Πρόγραμμα';

  @override
  String get navRequests => 'Αιτήματα';

  @override
  String get navAdmin => 'Διαχείριση';

  @override
  String get brandTitle => 'ΕΥ-Ημερία';

  @override
  String get adminBrandTitle => 'ΕΥ-Ημερία admin';

  @override
  String get clinicalSchedulingSubtitle =>
      'Κλινικός Προγραμματισμός & Διαχείριση';

  @override
  String get emailLabel => 'Διεύθυνση Email';

  @override
  String get emailRequired => 'Απαιτείται διεύθυνση email';

  @override
  String get emailInvalid => 'Παρακαλώ εισάγετε έγκυρη διεύθυνση email';

  @override
  String get passwordLabel => 'Κωδικός Πρόσβασης';

  @override
  String get passwordRequired => 'Απαιτείται κωδικός πρόσβασης';

  @override
  String get staffLogin => 'Σύνδεση Προσωπικού';

  @override
  String get forgotPassword => 'Ξεχάσατε τον κωδικό;';

  @override
  String get passwordResetTitle => 'Επαναφορά Κωδικού';

  @override
  String get passwordResetComingSoon =>
      'Η επαναφορά κωδικού θα είναι διαθέσιμη σύντομα.';

  @override
  String get ok => 'Εντάξει';

  @override
  String get loginToDashboard => 'Είσοδος στο Σύστημα';

  @override
  String get newStaffMember => 'Νέο μέλος προσωπικού;';

  @override
  String get completeOnboarding => 'Εγγραφή';

  @override
  String get completeRegistration => 'Ολοκλήρωση Εγγραφής';

  @override
  String get invitationTokenLabel => 'Κωδικός Πρόσκλησης';

  @override
  String get invitationTokenRequired => 'Απαιτείται κωδικός πρόσκλησης';

  @override
  String get firstNameLabel => 'Όνομα';

  @override
  String get firstNameRequired => 'Απαιτείται όνομα';

  @override
  String get lastNameLabel => 'Επώνυμο';

  @override
  String get lastNameRequired => 'Απαιτείται επώνυμο';

  @override
  String get passwordMinLength => 'Τουλάχιστον 8 χαρακτήρες';

  @override
  String get activateAccount => 'Ενεργοποίηση Λογαριασμού';

  @override
  String get accountActivatedSuccess =>
      'Ο λογαριασμός ενεργοποιήθηκε! Παρακαλώ συνδεθείτε.';

  @override
  String get alreadyHaveAccount => 'Έχετε ήδη ενεργό λογαριασμό;';

  @override
  String get signInToDashboard => 'Σύνδεση στην Εφαρμογή';

  @override
  String get fallbackDashboardTitle => 'Πίνακας Ελέγχου';

  @override
  String authenticatedAs(String name) {
    return 'Συνδεδεμένος χρήστης: $name';
  }

  @override
  String get draft => 'Πρόχειρο';

  @override
  String get published => 'Δημοσιευμένο';

  @override
  String get selectTargetMonth => 'Επιλογή μήνα';

  @override
  String get heroDescription =>
      'Ο αλγόριθμος είναι έτοιμος με όλα τα αιτήματα προσωπικού, τις εγκρίσεις αδειών και τις απαιτήσεις κάλυψης. Η δημιουργία εκτελείται στο παρασκήνιο και ενημερώνεται αυτόματα.';

  @override
  String get generateSchedule => 'Δημιουργία Προγράμματος';

  @override
  String get manageRoster => 'Διαχείριση Δυναμικού';

  @override
  String get scheduleDueDate => 'Προθεσμία Προγράμματος';

  @override
  String daysLeftCount(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count Ημέρες Απομένουν',
      one: '1 Ημέρα Απομένει',
    );
    return '$_temp0';
  }

  @override
  String get pendingApprovals => 'Εκκρεμείς Εγκρίσεις';

  @override
  String get actionRequiredBeforeSolve =>
      'Απαιτείται ενέργεια πριν την επίλυση';

  @override
  String get staffPoolAndCapacity => 'Προσωπικό & Διαθεσιμότητα';

  @override
  String doctorsCountLabel(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count Ιατροί',
      one: '1 Ιατρός',
    );
    return '$_temp0';
  }

  @override
  String shiftsToAssignCount(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count Βάρδιες προς Ανάθεση',
      one: '1 Βάρδια προς Ανάθεση',
    );
    return '$_temp0';
  }

  @override
  String get coverageBottlenecks => 'Κρίσιμες Ημέρες Κάλυψης';

  @override
  String tightDaysCount(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count Απαιτητικές Ημέρες',
      one: '1 Απαιτητική Ημέρα',
    );
    return '$_temp0';
  }

  @override
  String previewRosterDiffFailed(String error) {
    return 'Αποτυχία προεπισκόπησης αλλαγών δυναμικού: $error';
  }

  @override
  String get saveScheduleDialogTitle => 'Αποθήκευση Προγράμματος';

  @override
  String get scheduleExportedSuccess => 'Το πρόγραμμα εξήχθη επιτυχώς';

  @override
  String get publishScheduleTitle => 'Δημοσίευση Προγράμματος';

  @override
  String publishScheduleConfirmMessage(String month) {
    return 'Είστε βέβαιοι ότι θέλετε να δημοσιεύσετε το πρόγραμμα για $month; Μετά τη δημοσίευση, οι βάρδιες θα είναι ορατές σε όλο το προσωπικό.';
  }

  @override
  String get cancel => 'Ακύρωση';

  @override
  String get publish => 'Δημοσίευση';

  @override
  String schedulePublishedForMonth(String month) {
    return 'Το πρόγραμμα για $month δημοσιεύτηκε επιτυχώς.';
  }

  @override
  String get currentRosterSourceLabel => 'τρέχον δυναμικό';

  @override
  String scheduleGeneratedFrom(String source) {
    return 'Το πρόγραμμα δημιουργήθηκε από $source';
  }

  @override
  String get dismissError => 'Απόρριψη σφάλματος';

  @override
  String get draftPreviewCanvas => 'Προεπισκόπηση Προσχεδίου';

  @override
  String get calendarViewTooltip => 'Προβολή Ημερολογίου';

  @override
  String get tableViewTooltip => 'Προβολή Πίνακα';

  @override
  String get draftScheduleGenerated => 'Δημιουργήθηκε Προσχέδιο Προγράμματος';

  @override
  String get awaitingGeneration => 'Αναμονή Δημιουργίας';

  @override
  String get awaitingGenerationSubtitle =>
      'Πατήστε \"Δημιουργία Προγράμματος\" παραπάνω ή εισάγετε ένα αρχείο Excel για βελτιστοποιημένες μηνιαίες εφημερίες.';

  @override
  String generatingScheduleInBackground(int elapsedSeconds) {
    return 'Δημιουργία προγράμματος στο παρασκήνιο... (παρήλθαν $elapsedSeconds δευτ.)';
  }

  @override
  String get oneTimeExportOnlyTooltip =>
      'Τα εφάπαξ προγράμματα Excel είναι μόνο για εξαγωγή';

  @override
  String get scheduleAlreadyPublishedTooltip =>
      'Το πρόγραμμα έχει ήδη δημοσιευτεί';

  @override
  String get exportToExcel => 'Εξαγωγή σε Excel';

  @override
  String get optimalSolverTooltip =>
      'Μαθηματικά βέλτιστο πρόγραμμα εντός των ορίων ανοχής του επιλυτή.';

  @override
  String get feasibleSolverTooltip =>
      'Έγκυρο πρόγραμμα που επιστράφηκε νωρίς λόγω χρονικού ορίου ή σταθεροποίησης λύσης.';

  @override
  String dutiesCount(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count Βάρδιες',
      one: '1 Βάρδια',
    );
    return '$_temp0';
  }

  @override
  String get noShiftAssignmentsFound => 'Δεν βρέθηκαν αναθέσεις βαρδιών';

  @override
  String get columnDate => 'Ημερομηνία';

  @override
  String get columnDay => 'Ημέρα';

  @override
  String get columnDoctor => 'Ιατρός';

  @override
  String get columnPosition => 'Θέση';

  @override
  String get columnShift => 'Βάρδια';

  @override
  String assignmentsForDate(String date) {
    return 'Βάρδιες για $date';
  }

  @override
  String get noShiftsForDate =>
      'Δεν έχουν ανατεθεί βάρδιες για αυτή την ημερομηνία';

  @override
  String assignmentSubtitle(String position, String shift) {
    return '$position • Βάρδια $shift';
  }

  @override
  String get selectGenerationMode => 'Επιλογή Τρόπου Δημιουργίας';

  @override
  String get currentDepartmentRoster => 'Τρέχον Δυναμικό Τμήματος';

  @override
  String get currentRosterDescription =>
      'Δημιουργία με τους ιατρούς της εφαρμογής και τις εγκεκριμένες μη διαθεσιμότητες.';

  @override
  String get importFromExcel => 'Εισαγωγή από Excel (.xlsx)';

  @override
  String get importFromExcelDescription =>
      'Μεταφόρτωση αρχείου με δυναμικό ιατρών και μη διαθεσιμότητες.';

  @override
  String get importScheduleWorkbook => 'Εισαγωγή Αρχείου Προγράμματος';

  @override
  String get excelUploadSubtitle =>
      'Επιλέξτε ένα αρχείο Excel (.xlsx) με το δυναμικό ιατρών και τις μη διαθεσιμότητες.';

  @override
  String get clickToSelectXlsx => 'Κάντε κλικ για επιλογή αρχείου .xlsx';

  @override
  String get syncRosterCheckboxTitle =>
      'Συγχρονισμός δυναμικού τμήματος με αυτό το αρχείο';

  @override
  String get syncRosterCheckboxSubtitle =>
      'Ενημερώνει το μόνιμο δυναμικό του τμήματος από αυτό το αρχείο. Αν δεν επιλεγεί, δημιουργείται εφάπαξ πρόγραμμα για εξαγωγή.';

  @override
  String get reconcileRosterChanges => 'Εναρμόνιση Αλλαγών Δυναμικού';

  @override
  String get reconcileRosterIntro =>
      'Εντοπίστηκαν διαφορές δυναμικού μεταξύ του αρχείου και της βάσης του τμήματος. Επιλέξτε πώς θα χειριστείτε κάθε ιατρό πριν τη δημιουργία του προγράμματος:';

  @override
  String get confirmAndGenerate => 'Επιβεβαίωση & Δημιουργία';

  @override
  String missingFromSpreadsheetCount(int count) {
    return 'Ελλείπουν από το Αρχείο ($count)';
  }

  @override
  String get missingDoctorsHelp =>
      'Αυτοί οι ιατροί υπάρχουν στη βάση του τμήματος αλλά δεν βρέθηκαν στο αρχείο. Επιλέξτε αν θα διατηρηθούν στο δυναμικό ή θα αφαιρεθούν.';

  @override
  String teamWithName(String teamName) {
    return 'Ομάδα $teamName';
  }

  @override
  String get teamless => 'Χωρίς ομάδα';

  @override
  String get keep => 'Διατήρηση';

  @override
  String get remove => 'Αφαίρεση';

  @override
  String newInSpreadsheetCount(int count) {
    return 'Νέοι στο Αρχείο ($count)';
  }

  @override
  String get newDoctorsHelp =>
      'Αυτοί οι ιατροί βρέθηκαν στο αρχείο αλλά δεν υπάρχουν ακόμη στο τμήμα σας. Επιλέξτε αν θα προστεθούν στο δυναμικό ή θα παραλειφθούν.';

  @override
  String get add => 'Προσθήκη';

  @override
  String get skip => 'Παράλειψη';

  @override
  String get departmentRoster => 'Δυναμικό Τμήματος';

  @override
  String get refreshRosterTooltip => 'Ανανέωση δυναμικού';

  @override
  String positionsCountLabel(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count Θέσεις',
      one: '1 Θέση',
    );
    return '$_temp0';
  }

  @override
  String shiftsCountLabel(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count Βάρδιες',
      one: '1 Βάρδια',
    );
    return '$_temp0';
  }

  @override
  String teamsCountLabel(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count Ομάδες',
      one: '1 Ομάδα',
    );
    return '$_temp0';
  }

  @override
  String get doctorsSectionTitle => 'Ιατροί';

  @override
  String get addDoctor => 'Προσθήκη Ιατρού';

  @override
  String get bulkInvite => 'Μαζική Πρόσκληση';

  @override
  String get noDoctorsAddedEmpty =>
      'Δεν έχουν προστεθεί ιατροί σε αυτό το τμήμα ακόμη.';

  @override
  String get positionsAndShiftsSectionTitle => 'Θέσεις & Βάρδιες';

  @override
  String get addPosition => 'Προσθήκη Θέσης';

  @override
  String get noPositionsAddedEmpty =>
      'Προσθέστε μια θέση για να ορίσετε βάρδιες και ημέρες εφημερίας.';

  @override
  String get teamsSectionTitle => 'Ομάδες';

  @override
  String get addTeam => 'Προσθήκη Ομάδας';

  @override
  String get noTeamsAddedEmpty =>
      'Δεν υπάρχουν ομάδες ακόμη. Οι ιατροί χωρίς ομάδα προγραμματίζονται μεμονωμένα.';

  @override
  String get activeAccount => 'Ενεργός Λογαριασμός';

  @override
  String get invitePending => 'Εκκρεμής Πρόσκληση';

  @override
  String get revoke => 'Ανάκληση';

  @override
  String get noAccount => 'Χωρίς Λογαριασμό';

  @override
  String get invite => 'Πρόσκληση';

  @override
  String get linkUser => 'Σύνδεση Χρήστη';

  @override
  String bulkInviteUsedLabel(int used, int max) {
    return 'Μαζική Πρόσκληση: $used/$max χρησιμοποιήθηκαν';
  }

  @override
  String get revokeBulkInvitationTooltip => 'Ανάκληση μαζικής πρόσκλησης';

  @override
  String get noTeam => 'Χωρίς Ομάδα';

  @override
  String get noPositionsAssigned => 'Χωρίς ανατεθειμένες θέσεις';

  @override
  String get datesButton => 'Ημερομηνίες';

  @override
  String get noShiftsConfigured => 'Δεν έχουν οριστεί βάρδιες';

  @override
  String shiftDoctorsLabel(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count ιατροί',
      one: '1 ιατρός',
    );
    return '$_temp0';
  }

  @override
  String get dayOffSuffix => ' · Ρεπό';

  @override
  String get addShift => 'Προσθήκη Βάρδιας';

  @override
  String teamDoctorsCount(int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count ιατροί',
      one: '1 ιατρός',
    );
    return '$_temp0';
  }

  @override
  String editNameTooltip(String name) {
    return 'Επεξεργασία $name';
  }

  @override
  String deleteNameTooltip(String name) {
    return 'Διαγραφή $name';
  }

  @override
  String renameNameTooltip(String name) {
    return 'Μετονομασία $name';
  }

  @override
  String teamDoctorsModalTitle(String teamName) {
    return '$teamName — Ιατροί';
  }

  @override
  String get teamCreated => 'Η ομάδα δημιουργήθηκε.';

  @override
  String get teamUpdated => 'Η ομάδα ενημερώθηκε.';

  @override
  String get teamDeleted => 'Η ομάδα διαγράφηκε.';

  @override
  String get positionCreated => 'Η θέση δημιουργήθηκε.';

  @override
  String get positionUpdated => 'Η θέση ενημερώθηκε.';

  @override
  String get positionDeleted => 'Η θέση διαγράφηκε.';

  @override
  String get shiftCreated => 'Η βάρδια δημιουργήθηκε.';

  @override
  String get shiftUpdated => 'Η βάρδια ενημερώθηκε.';

  @override
  String get shiftDeleted => 'Η βάρδια διαγράφηκε.';

  @override
  String get doctorAdded => 'Ο ιατρός προστέθηκε.';

  @override
  String get doctorUpdated => 'Ο ιατρός ενημερώθηκε.';

  @override
  String get doctorRemoved => 'Ο ιατρός αφαιρέθηκε.';

  @override
  String get invitationRevoked => 'Η πρόσκληση ανακλήθηκε.';

  @override
  String get accountLinked => 'Ο λογαριασμός συνδέθηκε.';

  @override
  String get removeDoctorTitle => 'Αφαίρεση Ιατρού';

  @override
  String removeDoctorConfirmMessage(String name) {
    return 'Αφαίρεση του/της \"$name\" από το δυναμικό του τμήματος; Τυχόν συνδεδεμένος λογαριασμός χρήστη παραμένει ενεργός.';
  }

  @override
  String get deletePositionTitle => 'Διαγραφή Θέσης';

  @override
  String deletePositionConfirmMessage(String name) {
    return 'Διαγραφή της θέσης \"$name\"; Θα διαγραφούν επίσης οι βάρδιες, οι συνδέσεις επιλεξιμότητας ιατρών και οι μελλοντικές προαναθέσεις.';
  }

  @override
  String get deleteShiftTitle => 'Διαγραφή Βάρδιας';

  @override
  String deleteShiftConfirmMessage(String name) {
    return 'Διαγραφή της βάρδιας \"$name\"; Θα αφαιρεθούν επίσης οι μελλοντικές προαναθέσεις για αυτή τη βάρδια.';
  }

  @override
  String get deleteTeamTitle => 'Διαγραφή Ομάδας';

  @override
  String deleteTeamConfirmMessage(String name) {
    return 'Διαγραφή της ομάδας \"$name\"; Οι ενταγμένοι ιατροί θα παραμείνουν ενεργοί χωρίς ομάδα.';
  }

  @override
  String get save => 'Αποθήκευση';

  @override
  String get delete => 'Διαγραφή';

  @override
  String get close => 'Κλείσιμο';

  @override
  String get done => 'Ολοκλήρωση';

  @override
  String get fieldRequired => 'Υποχρεωτικό';

  @override
  String get renameTeam => 'Μετονομασία Ομάδας';

  @override
  String get teamNameLabel => 'Όνομα Ομάδας';

  @override
  String get teamNameHint => 'π.χ. Καρδιολογικό Α\'';

  @override
  String get teamDoctorsTitle => 'Ιατροί Ομάδας';

  @override
  String get editTeamDoctors => 'Επεξεργασία Ιατρών Ομάδας';

  @override
  String get editPosition => 'Επεξεργασία Θέσης';

  @override
  String get positionNameLabel => 'Όνομα Θέσης';

  @override
  String get positionNameHint => 'π.χ. Τμήμα Επειγόντων';

  @override
  String get activeDutyDays => 'Ενεργές Ημέρες Εφημερίας';

  @override
  String get selectAtLeastOneDutyDay =>
      'Επιλέξτε τουλάχιστον μία ημέρα εφημερίας.';

  @override
  String get eligibleDoctorsTitle => 'Επιλέξιμοι Ιατροί';

  @override
  String get editEligibleDoctors => 'Επεξεργασία Επιλέξιμων Ιατρών';

  @override
  String get noDoctorsInRosterYet => 'Δεν υπάρχουν ιατροί στο δυναμικό ακόμη.';

  @override
  String get editShift => 'Επεξεργασία Βάρδιας';

  @override
  String get shiftNameLabel => 'Όνομα Βάρδιας';

  @override
  String get shiftNameHint => 'π.χ. Νυχτερινή';

  @override
  String get doctorsPerShiftLabel => 'Ιατροί ανά Βάρδια';

  @override
  String get enterWholeNumberMinOne => 'Εισάγετε ακέραιο αριθμό >= 1';

  @override
  String get grantsDayOff => 'Δίνει Ρεπό';

  @override
  String get grantsDayOffSubtitle => 'Ο ιατρός παίρνει ρεπό την επόμενη ημέρα';

  @override
  String get editDoctor => 'Επεξεργασία Ιατρού';

  @override
  String get doctorNameLabel => 'Όνομα Ιατρού';

  @override
  String get doctorNameHint => 'π.χ. Δρ. Πάνος';

  @override
  String get teamFieldLabel => 'Ομάδα';

  @override
  String get trainee => 'Εκπαιδευόμενος';

  @override
  String get traineeSubtitle => 'Δεν εκτελεί εφημερίες χωρίς κάποιον έμπειρο';

  @override
  String get eligiblePositionsLabel => 'Επιλέξιμες Θέσεις';

  @override
  String get createPositionsFirstHint =>
      'Δημιουργήστε πρώτα θέσεις για να αναθέσετε επιλεξιμότητα.';

  @override
  String scheduleDatesTitle(String name) {
    return 'Ημερομηνίες Προγράμματος — $name';
  }

  @override
  String get unavailableDates => 'Μη Διαθέσιμες Ημερομηνίες';

  @override
  String get selectUnavailableDates => 'Επιλογή Μη Διαθέσιμων Ημερομηνιών';

  @override
  String get addDates => 'Προσθήκη Ημερομηνιών';

  @override
  String get noUnavailableDates => 'Δεν υπάρχουν μη διαθέσιμες ημερομηνίες.';

  @override
  String removeUnavailabilityTooltip(String date) {
    return 'Αφαίρεση μη διαθεσιμότητας $date';
  }

  @override
  String get preAssignments => 'Προαναθέσεις';

  @override
  String get selectPreAssignmentDates => 'Επιλογή Ημερομηνιών Προανάθεσης';

  @override
  String get assignDates => 'Ανάθεση Ημερομηνιών';

  @override
  String get noPreAssignments => 'Δεν υπάρχουν προαναθέσεις.';

  @override
  String removePreAssignmentTooltip(String date) {
    return 'Αφαίρεση προανάθεσης $date';
  }

  @override
  String get previousMonthTooltip => 'Προηγούμενος μήνας';

  @override
  String get nextMonthTooltip => 'Επόμενος μήνας';

  @override
  String addCountButton(int count) {
    return 'Προσθήκη ($count)';
  }

  @override
  String get bulkStaffInvite => 'Μαζική Πρόσκληση Προσωπικού';

  @override
  String get numberOfDoctorsLabel => 'Αριθμός Ιατρών (1–100)';

  @override
  String get enterNumberBetween1And100 => 'Εισάγετε αριθμό από 1 έως 100';

  @override
  String get generate => 'Δημιουργία';

  @override
  String get invitationTokenCopied => 'Ο κωδικός πρόσκλησης αντιγράφηκε.';

  @override
  String get singleUseInvitation => 'Πρόσκληση μίας χρήσης';

  @override
  String singleUseInvitationFor(String name) {
    return 'Πρόσκληση μίας χρήσης για $name';
  }

  @override
  String bulkInvitationUses(int count) {
    return 'Μαζική πρόσκληση · $count χρήσεις';
  }

  @override
  String get staffInvitationCreated => 'Η Πρόσκληση Δημιουργήθηκε';

  @override
  String get saveOrCopyTokenHint =>
      'Αποθηκεύστε ή αντιγράψτε αυτόν τον κωδικό τώρα — εμφανίζεται μόνο μία φορά.';

  @override
  String get copyToken => 'Αντιγραφή Κωδικού';

  @override
  String linkUserTitle(String name) {
    return 'Σύνδεση Χρήστη — $name';
  }

  @override
  String get noRegisteredDoctorAccounts =>
      'Δεν βρέθηκαν εγγεγραμμένοι λογαριασμοί ιατρών.';

  @override
  String currentlyOnDoctorCard(String name) {
    return 'Τρέχουσα κάρτα: $name';
  }

  @override
  String get awaitingPublication => 'Αναμονή Δημοσίευσης';

  @override
  String get currentMonth => 'Τρέχων Μήνας';

  @override
  String get retry => 'Επανάληψη';

  @override
  String get weekendBadge => 'Σαβ/Κυρ';

  @override
  String get assignedDoctorFallback => 'Ανατεθειμένος Ιατρός';

  @override
  String get departmentRequiredDashboardNotice =>
      'Επιλέξτε ή διαχειριστείτε ένα τμήμα για να δείτε τα στατιστικά του προγράμματος.';

  @override
  String get totalDuties => 'Συνολικές Εφημερίες';

  @override
  String get weekendDuties => 'Εφημερίες Σαβ/Κυρ';

  @override
  String get nextShift => 'Επόμενη Βάρδια';

  @override
  String get noUpcomingShiftsScheduled => 'Δεν υπάρχουν προσεχείς βάρδιες';

  @override
  String get assignedDuty => 'Ανατεθειμένη Βάρδια';

  @override
  String get countdownToday => 'Σήμερα';

  @override
  String get countdownTomorrow => 'Αύριο';

  @override
  String countdownInDays(int days) {
    return 'Σε $days ημέρες';
  }

  @override
  String get teamAndPositions => 'Ομάδα & Θέσεις';

  @override
  String teamWithPrefix(String teamName) {
    return 'Ομάδα: $teamName';
  }

  @override
  String get unassignedTeam => 'Χωρίς ανάθεση';

  @override
  String get noEligiblePositionsAssigned =>
      'Δεν έχουν ανατεθεί επιλέξιμες θέσεις';

  @override
  String get upcomingShifts => 'Προσεχείς Βάρδιες';

  @override
  String get upcomingShiftsEmptyHint =>
      'Οι προσεχείς βάρδιές σας για αυτόν τον μήνα θα εμφανιστούν εδώ μόλις δημοσιευτεί το πρόγραμμα.';

  @override
  String get viewFullSchedule => 'Προβολή Πλήρους Προγράμματος';

  @override
  String get totalMonthlyDuties => 'Συνολικές Εφημερίες Μήνα';

  @override
  String get rosterHeadcount => 'Δύναμη Προσωπικού';

  @override
  String get todayOnDuty => 'Σήμερα σε Εφημερία';

  @override
  String get noShiftsScheduledToday =>
      'Δεν υπάρχουν προγραμματισμένες βάρδιες για σήμερα.';

  @override
  String get departmentRequiredScheduleNotice =>
      'Επιλέξτε ή διαχειριστείτε ένα τμήμα για να δείτε τα δημοσιευμένα προγράμματα.';

  @override
  String get allShifts => 'Όλες οι Βάρδιες';

  @override
  String get myShifts => 'Οι Βάρδιές μου';

  @override
  String get noPublishedSchedule => 'Δεν Υπάρχει Δημοσιευμένο Πρόγραμμα';

  @override
  String get thisMonthFallback => 'αυτόν τον μήνα';

  @override
  String noPublishedScheduleForMonth(String month) {
    return 'Δεν έχει δημοσιευτεί ακόμη πρόγραμμα για $month.';
  }

  @override
  String get noShiftsScheduled => 'Δεν Υπάρχουν Βάρδιες';

  @override
  String noPersonalShiftsForMonth(String month) {
    return 'Δεν βρέθηκαν προσωπικές βάρδιες για $month.';
  }

  @override
  String noAssignmentsForMonth(String month) {
    return 'Δεν βρέθηκαν αναθέσεις για $month.';
  }

  @override
  String get showAllShifts => 'Εμφάνιση Όλων των Βαρδιών';

  @override
  String get myMonthlyShifts => 'Οι Μηνιαίες Βάρδιές μου';

  @override
  String get monthlyShifts => 'Μηνιαίες Βάρδιες';

  @override
  String get selectPublishedMonthTooltip => 'Επιλογή δημοσιευμένου μήνα';

  @override
  String calendarDaySemanticsLabel(String date, int count) {
    String _temp0 = intl.Intl.pluralLogic(
      count,
      locale: localeName,
      other: '$count βάρδιες',
      one: '1 βάρδια',
    );
    return '$date, $_temp0';
  }

  @override
  String shiftsOnDate(String date) {
    return 'Βάρδιες στις $date';
  }

  @override
  String get noShiftsAssignedForDate =>
      'Δεν έχουν ανατεθεί βάρδιες για αυτή την ημερομηνία.';

  @override
  String get shiftRequestsTitle => 'Αιτήματα Βαρδιών';

  @override
  String get shiftRequestsComingSoon =>
      'Τα αιτήματα Μη Διαθεσιμότητα & Ανταλλαγές Βαρδιών θα είναι διαθέσιμα στην επόμενη ενημέρωση.';

  @override
  String get markUnavailableDates => 'Δήλωση μη διαθέσιμων ημερομηνιών';

  @override
  String get proposeShiftSwaps => 'Πρόταση ανταλλαγής βαρδιών';

  @override
  String get trackAdminApproval => 'Παρακολούθηση έγκρισης διαχειριστή';
}
