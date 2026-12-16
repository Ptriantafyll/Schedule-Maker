import 'package:flutter/material.dart';
import 'package:flutter_test/flutter_test.dart';
import 'package:frontend/features/schedule/presentation/widgets/requests_placeholder_view.dart';
import 'package:frontend/l10n/l10n.dart';

void main() {
  testWidgets('RequestsPlaceholderView renders heading, description, and upcoming capabilities', (
    tester,
  ) async {
    await tester.pumpWidget(
      const MaterialApp(
        home: Scaffold(body: RequestsPlaceholderView()),
      ),
    );
    await tester.pumpAndSettle();

    expect(find.text('Shift Requests'), findsOneWidget);
    expect(find.textContaining('Unavailability & Shift-Swap'), findsOneWidget);
    expect(find.text('Mark unavailable dates'), findsOneWidget);
    expect(find.text('Propose shift swaps'), findsOneWidget);
    expect(find.text('Track admin approval'), findsOneWidget);

    await tester.pumpWidget(
      const MaterialApp(
        locale: Locale('el'),
        localizationsDelegates: AppLocalizations.localizationsDelegates,
        supportedLocales: AppLocalizations.supportedLocales,
        home: Scaffold(body: RequestsPlaceholderView()),
      ),
    );
    await tester.pumpAndSettle();

    expect(find.text('Αιτήματα Βαρδιών'), findsOneWidget);
    expect(
      find.textContaining('Μη Διαθεσιμότητα & Ανταλλαγές Βαρδιών'),
      findsOneWidget,
    );
    expect(find.text('Δήλωση μη διαθέσιμων ημερομηνιών'), findsOneWidget);
    expect(find.text('Πρόταση ανταλλαγής βαρδιών'), findsOneWidget);
    expect(find.text('Παρακολούθηση έγκρισης διαχειριστή'), findsOneWidget);
  });
}
