import 'package:flutter/material.dart';
import 'package:flutter_test/flutter_test.dart';
import 'package:frontend/features/schedule/presentation/widgets/requests_placeholder_view.dart';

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
  });
}
