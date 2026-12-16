import 'package:country_flags/country_flags.dart';
import 'package:flutter/material.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:flutter_test/flutter_test.dart';
import 'package:frontend/core/localization/locale_provider.dart';
import 'package:frontend/l10n/l10n.dart';
import 'package:frontend/shared/widgets/language_selector.dart';

class _FakeLocaleStorage implements LocaleStorage {
  _FakeLocaleStorage([this.savedCode]);

  String? savedCode;

  @override
  Future<void> clearLanguageCode() async {
    savedCode = null;
  }

  @override
  Future<String?> readLanguageCode() async => savedCode;

  @override
  Future<void> saveLanguageCode(String code) async {
    savedCode = code;
  }
}

void main() {
  Widget buildSubject(_FakeLocaleStorage storage) {
    return ProviderScope(
      overrides: [localeStorageProvider.overrideWithValue(storage)],
      child: Consumer(
        builder: (context, ref, _) {
          return MaterialApp(
            locale: ref.watch(localeProvider),
            supportedLocales: AppLocalizations.supportedLocales,
            localizationsDelegates: AppLocalizations.localizationsDelegates,
            home: const Scaffold(body: Center(child: LanguageSelector())),
          );
        },
      ),
    );
  }

  group('LanguageSelector', () {
    testWidgets('shows active flag/code and opens modal to switch languages', (
      tester,
    ) async {
      final storage = _FakeLocaleStorage();

      await tester.pumpWidget(buildSubject(storage));
      await tester.pumpAndSettle();

      expect(find.text('EN'), findsOneWidget);
      expect(find.byType(CountryFlag), findsOneWidget);

      await tester.tap(find.byType(LanguageSelector));
      await tester.pumpAndSettle();

      expect(find.byType(AlertDialog), findsOneWidget);
      expect(find.byType(CountryFlag), findsNWidgets(3));
      expect(find.byIcon(Icons.check), findsOneWidget);

      await tester.tap(find.textContaining('ΕΛ'));
      await tester.pumpAndSettle();

      expect(find.byType(AlertDialog), findsNothing);
      expect(find.text('ΕΛ'), findsOneWidget);
      expect(storage.savedCode, 'el');
      expect(
        Localizations.localeOf(tester.element(find.byType(LanguageSelector))),
        const Locale('el'),
      );

      await tester.tap(find.byType(LanguageSelector));
      await tester.pumpAndSettle();
      await tester.tap(find.textContaining('EN'));
      await tester.pumpAndSettle();

      expect(find.text('EN'), findsOneWidget);
      expect(storage.savedCode, 'en');
    });

    testWidgets('initializes trigger from restored saved Greek locale', (
      tester,
    ) async {
      final storage = _FakeLocaleStorage('el');

      await tester.pumpWidget(buildSubject(storage));
      await tester.pumpAndSettle();

      expect(find.text('ΕΛ'), findsOneWidget);
      expect(find.byType(CountryFlag), findsOneWidget);
    });
  });
}
