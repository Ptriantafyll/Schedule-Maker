import 'package:flutter/material.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:flutter_test/flutter_test.dart';
import 'package:frontend/core/localization/locale_provider.dart';
import 'package:frontend/features/auth/data/repositories/auth_repository.dart';
import 'package:frontend/features/auth/domain/models/user.dart';
import 'package:frontend/features/auth/presentation/widgets/auth_gate.dart';
import 'package:frontend/l10n/l10n.dart';
import 'package:frontend/main.dart';
import 'package:frontend/theme/app_theme.dart';

class _FakeLocaleStorage implements LocaleStorage {
  @override
  Future<void> clearLanguageCode() async {}

  @override
  Future<String?> readLanguageCode() async => null;

  @override
  Future<void> saveLanguageCode(String code) async {}
}

class _FakeAuthRepository implements AuthRepository {
  @override
  Future<User> login({required String email, required String password}) =>
      throw UnimplementedError();

  @override
  Future<void> logout() async {}

  @override
  Future<User?> restoreSession() async => null;

  @override
  Future<User> signup({
    required String invitationToken,
    required String firstName,
    required String lastName,
    required String email,
    required String password,
  }) =>
      throw UnimplementedError();
}

void main() {
  testWidgets('App smoke test renders login screen', (tester) async {
    await tester.pumpWidget(
      ProviderScope(
        overrides: [
          authRepositoryProvider.overrideWithValue(_FakeAuthRepository()),
        ],
        child: const App(),
      ),
    );
    await tester.pumpAndSettle();

    expect(find.text('MedShift'), findsOneWidget);
    expect(find.byType(MaterialApp), findsOneWidget);
  });

  testWidgets('App updates MaterialApp.themeMode and locale when providers change', (
    tester,
  ) async {
    final container = ProviderContainer(
      overrides: [
        authRepositoryProvider.overrideWithValue(_FakeAuthRepository()),
        localeStorageProvider.overrideWithValue(_FakeLocaleStorage()),
      ],
    );
    addTearDown(container.dispose);

    await tester.pumpWidget(
      UncontrolledProviderScope(container: container, child: const App()),
    );
    await tester.pumpAndSettle();

    final initialApp = tester.widget<MaterialApp>(find.byType(MaterialApp));
    expect(initialApp.themeMode, ThemeMode.system);
    expect(initialApp.locale, isNull);
    expect(
      initialApp.supportedLocales,
      containsAll(const [Locale('en'), Locale('el')]),
    );
    expect(
      initialApp.localeResolutionCallback?.call(
        const Locale('el', 'GR'),
        initialApp.supportedLocales,
      ),
      const Locale('el'),
    );
    expect(
      initialApp.localeResolutionCallback?.call(
        const Locale('fr'),
        initialApp.supportedLocales,
      ),
      const Locale('en'),
    );

    final initialCtx = tester.element(find.byType(AuthGate));
    expect(Localizations.localeOf(initialCtx), const Locale('en'));
    expect(initialCtx.l10n.language, 'Language');

    await container
        .read(localeProvider.notifier)
        .setLocale(const Locale('el'));
    await tester.pumpAndSettle();

    expect(
      tester.widget<MaterialApp>(find.byType(MaterialApp)).locale,
      const Locale('el'),
    );
    final elCtx = tester.element(find.byType(AuthGate));
    expect(Localizations.localeOf(elCtx), const Locale('el'));
    expect(elCtx.l10n.language, 'Γλώσσα');
    expect(localizedWeekdayLabels(elCtx.l10n), const [
      'Δευ',
      'Τρί',
      'Τετ',
      'Πέμ',
      'Παρ',
      'Σάβ',
      'Κυρ',
    ]);

    container.read(themeModeProvider.notifier).setMode(ThemeMode.dark);
    await tester.pumpAndSettle();
    expect(
      tester.widget<MaterialApp>(find.byType(MaterialApp)).themeMode,
      ThemeMode.dark,
    );

    container.read(themeModeProvider.notifier).setMode(ThemeMode.light);
    await tester.pumpAndSettle();
    expect(
      tester.widget<MaterialApp>(find.byType(MaterialApp)).themeMode,
      ThemeMode.light,
    );
  });

  testWidgets('context.l10n falls back to English in bare MaterialApp', (
    tester,
  ) async {
    await tester.pumpWidget(
      MaterialApp(
        home: Builder(
          builder: (context) => Column(
            children: [
              Text(context.l10n.language),
              Text(localizedWeekdayLabels(context.l10n).first),
            ],
          ),
        ),
      ),
    );

    expect(find.text('Language'), findsOneWidget);
    expect(find.text('Mon'), findsOneWidget);
  });
}
