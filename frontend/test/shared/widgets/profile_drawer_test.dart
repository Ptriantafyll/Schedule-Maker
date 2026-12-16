import 'package:flutter/material.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:flutter_test/flutter_test.dart';
import 'package:frontend/core/localization/locale_provider.dart';
import 'package:frontend/features/auth/data/repositories/auth_repository.dart';
import 'package:frontend/features/auth/domain/models/user.dart';
import 'package:frontend/features/auth/domain/models/user_role.dart';
import 'package:frontend/features/auth/domain/state/auth_state.dart';
import 'package:frontend/features/auth/presentation/controllers/auth_controller.dart';
import 'package:frontend/l10n/l10n.dart';
import 'package:frontend/shared/widgets/language_selector.dart';
import 'package:frontend/shared/widgets/profile_drawer.dart';
import 'package:frontend/theme/app_theme.dart';

class _FakeLocaleStorage implements LocaleStorage {
  @override
  Future<void> clearLanguageCode() async {}

  @override
  Future<String?> readLanguageCode() async => null;

  @override
  Future<void> saveLanguageCode(String code) async {}
}

class FakeAuthRepository implements AuthRepository {
  int logoutCallCount = 0;

  @override
  Future<User> login({required String email, required String password}) {
    throw UnimplementedError();
  }

  @override
  Future<User> signup({
    required String invitationToken,
    required String firstName,
    required String lastName,
    required String email,
    required String password,
  }) {
    throw UnimplementedError();
  }

  @override
  Future<void> logout() async {
    logoutCallCount++;
  }

  @override
  Future<User?> restoreSession() async => null;
}

void main() {
  late FakeAuthRepository fakeRepository;

  const testUser = User(
    id: 'user-1',
    email: 'admin@hospital.org',
    fullName: 'System Administrator',
    role: UserRole.superAdmin,
  );

  setUp(() {
    fakeRepository = FakeAuthRepository();
  });

  Widget createWidgetUnderTest({User? user, Locale? locale}) {
    return ProviderScope(
      overrides: [
        authRepositoryProvider.overrideWithValue(fakeRepository),
        localeStorageProvider.overrideWithValue(_FakeLocaleStorage()),
        if (user != null)
          currentUserProvider.overrideWithValue(user)
        else
          currentUserProvider.overrideWithValue(null),
      ],
      child: MaterialApp(
        locale: locale,
        supportedLocales: AppLocalizations.supportedLocales,
        localizationsDelegates: AppLocalizations.localizationsDelegates,
        home: const Scaffold(
          body: ProfileDrawer(),
        ),
      ),
    );
  }

  group('ProfileDrawer Widget Tests', () {
    testWidgets('renders user full name, email, and role display name', (tester) async {
      await tester.pumpWidget(createWidgetUnderTest(user: testUser));
      await tester.pumpAndSettle();

      expect(find.text('System Administrator'), findsOneWidget);
      expect(find.text('admin@hospital.org'), findsOneWidget);
      expect(find.text('Super Admin'), findsOneWidget);
      expect(find.byType(LanguageSelector), findsOneWidget);

      await tester.pumpWidget(
        createWidgetUnderTest(user: testUser, locale: const Locale('el')),
      );
      await tester.pumpAndSettle();

      expect(find.text('Ρόλος'), findsOneWidget);
      expect(find.text('Υπερδιαχειριστής'), findsOneWidget);
      expect(find.text('Σκούρο Θέμα'), findsOneWidget);
      expect(find.text('Γλώσσα'), findsOneWidget);
      expect(find.text('Αποσύνδεση'), findsOneWidget);
    });

    testWidgets('renders fallback guest title when user is null', (tester) async {
      await tester.pumpWidget(createWidgetUnderTest(user: null));
      await tester.pumpAndSettle();

      expect(find.text('Guest'), findsOneWidget);
      expect(find.text('Not signed in'), findsOneWidget);

      await tester.pumpWidget(
        createWidgetUnderTest(user: null, locale: const Locale('el')),
      );
      await tester.pumpAndSettle();

      expect(find.text('Επισκέπτης'), findsOneWidget);
      expect(find.text('Χωρίς σύνδεση'), findsOneWidget);
    });

    testWidgets('tapping Log Out triggers authController logout', (tester) async {
      await tester.pumpWidget(
        ProviderScope(
          overrides: [
            authRepositoryProvider.overrideWithValue(fakeRepository),
            currentUserProvider.overrideWithValue(testUser),
            authControllerProvider.overrideWith(() => _TestAuthController(testUser, fakeRepository)),
          ],
          child: const MaterialApp(
            home: Scaffold(
              body: ProfileDrawer(),
            ),
          ),
        ),
      );
      await tester.pumpAndSettle();

      final logoutBtn = find.text('Log Out');
      expect(logoutBtn, findsOneWidget);

      await tester.ensureVisible(logoutBtn);
      await tester.tap(logoutBtn);
      await tester.pumpAndSettle();

      expect(fakeRepository.logoutCallCount, equals(1));
    });

    testWidgets('toggling Dark Mode switch updates themeModeProvider', (tester) async {
      final container = ProviderContainer(
        overrides: [
          authRepositoryProvider.overrideWithValue(fakeRepository),
          currentUserProvider.overrideWithValue(testUser),
        ],
      );
      addTearDown(container.dispose);

      await tester.pumpWidget(
        UncontrolledProviderScope(
          container: container,
          child: const MaterialApp(
            home: Scaffold(
              body: ProfileDrawer(),
            ),
          ),
        ),
      );
      await tester.pumpAndSettle();

      expect(find.text('Dark Mode'), findsOneWidget);
      await tester.tap(find.byType(SwitchListTile));
      await tester.pumpAndSettle();
      expect(container.read(themeModeProvider), ThemeMode.dark);

      await tester.tap(find.byType(SwitchListTile));
      await tester.pumpAndSettle();
      expect(container.read(themeModeProvider), ThemeMode.light);
    });
  });
}

class _TestAuthController extends AuthController {
  _TestAuthController(this._initialUser, this._repository);

  final User _initialUser;
  final FakeAuthRepository _repository;

  @override
  Future<AuthState> build() async {
    return AuthStateAuthenticated(_initialUser);
  }

  @override
  Future<void> logout() async {
    await _repository.logout();
    state = const AsyncValue.data(AuthStateUnauthenticated());
  }
}
