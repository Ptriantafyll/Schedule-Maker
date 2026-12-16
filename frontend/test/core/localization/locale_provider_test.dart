import 'dart:async';

import 'package:flutter/material.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:flutter_test/flutter_test.dart';
import 'package:frontend/core/localization/locale_provider.dart';

class _FakeLocaleStorage implements LocaleStorage {
  String? savedCode;
  Completer<String?>? readGate;
  bool throwOnWrite = false;

  @override
  Future<String?> readLanguageCode() async {
    if (readGate != null) {
      return readGate!.future;
    }
    return savedCode;
  }

  @override
  Future<void> saveLanguageCode(String code) async {
    if (throwOnWrite) {
      throw Exception('storage unavailable');
    }
    savedCode = code;
  }

  @override
  Future<void> clearLanguageCode() async {
    savedCode = null;
  }
}

void main() {
  late _FakeLocaleStorage fakeStorage;

  ProviderContainer makeContainer() {
    final container = ProviderContainer(
      overrides: [localeStorageProvider.overrideWithValue(fakeStorage)],
    );
    addTearDown(container.dispose);
    return container;
  }

  setUp(() {
    fakeStorage = _FakeLocaleStorage();
  });

  group('localeProvider', () {
    test('defaults to null when storage has no saved language', () async {
      final container = makeContainer();

      expect(container.read(localeProvider), isNull);
      await Future<void>.delayed(Duration.zero);
      expect(container.read(localeProvider), isNull);
    });

    test('restores saved supported language code on startup', () async {
      fakeStorage.savedCode = 'el';
      final container = makeContainer();

      expect(container.read(localeProvider), isNull);
      await Future<void>.delayed(Duration.zero);

      expect(container.read(localeProvider), const Locale('el'));
    });

    test('ignores unsupported saved language code', () async {
      fakeStorage.savedCode = 'fr';
      final container = makeContainer();

      container.read(localeProvider);
      await Future<void>.delayed(Duration.zero);

      expect(container.read(localeProvider), isNull);
    });

    test('setLocale updates state and persists supported code', () async {
      final container = makeContainer();
      final notifier = container.read(localeProvider.notifier);

      await notifier.setLocale(const Locale('el'));

      expect(container.read(localeProvider), const Locale('el'));
      expect(fakeStorage.savedCode, 'el');
    });

    test('setLocale keeps state updated even if storage write fails', () async {
      fakeStorage.throwOnWrite = true;
      final container = makeContainer();
      final notifier = container.read(localeProvider.notifier);

      await notifier.setLocale(const Locale('el'));

      expect(container.read(localeProvider), const Locale('el'));
    });

    test('slow startup restore does not overwrite manual setLocale', () async {
      final gate = Completer<String?>();
      fakeStorage.readGate = gate;
      final container = makeContainer();
      final notifier = container.read(localeProvider.notifier);

      await notifier.setLocale(const Locale('en'));
      gate.complete('el');
      await Future<void>.delayed(Duration.zero);

      expect(container.read(localeProvider), const Locale('en'));
    });
  });
}
