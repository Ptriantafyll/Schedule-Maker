import 'package:flutter/material.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:flutter_secure_storage/flutter_secure_storage.dart';

final localeStorageProvider = Provider<LocaleStorage>((ref) {
  return LocaleStorage(const FlutterSecureStorage());
});

class LocaleStorage {
  LocaleStorage(this._storage);

  final FlutterSecureStorage _storage;
  static const _languageCodeKey = 'preferred_language_code';

  Future<String?> readLanguageCode() {
    return _storage.read(key: _languageCodeKey);
  }

  Future<void> saveLanguageCode(String code) async {
    if (code.isEmpty) {
      throw ArgumentError.value(code, 'code', 'Language code cannot be empty');
    }

    await _storage.write(key: _languageCodeKey, value: code);
  }

  Future<void> clearLanguageCode() async {
    await _storage.delete(key: _languageCodeKey);
  }
}

final localeProvider = NotifierProvider<LocaleNotifier, Locale?>(
  LocaleNotifier.new,
);

class LocaleNotifier extends Notifier<Locale?> {
  static const _supportedCodes = {'en', 'el'};
  bool _hasManualSelection = false;

  Future<void> _restoreSavedLocale() async {
    try {
      final code = await ref.read(localeStorageProvider).readLanguageCode();

      if (!ref.mounted || _hasManualSelection) return;
      if (code == null || !_supportedCodes.contains(code)) return;
      state = Locale(code);
    } catch (_) {
      // Ignore storage errors so startup falls back to the system locale.
    }
  }

  Future<void> setLocale(Locale locale) async {
    if (!_supportedCodes.contains(locale.languageCode)) return;

    _hasManualSelection = true;
    state = locale;

    try {
      await ref
          .read(localeStorageProvider)
          .saveLanguageCode(locale.languageCode);
    } catch (_) {
      // Keep the in-memory locale active even if persistence fails.
    }
  }

  @override
  Locale? build() {
    _hasManualSelection = false;

    _restoreSavedLocale();
    return null;
  }
}
