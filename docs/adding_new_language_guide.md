# Guide: Adding Support for a New Language

This guide lists the exact steps required to add a new UI language (for example, French `fr` or German `de`) to the Flutter frontend (`frontend/`).

Because Flutter's `flutter_localizations` and `gen-l10n` pipeline generates localization delegates and `AppLocalizations.supportedLocales` directly from `.arb` files, individual screens and widgets using `context.l10n` do **not** need changes when adding another language.

---

## Step 1: Create the New `.arb` Translation File

1. Copy [frontend/lib/l10n/app_en.arb](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/lib/l10n/app_en.arb) (the master template) to `frontend/lib/l10n/app_<code>.arb` (for example, `frontend/lib/l10n/app_fr.arb`).
   - Use standard ISO 639-1 language codes (`fr`, `de`, `es`, `it`, etc.).
2. Update `"@@locale"` at the top of the new file to match the new code (e.g., `"@@locale": "fr"`).
3. Translate every value in the JSON file:
   - Keep **all key names identical** to `app_en.arb`.
   - Keep placeholder tokens like `{count}`, `{days}`, `{name}`, `{date}` intact inside translated strings, and preserve any ICU plural syntax where used.
   - Keep valid JSON formatting (double quotes only, no comments, no trailing comma after the last entry).

---

## Step 2: Regenerate `AppLocalizations`

Run inside `frontend/`:

```powershell
flutter gen-l10n
```

This reads [frontend/l10n.yaml](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/l10n.yaml) and updates:
- [frontend/lib/l10n/app_localizations.dart](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/lib/l10n/app_localizations.dart) (`supportedLocales` and `localizationsDelegates`)
- A new generated class file (`app_localizations_<code>.dart`)

Never hand-edit generated `app_localizations*.dart` files—always edit `.arb` files and re-run `flutter gen-l10n`.

---

## Step 3: Allow the Language Code in `LocaleNotifier`

Open [frontend/lib/core/localization/locale_provider.dart](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/lib/core/localization/locale_provider.dart):

- Add the new code to `LocaleNotifier._supportedCodes` (e.g. `{'en', 'el', 'fr'}`), **or** derive `_supportedCodes` directly from `AppLocalizations.supportedLocales` so future languages are accepted automatically without editing this file again:
  - Example rule: `{for (final l in AppLocalizations.supportedLocales) l.languageCode}`.
- Without this update, `LocaleNotifier` ignores the new code on restore and `setLocale(...)` returns early.

---

## Step 4: Update Device-Locale Resolution in `main.dart`

Open [frontend/lib/main.dart](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/lib/main.dart) and update `MaterialApp.localeResolutionCallback`:

- Replace the hardcoded `deviceLocale?.languageCode == 'el'` check with a lookup against `supportedLocales` (`AppLocalizations.supportedLocales`), returning the matching `Locale(languageCode)` if found and falling back to `const Locale('en')` otherwise.
- This ensures OS/browser regional variants (such as `fr_FR` or `fr_CA`) automatically resolve to `Locale('fr')`.

---

## Step 5: Expose the New Option in the Language Switcher UI

Once `LanguageSelector` (`frontend/lib/shared/widgets/language_selector.dart`, planned in [chunk_2_shell_and_auth.md](file:///C:/Users/ptria/source/repos/Schedule-Maker/docs/language_selection/chunk_2_shell_and_auth.md)) is in place:

1. Add a short label key for the language selector (for example `"frenchShort": "FR"`) in `app_en.arb` and every other `.arb` file, then re-run `flutter gen-l10n`.
2. Add the new option entry (`code`, ISO country code for `country_flags`, `shortLabel`, and native name) to `LanguageSelector`'s options list—because `LanguageSelector` opens a modal dialog (`AlertDialog` list), extra languages appear inside the scrollable modal without crowding mobile headers or the drawer.

---

## Step 6: Check Date Formatting, Layout & Tests

1. **Dates & `intl`**: Confirm calendar/date formatters use `Localizations.localeOf(context).toLanguageTag()` rather than checking `'el'` explicitly, and verify weekday arrays use `localizedWeekdayLabels(context.l10n)` from [l10n.dart](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/lib/l10n/l10n.dart).
2. **Right-to-Left (RTL) languages** *(only if adding `ar`, `he`, etc.)*: Review directional icons and paddings (`EdgeInsetsDirectional`) before shipping.
3. **Tests**:
   - Extend [locale_provider_test.dart](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/test/core/localization/locale_provider_test.dart) to verify restoring and saving the new code.
   - Extend [widget_test.dart](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/test/widget_test.dart) to verify `MaterialApp` resolves and switches to `Locale('<code>')`.
   - Test tight screens (`LoginScreen`, `SignupScreen`, `RosterManagementScreen`, `PublishedScheduleView`) at `360px` width for long translated strings.
4. **Verify**: Run inside `frontend/`:
   ```powershell
   flutter gen-l10n
   flutter analyze
   flutter test -j 1
   ```
