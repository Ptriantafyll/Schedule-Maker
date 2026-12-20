# Frontend Localization Developer Guide

This guide documents the day-to-day workflow for localizing Flutter UI features in `frontend/` using Flutter's `flutter_localizations` and `gen-l10n` pipeline.

For adding an entirely **new language** (such as French `fr` or German `de`), see [adding_new_language_guide.md](file:///C:/Users/ptria/source/repos/Schedule-Maker/docs/adding_new_language_guide.md).

---

## Architecture Overview

| File | Responsibility |
| :--- | :--- |
| [frontend/l10n.yaml](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/l10n.yaml) | Configures `arb-dir: lib/l10n`, template [app_en.arb](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/lib/l10n/app_en.arb), and generated `app_localizations.dart`. |
| [frontend/lib/l10n/app_en.arb](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/lib/l10n/app_en.arb) | Master English message catalog and `@key` placeholder metadata. |
| [frontend/lib/l10n/app_el.arb](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/lib/l10n/app_el.arb) | Greek translation catalog (manual hospital/scheduling terminology). |
| [frontend/lib/l10n/l10n.dart](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/lib/l10n/l10n.dart) | Re-exports generated `AppLocalizations`, defines `BuildContext.l10n` (`AppLocalizations.of(this) ?? AppLocalizationsEn()` fallback), and exposes `localizedWeekdayLabels(AppLocalizations l10n)`. |
| [frontend/lib/core/localization/locale_provider.dart](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/lib/core/localization/locale_provider.dart) | `LocaleNotifier` (`localeProvider`) persisting user selection under `'preferred_language_code'` in `FlutterSecureStorage`. |
| [frontend/lib/shared/widgets/language_selector.dart](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/lib/shared/widgets/language_selector.dart) | Flag + language code modal switcher (`LanguageSelector`) used in auth screens and `ProfileDrawer`. |

> **Never hand-edit** generated `app_localizations*.dart` files in `frontend/lib/l10n/`. Always edit the `.arb` files and run `flutter gen-l10n`.

---

## Step 1: Add or Edit Keys in `.arb` Catalogs

1. Check if an existing key (for example `cancel`, `save`, `delete`, `published`, `retry`) already covers your label before adding a new one.
2. Add the English string to [app_en.arb](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/lib/l10n/app_en.arb) and the matching Greek translation to [app_el.arb](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/lib/l10n/app_el.arb) using identical key names.
3. **JSON rules:**
   - Double quotes only, no comments, no literal newlines inside string values, and no trailing comma after the final entry.
4. **Typed placeholders:** Define `"@key"` metadata **only in [app_en.arb](file:///C:/Users/ptria/source/repos/Schedule-Maker/frontend/lib/l10n/app_en.arb)** (never duplicate `"@key"` blocks in `app_el.arb`):
   ```json
   "shiftsOnDate": "Shifts on {date}",
   "@shiftsOnDate": {
     "placeholders": {
       "date": { "type": "String" }
     }
   }
   ```
5. **ICU Plurals:** Use ICU `plural` syntax instead of `count == 1 ? ... : ...` in Dart so `gen-l10n` handles locale rules automatically:
   ```json
   "dutiesCount": "{count, plural, =1{1 Duty} other{{count} Duties}}",
   "@dutiesCount": {
     "placeholders": {
       "count": { "type": "int" }
     }
   }
   ```
   In `app_el.arb`:
   ```json
   "dutiesCount": "{count, plural, =1{1 Βάρδια} other{{count} Βάρδιες}}"
   ```

---

## Step 2: Regenerate `AppLocalizations`

Run inside `frontend/`:

```powershell
flutter gen-l10n
```

Fix any JSON syntax or placeholder mismatch reported by `gen-l10n` before editing Dart files.

---

## Step 3: Use `context.l10n` in Widgets

1. Import the localization helper in each UI file:
   ```dart
   import 'package:frontend/l10n/l10n.dart';
   ```
2. Read `final l10n = context.l10n;` inside `build` (or helper methods that take `BuildContext`) and replace hardcoded strings. Remove `const` from widgets wrapping `l10n.*` values.
3. **Follow these conventions:**
   - **Nullable constructor defaults:** Because `context.l10n` is resolved at runtime, make optional label parameters nullable (`final String? statusLabel;`) and default inside `build` (`statusLabel ?? l10n.draft`).
   - **Dialog builders:** Inside `showDialog`'s `builder: (dialogContext)`, read `dialogContext.l10n` so the dialog uses its own route subtree.
   - **Async gaps:** Always check `if (!mounted) return;` before reading `context.l10n` after an `await` (or capture `l10n` before `await` when using it before returning).
   - **Weekdays & `intl` dates:**
     - Reuse `localizedWeekdayLabels(l10n)` (`Mon`–`Sun` / `Δευ`–`Κυρ`) for calendar weekday headers and duty-day chips.
     - Format display months with `DateFormat('MMMM yyyy', Localizations.localeOf(context).toLanguageTag()).format(month)`.
     - Keep backend/API payload dates (`DateFormat('yyyy-MM-dd')`) and raw backend fields invariant.
   - **Layout overflow guard:** Greek strings are frequently wider than English equivalents. Prefer `Wrap`, `Flexible`, or `Expanded` in tight headers, button rows, and `<= 360px` mobile cards rather than rigid `Row`s.

---

## Step 4: Write Localized Widget Tests

1. Existing unit/widget tests that pump a bare `MaterialApp(home: ...)` automatically fall back to `AppLocalizationsEn()` via `context.l10n` and require no boilerplate changes.
2. Extend the **closest existing widget test** with a Greek pass (`Locale('el')`) rather than duplicating widget setup:
   ```dart
   MaterialApp(
     locale: const Locale('el'),
     localizationsDelegates: AppLocalizations.localizationsDelegates,
     supportedLocales: AppLocalizations.supportedLocales,
     home: ...,
   )
   ```
3. **Multi-locale pumps in a single `testWidgets`:**
   - Pass `key: ValueKey(locale)` on `ProviderScope` / `UncontrolledProviderScope` when re-pumping a second locale in the same test so `StatefulWidget` `initState` hooks and providers initialize cleanly.
   - Never pass the same manual `Notifier` stub instance across two keyed `ProviderScope` trees; instantiate a fresh stub controller per pump.
   - Assert `expect(tester.takeException(), isNull);` on tight viewports (`Size(360, 800)` or compact cards/dialogs) to catch `RenderFlex` overflows caused by longer Greek text.

---

## Verification Checklist

Run inside `frontend/` before finishing any localized feature:

```powershell
flutter gen-l10n
flutter analyze
flutter test -j 1
```
