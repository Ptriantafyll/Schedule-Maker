# Guide: Adding a New Flutter Package

Whenever a new dependency is needed in the Flutter frontend (`frontend/`), use Flutter's built-in CLI rather than manually guessing version constraints.

---

## Step 1: Add the Dependency

Run inside `frontend/`:

```powershell
flutter pub add <package_name>
```

For example, to add `country_flags`:

```powershell
flutter pub add country_flags
```

If it is a test/dev-only tool, pass `--dev`:

```powershell
flutter pub add --dev <package_name>
```

What this does automatically:
- Resolves the latest version compatible with your Dart/Flutter SDK constraints in `pubspec.yaml`.
- Writes the entry to `frontend/pubspec.yaml` (`dependencies:` or `dev_dependencies:`).
- Runs `flutter pub get` and updates `frontend/pubspec.lock`.

---

## Step 2: Verify Compatibility & Code Health

Run inside `frontend/`:

```powershell
flutter analyze
flutter test -j 1
```

Commit both `frontend/pubspec.yaml` and `frontend/pubspec.lock` together so CI and teammates resolve the exact same package version.
