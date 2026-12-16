import 'package:country_flags/country_flags.dart';
import 'package:flutter/material.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:frontend/core/localization/locale_provider.dart';
import 'package:frontend/l10n/l10n.dart';

class _LanguageOption {
  const _LanguageOption({
    required this.code,
    required this.countryCode,
    required this.shortLabel,
    required this.nativeLabel,
  });

  final String code;
  final String countryCode;
  final String shortLabel;
  final String nativeLabel;
}

class LanguageSelector extends ConsumerWidget {
  const LanguageSelector({super.key});

  Future<void> _openLanguageDialog(
    BuildContext context,
    WidgetRef ref,
    AppLocalizations l10n,
    List<_LanguageOption> options,
    String activeCode,
  ) async {
    final selected = await showDialog<String>(
      context: context,
      builder: (dialogContext) => AlertDialog(
        title: Text(l10n.language),
        content: SingleChildScrollView(
          child: Column(
            mainAxisSize: MainAxisSize.min,
            children: [
              for (final opt in options)
                ListTile(
                  leading: CountryFlag.fromCountryCode(
                    opt.countryCode,
                    theme: const ImageTheme(
                      width: 24,
                      height: 16,
                      shape: RoundedRectangle(3),
                    ),
                  ),
                  title: Text('${opt.nativeLabel} (${opt.shortLabel})'),
                  trailing: opt.code == activeCode
                      ? const Icon(Icons.check)
                      : null,
                  onTap: () => Navigator.of(dialogContext).pop(opt.code),
                ),
            ],
          ),
        ),
      ),
    );

    if (selected != null) {
      await ref.read(localeProvider.notifier).setLocale(Locale(selected));
    }
  }

  @override
  Widget build(BuildContext context, WidgetRef ref) {
    final l10n = context.l10n;
    final options = [
      _LanguageOption(
        code: 'en',
        countryCode: 'GB',
        shortLabel: l10n.englishShort,
        nativeLabel: 'English',
      ),
      _LanguageOption(
        code: 'el',
        countryCode: 'GR',
        shortLabel: l10n.greekShort,
        nativeLabel: 'Ελληνικά',
      ),
    ];

    final overrideLocale = ref.watch(localeProvider);
    final resolvedCode =
        overrideLocale?.languageCode ??
        Localizations.maybeLocaleOf(context)?.languageCode;
    final active = options.firstWhere(
      (opt) => opt.code == resolvedCode,
      orElse: () => options.first,
    );

    return TextButton(
      style: TextButton.styleFrom(
        minimumSize: const Size(44, 40),
        padding: const EdgeInsets.symmetric(horizontal: 8, vertical: 6),
      ),
      onPressed: () =>
          _openLanguageDialog(context, ref, l10n, options, active.code),
      child: Row(
        mainAxisSize: MainAxisSize.min,
        children: [
          CountryFlag.fromCountryCode(
            active.countryCode,
            theme: const ImageTheme(
              width: 22,
              height: 15,
              shape: RoundedRectangle(3),
            ),
          ),
          const SizedBox(width: 6),
          Text(active.shortLabel),
        ],
      ),
    );
  }
}
