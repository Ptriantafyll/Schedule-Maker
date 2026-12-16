import 'package:flutter/widgets.dart';
import 'package:frontend/l10n/app_localizations.dart';
import 'app_localizations_en.dart';

export 'app_localizations.dart';

extension LocalizationX on BuildContext {
  AppLocalizations get l10n =>
      AppLocalizations.of(this) ?? AppLocalizationsEn();
}

List<String> localizedWeekdayLabels(AppLocalizations l10n) {
  return [
    l10n.weekdayMon,
    l10n.weekdayTue,
    l10n.weekdayWed,
    l10n.weekdayThu,
    l10n.weekdayFri,
    l10n.weekdaySat,
    l10n.weekdaySun,
  ];
}
