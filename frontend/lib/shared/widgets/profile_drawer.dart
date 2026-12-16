import 'package:flutter/material.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:frontend/features/auth/presentation/controllers/auth_controller.dart';
import 'package:frontend/l10n/l10n.dart';
import 'package:frontend/shared/widgets/language_selector.dart';
import 'package:frontend/theme/app_theme.dart';

class ProfileDrawer extends ConsumerWidget {
  const ProfileDrawer({super.key});

  @override
  Widget build(BuildContext context, WidgetRef ref) {
    final currentUser = ref.watch(currentUserProvider);
    final themeMode = ref.watch(themeModeProvider);
    final isDark =
        themeMode == ThemeMode.dark ||
        (themeMode == ThemeMode.system &&
            Theme.of(context).brightness == Brightness.dark);
    final l10n = context.l10n;

    return Drawer(
      child: ListView(
        padding: EdgeInsets.zero,
        children: [
          UserAccountsDrawerHeader(
            currentAccountPicture: CircleAvatar(
              child: const Icon(Icons.person, size: 36),
            ),
            accountEmail: Text(currentUser?.email ?? l10n.notSignedIn),
            accountName: Text(currentUser?.fullName ?? l10n.guest),
          ),

          if (currentUser != null)
            ListTile(
              leading: const Icon(Icons.badge_outlined),
              title: Text(l10n.roleLabel),
              subtitle: Text(currentUser.role.localizedName(l10n)),
            ),

          SwitchListTile(
            secondary: Icon(
              isDark ? Icons.dark_mode_outlined : Icons.light_mode_outlined,
            ),
            title: Text(l10n.darkMode),
            value: isDark,
            onChanged: (enabled) {
              ref
                  .read(themeModeProvider.notifier)
                  .setMode(enabled ? ThemeMode.dark : ThemeMode.light);
            },
          ),
          ListTile(
            leading: const Icon(Icons.language_outlined),
            title: Text(l10n.language),
            trailing: const LanguageSelector(),
          ),

          const Divider(),

          ListTile(
            leading: const Icon(Icons.logout),
            title: Text(l10n.logOut),
            onTap: () {
              ref.read(authControllerProvider.notifier).logout();
            },
          ),
        ],
      ),
    );
  }
}
