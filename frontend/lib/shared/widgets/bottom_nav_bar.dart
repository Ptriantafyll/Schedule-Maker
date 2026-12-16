import 'package:flutter/material.dart';
import 'package:frontend/l10n/l10n.dart';

class BottomNavBar extends StatelessWidget {
  const BottomNavBar({
    super.key,
    required this.currentIndex,
    required this.showAdminTab,
    required this.onTabSelected,
  });

  final int currentIndex;
  final bool showAdminTab;
  final ValueChanged<int> onTabSelected;

  @override
  Widget build(BuildContext context) {
    return NavigationBar(
      selectedIndex: currentIndex,
      onDestinationSelected: onTabSelected,
      destinations: [
        NavigationDestination(
          icon: const Icon(Icons.grid_view),
          label: context.l10n.navDashboard,
        ),
        NavigationDestination(
          icon: const Icon(Icons.calendar_month),
          label: context.l10n.navSchedule,
        ),
        NavigationDestination(
          icon: const Icon(Icons.swap_horiz),
          label: context.l10n.navRequests,
        ),
        if (showAdminTab)
          NavigationDestination(
            icon: const Icon(Icons.admin_panel_settings),
            label: context.l10n.navAdmin,
          ),
      ],
    );
  }
}
