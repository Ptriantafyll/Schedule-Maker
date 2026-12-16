import 'package:flutter/material.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:frontend/features/admin/presentation/widgets/admin_view.dart';
import 'package:frontend/features/auth/presentation/controllers/auth_controller.dart';
import 'package:frontend/features/dashboard/presentation/controllers/dashboard_controller.dart';
import 'package:frontend/features/dashboard/presentation/widgets/dashboard_view.dart';
import 'package:frontend/features/schedule/presentation/controllers/published_schedule_controller.dart';
import 'package:frontend/features/schedule/presentation/widgets/published_schedule_view.dart';
import 'package:frontend/features/schedule/presentation/widgets/requests_placeholder_view.dart';
import 'package:frontend/l10n/l10n.dart';
import 'package:frontend/shared/widgets/bottom_nav_bar.dart';
import 'package:frontend/shared/widgets/profile_drawer.dart';

class HomeShell extends ConsumerStatefulWidget {
  const HomeShell({super.key});

  @override
  ConsumerState<HomeShell> createState() => _HomeShellState();
}

class _HomeShellState extends ConsumerState<HomeShell> {
  int _currentIndex = 0;

  @override
  void initState() {
    super.initState();
    final user = ref.read(currentUserProvider);
    _currentIndex = (user?.role.isAdmin ?? false) ? 3 : 0;

    WidgetsBinding.instance.addPostFrameCallback((_) {
      if (!mounted) return;
      final currentUser = ref.read(currentUserProvider);
      if (currentUser != null &&
          currentUser.role.requiresDepartment &&
          currentUser.departmentId != null) {
        ref.read(dashboardControllerProvider.notifier).loadDashboard();
        ref
            .read(publishedScheduleControllerProvider.notifier)
            .loadInitialSchedule();
      }
    });
  }

  @override
  Widget build(BuildContext context) {
    final currentUser = ref.watch(currentUserProvider);
    final isAdmin = currentUser?.role.isAdmin ?? false;
    final effectiveIndex = !isAdmin && _currentIndex == 3 ? 0 : _currentIndex;

    return Scaffold(
      appBar: AppBar(
        title: Text(
          isAdmin ? context.l10n.adminBrandTitle : context.l10n.brandTitle,
        ),
        leading: Builder(
          builder: (scaffoldContext) => IconButton(
            icon: const CircleAvatar(
              radius: 16,
              child: Icon(Icons.person, size: 20),
            ),
            onPressed: () => Scaffold.of(scaffoldContext).openDrawer(),
          ),
        ),
        actions: [
          IconButton(
            icon: const Icon(Icons.notifications_outlined),
            onPressed: () {},
          ),
        ],
      ),
      drawer: const ProfileDrawer(),
      body: switch (effectiveIndex) {
        0 => DashboardView(
          onViewFullSchedule: () => setState(() => _currentIndex = 1),
        ),
        1 => const PublishedScheduleView(),
        2 => const RequestsPlaceholderView(),
        _ => const AdminView(),
      },
      bottomNavigationBar: BottomNavBar(
        currentIndex: effectiveIndex,
        showAdminTab: isAdmin,
        onTabSelected: (index) => setState(() => _currentIndex = index),
      ),
    );
  }
}
