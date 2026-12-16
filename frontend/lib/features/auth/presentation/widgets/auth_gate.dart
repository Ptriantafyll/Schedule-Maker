import 'package:flutter/material.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';
import 'package:frontend/features/auth/domain/models/user.dart';
import 'package:frontend/features/auth/domain/state/auth_state.dart';
import 'package:frontend/features/auth/presentation/controllers/auth_controller.dart';
import 'package:frontend/features/auth/presentation/screens/login_screen.dart';
import 'package:frontend/features/auth/presentation/screens/signup_screen.dart';
import 'package:frontend/l10n/l10n.dart';
import 'package:skeletonizer/skeletonizer.dart';

class AuthGate extends ConsumerStatefulWidget {
  const AuthGate({super.key, this.authenticatedBuilder, this.home});

  final Widget? home;
  final Widget Function(BuildContext context, User user)? authenticatedBuilder;

  @override
  ConsumerState<AuthGate> createState() => _AuthGateState();
}

class _AuthGateState extends ConsumerState<AuthGate> {
  bool _showSignup = false;

  @override
  Widget build(BuildContext context) {
    final authState = ref.watch(authControllerProvider);

    if (authState.isLoading && !authState.hasValue) {
      if (widget.home != null) {
        return Skeletonizer(
          enabled: true,
          child: widget.home!,
        );
      }
      return const Skeletonizer(
        enabled: true,
        child: LoginScreen(),
      );
    }

    final stateValue = authState.value;

    if (stateValue is AuthStateAuthenticated) {
      final user = stateValue.user;
      if (widget.authenticatedBuilder != null) {
        return widget.authenticatedBuilder!(context, user);
      }

      if (widget.home != null) {
        return widget.home!;
      }

      final l10n = context.l10n;
      return Scaffold(
        appBar: AppBar(
          title: Text(l10n.fallbackDashboardTitle),
          actions: [
            IconButton(
              icon: const Icon(Icons.logout),
              tooltip: l10n.logOut,
              onPressed: () {
                ref.read(authControllerProvider.notifier).logout();
              },
            ),
          ],
        ),
        body: Center(
          child: Column(
            mainAxisAlignment: MainAxisAlignment.center,
            children: [
              Text(
                l10n.authenticatedAs(user.fullName),
                style: const TextStyle(
                  fontSize: 18,
                  fontWeight: FontWeight.bold,
                ),
              ),
              const SizedBox(height: 8),
              Text('${l10n.roleLabel}: ${user.role.localizedName(l10n)}'),
              const SizedBox(height: 24),
              FilledButton.icon(
                icon: const Icon(Icons.logout),
                label: Text(l10n.logOut),
                onPressed: () {
                  ref.read(authControllerProvider.notifier).logout();
                },
              ),
            ],
          ),
        ),
      );
    }

    if (_showSignup) {
      return SignupScreen(
        onNavigateToLogin: () => setState(() => _showSignup = false),
        onSignupSuccess: (_) => setState(() => _showSignup = false),
      );
    }

    return LoginScreen(
      onNavigateToSignup: () => setState(() => _showSignup = true),
    );
  }
}
