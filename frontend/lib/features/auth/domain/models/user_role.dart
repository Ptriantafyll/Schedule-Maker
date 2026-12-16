import 'package:frontend/l10n/l10n.dart';

enum UserRole {
  superAdmin('super_admin'),
  departmentAdmin('department_admin'),
  doctor('doctor'),
  viewer('viewer');

  const UserRole(this.value);

  final String value;

  factory UserRole.fromString(String value) {
    return UserRole.values.firstWhere(
      (role) => role.value == value,
      orElse: () => throw FormatException('Invalid UserRole: "$value"'),
    );
  }

  bool get isAdmin => this == superAdmin || this == departmentAdmin;
  bool get requiresDepartment => this != superAdmin;
  bool get requiresDoctor => this == doctor;
  String get displayName => switch (this) {
    UserRole.superAdmin => 'Super Admin',
    UserRole.departmentAdmin => 'Department Admin',
    UserRole.doctor => 'Doctor',
    UserRole.viewer => 'Viewer',
  };

  String localizedName(AppLocalizations l10n) => switch (this) {
    UserRole.superAdmin => l10n.roleSuperAdmin,
    UserRole.departmentAdmin => l10n.roleDepartmentAdmin,
    UserRole.doctor => l10n.roleDoctor,
    UserRole.viewer => l10n.roleViewer,
  };
}
