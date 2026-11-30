import 'package:frontend/features/admin/domain/models/schedule_draft.dart';

class ScheduleGenerationJob {
  const ScheduleGenerationJob({
    required this.id,
    required this.departmentId,
    required this.targetMonth,
    required this.mode,
    required this.sourceFilename,
    required this.status,
    required this.createdAt,
    this.draftId,
    this.draft,
    this.errorMessage,
    this.startedAt,
    this.completedAt,
  });

  final String id;
  final String departmentId;
  final String targetMonth;
  final String mode;
  final String sourceFilename;
  final String status;
  final String? draftId;
  final ScheduleDraft? draft;
  final String? errorMessage;
  final DateTime createdAt;
  final DateTime? startedAt;
  final DateTime? completedAt;

  bool get isActive => status == 'pending' || status == 'running';
  bool get isSucceeded => status == 'succeeded';
  bool get isFailed => status == 'failed';

  @override
  bool operator ==(Object other) {
    if (identical(this, other)) return true;
    return other is ScheduleGenerationJob &&
        other.id == id &&
        other.departmentId == departmentId &&
        other.targetMonth == targetMonth &&
        other.mode == mode &&
        other.sourceFilename == sourceFilename &&
        other.status == status &&
        other.draftId == draftId &&
        other.draft == draft &&
        other.errorMessage == errorMessage &&
        other.createdAt == createdAt &&
        other.startedAt == startedAt &&
        other.completedAt == completedAt;
  }

  @override
  int get hashCode => Object.hash(
    id,
    departmentId,
    targetMonth,
    mode,
    sourceFilename,
    status,
    draftId,
    draft,
    errorMessage,
    createdAt,
    startedAt,
    completedAt,
  );
}
