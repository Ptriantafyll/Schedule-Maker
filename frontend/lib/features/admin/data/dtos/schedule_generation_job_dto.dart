import 'package:frontend/features/admin/data/dtos/schedule_draft_dto.dart';
import 'package:frontend/features/admin/domain/models/schedule_generation_job.dart';

class ScheduleGenerationJobDto {
  const ScheduleGenerationJobDto({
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
  final ScheduleDraftDto? draft;
  final String? errorMessage;
  final DateTime createdAt;
  final DateTime? startedAt;
  final DateTime? completedAt;

  factory ScheduleGenerationJobDto.fromJson(Map<String, dynamic> json) {
    final id = json['id'];
    if (id == null || id is! String) {
      throw const FormatException('Missing required "id" in generation job JSON');
    }

    final rawDraft = json['draft'];
    final draftDto = rawDraft is Map<String, dynamic>
        ? ScheduleDraftDto.fromJson(rawDraft)
        : null;

    DateTime? parseOptDate(Object? raw) {
      if (raw is! String || raw.isEmpty) return null;
      final hasZone =
          raw.endsWith('Z') ||
          raw.endsWith('z') ||
          RegExp(r'[+-]\d{2}:?\d{2}$').hasMatch(raw);
      return DateTime.parse(hasZone ? raw : '${raw}Z');
    }

    return ScheduleGenerationJobDto(
      id: id,
      departmentId: (json['department_id'] as String?) ?? '',
      targetMonth: (json['target_month'] as String?) ?? '',
      mode: (json['mode'] as String?) ?? 'roster',
      sourceFilename: (json['source_filename'] as String?) ?? '',
      status: (json['status'] as String?) ?? 'pending',
      draftId: json['draft_id'] as String?,
      draft: draftDto,
      errorMessage: json['error_message'] as String?,
      createdAt: parseOptDate(json['created_at']) ?? DateTime.now(),
      startedAt: parseOptDate(json['started_at']),
      completedAt: parseOptDate(json['completed_at']),
    );
  }

  ScheduleGenerationJob toDomain() {
    return ScheduleGenerationJob(
      id: id,
      departmentId: departmentId,
      targetMonth: targetMonth,
      mode: mode,
      sourceFilename: sourceFilename,
      status: status,
      draftId: draftId,
      draft: draft?.toDomain(),
      errorMessage: errorMessage,
      createdAt: createdAt,
      startedAt: startedAt,
      completedAt: completedAt,
    );
  }
}
