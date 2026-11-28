import 'package:frontend/features/dashboard/domain/models/published_assignment.dart';

String _requireString(Map<String, dynamic> json, String key) {
  final value = json[key];
  if (value is! String) {
    throw FormatException('Missing required "$key" in shift assignment JSON');
  }
  return value;
}

String? _optionalString(Map<String, dynamic> json, String key) {
  final value = json[key];
  if (value != null && value is! String) {
    throw FormatException('Invalid "$key" in shift assignment JSON');
  }
  return value as String?;
}

class PublishedAssignmentDto {
  const PublishedAssignmentDto({
    required this.id,
    required this.doctorId,
    required this.shiftId,
    required this.date,
    this.doctorName,
    this.positionId,
    this.positionName,
    this.shiftName,
  });

  final String id;
  final String doctorId;
  final String shiftId;
  final String date;
  final String? doctorName;
  final String? positionId;
  final String? positionName;
  final String? shiftName;

  factory PublishedAssignmentDto.fromJson(Map<String, dynamic> json) {
    return PublishedAssignmentDto(
      id: _requireString(json, 'id'),
      doctorId: _requireString(json, 'doctor_id'),
      shiftId: _requireString(json, 'shift_id'),
      date: _requireString(json, 'date'),
      doctorName: _optionalString(json, 'doctor_name'),
      positionId: _optionalString(json, 'position_id'),
      positionName: _optionalString(json, 'position_name'),
      shiftName: _optionalString(json, 'shift_name'),
    );
  }

  PublishedAssignment toDomain() => PublishedAssignment(
    id: id,
    doctorId: doctorId,
    shiftId: shiftId,
    date: date,
    doctorName: doctorName,
    positionId: positionId,
    positionName: positionName,
    shiftName: shiftName,
  );
}
