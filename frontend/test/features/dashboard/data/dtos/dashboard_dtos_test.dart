import 'package:flutter_test/flutter_test.dart';
import 'package:frontend/features/admin/data/dtos/roster_doctor_dto.dart';
import 'package:frontend/features/dashboard/data/dtos/published_assignment_dto.dart';
import 'package:frontend/features/dashboard/domain/models/published_assignment.dart';

void main() {
  group('PublishedAssignmentDto & PublishedAssignment', () {
    final assignmentJson = <String, dynamic>{
      'id': 'assign-uuid-1',
      'doctor_id': 'doc-uuid-1',
      'shift_id': 'shift-uuid-1',
      'date': '2026-11-28', // Saturday
      'created_at': '2026-11-01T08:00:00Z',
      'updated_at': '2026-11-01T08:00:00Z',
      'is_deleted': false,
      'sync_status': false,
      'doctor_name': 'Dr. Panos',
      'position_id': 'pos-uuid-1',
      'position_name': 'Emergency',
      'shift_name': 'Night',
    };

    test('parses JSON, converts to PublishedAssignment, and supports equality', () {
      final domain = PublishedAssignmentDto.fromJson(assignmentJson).toDomain();
      final duplicate = PublishedAssignmentDto.fromJson(
        assignmentJson,
      ).toDomain();

      expect(domain, isA<PublishedAssignment>());
      expect(domain.id, 'assign-uuid-1');
      expect(domain.doctorId, 'doc-uuid-1');
      expect(domain.shiftId, 'shift-uuid-1');
      expect(domain.date, '2026-11-28');
      expect(domain.doctorName, 'Dr. Panos');
      expect(domain.positionId, 'pos-uuid-1');
      expect(domain.positionName, 'Emergency');
      expect(domain.shiftName, 'Night');
      expect(domain.isWeekend, isTrue);
      expect(domain, equals(duplicate));
      expect(domain.hashCode, duplicate.hashCode);
    });

    test('handles nullable display fields and computes isWeekend accurately', () {
      final weekday = PublishedAssignmentDto.fromJson({
        'id': 'assign-uuid-2',
        'doctor_id': 'doc-uuid-1',
        'shift_id': 'shift-uuid-1',
        'date': '2026-11-25', // Wednesday
        'doctor_name': null,
        'position_id': null,
        'position_name': null,
        'shift_name': null,
      }).toDomain();

      expect(weekday.doctorName, isNull);
      expect(weekday.positionId, isNull);
      expect(weekday.positionName, isNull);
      expect(weekday.shiftName, isNull);
      expect(weekday.isWeekend, isFalse);

      final invalidDate = PublishedAssignmentDto.fromJson({
        ...assignmentJson,
        'date': 'not-a-date',
      }).toDomain();
      expect(invalidDate.isWeekend, isFalse);
    });

    test('throws FormatException when required or optional string fields are invalid', () {
      for (final key in ['id', 'doctor_id', 'shift_id', 'date']) {
        final invalid = Map<String, dynamic>.from(assignmentJson)..remove(key);
        expect(
          () => PublishedAssignmentDto.fromJson(invalid),
          throwsFormatException,
        );
      }

      for (final key in [
        'doctor_name',
        'position_id',
        'position_name',
        'shift_name',
      ]) {
        final invalid = Map<String, dynamic>.from(assignmentJson)..[key] = 123;
        expect(
          () => PublishedAssignmentDto.fromJson(invalid),
          throwsFormatException,
        );
      }
    });
  });

  test('RosterDoctorDto parses reduced DoctorRosterRead payload', () {
    final member = RosterDoctorDto.fromJson({
      'id': 'doc-uuid-1',
      'name': 'Dr. Panos',
      'department_id': 'dept-uuid-1',
      'team_id': null,
    }).toDomain();

    expect(member.id, 'doc-uuid-1');
    expect(member.name, 'Dr. Panos');
    expect(member.departmentId, 'dept-uuid-1');
    expect(member.teamId, isNull);
    expect(member.positionIds, isEmpty);
    expect(member.linkedUserId, isNull);
    expect(member.linkedUserEmail, isNull);
  });

  test('PublishedAssignment.sortByDate sorts chronologically with id tie-breaker on const list', () {
    const items = [
      PublishedAssignment(
        id: 'b',
        doctorId: 'doc-1',
        shiftId: 's-1',
        date: '2026-11-14',
      ),
      PublishedAssignment(
        id: 'c',
        doctorId: 'doc-1',
        shiftId: 's-1',
        date: '2026-11-10',
      ),
      PublishedAssignment(
        id: 'a',
        doctorId: 'doc-1',
        shiftId: 's-1',
        date: '2026-11-14',
      ),
    ];

    final sorted = PublishedAssignment.sortByDate(items);

    expect(sorted.map((a) => a.id).toList(), ['c', 'a', 'b']);
    expect(items.map((a) => a.id).toList(), ['b', 'c', 'a']);
  });
}
