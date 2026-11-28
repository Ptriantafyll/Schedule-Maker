class PublishedAssignment {
  const PublishedAssignment({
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

  bool get isWeekend {
    final parsed = DateTime.tryParse(date);
    if (parsed == null) return false;
    return parsed.weekday == DateTime.saturday ||
        parsed.weekday == DateTime.sunday;
  }

  @override
  bool operator ==(Object other) {
    if (identical(this, other)) return true;

    return other is PublishedAssignment &&
        other.id == id &&
        other.doctorId == doctorId &&
        other.shiftId == shiftId &&
        other.date == date &&
        other.doctorName == doctorName &&
        other.positionId == positionId &&
        other.positionName == positionName &&
        other.shiftName == shiftName;
  }

  @override
  int get hashCode => Object.hash(
    id,
    doctorId,
    shiftId,
    date,
    doctorName,
    positionId,
    positionName,
    shiftName,
  );

  @override
  String toString() =>
      'PublishedAssignment(id: $id, doctorId: $doctorId, shiftId: $shiftId, date: $date, positionName: $positionName, shiftName: $shiftName)';

  static List<PublishedAssignment> sortByDate(
    List<PublishedAssignment> assignments,
  ) => [...assignments]..sort((a, b) {
      final byDate = a.date.compareTo(b.date);
      return byDate != 0 ? byDate : a.id.compareTo(b.id);
    });
}
