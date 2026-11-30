import 'dart:typed_data';
// ignore: depend_on_referenced_packages
import 'package:cross_file/cross_file.dart';
import 'package:file_picker/file_picker.dart';
import 'package:flutter_test/flutter_test.dart';
import 'package:frontend/features/admin/data/datasources/schedule_draft_remote_data_source.dart';
import 'package:frontend/features/admin/data/repositories/schedule_draft_repository.dart';
import 'package:frontend/features/admin/domain/models/excel_roster_diff.dart';
import 'package:frontend/features/admin/domain/models/schedule_draft.dart';
import 'package:frontend/features/admin/domain/models/schedule_generation_job.dart';
import 'package:frontend/features/admin/domain/models/schedule_summary.dart';
import 'package:frontend/features/admin/domain/models/target_month_info.dart';

base class FakePlatformFile extends PlatformFile {
  FakePlatformFile({
    required this.name,
    required this.fileSize,
  });

  @override
  final String name;

  final int fileSize;

  @override
  Future<Uint8List> readAsBytes() async => Uint8List(0);

  @override
  int? lengthSync() => fileSize;

  @override
  Future<int?> length() async => fileSize;

  @override
  Stream<Uint8List> readAsByteStream() => Stream.value(Uint8List(0));

  @override
  Uri get uri => Uri.file(name);

  @override
  XFile get xFile => XFile(name);
}

class FakeScheduleDraftRemoteDataSource implements ScheduleDraftRemoteDataSource {
  PlatformFile? capturedFile;
  String? capturedTargetMonth;
  String? capturedDepartmentId;

  ScheduleDraft? draftToReturn;
  ScheduleGenerationJob? jobToReturn;
  String? capturedJobId;
  List<int>? bytesToReturn;
  List<ScheduleSummary>? historyToReturn;
  TargetMonthInfo? targetMonthInfoToReturn;
  ExcelRosterDiff? diffToReturn;
  Exception? exceptionToThrow;

  String? capturedCountryCode;
  bool? capturedSyncRoster;
  List<String>? capturedRemoveDoctorIds;
  List<String>? capturedIgnoredNewDoctors;

  @override
  Future<ScheduleGenerationJob> generateFromRoster({
    required String targetMonth,
    String? departmentId,
    String? countryCode,
  }) async {
    capturedTargetMonth = targetMonth;
    capturedDepartmentId = departmentId;
    capturedCountryCode = countryCode;

    if (exceptionToThrow != null) throw exceptionToThrow!;
    return jobToReturn!;
  }

  @override
  Future<ScheduleGenerationJob> generateFromExcel({
    required PlatformFile file,
    required String targetMonth,
    String? departmentId,
    String? countryCode,
    bool syncRoster = false,
    List<String>? removeDoctorIds,
    List<String>? ignoredNewDoctors,
  }) async {
    capturedFile = file;
    capturedTargetMonth = targetMonth;
    capturedDepartmentId = departmentId;
    capturedCountryCode = countryCode;
    capturedSyncRoster = syncRoster;
    capturedRemoveDoctorIds = removeDoctorIds;
    capturedIgnoredNewDoctors = ignoredNewDoctors;

    if (exceptionToThrow != null) throw exceptionToThrow!;
    return jobToReturn!;
  }

  @override
  Future<ScheduleGenerationJob> getGenerationJob({required String jobId}) async {
    capturedJobId = jobId;
    if (exceptionToThrow != null) throw exceptionToThrow!;
    return jobToReturn!;
  }

  @override
  Future<ScheduleGenerationJob?> getActiveGenerationJob({
    required String targetMonth,
    String? departmentId,
  }) async {
    capturedTargetMonth = targetMonth;
    capturedDepartmentId = departmentId;
    if (exceptionToThrow != null) throw exceptionToThrow!;
    return jobToReturn;
  }

  @override
  Future<ExcelRosterDiff> previewExcelRosterDiff({
    required PlatformFile file,
    required String targetMonth,
    String? departmentId,
    String? countryCode,
  }) async {
    capturedFile = file;
    capturedTargetMonth = targetMonth;
    capturedDepartmentId = departmentId;
    capturedCountryCode = countryCode;

    if (exceptionToThrow != null) throw exceptionToThrow!;
    return diffToReturn!;
  }

  @override
  Future<ScheduleDraft?> getActiveDraft({
    required String targetMonth,
    String? departmentId,
  }) async {
    capturedTargetMonth = targetMonth;
    capturedDepartmentId = departmentId;

    if (exceptionToThrow != null) throw exceptionToThrow!;
    return draftToReturn;
  }

  String? capturedDraftId;

  @override
  Future<List<int>> exportExcel({
    required String draftId,
    String? countryCode,
  }) async {
    capturedDraftId = draftId;

    if (exceptionToThrow != null) throw exceptionToThrow!;
    return bytesToReturn ?? const <int>[];
  }

  @override
  Future<List<ScheduleSummary>> fetchScheduleHistory({
    String? departmentId,
  }) async {
    capturedDepartmentId = departmentId;

    if (exceptionToThrow != null) throw exceptionToThrow!;
    return historyToReturn ?? const <ScheduleSummary>[];
  }

  @override
  Future<TargetMonthInfo> fetchTargetMonthInfo({
    String? departmentId,
  }) async {
    capturedDepartmentId = departmentId;

    if (exceptionToThrow != null) throw exceptionToThrow!;
    return targetMonthInfoToReturn!;
  }

  @override
  Future<ScheduleDraft> publishScheduleDraft({
    required String draftId,
  }) async {
    capturedDraftId = draftId;

    if (exceptionToThrow != null) throw exceptionToThrow!;
    return draftToReturn!;
  }
}

void main() {
  late FakeScheduleDraftRemoteDataSource fakeRemoteDataSource;
  late ScheduleDraftRepository repository;

  final sampleDraft = ScheduleDraft(
    id: 'draft-1',
    departmentId: 'dept-1',
    targetMonth: '2026-11',
    sourceFilename: 'nov.xlsx',
    totalDuties: 28,
    solverStatus: 'OPTIMAL',
    status: 'draft',
    assignments: const [
      ScheduleAssignment(
        date: '2026-11-01',
        dayName: 'Sunday',
        doctorName: 'Dr. Gregory House',
        doctorEmail: 'house@hospital.org',
        position: 'ER',
        shift: 'Night',
      ),
    ],
    unavailabilities: const {},
    createdAt: DateTime.parse('2026-11-01T08:00:00.000Z'),
    updatedAt: DateTime.parse('2026-11-01T08:00:00.000Z'),
  );

  final sampleJob = ScheduleGenerationJob(
    id: 'job-1',
    departmentId: 'dept-1',
    targetMonth: '2026-11',
    mode: 'excel',
    sourceFilename: 'nov.xlsx',
    status: 'pending',
    createdAt: DateTime.parse('2026-11-01T08:00:00.000Z'),
  );

  final sampleSummary = ScheduleSummary(
    id: 'summary-1',
    departmentId: 'dept-1',
    targetMonth: '2026-11',
    sourceFilename: 'nov.xlsx',
    totalDuties: 28,
    solverStatus: 'OPTIMAL',
    status: 'published',
    createdAt: DateTime.parse('2026-11-01T08:00:00.000Z'),
    updatedAt: DateTime.parse('2026-11-01T08:30:00.000Z'),
  );

  final sampleTargetMonthInfo = const TargetMonthInfo(
    nextTargetMonth: '2026-12',
    lastPublishedMonth: '2026-11',
  );

  final testFile = FakePlatformFile(name: 'nov.xlsx', fileSize: 500);

  setUp(() {
    fakeRemoteDataSource = FakeScheduleDraftRemoteDataSource();
    repository = ScheduleDraftRepositoryImpl(remoteDataSource: fakeRemoteDataSource);
  });

  group('ScheduleDraftRepositoryImpl.generateFromExcel', () {
    test('delegates to remoteDataSource and passes departmentId', () async {
      fakeRemoteDataSource.jobToReturn = sampleJob;

      final result = await repository.generateFromExcel(
        file: testFile,
        targetMonth: '2026-11',
        departmentId: 'dept-1',
      );

      expect(fakeRemoteDataSource.capturedFile?.name, equals('nov.xlsx'));
      expect(fakeRemoteDataSource.capturedTargetMonth, equals('2026-11'));
      expect(fakeRemoteDataSource.capturedDepartmentId, equals('dept-1'));
      expect(result, equals(sampleJob));
    });

    test('delegates syncRoster, removeDoctorIds, and ignoredNewDoctors to remoteDataSource', () async {
      fakeRemoteDataSource.jobToReturn = sampleJob;

      final result = await repository.generateFromExcel(
        file: testFile,
        targetMonth: '2026-11',
        departmentId: 'dept-1',
        syncRoster: true,
        removeDoctorIds: ['doc-1'],
        ignoredNewDoctors: ['Dr. Who'],
      );

      expect(fakeRemoteDataSource.capturedSyncRoster, isTrue);
      expect(fakeRemoteDataSource.capturedRemoveDoctorIds, equals(['doc-1']));
      expect(fakeRemoteDataSource.capturedIgnoredNewDoctors, equals(['Dr. Who']));
      expect(result, equals(sampleJob));
    });

    test('propagates exception when remoteDataSource throws', () async {
      fakeRemoteDataSource.exceptionToThrow = Exception('Network error');

      expect(
        () => repository.generateFromExcel(file: testFile, targetMonth: '2026-11'),
        throwsException,
      );
    });
  });

  group('ScheduleDraftRepositoryImpl.previewExcelRosterDiff', () {
    const sampleDiff = ExcelRosterDiff(
      hasExistingRoster: true,
      missingFromExcel: [
        MissingDoctorDiffItem(id: 'doc-1', name: 'Dr. House'),
      ],
      newInExcel: [],
    );

    test('delegates to remoteDataSource and passes parameters', () async {
      fakeRemoteDataSource.diffToReturn = sampleDiff;

      final result = await repository.previewExcelRosterDiff(
        file: testFile,
        targetMonth: '2026-11',
        departmentId: 'dept-1',
      );

      expect(fakeRemoteDataSource.capturedFile?.name, equals('nov.xlsx'));
      expect(fakeRemoteDataSource.capturedTargetMonth, equals('2026-11'));
      expect(fakeRemoteDataSource.capturedDepartmentId, equals('dept-1'));
      expect(result, equals(sampleDiff));
    });

    test('propagates exception when remoteDataSource throws', () async {
      fakeRemoteDataSource.exceptionToThrow = Exception('Network error');

      expect(
        () => repository.previewExcelRosterDiff(file: testFile, targetMonth: '2026-11'),
        throwsException,
      );
    });
  });

  group('ScheduleDraftRepositoryImpl.getActiveDraft', () {
    test('delegates to remoteDataSource and passes departmentId', () async {
      fakeRemoteDataSource.draftToReturn = sampleDraft;

      final result = await repository.getActiveDraft(
        targetMonth: '2026-11',
        departmentId: 'dept-1',
      );

      expect(fakeRemoteDataSource.capturedTargetMonth, equals('2026-11'));
      expect(fakeRemoteDataSource.capturedDepartmentId, equals('dept-1'));
      expect(result, equals(sampleDraft));
    });

    test('returns null when remoteDataSource returns null', () async {
      fakeRemoteDataSource.draftToReturn = null;

      final result = await repository.getActiveDraft(targetMonth: '2026-11');

      expect(result, isNull);
    });
  });

  group('ScheduleDraftRepositoryImpl.exportExcel', () {
    test('delegates to remoteDataSource and passes draftId', () async {
      fakeRemoteDataSource.bytesToReturn = [1, 2, 3];

      final result = await repository.exportExcel(
        draftId: 'draft-1',
      );

      expect(fakeRemoteDataSource.capturedDraftId, equals('draft-1'));
      expect(result, equals([1, 2, 3]));
    });
  });

  group('ScheduleDraftRepositoryImpl.generateFromRoster', () {
    test('delegates to remoteDataSource and returns ScheduleGenerationJob', () async {
      fakeRemoteDataSource.jobToReturn = sampleJob;

      final result = await repository.generateFromRoster(
        targetMonth: '2026-11',
        departmentId: 'dept-1',
        countryCode: 'GR',
      );

      expect(fakeRemoteDataSource.capturedTargetMonth, equals('2026-11'));
      expect(fakeRemoteDataSource.capturedDepartmentId, equals('dept-1'));
      expect(fakeRemoteDataSource.capturedCountryCode, equals('GR'));
      expect(result, equals(sampleJob));
    });

    test('propagates exception when remoteDataSource throws', () async {
      fakeRemoteDataSource.exceptionToThrow = Exception('Solver error');

      expect(
        () => repository.generateFromRoster(targetMonth: '2026-11'),
        throwsException,
      );
    });
  });

  group('ScheduleDraftRepositoryImpl generation jobs', () {
    test('getGenerationJob and getActiveGenerationJob delegate to remoteDataSource', () async {
      fakeRemoteDataSource.jobToReturn = sampleJob;

      final fetched = await repository.getGenerationJob(jobId: 'job-1');
      expect(fakeRemoteDataSource.capturedJobId, equals('job-1'));
      expect(fetched, equals(sampleJob));

      final active = await repository.getActiveGenerationJob(
        targetMonth: '2026-11',
        departmentId: 'dept-1',
      );
      expect(fakeRemoteDataSource.capturedTargetMonth, equals('2026-11'));
      expect(fakeRemoteDataSource.capturedDepartmentId, equals('dept-1'));
      expect(active, equals(sampleJob));
    });
  });

  group('ScheduleDraftRepositoryImpl.fetchScheduleHistory', () {
    test('delegates to remoteDataSource and passes departmentId', () async {
      fakeRemoteDataSource.historyToReturn = [sampleSummary];

      final result = await repository.fetchScheduleHistory(departmentId: 'dept-1');

      expect(fakeRemoteDataSource.capturedDepartmentId, equals('dept-1'));
      expect(result, equals([sampleSummary]));
    });

    test('propagates exception when remoteDataSource throws', () async {
      fakeRemoteDataSource.exceptionToThrow = Exception('Network error');

      expect(
        () => repository.fetchScheduleHistory(departmentId: 'dept-1'),
        throwsException,
      );
    });
  });

  group('ScheduleDraftRepositoryImpl.fetchTargetMonthInfo', () {
    test('delegates to remoteDataSource and passes departmentId', () async {
      fakeRemoteDataSource.targetMonthInfoToReturn = sampleTargetMonthInfo;

      final result = await repository.fetchTargetMonthInfo(departmentId: 'dept-1');

      expect(fakeRemoteDataSource.capturedDepartmentId, equals('dept-1'));
      expect(result, equals(sampleTargetMonthInfo));
    });

    test('propagates exception when remoteDataSource throws', () async {
      fakeRemoteDataSource.exceptionToThrow = Exception('Network error');

      expect(
        () => repository.fetchTargetMonthInfo(departmentId: 'dept-1'),
        throwsException,
      );
    });
  });

  group('ScheduleDraftRepositoryImpl.publishScheduleDraft', () {
    test('delegates to remoteDataSource and passes draftId', () async {
      fakeRemoteDataSource.draftToReturn = sampleDraft;

      final result = await repository.publishScheduleDraft(draftId: 'draft-1');

      expect(fakeRemoteDataSource.capturedDraftId, equals('draft-1'));
      expect(result, equals(sampleDraft));
    });

    test('propagates exception when remoteDataSource throws', () async {
      fakeRemoteDataSource.exceptionToThrow = Exception('Conflict error');

      expect(
        () => repository.publishScheduleDraft(draftId: 'draft-1'),
        throwsException,
      );
    });
  });
}
