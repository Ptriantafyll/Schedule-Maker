import 'package:dio/dio.dart';
import 'package:flutter_riverpod/flutter_riverpod.dart';

import '../config/app_config.dart';
import '../storage/token_storage.dart';
import 'api_exception.dart';

final apiClientProvider = Provider<ApiClient>((ref) {
  final tokenStorage = ref.watch(tokenStorageProvider);

  final dio = Dio(
    BaseOptions(
      baseUrl: AppConfig.apiBaseUrl.toString(),
      connectTimeout: const Duration(seconds: 30),
      receiveTimeout: const Duration(minutes: 6),
      sendTimeout: const Duration(minutes: 6),
      contentType: 'application/json',
      headers: const {'Accept': 'application/json'},
    ),
  );

  return ApiClient(dio, tokenStorage);
});

class ApiClient {
  ApiClient(this._dio, this._tokenStorage);

  final Dio _dio;
  final TokenStorage _tokenStorage;
  Future<bool>? _refreshFuture;

  Future<Response<T>> get<T>(
    String path, {
    Map<String, dynamic>? queryParameters,
    bool requiresAuth = true,
    ResponseType? responseType,
  }) => _sendWithOptions(
    (options) =>
        _dio.get<T>(path, queryParameters: queryParameters, options: options),
    requiresAuth: requiresAuth,
    responseType: responseType,
  );

  Future<Response<T>> post<T>(
    String path, {
    Object? data,
    Map<String, dynamic>? queryParameters,
    String? contentType,
    bool requiresAuth = true,
  }) => _sendWithOptions(
    (options) => _dio.post<T>(
      path,
      data: data,
      queryParameters: queryParameters,
      options: options,
    ),
    requiresAuth: requiresAuth,
    contentType: contentType,
  );

  Future<Response<T>> patch<T>(
    String path, {
    Object? data,
    Map<String, dynamic>? queryParameters,
    String? contentType,
    bool requiresAuth = true,
  }) => _sendWithOptions(
    (options) => _dio.patch<T>(
      path,
      data: data,
      queryParameters: queryParameters,
      options: options,
    ),
    requiresAuth: requiresAuth,
    contentType: contentType,
  );

  Future<Response<T>> delete<T>(
    String path, {
    Object? data,
    Map<String, dynamic>? queryParameters,
    String? contentType,
    bool requiresAuth = true,
  }) => _sendWithOptions(
    (options) => _dio.delete<T>(
      path,
      data: data,
      queryParameters: queryParameters,
      options: options,
    ),
    requiresAuth: requiresAuth,
    contentType: contentType,
  );

  Future<Response<T>> _sendWithOptions<T>(
    Future<Response<T>> Function(Options options) request, {
    required bool requiresAuth,
    String? contentType,
    ResponseType? responseType,
  }) {
    return _send(
      () async => request(
        await _requestOptions(
          requiresAuth: requiresAuth,
          contentType: contentType,
          responseType: responseType,
        ),
      ),
      requiresAuth: requiresAuth,
    );
  }

  Future<Options> _requestOptions({
    required bool requiresAuth,
    String? contentType,
    ResponseType? responseType,
  }) async {
    final headers = <String, dynamic>{};

    if (requiresAuth) {
      final accessToken = await _tokenStorage.readAccessToken();

      if (accessToken == null || accessToken.isEmpty) {
        throw const ApiException(
          type: ApiErrorType.unauthorized,
          message: 'You are not signed in.',
        );
      }

      headers['Authorization'] = 'Bearer $accessToken';
    }

    return Options(
      headers: headers.isNotEmpty ? headers : null,
      contentType: contentType,
      responseType: responseType,
    );
  }

  Future<Response<T>> _send<T>(
    Future<Response<T>> Function() request, {
    bool requiresAuth = true,
    bool isRetry = false,
  }) async {
    try {
      return await request();
    } on DioException catch (exception) {
      final statusCode = exception.response?.statusCode;

      // Only attempt refresh for protected requests that haven't been retried yet
      if (statusCode == 401 && requiresAuth && !isRetry) {
        _refreshFuture ??= _performRefresh();
        final refreshSucceeded = await _refreshFuture!;

        if (refreshSucceeded) {
          // Retry the original request once with updated token header
          return _send(request, requiresAuth: requiresAuth, isRetry: true);
        }
      }

      throw _mapDioException(exception);
    }
  }

  Future<bool> _performRefresh() async {
    try {
      final refreshToken = await _tokenStorage.readRefreshToken();

      // Call /api/v1/auth/refresh using _dio directly (so it doesn't trigger _send interceptor)
      final response = await _dio.post<Map<String, dynamic>>(
        '/api/v1/auth/refresh',
        data: refreshToken != null ? {'refresh_token': refreshToken} : null,
        options: Options(contentType: 'application/json'),
      );

      final data = response.data;
      if (data == null) return false;

      final newAccessToken = data['access_token'] as String?;
      final newRefreshToken = data['refresh_token'] as String?;

      if (newAccessToken != null && newAccessToken.isNotEmpty) {
        await _tokenStorage.saveTokens(
          accessToken: newAccessToken,
          refreshToken: newRefreshToken ?? refreshToken,
        );
        return true;
      }
      return false;
    } on DioException catch (e) {
      if (e.response?.statusCode == 401) {
        await _tokenStorage.clearTokens();
        return false;
      }

      if (e.type == DioExceptionType.connectionError ||
          e.type == DioExceptionType.connectionTimeout ||
          e.type == DioExceptionType.receiveTimeout) {
        throw const ApiException(
          type: ApiErrorType.network,
          message: 'Network error during refresh token.',
        );
      }
      return false;
    } finally {
      _refreshFuture = null;
    }
  }

  ApiException _mapDioException(DioException exception) {
    final statusCode = exception.response?.statusCode;

    if (statusCode != null) {
      if (statusCode == 400 || statusCode == 422) {
        return ApiException(
          type: ApiErrorType.validation,
          message: 'Some information was not accepted. Check your entries',
          statusCode: statusCode,
        );
      }

      if (statusCode == 401) {
        return ApiException(
          type: ApiErrorType.unauthorized,
          message: 'Authentication was not accepted',
          statusCode: statusCode,
        );
      }

      if (statusCode == 403) {
        return ApiException(
          type: ApiErrorType.forbidden,
          message: 'You do not have permission to perform this action',
          statusCode: statusCode,
        );
      }

      if (statusCode == 404) {
        return ApiException(
          type: ApiErrorType.notFound,
          message: 'The requeseted information was not found',
          statusCode: statusCode,
        );
      }

      if (statusCode >= 500) {
        return ApiException(
          type: ApiErrorType.server,
          message: 'Server error. Please try again later',
          statusCode: statusCode,
        );
      }

      return ApiException(
        type: ApiErrorType.unknown,
        message: 'The request could not be completed',
        statusCode: statusCode,
      );
    }

    switch (exception.type) {
      case DioExceptionType.connectionTimeout:
      case DioExceptionType.receiveTimeout:
      case DioExceptionType.sendTimeout:
      case DioExceptionType.connectionError:
      case DioExceptionType.transformTimeout:
        return const ApiException(
          type: ApiErrorType.network,
          message: 'Unable to connect. Check your internet connection.',
        );
      case DioExceptionType.badCertificate:
        return const ApiException(
          type: ApiErrorType.network,
          message: 'Could not establish a secure connection.',
        );
      case DioExceptionType.cancel:
        return const ApiException(
          type: ApiErrorType.unknown,
          message: 'The request was cancelled.',
        );
      case DioExceptionType.badResponse:
      case DioExceptionType.unknown:
        return const ApiException(
          type: ApiErrorType.unknown,
          message: 'An unexpected error occured. Please try again.',
        );
    }
  }
}

extension ApiClientListExtension on ApiClient {
  Future<List<T>> fetchList<T>(
    String path,
    T Function(Map<String, dynamic> json) toDomain, {
    Map<String, dynamic>? queryParameters,
  }) async {
    final response = await get<List<dynamic>>(
      path,
      queryParameters: queryParameters,
    );
    final rawList = response.data ?? const <dynamic>[];

    return rawList
        .map((item) => toDomain(item as Map<String, dynamic>))
        .toList();
  }
}
