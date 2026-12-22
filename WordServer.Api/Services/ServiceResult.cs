using Microsoft.AspNetCore.Http;

namespace WordServer.Api.Services
{
    /// <summary>
    /// Uniform service-layer operation result enabling thin HTTP controllers
    /// and direct unit testing of business logic without HttpContext dependencies.
    /// </summary>
    public sealed class ServiceResult<T>
    {
        public int StatusCode { get; }
        public T? Value { get; }
        public string? Error { get; }
        public bool IsSuccess => StatusCode >= 200 && StatusCode < 300;

        private ServiceResult(int statusCode, T? value, string? error)
        {
            StatusCode = statusCode;
            Value = value;
            Error = error;
        }

        public static ServiceResult<T> Ok(T value) => new(StatusCodes.Status200OK, value, null);
        public static ServiceResult<T> Created(T value) => new(StatusCodes.Status201Created, value, null);
        public static ServiceResult<T> NoContent() => new(StatusCodes.Status204NoContent, default, null);
        public static ServiceResult<T> BadRequest(string error) => new(StatusCodes.Status400BadRequest, default, error);
        public static ServiceResult<T> Forbidden(string error) => new(StatusCodes.Status403Forbidden, default, error);
        public static ServiceResult<T> NotFound(string error) => new(StatusCodes.Status404NotFound, default, error);
        public static ServiceResult<T> Conflict(string error) => new(StatusCodes.Status409Conflict, default, error);
        public static ServiceResult<T> PayloadTooLarge(string error) => new(StatusCodes.Status413PayloadTooLarge, default, error);
    }

    public sealed class ExportedFileResult
    {
        public byte[] Bytes { get; init; } = System.Array.Empty<byte>();
        public string ContentType { get; init; } = "application/octet-stream";
        public string FileName { get; init; } = string.Empty;
    }

    public sealed class DownloadFileStreamResult
    {
        public System.IO.Stream Stream { get; init; } = System.IO.Stream.Null;
        public string ContentType { get; init; } = "application/octet-stream";
        public string FileName { get; init; } = string.Empty;
    }

    public sealed class PagedResult<T>
    {
        public System.Collections.Generic.List<T> Items { get; init; } = new();
        public int TotalCount { get; init; }
        public int? Page { get; init; }
        public int? PageSize { get; init; }
    }
}
