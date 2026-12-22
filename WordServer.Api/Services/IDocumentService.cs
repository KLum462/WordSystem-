using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using WordClient.Core.Models;
using WordServer.Api.Data.Entities;

namespace WordServer.Api.Services
{
    public interface IDocumentService
    {
        Task<List<DocumentSummaryDto>> GetAllAsync(string? search = null);
        Task<ServiceResult<DocumentDto>> GetByIdAsync(string id);
        Task<ServiceResult<ExportedFileResult>> ExportDocxAsync(string id);
        Task<ServiceResult<DocumentDto>> CreateAsync(DocumentDto? doc, UserEntity? authUser);
        Task<ServiceResult<DocumentDto>> UpdateAsync(string id, DocumentDto? doc, UserEntity? authUser);
        Task<ServiceResult<bool>> DeleteAsync(string id, UserEntity? authUser = null);
        Task<ServiceResult<DocumentDto>> RestoreVersionAsync(string id, int versionNumber, UserEntity? authUser);
        Task<ServiceResult<DocumentVersionDiffDto>> GetVersionDiffAsync(string documentId, int fromVersion, int toVersion);
        Task<ServiceResult<DocumentProcessResponse>> ProcessAsync(DocumentProcessRequest? request, long? requestContentLength, string? clientIp);
        Task<ServiceResult<DocumentCheckResult>> CheckAsync(DocumentCheckRequest? request, string? clientIp);
        Task<ServiceResult<DocumentUploadResponse>> UploadDocxAsync(Stream? fileStream, string? originalFileName, long fileLength, long? requestContentLength, string? clientIp);
        List<DocumentUploadResponse> ListUploads();
        ServiceResult<DownloadFileStreamResult> OpenUploadedFile(string fileName);
    }
}
