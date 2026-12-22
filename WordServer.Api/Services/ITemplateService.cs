using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using WordClient.Core.Models;
using WordServer.Api.Data.Entities;

namespace WordServer.Api.Services
{
    public interface ITemplateService
    {
        Task<PagedResult<TemplateSummaryDto>> GetAllAsync(int? categoryId = null, string? search = null, int? page = null, int? pageSize = null);
        Task<ServiceResult<TemplateDto>> GetByIdAsync(string id);
        Task<ServiceResult<ExportedFileResult>> ExportDocxAsync(string id);
        Task<ServiceResult<ExportedFileResult>> BatchGenerateZipAsync(string templateId, BatchGenerateRequest? request, UserEntity? authUser = null);
        Task<ServiceResult<TemplateDto>> CreateAsync(TemplateDto? dto);
        Task<ServiceResult<TemplateDto>> ImportFromWordStreamAsync(
            Stream? fileStream,
            string? originalFileName,
            long fileLength,
            string? id = null,
            string? name = null,
            string? description = null,
            int? categoryId = null);
        Task<ServiceResult<TemplateDto>> UpdateAsync(string id, TemplateDto? dto);
        Task<ServiceResult<TemplateDto>> UpdateCategoryAsync(string id, int? categoryId);
        Task<ServiceResult<bool>> DeleteAsync(string id);
    }
}
