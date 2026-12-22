using System.Threading.Tasks;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using WordClient.Core.Models;
using WordServer.Api.Data.Entities;
using WordServer.Api.Middleware;
using WordServer.Api.Services;

namespace WordServer.Api.Controllers
{
    [Authorize]
    [ApiController]
    [Route("api/[controller]")]
    [Route("api/template")]
    public class TemplatesController : ControllerBase
    {
        private readonly ITemplateService _templateService;

        public TemplatesController(ITemplateService templateService)
        {
            _templateService = templateService;
        }

        private UserEntity? CurrentUser =>
            HttpContext.Items.TryGetValue(ApiKeyAuthenticationHandler.AuthenticatedUserItemKey, out var uObj)
                ? uObj as UserEntity
                : null;

        [HttpGet]
        public async Task<IActionResult> GetAllTemplates(
            [FromQuery] int? categoryId = null,
            [FromQuery] string? search = null,
            [FromQuery] int? page = null,
            [FromQuery] int? pageSize = null)
        {
            var paged = await _templateService.GetAllAsync(categoryId, search, page, pageSize);
            Response.Headers["X-Total-Count"] = paged.TotalCount.ToString();
            return Ok(paged.Items);
        }

        [HttpGet("{id}")]
        public async Task<IActionResult> GetTemplateById(string id)
        {
            var result = await _templateService.GetByIdAsync(id);
            return ToActionResult(result);
        }

        [HttpGet("{id}/export-docx")]
        public async Task<IActionResult> ExportTemplateDocx(string id)
        {
            var result = await _templateService.ExportDocxAsync(id);
            if (!result.IsSuccess || result.Value == null)
            {
                return StatusCode(result.StatusCode, new ErrorResponse { Error = result.Error ?? "Export failed." });
            }

            return File(result.Value.Bytes, result.Value.ContentType, result.Value.FileName);
        }

        [HttpPost("{id}/batch-generate")]
        public async Task<IActionResult> BatchGenerateZip(string id, [FromBody] BatchGenerateRequest? request)
        {
            var result = await _templateService.BatchGenerateZipAsync(id, request, CurrentUser);
            if (!result.IsSuccess || result.Value == null)
            {
                return StatusCode(result.StatusCode, new ErrorResponse { Error = result.Error ?? "Batch generation failed." });
            }

            return File(result.Value.Bytes, result.Value.ContentType, result.Value.FileName);
        }

        [HttpPost]
        public async Task<IActionResult> CreateTemplate([FromBody] TemplateDto? dto)
        {
            var result = await _templateService.CreateAsync(dto);
            if (!result.IsSuccess || result.Value == null)
            {
                return StatusCode(result.StatusCode, new ErrorResponse { Error = result.Error ?? "Create failed." });
            }

            return CreatedAtAction(nameof(GetTemplateById), new { id = result.Value.Id }, result.Value);
        }

        [HttpPost("import")]
        [RequestSizeLimit(104_857_600)]
        [RequestFormLimits(MultipartBodyLengthLimit = 104_857_600)]
        public async Task<IActionResult> ImportTemplateFromWordFile(
            IFormFile? file,
            [FromForm] string? id = null,
            [FromForm] string? name = null,
            [FromForm] string? description = null,
            [FromForm] int? categoryId = null)
        {
            await using var stream = file?.OpenReadStream();
            var result = await _templateService.ImportFromWordStreamAsync(
                stream,
                file?.FileName,
                file?.Length ?? 0,
                id,
                name,
                description,
                categoryId);

            if (!result.IsSuccess || result.Value == null)
            {
                return StatusCode(result.StatusCode, new ErrorResponse { Error = result.Error ?? "Import failed." });
            }

            return CreatedAtAction(nameof(GetTemplateById), new { id = result.Value.Id }, result.Value);
        }

        [HttpPut("{id}")]
        public async Task<IActionResult> UpdateTemplate(string id, [FromBody] TemplateDto? dto)
        {
            var result = await _templateService.UpdateAsync(id, dto);
            return ToActionResult(result);
        }

        [HttpPatch("{id}/category")]
        public async Task<IActionResult> UpdateTemplateCategory(string id, [FromBody] UpdateTemplateCategoryRequest? request)
        {
            if (request == null)
            {
                return BadRequest(new ErrorResponse { Error = "Category payload is required." });
            }

            var result = await _templateService.UpdateCategoryAsync(id, request.CategoryId);
            return ToActionResult(result);
        }

        [Authorize(Roles = "Admin")]
        [HttpDelete("{id}")]
        public async Task<IActionResult> DeleteTemplate(string id)
        {
            var result = await _templateService.DeleteAsync(id);
            return result.IsSuccess
                ? NoContent()
                : StatusCode(result.StatusCode, new ErrorResponse { Error = result.Error ?? "Delete failed." });
        }

        private IActionResult ToActionResult<T>(ServiceResult<T> result) =>
            result.IsSuccess
                ? StatusCode(result.StatusCode, result.Value)
                : StatusCode(result.StatusCode, new ErrorResponse { Error = result.Error ?? "Request failed." });
    }
}
