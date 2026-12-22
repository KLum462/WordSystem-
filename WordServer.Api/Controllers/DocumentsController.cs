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
    public class DocumentsController : ControllerBase
    {
        private const long DefaultMaxAllowedSizeBytes = 104_857_600; // 100 MB
        private readonly IDocumentService _documentService;

        public DocumentsController(IDocumentService documentService)
        {
            _documentService = documentService;
        }

        private UserEntity? CurrentUser =>
            HttpContext.Items.TryGetValue(ApiKeyAuthenticationHandler.AuthenticatedUserItemKey, out var uObj)
                ? uObj as UserEntity
                : null;

        private string? ClientIp => HttpContext.Connection.RemoteIpAddress?.ToString();

        [HttpGet]
        public async Task<IActionResult> GetAllDocuments(
            [FromQuery] string? search = null,
            [FromQuery] int? page = null,
            [FromQuery] int? pageSize = null)
        {
            var paged = await _documentService.GetAllAsync(search, page, pageSize);
            Response.Headers["X-Total-Count"] = paged.TotalCount.ToString();
            return Ok(paged.Items);
        }

        [HttpGet("{id}")]
        public async Task<IActionResult> GetDocument(string id)
        {
            var result = await _documentService.GetByIdAsync(id);
            return ToActionResult(result);
        }

        [HttpGet("{id}/export-docx")]
        public async Task<IActionResult> ExportDocumentDocx(string id)
        {
            var result = await _documentService.ExportDocxAsync(id);
            if (!result.IsSuccess || result.Value == null)
            {
                return StatusCode(result.StatusCode, new ErrorResponse { Error = result.Error ?? "Export failed." });
            }

            return File(result.Value.Bytes, result.Value.ContentType, result.Value.FileName);
        }

        [HttpPost]
        public async Task<IActionResult> CreateDocument([FromBody] DocumentDto? doc)
        {
            var result = await _documentService.CreateAsync(doc, CurrentUser);
            if (!result.IsSuccess || result.Value == null)
            {
                return StatusCode(result.StatusCode, new ErrorResponse { Error = result.Error ?? "Create failed." });
            }

            return CreatedAtAction(nameof(GetDocument), new { id = result.Value.Id }, result.Value);
        }

        [HttpPut("{id}")]
        public async Task<IActionResult> UpdateDocument(string id, [FromBody] DocumentDto? doc)
        {
            var result = await _documentService.UpdateAsync(id, doc, CurrentUser);
            return ToActionResult(result);
        }

        [HttpDelete("{id}")]
        public async Task<IActionResult> DeleteDocument(string id)
        {
            var result = await _documentService.DeleteAsync(id, CurrentUser);
            return result.IsSuccess
                ? NoContent()
                : StatusCode(result.StatusCode, new ErrorResponse { Error = result.Error ?? "Delete failed." });
        }

        [HttpPost("{id}/versions/{versionNumber:int}/restore")]
        public async Task<IActionResult> RestoreDocumentVersion(string id, int versionNumber)
        {
            var result = await _documentService.RestoreVersionAsync(id, versionNumber, CurrentUser);
            return ToActionResult(result);
        }

        [HttpGet("{id}/versions/{v1:int}/diff/{v2:int}")]
        public async Task<IActionResult> DiffDocumentVersions(string id, int v1, int v2)
        {
            var result = await _documentService.GetVersionDiffAsync(id, v1, v2);
            return ToActionResult(result);
        }

        [HttpPost("process")]
        [RequestSizeLimit(DefaultMaxAllowedSizeBytes)]
        public async Task<IActionResult> ProcessDocument([FromBody] DocumentProcessRequest? request)
        {
            var result = await _documentService.ProcessAsync(request, Request.ContentLength, ClientIp);
            return ToActionResult(result);
        }

        [HttpPost("check")]
        public async Task<IActionResult> CheckDocument([FromBody] DocumentCheckRequest? request)
        {
            var result = await _documentService.CheckAsync(request, ClientIp);
            return ToActionResult(result);
        }

        [HttpPost("{id}/auto-fix")]
        public async Task<IActionResult> AutoFixDocument(string id, [FromBody] DocumentAutoFixRequest? request)
        {
            var result = await _documentService.AutoFixAsync(id, request, CurrentUser, ClientIp);
            return ToActionResult(result);
        }

        [HttpPost("auto-fix-preview")]
        public IActionResult AutoFixDocumentPreview([FromBody] DocumentAutoFixRequest? request)
        {
            var result = _documentService.AutoFixPreview(request);
            return ToActionResult(result);
        }

        [HttpPost("upload")]
        [RequestSizeLimit(DefaultMaxAllowedSizeBytes)]
        [RequestFormLimits(MultipartBodyLengthLimit = DefaultMaxAllowedSizeBytes)]
        public async Task<IActionResult> UploadDocument(IFormFile? file)
        {
            await using var stream = file?.OpenReadStream();
            var result = await _documentService.UploadDocxAsync(
                stream,
                file?.FileName,
                file?.Length ?? 0,
                Request.ContentLength,
                ClientIp);

            if (!result.IsSuccess || result.Value == null)
            {
                return StatusCode(result.StatusCode, new ErrorResponse { Error = result.Error ?? "Upload failed." });
            }

            return CreatedAtAction(nameof(DownloadUploadedDocument), new { fileName = result.Value.StoredFileName }, result.Value);
        }

        [HttpGet("uploads")]
        public IActionResult ListUploadedDocuments()
        {
            return Ok(_documentService.ListUploads());
        }

        [HttpGet("uploads/{fileName}")]
        public IActionResult DownloadUploadedDocument(string fileName)
        {
            var result = _documentService.OpenUploadedFile(fileName);
            if (!result.IsSuccess || result.Value == null)
            {
                return StatusCode(result.StatusCode, new ErrorResponse { Error = result.Error ?? "File not found." });
            }

            return File(result.Value.Stream, result.Value.ContentType, result.Value.FileName);
        }

        private IActionResult ToActionResult<T>(ServiceResult<T> result) =>
            result.IsSuccess
                ? StatusCode(result.StatusCode, result.Value)
                : StatusCode(result.StatusCode, new ErrorResponse { Error = result.Error ?? "Request failed." });
    }
}
