using System;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using WordClient.Core.Models;
using WordClient.Core.Operations;
using WordServer.Api.Data;
using WordServer.Api.Data.Entities;
using WordServer.Api.Services;

namespace WordServer.Api.Controllers
{
    [Authorize]
    [ApiController]
    [Route("api/[controller]")]
    public class TextController : ControllerBase
    {
        private readonly AppDbContext _db;
        private readonly TextProcessingService _textService;

        public TextController(AppDbContext db, TextProcessingService textService)
        {
            _db = db;
            _textService = textService;
        }

        [HttpGet("operations")]
        public IActionResult GetSupportedOperations()
        {
            return Ok(TextOperations.OperationsNames());
        }

        [HttpPost("process")]
        [RequestSizeLimit(10_485_760)]
        public async Task<IActionResult> ProcessText([FromBody] TextProcessRequest request)
        {
            if (request == null || request.Text == null)
            {
                return BadRequest(new ErrorResponse { Error = "Text cannot be null." });
            }

            if (!TextProcessingService.TryGetOperation(request, out var op, out var error))
            {
                return BadRequest(new ErrorResponse { Error = error });
            }

            _textService.TryProcess(request.Text, op, out var result, out _);

            var historyEntry = new ProcessingHistoryEntity
            {
                DocumentId = string.IsNullOrWhiteSpace(request.DocumentId) ? "selected-text" : request.DocumentId.Trim(),
                Operation = op.Name(),
                InputLength = request.Text.Length,
                ResultLength = result.Length,
                ClientIp = HttpContext.Connection.RemoteIpAddress?.ToString(),
                Timestamp = DateTime.UtcNow
            };

            _db.ProcessingHistory.Add(historyEntry);
            await _db.SaveChangesAsync();

            return Ok(new TextProcessResponse
            {
                Id = historyEntry.Id,
                Result = result
            });
        }
    }
}
