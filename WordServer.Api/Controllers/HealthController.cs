using System;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using WordServer.Api.Data;

namespace WordServer.Api.Controllers
{
    [AllowAnonymous]
    [ApiController]
    [Route("api/[controller]")]
    public class HealthController : ControllerBase
    {
        private readonly AppDbContext _db;

        public HealthController(AppDbContext db)
        {
            _db = db;
        }

        [HttpGet]
        public async Task<IActionResult> GetHealth()
        {
            bool dbConnected = false;
            try
            {
                dbConnected = await _db.Database.CanConnectAsync();
            }
            catch
            {
                dbConnected = false;
            }

            var payload = new
            {
                status = dbConnected ? "Healthy" : "Degraded",
                databaseConnected = dbConnected,
                timestamp = DateTime.UtcNow,
                version = "1.0.0"
            };

            if (!dbConnected)
            {
                return StatusCode(StatusCodes.Status503ServiceUnavailable, payload);
            }

            return Ok(payload);
        }
    }
}
