using System;
using System.Security.Claims;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.ModelBinding;
using Microsoft.AspNetCore.RateLimiting;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Logging;
using WordClient.Core.Models;
using WordServer.Api.Data;
using WordServer.Api.Data.Entities;
using WordServer.Api.Middleware;
using WordServer.Api.Services;

namespace WordServer.Api.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class AuthController : ControllerBase
    {
        private const int MinimumPasswordLength = 8;

        private readonly AppDbContext _db;
        private readonly SessionTokenService _sessionTokenService;
        private readonly ILogger<AuthController> _logger;

        public AuthController(
            AppDbContext db,
            SessionTokenService sessionTokenService,
            ILogger<AuthController> logger)
        {
            _db = db;
            _sessionTokenService = sessionTokenService;
            _logger = logger;
        }

        [AllowAnonymous]
        [EnableRateLimiting("login")]
        [HttpPost("login")]
        public async Task<IActionResult> Login([FromBody] LoginRequest? request)
        {
            if (request == null || string.IsNullOrWhiteSpace(request.Username) || string.IsNullOrEmpty(request.Password))
            {
                return BadRequest(new AuthValidateResponse
                {
                    Valid = false,
                    Message = "Необходимо указать логин и пароль."
                });
            }

            var username = request.Username.Trim();
            var user = await _db.Users.FirstOrDefaultAsync(u => u.Username == username);

            // Always run PBKDF2 verification (even when user is null) to prevent timing side-channel user enumeration
            var hashToVerify = user != null && !string.IsNullOrWhiteSpace(user.PasswordHash)
                ? user.PasswordHash
                : PasswordHasher.DummyHash;
            bool passwordValid = PasswordHasher.VerifyPassword(request.Password, hashToVerify);

            if (user == null || !passwordValid)
            {
                _logger.LogWarning("Failed login attempt for username '{Username}'.", username);
                return Unauthorized(new AuthValidateResponse
                {
                    Valid = false,
                    Message = "Неверный логин или пароль."
                });
            }

            if (!user.IsActive)
            {
                _logger.LogWarning("Deactivated user '{Username}' attempted login.", username);
                return Unauthorized(new AuthValidateResponse
                {
                    Valid = false,
                    Message = "Учётная запись отключена администратором."
                });
            }

            // Issue short-lived HMAC-signed session token accepted by ApiKeyAuthenticationHandler
            var sessionToken = _sessionTokenService.IssueToken(user);

            _logger.LogInformation("User '{Username}' ({Role}) logged in via username/password.", user.Username, user.Role);
            return Ok(new AuthValidateResponse
            {
                Valid = true,
                Message = $"Вход выполнен: {user.FullName} ({user.Role}).",
                User = user.Username,
                FullName = user.FullName,
                Role = user.Role,
                ApiKey = sessionToken
            });
        }

        [Authorize]
        [HttpPost("change-password")]
        public async Task<IActionResult> ChangePassword([FromBody] ChangePasswordRequest? request)
        {
            if (request == null ||
                string.IsNullOrWhiteSpace(request.Username) ||
                string.IsNullOrWhiteSpace(request.NewPassword))
            {
                return BadRequest(new ErrorResponse { Error = "Необходимо указать логин и новый пароль." });
            }

            if (request.NewPassword.Length < MinimumPasswordLength)
            {
                return BadRequest(new ErrorResponse { Error = $"Новый пароль должен содержать не менее {MinimumPasswordLength} символов." });
            }

            var targetUsername = request.Username.Trim();
            var currentUsername = User.Identity?.Name;
            var isAdmin = User.IsInRole("Admin");
            var isSelf = !string.IsNullOrWhiteSpace(currentUsername) &&
                         string.Equals(currentUsername, targetUsername, StringComparison.OrdinalIgnoreCase);

            if (!isSelf && !isAdmin)
            {
                _logger.LogWarning("User '{Actor}' attempted to change password for '{Target}' without Admin role.",
                    currentUsername ?? "unknown", targetUsername);
                return StatusCode(StatusCodes.Status403Forbidden,
                    new ErrorResponse { Error = "Вы можете изменить только собственный пароль." });
            }

            if (isSelf && string.IsNullOrEmpty(request.CurrentPassword))
            {
                return BadRequest(new ErrorResponse { Error = "Необходимо указать текущий пароль." });
            }

            var user = await _db.Users.FirstOrDefaultAsync(u => u.Username == targetUsername);

            if (isSelf || !string.IsNullOrEmpty(request.CurrentPassword))
            {
                var hashToVerify = user != null && !string.IsNullOrWhiteSpace(user.PasswordHash)
                    ? user.PasswordHash
                    : PasswordHasher.DummyHash;
                bool currentPasswordValid = PasswordHasher.VerifyPassword(request.CurrentPassword ?? string.Empty, hashToVerify);

                if (user == null || !currentPasswordValid)
                {
                    _logger.LogWarning("Failed password change attempt for username '{Username}'.", targetUsername);
                    return Unauthorized(new ErrorResponse { Error = "Неверный логин или текущий пароль." });
                }
            }
            else if (user == null)
            {
                PasswordHasher.VerifyPassword(request.NewPassword, PasswordHasher.DummyHash);
                return NotFound(new ErrorResponse { Error = $"Пользователь '{targetUsername}' не найден." });
            }

            if (!user.IsActive && !isAdmin)
            {
                return Unauthorized(new ErrorResponse { Error = "Учётная запись отключена администратором." });
            }

            user.PasswordHash = PasswordHasher.HashPassword(request.NewPassword);

            // Rotate API key on password change (also invalidates prior HMAC session tokens bound to ApiKeyHash)
            var rotatedApiKey = ApiKeyHelper.GenerateApiKey();
            user.ApiKey = string.Empty;
            user.ApiKeyPrefix = ApiKeyHelper.GetPrefix(rotatedApiKey);
            user.ApiKeyHash = ApiKeyHelper.ComputeHash(rotatedApiKey);

            await _db.SaveChangesAsync();

            _logger.LogInformation("Password changed and API key rotated for user '{Username}' by '{Actor}'.",
                user.Username, currentUsername ?? "unknown");
            return Ok(new
            {
                message = $"Пароль для пользователя '{user.Username}' успешно изменён.",
                apiKey = rotatedApiKey
            });
        }

        [Authorize]
        [HttpPost("validate")]
        public IActionResult ValidateAuth([FromBody(EmptyBodyBehavior = EmptyBodyBehavior.Allow)] AuthValidateRequest? _ = null)
        {
            if (HttpContext.Items.TryGetValue(ApiKeyAuthenticationHandler.AuthenticatedUserItemKey, out var userObj) &&
                userObj is UserEntity authenticatedUser)
            {
                return Ok(new AuthValidateResponse
                {
                    Valid = true,
                    Message = $"API Key is valid. Access granted to {authenticatedUser.FullName} ({authenticatedUser.Role}).",
                    User = authenticatedUser.Username,
                    FullName = authenticatedUser.FullName,
                    Role = authenticatedUser.Role
                });
            }

            var username = User.Identity?.Name ?? "service-account";
            var fullName = User.FindFirst(ClaimTypes.GivenName)?.Value ?? "Configured Service Account";
            var role = User.FindFirst(ClaimTypes.Role)?.Value ?? "Service";

            return Ok(new AuthValidateResponse
            {
                Valid = true,
                Message = "API Key is valid (configured fallback key).",
                User = username,
                FullName = fullName,
                Role = role
            });
        }
    }
}
