using System;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Security.Claims;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Http;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using WordServer.Api.Data;
using WordServer.Api.Data.Entities;
using WordServer.Api.Services;

namespace WordServer.Api.Middleware
{
    public class ApiKeyAuthenticationHandler : AuthenticationHandler<AuthenticationSchemeOptions>
    {
        public const string SchemeName = "ApiKey";
        public const string ApiKeyHeaderName = "X-API-Key";
        public const string AuthenticatedUserItemKey = "AuthenticatedUser";
        private const string AuthFailureMessageItemKey = "ApiKeyAuthFailureMessage";

        private readonly AppDbContext _db;
        private readonly IConfiguration _configuration;
        private readonly SessionTokenService _sessionTokenService;

        public ApiKeyAuthenticationHandler(
            IOptionsMonitor<AuthenticationSchemeOptions> options,
            ILoggerFactory logger,
            UrlEncoder encoder,
            AppDbContext db,
            IConfiguration configuration,
            SessionTokenService sessionTokenService)
            : base(options, logger, encoder)
        {
            _db = db;
            _configuration = configuration;
            _sessionTokenService = sessionTokenService;
        }

        protected override async Task<AuthenticateResult> HandleAuthenticateAsync()
        {
            if (!Request.Headers.TryGetValue(ApiKeyHeaderName, out var extractedApiKeyValues))
            {
                return AuthenticateResult.NoResult();
            }

            var extractedApiKey = extractedApiKeyValues.FirstOrDefault()?.Trim();
            if (string.IsNullOrWhiteSpace(extractedApiKey))
            {
                Logger.LogWarning("Empty {HeaderName} header for {Method} {Path}", ApiKeyHeaderName, Request.Method, Request.Path);
                Context.Items[AuthFailureMessageItemKey] = "Unauthorized. Empty X-API-Key header.";
                return AuthenticateResult.Fail("Empty X-API-Key header.");
            }

            var useDatabaseUsers = _configuration.GetValue<bool>("Authentication:UseDatabaseUsers", true);
            if (useDatabaseUsers)
            {
                // 1. Short-lived HMAC-signed session token issued by POST /api/auth/login
                if (SessionTokenService.IsSessionToken(extractedApiKey))
                {
                    if (_sessionTokenService.TryValidateToken(extractedApiKey, out int userId, out string keyVersion))
                    {
                        var tokenUser = await _db.Users
                            .AsNoTracking()
                            .FirstOrDefaultAsync(u => u.Id == userId);

                        if (tokenUser != null && SessionTokenService.MatchesUserKeyVersion(keyVersion, tokenUser.ApiKeyHash))
                        {
                            if (!tokenUser.IsActive)
                            {
                                Logger.LogWarning("Deactivated user '{Username}' attempted access via session token to {Method} {Path}",
                                    tokenUser.Username, Request.Method, Request.Path);
                                Context.Items[AuthFailureMessageItemKey] = "Unauthorized. User account is deactivated.";
                                return AuthenticateResult.Fail("User account is deactivated.");
                            }

                            Logger.LogInformation("Authenticated user '{Username}' ({Role}) via session token for {Method} {Path}",
                                tokenUser.Username, tokenUser.Role, Request.Method, Request.Path);
                            return CreateSuccessResult(tokenUser);
                        }
                    }

                    Logger.LogWarning("Invalid or expired session token for {Method} {Path}", Request.Method, Request.Path);
                    Context.Items[AuthFailureMessageItemKey] = "Unauthorized. Invalid or expired session token.";
                    return AuthenticateResult.Fail("Invalid or expired session token.");
                }

                // 2. Database API key lookup by indexed prefix + constant-time SHA-256 hash comparison
                var prefix = ApiKeyHelper.GetPrefix(extractedApiKey);
                var candidates = await _db.Users
                    .AsNoTracking()
                    .Where(u => u.ApiKeyPrefix == prefix)
                    .ToListAsync();

                UserEntity? matchedUser = null;
                foreach (var candidate in candidates)
                {
                    if (ApiKeyHelper.VerifyApiKey(extractedApiKey, candidate.ApiKeyHash))
                    {
                        matchedUser = candidate;
                    }
                }

                if (matchedUser != null)
                {
                    if (!matchedUser.IsActive)
                    {
                        Logger.LogWarning("Deactivated user '{Username}' attempted access to {Method} {Path}",
                            matchedUser.Username, Request.Method, Request.Path);
                        Context.Items[AuthFailureMessageItemKey] = "Unauthorized. User account is deactivated.";
                        return AuthenticateResult.Fail("User account is deactivated.");
                    }

                    Logger.LogInformation("Authenticated user '{Username}' ({Role}) for {Method} {Path}",
                        matchedUser.Username, matchedUser.Role, Request.Method, Request.Path);
                    return CreateSuccessResult(matchedUser);
                }
            }

            // 3. Optional fallback keys from configuration (empty by default), compared in constant time
            var fallbackKeys = _configuration.GetSection("Authentication:FallbackApiKeys").Get<string[]>()
                               ?? _configuration.GetSection("Authentication:ApiKeys").Get<string[]>()
                               ?? Array.Empty<string>();

            bool matchedFallback = false;
            foreach (var fallbackKey in fallbackKeys)
            {
                if (!string.IsNullOrEmpty(fallbackKey) &&
                    ApiKeyHelper.FixedTimeStringEquals(extractedApiKey, fallbackKey))
                {
                    matchedFallback = true;
                }
            }

            if (matchedFallback)
            {
                Logger.LogInformation("Authenticated configured fallback API key ({MaskedKey}) for {Method} {Path}",
                    MaskKey(extractedApiKey), Request.Method, Request.Path);

                var claims = new[]
                {
                    new Claim(ClaimTypes.NameIdentifier, "service-account"),
                    new Claim(ClaimTypes.Name, "service-account"),
                    new Claim(ClaimTypes.GivenName, "Configured Service Account"),
                    new Claim(ClaimTypes.Role, "Service")
                };

                var identity = new ClaimsIdentity(claims, Scheme.Name);
                var principal = new ClaimsPrincipal(identity);
                return AuthenticateResult.Success(new AuthenticationTicket(principal, Scheme.Name));
            }

            Logger.LogWarning("Invalid {HeaderName} ({MaskedKey}) for path {Path}",
                ApiKeyHeaderName, MaskKey(extractedApiKey), Request.Path);
            Context.Items[AuthFailureMessageItemKey] = "Unauthorized. Invalid X-API-Key header.";
            return AuthenticateResult.Fail("Invalid X-API-Key header.");
        }

        protected override async Task HandleChallengeAsync(AuthenticationProperties properties)
        {
            var message = Context.Items.TryGetValue(AuthFailureMessageItemKey, out var msgObj) && msgObj is string msg
                ? msg
                : "Unauthorized. Missing X-API-Key header.";

            Response.StatusCode = (int)HttpStatusCode.Unauthorized;
            Response.ContentType = "application/json";
            await Response.WriteAsync(JsonSerializer.Serialize(new { error = message }));
        }

        protected override async Task HandleForbiddenAsync(AuthenticationProperties properties)
        {
            Response.StatusCode = (int)HttpStatusCode.Forbidden;
            Response.ContentType = "application/json";
            await Response.WriteAsync(JsonSerializer.Serialize(new
            {
                error = "Forbidden. You do not have permission to perform this action."
            }));
        }

        private AuthenticateResult CreateSuccessResult(UserEntity user)
        {
            Context.Items[AuthenticatedUserItemKey] = user;

            var claims = new[]
            {
                new Claim(ClaimTypes.NameIdentifier, user.Id.ToString(CultureInfo.InvariantCulture)),
                new Claim(ClaimTypes.Name, user.Username),
                new Claim(ClaimTypes.Role, user.Role),
                new Claim(ClaimTypes.GivenName, string.IsNullOrWhiteSpace(user.FullName) ? user.Username : user.FullName)
            };

            var identity = new ClaimsIdentity(claims, Scheme.Name);
            var principal = new ClaimsPrincipal(identity);
            return AuthenticateResult.Success(new AuthenticationTicket(principal, Scheme.Name));
        }

        private static string MaskKey(string key)
        {
            if (key.Length <= 4) return "****";
            return key.Substring(0, 4) + new string('*', Math.Min(8, key.Length - 4));
        }
    }
}
