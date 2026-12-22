using System;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using Microsoft.Data.Sqlite;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.DependencyInjection;
using WordClient.Core.Models;
using WordServer.Api.Data;
using WordServer.Api.Services;
using Xunit;
using static WordServer.Tests.TestConstants;

namespace WordServer.Tests
{
    public class AuthTests : IClassFixture<CustomWebApplicationFactory>
    {
        private readonly CustomWebApplicationFactory _factory;
        private readonly HttpClient _client;

        public AuthTests(CustomWebApplicationFactory factory)
        {
            _factory = factory;
            _client = factory.CreateClient();
        }

        [Fact]
        public async Task AuthValidate_WithValidKey_ReturnsSuccess()
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/auth/validate");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent(
                JsonSerializer.Serialize(new AuthValidateRequest { ApiKey = ValidApiKey }),
                Encoding.UTF8,
                "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.OK, response.StatusCode);

            var content = await response.Content.ReadAsStringAsync();
            var auth = JsonSerializer.Deserialize<AuthValidateResponse>(content, JsonOptions);
            Assert.NotNull(auth);
            Assert.True(auth.Valid);
        }

        [Fact]
        public async Task AuthValidate_WithInvalidKey_ReturnsUnauthorized()
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/auth/validate");
            request.Headers.Add("X-API-Key", "invalid-key-999");
            request.Content = new StringContent(
                JsonSerializer.Serialize(new AuthValidateRequest { ApiKey = "invalid-key-999" }),
                Encoding.UTF8,
                "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.Unauthorized, response.StatusCode);
        }

        [Fact]
        public async Task ProtectedEndpoint_WithoutApiKey_Returns401Unauthorized()
        {
            var response = await _client.GetAsync("/api/templates");
            Assert.Equal(HttpStatusCode.Unauthorized, response.StatusCode);
        }

        [Fact]
        public async Task AuthValidate_ReturnsRealDatabaseUserAndRole()
        {
            var adminReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/validate");
            adminReq.Headers.Add("X-API-Key", ValidApiKey);
            adminReq.Content = new StringContent("{}", Encoding.UTF8, "application/json");

            var adminResp = await _client.SendAsync(adminReq);
            Assert.Equal(HttpStatusCode.OK, adminResp.StatusCode);
            var adminAuth = JsonSerializer.Deserialize<AuthValidateResponse>(await adminResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(adminAuth);
            Assert.True(adminAuth.Valid);
            Assert.Equal("admin", adminAuth.User);
            Assert.Equal("Admin", adminAuth.Role);

            var internReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/validate");
            internReq.Headers.Add("X-API-Key", InternApiKey);
            internReq.Content = new StringContent("{}", Encoding.UTF8, "application/json");

            var internResp = await _client.SendAsync(internReq);
            Assert.Equal(HttpStatusCode.OK, internResp.StatusCode);
            var internAuth = JsonSerializer.Deserialize<AuthValidateResponse>(await internResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(internAuth);
            Assert.Equal("ivan_intern", internAuth.User);
            Assert.Equal("Intern", internAuth.Role);
        }

        [Fact]
        public async Task AuthLoginAndChangePassword_WorksAndRejectsWrongPassword()
        {
            // 1. Valid login for seeded admin returns a working session token (not plaintext DB ApiKey)
            var loginReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/login")
            {
                Content = new StringContent(
                    JsonSerializer.Serialize(new LoginRequest { Username = "admin", Password = "admin123" }),
                    Encoding.UTF8,
                    "application/json")
            };
            var loginResp = await _client.SendAsync(loginReq);
            Assert.Equal(HttpStatusCode.OK, loginResp.StatusCode);

            var auth = JsonSerializer.Deserialize<AuthValidateResponse>(await loginResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(auth);
            Assert.True(auth!.Valid);
            Assert.Equal("admin", auth.User);
            Assert.Equal("Admin", auth.Role);
            Assert.False(string.IsNullOrWhiteSpace(auth.ApiKey));

            // Session token returned by /api/auth/login works on protected endpoints
            var validateTokenReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/validate");
            validateTokenReq.Headers.Add("X-API-Key", auth.ApiKey!);
            validateTokenReq.Content = new StringContent("{}", Encoding.UTF8, "application/json");
            var validateTokenResp = await _client.SendAsync(validateTokenReq);
            Assert.Equal(HttpStatusCode.OK, validateTokenResp.StatusCode);

            // 2. Wrong password & non-existent user -> 401
            var badReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/login")
            {
                Content = new StringContent(
                    JsonSerializer.Serialize(new LoginRequest { Username = "admin", Password = "wrong-password" }),
                    Encoding.UTF8,
                    "application/json")
            };
            Assert.Equal(HttpStatusCode.Unauthorized, (await _client.SendAsync(badReq)).StatusCode);

            var missingUserReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/login")
            {
                Content = new StringContent(
                    JsonSerializer.Serialize(new LoginRequest { Username = "no_such_user_xyz", Password = "some-password" }),
                    Encoding.UTF8,
                    "application/json")
            };
            Assert.Equal(HttpStatusCode.Unauthorized, (await _client.SendAsync(missingUserReq)).StatusCode);

            // 3. Create isolated user to test authorized change-password, >= 8 char policy, and API key rotation
            var testUsername = $"pwuser_{Guid.NewGuid():N}".Substring(0, 16);
            const string initialPassword = "InitialPass123!";
            const string newPassword = "NewStrongPass456!";

            var createUserReq = new HttpRequestMessage(HttpMethod.Post, "/api/management/users");
            createUserReq.Headers.Add("X-API-Key", ValidApiKey);
            createUserReq.Content = new StringContent(
                JsonSerializer.Serialize(new CreateUserRequest
                {
                    Username = testUsername,
                    FullName = "Password Test User",
                    Role = "User",
                    Password = initialPassword
                }),
                Encoding.UTF8,
                "application/json");
            var createUserResp = await _client.SendAsync(createUserReq);
            Assert.Equal(HttpStatusCode.Created, createUserResp.StatusCode);

            using var createdUserJson = JsonDocument.Parse(await createUserResp.Content.ReadAsStringAsync());
            string originalApiKey = createdUserJson.RootElement.GetProperty("apiKey").GetString()!;

            // Login with initial password to obtain a session token prior to password change
            var userLoginResp = await _client.PostAsync("/api/auth/login",
                new StringContent(JsonSerializer.Serialize(new LoginRequest { Username = testUsername, Password = initialPassword }), Encoding.UTF8, "application/json"));
            Assert.Equal(HttpStatusCode.OK, userLoginResp.StatusCode);
            var userLoginAuth = JsonSerializer.Deserialize<AuthValidateResponse>(await userLoginResp.Content.ReadAsStringAsync(), JsonOptions);
            string preRotationSessionToken = userLoginAuth!.ApiKey!;

            // Unauthenticated change-password -> 401
            var anonCpReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/change-password")
            {
                Content = new StringContent(
                    JsonSerializer.Serialize(new ChangePasswordRequest
                    {
                        Username = testUsername,
                        CurrentPassword = initialPassword,
                        NewPassword = newPassword
                    }),
                    Encoding.UTF8,
                    "application/json")
            };
            Assert.Equal(HttpStatusCode.Unauthorized, (await _client.SendAsync(anonCpReq)).StatusCode);

            // Non-admin attempting to change another user's password -> 403
            var otherCpReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/change-password");
            otherCpReq.Headers.Add("X-API-Key", InternApiKey);
            otherCpReq.Content = new StringContent(
                JsonSerializer.Serialize(new ChangePasswordRequest
                {
                    Username = testUsername,
                    CurrentPassword = initialPassword,
                    NewPassword = newPassword
                }),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.Forbidden, (await _client.SendAsync(otherCpReq)).StatusCode);

            // Short new password (< 8 chars) -> 400
            var shortCpReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/change-password");
            shortCpReq.Headers.Add("X-API-Key", originalApiKey);
            shortCpReq.Content = new StringContent(
                JsonSerializer.Serialize(new ChangePasswordRequest
                {
                    Username = testUsername,
                    CurrentPassword = initialPassword,
                    NewPassword = "short7!"
                }),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.BadRequest, (await _client.SendAsync(shortCpReq)).StatusCode);

            // Authorized self password change (>= 8 chars) -> 200 & rotates API key
            var cpReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/change-password");
            cpReq.Headers.Add("X-API-Key", originalApiKey);
            cpReq.Content = new StringContent(
                JsonSerializer.Serialize(new ChangePasswordRequest
                {
                    Username = testUsername,
                    CurrentPassword = initialPassword,
                    NewPassword = newPassword
                }),
                Encoding.UTF8,
                "application/json");
            var cpResp = await _client.SendAsync(cpReq);
            Assert.Equal(HttpStatusCode.OK, cpResp.StatusCode);

            using var cpJson = JsonDocument.Parse(await cpResp.Content.ReadAsStringAsync());
            string rotatedApiKey = cpJson.RootElement.GetProperty("apiKey").GetString()!;
            Assert.False(string.IsNullOrWhiteSpace(rotatedApiKey));
            Assert.NotEqual(originalApiKey, rotatedApiKey);

            // Old static API key and pre-rotation session token are both immediately rejected -> 401
            var oldKeyReq = new HttpRequestMessage(HttpMethod.Get, "/api/documents");
            oldKeyReq.Headers.Add("X-API-Key", originalApiKey);
            Assert.Equal(HttpStatusCode.Unauthorized, (await _client.SendAsync(oldKeyReq)).StatusCode);

            var oldTokenReq = new HttpRequestMessage(HttpMethod.Get, "/api/documents");
            oldTokenReq.Headers.Add("X-API-Key", preRotationSessionToken);
            Assert.Equal(HttpStatusCode.Unauthorized, (await _client.SendAsync(oldTokenReq)).StatusCode);

            // Rotated API key works -> 200
            var newKeyReq = new HttpRequestMessage(HttpMethod.Get, "/api/documents");
            newKeyReq.Headers.Add("X-API-Key", rotatedApiKey);
            Assert.Equal(HttpStatusCode.OK, (await _client.SendAsync(newKeyReq)).StatusCode);

            // Old password fails login -> 401
            var oldLoginReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/login")
            {
                Content = new StringContent(
                    JsonSerializer.Serialize(new LoginRequest { Username = testUsername, Password = initialPassword }),
                    Encoding.UTF8,
                    "application/json")
            };
            Assert.Equal(HttpStatusCode.Unauthorized, (await _client.SendAsync(oldLoginReq)).StatusCode);

            // New password succeeds -> 200 and returns a working session token
            var newLoginReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/login")
            {
                Content = new StringContent(
                    JsonSerializer.Serialize(new LoginRequest { Username = testUsername, Password = newPassword }),
                    Encoding.UTF8,
                    "application/json")
            };
            var newLoginResp = await _client.SendAsync(newLoginReq);
            Assert.Equal(HttpStatusCode.OK, newLoginResp.StatusCode);
            var newUserAuth = JsonSerializer.Deserialize<AuthValidateResponse>(await newLoginResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(newUserAuth);
            Assert.False(string.IsNullOrWhiteSpace(newUserAuth!.ApiKey));

            var postLoginDocReq = new HttpRequestMessage(HttpMethod.Get, "/api/documents");
            postLoginDocReq.Headers.Add("X-API-Key", newUserAuth.ApiKey!);
            Assert.Equal(HttpStatusCode.OK, (await _client.SendAsync(postLoginDocReq)).StatusCode);
        }

        [Fact]
        public async Task AuthenticatedRequests_EnforceAuthorIdentity_OverClientSuppliedAuthor()
        {
            var docId = $"auth-doc-{Guid.NewGuid():N}".Substring(0, 20);
            var createReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents");
            createReq.Headers.Add("X-API-Key", ValidApiKey);
            createReq.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentDto
                {
                    Id = docId,
                    Title = "Author Integrity Test",
                    Metadata = new DocumentMetadataDto { Author = "SpoofedUser" }
                }, JsonOptions),
                Encoding.UTF8,
                "application/json");

            var createResp = await _client.SendAsync(createReq);
            Assert.Equal(HttpStatusCode.Created, createResp.StatusCode);
            var created = JsonSerializer.Deserialize<DocumentDto>(await createResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(created);
            Assert.NotEqual("SpoofedUser", created!.Metadata.Author);

            // Comment author is also taken from authenticated user
            var cmtReq = new HttpRequestMessage(HttpMethod.Post, "/api/management/comments");
            cmtReq.Headers.Add("X-API-Key", ValidApiKey);
            cmtReq.Content = new StringContent(
                JsonSerializer.Serialize(new CreateCommentRequest
                {
                    DocumentId = docId,
                    Author = "SpoofedCommenter",
                    Comment = "Verified author check"
                }, JsonOptions),
                Encoding.UTF8,
                "application/json");

            var cmtResp = await _client.SendAsync(cmtReq);
            Assert.Equal(HttpStatusCode.Created, cmtResp.StatusCode);
            using var cmtJson = JsonDocument.Parse(await cmtResp.Content.ReadAsStringAsync());
            Assert.NotEqual("SpoofedCommenter", cmtJson.RootElement.GetProperty("author").GetString());
        }

        [Fact]
        public async Task Rbac_InternGets403AndAdminSucceeds_OnAdminEndpoints()
        {
            // Seed a temporary template to test DELETE /api/templates/{id}
            var tplId = $"rbac-tpl-{Guid.NewGuid():N}".Substring(0, 20);
            var createTplReq = new HttpRequestMessage(HttpMethod.Post, "/api/templates");
            createTplReq.Headers.Add("X-API-Key", ValidApiKey);
            createTplReq.Content = new StringContent(
                JsonSerializer.Serialize(new TemplateDto { Id = tplId, Name = "RBAC Test Template" }),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(createTplReq)).StatusCode);

            // 1. Intern gets 403 Forbidden on all Admin-only endpoints
            var internGetUsers = new HttpRequestMessage(HttpMethod.Get, "/api/management/users");
            internGetUsers.Headers.Add("X-API-Key", InternApiKey);
            Assert.Equal(HttpStatusCode.Forbidden, (await _client.SendAsync(internGetUsers)).StatusCode);

            var internCreateUser = new HttpRequestMessage(HttpMethod.Post, "/api/management/users");
            internCreateUser.Headers.Add("X-API-Key", InternApiKey);
            internCreateUser.Content = new StringContent(
                JsonSerializer.Serialize(new CreateUserRequest { Username = $"denied_{Guid.NewGuid():N}".Substring(0, 14), Role = "User" }),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.Forbidden, (await _client.SendAsync(internCreateUser)).StatusCode);

            var internPatchStatus = new HttpRequestMessage(HttpMethod.Patch, "/api/management/users/1/status");
            internPatchStatus.Headers.Add("X-API-Key", InternApiKey);
            internPatchStatus.Content = new StringContent(
                JsonSerializer.Serialize(new UpdateUserStatusRequest { IsActive = false }),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.Forbidden, (await _client.SendAsync(internPatchStatus)).StatusCode);

            var internPutSetting = new HttpRequestMessage(HttpMethod.Put, "/api/management/settings/RbacSetting");
            internPutSetting.Headers.Add("X-API-Key", InternApiKey);
            internPutSetting.Content = new StringContent(
                JsonSerializer.Serialize(new UpdateSettingRequest { Value = "blocked" }),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.Forbidden, (await _client.SendAsync(internPutSetting)).StatusCode);

            var internCreateCat = new HttpRequestMessage(HttpMethod.Post, "/api/management/categories");
            internCreateCat.Headers.Add("X-API-Key", InternApiKey);
            internCreateCat.Content = new StringContent(
                JsonSerializer.Serialize(new CreateCategoryRequest { Name = $"BlockedCat-{Guid.NewGuid():N}".Substring(0, 18) }),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.Forbidden, (await _client.SendAsync(internCreateCat)).StatusCode);

            var internDeleteTpl = new HttpRequestMessage(HttpMethod.Delete, $"/api/templates/{tplId}");
            internDeleteTpl.Headers.Add("X-API-Key", InternApiKey);
            Assert.Equal(HttpStatusCode.Forbidden, (await _client.SendAsync(internDeleteTpl)).StatusCode);

            // 2. Admin succeeds on all of those same operations
            var newUserName = $"rbac_ok_{Guid.NewGuid():N}".Substring(0, 16);
            var adminCreateUser = new HttpRequestMessage(HttpMethod.Post, "/api/management/users");
            adminCreateUser.Headers.Add("X-API-Key", ValidApiKey);
            adminCreateUser.Content = new StringContent(
                JsonSerializer.Serialize(new CreateUserRequest { Username = newUserName, Role = "Reviewer", Password = "StrongPassword1!" }),
                Encoding.UTF8,
                "application/json");
            var adminCreateUserResp = await _client.SendAsync(adminCreateUser);
            Assert.Equal(HttpStatusCode.Created, adminCreateUserResp.StatusCode);
            using var createdUserDoc = JsonDocument.Parse(await adminCreateUserResp.Content.ReadAsStringAsync());
            int createdUserId = createdUserDoc.RootElement.GetProperty("id").GetInt32();

            var adminPatchStatus = new HttpRequestMessage(HttpMethod.Patch, $"/api/management/users/{createdUserId}/status");
            adminPatchStatus.Headers.Add("X-API-Key", ValidApiKey);
            adminPatchStatus.Content = new StringContent(
                JsonSerializer.Serialize(new UpdateUserStatusRequest { IsActive = false }),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.OK, (await _client.SendAsync(adminPatchStatus)).StatusCode);

            var adminPutSetting = new HttpRequestMessage(HttpMethod.Put, "/api/management/settings/RbacSetting");
            adminPutSetting.Headers.Add("X-API-Key", ValidApiKey);
            adminPutSetting.Content = new StringContent(
                JsonSerializer.Serialize(new UpdateSettingRequest { Value = "allowed", Description = "Updated by Admin" }),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.OK, (await _client.SendAsync(adminPutSetting)).StatusCode);

            var adminCreateCat = new HttpRequestMessage(HttpMethod.Post, "/api/management/categories");
            adminCreateCat.Headers.Add("X-API-Key", ValidApiKey);
            adminCreateCat.Content = new StringContent(
                JsonSerializer.Serialize(new CreateCategoryRequest { Name = $"AdminCat-{Guid.NewGuid():N}".Substring(0, 18) }),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(adminCreateCat)).StatusCode);

            var adminDeleteTpl = new HttpRequestMessage(HttpMethod.Delete, $"/api/templates/{tplId}");
            adminDeleteTpl.Headers.Add("X-API-Key", ValidApiKey);
            Assert.Equal(HttpStatusCode.NoContent, (await _client.SendAsync(adminDeleteTpl)).StatusCode);

            // 3. Invalid role or weak password (< 8 chars) rejected with 400 Bad Request
            var invalidRoleReq = new HttpRequestMessage(HttpMethod.Post, "/api/management/users");
            invalidRoleReq.Headers.Add("X-API-Key", ValidApiKey);
            invalidRoleReq.Content = new StringContent(
                JsonSerializer.Serialize(new CreateUserRequest { Username = $"badrole_{Guid.NewGuid():N}".Substring(0, 16), Role = "SuperAdmin" }),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.BadRequest, (await _client.SendAsync(invalidRoleReq)).StatusCode);

            var weakPassReq = new HttpRequestMessage(HttpMethod.Post, "/api/management/users");
            weakPassReq.Headers.Add("X-API-Key", ValidApiKey);
            weakPassReq.Content = new StringContent(
                JsonSerializer.Serialize(new CreateUserRequest { Username = $"weakpw_{Guid.NewGuid():N}".Substring(0, 16), Role = "User", Password = "123456" }),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.BadRequest, (await _client.SendAsync(weakPassReq)).StatusCode);
        }

        [Fact]
        public async Task DocumentOwnership_EnforcedForPutAndDelete_AllowingAuthorAndAdminOnly()
        {
            // 1. Admin creates a document -> Intern cannot PUT or DELETE it (403 Forbidden)
            var adminDocId = $"admin-own-{Guid.NewGuid():N}".Substring(0, 18);
            var createAdminDoc = new HttpRequestMessage(HttpMethod.Post, "/api/documents");
            createAdminDoc.Headers.Add("X-API-Key", ValidApiKey);
            createAdminDoc.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentDto { Id = adminDocId, Title = "Admin Document" }),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(createAdminDoc)).StatusCode);

            var internPutAdminDoc = new HttpRequestMessage(HttpMethod.Put, $"/api/documents/{adminDocId}");
            internPutAdminDoc.Headers.Add("X-API-Key", InternApiKey);
            internPutAdminDoc.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentDto { Id = adminDocId, Title = "Tampered" }),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.Forbidden, (await _client.SendAsync(internPutAdminDoc)).StatusCode);

            var internDelAdminDoc = new HttpRequestMessage(HttpMethod.Delete, $"/api/documents/{adminDocId}");
            internDelAdminDoc.Headers.Add("X-API-Key", InternApiKey);
            Assert.Equal(HttpStatusCode.Forbidden, (await _client.SendAsync(internDelAdminDoc)).StatusCode);

            // 2. Intern creates own document -> Intern CAN update and delete it
            var internDocId = $"intern-own-{Guid.NewGuid():N}".Substring(0, 18);
            var createInternDoc = new HttpRequestMessage(HttpMethod.Post, "/api/documents");
            createInternDoc.Headers.Add("X-API-Key", InternApiKey);
            createInternDoc.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentDto { Id = internDocId, Title = "Intern Own Document" }),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(createInternDoc)).StatusCode);

            var internPutOwnDoc = new HttpRequestMessage(HttpMethod.Put, $"/api/documents/{internDocId}");
            internPutOwnDoc.Headers.Add("X-API-Key", InternApiKey);
            internPutOwnDoc.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentDto { Id = internDocId, Title = "Intern Updated Own Document" }),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.OK, (await _client.SendAsync(internPutOwnDoc)).StatusCode);

            var internDelOwnDoc = new HttpRequestMessage(HttpMethod.Delete, $"/api/documents/{internDocId}");
            internDelOwnDoc.Headers.Add("X-API-Key", InternApiKey);
            Assert.Equal(HttpStatusCode.NoContent, (await _client.SendAsync(internDelOwnDoc)).StatusCode);
        }

        [Fact]
        public async Task UsersTable_StoresOnlyHashedApiKeys_NeverPlaintext_AndMigratesLegacyDatabase()
        {
            // 1. Verify seeded and newly created users in active DB store no plaintext ApiKey
            var newUsername = $"hashcheck_{Guid.NewGuid():N}".Substring(0, 16);
            var createReq = new HttpRequestMessage(HttpMethod.Post, "/api/management/users");
            createReq.Headers.Add("X-API-Key", ValidApiKey);
            createReq.Content = new StringContent(
                JsonSerializer.Serialize(new CreateUserRequest { Username = newUsername, Role = "User", Password = "ValidPassword99!" }),
                Encoding.UTF8,
                "application/json");
            var createResp = await _client.SendAsync(createReq);
            Assert.Equal(HttpStatusCode.Created, createResp.StatusCode);

            using var json = JsonDocument.Parse(await createResp.Content.ReadAsStringAsync());
            string issuedPlaintextKey = json.RootElement.GetProperty("apiKey").GetString()!;

            using (var scope = _factory.Services.CreateScope())
            {
                var db = scope.ServiceProvider.GetRequiredService<AppDbContext>();
                var users = await db.Users.AsNoTracking().ToListAsync();
                Assert.NotEmpty(users);

                foreach (var u in users)
                {
                    Assert.True(string.IsNullOrEmpty(u.ApiKey), $"User '{u.Username}' should not store plaintext ApiKey in DB.");
                    Assert.False(string.IsNullOrWhiteSpace(u.ApiKeyPrefix));
                    Assert.Equal(64, u.ApiKeyHash.Length);
                }

                var createdEntity = users.Single(u => u.Username == newUsername);
                Assert.Equal(ApiKeyHelper.GetPrefix(issuedPlaintextKey), createdEntity.ApiKeyPrefix);
                Assert.Equal(ApiKeyHelper.ComputeHash(issuedPlaintextKey), createdEntity.ApiKeyHash);
                Assert.NotEqual(issuedPlaintextKey, createdEntity.ApiKeyHash);
            }

            // 2. Verify DbInitializer safely upgrades a legacy SQLite DB containing plaintext ApiKey + IX_Users_ApiKey
            using var legacyConn = new SqliteConnection("DataSource=:memory:");
            legacyConn.Open();
            using (var cmd = legacyConn.CreateCommand())
            {
                cmd.CommandText = @"
CREATE TABLE ""Users"" (
    ""Id"" INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT,
    ""Username"" TEXT NOT NULL,
    ""FullName"" TEXT NOT NULL,
    ""Email"" TEXT NOT NULL,
    ""ApiKey"" TEXT NOT NULL,
    ""Role"" TEXT NOT NULL,
    ""IsActive"" INTEGER NOT NULL,
    ""CreatedAt"" TEXT NOT NULL
);
CREATE UNIQUE INDEX ""IX_Users_ApiKey"" ON ""Users"" (""ApiKey"");
CREATE UNIQUE INDEX ""IX_Users_Username"" ON ""Users"" (""Username"");
INSERT INTO ""Users"" (""Username"", ""FullName"", ""Email"", ""ApiKey"", ""Role"", ""IsActive"", ""CreatedAt"")
VALUES ('admin', 'Lead Architect', 'admin@local', 'legacy-admin-key-2026', 'Admin', 1, '2026-01-01T00:00:00Z'),
       ('ivan_intern', 'Ivan Dev', 'ivan@local', 'legacy-intern-key-2026', 'Intern', 1, '2026-01-01T00:00:00Z');
CREATE TABLE ""Documents"" (""Id"" TEXT NOT NULL PRIMARY KEY, ""Title"" TEXT NOT NULL, ""MetadataJson"" TEXT NOT NULL, ""ContentJson"" TEXT NOT NULL, ""SettingsJson"" TEXT NOT NULL, ""CreatedAt"" TEXT NOT NULL, ""UpdatedAt"" TEXT NULL);
CREATE TABLE ""Templates"" (""Id"" TEXT NOT NULL PRIMARY KEY, ""Name"" TEXT NOT NULL, ""Description"" TEXT NULL, ""DocumentStructureJson"" TEXT NOT NULL, ""SettingsJson"" TEXT NOT NULL, ""MetadataJson"" TEXT NOT NULL, ""CategoryId"" INTEGER NULL, ""CreatedAt"" TEXT NOT NULL, ""UpdatedAt"" TEXT NULL);
CREATE TABLE ""Metadata"" (""Id"" INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT, ""DocumentId"" TEXT NULL, ""Author"" TEXT NOT NULL, ""CreatedAt"" TEXT NOT NULL, ""Version"" INTEGER NOT NULL, ""Description"" TEXT NULL);
CREATE TABLE ""Settings"" (""Id"" INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT, ""Key"" TEXT NOT NULL, ""Value"" TEXT NOT NULL, ""Description"" TEXT NULL, ""UpdatedAt"" TEXT NOT NULL);
CREATE TABLE ""Logs"" (""Id"" INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT, ""Timestamp"" TEXT NOT NULL, ""Level"" TEXT NOT NULL, ""Message"" TEXT NOT NULL, ""Source"" TEXT NULL, ""Exception"" TEXT NULL);
CREATE TABLE ""DocumentVersions"" (""Id"" INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT, ""DocumentId"" TEXT NOT NULL, ""VersionNumber"" INTEGER NOT NULL, ""Title"" TEXT NOT NULL, ""ContentJson"" TEXT NOT NULL, ""Author"" TEXT NOT NULL, ""ChangeNotes"" TEXT NULL, ""CreatedAt"" TEXT NOT NULL);
CREATE TABLE ""TemplateCategories"" (""Id"" INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT, ""Name"" TEXT NOT NULL, ""Description"" TEXT NULL, ""CreatedAt"" TEXT NOT NULL);
CREATE TABLE ""ProcessingHistory"" (""Id"" INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT, ""DocumentId"" TEXT NOT NULL, ""Operation"" TEXT NOT NULL, ""InputLength"" INTEGER NOT NULL, ""ResultLength"" INTEGER NOT NULL, ""ClientIp"" TEXT NULL, ""Timestamp"" TEXT NOT NULL);
CREATE TABLE ""DocumentComments"" (""Id"" INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT, ""DocumentId"" TEXT NOT NULL, ""Author"" TEXT NOT NULL, ""Comment"" TEXT NOT NULL, ""Resolved"" INTEGER NOT NULL, ""CreatedAt"" TEXT NOT NULL);";
                await cmd.ExecuteNonQueryAsync();
            }

            var legacyOpts = new DbContextOptionsBuilder<AppDbContext>().UseSqlite(legacyConn).Options;
            await using var legacyDb = new AppDbContext(legacyOpts);
            await DbInitializer.InitializeAsync(legacyDb);

            var upgradedUsers = await legacyDb.Users.AsNoTracking().OrderBy(u => u.Id).ToListAsync();
            Assert.Equal(2, upgradedUsers.Count);
            Assert.All(upgradedUsers, u => Assert.Equal(string.Empty, u.ApiKey));
            Assert.True(ApiKeyHelper.VerifyApiKey("legacy-admin-key-2026", upgradedUsers[0].ApiKeyHash));
            Assert.True(ApiKeyHelper.VerifyApiKey("legacy-intern-key-2026", upgradedUsers[1].ApiKeyHash));
        }

        [Fact]
        public async Task LoginEndpoint_ExceedingRateLimit_Returns429TooManyRequests()
        {
            using var isolatedFactory = new CustomWebApplicationFactory();
            using var rateLimitedFactory = isolatedFactory.WithWebHostBuilder(builder =>
            {
                builder.UseSetting("Security:LoginRateLimitPerMinute", "3");
            });
            using var rateLimitedClient = rateLimitedFactory.CreateClient();

            for (int i = 0; i < 3; i++)
            {
                var req = new HttpRequestMessage(HttpMethod.Post, "/api/auth/login")
                {
                    Content = new StringContent(
                        JsonSerializer.Serialize(new LoginRequest { Username = "admin", Password = "wrong-password" }),
                        Encoding.UTF8,
                        "application/json")
                };
                var resp = await rateLimitedClient.SendAsync(req);
                Assert.Equal(HttpStatusCode.Unauthorized, resp.StatusCode);
            }

            // 4th attempt within the same 1-minute fixed window must be rejected with 429
            var blockedReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/login")
            {
                Content = new StringContent(
                    JsonSerializer.Serialize(new LoginRequest { Username = "admin", Password = "wrong-password" }),
                    Encoding.UTF8,
                    "application/json")
            };
            var blockedResp = await rateLimitedClient.SendAsync(blockedReq);
            Assert.Equal(HttpStatusCode.TooManyRequests, blockedResp.StatusCode);
        }
    }
}
