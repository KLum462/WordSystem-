using System;
using System.IO;
using System.Linq;
using System.Text.Json;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Mvc.Testing;
using Microsoft.Data.Sqlite;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using WordServer.Api.Data;
using WordServer.Api.Services;

namespace WordServer.Tests
{
    public static class TestConstants
    {
        public const string ValidApiKey = "secret-internship-api-key-2026";
        public const string InternApiKey = "internship-key-demo";

        public static readonly JsonSerializerOptions JsonOptions = new()
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true
        };
    }

    public class CustomWebApplicationFactory : WebApplicationFactory<Program>
    {
        private readonly SqliteConnection _inMemoryConnection;
        public string UploadsTestDir { get; }
        public string TemplatesJsonTestDir { get; }
        public string DocumentsJsonTestDir { get; }

        public CustomWebApplicationFactory()
        {
            // True SQLite in-memory database kept open for the lifetime of TestServer
            _inMemoryConnection = new SqliteConnection("DataSource=:memory:");
            _inMemoryConnection.Open();

            UploadsTestDir = Path.Combine(Path.GetTempPath(), $"WordUploadsTest_{Guid.NewGuid():N}");
            TemplatesJsonTestDir = Path.Combine(UploadsTestDir, "templates");
            DocumentsJsonTestDir = Path.Combine(UploadsTestDir, "documents");
            Directory.CreateDirectory(UploadsTestDir);
            Directory.CreateDirectory(TemplatesJsonTestDir);
            Directory.CreateDirectory(DocumentsJsonTestDir);
        }

        protected override void ConfigureWebHost(IWebHostBuilder builder)
        {
            builder.UseSetting("DatabaseProvider", "Sqlite");
            builder.UseSetting("Storage:UploadsPath", UploadsTestDir);
            builder.UseSetting("Storage:TemplatesJsonPath", TemplatesJsonTestDir);
            builder.UseSetting("Storage:DocumentsJsonPath", DocumentsJsonTestDir);
            builder.UseSetting("Security:LoginRateLimitPerMinute", "100");

            builder.ConfigureServices(services =>
            {
                // Remove existing AppDbContext descriptor
                var descriptor = services.SingleOrDefault(d => d.ServiceType == typeof(DbContextOptions<AppDbContext>));
                if (descriptor != null)
                {
                    services.Remove(descriptor);
                }

                // Use shared SQLite in-memory connection for TestServer
                services.AddDbContext<AppDbContext>(options =>
                {
                    options.UseSqlite(_inMemoryConnection);
                });
            });
        }

        protected override IHost CreateHost(IHostBuilder builder)
        {
            var host = base.CreateHost(builder);
            EnsureDatabaseInitialized(host.Services);
            return host;
        }

        public void EnsureDatabaseInitialized(IServiceProvider? services = null)
        {
            using var scope = (services ?? Services).CreateScope();
            var db = scope.ServiceProvider.GetRequiredService<AppDbContext>();
            var jsonStorage = scope.ServiceProvider.GetService<JsonFileStorageService>();
            DbInitializer.InitializeAsync(db, jsonStorage).GetAwaiter().GetResult();
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing)
            {
                _inMemoryConnection.Close();
                _inMemoryConnection.Dispose();
                try
                {
                    if (Directory.Exists(UploadsTestDir))
                    {
                        Directory.Delete(UploadsTestDir, recursive: true);
                    }
                }
                catch
                {
                    // Ignore cleanup error
                }
            }
        }
    }
}
