using System;
using System.Configuration;
using System.IO;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;

namespace WordClient.Core.Configuration
{
    public class ClientConfig
    {
        private const string DpapiPrefix = "dpapi:";
        private static readonly byte[] DpapiEntropy = Encoding.UTF8.GetBytes("WordSystem.ClientConfig.ApiKey.v1");

        public static string? SessionApiKey { get; set; }
        public static string? SessionUsername { get; set; }

        public string ServerUrl { get; set; } = "http://localhost:5000";
        public string ApiKey { get; set; } = string.Empty;
        public int TimeoutSeconds { get; set; } = 30;
        public int MaxRetries { get; set; } = 3;
        public long MaxFileSizeBytes { get; set; } = 104857600; // 100 MB

        public static ClientConfig LoadFromConfiguration(Assembly? sourceAssembly = null)
        {
            var config = new ClientConfig();

            try
            {
                // 1. Prefer config file located next to the add-in / calling assembly
                //    (critical when hosted inside WINWORD.EXE where AppDomain config is WINWORD.EXE.config)
                var candidatePaths = GetCandidateConfigPaths(sourceAssembly ?? Assembly.GetCallingAssembly());
                bool loaded = false;
                foreach (var configPath in candidatePaths)
                {
                    if (!string.IsNullOrWhiteSpace(configPath) && File.Exists(configPath))
                    {
                        if (TryApplyFromMappedConfig(config, configPath))
                        {
                            loaded = true;
                            break;
                        }
                    }
                }

                // 2. Fallback to standard process App.config (e.g., WordClient.TestApp.dll.config)
                if (!loaded)
                {
                    ApplySettings(config, key => ConfigurationManager.AppSettings[key]);
                }
            }
            catch
            {
                // Fallback to default values if app.config is unavailable or cannot be read
            }

            if (!string.IsNullOrWhiteSpace(SessionApiKey))
            {
                config.ApiKey = SessionApiKey!;
            }

            return config;
        }

        public static bool TryUpdateApiKeyInConfiguration(string apiKey, Assembly? sourceAssembly = null)
        {
            if (string.IsNullOrWhiteSpace(apiKey)) return false;

            SessionApiKey = apiKey.Trim();
            try
            {
                var candidatePaths = GetCandidateConfigPaths(sourceAssembly ?? Assembly.GetCallingAssembly());
                foreach (var configPath in candidatePaths)
                {
                    if (!string.IsNullOrWhiteSpace(configPath) && File.Exists(configPath))
                    {
                        return TrySaveApiKeyToFile(configPath, SessionApiKey);
                    }
                }
            }
            catch
            {
                // Keep SessionApiKey in memory if config file is read-only
            }
            return false;
        }

        public static bool TrySaveApiKeyToFile(string configFilePath, string apiKey)
        {
            if (string.IsNullOrWhiteSpace(configFilePath) || string.IsNullOrWhiteSpace(apiKey) || !File.Exists(configFilePath))
                return false;

            try
            {
                var storedValue = ProtectApiKey(apiKey.Trim());
                var fileMap = new ExeConfigurationFileMap { ExeConfigFilename = configFilePath };
                var mappedConfig = ConfigurationManager.OpenMappedExeConfiguration(fileMap, ConfigurationUserLevel.None);
                if (mappedConfig.AppSettings?.Settings["ApiKey"] != null)
                {
                    mappedConfig.AppSettings.Settings["ApiKey"].Value = storedValue;
                }
                else
                {
                    mappedConfig.AppSettings?.Settings.Add("ApiKey", storedValue);
                }
                mappedConfig.Save(ConfigurationSaveMode.Modified);
                return true;
            }
            catch
            {
                return false;
            }
        }

        public static ClientConfig LoadFromFile(string configFilePath)
        {
            var config = new ClientConfig();
            if (!string.IsNullOrWhiteSpace(configFilePath) && File.Exists(configFilePath))
            {
                TryApplyFromMappedConfig(config, configFilePath);
            }
            return config;
        }

        public static string ProtectApiKey(string plainApiKey)
        {
            if (string.IsNullOrWhiteSpace(plainApiKey))
                return string.Empty;

            var trimmed = plainApiKey.Trim();
            if (trimmed.StartsWith(DpapiPrefix, StringComparison.OrdinalIgnoreCase))
                return trimmed;

#if NET48
            try
            {
                var rawBytes = Encoding.UTF8.GetBytes(trimmed);
                var protectedBytes = ProtectedData.Protect(rawBytes, DpapiEntropy, DataProtectionScope.CurrentUser);
                return DpapiPrefix + Convert.ToBase64String(protectedBytes);
            }
            catch
            {
                return trimmed;
            }
#else
            if (OperatingSystem.IsWindows())
            {
                try
                {
                    var rawBytes = Encoding.UTF8.GetBytes(trimmed);
                    var protectedBytes = ProtectedData.Protect(rawBytes, DpapiEntropy, DataProtectionScope.CurrentUser);
                    return DpapiPrefix + Convert.ToBase64String(protectedBytes);
                }
                catch
                {
                    return trimmed;
                }
            }

            return trimmed;
#endif
        }

        public static string UnprotectApiKey(string storedApiKey)
        {
            if (string.IsNullOrWhiteSpace(storedApiKey))
                return string.Empty;

            var trimmed = storedApiKey.Trim();
            if (!trimmed.StartsWith(DpapiPrefix, StringComparison.OrdinalIgnoreCase))
                return trimmed;

            var payload = trimmed.Substring(DpapiPrefix.Length);
#if NET48
            try
            {
                var protectedBytes = Convert.FromBase64String(payload);
                var rawBytes = ProtectedData.Unprotect(protectedBytes, DpapiEntropy, DataProtectionScope.CurrentUser);
                return Encoding.UTF8.GetString(rawBytes);
            }
            catch
            {
                return string.Empty;
            }
#else
            if (OperatingSystem.IsWindows())
            {
                try
                {
                    var protectedBytes = Convert.FromBase64String(payload);
                    var rawBytes = ProtectedData.Unprotect(protectedBytes, DpapiEntropy, DataProtectionScope.CurrentUser);
                    return Encoding.UTF8.GetString(rawBytes);
                }
                catch
                {
                    return string.Empty;
                }
            }

            return string.Empty;
#endif
        }

        private static string[] GetCandidateConfigPaths(Assembly? callingAssembly)
        {
            var executingAssembly = Assembly.GetExecutingAssembly();
            var paths = new System.Collections.Generic.List<string>();

            void AddAssemblyCandidates(Assembly? asm)
            {
                if (asm == null || string.IsNullOrWhiteSpace(asm.Location)) return;
                paths.Add(asm.Location + ".config");
                var dir = Path.GetDirectoryName(asm.Location);
                if (!string.IsNullOrEmpty(dir))
                {
                    paths.Add(Path.Combine(dir, "App.config"));
                }
            }

            AddAssemblyCandidates(callingAssembly);
            if (callingAssembly != executingAssembly)
            {
                AddAssemblyCandidates(executingAssembly);
            }

            return paths.ToArray();
        }

        private static bool TryApplyFromMappedConfig(ClientConfig config, string configPath)
        {
            try
            {
                var fileMap = new ExeConfigurationFileMap { ExeConfigFilename = configPath };
                var mappedConfig = ConfigurationManager.OpenMappedExeConfiguration(fileMap, ConfigurationUserLevel.None);
                var appSettings = mappedConfig.AppSettings?.Settings;
                if (appSettings == null || appSettings.Count == 0)
                {
                    return false;
                }

                ApplySettings(config, key => appSettings[key]?.Value);
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static void ApplySettings(ClientConfig config, Func<string, string?> getValue)
        {
            var serverUrl = getValue("ServerUrl");
            if (!string.IsNullOrWhiteSpace(serverUrl))
                config.ServerUrl = serverUrl!.Trim();

            var apiKey = getValue("ApiKey");
            if (!string.IsNullOrWhiteSpace(apiKey))
            {
                var decoded = UnprotectApiKey(apiKey!);
                if (!string.IsNullOrWhiteSpace(decoded))
                    config.ApiKey = decoded;
            }

            var timeoutStr = getValue("TimeoutSeconds");
            if (int.TryParse(timeoutStr, out int timeout) && timeout > 0)
                config.TimeoutSeconds = timeout;

            var retriesStr = getValue("MaxRetries");
            if (int.TryParse(retriesStr, out int retries) && retries >= 0)
                config.MaxRetries = retries;

            var maxFileSizeStr = getValue("MaxFileSizeBytes");
            if (long.TryParse(maxFileSizeStr, out long maxFileSize) && maxFileSize > 0)
                config.MaxFileSizeBytes = maxFileSize;
        }
    }
}
