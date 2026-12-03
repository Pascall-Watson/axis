using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.Json.Nodes;
using ExcelExporterImporter.Configuration;
using Xunit;

namespace ExcelExporterImporter.Tests
{
    public class AxisPathsAndConfigTests : IDisposable
    {
        private readonly string tempRoot;

        public AxisPathsAndConfigTests()
        {
            tempRoot = Path.Combine(Path.GetTempPath(), "AxisTests_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempRoot);
        }

        public void Dispose()
        {
            try
            {
                if (Directory.Exists(tempRoot))
                    Directory.Delete(tempRoot, true);
            }
            catch
            {
            }
        }

        [Fact]
        public void GetLogDirectory_DefaultsToLocalAppDataLogs()
        {
            var localAppData = Path.Combine(tempRoot, "LocalAppData");
            var programData = Path.Combine(tempRoot, "ProgramData");

            var logDir = AxisPaths.GetLogDirectory(
                getEnvironmentVariable: _ => null,
                localAppDataOverride: localAppData,
                programDataOverride: programData);

            Assert.Equal(
                Path.Combine(localAppData, "Pascall-Watson", "Axis", "Logs"),
                logDir);
            Assert.Equal(
                Path.Combine(localAppData, "Pascall-Watson", "Axis", "Logs", "axis-backend.log"),
                AxisPaths.GetBackendLogFilePath(_ => null, localAppData, programData));
        }

        [Fact]
        public void GetLogDirectory_HonoursPwAxisLogDirEnvOverrideOverMachineConfig()
        {
            var localAppData = Path.Combine(tempRoot, "LocalAppData");
            var programData = Path.Combine(tempRoot, "ProgramData");
            var configPath = Path.Combine(programData, "Pascall-Watson", "Axis", "config.json");
            Directory.CreateDirectory(Path.GetDirectoryName(configPath));
            File.WriteAllText(configPath, "{\"schemaVersion\":\"1.0\",\"logDirectory\":\"C:\\\\FromConfig\"}");

            var envLogDir = Path.Combine(tempRoot, "EnvLogs");
            var resolved = AxisPaths.GetLogDirectory(
                getEnvironmentVariable: name => name == AxisPaths.LogDirEnvVar ? envLogDir : null,
                localAppDataOverride: localAppData,
                programDataOverride: programData);

            Assert.Equal(envLogDir, resolved);
        }

        [Fact]
        public void GetLogDirectory_UsesMachineConfigLogDirectoryWhenEnvNotSet()
        {
            var localAppData = Path.Combine(tempRoot, "LocalAppData");
            var programData = Path.Combine(tempRoot, "ProgramData");
            var configuredLogs = Path.Combine(tempRoot, "ManagedLogs");
            var configPath = Path.Combine(programData, "Pascall-Watson", "Axis", "config.json");
            Directory.CreateDirectory(Path.GetDirectoryName(configPath));
            File.WriteAllText(
                configPath,
                "{\"schemaVersion\":\"1.0\",\"logDirectory\":\"" + configuredLogs.Replace("\\", "\\\\") + "\"}");

            var resolved = AxisPaths.GetLogDirectory(
                getEnvironmentVariable: _ => null,
                localAppDataOverride: localAppData,
                programDataOverride: programData);

            Assert.Equal(Path.GetFullPath(configuredLogs), resolved);
        }

        [Fact]
        public void GetMachineConfigPath_HonoursPwAxisConfigEnvVar()
        {
            var programData = Path.Combine(tempRoot, "ProgramData");
            var customConfig = Path.Combine(tempRoot, "override-config.json");

            Assert.Equal(
                Path.Combine(programData, "Pascall-Watson", "Axis", "config.json"),
                AxisPaths.GetMachineConfigPath(_ => null, programData));

            Assert.Equal(
                customConfig,
                AxisPaths.GetMachineConfigPath(
                    name => name == AxisPaths.ConfigEnvVar ? customConfig : null,
                    programData));
        }

        [Fact]
        public void GetDefaultsParametersSettingsPath_ResolvesTwoLevelsUpUnderDefaults()
        {
            var binYear = Path.Combine(tempRoot, "Axis", "Bin", "Revit2026");
            var expected = Path.GetFullPath(Path.Combine(tempRoot, "Axis", "Defaults", "ParametersSettings.xml"));

            Assert.Equal(expected, AxisPaths.GetDefaultsParametersSettingsPath(binYear));
        }

        [Fact]
        public void LoadMachineConfig_ResolvesRelativePathsAgainstConfigDirectory()
        {
            var configDir = Path.Combine(tempRoot, "ProgramData", "Pascall-Watson", "Axis");
            Directory.CreateDirectory(configDir);
            var configPath = Path.Combine(configDir, "config.json");
            File.WriteAllText(
                configPath,
                "{\"schemaVersion\":\"1.0\",\"parametersSettingsPath\":\"Resources\\\\CustomParameters.xml\"}");

            var config = AxisConfigStore.LoadMachineConfig(configPath);

            Assert.True(config.LoadedFromFile);
            Assert.Equal("1.0", config.SchemaVersion);
            Assert.Equal(
                Path.GetFullPath(Path.Combine(configDir, "Resources", "CustomParameters.xml")),
                config.ParametersSettingsPath);
        }

        [Fact]
        public void LoadMachineConfig_ReportsWarningAndReturnsEmptyOnInvalidJson()
        {
            var configPath = Path.Combine(tempRoot, "bad-config.json");
            File.WriteAllText(configPath, "{ invalid json");
            string warnedEvent = null;

            var config = AxisConfigStore.LoadMachineConfig(
                configPath,
                onWarning: (evt, _) => warnedEvent = evt);

            Assert.False(config.LoadedFromFile);
            Assert.Equal("machine-config-load-failed", warnedEvent);
        }

        [Fact]
        public void SaveUserSettings_WritesUtf8WithoutBomStampsSchemaVersionAndPreservesUnknownKeys()
        {
            var roamingAppData = Path.Combine(tempRoot, "AppData");
            var settingsPath = AxisPaths.GetUserSettingsPath(roamingAppData);
            Directory.CreateDirectory(Path.GetDirectoryName(settingsPath));

            // Pre-populate with an unknown future setting and without schemaVersion
            File.WriteAllText(
                settingsPath,
                "{\"futureFlag\":true,\"nested\":{\"keep\":42},\"lastExportMode\":\"Worksheets\"}",
                new UTF8Encoding(false));

            var updated = new AxisUserSettings
            {
                LastExportMode = "Workbooks",
                LastExportPath = @"C:\Exports",
            };

            var writtenPath = AxisConfigStore.SaveUserSettings(updated, roamingAppDataOverride: roamingAppData);
            Assert.Equal(settingsPath, writtenPath);

            var rawBytes = File.ReadAllBytes(settingsPath);
            Assert.False(rawBytes.Length >= 3 && rawBytes[0] == 0xEF && rawBytes[1] == 0xBB && rawBytes[2] == 0xBF);

            var parsed = JsonNode.Parse(Encoding.UTF8.GetString(rawBytes)) as JsonObject;
            Assert.NotNull(parsed);
            Assert.Equal("1.0", parsed["schemaVersion"].GetValue<string>());
            Assert.Equal("Workbooks", parsed["lastExportMode"].GetValue<string>());
            Assert.Equal(@"C:\Exports", parsed["lastExportPath"].GetValue<string>());
            Assert.True(parsed["futureFlag"].GetValue<bool>());
            Assert.Equal(42, parsed["nested"]["keep"].GetValue<int>());

            var reloaded = AxisConfigStore.LoadUserSettings(roamingAppDataOverride: roamingAppData);
            Assert.Equal("1.0", reloaded.SchemaVersion);
            Assert.Equal("Workbooks", reloaded.LastExportMode);
            Assert.Equal(@"C:\Exports", reloaded.LastExportPath);
        }
    }
}
