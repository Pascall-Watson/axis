using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace ExcelExporterImporter.Configuration
{
    public sealed class AxisMachineConfig
    {
        public AxisMachineConfig(
            string schemaVersion,
            string parametersSettingsPath,
            string logDirectory,
            string sourcePath,
            bool loadedFromFile)
        {
            SchemaVersion = schemaVersion;
            ParametersSettingsPath = parametersSettingsPath;
            LogDirectory = logDirectory;
            SourcePath = sourcePath;
            LoadedFromFile = loadedFromFile;
        }

        public static AxisMachineConfig Empty(string sourcePath)
        {
            return new AxisMachineConfig(AxisConfigStore.CurrentSchemaVersion, null, null, sourcePath, false);
        }

        public string SchemaVersion { get; }

        public string ParametersSettingsPath { get; }

        public string LogDirectory { get; }

        public string SourcePath { get; }

        public bool LoadedFromFile { get; }
    }

    public sealed class AxisUserSettings
    {
        public AxisUserSettings()
        {
            SchemaVersion = AxisConfigStore.CurrentSchemaVersion;
        }

        public string SchemaVersion { get; set; }

        public string LastExportMode { get; set; }

        public string LastExportPath { get; set; }

        public string LastWorkbookPath { get; set; }
    }

    public static class AxisConfigStore
    {
        public const string CurrentSchemaVersion = "1.0";
        private static readonly UTF8Encoding Utf8NoBom = new UTF8Encoding(false);
        private static readonly JsonSerializerOptions WriteOptions = new JsonSerializerOptions
        {
            WriteIndented = true,
        };

        public static AxisMachineConfig LoadMachineConfig(
            string configPath = null,
            Func<string, string> getEnvironmentVariable = null,
            string programDataOverride = null,
            Action<string, IDictionary<string, object>> onWarning = null)
        {
            var resolvedPath = !string.IsNullOrWhiteSpace(configPath)
                ? configPath
                : AxisPaths.GetMachineConfigPath(getEnvironmentVariable, programDataOverride);

            if (string.IsNullOrWhiteSpace(resolvedPath) || !File.Exists(resolvedPath))
                return AxisMachineConfig.Empty(resolvedPath);

            try
            {
                var root = ReadJsonObject(resolvedPath);
                if (root == null)
                    return AxisMachineConfig.Empty(resolvedPath);

                var schemaVersion = GetStringProperty(root, "schemaVersion") ?? CurrentSchemaVersion;
                var parametersSettingsPath = ResolveConfiguredPath(
                    GetStringProperty(root, "parametersSettingsPath"),
                    Path.GetDirectoryName(resolvedPath));
                var logDirectory = ResolveConfiguredPath(
                    GetStringProperty(root, "logDirectory"),
                    Path.GetDirectoryName(resolvedPath));

                return new AxisMachineConfig(
                    schemaVersion,
                    parametersSettingsPath,
                    logDirectory,
                    resolvedPath,
                    true);
            }
            catch (Exception ex)
            {
                if (onWarning != null)
                {
                    onWarning(
                        "machine-config-load-failed",
                        new Dictionary<string, object>
                        {
                            { "configPath", resolvedPath },
                            { "message", ex.Message },
                        });
                }

                return AxisMachineConfig.Empty(resolvedPath);
            }
        }

        public static AxisUserSettings LoadUserSettings(
            string settingsPath = null,
            string roamingAppDataOverride = null,
            Action<string, IDictionary<string, object>> onWarning = null)
        {
            var resolvedPath = !string.IsNullOrWhiteSpace(settingsPath)
                ? settingsPath
                : AxisPaths.GetUserSettingsPath(roamingAppDataOverride);

            var settings = new AxisUserSettings();
            if (string.IsNullOrWhiteSpace(resolvedPath) || !File.Exists(resolvedPath))
                return settings;

            try
            {
                var root = ReadJsonObject(resolvedPath);
                if (root == null)
                    return settings;

                settings.SchemaVersion = GetStringProperty(root, "schemaVersion") ?? CurrentSchemaVersion;
                settings.LastExportMode = GetStringProperty(root, "lastExportMode");
                settings.LastExportPath = GetStringProperty(root, "lastExportPath");
                settings.LastWorkbookPath = GetStringProperty(root, "lastWorkbookPath");
            }
            catch (Exception ex)
            {
                if (onWarning != null)
                {
                    onWarning(
                        "user-settings-load-failed",
                        new Dictionary<string, object>
                        {
                            { "settingsPath", resolvedPath },
                            { "message", ex.Message },
                        });
                }
            }

            return settings;
        }

        public static string SaveUserSettings(
            AxisUserSettings settings,
            string settingsPath = null,
            string roamingAppDataOverride = null)
        {
            if (settings == null)
                throw new ArgumentNullException("settings");

            var resolvedPath = !string.IsNullOrWhiteSpace(settingsPath)
                ? settingsPath
                : AxisPaths.GetUserSettingsPath(roamingAppDataOverride);

            JsonObject root = null;
            if (File.Exists(resolvedPath))
            {
                try
                {
                    root = ReadJsonObject(resolvedPath);
                }
                catch
                {
                    root = null;
                }
            }

            if (root == null)
                root = new JsonObject();

            root["schemaVersion"] = string.IsNullOrWhiteSpace(settings.SchemaVersion)
                ? CurrentSchemaVersion
                : settings.SchemaVersion;

            SetOptionalString(root, "lastExportMode", settings.LastExportMode);
            SetOptionalString(root, "lastExportPath", settings.LastExportPath);
            SetOptionalString(root, "lastWorkbookPath", settings.LastWorkbookPath);

            WriteJsonObjectAtomically(resolvedPath, root);
            return resolvedPath;
        }

        public static void WriteJsonObjectAtomically(string filePath, JsonObject root)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                throw new ArgumentException("filePath must be provided.", "filePath");
            if (root == null)
                throw new ArgumentNullException("root");

            if (!root.ContainsKey("schemaVersion") || root["schemaVersion"] == null)
                root["schemaVersion"] = CurrentSchemaVersion;

            var directoryPath = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(directoryPath) && !Directory.Exists(directoryPath))
                Directory.CreateDirectory(directoryPath);

            var json = root.ToJsonString(WriteOptions) + Environment.NewLine;
            var tempPath = filePath + "." + Guid.NewGuid().ToString("N") + ".tmp";

            try
            {
                File.WriteAllText(tempPath, json, Utf8NoBom);
                if (File.Exists(filePath))
                {
                    File.Replace(tempPath, filePath, null, true);
                }
                else
                {
                    File.Move(tempPath, filePath);
                }
            }
            catch
            {
                try
                {
                    if (File.Exists(tempPath))
                        File.Delete(tempPath);
                }
                catch
                {
                }

                throw;
            }
        }

        private static JsonObject ReadJsonObject(string filePath)
        {
            var text = File.ReadAllText(filePath, Encoding.UTF8);
            var node = JsonNode.Parse(text);
            return node as JsonObject;
        }

        private static string GetStringProperty(JsonObject root, string propertyName)
        {
            JsonNode value;
            if (!root.TryGetPropertyValue(propertyName, out value) || value == null)
                return null;

            string text;
            var jsonValue = value as JsonValue;
            if (jsonValue != null && jsonValue.TryGetValue(out text))
                return string.IsNullOrWhiteSpace(text) ? null : text.Trim();

            return null;
        }

        private static void SetOptionalString(JsonObject root, string propertyName, string value)
        {
            if (value == null)
                return;

            root[propertyName] = value;
        }

        private static string ResolveConfiguredPath(string configuredPath, string baseDirectory)
        {
            if (string.IsNullOrWhiteSpace(configuredPath))
                return null;

            var expanded = Environment.ExpandEnvironmentVariables(configuredPath.Trim().Trim('"'));
            if (string.IsNullOrWhiteSpace(expanded))
                return null;

            if (Path.IsPathRooted(expanded) || string.IsNullOrWhiteSpace(baseDirectory))
                return Path.GetFullPath(expanded);

            return Path.GetFullPath(Path.Combine(baseDirectory, expanded));
        }
    }
}
