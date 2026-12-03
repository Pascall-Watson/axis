using System;
using System.IO;

namespace ExcelExporterImporter.Configuration
{
    public static class AxisPaths
    {
        public const string VendorFolderName = "Pascall-Watson";
        public const string ToolFolderName = "Axis";
        public const string HomeEnvVar = "PW_AXIS_HOME";
        public const string ConfigEnvVar = "PW_AXIS_CONFIG";
        public const string LogDirEnvVar = "PW_AXIS_LOG_DIR";
        public const string MachineConfigFileName = "config.json";
        public const string UserSettingsFileName = "settings.json";
        public const string ParametersSettingsFileName = "ParametersSettings.xml";
        public const string BackendLogFileName = "axis-backend.log";

        public static string DefaultInstallRoot
        {
            get
            {
                return Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                    VendorFolderName,
                    ToolFolderName);
            }
        }

        public static string GetProgramDataRoot(string programDataOverride = null)
        {
            var basePath = !string.IsNullOrWhiteSpace(programDataOverride)
                ? programDataOverride
                : Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData);
            return Path.Combine(basePath, VendorFolderName, ToolFolderName);
        }

        public static string GetRoamingUserRoot(string roamingAppDataOverride = null)
        {
            var basePath = !string.IsNullOrWhiteSpace(roamingAppDataOverride)
                ? roamingAppDataOverride
                : Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            return Path.Combine(basePath, VendorFolderName, ToolFolderName);
        }

        public static string GetLocalUserRoot(string localAppDataOverride = null)
        {
            var basePath = !string.IsNullOrWhiteSpace(localAppDataOverride)
                ? localAppDataOverride
                : Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            return Path.Combine(basePath, VendorFolderName, ToolFolderName);
        }

        public static string GetTempRoot(string tempRootOverride = null)
        {
            var basePath = !string.IsNullOrWhiteSpace(tempRootOverride)
                ? tempRootOverride
                : Path.GetTempPath();
            return Path.Combine(basePath, VendorFolderName, ToolFolderName);
        }

        public static string GetLogDirectory(
            Func<string, string> getEnvironmentVariable = null,
            string localAppDataOverride = null,
            string programDataOverride = null)
        {
            var overrideDir = ReadEnvPath(LogDirEnvVar, getEnvironmentVariable);
            if (!string.IsNullOrWhiteSpace(overrideDir))
                return overrideDir;

            var machineConfig = AxisConfigStore.LoadMachineConfig(
                configPath: null,
                getEnvironmentVariable: getEnvironmentVariable,
                programDataOverride: programDataOverride,
                onWarning: null);
            if (!string.IsNullOrWhiteSpace(machineConfig.LogDirectory))
                return machineConfig.LogDirectory;

            return Path.Combine(GetLocalUserRoot(localAppDataOverride), "Logs");
        }

        public static string GetBackendLogFilePath(
            Func<string, string> getEnvironmentVariable = null,
            string localAppDataOverride = null,
            string programDataOverride = null)
        {
            return Path.Combine(
                GetLogDirectory(getEnvironmentVariable, localAppDataOverride, programDataOverride),
                BackendLogFileName);
        }

        public static string GetMachineConfigPath(
            Func<string, string> getEnvironmentVariable = null,
            string programDataOverride = null)
        {
            var overridePath = ReadEnvPath(ConfigEnvVar, getEnvironmentVariable);
            if (!string.IsNullOrWhiteSpace(overridePath))
                return overridePath;

            return Path.Combine(GetProgramDataRoot(programDataOverride), MachineConfigFileName);
        }

        public static string GetMachineParametersSettingsOverridePath(string programDataOverride = null)
        {
            return Path.Combine(GetProgramDataRoot(programDataOverride), ParametersSettingsFileName);
        }

        public static string GetUserSettingsPath(string roamingAppDataOverride = null)
        {
            return Path.Combine(GetRoamingUserRoot(roamingAppDataOverride), UserSettingsFileName);
        }

        public static string GetDefaultsParametersSettingsPath(string assemblyFolder)
        {
            if (string.IsNullOrWhiteSpace(assemblyFolder))
                return null;

            return Path.GetFullPath(
                Path.Combine(assemblyFolder, "..", "..", "Defaults", ParametersSettingsFileName));
        }

        public static string GetHomeDefaultsParametersSettingsPath(
            Func<string, string> getEnvironmentVariable = null)
        {
            var homePath = ReadEnvPath(HomeEnvVar, getEnvironmentVariable);
            if (string.IsNullOrWhiteSpace(homePath))
                return null;

            return Path.GetFullPath(Path.Combine(homePath, "Defaults", ParametersSettingsFileName));
        }

        public static string GetCoLocatedParametersSettingsPath(string assemblyFolder)
        {
            if (string.IsNullOrWhiteSpace(assemblyFolder))
                return null;

            return Path.Combine(assemblyFolder, ParametersSettingsFileName);
        }

        internal static string ReadEnvPath(string name, Func<string, string> getEnvironmentVariable)
        {
            var getter = getEnvironmentVariable ?? Environment.GetEnvironmentVariable;
            var raw = getter(name);
            if (string.IsNullOrWhiteSpace(raw))
                return null;

            var trimmed = raw.Trim().Trim('"');
            if (string.IsNullOrWhiteSpace(trimmed))
                return null;

            return Environment.ExpandEnvironmentVariables(trimmed);
        }
    }
}
