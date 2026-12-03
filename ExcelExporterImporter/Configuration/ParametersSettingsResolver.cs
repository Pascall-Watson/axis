using System;
using System.Collections.Generic;
using System.IO;
using ExcelExporterImporter.Common;

namespace ExcelExporterImporter.Configuration
{
    public enum ParametersSettingsTier
    {
        None = 0,
        MachineConfig = 1,
        ProgramDataOverride = 2,
        InstallDefaults = 3,
        CoLocatedFallback = 4,
    }

    public sealed class ParametersSettingsCandidate
    {
        public ParametersSettingsCandidate(ParametersSettingsTier tier, string path)
        {
            Tier = tier;
            Path = path;
        }

        public ParametersSettingsTier Tier { get; }

        public string Path { get; }
    }

    public sealed class ParametersSettingsResolutionResult
    {
        public ParametersSettingsResolutionResult(
            ParametersSettings settings,
            string resolvedPath,
            ParametersSettingsTier tier,
            IReadOnlyList<ParametersSettingsCandidate> attemptedCandidates)
        {
            Settings = settings ?? new ParametersSettings();
            ResolvedPath = resolvedPath;
            Tier = tier;
            AttemptedCandidates = attemptedCandidates ?? new List<ParametersSettingsCandidate>();
        }

        public ParametersSettings Settings { get; }

        public string ResolvedPath { get; }

        public ParametersSettingsTier Tier { get; }

        public IReadOnlyList<ParametersSettingsCandidate> AttemptedCandidates { get; }
    }

    public static class ParametersSettingsResolver
    {
        public static IReadOnlyList<ParametersSettingsCandidate> GetCandidates(
            string assemblyFolder,
            Func<string, string> getEnvironmentVariable = null,
            string programDataOverride = null,
            Action<string, IDictionary<string, object>> onWarning = null)
        {
            var candidates = new List<ParametersSettingsCandidate>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // Tier 1: PW_AXIS_CONFIG (direct XML or JSON config with parametersSettingsPath) / ProgramData\...\config.json
            var configEnvPath = AxisPaths.ReadEnvPath(AxisPaths.ConfigEnvVar, getEnvironmentVariable);
            if (!string.IsNullOrWhiteSpace(configEnvPath)
                && configEnvPath.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
            {
                AddCandidate(candidates, seen, ParametersSettingsTier.MachineConfig, configEnvPath);
            }
            else
            {
                var machineConfig = AxisConfigStore.LoadMachineConfig(
                    configPath: null,
                    getEnvironmentVariable: getEnvironmentVariable,
                    programDataOverride: programDataOverride,
                    onWarning: onWarning);

                if (!string.IsNullOrWhiteSpace(machineConfig.ParametersSettingsPath))
                {
                    AddCandidate(
                        candidates,
                        seen,
                        ParametersSettingsTier.MachineConfig,
                        machineConfig.ParametersSettingsPath);
                }
            }

            // Tier 2: C:\ProgramData\Pascall-Watson\Axis\ParametersSettings.xml
            AddCandidate(
                candidates,
                seen,
                ParametersSettingsTier.ProgramDataOverride,
                AxisPaths.GetMachineParametersSettingsOverridePath(programDataOverride));

            // Tier 3: <AxisInstallRoot>\Defaults\ParametersSettings.xml
            AddCandidate(
                candidates,
                seen,
                ParametersSettingsTier.InstallDefaults,
                AxisPaths.GetDefaultsParametersSettingsPath(assemblyFolder));

            AddCandidate(
                candidates,
                seen,
                ParametersSettingsTier.InstallDefaults,
                AxisPaths.GetHomeDefaultsParametersSettingsPath(getEnvironmentVariable));

            // Tier 4: Co-located <assemblyFolder>\ParametersSettings.xml
            AddCandidate(
                candidates,
                seen,
                ParametersSettingsTier.CoLocatedFallback,
                AxisPaths.GetCoLocatedParametersSettingsPath(assemblyFolder));

            return candidates;
        }

        public static ParametersSettingsResolutionResult Resolve(
            string assemblyFolder,
            Func<string, string> getEnvironmentVariable = null,
            string programDataOverride = null,
            Action<string, IDictionary<string, object>> onWarning = null)
        {
            var candidates = GetCandidates(
                assemblyFolder,
                getEnvironmentVariable,
                programDataOverride,
                onWarning);

            foreach (var candidate in candidates)
            {
                if (!File.Exists(candidate.Path))
                {
                    if (candidate.Tier == ParametersSettingsTier.MachineConfig && onWarning != null)
                    {
                        onWarning(
                            "parameters-settings-override-missing",
                            new Dictionary<string, object>
                            {
                                { "tier", candidate.Tier.ToString() },
                                { "settingsPath", candidate.Path },
                            });
                    }

                    continue;
                }

                ParametersSettings loaded;
                Exception error;
                if (ParametersSettings.LoadFromFile(candidate.Path, out loaded, out error) && loaded != null)
                {
                    return new ParametersSettingsResolutionResult(
                        loaded,
                        candidate.Path,
                        candidate.Tier,
                        candidates);
                }

                if (onWarning != null)
                {
                    onWarning(
                        "parameters-settings-load-failed",
                        new Dictionary<string, object>
                        {
                            { "tier", candidate.Tier.ToString() },
                            { "settingsPath", candidate.Path },
                            { "message", error != null ? error.Message : "Unknown deserialization error." },
                        });
                }
            }

            return new ParametersSettingsResolutionResult(
                new ParametersSettings(),
                null,
                ParametersSettingsTier.None,
                candidates);
        }

        private static void AddCandidate(
            ICollection<ParametersSettingsCandidate> candidates,
            ISet<string> seen,
            ParametersSettingsTier tier,
            string path)
        {
            if (string.IsNullOrWhiteSpace(path))
                return;

            string normalized;
            try
            {
                normalized = Path.GetFullPath(path);
            }
            catch
            {
                normalized = path;
            }

            if (seen.Add(normalized))
                candidates.Add(new ParametersSettingsCandidate(tier, normalized));
        }
    }
}
