using System;
using System.Collections.Generic;
using System.IO;
using ExcelExporterImporter.Common;
using ExcelExporterImporter.Configuration;
using Xunit;

namespace ExcelExporterImporter.Tests
{
    public class ParametersSettingsResolverTests : IDisposable
    {
        private readonly string tempRoot;
        private readonly string programDataDir;
        private readonly string installRoot;
        private readonly string assemblyFolder;

        public ParametersSettingsResolverTests()
        {
            tempRoot = Path.Combine(Path.GetTempPath(), "AxisXmlTests_" + Guid.NewGuid().ToString("N"));
            programDataDir = Path.Combine(tempRoot, "ProgramData");
            installRoot = Path.Combine(tempRoot, "ProgramFiles", "Pascall-Watson", "Axis");
            assemblyFolder = Path.Combine(installRoot, "Bin", "Revit2025");

            Directory.CreateDirectory(Path.Combine(programDataDir, "Pascall-Watson", "Axis"));
            Directory.CreateDirectory(Path.Combine(installRoot, "Defaults"));
            Directory.CreateDirectory(assemblyFolder);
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

        private static string WriteSampleXml(string path, int readonlyId)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            var xml =
                "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                "<ParametersSettings>" +
                "  <ReadonlyParameter Id=\"" + readonlyId + "\" />" +
                "</ParametersSettings>";
            File.WriteAllText(path, xml);
            return path;
        }

        [Fact]
        public void Resolve_Tier1ConfigJsonWinsOverAllLowerTiers()
        {
            var tier1Xml = WriteSampleXml(Path.Combine(tempRoot, "tier1.xml"), -101);
            var configPath = Path.Combine(programDataDir, "Pascall-Watson", "Axis", "config.json");
            File.WriteAllText(
                configPath,
                "{\"schemaVersion\":\"1.0\",\"parametersSettingsPath\":\"" + tier1Xml.Replace("\\", "\\\\") + "\"}");

            WriteSampleXml(AxisPaths.GetMachineParametersSettingsOverridePath(programDataDir), -202);
            WriteSampleXml(AxisPaths.GetDefaultsParametersSettingsPath(assemblyFolder), -303);
            WriteSampleXml(AxisPaths.GetCoLocatedParametersSettingsPath(assemblyFolder), -404);

            var result = ParametersSettingsResolver.Resolve(
                assemblyFolder,
                getEnvironmentVariable: _ => null,
                programDataOverride: programDataDir);

            Assert.Equal(ParametersSettingsTier.MachineConfig, result.Tier);
            Assert.Equal(Path.GetFullPath(tier1Xml), result.ResolvedPath);
            Assert.Single(result.Settings.ReadonlyParameters);
            Assert.Equal(-101, result.Settings.ReadonlyParameters[0].Id);
        }

        [Fact]
        public void Resolve_Tier1PwAxisConfigEnvOverridesProgramDataConfigJson()
        {
            var envXml = WriteSampleXml(Path.Combine(tempRoot, "env-tier1.xml"), -111);
            var envConfigPath = Path.Combine(tempRoot, "env-config.json");
            File.WriteAllText(
                envConfigPath,
                "{\"schemaVersion\":\"1.0\",\"parametersSettingsPath\":\"" + envXml.Replace("\\", "\\\\") + "\"}");

            var pdXml = WriteSampleXml(Path.Combine(tempRoot, "pd-tier1.xml"), -122);
            File.WriteAllText(
                Path.Combine(programDataDir, "Pascall-Watson", "Axis", "config.json"),
                "{\"schemaVersion\":\"1.0\",\"parametersSettingsPath\":\"" + pdXml.Replace("\\", "\\\\") + "\"}");

            var result = ParametersSettingsResolver.Resolve(
                assemblyFolder,
                getEnvironmentVariable: name => name == AxisPaths.ConfigEnvVar ? envConfigPath : null,
                programDataOverride: programDataDir);

            Assert.Equal(ParametersSettingsTier.MachineConfig, result.Tier);
            Assert.Equal(-111, result.Settings.ReadonlyParameters[0].Id);
        }

        [Fact]
        public void Resolve_Tier2ProgramDataXmlWinsOverDefaultsAndCoLocated()
        {
            var tier2Xml = WriteSampleXml(AxisPaths.GetMachineParametersSettingsOverridePath(programDataDir), -202);
            WriteSampleXml(AxisPaths.GetDefaultsParametersSettingsPath(assemblyFolder), -303);
            WriteSampleXml(AxisPaths.GetCoLocatedParametersSettingsPath(assemblyFolder), -404);

            var result = ParametersSettingsResolver.Resolve(
                assemblyFolder,
                getEnvironmentVariable: _ => null,
                programDataOverride: programDataDir);

            Assert.Equal(ParametersSettingsTier.ProgramDataOverride, result.Tier);
            Assert.Equal(Path.GetFullPath(tier2Xml), result.ResolvedPath);
            Assert.Equal(-202, result.Settings.ReadonlyParameters[0].Id);
        }

        [Fact]
        public void Resolve_Tier3InstallDefaultsWinsOverCoLocated()
        {
            var tier3Xml = WriteSampleXml(AxisPaths.GetDefaultsParametersSettingsPath(assemblyFolder), -303);
            WriteSampleXml(AxisPaths.GetCoLocatedParametersSettingsPath(assemblyFolder), -404);

            var result = ParametersSettingsResolver.Resolve(
                assemblyFolder,
                getEnvironmentVariable: _ => null,
                programDataOverride: programDataDir);

            Assert.Equal(ParametersSettingsTier.InstallDefaults, result.Tier);
            Assert.Equal(Path.GetFullPath(tier3Xml), result.ResolvedPath);
            Assert.Equal(-303, result.Settings.ReadonlyParameters[0].Id);
        }

        [Fact]
        public void Resolve_Tier4CoLocatedUsedWhenHigherTiersAbsent()
        {
            var tier4Xml = WriteSampleXml(AxisPaths.GetCoLocatedParametersSettingsPath(assemblyFolder), -404);

            var result = ParametersSettingsResolver.Resolve(
                assemblyFolder,
                getEnvironmentVariable: _ => null,
                programDataOverride: programDataDir);

            Assert.Equal(ParametersSettingsTier.CoLocatedFallback, result.Tier);
            Assert.Equal(Path.GetFullPath(tier4Xml), result.ResolvedPath);
            Assert.Equal(-404, result.Settings.ReadonlyParameters[0].Id);
        }

        [Fact]
        public void Resolve_FallsBackToLowerTierAndWarnsWhenHigherTierXmlIsMalformed()
        {
            var badTier2 = AxisPaths.GetMachineParametersSettingsOverridePath(programDataDir);
            File.WriteAllText(badTier2, "<ParametersSettings><Broken>");
            var goodTier3 = WriteSampleXml(AxisPaths.GetDefaultsParametersSettingsPath(assemblyFolder), -303);

            var warnings = new List<string>();
            var result = ParametersSettingsResolver.Resolve(
                assemblyFolder,
                getEnvironmentVariable: _ => null,
                programDataOverride: programDataDir,
                onWarning: (evt, _) => warnings.Add(evt));

            Assert.Equal(ParametersSettingsTier.InstallDefaults, result.Tier);
            Assert.Equal(Path.GetFullPath(goodTier3), result.ResolvedPath);
            Assert.Contains("parameters-settings-load-failed", warnings);
        }

        [Fact]
        public void Resolve_ReturnsEmptySettingsWhenNoFilesExist()
        {
            var result = ParametersSettingsResolver.Resolve(
                assemblyFolder,
                getEnvironmentVariable: _ => null,
                programDataOverride: programDataDir);

            Assert.Equal(ParametersSettingsTier.None, result.Tier);
            Assert.Null(result.ResolvedPath);
            Assert.NotNull(result.Settings);
            Assert.Empty(result.Settings.ReadonlyParameters);
        }

        [Fact]
        public void Resolve_IgnoresMalformedPwAxisHomeSoRemainingTiersResolve()
        {
            var tier3Xml = WriteSampleXml(AxisPaths.GetDefaultsParametersSettingsPath(assemblyFolder), -303);

            var badHome = @"C:\invalid|axis<home>";
            Assert.Null(AxisPaths.GetHomeDefaultsParametersSettingsPath(
                name => name == AxisPaths.HomeEnvVar ? badHome : null));

            var result = ParametersSettingsResolver.Resolve(
                assemblyFolder,
                getEnvironmentVariable: name => name == AxisPaths.HomeEnvVar ? badHome : null,
                programDataOverride: programDataDir);

            Assert.Equal(ParametersSettingsTier.InstallDefaults, result.Tier);
            Assert.Equal(Path.GetFullPath(tier3Xml), result.ResolvedPath);
            Assert.Single(result.Settings.ReadonlyParameters);
            Assert.Equal(-303, result.Settings.ReadonlyParameters[0].Id);
        }

        [Fact]
        public void HoistedRepoDefaultsParametersSettingsXml_LoadsCleanly()
        {
            var repoRoot = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."));
            var repoDefaultsXml = Path.Combine(repoRoot, "Defaults", "ParametersSettings.xml");

            Assert.True(File.Exists(repoDefaultsXml), "Expected hoisted file at " + repoDefaultsXml);
            Assert.True(ParametersSettings.LoadFromFile(repoDefaultsXml, out var settings, out var error), error?.Message);
            Assert.NotNull(settings);
            Assert.NotEmpty(settings.ParametersTranslations);
            Assert.NotEmpty(settings.IgnoredParameters);
            Assert.NotEmpty(settings.ReadonlyParameters);
        }
    }
}
