using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.Json;
using System.Text.RegularExpressions;
using Xunit;

namespace ExcelExporterImporter.Tests
{
    /// <summary>
    /// Reflection-based contract tests pinning the public CLR surface of
    /// <c>ExcelExporterImporter.Interop</c> consumed by external UI hosts (e.g., Spectrum).
    /// Any breaking rename, signature change, or contract-version drift fails here.
    /// </summary>
    public class InteropContractTests
    {
        private const string ExpectedContractVersion = "1.0";
        private const string InteropNamespace = "ExcelExporterImporter.Interop";

        [Fact]
        public void InteropFacade_ExposesExpectedContractVersionAndStaticSurface()
        {
            using var context = CreateMetadataLoadContext(out var assembly);

            var interopType = assembly.GetType($"{InteropNamespace}.ExcelExporterImporterInterop", throwOnError: false);
            Assert.NotNull(interopType);
            Assert.True(interopType.IsPublic, "ExcelExporterImporterInterop must be public.");
            Assert.True(interopType.IsAbstract && interopType.IsSealed, "ExcelExporterImporterInterop must be a static class.");

            var versionField = interopType.GetField("InteropContractVersion", BindingFlags.Public | BindingFlags.Static);
            Assert.NotNull(versionField);
            Assert.True(versionField.IsLiteral, "InteropContractVersion must be a compile-time constant.");
            Assert.Equal("System.String", versionField.FieldType.FullName);

            var versionValue = versionField.GetRawConstantValue() as string;
            Assert.Equal(ExpectedContractVersion, versionValue);
            Assert.Matches(new Regex(@"^\d+\.\d+$"), versionValue);
        }

        [Fact]
        public void InteropFacade_ExposesExpectedPublicMethodsAndSignatures()
        {
            using var context = CreateMetadataLoadContext(out var assembly);
            var interopType = assembly.GetType($"{InteropNamespace}.ExcelExporterImporterInterop", throwOnError: true);

            AssertStaticMethod(
                interopType,
                "GetBackendLogFilePath",
                "System.String");

            AssertStaticMethod(
                interopType,
                "GetExportableSchedules",
                "System.Collections.Generic.IReadOnlyList`1[ExcelExporterImporter.Interop.ScheduleInfo]",
                "Autodesk.Revit.DB.Document");

            AssertStaticMethod(
                interopType,
                "InspectImportWorkbook",
                "ExcelExporterImporter.Interop.ImportWorkbookInspection",
                "Autodesk.Revit.DB.Document",
                "System.String");

            AssertStaticMethod(
                interopType,
                "ExecuteExportSchedules",
                "ExcelExporterImporter.Interop.OperationResult",
                "Autodesk.Revit.DB.Document",
                "ExcelExporterImporter.Interop.ExportSchedulesRequest",
                "System.Action`1[ExcelExporterImporter.Interop.ProgressInfo]",
                "System.Threading.CancellationToken");

            AssertStaticMethod(
                interopType,
                "ExecuteImport",
                "ExcelExporterImporter.Interop.OperationResult",
                "Autodesk.Revit.DB.Document",
                "ExcelExporterImporter.Interop.ImportRequest",
                "System.Action`1[ExcelExporterImporter.Interop.ProgressInfo]",
                "System.Threading.CancellationToken");
        }

        [Fact]
        public void InteropDtos_ExposeExpectedPublicPropertiesAndConstructors()
        {
            using var context = CreateMetadataLoadContext(out var assembly);

            AssertDtoProperties(assembly, "ScheduleInfo", new Dictionary<string, (string TypeName, bool Writable)>
            {
                ["ScheduleId"] = ("System.String", false),
                ["UniqueId"] = ("System.String", false),
                ["Name"] = ("System.String", false),
                ["IsTitleblockRevisionSchedule"] = ("System.Boolean", false),
                ["IsMaterialTakeoff"] = ("System.Boolean", false),
            });

            AssertDtoProperties(assembly, "ImportWorkbookItem", new Dictionary<string, (string TypeName, bool Writable)>
            {
                ["UniqueId"] = ("System.String", false),
                ["DisplayName"] = ("System.String", false),
                ["CanImport"] = ("System.Boolean", false),
                ["Reason"] = ("System.String", false),
            });

            AssertDtoProperties(assembly, "ImportWorkbookInspection", new Dictionary<string, (string TypeName, bool Writable)>
            {
                ["IsValidWorkbook"] = ("System.Boolean", false),
                ["ImportableItems"] = ("System.Collections.Generic.IReadOnlyList`1[ExcelExporterImporter.Interop.ImportWorkbookItem]", false),
                ["ReadOnlyItems"] = ("System.Collections.Generic.IReadOnlyList`1[ExcelExporterImporter.Interop.ImportWorkbookItem]", false),
            });

            var exportRequestType = AssertDtoProperties(assembly, "ExportSchedulesRequest", new Dictionary<string, (string TypeName, bool Writable)>
            {
                ["OutputFilePath"] = ("System.String", true),
                ["ScheduleUniqueIds"] = ("System.Collections.Generic.IList`1[System.String]", true),
            });
            AssertPublicConstructors(exportRequestType, Array.Empty<string>());

            var importRequestType = AssertDtoProperties(assembly, "ImportRequest", new Dictionary<string, (string TypeName, bool Writable)>
            {
                ["WorkbookFilePath"] = ("System.String", true),
                ["ItemUniqueIds"] = ("System.Collections.Generic.IList`1[System.String]", true),
            });
            AssertPublicConstructors(importRequestType, Array.Empty<string>());

            var operationResultType = AssertDtoProperties(assembly, "OperationResult", new Dictionary<string, (string TypeName, bool Writable)>
            {
                ["Success"] = ("System.Boolean", false),
                ["IsCancelled"] = ("System.Boolean", false),
                ["Errors"] = ("System.Collections.Generic.IReadOnlyList`1[System.String]", false),
                ["Warnings"] = ("System.Collections.Generic.IReadOnlyList`1[System.String]", false),
                ["Summary"] = ("ExcelExporterImporter.Interop.OperationSummary", false),
                ["OperationName"] = ("System.String", false),
                ["OperationId"] = ("System.String", false),
                ["LogFilePath"] = ("System.String", false),
            });
            var cancelledProp = operationResultType.GetProperty("Cancelled", BindingFlags.Public | BindingFlags.Static);
            Assert.NotNull(cancelledProp);
            Assert.Equal("ExcelExporterImporter.Interop.OperationResult", FormatTypeName(cancelledProp.PropertyType));

            AssertPublicConstructors(
                operationResultType,
                new[]
                {
                    "System.Boolean",
                    "System.Collections.Generic.IList`1[System.String]",
                    "System.Collections.Generic.IList`1[System.String]",
                },
                new[]
                {
                    "System.Boolean",
                    "System.Collections.Generic.IList`1[System.String]",
                    "System.Collections.Generic.IList`1[System.String]",
                    "ExcelExporterImporter.Interop.OperationSummary",
                },
                new[]
                {
                    "System.Boolean",
                    "System.Collections.Generic.IList`1[System.String]",
                    "System.Collections.Generic.IList`1[System.String]",
                    "ExcelExporterImporter.Interop.OperationSummary",
                    "System.Boolean",
                    "System.String",
                    "System.String",
                    "System.String",
                });

            var fullOperationResultCtor = operationResultType
                .GetConstructors(BindingFlags.Public | BindingFlags.Instance)
                .Single(c => c.GetParameters().Length == 8);
            foreach (var optionalParam in fullOperationResultCtor.GetParameters().Skip(5))
            {
                Assert.True(optionalParam.IsOptional, $"OperationResult parameter '{optionalParam.Name}' must remain optional.");
                Assert.Null(optionalParam.RawDefaultValue);
            }

            var operationSummaryType = AssertDtoProperties(assembly, "OperationSummary", new Dictionary<string, (string TypeName, bool Writable)>
            {
                ["RequestedCount"] = ("System.Int32", false),
                ["SucceededCount"] = ("System.Int32", false),
                ["FailedCount"] = ("System.Int32", false),
                ["SkippedCount"] = ("System.Int32", false),
            });
            AssertPublicConstructors(
                operationSummaryType,
                new[]
                {
                    "System.Int32",
                    "System.Int32",
                    "System.Int32",
                    "System.Int32",
                });

            AssertDtoProperties(assembly, "ProgressInfo", new Dictionary<string, (string TypeName, bool Writable)>
            {
                ["Message"] = ("System.String", false),
                ["Value"] = ("System.Int32", false),
                ["MaxValue"] = ("System.Int32", false),
            });
        }

        [Fact]
        public void ManifestHelpers_ExtractInteropContractVersionAndWriteMatchingManifestJson()
        {
            using var context = CreateMetadataLoadContext(out var assembly);
            var interopType = assembly.GetType($"{InteropNamespace}.ExcelExporterImporterInterop", throwOnError: true);
            var compiledContractVersion = interopType
                .GetField("InteropContractVersion", BindingFlags.Public | BindingFlags.Static)
                ?.GetRawConstantValue() as string;
            Assert.False(string.IsNullOrWhiteSpace(compiledContractVersion));

            var repoRoot = GetAssemblyMetadata("AxisRepoRoot");
            var helpersPath = Path.Combine(repoRoot, "scripts", "AxisManifest.ps1");
            var buildScriptPath = Path.Combine(repoRoot, "scripts", "Build-PyRevitHybrid.ps1");
            var interopSourcePath = Path.Combine(repoRoot, "ExcelExporterImporter", "Interop", "ExcelExporterImporterInterop.cs");
            Assert.True(File.Exists(helpersPath), $"Manifest helpers script not found at {helpersPath}");
            Assert.True(File.Exists(buildScriptPath), $"Build script not found at {buildScriptPath}");
            Assert.True(File.Exists(interopSourcePath), $"Interop source not found at {interopSourcePath}");

            // Ensure the build entry point wires up the isolated helper module.
            var buildScriptContent = File.ReadAllText(buildScriptPath);
            Assert.Contains("AxisManifest.ps1", buildScriptContent);
            Assert.Contains("Get-InteropContractVersion", buildScriptContent);
            Assert.Contains("-ManifestInteropContractVersion", buildScriptContent);

            var tempDir = Path.Combine(Path.GetTempPath(), $"axis_manifest_contract_{Guid.NewGuid():N}");
            Directory.CreateDirectory(tempDir);
            try
            {
                var psCommand =
                    "$ErrorActionPreference = 'Stop'; " +
                    ". $env:AXIS_TEST_HELPERS_PATH; " +
                    "$contractVersion = Get-InteropContractVersion -InteropSourcePath $env:AXIS_TEST_INTEROP_SOURCE; " +
                    "$null = Write-ManifestJson " +
                    "-RootDir $env:AXIS_TEST_OUTPUT_DIR " +
                    "-ManifestVersion '1.0.0.0' " +
                    "-ManifestBuildId 'contract-test' " +
                    "-ManifestInteropContractVersion $contractVersion " +
                    "-ManifestInstallPath 'C:\\Program Files\\Pascall-Watson\\Axis' " +
                    "-SupportedVersions @('2024', '2025', '2026', '2027')";

                var (exitCode, stdout, stderr) = RunPowerShellCommand(
                    psCommand,
                    new Dictionary<string, string>
                    {
                        ["AXIS_TEST_HELPERS_PATH"] = helpersPath,
                        ["AXIS_TEST_INTEROP_SOURCE"] = interopSourcePath,
                        ["AXIS_TEST_OUTPUT_DIR"] = tempDir,
                    });

                Assert.True(exitCode == 0, $"Manifest helper execution failed (exit {exitCode}). stdout: {stdout} stderr: {stderr}");

                var manifestPath = Path.Combine(tempDir, "manifest.json");
                Assert.True(File.Exists(manifestPath), $"Expected manifest.json at {manifestPath}");

                var rawBytes = File.ReadAllBytes(manifestPath);
                var hasUtf8Bom = rawBytes.Length >= 3 && rawBytes[0] == 0xEF && rawBytes[1] == 0xBB && rawBytes[2] == 0xBF;
                Assert.False(hasUtf8Bom, "manifest.json must be written as UTF-8 without BOM.");

                using var json = JsonDocument.Parse(rawBytes);
                var root = json.RootElement;
                Assert.Equal("1.0", root.GetProperty("schemaVersion").GetString());
                Assert.Equal("axis", root.GetProperty("tool").GetString());
                Assert.Equal("1.0.0.0", root.GetProperty("version").GetString());
                Assert.Equal("contract-test", root.GetProperty("buildId").GetString());
                Assert.Equal(compiledContractVersion, root.GetProperty("interopContractVersion").GetString());
                Assert.Equal(@"C:\Program Files\Pascall-Watson\Axis", root.GetProperty("installPath").GetString());
                Assert.Equal(
                    new[] { "2024", "2025", "2026", "2027" },
                    root.GetProperty("supportedRevitVersions").EnumerateArray().Select(e => e.GetString()).ToArray());
            }
            finally
            {
                if (Directory.Exists(tempDir))
                {
                    Directory.Delete(tempDir, recursive: true);
                }
            }
        }

        [Fact]
        public void BuildScript_DefaultsToDecoupledAndRemovesLegacyExtensionStaging()
        {
            var repoRoot = GetAssemblyMetadata("AxisRepoRoot");
            var buildScriptPath = Path.Combine(repoRoot, "scripts", "Build-PyRevitHybrid.ps1");
            Assert.True(File.Exists(buildScriptPath), $"Build script not found at {buildScriptPath}");

            var legacyExtensionFiles = new[]
            {
                Path.Combine(repoRoot, "axis", "axis.extension", "extension.json"),
                Path.Combine(repoRoot, "axis", "axis.extension", "bundle.yaml"),
                Path.Combine(repoRoot, "axis", "axis.extension", "lib", "loader.py"),
                Path.Combine(repoRoot, "axis", "axis.extension", "axis.tab", "axis.panel", "pyrevit.pushbutton", "script.py"),
            };
            foreach (var legacyFile in legacyExtensionFiles)
            {
                Assert.False(File.Exists(legacyFile), $"Legacy extension file should be removed: {legacyFile}");
            }

            var buildScriptContent = File.ReadAllText(buildScriptPath);
            Assert.DoesNotContain("axis.extension", buildScriptContent, StringComparison.OrdinalIgnoreCase);

            var psCommand =
                "$ErrorActionPreference = 'Stop'; " +
                "$tokens = $null; $errors = $null; " +
                "$ast = [System.Management.Automation.Language.Parser]::ParseFile($env:AXIS_TEST_BUILD_SCRIPT, [ref]$tokens, [ref]$errors); " +
                "if ($errors.Count -gt 0) { throw ($errors | Out-String) }; " +
                "$stageParam = $ast.ParamBlock.Parameters | Where-Object { $_.Name.VariablePath.UserPath -eq 'StageTarget' }; " +
                "if (-not $stageParam) { throw 'StageTarget parameter not found.' }; " +
                "$defaultVal = $stageParam.DefaultValue.Value; " +
                "$validateSet = $stageParam.Attributes | Where-Object { $_.TypeName.Name -eq 'ValidateSet' }; " +
                "$allowed = @($validateSet.PositionalArguments | ForEach-Object { $_.Value }); " +
                "@{ default = $defaultVal; allowed = $allowed } | ConvertTo-Json -Compress";

            var (exitCode, stdout, stderr) = RunPowerShellCommand(
                psCommand,
                new Dictionary<string, string>
                {
                    ["AXIS_TEST_BUILD_SCRIPT"] = buildScriptPath,
                });

            Assert.True(exitCode == 0, $"PowerShell AST inspection failed (exit {exitCode}). stdout: {stdout} stderr: {stderr}");

            using var doc = JsonDocument.Parse(stdout.Trim());
            Assert.Equal("Decoupled", doc.RootElement.GetProperty("default").GetString());

            var allowedElement = doc.RootElement.GetProperty("allowed");
            var allowedValues = allowedElement.ValueKind == JsonValueKind.Array
                ? allowedElement.EnumerateArray().Select(e => e.GetString()).ToArray()
                : new[] { allowedElement.GetString() };
            Assert.Equal(new[] { "Decoupled" }, allowedValues);
        }

        [Fact]
        public void ReleaseHelpers_ResolveTagFormatsAndRejectInvalidMsiVersions()
        {
            var repoRoot = GetAssemblyMetadata("AxisRepoRoot");
            var releaseHelpersPath = Path.Combine(repoRoot, "scripts", "AxisRelease.ps1");
            Assert.True(File.Exists(releaseHelpersPath), $"Release helpers script not found at {releaseHelpersPath}");

            var psCommand =
                "$ErrorActionPreference = 'Stop'; " +
                ". $env:AXIS_TEST_RELEASE_HELPERS; " +
                "$m1 = Resolve-AxisReleaseMetadata -Tag '1.2.3.4' -BuildId 'gha-100'; " +
                "$m2 = Resolve-AxisReleaseMetadata -Tag 'v2.1.0' -BuildId 'gha-101'; " +
                "$m3 = Resolve-AxisReleaseMetadata -Tag '1.1.0.0-rc.1' -BuildId 'gha-102'; " +
                "$invalidCases = @('', 'not-a-version', '01.0.0.0', '256.0.0.0', '1.256.0.0', '1.0.65536.0', '1.0.0.65536', '1.0.0-'); " +
                "$rejected = @(); " +
                "foreach ($bad in $invalidCases) { " +
                "  try { $null = Resolve-AxisReleaseMetadata -Tag $bad -BuildId 'test'; $rejected += $false } " +
                "  catch { $rejected += $true } " +
                "}; " +
                "@{ m1 = $m1; m2 = $m2; m3 = $m3; rejected = $rejected } | ConvertTo-Json -Depth 4 -Compress";

            var (exitCode, stdout, stderr) = RunPowerShellCommand(
                psCommand,
                new Dictionary<string, string>
                {
                    ["AXIS_TEST_RELEASE_HELPERS"] = releaseHelpersPath,
                });

            Assert.True(exitCode == 0, $"Release metadata test failed (exit {exitCode}). stdout: {stdout} stderr: {stderr}");

            using var doc = JsonDocument.Parse(stdout.Trim());
            var m1 = doc.RootElement.GetProperty("m1");
            Assert.Equal("1.2.3.4", m1.GetProperty("Tag").GetString());
            Assert.Equal("1.2.3.4", m1.GetProperty("ReleaseVersion").GetString());
            Assert.Equal("1.2.3.4", m1.GetProperty("MsiVersion").GetString());
            Assert.False(m1.GetProperty("IsPrerelease").GetBoolean());

            var m2 = doc.RootElement.GetProperty("m2");
            Assert.Equal("v2.1.0", m2.GetProperty("Tag").GetString());
            Assert.Equal("2.1.0", m2.GetProperty("ReleaseVersion").GetString());
            Assert.Equal("2.1.0.0", m2.GetProperty("MsiVersion").GetString());
            Assert.False(m2.GetProperty("IsPrerelease").GetBoolean());

            var m3 = doc.RootElement.GetProperty("m3");
            Assert.Equal("1.1.0.0-rc.1", m3.GetProperty("ReleaseVersion").GetString());
            Assert.Equal("1.1.0.0", m3.GetProperty("MsiVersion").GetString());
            Assert.True(m3.GetProperty("IsPrerelease").GetBoolean());

            var rejected = doc.RootElement.GetProperty("rejected").EnumerateArray().Select(e => e.GetBoolean()).ToArray();
            Assert.All(rejected, Assert.True);
        }

        [Fact]
        public void ReleaseHelpers_WriteAndValidateSha256SumsAndRejectTampering()
        {
            var repoRoot = GetAssemblyMetadata("AxisRepoRoot");
            var releaseHelpersPath = Path.Combine(repoRoot, "scripts", "AxisRelease.ps1");
            var tempDir = Path.Combine(Path.GetTempPath(), $"axis_release_sums_{Guid.NewGuid():N}");
            Directory.CreateDirectory(tempDir);

            try
            {
                var msiPath = Path.Combine(tempDir, "Axis.msi");
                File.WriteAllBytes(msiPath, new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0x01, 0x02, 0x03, 0x04 });

                var psCommand =
                    "$ErrorActionPreference = 'Stop'; " +
                    ". $env:AXIS_TEST_RELEASE_HELPERS; " +
                    "$sums = Write-Sha256Sums -OutputDirectory $env:AXIS_TEST_DIR -AssetPaths @($env:AXIS_TEST_MSI); " +
                    "Test-AxisReleasePackage -MsiPath $env:AXIS_TEST_MSI -ChecksumsPath $sums -ExpectedVersion '1.0.0.0' -ExpectedBuildId 'gha-42' -SkipMsiDatabaseInspection; " +
                    "[System.IO.File]::WriteAllBytes($env:AXIS_TEST_MSI, [byte[]]@(1, 2, 3)); " +
                    "$tamperRejected = $false; " +
                    "try { Test-AxisReleasePackage -MsiPath $env:AXIS_TEST_MSI -ChecksumsPath $sums -ExpectedVersion '1.0.0.0' -ExpectedBuildId 'gha-42' -SkipMsiDatabaseInspection } " +
                    "catch { $tamperRejected = $true }; " +
                    "@{ sumsPath = $sums; tamperRejected = $tamperRejected } | ConvertTo-Json -Compress";

                var (exitCode, stdout, stderr) = RunPowerShellCommand(
                    psCommand,
                    new Dictionary<string, string>
                    {
                        ["AXIS_TEST_RELEASE_HELPERS"] = releaseHelpersPath,
                        ["AXIS_TEST_DIR"] = tempDir,
                        ["AXIS_TEST_MSI"] = msiPath,
                    });

                Assert.True(exitCode == 0, $"SHA256SUMS test failed (exit {exitCode}). stdout: {stdout} stderr: {stderr}");

                var sumsPath = Path.Combine(tempDir, "SHA256SUMS.txt");
                var rawSums = File.ReadAllBytes(sumsPath);
                var hasBom = rawSums.Length >= 3 && rawSums[0] == 0xEF && rawSums[1] == 0xBB && rawSums[2] == 0xBF;
                Assert.False(hasBom, "SHA256SUMS.txt must be UTF-8 without BOM.");
                Assert.Matches(@"^[0-9a-f]{64}  Axis\.msi\n$", System.Text.Encoding.UTF8.GetString(rawSums));

                using var doc = JsonDocument.Parse(stdout.Trim());
                Assert.True(doc.RootElement.GetProperty("tamperRejected").GetBoolean());
            }
            finally
            {
                if (Directory.Exists(tempDir))
                {
                    Directory.Delete(tempDir, recursive: true);
                }
            }
        }

        [Fact]
        public void ReleaseHelpers_ValidateStagedPayloadAndRejectLeakedRevitApiOrDuplicateXml()
        {
            var repoRoot = GetAssemblyMetadata("AxisRepoRoot");
            var manifestHelpersPath = Path.Combine(repoRoot, "scripts", "AxisManifest.ps1");
            var releaseHelpersPath = Path.Combine(repoRoot, "scripts", "AxisRelease.ps1");
            var defaultsXmlSource = Path.Combine(repoRoot, "Defaults", "ParametersSettings.xml");
            var tempDir = Path.Combine(Path.GetTempPath(), $"axis_staged_payload_{Guid.NewGuid():N}");
            Directory.CreateDirectory(Path.Combine(tempDir, "Defaults"));
            File.Copy(defaultsXmlSource, Path.Combine(tempDir, "Defaults", "ParametersSettings.xml"));

            foreach (var year in new[] { "2024", "2025", "2026", "2027" })
            {
                var binDir = Path.Combine(tempDir, "Bin", $"Revit{year}");
                Directory.CreateDirectory(binDir);
                File.WriteAllBytes(Path.Combine(binDir, $"ExcelExporterImporter.{year}.dll"), new byte[] { 0x4D, 0x5A });
            }

            try
            {
                var psCommand =
                    "$ErrorActionPreference = 'Stop'; " +
                    ". $env:AXIS_TEST_MANIFEST_HELPERS; " +
                    ". $env:AXIS_TEST_RELEASE_HELPERS; " +
                    "$null = Write-ManifestJson -RootDir $env:AXIS_TEST_STAGE -ManifestVersion '1.0.0.0' -ManifestBuildId 'gha-99' -ManifestInteropContractVersion '1.0' -ManifestInstallPath 'C:\\Program Files\\Pascall-Watson\\Axis' -SupportedVersions @('2024', '2025', '2026', '2027'); " +
                    "Test-AxisStagedPayload -StagingRoot $env:AXIS_TEST_STAGE -ExpectedVersion '1.0.0.0' -ExpectedBuildId 'gha-99' -ExpectedInteropContractVersion '1.0'; " +
                    "$leakedDll = Join-Path $env:AXIS_TEST_STAGE 'Bin\\Revit2025\\RevitAPI.dll'; " +
                    "[System.IO.File]::WriteAllBytes($leakedDll, [byte[]]@(1)); " +
                    "$leakRejected = $false; " +
                    "try { Test-AxisStagedPayload -StagingRoot $env:AXIS_TEST_STAGE -ExpectedVersion '1.0.0.0' -ExpectedBuildId 'gha-99' -ExpectedInteropContractVersion '1.0' } catch { $leakRejected = $true }; " +
                    "Remove-Item -LiteralPath $leakedDll -Force; " +
                    "$dupXml = Join-Path $env:AXIS_TEST_STAGE 'Bin\\Revit2024\\ParametersSettings.xml'; " +
                    "[System.IO.File]::WriteAllText($dupXml, '<x/>'); " +
                    "$dupRejected = $false; " +
                    "try { Test-AxisStagedPayload -StagingRoot $env:AXIS_TEST_STAGE -ExpectedVersion '1.0.0.0' -ExpectedBuildId 'gha-99' -ExpectedInteropContractVersion '1.0' } catch { $dupRejected = $true }; " +
                    "@{ leakRejected = $leakRejected; dupRejected = $dupRejected } | ConvertTo-Json -Compress";

                var (exitCode, stdout, stderr) = RunPowerShellCommand(
                    psCommand,
                    new Dictionary<string, string>
                    {
                        ["AXIS_TEST_MANIFEST_HELPERS"] = manifestHelpersPath,
                        ["AXIS_TEST_RELEASE_HELPERS"] = releaseHelpersPath,
                        ["AXIS_TEST_STAGE"] = tempDir,
                    });

                Assert.True(exitCode == 0, $"Staged payload validation test failed (exit {exitCode}). stdout: {stdout} stderr: {stderr}");

                using var doc = JsonDocument.Parse(stdout.Trim());
                Assert.True(doc.RootElement.GetProperty("leakRejected").GetBoolean());
                Assert.True(doc.RootElement.GetProperty("dupRejected").GetBoolean());
            }
            finally
            {
                if (Directory.Exists(tempDir))
                {
                    Directory.Delete(tempDir, recursive: true);
                }
            }
        }

        [Fact]
        public void ReleaseScriptsAndWorkflows_ContainValidPowerShellSyntax()
        {
            var repoRoot = GetAssemblyMetadata("AxisRepoRoot");
            var scriptsToParse = new[]
            {
                Path.Combine(repoRoot, "scripts", "AxisManifest.ps1"),
                Path.Combine(repoRoot, "scripts", "AxisRelease.ps1"),
                Path.Combine(repoRoot, "scripts", "Build-PyRevitHybrid.ps1"),
                Path.Combine(repoRoot, "scripts", "Build-AxisReleasePackage.ps1"),
            };

            foreach (var scriptPath in scriptsToParse)
            {
                Assert.True(File.Exists(scriptPath), $"Expected PowerShell script not found at {scriptPath}");
            }

            var workflowFiles = new[]
            {
                Path.Combine(repoRoot, ".github", "workflows", "ci.yml"),
                Path.Combine(repoRoot, ".github", "workflows", "release.yml"),
            };

            var extractedRunBlocks = new List<(string WorkflowFile, int BlockIndex, string Script)>();
            foreach (var workflowPath in workflowFiles)
            {
                Assert.True(File.Exists(workflowPath), $"Expected GitHub workflow not found at {workflowPath}");
                var content = File.ReadAllText(workflowPath);
                Assert.Contains("runs-on: windows-latest", content);
                Assert.Contains("Axis.msi", content);
                Assert.Contains("SHA256SUMS.txt", content);

                var lines = content.Replace("\r\n", "\n").Split('\n');
                for (var i = 0; i < lines.Length; i++)
                {
                    var trimmed = lines[i].TrimStart(' ');
                    if (!trimmed.Equals("run: |", StringComparison.Ordinal))
                    {
                        continue;
                    }

                    var runIndent = lines[i].Length - trimmed.Length;
                    var blockLines = new List<string>();
                    for (var j = i + 1; j < lines.Length; j++)
                    {
                        var candidate = lines[j];
                        if (string.IsNullOrWhiteSpace(candidate))
                        {
                            blockLines.Add(string.Empty);
                            continue;
                        }

                        var candidateIndent = candidate.Length - candidate.TrimStart(' ').Length;
                        if (candidateIndent <= runIndent)
                        {
                            i = j - 1;
                            break;
                        }

                        blockLines.Add(candidate.Substring(Math.Min(candidate.Length, runIndent + 2)));
                        if (j == lines.Length - 1)
                        {
                            i = j;
                        }
                    }

                    extractedRunBlocks.Add((Path.GetFileName(workflowPath), extractedRunBlocks.Count + 1, string.Join("\n", blockLines)));
                }
            }

            Assert.True(extractedRunBlocks.Count >= 6, $"Expected at least 6 PowerShell run blocks across workflows, found {extractedRunBlocks.Count}.");

            var tempBlocksDir = Path.Combine(Path.GetTempPath(), $"axis_wf_blocks_{Guid.NewGuid():N}");
            Directory.CreateDirectory(tempBlocksDir);
            try
            {
                var allPsFiles = new List<string>(scriptsToParse);
                foreach (var (workflowFile, blockIndex, script) in extractedRunBlocks)
                {
                    var blockPath = Path.Combine(tempBlocksDir, $"{workflowFile}.block{blockIndex}.ps1");
                    File.WriteAllText(blockPath, script);
                    allPsFiles.Add(blockPath);
                }

                var psCommand =
                    "$ErrorActionPreference = 'Stop'; " +
                    "$files = $env:AXIS_TEST_PS_FILES -split ';'; " +
                    "foreach ($f in $files) { " +
                    "  $t = $null; $e = $null; " +
                    "  $null = [System.Management.Automation.Language.Parser]::ParseFile($f, [ref]$t, [ref]$e); " +
                    "  if ($e.Count -gt 0) { throw \"Syntax error in ${f}: $($e | Out-String)\" } " +
                    "}; " +
                    "@{ parsedFiles = $files.Count } | ConvertTo-Json -Compress";

                var (exitCode, stdout, stderr) = RunPowerShellCommand(
                    psCommand,
                    new Dictionary<string, string>
                    {
                        ["AXIS_TEST_PS_FILES"] = string.Join(";", allPsFiles),
                    });

                Assert.True(exitCode == 0, $"Workflow/script PowerShell AST parse failed (exit {exitCode}). stdout: {stdout} stderr: {stderr}");
            }
            finally
            {
                if (Directory.Exists(tempBlocksDir))
                {
                    Directory.Delete(tempBlocksDir, recursive: true);
                }
            }
        }

        private static MetadataLoadContext CreateMetadataLoadContext(out Assembly targetAssembly)
        {
            var repoRoot = GetAssemblyMetadata("AxisRepoRoot");
            var configuration = GetAssemblyMetadata("AxisBuildConfiguration");
            var outputDir = Path.Combine(
                repoRoot,
                "ExcelExporterImporter",
                "bin",
                configuration,
                "Revit2025",
                "net8.0-windows");
            var targetAssemblyPath = Path.Combine(outputDir, "ExcelExporterImporter.2025.dll");
            var revitApiPath = Path.Combine(repoRoot, "dependencies", "2025", "RevitAPI.dll");

            Assert.True(File.Exists(targetAssemblyPath), $"Built interop assembly not found at {targetAssemblyPath}");
            Assert.True(File.Exists(revitApiPath), $"RevitAPI reference assembly not found at {revitApiPath}");

            var assemblyPaths = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            void AddDirectory(string dir)
            {
                if (!Directory.Exists(dir))
                {
                    return;
                }

                foreach (var dll in Directory.GetFiles(dir, "*.dll"))
                {
                    var fileName = Path.GetFileName(dll);
                    if (!assemblyPaths.ContainsKey(fileName))
                    {
                        assemblyPaths[fileName] = dll;
                    }
                }
            }

            AddDirectory(outputDir);
            assemblyPaths[Path.GetFileName(revitApiPath)] = revitApiPath;
            AddDirectory(Path.GetDirectoryName(typeof(object).Assembly.Location));

            var resolver = new PathAssemblyResolver(assemblyPaths.Values);
            var context = new MetadataLoadContext(resolver, coreAssemblyName: typeof(object).Assembly.GetName().Name);
            targetAssembly = context.LoadFromAssemblyPath(targetAssemblyPath);
            return context;
        }

        private static string GetAssemblyMetadata(string key)
        {
            var attribute = typeof(InteropContractTests).Assembly
                .GetCustomAttributes<AssemblyMetadataAttribute>()
                .FirstOrDefault(a => string.Equals(a.Key, key, StringComparison.Ordinal));

            Assert.NotNull(attribute);
            Assert.False(string.IsNullOrWhiteSpace(attribute.Value), $"AssemblyMetadata '{key}' must not be empty.");
            return attribute.Value;
        }

        private static void AssertStaticMethod(
            Type interopType,
            string methodName,
            string expectedReturnType,
            params string[] expectedParameterTypes)
        {
            var methods = interopType
                .GetMethods(BindingFlags.Public | BindingFlags.Static)
                .Where(m => string.Equals(m.Name, methodName, StringComparison.Ordinal))
                .ToArray();

            var method = Assert.Single(methods);
            Assert.Equal(expectedReturnType, FormatTypeName(method.ReturnType));

            var actualParamTypes = method.GetParameters()
                .Select(p => FormatTypeName(p.ParameterType))
                .ToArray();
            Assert.Equal(expectedParameterTypes, actualParamTypes);
        }

        private static Type AssertDtoProperties(
            Assembly assembly,
            string typeName,
            IDictionary<string, (string TypeName, bool Writable)> expectedProperties)
        {
            var type = assembly.GetType($"{InteropNamespace}.{typeName}", throwOnError: false);
            Assert.NotNull(type);
            Assert.True(type.IsPublic, $"{typeName} must be public.");

            foreach (var entry in expectedProperties)
            {
                var prop = type.GetProperty(entry.Key, BindingFlags.Public | BindingFlags.Instance);
                Assert.NotNull(prop);
                Assert.True(prop.CanRead, $"{typeName}.{entry.Key} must be readable.");
                Assert.Equal(entry.Value.Writable, prop.CanWrite && prop.SetMethod != null && prop.SetMethod.IsPublic);
                Assert.Equal(entry.Value.TypeName, FormatTypeName(prop.PropertyType));
            }

            return type;
        }

        private static void AssertPublicConstructors(Type type, params string[][] expectedSignatures)
        {
            var actualSignatures = type
                .GetConstructors(BindingFlags.Public | BindingFlags.Instance)
                .Select(ctor => string.Join(
                    ", ",
                    ctor.GetParameters().Select(p => FormatTypeName(p.ParameterType))))
                .OrderBy(sig => sig, StringComparer.Ordinal)
                .ToArray();

            var formattedExpected = expectedSignatures
                .Select(sig => string.Join(", ", sig))
                .OrderBy(sig => sig, StringComparer.Ordinal)
                .ToArray();

            Assert.Equal(formattedExpected, actualSignatures);
        }

        private static (int ExitCode, string Stdout, string Stderr) RunPowerShellCommand(
            string command,
            IDictionary<string, string> environmentOverrides)
        {
            var shellExecutable = ResolvePowerShellExecutable();
            var startInfo = new ProcessStartInfo
            {
                FileName = shellExecutable,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                CreateNoWindow = true,
            };
            startInfo.ArgumentList.Add("-NoProfile");
            startInfo.ArgumentList.Add("-NonInteractive");
            if (OperatingSystem.IsWindows())
            {
                startInfo.ArgumentList.Add("-ExecutionPolicy");
                startInfo.ArgumentList.Add("Bypass");
            }

            startInfo.ArgumentList.Add("-Command");
            startInfo.ArgumentList.Add(command);

            foreach (var entry in environmentOverrides)
            {
                startInfo.Environment[entry.Key] = entry.Value;
            }

            using var process = Process.Start(startInfo);
            Assert.NotNull(process);

            var stdoutTask = process.StandardOutput.ReadToEndAsync();
            var stderrTask = process.StandardError.ReadToEndAsync();
            Assert.True(process.WaitForExit(30_000), "PowerShell manifest helper timed out.");
            return (process.ExitCode, stdoutTask.GetAwaiter().GetResult(), stderrTask.GetAwaiter().GetResult());
        }

        private static string ResolvePowerShellExecutable()
        {
            var candidates = OperatingSystem.IsWindows()
                ? new[] { "pwsh.exe", "powershell.exe" }
                : new[] { "pwsh" };

            var pathVar = Environment.GetEnvironmentVariable("PATH") ?? string.Empty;
            foreach (var candidate in candidates)
            {
                foreach (var dir in pathVar.Split(Path.PathSeparator, StringSplitOptions.RemoveEmptyEntries))
                {
                    var fullPath = Path.Combine(dir.Trim(), candidate);
                    if (File.Exists(fullPath))
                    {
                        return fullPath;
                    }
                }
            }

            return candidates[^1];
        }

        private static string FormatTypeName(Type type)
        {
            if (type.IsGenericType)
            {
                var genericDefinition = type.GetGenericTypeDefinition().FullName;
                var args = string.Join(",", type.GetGenericArguments().Select(FormatTypeName));
                return $"{genericDefinition}[{args}]";
            }

            return type.FullName;
        }
    }
}
