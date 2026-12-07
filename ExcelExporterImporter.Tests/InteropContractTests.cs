using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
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
            Assert.NotNull(exportRequestType.GetConstructor(Type.EmptyTypes));

            var importRequestType = AssertDtoProperties(assembly, "ImportRequest", new Dictionary<string, (string TypeName, bool Writable)>
            {
                ["WorkbookFilePath"] = ("System.String", true),
                ["ItemUniqueIds"] = ("System.Collections.Generic.IList`1[System.String]", true),
            });
            Assert.NotNull(importRequestType.GetConstructor(Type.EmptyTypes));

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

            AssertDtoProperties(assembly, "OperationSummary", new Dictionary<string, (string TypeName, bool Writable)>
            {
                ["RequestedCount"] = ("System.Int32", false),
                ["SucceededCount"] = ("System.Int32", false),
                ["FailedCount"] = ("System.Int32", false),
                ["SkippedCount"] = ("System.Int32", false),
            });

            AssertDtoProperties(assembly, "ProgressInfo", new Dictionary<string, (string TypeName, bool Writable)>
            {
                ["Message"] = ("System.String", false),
                ["Value"] = ("System.Int32", false),
                ["MaxValue"] = ("System.Int32", false),
            });
        }

        [Fact]
        public void BuildScript_EmitsInteropContractVersionInManifestFromInteropSource()
        {
            var repoRoot = GetAssemblyMetadata("AxisRepoRoot");
            var scriptPath = Path.Combine(repoRoot, "scripts", "Build-PyRevitHybrid.ps1");
            var interopSourcePath = Path.Combine(repoRoot, "ExcelExporterImporter", "Interop", "ExcelExporterImporterInterop.cs");
            Assert.True(File.Exists(scriptPath), $"Build script not found at {scriptPath}");
            Assert.True(File.Exists(interopSourcePath), $"Interop source not found at {interopSourcePath}");

            var scriptContent = File.ReadAllText(scriptPath);
            Assert.Contains("interopContractVersion", scriptContent);
            Assert.Contains("Get-InteropContractVersion", scriptContent);

            var interopSource = File.ReadAllText(interopSourcePath);
            var match = Regex.Match(
                interopSource,
                @"public\s+const\s+string\s+InteropContractVersion\s*=\s*""(\d+\.\d+)""\s*;");
            Assert.True(match.Success, "Interop source must match the pattern parsed by Build-PyRevitHybrid.ps1.");
            Assert.Equal(ExpectedContractVersion, match.Groups[1].Value);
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
