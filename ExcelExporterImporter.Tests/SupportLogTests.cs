using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelExporterImporter.Configuration;
using ExcelExporterImporter.Support;
using log4net;
using log4net.Appender;
using log4net.Repository.Hierarchy;
using Xunit;

namespace ExcelExporterImporter.Tests
{
    [CollectionDefinition("SupportLogSerial", DisableParallelization = true)]
    public class SupportLogCollectionDefinition
    {
    }

    [Collection("SupportLogSerial")]
    public class SupportLogTests : IDisposable
    {
        private readonly string tempLogDir;
        private readonly string previousLogDirEnv;

        public SupportLogTests()
        {
            tempLogDir = Path.Combine(Path.GetTempPath(), "AxisSupportLogTests_" + Guid.NewGuid().ToString("N"));
            previousLogDirEnv = Environment.GetEnvironmentVariable(AxisPaths.LogDirEnvVar);
            SupportLog.ResetForTesting();
        }

        public void Dispose()
        {
            Environment.SetEnvironmentVariable(AxisPaths.LogDirEnvVar, previousLogDirEnv);
            SupportLog.ResetForTesting();
            try
            {
                if (Directory.Exists(tempLogDir))
                    Directory.Delete(tempLogDir, true);
            }
            catch
            {
            }
        }

        [Fact]
        public void LogFilePath_DefaultsToLocalAppDataAxisLogs()
        {
            Environment.SetEnvironmentVariable(AxisPaths.LogDirEnvVar, null);

            var expected = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "Pascall-Watson",
                "Axis",
                "Logs",
                "axis-backend.log");

            Assert.Equal(expected, SupportLog.LogFilePath);
        }

        [Fact]
        public void EnsureConfigured_HonoursPwAxisLogDirAndWritesStandardFormattedLineWith5MbRotation()
        {
            Environment.SetEnvironmentVariable(AxisPaths.LogDirEnvVar, tempLogDir);

            SupportLog.Info(
                "unit-test-event",
                new Dictionary<string, object> { { "operationId", "op-42" } });

            var expectedFile = Path.Combine(tempLogDir, "axis-backend.log");
            Assert.Equal(expectedFile, SupportLog.LogFilePath);
            Assert.True(File.Exists(expectedFile));

            var hierarchy = LogManager.GetRepository() as Hierarchy;
            Assert.NotNull(hierarchy);
            var appender = hierarchy.Root.Appenders.OfType<RollingFileAppender>().SingleOrDefault();
            Assert.NotNull(appender);
            Assert.Equal(5 * 1024 * 1024, appender.MaxFileSize);
            Assert.Equal(10, appender.MaxSizeRollBackups);
            Assert.Equal(RollingFileAppender.RollingMode.Size, appender.RollingStyle);

            var content = File.ReadAllText(expectedFile);
            Assert.Matches(
                new Regex(@"^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}\.\d{3} \[INFO\] \[Axis\.Backend\] event=""unit-test-event"" operationId=""op-42"""),
                content);
        }
    }
}
