using System;
using System.Collections.Generic;
using ExcelExporterImporter.Common;
using ExcelExporterImporter.Interop;
using Xunit;

namespace ExcelExporterImporter.Tests
{
    public class ProgressTests
    {
        [Fact]
        public void BaseProgress_NoOpMethodsDoNotThrow()
        {
            var progress = new Progress();

            progress.SetStatus("Exporting");
            progress.Increment(5);
        }

        [Fact]
        public void CallbackProgress_ReportsClampedIncrementsAndStatus()
        {
            var updates = new List<ProgressInfo>();
            var progress = new CallbackProgress(updates.Add, 10);

            progress.SetStatus("Starting");
            progress.Increment(6);
            progress.Increment(8);
            progress.Increment(-3);

            Assert.Equal(4, updates.Count);

            Assert.Equal("Starting", updates[0].Message);
            Assert.Equal(0, updates[0].Value);
            Assert.Equal(10, updates[0].MaxValue);

            Assert.Null(updates[1].Message);
            Assert.Equal(6, updates[1].Value);
            Assert.Equal(10, updates[1].MaxValue);

            Assert.Equal(10, updates[2].Value);
            Assert.Equal(10, updates[3].Value);
        }

        [Fact]
        public void CallbackProgress_ClampsNonPositiveMaxValueToOne()
        {
            ProgressInfo latest = null;
            var progress = new CallbackProgress(info => latest = info, 0);

            progress.Increment(5);

            Assert.NotNull(latest);
            Assert.Equal(1, latest.MaxValue);
            Assert.Equal(1, latest.Value);
        }

        [Fact]
        public void CallbackProgress_ThrowsWhenCallbackIsNull()
        {
            Assert.Throws<ArgumentNullException>(() => new CallbackProgress(null, 5));
        }
    }
}
