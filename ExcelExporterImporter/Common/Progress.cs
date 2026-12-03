using System;
using ExcelExporterImporter.Interop;

namespace ExcelExporterImporter.Common
{
    public class Progress
    {
        public virtual void Increment(int value)
        {
        }

        public virtual void SetStatus(string status)
        {
        }
    }

    public sealed class CallbackProgress : Progress
    {
        private readonly Action<ProgressInfo> callback;
        private readonly int maxValue;
        private int currentValue;

        public CallbackProgress(Action<ProgressInfo> callback, int maxValue)
        {
            if (callback == null) throw new ArgumentNullException("callback");

            this.callback = callback;
            this.maxValue = maxValue > 0 ? maxValue : 1;
        }

        public override void Increment(int value)
        {
            if (value > 0)
                currentValue = Math.Min(currentValue + value, maxValue);

            Report(null);
        }

        public override void SetStatus(string status)
        {
            Report(status);
        }

        private void Report(string status)
        {
            callback(new ProgressInfo(status, currentValue, maxValue));
        }
    }
}