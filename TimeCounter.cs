using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ExcelDnaCalculationCrashIssue
{
    /// <summary>
    /// Simple wrapper for stopwatch.
    /// </summary>
    internal class TimeCounter
    {
        public decimal ElapsedTimeMs { get; set; } = 0;
        private Stopwatch _stopwatch = new Stopwatch();
        private string _taskName = string.Empty;

        public TimeCounter(string taskName)
        {
            _taskName = taskName;
            _stopwatch.Start();
        }

        public TimeCounter()
        {
            _stopwatch.Start();
        }

        public TimeCounter(bool start)
        {
            if (start) 
            {
                _stopwatch.Start();
            }
        }

        public void Start()
        {
            _stopwatch.Start();
        }

        public decimal Stop()
        {
            _stopwatch.Stop();
            ElapsedTimeMs = Convert.ToDecimal(_stopwatch.Elapsed.TotalMilliseconds);
            return ElapsedTimeMs;
        }

        public void StopAndWriteLine() 
        {
            var elapsed = Stop();
            Debug.WriteLine($"TIMER: {_taskName} {elapsed}ms");
        }
    }
}
