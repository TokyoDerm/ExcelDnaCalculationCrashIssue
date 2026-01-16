using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using static ExcelDna.Integration.Rtd.ExcelRtdServer;
using Excel = Microsoft.Office.Interop.Excel;


namespace ExcelDnaCalculationCrashIssue
{
    internal class AppCalcManager
    {
        private static System.Threading.Timer? _timer = null;
        private static int _isProcessing = 0;

        private const int RefreshRateMilliseconds = 3000;

        /// <summary>
        /// Turns on live data updates.
        /// </summary>
        public static async Task InitialiseAsync()
        {
            // start update scheduler
            StartScheduler();
        }

        /// <summary>
        /// Sets up the Excel refresh scheduler.
        /// </summary>
        private static void StartScheduler()
        {
            // set up timer
            Log.Info($"StartScheduler() - refreshMilliseconds={RefreshRateMilliseconds}");
            _timer = new System.Threading.Timer(ProcessUpdates, null, 0, RefreshRateMilliseconds);
        }

        /// <summary>
        /// Stops the Excel refresh scheduler.
        /// </summary>
        public static async Task StopSchedulerAsync()
        {
            if (_timer != null)
            {
                Log.Info("StopSchedulerAsync");
                _timer.Dispose();
                _timer = null;
            }
        }

        /// <summary>
        /// Scheduled updates.
        /// </summary>
        private static void ProcessUpdates(object? state)
        {
            if (Interlocked.Exchange(ref _isProcessing, 1) == 1)
            {
                Log.Info("ALREADY RUNNING SO SKIP");
                return;
            }

            try
            {
                Log.Info("STARTING");

                MacroQueueManager.ExecuteMacro(
                    "AppCalc",
                    () => {
                        ExcelCore.XlApp.Calculate();
                    },
                    skipIfBusy: false
                );

                Log.Info("FINISHED");
            }
            finally
            {
                Interlocked.Exchange(ref _isProcessing, 0);
            }
        }

    }
}
