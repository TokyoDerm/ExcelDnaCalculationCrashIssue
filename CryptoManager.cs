using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using static ExcelDna.Integration.Rtd.ExcelRtdServer;
using Excel = Microsoft.Office.Interop.Excel;


namespace ExcelDnaCalculationCrashIssue
{
    internal class CryptoManager
    {
        public static Excel.Range? UdfCell { get; set; }
        private static System.Threading.Timer? _timer = null;
        private static int _isProcessing = 0;

        private static object[,] _excelData =
        {
            { "Symbol", "BidPrice", "BidQuantity", "AskPrice", "AskQuantity" },
            { "BTC",  43000m,  1.25m,  43010m,  0.98m },
            { "ETH",   2300m, 12.4m,   2302m,   9.6m },
            { "BNB",    315m, 45m,      316m,   38m },
            { "SOL",     98m, 320m,    98.2m,  290m },
            { "XRP",   0.62m, 8500m,  0.621m, 7900m },
            { "ADA",   0.51m, 6400m,  0.512m, 6000m },
            { "DOGE", 0.082m,22000m, 0.083m,21000m },
            { "AVAX",  36.5m, 510m,    36.6m,  480m },
            { "DOT",    7.1m,2100m,    7.12m, 1950m },
            { "TRX",  0.104m,7800m,  0.105m, 7400m },
            { "MATIC", 0.89m,3600m,  0.892m, 3300m },
            { "LINK",  14.6m, 980m,    14.7m,  910m },
            { "LTC",     72m, 410m,    72.2m,  380m },
            { "BCH",    245m, 120m,     246m,  110m },
            { "ATOM",   9.8m,1500m,    9.82m, 1400m },
            { "XLM",  0.129m,6700m,    0.13m, 6200m },
            { "ICP",   11.3m, 420m,    11.35m, 390m },
            { "FIL",    6.4m,1300m,    6.42m, 1200m },
            { "APT",    9.1m, 980m,    9.12m,  910m },
            { "NEAR",   3.6m,2100m,    3.62m, 1950m }
        };

        private const int RefreshRateMilliseconds = 50;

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
                    "CryptoUpdate",
                    () => {
                        if (UdfCell is Excel.Range cell && IsRangeValid(cell))
                        {
                            cell.Calculate();
                        }
                    },
                    skipIfBusy: true
                );

                Log.Info("FINISHED");
            }
            finally
            {
                Interlocked.Exchange(ref _isProcessing, 0);
            }
        }

        /// <summary>
        /// Returns data for Excel display.
        /// </summary>
        public static object?[,] GetCryptoQuotes()
        {
            return _excelData;
        }

        /// <summary>
        /// Checks if a range reference is still valid.
        /// </summary>
        public static bool IsRangeValid(Excel.Range? rng)
        {
            if (rng == null)
                return false;

            try
            {
                _ = rng.Address;
                return true;
            }
            catch
            {
                return false;
            }
        }

    }
}
