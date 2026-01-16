using ExcelDna.Integration;
using Microsoft.Office.Interop.Excel;
using System.Threading.Tasks;
using static ExcelDna.Integration.Rtd.ExcelRtdServer;
using Excel = Microsoft.Office.Interop.Excel;


namespace ExcelDnaCalculationCrashIssue
{
    public class ExcelCore : IExcelAddIn
    {
        public const string TestWorkbookName = "crash_test.xlsm";
        public static readonly Excel.Application XlApp = (Excel.Application)ExcelDnaUtil.Application;

        public void AutoOpen()
        {
            // initialise the logger
            Log.InitialiseFileTarget();
            Log.Info($"AutoOpen()");
        }

        /// <summary>
        /// Called when the addin (i.e. Excel) closes.
        /// </summary>
        public void AutoClose()
        {
            Log.Info($"AutoClose()");
        }

        /// <summary>
        /// Checks that the correct test workbook is active 
        /// and registers reference to crypto UDF cell.
        /// </summary>
        private static bool IsTestWorkbookValid() 
        {
            bool valid = false;
            string activeWorkbookName = string.Empty;

            if (XlApp.Workbooks.Count > 0)
            {
                activeWorkbookName = XlApp.ActiveWorkbook.Name;
                if (activeWorkbookName == TestWorkbookName) 
                {
                    CryptoManager.UdfCell = XlApp.ActiveWorkbook.Worksheets["crypto"].Cells[1, 1];
                    valid = true;
                }
            }
            if (!valid) 
            {
                Log.Error($"Invalid workbook. Pls open and activate {TestWorkbookName}.");
            }
            return valid;
        } 

        /// <summary>
        /// Called from sheet to start test schedulers.
        /// </summary>
        [ExcelCommand(MenuName = "CrashTest", MenuText = "Start")]
        /// 
        public static void CrashTestStart()
        {
            try
            {
                if (IsTestWorkbookValid()) 
                {
                    // make sure we're on manual app calc
                    XlApp.Calculation = XlCalculation.xlCalculationManual;
                    // run the schedulers
                    Task.Run(() => CryptoManager.InitialiseAsync());
                    Task.Run(() => AppCalcManager.InitialiseAsync());
                }
            }
            catch (Exception ex)
            {
                Log.Error(ex);
            }
        }

        /// <summary>
        /// Called from sheet to end test schedulers.
        /// </summary>
        [ExcelCommand(MenuName = "CrashTest", MenuText = "End")]
        public static void CrashTestEnd()
        {
            try
            {
                Task.Run(() => CryptoManager.StopSchedulerAsync());
                Task.Run(() => AppCalcManager.StopSchedulerAsync());
            }
            catch (Exception ex)
            {
                Log.Error(ex);
            }
        }

        [ExcelFunction(Description = "Returns crypto quotes 2D array to Excel sheet.", IsVolatile = true)]
        public static object?[,] CrashTestGetCryptoQuotes()
        {
            try
            {
                Log.Info($"CrashTestGetCryptoQuotes() - START");
                var result = CryptoManager.GetCryptoQuotes();
                Log.Info($"CrashTestGetCryptoQuotes() - END");
                return result;
            }
            catch (Exception ex)
            {
                Log.Error(ex);
                return new object[,] { { ExcelEmpty.Value } };
            }
        }


    }

}
