using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelDnaCalculationCrashIssue
{
    internal class Utils
    {

        /// <summary>
        /// Returns the path of the AddIn file.
        /// </summary>
        public static string GetCurrentPath()
        {
            if (string.IsNullOrEmpty(ExcelDnaUtil.XllPath))
            {
                throw new ArgumentNullException(nameof(ExcelDnaUtil.XllPath), "The full path cannot be null or empty.");
            }
            FileInfo fileInfo = new FileInfo(ExcelDnaUtil.XllPath);
            if (fileInfo.DirectoryName == null)
            {
                return String.Empty;
            }
            else
            {
                return fileInfo.DirectoryName;
            }
        }


    }
}
