using NLog;
using NLog.Targets;

namespace ExcelDnaCalculationCrashIssue
{
    internal class Log
    {
        // reference to the NLog logger object
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();


        #region Log Error
        public static void Error(Exception ex, DateTime runTime)
        {
            LogMsg(LogLevel.Error, ex, string.Empty, runTime);
        }
        public static void Error(string message)
        {
            LogMsg(LogLevel.Error, null, message, null);
        }

        public static void Error(Exception ex, string message)
        {
            LogMsg(LogLevel.Error, ex, message, null);
        }

        public static void Error(string message, DateTime runTime)
        {
            LogMsg(LogLevel.Error, null, message, runTime);
        }

        public static void Error(Exception ex)
        {
            LogMsg(LogLevel.Error, ex, string.Empty, null);
        }

        #endregion


        #region Log Info
        public static void Info(string message)
        {
            LogMsg(LogLevel.Info, null, message, null);
        }

        public static void Info(string message, DateTime? runTime)
        {
            LogMsg(LogLevel.Info, null, message, runTime);
        }

        public static void Info(Exception ex, string message, DateTime runTime)
        {
            LogMsg(LogLevel.Info, ex, message, runTime);
        }
        public static void Info(Exception ex, string message)
        {
            LogMsg(LogLevel.Info, ex, message, null);
        }

        #endregion

        /// <summary>
        /// Wrapper function to handle all log messages.
        /// </summary>
        private static void LogMsg(LogLevel logLevel, Exception? ex, string message, DateTime? runTime)
        {
            // add the current timestamp to message as the NLog 'logged'
            // timestamp may be slightly different due to async logging
            var timestamp = DateTime.Now.ToString("HH:mm:ss.fff");
            message = $"{timestamp} {message}";
            LogEventInfo logEvent = new LogEventInfo(logLevel, Logger.Name, message);
            logEvent.Exception = ex;
            // NOTE: use typeof(Log) so that NLog looks 1-level up the
            // stack to find correct callsite instead of this wrapper.
            Logger.Log(typeof(Log), logEvent);
        }

        /// <summary>
        /// Initialise the nlog file target.
        /// <summary>
        public static void InitialiseFileTarget()
        {
            // point the logger to the correct config file
            string addInPath = Utils.GetCurrentPath();
            string cfgFilePath = Path.Combine(addInPath, "NLog.config");
            LogManager.Configuration = new NLog.Config.XmlLoggingConfiguration(cfgFilePath);
            // set up log folder
            string appDataFolder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ExcelDnaCalculationCrashIssue");
            Directory.CreateDirectory(appDataFolder);
            string logFolder = Path.Combine(appDataFolder, "Logs");
            Directory.CreateDirectory(logFolder);
            string date = DateTime.UtcNow.ToString("yyyy-MM-dd");
            // set the nlog internal log file
            string internalFilePath = Path.Combine(logFolder, $"{date}-nlog-internal.log");
            NLog.Common.InternalLogger.LogFile = internalFilePath;
            // now set the output log file
            var fileTarget = (FileTarget?)LogManager.Configuration.FindTargetByName("file");
            string fileTargetPath = Path.Combine(logFolder, $"{date}-nlog.log");
            if (fileTarget != null) 
            {
                fileTarget.FileName = fileTargetPath;
            }
        }

    }
}
