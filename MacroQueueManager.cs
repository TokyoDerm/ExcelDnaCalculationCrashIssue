using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using ExcelDna.Integration;

namespace ExcelDnaCalculationCrashIssue
{


    /// <summary>
    /// Class acts as a centralised pipe and "pre-queue" for all requests 
    /// to the Excel front-end to ensure only one task is sent to the 
    /// Excel macro queue at one time. If there is currently a task working 
    /// in Excel then new requests are either skipped or queued up internally.
    /// </summary>
    public static class MacroQueueManager
    {
        private static readonly object _lock = new object();
        private static readonly Queue<MacroTask> _queue = new Queue<MacroTask>();
        private static bool _isRunning = false;
        private static bool _isStopping = false;
        private static Thread _processorThread;
        private static int _delayBeforeFullCalcMs = 10;
        private static int _delayAfterFullCalcMs = 10;

        /// <summary>
        /// Private class to keep track of each task in the queue.
        /// </summary>
        private class MacroTask
        {
            public string Type { get; }
            public Action Action { get; }
            public DateTime EnqueueTime { get; }
            public bool SkipIfBusy { get; }
            public DateTime? RunTime { get; }
            public TaskCompletionSource<(decimal queueMs, decimal execMs)> Completion { get; }

            public MacroTask(
                string type,
                Action action,
                DateTime enqueueTime,
                bool skipIfBusy,
                TaskCompletionSource<(decimal queueMs, decimal execMs)> completion)
            {
                Type = type;
                Action = action;
                EnqueueTime = enqueueTime;
                SkipIfBusy = skipIfBusy;
                Completion = completion;
            }
        }


        /// <summary>
        /// Static constructor - starts the queue processor thread.
        /// </summary>
        static MacroQueueManager()
        {
            _processorThread = new Thread(ProcessQueue)
            {
                IsBackground = true,
                Name = "MacroQueueProcessor"
            };
            _processorThread.Start();
        }

        /// <summary>
        /// Called for any interaction with the Excel object model 
        /// e.g. to run Application.Calculate() or simply get Range.Value.
        /// </summary>
        public static void ExecuteMacro(string type, Action action, bool skipIfBusy,
                                        DateTime? runTime, out decimal queueTime, out decimal execTime)
        {
            var tcs = new TaskCompletionSource<(decimal, decimal)>();

            lock (_lock)
            {
                // If stopping, do not queue new tasks
                if (_isStopping)
                {
                    Log.Info($"MacroQueue - {type} - SKIP (stopping)");
                    queueTime = execTime = 0;
                    return;
                }

                // If skipIfBusy flag is set and it's busy, then exit
                if (skipIfBusy && (_queue.Count > 0 || _isRunning))
                {
                    Log.Info($"MacroQueue - {type} - SKIP");
                    queueTime = execTime = 0;
                    return;
                }

                // Enqueue the task
                _queue.Enqueue(new MacroTask(
                    type,
                    action,
                    DateTime.UtcNow,
                    skipIfBusy,
                    tcs
                ));

                // Log the latest queue state
                LogQueueStatus();

                // Wake up processor if waiting
                Monitor.PulseAll(_lock);
            }

            // Wait for task completion
            (var queueMs, var execMs) = tcs.Task.Result;
            queueTime = queueMs;
            execTime = execMs;
        }

        /// <summary>
        /// Overload - basic version without out params.
        /// </summary>
        public static void ExecuteMacro(string type, Action action, bool skipIfBusy)
        {
            ExecuteMacro(type, action, skipIfBusy, null, out _, out _);
        }

        /// <summary>
        /// Stops the queue processor gracefully.
        /// </summary>
        public static void StopProcessing()
        {
            lock (_lock)
            {
                _isStopping = true;
                Monitor.PulseAll(_lock);
            }
            _processorThread.Join();
            Log.Info("MacroQueueManager processing stopped.");
        }

        /// <summary>
        /// The main processing loop.
        /// </summary>
        private static void ProcessQueue()
        {
            while (true)
            {
                MacroTask? task = null;

                lock (_lock)
                {
                    while ((_queue.Count == 0 || _isRunning) && !_isStopping)
                    {
                        Monitor.Wait(_lock);
                    }

                    if (_isStopping)
                    {
                        return; // Exit thread
                    }

                    task = _queue.Dequeue();
                    _isRunning = true;
                    LogQueueStatus();
                }

                if (task != null)
                {
                    var addinQueueMs = (decimal)(DateTime.UtcNow - task.EnqueueTime).TotalMilliseconds;
                    DateTime? runTime = task.RunTime;

                    // Special handling for AppCalc
                    if (task.Type == "AppCalc")
                    {
                        // Pre-delay: Xms before calling Excel
                        Thread.Sleep(_delayBeforeFullCalcMs);
                        Log.Info($"MacroQueue - {task.Type} - START (with {_delayBeforeFullCalcMs}ms pre delay)", runTime);

                        var execTimer = new TimeCounter(false);
                        var excelQueueTimer = new TimeCounter();
                        var doneEvent = new ManualResetEvent(false);

                        ExcelAsyncUtil.QueueAsMacro(() =>
                        {
                            try
                            {
                                excelQueueTimer.Stop();
                                execTimer.Start();
                                task.Action();
                            }
                            finally
                            {
                                execTimer.Stop();
                                doneEvent.Set();
                            }
                        });

                        doneEvent.WaitOne();

                        // Post-delay: Xms after macro execution
                        Thread.Sleep(_delayAfterFullCalcMs);
                        Log.Info($"MacroQueue - {task.Type} - END (with {_delayAfterFullCalcMs}ms pre delay)", runTime);

                        var execMs = execTimer.ElapsedTimeMs;
                        var totalQueueMs = addinQueueMs + excelQueueTimer.ElapsedTimeMs;

                        Log.Info($"MacroQueue - {task.Type} - END - " +
                                 $"addinQueueTime={addinQueueMs} " +
                                 $"excelQueueTime={excelQueueTimer.ElapsedTimeMs} " +
                                 $"totalQueueTime={totalQueueMs} " +
                                 $"execTime={execMs}", runTime);

                        task.Completion.SetResult((totalQueueMs, execMs));

                        lock (_lock)
                        {
                            _isRunning = false;
                            Monitor.PulseAll(_lock); // wake up next queued task
                        }

                        continue; // move to next loop iteration
                    }

                    Log.Info($"MacroQueue - {task.Type} - START", runTime);

                    var execTimerDefault = new TimeCounter(false);
                    var excelQueueTimerDefault = new TimeCounter();
                    var doneEventDefault = new ManualResetEvent(false);

                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try
                        {
                            excelQueueTimerDefault.Stop();
                            execTimerDefault.Start();
                            task.Action();
                        }
                        finally
                        {
                            execTimerDefault.Stop();
                            doneEventDefault.Set();
                        }
                    });

                    doneEventDefault.WaitOne();

                    var execMsDefault = execTimerDefault.ElapsedTimeMs;
                    var totalQueueMsDefault = addinQueueMs + excelQueueTimerDefault.ElapsedTimeMs;

                    Log.Info($"MacroQueue - {task.Type} - END - " +
                              $"addinQueueTimeMs={addinQueueMs} " +
                              $"excelQueueTimeMs={excelQueueTimerDefault.ElapsedTimeMs} " +
                              $"totalQueueTimeMs={totalQueueMsDefault} " +
                              $"execTimeMs={execMsDefault} " +
                              $"totalTimeMs={totalQueueMsDefault + execMsDefault}");

                    task.Completion.SetResult((totalQueueMsDefault, execMsDefault));

                    lock (_lock)
                    {
                        _isRunning = false;
                        Monitor.PulseAll(_lock); // wake up next queued task
                    }
                }
            }
        }

        /// <summary>
        /// Log the current state of the queue.
        /// </summary>
        private static void LogQueueStatus()
        {
            lock (_lock)
            {
                if (_queue.Count > 0)
                {
                    var statuses = new List<string>();
                    int i = 1;
                    foreach (var task in _queue)
                    {
                        statuses.Add($"{i}. {task.Type}");
                        i++;
                    }
                    Log.Info($"MacroQueue - STATUS - {string.Join(" ", statuses)}");
                }
            }
        }
    }
}
