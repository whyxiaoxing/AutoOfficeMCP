using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Pipes;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using Office.Config;
using Office.Contracts;

namespace Office.Parallel
{
    /// <summary>
    /// 每文件一个 worker 的启动与复用器（2026-12-02 改造）：
    /// 复用键 = userId|appType|规范化文件路径；同键作业复用同一进程与已打开文档，
    /// 文档生命周期跟随进程——worker 空闲超时、收到 shutdown、或 Office 进程消失即释放。
    /// 失败/心跳失联的 worker 会被丢弃并在本次作业内最多重试 1 次。
    /// 在册 worker 受 worker.maxWarmWorkers 限制，超出时回收最久未用的空闲 worker。
    /// </summary>
    internal sealed class WorkerProcessPool
    {
        private readonly object _sync;
        private readonly ConcurrentDictionary<string, WorkerProcess> _workers;
        private readonly int _idleTimeoutSec;
        private readonly int _startupTimeoutSec;
        private readonly int _jobTimeoutSec;
        private readonly int _memoryLimitMb;
        private readonly int _heartbeatTimeoutSec;
        private readonly string _pipePrefix;
        private readonly string _exePath;
        private readonly ConcurrentDictionary<string, int> _restartCounts;
        private readonly Timer _idleTimer;
        private int _stopping;
        private long _evicted;

        public WorkerProcessPool()
        {
            _sync = new object();
            _workers = new ConcurrentDictionary<string, WorkerProcess>(StringComparer.OrdinalIgnoreCase);
            AppConfig config = AppConfig.Current;
            _idleTimeoutSec = Math.Max(30, config.WorkerIdleTimeoutSec);
            _startupTimeoutSec = Math.Max(5, config.WorkerStartupTimeoutSec);
            _jobTimeoutSec = Math.Max(5, config.WorkerJobTimeoutSec);
            _memoryLimitMb = Math.Max(0, config.WorkerMemoryLimitMb);
            _heartbeatTimeoutSec = Math.Max(6, config.WorkerHeartbeatTimeoutSec);
            _restartCounts = new ConcurrentDictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            _pipePrefix = string.IsNullOrWhiteSpace(config.WorkerPipeNamePrefix)
                ? "AutoOfficeMCP.Worker"
                : config.WorkerPipeNamePrefix.Trim();
            _exePath = Process.GetCurrentProcess().MainModule.FileName;
            _idleTimer = new Timer(EvictIdleWorkers, null, 30000, 30000);
        }

        public int Count
        {
            get { return _workers.Count; }
        }

        public long EvictedCount
        {
            get { return Interlocked.Read(ref _evicted); }
        }

        /// <summary>
        /// 一进程一作业：每次调用都启动新的 worker 进程（进程内只创建一个 Application）。
        /// 创建或首次轻量调用失败时，为本次作业再启动一个新 worker（最多 1 次重试）；
        /// 作业中途 Office 被杀不重试，直接返回本次失败，下一次作业重新拉新进程。
        /// </summary>
        public async Task<ParallelJobOutcome> EnqueueAsync(
            string userId,
            string appType,
            OfficeWorkItem item,
            Action<string, int> onStarted,
            CancellationToken cancellationToken)
        {
            if (item == null)
            {
                return Failure(OfficeErrorCode.INVALID_PARAMS, "并行作业为空。");
            }
            if (Volatile.Read(ref _stopping) != 0)
            {
                return Failure(OfficeErrorCode.OFFICE_BUSY, "worker 进程池正在关闭，作业未执行。");
            }

            string normalizedApp = ParallelToolCatalog.NormalizeApp(appType);
            if (normalizedApp.Length == 0)
            {
                return Failure(OfficeErrorCode.INVALID_PARAMS, "appType 必须是 excel、word 或 ppt。");
            }

            string normalizedUser = string.IsNullOrWhiteSpace(userId) ? "default" : userId.Trim();
            // 每文件一个 worker：同一 userId + app + 文件复用同一进程与已打开文档，
            // 文档生命周期跟随进程（进程退出/崩溃即释放）。
            string key = normalizedUser + "|" + normalizedApp + "|" + NormalizeFileKey(item.FilePath);
            Exception lastError = null;
            for (int attempt = 0; attempt <= 1; attempt++)
            {
                if (Volatile.Read(ref _stopping) != 0)
                {
                    return Failure(OfficeErrorCode.OFFICE_BUSY, "worker 进程池正在关闭，作业未执行。");
                }
                if (cancellationToken.IsCancellationRequested)
                {
                    return Failure(
                        OfficeErrorCode.OFFICE_BUSY,
                        "作业已被调度器取消（超时），未执行；工具：" + item.ToolName);
                }

                WorkerProcess worker = null;
                WorkerProcess reusable;
                if (_workers.TryGetValue(key, out reusable) && reusable != null)
                {
                    if (reusable.IsDead || reusable.IsHeartbeatStale)
                    {
                        // 已死或心跳失联：丢弃后重建。
                        RemoveAndStop(reusable);
                    }
                    else
                    {
                        worker = reusable;
                    }
                }

                bool createdHere = false;
                if (worker == null)
                {
                    EvictForCapacity(key);
                    worker = new WorkerProcess(
                        key,
                        normalizedUser,
                        normalizedApp,
                        _pipePrefix,
                        _exePath,
                        _startupTimeoutSec,
                        _jobTimeoutSec,
                        _memoryLimitMb,
                        _heartbeatTimeoutSec);
                    worker.SetRestartCount(attempt);
                    _workers[key] = worker;
                    createdHere = true;
                }

                try
                {
                    if (createdHere)
                    {
                        worker.Start();
                        await worker.EnsureStartedAsync(cancellationToken).ConfigureAwait(false);
                    }
                    if (onStarted != null)
                    {
                        try
                        {
                            onStarted(worker.Key, worker.ProcessId);
                        }
                        catch (Exception callbackError)
                        {
                            Console.Error.WriteLine("[worker-process] 作业启动回调失败：" + callbackError.Message);
                        }
                    }

                    ParallelJobOutcome outcome = await worker.EnqueueAsync(item, cancellationToken).ConfigureAwait(false);
                    bool startupFailed = outcome != null && outcome.ApplicationStartupFailed;
                    if (startupFailed && attempt == 0)
                    {
                        // Office 实例创建失败：丢弃该 worker，换新进程重试一次。
                        Console.Error.WriteLine(
                            "[worker-process] Office 实例创建/首次调用失败，为本次作业启动新 worker 重试：" +
                            key + "；" + (outcome.Result == null ? string.Empty : outcome.Result.UserMessage));
                        RemoveAndStop(worker);
                        continue;
                    }
                    if (outcome == null)
                    {
                        return Failure(
                            OfficeErrorCode.INTERNAL_ERROR,
                            "worker 没有返回作业结果（工具 " + item.ToolName + "）。");
                    }
                    // 成功（或业务失败）：worker 与已打开文档保留，供同文件后续作业复用。
                    return outcome;
                }
                catch (Exception ex)
                {
                    lastError = ex;
                    // 启动/通信异常：该 worker 不可信，回收后按需重试。
                    RemoveAndStop(worker);
                    if (attempt >= 1)
                    {
                        return Failure(
                            OfficeErrorCode.INTERNAL_ERROR,
                            "worker 启动失败（已重试 1 次；工具 " + item.ToolName + "）：" + ex.Message);
                    }
                    Console.Error.WriteLine(
                        "[worker-process] worker 启动失败，为本次作业启动新 worker 重试：" +
                        key + "；" + ex.Message);
                }
            }

            return Failure(
                OfficeErrorCode.INTERNAL_ERROR,
                "worker 执行失败（工具 " + item.ToolName + "）：" +
                (lastError == null ? "未知原因" : lastError.Message));
        }

        /// <summary>文件键：全路径大写，避免大小写差异导致同文件分裂成多个 worker。</summary>
        private static string NormalizeFileKey(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath))
            {
                return string.Empty;
            }
            try
            {
                return Path.GetFullPath(filePath.Trim()).ToUpperInvariant();
            }
            catch
            {
                return filePath.Trim().ToUpperInvariant();
            }
        }

        /// <summary>
        /// 新建 worker 前的容量控制：在册 worker 达到 worker.maxWarmWorkers 时，
        /// 回收最久未使用的空闲 worker（正在跑作业的绝不动）。
        /// </summary>
        private void EvictForCapacity(string incomingKey)
        {
            int maxWarm = AppConfig.Current.WorkerMaxWarmWorkers;
            if (maxWarm <= 0)
            {
                return;
            }
            lock (_sync)
            {
                bool alreadyRegistered;
                if (_workers.ContainsKey(incomingKey))
                {
                    alreadyRegistered = true;
                }
                else
                {
                    alreadyRegistered = false;
                }
                // 本次新建会多一个条目，预留 1 个名额。
                int allowed = maxWarm - (alreadyRegistered ? 0 : 1);
                if (allowed < 0)
                {
                    allowed = 0;
                }
                while (_workers.Count > allowed)
                {
                    WorkerProcess idle = FindIdleWorker();
                    if (idle == null)
                    {
                        // 没有可回收的空闲 worker：放行，避免阻塞业务。
                        break;
                    }
                    Console.Error.WriteLine("[worker-process] 在册 worker 超过 maxWarmWorkers=" +
                                            maxWarm + "，回收空闲 worker：" + idle.Key);
                    RemoveAndStop(idle);
                }
            }
        }

        /// <summary>异步收口单个作业 worker；失败只写 stderr，不影响已返回的作业结果。</summary>
        private static void StopWorker(WorkerProcess worker)
        {
            if (worker == null)
            {
                return;
            }
            Task.Run(delegate
            {
                try
                {
                    worker.Shutdown();
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("[worker-process] 收口作业 worker 失败：" + worker.Key + "；" + ex.Message);
                }
            });
        }

        private void CountRestart(string key)
        {
            _restartCounts.AddOrUpdate(
                key,
                1,
                delegate(string ignored, int current) { return current + 1; });
        }

        private int GetRestartCount(string key)
        {
            int count;
            return _restartCounts.TryGetValue(key, out count) ? count : 0;
        }

        /// <summary>替换死掉或心跳超时的 worker；收口放到后台，避免阻塞请求线程。</summary>
        private void StopReplacedWorker(WorkerProcess worker)
        {
            if (worker == null)
            {
                return;
            }
            Task.Run(delegate
            {
                try
                {
                    worker.Shutdown();
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("[worker-process] 收口被替换 worker 失败：" + worker.Key + "；" + ex.Message);
                }
            });
        }

        private WorkerProcess FindIdleWorker()
        {
            WorkerProcess oldest = null;
            DateTime oldestTime = DateTime.MaxValue;
            foreach (KeyValuePair<string, WorkerProcess> pair in _workers)
            {
                WorkerProcess candidate = pair.Value;
                if (candidate == null || !candidate.IsIdle)
                {
                    continue;
                }
                if (candidate.LastUsedUtc < oldestTime)
                {
                    oldestTime = candidate.LastUsedUtc;
                    oldest = candidate;
                }
            }
            return oldest;
        }

        private void RemoveAndStop(WorkerProcess worker)
        {
            if (worker == null)
            {
                return;
            }
            WorkerProcess removed;
            _workers.TryRemove(worker.Key, out removed);
            if (worker.IsDead || worker.IsHeartbeatStale)
            {
                CountRestart(worker.Key);
            }
            Interlocked.Increment(ref _evicted);
            Task.Run(delegate
            {
                try
                {
                    worker.Shutdown();
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("[worker-process] 回收失败：" + worker.Key + "；" + ex.Message);
                }
            });
        }

        private void EvictIdleWorkers(object state)
        {
            if (Volatile.Read(ref _stopping) != 0)
            {
                return;
            }

            DateTime cutoff = DateTime.UtcNow.AddSeconds(-_idleTimeoutSec);
            List<WorkerProcess> toEvict = new List<WorkerProcess>();
            lock (_sync)
            {
                foreach (KeyValuePair<string, WorkerProcess> pair in _workers)
                {
                    WorkerProcess worker = pair.Value;
                    if (worker != null
                        && ((worker.IsIdle && worker.LastUsedUtc < cutoff) || worker.IsHeartbeatStale))
                    {
                        toEvict.Add(worker);
                    }
                }
                foreach (WorkerProcess worker in toEvict)
                {
                    RemoveAndStop(worker);
                }
            }
        }

        public JArray DescribeWorkers()
        {
            JArray result = new JArray();
            foreach (KeyValuePair<string, WorkerProcess> pair in _workers)
            {
                WorkerProcess worker = pair.Value;
                if (worker != null)
                {
                    result.Add(worker.Describe());
                }
            }
            return result;
        }

        public void Shutdown()
        {
            if (Interlocked.Exchange(ref _stopping, 1) != 0)
            {
                return;
            }
            _idleTimer.Dispose();
            List<WorkerProcess> workers = new List<WorkerProcess>(_workers.Values);
            _workers.Clear();
            foreach (WorkerProcess worker in workers)
            {
                try
                {
                    worker.Shutdown();
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("[worker-process] 退出回收失败：" + worker.Key + "；" + ex.Message);
                }
            }
        }

        public void Dispose()
        {
            Shutdown();
        }

        private static ParallelJobOutcome Failure(OfficeErrorCode code, string message)
        {
            ParallelJobOutcome outcome = new ParallelJobOutcome();
            outcome.Result = OperationResult.Failed(code, message);
            return outcome;
        }
    }

    /// <summary>一个独立 worker 进程及其命名管道连接。</summary>
    internal sealed class WorkerProcess
    {
        private readonly string _key;
        private readonly string _userId;
        private readonly string _appType;
        private readonly string _pipeName;
        private readonly string _exePath;
        private readonly int _startupTimeoutSec;
        private readonly int _jobTimeoutSec;
        private readonly int _memoryLimitMb;
        private readonly int _heartbeatTimeoutSec;
        private readonly SemaphoreSlim _jobLock;
        private readonly TaskCompletionSource<bool> _ready;
        private readonly object _sync;
        private Task _startTask;
        private Task _readerTask;
        private Process _process;
        private JobObject _job;
        private NamedPipeServerStream _pipe;
        private StreamReader _reader;
        private StreamWriter _writer;
        private TaskCompletionSource<WorkerJobResponse> _pending;
        private int _officePid;
        private int _officeOwnedFlag; // 1 = 本 worker 自建该 Office 实例；0 = 附着共享实例
        private string _workerTemp;
        private int _state; // 0=stopped,1=starting,2=idle,3=busy,4=dead
        private int _stopping;
        private string _currentTool;
        private DateTime _lastUsedUtc;
        private long _completed;
        private long _failed;
        private int _restarts;
        private int _queueDepth;
        private long _lastHeartbeatTicks;
        public WorkerProcess(
            string key,
            string userId,
            string appType,
            string pipePrefix,
            string exePath,
            int startupTimeoutSec,
            int jobTimeoutSec,
            int memoryLimitMb,
            int heartbeatTimeoutSec)
        {
            _key = key;
            _userId = userId;
            _appType = appType;
            _pipeName = pipePrefix + "." + Guid.NewGuid().ToString("N");
            _exePath = exePath;
            _startupTimeoutSec = startupTimeoutSec;
            _jobTimeoutSec = jobTimeoutSec;
            _memoryLimitMb = memoryLimitMb;
            _heartbeatTimeoutSec = heartbeatTimeoutSec;
            _jobLock = new SemaphoreSlim(1, 1);
            _ready = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            _sync = new object();
            _lastUsedUtc = DateTime.UtcNow;
            _lastHeartbeatTicks = DateTime.UtcNow.Ticks;
            _state = 0;
        }

        public string Key
        {
            get { return _key; }
        }

        public string UserId
        {
            get { return _userId; }
        }

        public string AppType
        {
            get { return _appType; }
        }

        /// <summary>worker 进程 PID；作业活动表/office_list_documents 使用。</summary>
        public int ProcessId
        {
            get
            {
                try
                {
                    return _process == null ? 0 : _process.Id;
                }
                catch
                {
                    return 0;
                }
            }
        }

        /// <summary>本 worker 使用的 Office 进程 PID（含附着共享实例）；0 表示未取得。</summary>
        public int OfficePid
        {
            get { return Volatile.Read(ref _officePid); }
        }

        /// <summary>该 Office 实例是否由本 worker 自建；false 表示附着（共享）实例。</summary>
        public bool OfficeOwned
        {
            get { return Volatile.Read(ref _officeOwnedFlag) != 0; }
        }

        public DateTime LastUsedUtc
        {
            get { return _lastUsedUtc; }
        }

        public DateTime LastHeartbeatUtc
        {
            get { return new DateTime(Interlocked.Read(ref _lastHeartbeatTicks), DateTimeKind.Utc); }
        }

        public int HeartbeatAgeSec
        {
            get
            {
                TimeSpan age = DateTime.UtcNow - LastHeartbeatUtc;
                return age.TotalSeconds <= 0 ? 0 : (int)age.TotalSeconds;
            }
        }

        public bool IsHeartbeatStale
        {
            get { return _heartbeatTimeoutSec > 0 && HeartbeatAgeSec > _heartbeatTimeoutSec; }
        }

        public void SetRestartCount(int value)
        {
            Volatile.Write(ref _restarts, Math.Max(0, value));
        }

        public bool IsIdle
        {
            get { return Volatile.Read(ref _state) == 2; }
        }

        public bool IsDead
        {
            get { return Volatile.Read(ref _state) == 4; }
        }

        public string State
        {
            get
            {
                switch (Volatile.Read(ref _state))
                {
                    case 0: return "stopped";
                    case 1: return "starting";
                    case 2: return "idle";
                    case 3: return "busy";
                    default: return "dead";
                }
            }
        }

        public void Start()
        {
            lock (_sync)
            {
                if (_startTask == null)
                {
                    _startTask = StartCoreAsync();
                }
            }
        }

        public async Task EnsureStartedAsync(CancellationToken cancellationToken)
        {
            Start();
            Task startTask;
            lock (_sync)
            {
                startTask = _startTask;
            }
            if (startTask == null)
            {
                throw new InvalidOperationException("worker 启动任务为空。");
            }
            if (cancellationToken.CanBeCanceled)
            {
                // 调度器预算耗尽时连启动阶段也要中止，避免 worker 在超时后继续拉起 Office。
                Task cancelled = Task.Delay(Timeout.Infinite, cancellationToken);
                Task completed = await Task.WhenAny(startTask, cancelled).ConfigureAwait(false);
                if (completed != startTask)
                {
                    Kill();
                    throw new OperationCanceledException(cancellationToken);
                }
            }
            await startTask.ConfigureAwait(false);
            if (!_ready.Task.IsCompleted || !_ready.Task.Result)
            {
                throw new InvalidOperationException("worker 未就绪。");
            }
        }

        private async Task StartCoreAsync()
        {
            Volatile.Write(ref _state, 1);
            try
            {
                _pipe = new NamedPipeServerStream(
                    _pipeName,
                    PipeDirection.InOut,
                    1,
                    PipeTransmissionMode.Byte,
                    PipeOptions.Asynchronous,
                    0,
                    0,
                    WorkerPipeSecurity.Create());
                Task connectionTask = _pipe.WaitForConnectionAsync();

                string workerTemp = Path.Combine(
                    Path.GetTempPath(),
                    "AutoOfficeMCP",
                    "workers",
                    Math.Abs(_key.GetHashCode()).ToString(CultureInfo.InvariantCulture) + "-" +
                    Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(workerTemp);
                _workerTemp = workerTemp;

                WorkerSettings settings = new WorkerSettings();
                settings.Role = "worker";
                settings.PipeName = _pipeName;
                settings.UserId = _userId;
                settings.AppType = _appType;
                WorkerBootstrap.WriteToDirectory(workerTemp, settings);

                ProcessStartInfo info = new ProcessStartInfo();
                info.FileName = _exePath;
                // 子进程从当前目录读取 worker.settings.json；不传递任何环境变量或命令行参数。
                info.WorkingDirectory = workerTemp;
                info.UseShellExecute = false;
                info.CreateNoWindow = true;
                info.RedirectStandardOutput = true;
                info.RedirectStandardError = true;

                _process = new Process();
                _process.StartInfo = info;
                _process.EnableRaisingEvents = true;
                _process.OutputDataReceived += delegate(object sender, DataReceivedEventArgs args)
                {
                    if (!string.IsNullOrWhiteSpace(args.Data))
                    {
                        Console.Error.WriteLine("[worker:" + _key + ":out] " + args.Data);
                    }
                };
                _process.ErrorDataReceived += delegate(object sender, DataReceivedEventArgs args)
                {
                    if (!string.IsNullOrWhiteSpace(args.Data))
                    {
                        Console.Error.WriteLine("[worker:" + _key + "] " + args.Data);
                    }
                };
                _process.Exited += delegate
                {
                    Volatile.Write(ref _state, 4);
                    _ready.TrySetResult(false);
                    // worker 退出时管道中可能仍有已写入但尚未被读循环消费的 result；
                    // 先等读循环排空，只有迟迟没有结果时才按“进程已退出”判定失败。
                    TaskCompletionSource<WorkerJobResponse> pending = _pending;
                    if (pending != null)
                    {
                        string exitMessage = DescribeFailure(
                            "worker 进程已退出（退出码 " +
                            SafeExitCode().ToString(CultureInfo.InvariantCulture) + "）");
                        Task.Run(delegate
                        {
                            Thread.Sleep(1000);
                            pending.TrySetResult(FailureResponse(exitMessage));
                        });
                    }
                    KillOfficeProcess();
                    // worker 被外部强杀时不会走 Shutdown；异步清理 per-worker 临时目录。
                    Task.Run(delegate
                    {
                        try
                        {
                            System.Threading.Thread.Sleep(2000);
                            CleanupTempDirectory();
                        }
                        catch (Exception ex)
                        {
                            Console.Error.WriteLine("[worker-process] 退出后清理临时目录失败：" + _key +
                                                    "；" + ex.Message);
                        }
                    });
                };
                if (!_process.Start())
                {
                    throw new InvalidOperationException("无法启动 worker 进程：" + _exePath);
                }
                _process.BeginOutputReadLine();
                _process.BeginErrorReadLine();

                _job = new JobObject(_memoryLimitMb);
                _job.Assign(_process);

                Task connected = await Task.WhenAny(
                    connectionTask,
                    Task.Delay(TimeSpan.FromSeconds(_startupTimeoutSec))).ConfigureAwait(false);
                if (connected != connectionTask)
                {
                    throw new TimeoutException("worker 命名管道连接超时（" + _startupTimeoutSec + " 秒）。");
                }

                _reader = new StreamReader(_pipe, new UTF8Encoding(false), false, 4096, true);
                _writer = new StreamWriter(_pipe, new UTF8Encoding(false), 4096, true);
                _writer.AutoFlush = true;
                _writer.NewLine = "\n";
                _readerTask = Task.Run((Func<Task>)ReadLoopAsync);

                Task<bool> readyTask = _ready.Task;
                Task readyTimeout = await Task.WhenAny(
                    readyTask,
                    Task.Delay(TimeSpan.FromSeconds(_startupTimeoutSec))).ConfigureAwait(false);
                if (readyTimeout != readyTask || !readyTask.Result)
                {
                    throw new TimeoutException("worker ready 握手超时（" + _startupTimeoutSec + " 秒）。");
                }
                Interlocked.Exchange(ref _lastHeartbeatTicks, DateTime.UtcNow.Ticks);
                Volatile.Write(ref _state, 2);
            }
            catch (Exception)
            {
                Volatile.Write(ref _state, 4);
                Kill();
                throw;
            }
        }

        public async Task<ParallelJobOutcome> EnqueueAsync(
            OfficeWorkItem item,
            CancellationToken cancellationToken)
        {
            await EnsureStartedAsync(cancellationToken).ConfigureAwait(false);
            int timeoutSec = item.TimeoutSec > 0 ? item.TimeoutSec : _jobTimeoutSec;
            bool acquired;
            try
            {
                acquired = await _jobLock.WaitAsync(
                    TimeSpan.FromSeconds(timeoutSec),
                    cancellationToken).ConfigureAwait(false);
            }
            catch (OperationCanceledException)
            {
                Interlocked.Increment(ref _failed);
                return Failure(
                    OfficeErrorCode.OFFICE_BUSY,
                    "作业已被调度器取消（超时），工具：" + item.ToolName);
            }
            if (!acquired)
            {
                return Failure(
                    OfficeErrorCode.OFFICE_BUSY,
                    "worker 任务队列等待超时（工具 " + item.ToolName + "）。");
            }

            try
            {
                if (IsDead)
                {
                    return Failure(
                        OfficeErrorCode.OFFICE_BUSY,
                        DescribeFailure("worker 进程已退出，作业未执行（工具 " + item.ToolName + "）"));
                }
                if (IsHeartbeatStale)
                {
                    return Failure(
                        OfficeErrorCode.OFFICE_BUSY,
                        "worker 心跳超时（" + HeartbeatAgeSec + " 秒 > " + _heartbeatTimeoutSec +
                        " 秒），工具「" + item.ToolName + "」未执行；下一次请求会重建 worker。");
                }

                WorkerJobRequest request = new WorkerJobRequest();
                request.Type = "job";
                request.JobId = Guid.NewGuid().ToString("N");
                request.UserId = _userId;
                request.App = _appType;
                request.Tool = item.ToolName;
                request.File = item.FilePath;
                request.Arguments = item.Args == null ? new JObject() : (JObject)item.Args.DeepClone();
                request.SavePolicy = string.IsNullOrWhiteSpace(item.SavePolicy) ? "none" : item.SavePolicy;
                request.ReadOnly = item.ReadOnly;
                request.OpenMode = string.IsNullOrWhiteSpace(item.OpenMode)
                    ? ParallelToolCatalog.OpenModeOpen
                    : item.OpenMode;
                request.Commands = item.Commands;
                request.TimeoutSec = timeoutSec;
                request.AffinityKey = item.AffinityKey ?? string.Empty;
                request.Priority = item.Priority;
                request.IdempotencyKey = item.IdempotencyKey ?? string.Empty;

                TaskCompletionSource<WorkerJobResponse> responseSource =
                    new TaskCompletionSource<WorkerJobResponse>(TaskCreationOptions.RunContinuationsAsynchronously);
                _pending = responseSource;
                _currentTool = item.ToolName;
                _lastUsedUtc = DateTime.UtcNow;
                Volatile.Write(ref _state, 3);
                Interlocked.Increment(ref _queueDepth);

                string line = WorkerProtocol.Serialize(request);
                await _writer.WriteLineAsync(line).ConfigureAwait(false);
                await _writer.FlushAsync().ConfigureAwait(false);
                Interlocked.Decrement(ref _queueDepth);

                Task<WorkerJobResponse> responseTask = responseSource.Task;
                Task timeoutTask = Task.Delay(TimeSpan.FromSeconds(timeoutSec));
                Task cancelledTask = cancellationToken.CanBeCanceled
                    ? Task.Delay(Timeout.Infinite, cancellationToken)
                    : null;
                Task completed = cancelledTask == null
                    ? await Task.WhenAny(responseTask, timeoutTask).ConfigureAwait(false)
                    : await Task.WhenAny(responseTask, timeoutTask, cancelledTask).ConfigureAwait(false);
                if (completed != responseTask)
                {
                    Kill();
                    Interlocked.Increment(ref _failed);
                    if (cancelledTask != null && completed == cancelledTask)
                    {
                        return Failure(
                            OfficeErrorCode.OFFICE_BUSY,
                            "作业已被调度器取消（超时），已终止 worker 进程树；工具：" + item.ToolName);
                    }
                    return Failure(
                        OfficeErrorCode.INTERNAL_ERROR,
                        "worker 作业超时（" + timeoutSec + " 秒），已终止进程树；工具：" + item.ToolName);
                }

                WorkerJobResponse response = await responseTask.ConfigureAwait(false);
                if (response == null)
                {
                    Interlocked.Increment(ref _failed);
                    return Failure(
                        OfficeErrorCode.INTERNAL_ERROR,
                        "worker 返回空结果（工具 " + item.ToolName + "）。");
                }
                if (response.Success)
                {
                    Interlocked.Increment(ref _completed);
                }
                else
                {
                    Interlocked.Increment(ref _failed);
                }
                return BuildOutcome(response);
            }
            catch (Exception ex)
            {
                Interlocked.Increment(ref _failed);
                return Failure(
                    OfficeErrorCode.INTERNAL_ERROR,
                    DescribeFailure("worker 通信失败（工具 " + item.ToolName + "）：" + ex.Message));
            }
            finally
            {
                _pending = null;
                _currentTool = string.Empty;
                if (!IsDead)
                {
                    Volatile.Write(ref _state, 2);
                }
                _lastUsedUtc = DateTime.UtcNow;
                _jobLock.Release();
            }
        }

        private async Task ReadLoopAsync()
        {
            try
            {
                while (true)
                {
                    string line = await _reader.ReadLineAsync().ConfigureAwait(false);
                    if (line == null)
                    {
                        break;
                    }
                    string type = WorkerProtocol.GetMessageType(line);
                    if (string.Equals(type, "ready", StringComparison.OrdinalIgnoreCase))
                    {
                        WorkerControlMessage control = WorkerProtocol.DeserializeControl(line);
                        if (control != null)
                        {
                            _officePid = control.OfficePid;
                        }
                        _ready.TrySetResult(true);
                        continue;
                    }
                    if (string.Equals(type, "result", StringComparison.OrdinalIgnoreCase))
                    {
                        WorkerJobResponse response = WorkerProtocol.DeserializeResponse(line);
                        // 记录本 worker 使用的 Office PID 与归属：附着实例也要记录，
                        // 供池判断该 PID 是否仍被其他 worker 共享（PowerPoint 单实例）。
                        if (response != null && response.OfficePid > 0)
                        {
                            Volatile.Write(ref _officePid, response.OfficePid);
                            Volatile.Write(ref _officeOwnedFlag, response.ApplicationOwned ? 1 : 0);
                        }
                        TaskCompletionSource<WorkerJobResponse> pending = _pending;
                        if (pending != null)
                        {
                            pending.TrySetResult(response);
                        }
                        continue;
                    }
                    if (string.Equals(type, "application", StringComparison.OrdinalIgnoreCase))
                    {
                        // Office PID 提前上报：作业超时/worker 被强杀时仍可清理残留进程。
                        // 附着实例同样记录（owned=0），但杀进程的决策由池按"是否仍被他人共享"判断。
                        WorkerControlMessage control = WorkerProtocol.DeserializeControl(line);
                        if (control != null && control.OfficePid > 0)
                        {
                            Volatile.Write(ref _officePid, control.OfficePid);
                            Volatile.Write(ref _officeOwnedFlag, control.ApplicationOwned ? 1 : 0);
                        }
                        continue;
                    }
                    if (string.Equals(type, "heartbeat", StringComparison.OrdinalIgnoreCase))
                    {
                        // 心跳只刷新存活时间，不刷新 LastUsedUtc；否则空闲回收永远无法触发。
                        Interlocked.Exchange(ref _lastHeartbeatTicks, DateTime.UtcNow.Ticks);
                        continue;
                    }
                    if (string.Equals(type, "error", StringComparison.OrdinalIgnoreCase))
                    {
                        WorkerControlMessage control = WorkerProtocol.DeserializeControl(line);
                        TaskCompletionSource<WorkerJobResponse> pending = _pending;
                        if (pending != null)
                        {
                            pending.TrySetResult(FailureResponse(DescribeFailure(
                                control == null ? "worker 错误。" : control.Message)));
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                if (!IsDead)
                {
                    Console.Error.WriteLine("[worker-process] 读管道失败：" + _key + "；" + ex.Message);
                }
            }
            finally
            {
                Volatile.Write(ref _state, 4);
                _ready.TrySetResult(false);
                TaskCompletionSource<WorkerJobResponse> pending = _pending;
                if (pending != null)
                {
                    pending.TrySetResult(FailureResponse(DescribeFailure("worker 管道已关闭")));
                }
            }
        }

        /// <summary>
        /// 在失败消息后补当前工具；调用方据此区分“worker 被关闭”
        /// 与“工具本身失败”，而不是只看到一句无上下文的“进程已退出”。
        /// </summary>
        private string DescribeFailure(string message)
        {
            StringBuilder builder = new StringBuilder();
            if (!string.IsNullOrWhiteSpace(message))
            {
                builder.Append(message.Trim().TrimEnd('。'));
                builder.Append('。');
            }
            string tool = _currentTool;
            if (!string.IsNullOrWhiteSpace(tool) &&
                (message == null || message.IndexOf(tool, StringComparison.Ordinal) < 0))
            {
                builder.Append("当前工具：").Append(tool).Append('。');
            }
            return builder.ToString();
        }

        private int SafeExitCode()
        {
            try
            {
                return _process == null ? -1 : _process.ExitCode;
            }
            catch (Exception)
            {
                return -1;
            }
        }

        public JObject Describe()
        {
            JObject item = new JObject();
            item["key"] = _key;
            item["userId"] = _userId;
            item["appType"] = _appType;
            item["pid"] = _process == null ? 0 : SafePid();
            item["officePid"] = Volatile.Read(ref _officePid);
            item["state"] = State;
            item["currentTool"] = _currentTool ?? string.Empty;
            item["queueDepth"] = Volatile.Read(ref _queueDepth);
            item["completed"] = Interlocked.Read(ref _completed);
            item["failed"] = Interlocked.Read(ref _failed);
            item["restarts"] = Volatile.Read(ref _restarts);
            item["lastUsedUtc"] = _lastUsedUtc.ToString("o");
            item["lastHeartbeatUtc"] = LastHeartbeatUtc.ToString("o");
            item["heartbeatAgeSec"] = HeartbeatAgeSec;
            item["heartbeatTimeoutSec"] = _heartbeatTimeoutSec;
            item["heartbeatStale"] = IsHeartbeatStale;
            item["pipe"] = _pipeName;
            return item;
        }

        private int SafePid()
        {
            try
            {
                return _process.Id;
            }
            catch
            {
                return 0;
            }
        }

        public void Shutdown()
        {
            if (Interlocked.Exchange(ref _stopping, 1) != 0)
            {
                return;
            }
            try
            {
                if (_writer != null && !IsDead)
                {
                    WorkerControlMessage shutdown = new WorkerControlMessage();
                    shutdown.Type = "shutdown";
                    _writer.WriteLine(WorkerProtocol.Serialize(shutdown));
                    _writer.Flush();
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[worker-process] 发送 shutdown 失败：" + _key + "；" + ex.Message);
            }

            if (_process != null)
            {
                try
                {
                    if (!_process.WaitForExit(Math.Min(10000, Math.Max(2000, _startupTimeoutSec * 1000))))
                    {
                        Kill();
                    }
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("[worker-process] 等待 worker 退出失败：" + _key + "；" + ex.Message);
                }
            }
            KillOfficeProcess();
            DisposeResources();
        }

        public void Kill()
        {
            try
            {
                if (_job != null)
                {
                    _job.Terminate(1);
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[worker-process] TerminateJobObject 失败：" + _key + "；" + ex.Message);
            }
            try
            {
                if (_process != null && !_process.HasExited)
                {
                    _process.Kill();
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[worker-process] Kill worker 失败：" + _key + "；" + ex.Message);
            }
            Volatile.Write(ref _state, 4);
            KillOfficeProcess();
            DisposeResources();
        }

        private void KillOfficeProcess()
        {
            // 2026-12-02 裁定：不主动结束 Office 进程。
            // worker 退出时已释放全部 COM 引用，Office 由其自身生命周期管理；
            // 主动杀进程存在误杀风险——"新增 PID"快照法无法区分 worker 自建实例与
            // 用户此刻刚启动的 PowerPoint，也会打断被多个 worker 共享的单实例。
            // 这里只清理本 worker 的 PID 记录。
            Volatile.Write(ref _officePid, 0);
            Volatile.Write(ref _officeOwnedFlag, 0);
        }

        private void DisposeResources()
        {
            try
            {
                if (_readerTask != null)
                {
                    _readerTask.Wait(1000);
                    _readerTask = null;
                }
            }
            catch (Exception)
            {
            }
            try
            {
                if (_reader != null) { _reader.Dispose(); _reader = null; }
            }
            catch { }
            try
            {
                if (_writer != null) { _writer.Dispose(); _writer = null; }
            }
            catch { }
            try
            {
                if (_pipe != null) { _pipe.Dispose(); _pipe = null; }
            }
            catch { }
            try
            {
                if (_job != null) { _job.Dispose(); _job = null; }
            }
            catch { }
            try
            {
                if (_process != null) { _process.Dispose(); _process = null; }
            }
            catch { }
            CleanupTempDirectory();
            // _jobLock 由 EnqueueAsync 的 finally 释放；这里不 Dispose，避免超时 Kill 后 Release 抛 ObjectDisposedException。
        }

        internal void CleanupTempDirectory()
        {
            string temp = _workerTemp;
            if (string.IsNullOrWhiteSpace(temp))
            {
                return;
            }
            try
            {
                if (Directory.Exists(temp))
                {
                    Directory.Delete(temp, true);
                }
                _workerTemp = null;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[worker-process] 清理临时目录失败：" + temp + "；" + ex.Message);
            }
        }

        private static WorkerJobResponse FailureResponse(string message)
        {
            WorkerJobResponse response = new WorkerJobResponse();
            response.Success = false;
            response.ErrorCode = "INTERNAL_ERROR";
            response.Message = message ?? "worker 失败。";
            response.Recoverable = false;
            return response;
        }

        private static ParallelJobOutcome Failure(OfficeErrorCode code, string message)
        {
            ParallelJobOutcome outcome = new ParallelJobOutcome();
            outcome.Result = OperationResult.Failed(code, message);
            return outcome;
        }

        private static ParallelJobOutcome BuildOutcome(WorkerJobResponse response)
        {
            Observation observation = RebuildObservation(response.Observation);
            OperationResult result;
            if (response.Success)
            {
                result = OperationResult.Succeed(
                    response.Message,
                    response.Data,
                    observation,
                    response.RollbackNote);
            }
            else
            {
                result = OperationResult.Failed(
                    string.IsNullOrWhiteSpace(response.ErrorCode) ? "INTERNAL_ERROR" : response.ErrorCode,
                    response.Message,
                    response.Recoverable,
                    response.RollbackNote);
                result.Data = response.Data;
                result.Observation = observation;
            }
            result.Diagnostic = response.Diagnostic ?? string.Empty;

            ParallelJobOutcome outcome = new ParallelJobOutcome();
            outcome.Result = result;
            outcome.Saved = response.Saved;
            outcome.OpenedReadOnly = response.OpenedReadOnly;
            outcome.ApplicationOwned = response.ApplicationOwned;
            outcome.ApplicationStartupFailed = response.ApplicationStartupFailed;
            outcome.OfficeProcessId = response.OfficePid;
            outcome.SaveSkippedReason = response.SaveSkippedReason;
            outcome.SaveVerified = response.SaveVerified;
            outcome.SaveVerificationNote = response.SaveVerificationNote ?? string.Empty;
            outcome.SaveChangedOnDisk = response.SaveChangedOnDisk;
            outcome.SaveBeforeHash = response.SaveBeforeHash ?? string.Empty;
            outcome.SaveAfterHash = response.SaveAfterHash ?? string.Empty;
            outcome.SaveBeforeLength = response.SaveBeforeLength;
            outcome.SaveAfterLength = response.SaveAfterLength;
            outcome.SaveBeforeLastWriteUtc = response.SaveBeforeLastWriteUtc ?? string.Empty;
            outcome.SaveAfterLastWriteUtc = response.SaveAfterLastWriteUtc ?? string.Empty;
            return outcome;
        }

        private static Observation RebuildObservation(JObject json)
        {
            if (json == null)
            {
                return null;
            }
            Observation observation = new Observation();
            observation.Kind = json.Value<string>("kind") ?? string.Empty;
            observation.Summary = json.Value<string>("summary") ?? string.Empty;
            observation.Changed = json.Value<bool?>("changed") ?? false;
            JArray targetRefs = json["targetRefs"] as JArray;
            if (targetRefs != null)
            {
                foreach (JToken token in targetRefs)
                {
                    if (token != null && token.Type == JTokenType.String)
                    {
                        observation.AddTargetRef(token.Value<string>());
                    }
                }
            }
            return observation;
        }
    }
}
