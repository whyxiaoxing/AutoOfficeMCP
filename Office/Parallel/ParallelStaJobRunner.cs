using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;
using Newtonsoft.Json.Linq;
using Office.Contracts;
using Excel = Microsoft.Office.Interop.Excel;
using Word = Microsoft.Office.Interop.Word;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace Office.Parallel
{
    /// <summary>一次池内作业的完整结果（工具结果 + 打开/保存收尾事实）。</summary>
    public sealed class ParallelJobOutcome
    {
        public OperationResult Result { get; set; }

        public bool OpenedReadOnly { get; set; }

        public bool Saved { get; set; }

        public string SaveSkippedReason { get; set; }

        public bool SaveVerified { get; set; }

        public string SaveVerificationNote { get; set; }

        public bool SaveChangedOnDisk { get; set; }

        /// <summary>本次作业是否新建并拥有 Office Application；false 表示附着用户实例，绝不 Quit。</summary>
        public bool ApplicationOwned { get; set; }

        /// <summary>创建 Application 或首次轻量调用失败（供调度器为本次作业重试一个新 worker）。</summary>
        public bool ApplicationStartupFailed { get; set; }

        /// <summary>本次作业使用的 Office 进程 PID；0 表示未取得。</summary>
        public int OfficeProcessId { get; set; }

        public string SaveBeforeHash { get; set; }

        public string SaveAfterHash { get; set; }

        public long SaveBeforeLength { get; set; }

        public long SaveAfterLength { get; set; }

        public string SaveBeforeLastWriteUtc { get; set; }

        public string SaveAfterLastWriteUtc { get; set; }

        public ParallelJobOutcome()
        {
            SaveSkippedReason = string.Empty;
            SaveVerificationNote = string.Empty;
            SaveBeforeHash = string.Empty;
            SaveAfterHash = string.Empty;
            SaveBeforeLastWriteUtc = string.Empty;
            SaveAfterLastWriteUtc = string.Empty;
        }
    }

    /// <summary>
    /// 池内一次性 STA 线程的执行体：创建专属 Application → 打开文件 → 覆盖 OfficeSession
    /// 的应用实例 → 调用已注册工具 → 按 savePolicy 收尾 → Close/Quit/ReleaseComObject。
    ///
    /// 本类只允许在手动创建的一次性 STA 线程上运行；任何异常都在这里收敛成 OperationResult，
    /// 不允许把 COM 对象带回调度器线程。
    /// </summary>
    public static class ParallelStaJobRunner
    {
        /// <summary>
        /// 进程名 → 当前 PID 快照；由 WorkerHost（主程序集）注入 OfficeProcessUtil 实现。
        /// Office 程序集不能反向引用主程序集，因此通过委托注入，不复制 PID 探测代码。
        /// </summary>
        public static Func<string, int[]> ProcessIdsFinder { get; set; }

        /// <summary>窗口句柄 → PID；由 WorkerHost 注入 OfficeProcessUtil.FromHwnd。</summary>
        public static Func<int, int> HwndProcessResolver { get; set; }

        /// <summary>Application 创建后的附加处理（WorkerHost 注入 OfficeAddinGuard.Disable）。</summary>
        public static Action<object> ApplicationCreated { get; set; }

        /// <summary>取得 Application 的 PID 后通知 worker 看门狗（WorkerHost 注入）。</summary>
        public static Action<int> OfficeProcessStarted { get; set; }

        /// <summary>
        /// 实例归属确定后通知 worker（PID + 是否自建）；WorkerHost 据此把自建 PID 提前上报网关，
        /// 使作业超时/worker 被杀时网关仍能清理 Office 进程。附着用户实例不上报。
        /// </summary>
        public static Action<int, bool> OfficeApplicationOwnership { get; set; }

        /// <summary>作业收尾（Close/Quit）开始前通知 worker 停止 COM 看门狗，避免正常退出被误判。</summary>
        public static Action ApplicationClosing { get; set; }

        public static ParallelJobOutcome Run(OfficeWorkItem item)
        {
            ComHelper.EnsureSta("ParallelStaJobRunner.Run");
            if (item == null)
            {
                return FailureOutcome(
                    OfficeErrorCode.INVALID_PARAMS,
                    "并行作业为空，未执行任何操作。");
            }

            string appType = ParallelToolCatalog.NormalizeApp(item.AppType);
            bool batch = item.Commands != null && item.Commands.Count > 0;
            if (string.Equals(appType, ParallelToolCatalog.Excel, StringComparison.Ordinal))
            {
                return batch ? RunExcelBatch(item) : RunExcel(item);
            }
            if (string.Equals(appType, ParallelToolCatalog.Word, StringComparison.Ordinal))
            {
                return batch ? RunWordBatch(item) : RunWord(item);
            }
            if (string.Equals(appType, ParallelToolCatalog.Ppt, StringComparison.Ordinal))
            {
                return batch ? RunPptBatch(item) : RunPowerPoint(item);
            }
            return FailureOutcome(
                OfficeErrorCode.INVALID_PARAMS,
                "不支持的 appType「" + (item.AppType ?? string.Empty) + "」，只允许 excel、word 或 ppt。");
        }

        // ------------------------------------------------------------------
        // Excel
        // ------------------------------------------------------------------

        private static ParallelJobOutcome RunExcel(OfficeWorkItem item)
        {
            return RunExcelJob(item);
        }

        /// <summary>
        /// office_batch（Excel）：一个 worker 进程只打开一次工作簿，顺序执行全部命令，
        /// 失败即停，按 savePolicy 保存后关闭；Application 仅在自建时 Quit。
        /// </summary>
        public static ParallelJobOutcome RunExcelBatch(OfficeWorkItem item)
        {
            ComHelper.EnsureSta("ParallelStaJobRunner.RunExcelBatch");
            if (item == null)
            {
                return FailureOutcome(OfficeErrorCode.INVALID_PARAMS, "office_batch 作业为空。");
            }
            if (item.Commands == null || item.Commands.Count == 0)
            {
                return FailureOutcome(OfficeErrorCode.INVALID_PARAMS, "office_batch 需要非空 commands 数组。");
            }
            return RunExcelJob(item);
        }

        private static ParallelJobOutcome RunExcelJob(OfficeWorkItem item)
        {
            ParallelJobOutcome outcome = new ParallelJobOutcome();
            Excel.Application application = null;
            try
            {
                // 每文件一个 worker：Application 在进程内复用，首次作业创建后缓存。
                bool owned;
                int cachedPid;
                application = WorkerResourceCache.GetExcel(out owned, out cachedPid);
                if (application == null)
                {
                    if (!TryCreateExcelApplication(outcome, out application))
                    {
                        return outcome;
                    }
                    WorkerResourceCache.SetExcel(application, outcome.ApplicationOwned, outcome.OfficeProcessId);
                }
                else
                {
                    outcome.ApplicationOwned = owned;
                    outcome.OfficeProcessId = cachedPid;
                }
                if (HasBatchCommands(item))
                {
                    return RunExcelBatchOnApplication(item, application, outcome);
                }
                return RunExcelOnApplication(item, application, outcome);
            }
            catch (Exception ex)
            {
                outcome.Result = OfficeErrorMapper.ToOperationResult(
                    ex,
                    OfficeApp.Excel,
                    "创建池内 Excel 实例失败；作业未执行。");
                return outcome;
            }
            // 不再每作业收尾：Application 与已打开文档留在进程缓存中，
            // 由 WorkerHost 退出（空闲超时/关闭/崩溃）时 ReleaseWorkerResources 统一释放。
        }

        /// <summary>
        /// 创建本作业唯一的 Excel Application。失败时在方法内清理已创建的实例，
        /// 避免异常路径丢失 RCW；返回 false 表示本次作业创建/首次调用失败（可重试新 worker）。
        /// </summary>
        private static bool TryCreateExcelApplication(
            ParallelJobOutcome outcome,
            out Excel.Application application)
        {
            application = null;
            int[] beforePids = SnapshotProcessIds("EXCEL");
            Excel.Application created = null;
            try
            {
                created = new Excel.Application();
                created.Visible = Office.Config.AppConfig.Current.ExcelVisible;
                created.DisplayAlerts = false;
                created.ScreenUpdating = false;
                // 看门狗：new Application 后做一次轻量调用确认 COM 服务器可用。
                int workbookCount = created.Workbooks.Count;
                ApplyApplicationOwnership(outcome, beforePids, ResolveHwndProcess(created.Hwnd));
                if (outcome.ApplicationOwned)
                {
                    NotifyApplicationCreated(created);
                }
                application = created;
                return true;
            }
            catch (Exception ex)
            {
                outcome.ApplicationStartupFailed = true;
                outcome.Result = OfficeErrorMapper.ToOperationResult(
                    ex,
                    OfficeApp.Excel,
                    "创建池内 Excel 实例失败；作业未执行。");
                if (created != null)
                {
                    try
                    {
                        ApplyApplicationOwnership(
                            outcome,
                            beforePids,
                            ResolveHwndProcess(created.Hwnd));
                    }
                    catch (Exception pidError)
                    {
                        Console.Error.WriteLine("[parallel] 读取 Excel 实例 PID 失败：" + pidError.Message);
                        ApplyApplicationOwnership(outcome, beforePids, 0);
                    }
                    NotifyApplicationClosing();
                    CloseExcel(created, null, outcome.ApplicationOwned);
                }
                return false;
            }
        }

        /// <summary>
        /// 在外部提供的 Excel Application 上执行一个作业（单工具或 batch）。
        /// 只关闭本次打开的文档；Application 由调用方负责生命周期，因此 ApplicationOwned=false。
        /// </summary>
        public static ParallelJobOutcome RunWithApplication(OfficeWorkItem item, Excel.Application application)
        {
            ComHelper.EnsureSta("ParallelStaJobRunner.RunWithApplication(Excel)");
            ParallelJobOutcome outcome = new ParallelJobOutcome();
            outcome.ApplicationOwned = false;
            if (HasBatchCommands(item))
            {
                return RunExcelBatchOnApplication(item, application, outcome);
            }
            return RunExcelOnApplication(item, application, outcome);
        }

        private static ParallelJobOutcome RunExcelOnApplication(
            OfficeWorkItem item,
            Excel.Application application,
            ParallelJobOutcome outcome)
        {
            Excel.Workbook workbook = null;
            bool readOnlyRequested = IsItemReadOnly(item, ParallelToolCatalog.Excel);
            bool toolManaged = IsToolManaged(item);

            try
            {
                if (!toolManaged)
                {
                    workbook = OpenExcelWorkbookCached(application, item, readOnlyRequested, outcome);
                    if (workbook == null)
                    {
                        outcome.Result = OperationResult.Failed(
                            OfficeErrorCode.INTERNAL_ERROR,
                            "Excel 没有返回已打开的工作簿对象，作业未执行：" + item.FilePath);
                        return outcome;
                    }

                    if (!readOnlyRequested && outcome.OpenedReadOnly)
                    {
                        outcome.Result = OperationResult.Failed(
                            OfficeErrorCode.READ_ONLY,
                            "文件只能以只读方式打开（可能已被其他程序占用或文件带只读标记），写工具未执行：" + item.FilePath);
                        return outcome;
                    }

                    TryActivateWorkbook(workbook);
                }

                OperationResult toolResult;
                using (OfficeSession.UseExcelApplication(application))
                using (OfficeSession.UseExcelWorkbook(workbook))
                using (OfficeSession.UseWorkerJob())
                {
                    toolResult = InvokeTool(item, OfficeApp.Excel);
                }

                if (toolManaged)
                {
                    // toolManaged：worker 不预打开、不代为保存，由工具自行管理文档。
                    outcome.SaveSkippedReason = "tool_managed";
                    outcome.Result = toolResult;
                }
                else
                {
                    outcome.Result = ApplyExcelSavePolicy(item, workbook, toolResult, outcome);
                }
                return outcome;
            }
            catch (Exception ex)
            {
                outcome.Result = OfficeErrorMapper.ToOperationResult(
                    ex,
                    OfficeApp.Excel,
                    "池内一次性 Excel 实例未完成作业；不会自动重放。");
                SaveOnFailureIfRequested(item, workbook, outcome);
                return outcome;
            }
            finally
            {
                // 失败也保存；catch 已保存时本方法幂等跳过。
                // 文档保留在进程缓存中（跟随 worker 生命周期）；只有 toolManaged 自管文档才在此关闭。
                SaveOnFailureIfRequested(item, workbook, outcome);
                if (toolManaged && workbook != null)
                {
                    CloseExcel(null, workbook, false);
                }
            }
        }

        /// <summary>
        /// 打开工作簿并登记进程缓存：命中未失效缓存直接复用，否则关闭旧项后重开。
        /// 缓存命中时的只读状态写入 outcome.OpenedReadOnly。
        /// </summary>
        private static Excel.Workbook OpenExcelWorkbookCached(
            Excel.Application application,
            OfficeWorkItem item,
            bool readOnlyRequested,
            ParallelJobOutcome outcome)
        {
            CachedDocument cached;
            if (WorkerResourceCache.TryGetDocument(
                    ParallelToolCatalog.Excel, item.FilePath, !readOnlyRequested, out cached))
            {
                Excel.Workbook cachedWorkbook = cached.Document as Excel.Workbook;
                if (cachedWorkbook != null)
                {
                    outcome.OpenedReadOnly = cached.ReadOnly;
                    return cachedWorkbook;
                }
            }

            // 失效或只读语义不满足：关闭旧文档后重开。
            CachedDocument stale = WorkerResourceCache.TakeDocument(ParallelToolCatalog.Excel, item.FilePath);
            if (stale != null)
            {
                CloseExcel(null, stale.Document as Excel.Workbook, false);
            }

            Excel.Workbook opened = application.Workbooks.Open(
                Filename: item.FilePath,
                UpdateLinks: 0,
                ReadOnly: readOnlyRequested,
                IgnoreReadOnlyRecommended: true,
                AddToMru: false,
                Notify: false);
            if (opened == null)
            {
                return null;
            }
            bool readOnly = readOnlyRequested || SafeWorkbookReadOnly(opened);
            outcome.OpenedReadOnly = readOnly;
            WorkerResourceCache.PutDocument(
                ParallelToolCatalog.Excel,
                item.FilePath,
                new CachedDocument(ParallelToolCatalog.Excel, item.FilePath, opened, readOnly));
            return opened;
        }

        private static ParallelJobOutcome RunExcelBatchOnApplication(
            OfficeWorkItem item,
            Excel.Application application,
            ParallelJobOutcome outcome)
        {
            Excel.Workbook workbook = null;
            bool readOnlyRequested = IsItemReadOnly(item, ParallelToolCatalog.Excel);
            List<JObject> completed = new List<JObject>();

            try
            {
                workbook = OpenExcelWorkbookCached(application, item, readOnlyRequested, outcome);
                if (workbook == null)
                {
                    outcome.Result = OperationResult.Failed(
                        OfficeErrorCode.INTERNAL_ERROR,
                        "Excel 没有返回已打开的工作簿对象，office_batch 未执行：" + item.FilePath);
                    return outcome;
                }

                if (!readOnlyRequested && outcome.OpenedReadOnly)
                {
                    outcome.Result = OperationResult.Failed(
                        OfficeErrorCode.READ_ONLY,
                        "文件只能以只读方式打开（可能已被其他程序占用或文件带只读标记），office_batch 未执行：" + item.FilePath);
                    return outcome;
                }

                TryActivateWorkbook(workbook);

                OperationResult batchResult;
                using (OfficeSession.UseExcelApplication(application))
                using (OfficeSession.UseExcelWorkbook(workbook))
                using (OfficeSession.UseWorkerJob())
                {
                    batchResult = ExecuteBatchCommands(item, OfficeApp.Excel, completed, null);
                }

                outcome.Result = ApplyExcelSavePolicy(item, workbook, batchResult, outcome);
                return outcome;
            }
            catch (Exception ex)
            {
                outcome.Result = OfficeErrorMapper.ToOperationResult(
                    ex,
                    OfficeApp.Excel,
                    "池内一次性 Excel 实例未完成 office_batch；不会自动重放。");
                SaveOnFailureIfRequested(item, workbook, outcome);
                return outcome;
            }
            finally
            {
                // 工作簿保留在进程缓存中（跟随 worker 生命周期）。
                SaveOnFailureIfRequested(item, workbook, outcome);
            }
        }

        private static OperationResult ApplyExcelSavePolicy(
            OfficeWorkItem item,
            Excel.Workbook workbook,
            OperationResult toolResult,
            ParallelJobOutcome outcome)
        {
            if (toolResult == null)
            {
                return OperationResult.Failed(
                    OfficeErrorCode.INTERNAL_ERROR,
                    "Excel 工具「" + item.ToolName + "」未返回结果。");
            }

            if (!string.Equals(item.SavePolicy, ParallelToolCatalog.SavePolicySave, StringComparison.Ordinal))
            {
                outcome.Saved = false;
                outcome.SaveSkippedReason = "save_policy_none";
                return toolResult;
            }

            if (outcome.OpenedReadOnly)
            {
                outcome.Saved = false;
                outcome.SaveSkippedReason = "opened_read_only";
                return toolResult;
            }

            return SaveExcelAndVerify(item, workbook, toolResult, outcome);
        }

        /// <summary>保存并做文件完整性校验；工具失败时也会落盘（失败也保存）。</summary>
        private static OperationResult SaveExcelAndVerify(
            OfficeWorkItem item,
            Excel.Workbook workbook,
            OperationResult toolResult,
            ParallelJobOutcome outcome)
        {
            try
            {
                FileIntegritySnapshot before = FileIntegrityVerifier.Capture(
                    item.FilePath,
                    Office.Config.AppConfig.Current.WorkerSaveVerifyMaxHashMb);
                workbook.Save();
                outcome.Saved = true;
                outcome.SaveSkippedReason = string.Empty;
                // 刷新缓存磁盘快照，避免下次作业把本次保存误判为外部改动而重开。
                WorkerResourceCache.RefreshDiskStamp(ParallelToolCatalog.Excel, item.FilePath);
                if (!ApplySaveVerification(item.FilePath, before, outcome, out string verificationNote))
                {
                    outcome.SaveSkippedReason = "save_verification_failed";
                    OperationResult verificationFailure = OperationResult.Failed(
                        OfficeErrorCode.INTERNAL_ERROR,
                        "保存后文件校验失败：" + verificationNote,
                        "不会自动重放；请人工确认文件磁盘状态。");
                    AttachToolDataToSaveFailure(verificationFailure, toolResult);
                    return verificationFailure;
                }
                return toolResult;
            }
            catch (Exception ex)
            {
                outcome.Saved = false;
                outcome.SaveSkippedReason = "save_failed";
                OperationResult failure = OfficeErrorMapper.ToOperationResult(
                    ex,
                    OfficeApp.Excel,
                    "保存失败；关闭池内实例会丢弃未保存改动。不会自动重放。");
                AttachToolDataToSaveFailure(failure, toolResult);
                return failure;
            }
        }

        private static void TryActivateWorkbook(Excel.Workbook workbook)
        {
            try
            {
                workbook.Activate();
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[parallel] 激活池内 Excel 工作簿失败：" + ex.Message);
            }
        }

        private static bool SafeWorkbookReadOnly(Excel.Workbook workbook)
        {
            try
            {
                return workbook.ReadOnly;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[parallel] 读取 Excel 工作簿 ReadOnly 状态失败：" + ex.Message);
                return false;
            }
        }

        private static void CloseExcel(
            Excel.Application application,
            Excel.Workbook workbook,
            bool quitApplication)
        {
            if (workbook != null)
            {
                try
                {
                    workbook.Close(false);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("[parallel] 关闭池内 Excel 工作簿失败：" + ex.Message);
                }
                ComHelper.ReleaseOne(workbook);
            }

            if (application != null)
            {
                try
                {
                    application.DisplayAlerts = false;
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("[parallel] 关闭池内 Excel DisplayAlerts 失败：" + ex.Message);
                }
                if (quitApplication)
                {
                    try
                    {
                        application.Quit();
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine("[parallel] 退出池内 Excel 实例失败：" + ex.Message);
                    }
                }
                else
                {
                    Console.Error.WriteLine("[parallel] 附着用户 Excel 实例：只关闭本次工作簿，不执行 Quit。");
                }
                ComHelper.ReleaseOne(application);
            }
        }

        // ------------------------------------------------------------------
        // Word
        // ------------------------------------------------------------------

        private static ParallelJobOutcome RunWord(OfficeWorkItem item)
        {
            return RunWordJob(item);
        }

        /// <summary>
        /// office_batch（Word）：一个 worker 进程只打开一次文档，顺序执行全部命令，
        /// 失败即停，按 savePolicy 保存后关闭；Application 仅在自建时 Quit。
        /// </summary>
        public static ParallelJobOutcome RunWordBatch(OfficeWorkItem item)
        {
            ComHelper.EnsureSta("ParallelStaJobRunner.RunWordBatch");
            if (item == null)
            {
                return FailureOutcome(OfficeErrorCode.INVALID_PARAMS, "office_batch 作业为空。");
            }
            if (item.Commands == null || item.Commands.Count == 0)
            {
                return FailureOutcome(OfficeErrorCode.INVALID_PARAMS, "office_batch 需要非空 commands 数组。");
            }
            return RunWordJob(item);
        }

        private static ParallelJobOutcome RunWordJob(OfficeWorkItem item)
        {
            ParallelJobOutcome outcome = new ParallelJobOutcome();
            Word.Application application = null;
            try
            {
                // 每文件一个 worker：Application 在进程内复用，首次作业创建后缓存。
                bool owned;
                int cachedPid;
                application = WorkerResourceCache.GetWord(out owned, out cachedPid);
                if (application == null)
                {
                    if (!TryCreateWordApplication(outcome, out application))
                    {
                        return outcome;
                    }
                    WorkerResourceCache.SetWord(application, outcome.ApplicationOwned, outcome.OfficeProcessId);
                }
                else
                {
                    outcome.ApplicationOwned = owned;
                    outcome.OfficeProcessId = cachedPid;
                }
                if (HasBatchCommands(item))
                {
                    return RunWordBatchOnApplication(item, application, outcome);
                }
                return RunWordOnApplication(item, application, outcome);
            }
            catch (Exception ex)
            {
                outcome.Result = OfficeErrorMapper.ToOperationResult(
                    ex,
                    OfficeApp.Word,
                    "创建池内 Word 实例失败；作业未执行。");
                return outcome;
            }
            // 不再每作业收尾：Application 与已打开文档留在进程缓存中，
            // 由 WorkerHost 退出（空闲超时/关闭/崩溃）时 ReleaseWorkerResources 统一释放。
        }

        /// <summary>
        /// 创建本作业唯一的 Word Application。失败时在方法内清理已创建的实例，
        /// 避免异常路径丢失 RCW；返回 false 表示本次作业创建/首次调用失败（可重试新 worker）。
        /// </summary>
        private static bool TryCreateWordApplication(
            ParallelJobOutcome outcome,
            out Word.Application application)
        {
            application = null;
            int[] beforePids = SnapshotProcessIds("WINWORD");
            Word.Application created = null;
            try
            {
                created = new Word.Application();
                created.Visible = Office.Config.AppConfig.Current.WordVisible;
                created.DisplayAlerts = Word.WdAlertLevel.wdAlertsNone;
                created.ScreenUpdating = false;
                // 看门狗：new Application 后做一次轻量调用确认 COM 服务器可用。
                int documentCount = created.Documents.Count;
                int applicationPid = 0;
                try
                {
                    applicationPid = ResolveWordProcessId(created);
                }
                catch (Exception pidError)
                {
                    // PID 探测（scratch 文档）失败不阻止作业；按无新增 PID 的保守规则处理归属。
                    Console.Error.WriteLine("[parallel] Word PID 探测失败，按无新增 PID 处理：" + pidError.Message);
                }
                ApplyApplicationOwnership(outcome, beforePids, applicationPid);
                if (outcome.ApplicationOwned)
                {
                    NotifyApplicationCreated(created);
                }
                application = created;
                return true;
            }
            catch (Exception ex)
            {
                outcome.ApplicationStartupFailed = true;
                outcome.Result = OfficeErrorMapper.ToOperationResult(
                    ex,
                    OfficeApp.Word,
                    "创建池内 Word 实例失败；作业未执行。");
                if (created != null)
                {
                    try
                    {
                        ApplyApplicationOwnership(
                            outcome,
                            beforePids,
                            ResolveWordProcessId(created));
                    }
                    catch (Exception pidError)
                    {
                        Console.Error.WriteLine("[parallel] 读取 Word 实例 PID 失败：" + pidError.Message);
                        ApplyApplicationOwnership(outcome, beforePids, 0);
                    }
                    NotifyApplicationClosing();
                    CloseWord(created, null, outcome.ApplicationOwned);
                }
                return false;
            }
        }

        /// <summary>
        /// Word 不暴露 Application.Hwnd：用专用模板创建 scratch 文档，取 ActiveWindow.Hwnd，
        /// 随后立即 Close scratch 文档并释放窗口/文档 COM 对象，scratch 不留给作业收尾。
        /// </summary>
        private static int ResolveWordProcessId(Word.Application application)
        {
            Word.Document scratch = null;
            Word.Window scratchWindow = null;
            int windowHandle = 0;
            try
            {
                scratch = Office.WordTools.WordTemplateFactory.CreateDocument(application);
                scratchWindow = scratch.ActiveWindow;
                windowHandle = scratchWindow == null ? 0 : scratchWindow.Hwnd;
            }
            finally
            {
                // 先立即关闭 scratch 文档并释放窗口/文档 RCW，再解析 PID；scratch 绝不留给作业收尾。
                ComHelper.ReleaseOne(scratchWindow);
                scratchWindow = null;
                if (scratch != null)
                {
                    object saveScratch = Word.WdSaveOptions.wdDoNotSaveChanges;
                    object missingScratch = Type.Missing;
                    try
                    {
                        scratch.Close(ref saveScratch, ref missingScratch, ref missingScratch);
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine("[parallel] 关闭 PID 探测 scratch 文档失败：" + ex.Message);
                    }
                    ComHelper.ReleaseOne(scratch);
                    scratch = null;
                }
            }
            return ResolveHwndProcess(windowHandle);
        }

        /// <summary>
        /// 在外部提供的 Word Application 上执行一个作业（单工具或 batch）。
        /// 只关闭本次打开的文档；Application 由调用方负责生命周期，因此 ApplicationOwned=false。
        /// </summary>
        public static ParallelJobOutcome RunWithApplication(OfficeWorkItem item, Word.Application application)
        {
            ComHelper.EnsureSta("ParallelStaJobRunner.RunWithApplication(Word)");
            ParallelJobOutcome outcome = new ParallelJobOutcome();
            outcome.ApplicationOwned = false;
            if (HasBatchCommands(item))
            {
                return RunWordBatchOnApplication(item, application, outcome);
            }
            return RunWordOnApplication(item, application, outcome);
        }

        private static ParallelJobOutcome RunWordOnApplication(
            OfficeWorkItem item,
            Word.Application application,
            ParallelJobOutcome outcome)
        {
            Word.Document document = null;
            bool readOnlyRequested = IsItemReadOnly(item, ParallelToolCatalog.Word);
            bool toolManaged = IsToolManaged(item);

            try
            {
                if (!toolManaged)
                {
                    document = OpenWordDocumentCached(application, item, readOnlyRequested, outcome);
                    if (document == null)
                    {
                        outcome.Result = OperationResult.Failed(
                            OfficeErrorCode.INTERNAL_ERROR,
                            "Word 没有返回已打开的文档对象，作业未执行：" + item.FilePath);
                        return outcome;
                    }

                    if (!readOnlyRequested && outcome.OpenedReadOnly)
                    {
                        outcome.Result = OperationResult.Failed(
                            OfficeErrorCode.READ_ONLY,
                            "文件只能以只读方式打开（可能已被其他程序占用或文件带只读标记），写工具未执行：" + item.FilePath);
                        return outcome;
                    }

                    TryActivateDocument(document);
                }

                OperationResult toolResult;
                using (OfficeSession.UseWordApplication(application))
                using (OfficeSession.UseWordDocument(document))
                using (OfficeSession.UseWorkerJob())
                {
                    toolResult = InvokeTool(item, OfficeApp.Word);
                }

                if (toolManaged)
                {
                    // toolManaged：worker 不预打开、不代为保存，由工具自行管理文档。
                    outcome.SaveSkippedReason = "tool_managed";
                    outcome.Result = toolResult;
                }
                else
                {
                    outcome.Result = ApplyWordSavePolicy(item, document, toolResult, outcome);
                }
                return outcome;
            }
            catch (Exception ex)
            {
                outcome.Result = OfficeErrorMapper.ToOperationResult(
                    ex,
                    OfficeApp.Word,
                    "池内一次性 Word 实例未完成作业；不会自动重放。");
                SaveOnFailureIfRequested(item, document, outcome);
                return outcome;
            }
            finally
            {
                // 失败也保存；catch 已保存时本方法幂等跳过。
                // 文档保留在进程缓存中（跟随 worker 生命周期）；只有 toolManaged 自管文档才在此关闭。
                SaveOnFailureIfRequested(item, document, outcome);
                if (toolManaged && document != null)
                {
                    CloseWord(null, document, false);
                }
            }
        }

        /// <summary>
        /// 打开 Word 文档并登记进程缓存：命中未失效缓存直接复用，否则关闭旧项后重开。
        /// 缓存命中时的只读状态写入 outcome.OpenedReadOnly。
        /// </summary>
        private static Word.Document OpenWordDocumentCached(
            Word.Application application,
            OfficeWorkItem item,
            bool readOnlyRequested,
            ParallelJobOutcome outcome)
        {
            CachedDocument cached;
            if (WorkerResourceCache.TryGetDocument(
                    ParallelToolCatalog.Word, item.FilePath, !readOnlyRequested, out cached))
            {
                Word.Document cachedDocument = cached.Document as Word.Document;
                if (cachedDocument != null)
                {
                    outcome.OpenedReadOnly = cached.ReadOnly;
                    return cachedDocument;
                }
            }

            CachedDocument stale = WorkerResourceCache.TakeDocument(ParallelToolCatalog.Word, item.FilePath);
            if (stale != null)
            {
                CloseWord(null, stale.Document as Word.Document, false);
            }

            Word.Document opened = OpenWordDocument(application, item.FilePath, readOnlyRequested);
            if (opened == null)
            {
                return null;
            }
            bool readOnly = readOnlyRequested || SafeWordReadOnly(opened);
            outcome.OpenedReadOnly = readOnly;
            WorkerResourceCache.PutDocument(
                ParallelToolCatalog.Word,
                item.FilePath,
                new CachedDocument(ParallelToolCatalog.Word, item.FilePath, opened, readOnly));
            return opened;
        }

        private static ParallelJobOutcome RunWordBatchOnApplication(
            OfficeWorkItem item,
            Word.Application application,
            ParallelJobOutcome outcome)
        {
            Word.Document document = null;
            bool readOnlyRequested = IsItemReadOnly(item, ParallelToolCatalog.Word);
            List<JObject> completed = new List<JObject>();

            try
            {
                document = OpenWordDocumentCached(application, item, readOnlyRequested, outcome);
                if (document == null)
                {
                    outcome.Result = OperationResult.Failed(
                        OfficeErrorCode.INTERNAL_ERROR,
                        "Word 没有返回已打开的文档对象，office_batch 未执行：" + item.FilePath);
                    return outcome;
                }

                if (!readOnlyRequested && outcome.OpenedReadOnly)
                {
                    outcome.Result = OperationResult.Failed(
                        OfficeErrorCode.READ_ONLY,
                        "文件只能以只读方式打开（可能已被其他程序占用或文件带只读标记），office_batch 未执行：" + item.FilePath);
                    return outcome;
                }

                TryActivateDocument(document);

                OperationResult batchResult;
                BatchCursorState cursorState = new BatchCursorState();
                using (OfficeSession.UseWordApplication(application))
                using (OfficeSession.UseWordDocument(document))
                using (OfficeSession.UseWorkerJob())
                {
                    batchResult = ExecuteBatchCommands(item, OfficeApp.Word, completed, cursorState);
                }

                outcome.Result = ApplyWordSavePolicy(item, document, batchResult, outcome);
                return outcome;
            }
            catch (Exception ex)
            {
                outcome.Result = OfficeErrorMapper.ToOperationResult(
                    ex,
                    OfficeApp.Word,
                    "池内一次性 Word 实例未完成 office_batch；不会自动重放。");
                SaveOnFailureIfRequested(item, document, outcome);
                return outcome;
            }
            finally
            {
                // 文档保留在进程缓存中（跟随 worker 生命周期）。
                SaveOnFailureIfRequested(item, document, outcome);
            }
        }

        private static Word.Document OpenWordDocument(Word.Application application, string filePath, bool readOnly)
        {
            Word.Documents documents = null;
            try
            {
                documents = application.Documents;
                object fileName = filePath;
                object confirmConversions = false;
                object readOnlyObject = readOnly;
                object addToRecentFiles = false;
                // 文档窗口可见性走 config.json（2026-12-02 裁定）：office.word.visible 控制。
                object visibleObject = Office.Config.AppConfig.Current.WordVisible;
                object missing = Type.Missing;
                return documents.Open(
                    ref fileName, ref confirmConversions, ref readOnlyObject, ref addToRecentFiles,
                    ref missing, ref missing, ref missing, ref missing, ref missing, ref missing,
                    ref missing, ref visibleObject, ref missing, ref missing, ref missing, ref missing);
            }
            finally
            {
                ComHelper.ReleaseOne(documents);
            }
        }

        private static OperationResult ApplyWordSavePolicy(
            OfficeWorkItem item,
            Word.Document document,
            OperationResult toolResult,
            ParallelJobOutcome outcome)
        {
            if (toolResult == null)
            {
                return OperationResult.Failed(
                    OfficeErrorCode.INTERNAL_ERROR,
                    "Word 工具「" + item.ToolName + "」未返回结果。");
            }

            if (!string.Equals(item.SavePolicy, ParallelToolCatalog.SavePolicySave, StringComparison.Ordinal))
            {
                outcome.Saved = false;
                outcome.SaveSkippedReason = "save_policy_none";
                return toolResult;
            }

            if (outcome.OpenedReadOnly)
            {
                outcome.Saved = false;
                outcome.SaveSkippedReason = "opened_read_only";
                return toolResult;
            }

            return SaveWordAndVerify(item, document, toolResult, outcome);
        }

        /// <summary>保存并做文件完整性校验；工具失败时也会落盘（失败也保存）。</summary>
        private static OperationResult SaveWordAndVerify(
            OfficeWorkItem item,
            Word.Document document,
            OperationResult toolResult,
            ParallelJobOutcome outcome)
        {
            try
            {
                FileIntegritySnapshot before = FileIntegrityVerifier.Capture(
                    item.FilePath,
                    Office.Config.AppConfig.Current.WorkerSaveVerifyMaxHashMb);
                document.Save();
                outcome.Saved = true;
                outcome.SaveSkippedReason = string.Empty;
                // 刷新缓存磁盘快照，避免下次作业把本次保存误判为外部改动而重开。
                WorkerResourceCache.RefreshDiskStamp(ParallelToolCatalog.Word, item.FilePath);
                if (!ApplySaveVerification(item.FilePath, before, outcome, out string verificationNote))
                {
                    outcome.SaveSkippedReason = "save_verification_failed";
                    OperationResult verificationFailure = OperationResult.Failed(
                        OfficeErrorCode.INTERNAL_ERROR,
                        "保存后文件校验失败：" + verificationNote,
                        "不会自动重放；请人工确认文件磁盘状态。");
                    AttachToolDataToSaveFailure(verificationFailure, toolResult);
                    return verificationFailure;
                }
                return toolResult;
            }
            catch (Exception ex)
            {
                outcome.Saved = false;
                outcome.SaveSkippedReason = "save_failed";
                OperationResult failure = OfficeErrorMapper.ToOperationResult(
                    ex,
                    OfficeApp.Word,
                    "保存失败；关闭池内实例会丢弃未保存改动。不会自动重放。");
                AttachToolDataToSaveFailure(failure, toolResult);
                return failure;
            }
        }

        private static void TryActivateDocument(Word.Document document)
        {
            try
            {
                document.Activate();
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[parallel] 激活池内 Word 文档失败：" + ex.Message);
            }
        }

        private static bool SafeWordReadOnly(Word.Document document)
        {
            try
            {
                return document.ReadOnly;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[parallel] 读取 Word 文档 ReadOnly 状态失败：" + ex.Message);
                return false;
            }
        }

        private static void CloseWord(
            Word.Application application,
            Word.Document document,
            bool quitApplication)
        {
            object missing = Type.Missing;
            if (document != null)
            {
                object saveChanges = Word.WdSaveOptions.wdDoNotSaveChanges;
                try
                {
                    document.Close(ref saveChanges, ref missing, ref missing);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("[parallel] 关闭池内 Word 文档失败：" + ex.Message);
                }
                ComHelper.ReleaseOne(document);
            }

            if (application != null)
            {
                try
                {
                    application.DisplayAlerts = Word.WdAlertLevel.wdAlertsNone;
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("[parallel] 关闭池内 Word DisplayAlerts 失败：" + ex.Message);
                }
                if (quitApplication)
                {
                    try
                    {
                        object quitSaveChanges = Word.WdSaveOptions.wdDoNotSaveChanges;
                        application.Quit(ref quitSaveChanges, ref missing, ref missing);
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine("[parallel] 退出池内 Word 实例失败：" + ex.Message);
                    }
                }
                else
                {
                    Console.Error.WriteLine("[parallel] 附着用户 Word 实例：只关闭本次文档，不执行 Quit。");
                }
                ComHelper.ReleaseOne(application);
            }
        }

        // ------------------------------------------------------------------
        // PowerPoint
        // ------------------------------------------------------------------

        private static ParallelJobOutcome RunPowerPoint(OfficeWorkItem item)
        {
            return RunPowerPointJob(item);
        }

        /// <summary>
        /// office_batch（PowerPoint）：一个 worker 进程只打开一次演示文稿，顺序执行全部命令，
        /// 失败即停，按 savePolicy 保存后关闭；租约仅在自建实例时 Quit。
        /// </summary>
        public static ParallelJobOutcome RunPptBatch(OfficeWorkItem item)
        {
            ComHelper.EnsureSta("ParallelStaJobRunner.RunPptBatch");
            if (item == null)
            {
                return FailureOutcome(OfficeErrorCode.INVALID_PARAMS, "office_batch 作业为空。");
            }
            if (item.Commands == null || item.Commands.Count == 0)
            {
                return FailureOutcome(OfficeErrorCode.INVALID_PARAMS, "office_batch 需要非空 commands 数组。");
            }
            return RunPowerPointJob(item);
        }

        private static ParallelJobOutcome RunPowerPointJob(OfficeWorkItem item)
        {
            ParallelJobOutcome outcome = new ParallelJobOutcome();
            PowerPointApplicationLease lease = null;
            try
            {
                // 每文件一个 worker：PowerPoint 租约在进程内复用，首次作业创建后缓存。
                bool cachedOwned;
                int cachedPid;
                lease = WorkerResourceCache.GetPowerPointLease(out cachedOwned, out cachedPid);
                if (lease == null)
                {
                    try
                    {
                        int[] beforePids = SnapshotProcessIds("POWERPNT");
                        lease = PowerPointApplicationLease.Acquire(
                            Office.Config.AppConfig.Current.PowerPointVisible);
                        outcome.ApplicationOwned = lease.Owned;
                        // 看门狗：首次轻量调用确认 COM 服务器可用。
                        int presentationCount = lease.Application.Presentations.Count;
                        int[] afterPids = SnapshotProcessIds("POWERPNT");
                        if (outcome.ApplicationOwned)
                        {
                            outcome.OfficeProcessId = FindNewProcessId(beforePids, afterPids);
                            NotifyApplicationCreated(lease.Application);
                        }
                        else if (afterPids.Length > 0)
                        {
                            // 附着用户 PowerPoint 实例（单实例应用）：记录 PID 供看门狗确认存活。
                            outcome.OfficeProcessId = afterPids[0];
                        }
                        NotifyOfficeProcessStarted(outcome.OfficeProcessId);
                        NotifyApplicationOwnership(outcome);
                        WorkerResourceCache.SetPowerPointLease(lease, outcome.OfficeProcessId);
                    }
                    catch (Exception)
                    {
                        outcome.ApplicationStartupFailed = true;
                        throw;
                    }
                }
                else
                {
                    outcome.ApplicationOwned = cachedOwned;
                    outcome.OfficeProcessId = cachedPid;
                }

                if (HasBatchCommands(item))
                {
                    return RunPptBatchOnApplication(item, lease.Application, outcome);
                }
                return RunPowerPointOnApplication(item, lease.Application, outcome);
            }
            catch (Exception ex)
            {
                outcome.Result = OfficeErrorMapper.ToOperationResult(
                    ex,
                    OfficeApp.PowerPoint,
                    "创建池内 PowerPoint 实例失败；作业未执行。");
                return outcome;
            }
            // 不再每作业收尾：租约与已打开演示文稿留在进程缓存中，
            // 由 WorkerHost 退出（空闲超时/关闭/崩溃）时 ReleaseWorkerResources 统一释放。
        }

        /// <summary>
        /// 在外部提供的 PowerPoint Application 上执行一个作业（单工具或 batch）。
        /// 只关闭本次打开的演示文稿；Application 由调用方负责生命周期，因此 ApplicationOwned=false。
        /// </summary>
        public static ParallelJobOutcome RunWithApplication(OfficeWorkItem item, PowerPoint.Application application)
        {
            ComHelper.EnsureSta("ParallelStaJobRunner.RunWithApplication(PowerPoint)");
            ParallelJobOutcome outcome = new ParallelJobOutcome();
            outcome.ApplicationOwned = false;
            if (HasBatchCommands(item))
            {
                return RunPptBatchOnApplication(item, application, outcome);
            }
            return RunPowerPointOnApplication(item, application, outcome);
        }

        private static ParallelJobOutcome RunPowerPointOnApplication(
            OfficeWorkItem item,
            PowerPoint.Application application,
            ParallelJobOutcome outcome)
        {
            PowerPoint.Presentation presentation = null;
            bool readOnlyRequested = IsItemReadOnly(item, ParallelToolCatalog.Ppt);
            bool toolManaged = IsToolManaged(item);
            try
            {
                if (!toolManaged)
                {
                    presentation = OpenPresentationCached(application, item, readOnlyRequested, outcome);
                    if (presentation == null)
                    {
                        outcome.Result = OperationResult.Failed(
                            OfficeErrorCode.INTERNAL_ERROR,
                            "PowerPoint 没有返回已打开的演示文稿对象，作业未执行：" + item.FilePath);
                        return outcome;
                    }

                    if (!readOnlyRequested && outcome.OpenedReadOnly)
                    {
                        outcome.Result = OperationResult.Failed(
                            OfficeErrorCode.READ_ONLY,
                            "文件只能以只读方式打开（可能已被其他程序占用或文件带只读标记），写工具未执行：" + item.FilePath);
                        return outcome;
                    }
                }

                OperationResult toolResult;
                using (OfficeSession.UsePowerPointApplication(application))
                using (OfficeSession.UsePowerPointPresentation(presentation))
                using (OfficeSession.UseWorkerJob())
                {
                    toolResult = InvokeTool(item, OfficeApp.PowerPoint);
                }

                if (toolManaged)
                {
                    outcome.SaveSkippedReason = "tool_managed";
                    outcome.Result = toolResult;
                }
                else
                {
                    outcome.Result = ApplyPowerPointSavePolicy(item, presentation, toolResult, outcome);
                }
                return outcome;
            }
            catch (Exception ex)
            {
                outcome.Result = OfficeErrorMapper.ToOperationResult(
                    ex,
                    OfficeApp.PowerPoint,
                    "池内 PowerPoint 实例未完成作业；不会自动重放。");
                SaveOnFailureIfRequested(item, presentation, outcome);
                return outcome;
            }
            finally
            {
                // 失败也保存；catch 已保存时本方法幂等跳过。
                // 演示文稿保留在进程缓存中（跟随 worker 生命周期）；只有 toolManaged 自管文档才在此关闭。
                SaveOnFailureIfRequested(item, presentation, outcome);
                if (toolManaged && presentation != null)
                {
                    ClosePowerPoint(presentation);
                }
            }
        }

        /// <summary>
        /// 打开演示文稿并登记进程缓存：命中未失效缓存直接复用，否则关闭旧项后重开。
        /// WithWindow 走 config.json（office.ppt.visible）。
        /// </summary>
        private static PowerPoint.Presentation OpenPresentationCached(
            PowerPoint.Application application,
            OfficeWorkItem item,
            bool readOnlyRequested,
            ParallelJobOutcome outcome)
        {
            CachedDocument cached;
            if (WorkerResourceCache.TryGetDocument(
                    ParallelToolCatalog.Ppt, item.FilePath, !readOnlyRequested, out cached))
            {
                PowerPoint.Presentation cachedPresentation = cached.Document as PowerPoint.Presentation;
                if (cachedPresentation != null)
                {
                    outcome.OpenedReadOnly = cached.ReadOnly;
                    return cachedPresentation;
                }
            }

            CachedDocument stale = WorkerResourceCache.TakeDocument(ParallelToolCatalog.Ppt, item.FilePath);
            if (stale != null)
            {
                ClosePowerPoint(stale.Document as PowerPoint.Presentation);
            }

            dynamic presentations = application.Presentations;
            int withWindow = Office.Config.AppConfig.Current.PowerPointVisible ? -1 : 0;
            object opened = presentations.Open(item.FilePath, readOnlyRequested ? -1 : 0, 0, withWindow);
            PowerPoint.Presentation presentation = opened as PowerPoint.Presentation;
            if (presentation == null)
            {
                return null;
            }
            bool readOnly = readOnlyRequested || SafePresentationReadOnly(presentation);
            outcome.OpenedReadOnly = readOnly;
            WorkerResourceCache.PutDocument(
                ParallelToolCatalog.Ppt,
                item.FilePath,
                new CachedDocument(ParallelToolCatalog.Ppt, item.FilePath, presentation, readOnly));
            return presentation;
        }

        private static ParallelJobOutcome RunPptBatchOnApplication(
            OfficeWorkItem item,
            PowerPoint.Application application,
            ParallelJobOutcome outcome)
        {
            PowerPoint.Presentation presentation = null;
            bool readOnlyRequested = IsItemReadOnly(item, ParallelToolCatalog.Ppt);
            List<JObject> completed = new List<JObject>();

            try
            {
                presentation = OpenPresentationCached(application, item, readOnlyRequested, outcome);
                if (presentation == null)
                {
                    outcome.Result = OperationResult.Failed(
                        OfficeErrorCode.INTERNAL_ERROR,
                        "PowerPoint 没有返回已打开的演示文稿对象，office_batch 未执行：" + item.FilePath);
                    return outcome;
                }

                if (!readOnlyRequested && outcome.OpenedReadOnly)
                {
                    outcome.Result = OperationResult.Failed(
                        OfficeErrorCode.READ_ONLY,
                        "文件只能以只读方式打开（可能已被其他程序占用或文件带只读标记），office_batch 未执行：" + item.FilePath);
                    return outcome;
                }

                OperationResult batchResult;
                using (OfficeSession.UsePowerPointApplication(application))
                using (OfficeSession.UsePowerPointPresentation(presentation))
                using (OfficeSession.UseWorkerJob())
                {
                    batchResult = ExecuteBatchCommands(item, OfficeApp.PowerPoint, completed, null);
                }

                outcome.Result = ApplyPowerPointSavePolicy(item, presentation, batchResult, outcome);
                return outcome;
            }
            catch (Exception ex)
            {
                outcome.Result = OfficeErrorMapper.ToOperationResult(
                    ex,
                    OfficeApp.PowerPoint,
                    "池内 PowerPoint 实例未完成 office_batch；不会自动重放。");
                SaveOnFailureIfRequested(item, presentation, outcome);
                return outcome;
            }
            finally
            {
                // 演示文稿保留在进程缓存中（跟随 worker 生命周期）。
                SaveOnFailureIfRequested(item, presentation, outcome);
            }
        }

        private static OperationResult ApplyPowerPointSavePolicy(
            OfficeWorkItem item,
            PowerPoint.Presentation presentation,
            OperationResult toolResult,
            ParallelJobOutcome outcome)
        {
            if (toolResult == null)
            {
                return OperationResult.Failed(
                    OfficeErrorCode.INTERNAL_ERROR,
                    "PowerPoint 工具「" + item.ToolName + "」未返回结果。");
            }

            if (!string.Equals(item.SavePolicy, ParallelToolCatalog.SavePolicySave, StringComparison.Ordinal))
            {
                outcome.Saved = false;
                outcome.SaveSkippedReason = "save_policy_none";
                return toolResult;
            }
            if (outcome.OpenedReadOnly)
            {
                outcome.Saved = false;
                outcome.SaveSkippedReason = "opened_read_only";
                return toolResult;
            }

            return SavePresentationAndVerify(item, presentation, toolResult, outcome);
        }

        /// <summary>保存并做文件完整性校验；工具失败时也会落盘（失败也保存）。</summary>
        private static OperationResult SavePresentationAndVerify(
            OfficeWorkItem item,
            PowerPoint.Presentation presentation,
            OperationResult toolResult,
            ParallelJobOutcome outcome)
        {
            try
            {
                FileIntegritySnapshot before = FileIntegrityVerifier.Capture(
                    item.FilePath,
                    Office.Config.AppConfig.Current.WorkerSaveVerifyMaxHashMb);
                presentation.Save();
                outcome.Saved = true;
                outcome.SaveSkippedReason = string.Empty;
                // 刷新缓存磁盘快照，避免下次作业把本次保存误判为外部改动而重开。
                WorkerResourceCache.RefreshDiskStamp(ParallelToolCatalog.Ppt, item.FilePath);
                if (!ApplySaveVerification(item.FilePath, before, outcome, out string verificationNote))
                {
                    outcome.SaveSkippedReason = "save_verification_failed";
                    OperationResult verificationFailure = OperationResult.Failed(
                        OfficeErrorCode.INTERNAL_ERROR,
                        "保存后文件校验失败：" + verificationNote,
                        "不会自动重放；请人工确认文件磁盘状态。");
                    AttachToolDataToSaveFailure(verificationFailure, toolResult);
                    return verificationFailure;
                }
                return toolResult;
            }
            catch (Exception ex)
            {
                outcome.Saved = false;
                outcome.SaveSkippedReason = "save_failed";
                OperationResult failure = OfficeErrorMapper.ToOperationResult(
                    ex,
                    OfficeApp.PowerPoint,
                    "保存失败；关闭池内实例会丢弃未保存改动。不会自动重放。");
                AttachToolDataToSaveFailure(failure, toolResult);
                return failure;
            }
        }

        private static bool SafePresentationReadOnly(PowerPoint.Presentation presentation)
        {
            try
            {
                dynamic dynamicPresentation = presentation;
                return Convert.ToInt32((object)dynamicPresentation.ReadOnly) != 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[parallel] 读取 PowerPoint 演示文稿 ReadOnly 状态失败：" + ex.Message);
                return false;
            }
        }

        private static void ClosePowerPoint(PowerPoint.Presentation presentation)
        {
            if (presentation != null)
            {
                try
                {
                    presentation.Close();
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("[parallel] 关闭池内 PowerPoint 演示文稿失败：" + ex.Message);
                }
                ComHelper.ReleaseOne(presentation);
            }
        }

        /// <summary>
        /// worker 退出时的统一收口（WorkerHost 在进程结束前调用）：
        /// 1) 关闭本进程缓存中的全部已打开文档；2) 释放全部 Application COM 引用。
        /// **不主动结束 Office 进程**（2026-12-02 裁定）：worker 退出后 Office 由其自身
        /// 生命周期管理，避免"新增 PID"快照法误杀用户此刻正打开的 PowerPoint。
        /// 作业结束**不**走这里——文档与 Application 要跟随 worker 生命周期存活。
        /// </summary>
        public static void ReleaseWorkerResources()
        {
            ComHelper.EnsureSta("ParallelStaJobRunner.ReleaseWorkerResources");

            foreach (CachedDocument document in WorkerResourceCache.TakeAllDocuments())
            {
                if (document == null || document.Document == null)
                {
                    continue;
                }
                try
                {
                    if (string.Equals(document.AppType, ParallelToolCatalog.Excel, StringComparison.Ordinal))
                    {
                        CloseExcel(null, document.Document as Excel.Workbook, false);
                    }
                    else if (string.Equals(document.AppType, ParallelToolCatalog.Word, StringComparison.Ordinal))
                    {
                        CloseWord(null, document.Document as Word.Document, false);
                    }
                    else
                    {
                        ClosePowerPoint(document.Document as PowerPoint.Presentation);
                    }
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("[parallel] 释放 worker 缓存文档失败：" +
                                            document.FilePath + "；" + ex.Message);
                }
            }

            Excel.Application excel;
            bool excelOwned;
            int excelPid;
            Word.Application word;
            bool wordOwned;
            int wordPid;
            PowerPointApplicationLease lease;
            int pptPid;
            WorkerResourceCache.TakeApplications(
                out excel, out excelOwned, out excelPid,
                out word, out wordOwned, out wordPid,
                out lease, out pptPid);

            NotifyApplicationClosing();

            // 只释放 COM 代理，不 Quit 不 Kill：PowerPoint 是单实例应用，多个 worker 可能共享
            // 同一个 POWERPNT，由 worker 自行结束会打断其他 worker 的文档。
            // 进程清理统一由 WorkerProcessPool 在"该 PID 的最后一个使用者退出"时执行
            // （见 WorkerProcess.ShouldKillOfficeOnExit）。
            if (excel != null)
            {
                ComHelper.Release(excel);
            }
            if (word != null)
            {
                ComHelper.Release(word);
            }
            if (lease != null)
            {
                lease.QuitOwnedOnDispose = false;
                lease.Dispose();
            }
        }

        // ------------------------------------------------------------------
        // 公共部分
        // ------------------------------------------------------------------

        /// <summary>office_batch 内 cursor 锚点失效的固定文案（与单工具文案不同）。</summary>
        private const string BatchCursorUnavailableMessage =
            "office_batch 内 position=cursor 需要同作业前置成功的 word_find_and_select；当前 cursorAnchorAvailable=false。";

        private static bool HasBatchCommands(OfficeWorkItem item)
        {
            return item != null && item.Commands != null && item.Commands.Count > 0;
        }

        private static bool IsToolManaged(OfficeWorkItem item)
        {
            if (item == null || HasBatchCommands(item))
            {
                return false;
            }
            if (!string.IsNullOrWhiteSpace(item.OpenMode))
            {
                return string.Equals(
                    item.OpenMode.Trim(),
                    ParallelToolCatalog.OpenModeToolManaged,
                    StringComparison.OrdinalIgnoreCase);
            }
            return string.Equals(
                ParallelToolCatalog.ResolveOpenMode(item.ToolName),
                ParallelToolCatalog.OpenModeToolManaged,
                StringComparison.Ordinal);
        }

        private static bool IsItemReadOnly(OfficeWorkItem item, string appType)
        {
            if (item == null)
            {
                return false;
            }
            if (item.ReadOnly.HasValue)
            {
                return item.ReadOnly.Value;
            }
            if (HasBatchCommands(item))
            {
                foreach (OfficeBatchCommand command in item.Commands)
                {
                    if (command == null ||
                        !ParallelToolCatalog.IsReadOnlyTool(appType, command.Tool))
                    {
                        return false;
                    }
                }
                return true;
            }
            return ParallelToolCatalog.IsReadOnlyTool(appType, item.ToolName);
        }

        private static int[] SnapshotProcessIds(string processName)
        {
            Func<string, int[]> finder = ProcessIdsFinder;
            if (finder == null)
            {
                return new int[0];
            }
            try
            {
                int[] ids = finder(processName);
                return ids ?? new int[0];
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[parallel] 快照 Office 进程失败：" + processName + "；" + ex.Message);
                return new int[0];
            }
        }

        private static int ResolveHwndProcess(int hwnd)
        {
            Func<int, int> resolver = HwndProcessResolver;
            if (resolver == null || hwnd == 0)
            {
                return 0;
            }
            try
            {
                return resolver(hwnd);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[parallel] 从窗口句柄解析 PID 失败：" + ex.Message);
                return 0;
            }
        }

        /// <summary>
        /// 实例归属：Application 的 PID 不在创建前快照中 → 自建实例（owned=true）；
        /// 已在快照中 → 附着用户实例（owned=false），只关文档不 Quit。
        /// </summary>
        private static void ApplyApplicationOwnership(
            ParallelJobOutcome outcome,
            int[] beforePids,
            int applicationPid)
        {
            if (outcome == null)
            {
                return;
            }
            outcome.OfficeProcessId = applicationPid;
            if (applicationPid > 0)
            {
                bool existed = false;
                if (beforePids != null)
                {
                    foreach (int beforePid in beforePids)
                    {
                        if (beforePid == applicationPid)
                        {
                            existed = true;
                            break;
                        }
                    }
                }
                outcome.ApplicationOwned = !existed;
                NotifyOfficeProcessStarted(applicationPid);
                NotifyApplicationOwnership(outcome);
                return;
            }

            // 无法取得 PID 时：创建前没有任何同名进程，按自建实例处理，避免留下隐藏 Office 进程。
            outcome.ApplicationOwned = beforePids == null || beforePids.Length == 0;
            NotifyApplicationOwnership(outcome);
        }

        private static int FindNewProcessId(int[] beforePids, int[] afterPids)
        {
            if (afterPids == null)
            {
                return 0;
            }
            foreach (int afterPid in afterPids)
            {
                bool existed = false;
                if (beforePids != null)
                {
                    foreach (int beforePid in beforePids)
                    {
                        if (beforePid == afterPid)
                        {
                            existed = true;
                            break;
                        }
                    }
                }
                if (!existed)
                {
                    return afterPid;
                }
            }
            return 0;
        }

        private static void NotifyApplicationClosing()
        {
            Action callback = ApplicationClosing;
            if (callback == null)
            {
                return;
            }
            try
            {
                callback();
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[parallel] Application 收尾通知回调失败：" + ex.Message);
            }
        }

        private static void NotifyOfficeProcessStarted(int pid)
        {
            Action<int> callback = OfficeProcessStarted;
            if (callback == null || pid <= 0)
            {
                return;
            }
            try
            {
                callback(pid);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[parallel] Office PID 通知回调失败：" + ex.Message);
            }
        }

        private static void NotifyApplicationOwnership(ParallelJobOutcome outcome)
        {
            Action<int, bool> callback = OfficeApplicationOwnership;
            if (callback == null || outcome == null || outcome.OfficeProcessId <= 0)
            {
                return;
            }
            try
            {
                callback(outcome.OfficeProcessId, outcome.ApplicationOwned);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[parallel] Office 归属通知回调失败：" + ex.Message);
            }
        }

        private static void NotifyApplicationCreated(object application)
        {
            Action<object> callback = ApplicationCreated;
            if (callback == null)
            {
                return;
            }
            try
            {
                callback(application);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[parallel] Application 创建后回调失败：" + ex.Message);
            }
        }

        /// <summary>Word 批次的 cursor 锚点状态；Excel/PPT 批次不使用。</summary>
        private sealed class BatchCursorState
        {
            public bool AnchorAvailable;
        }

        private static bool RequiresCursorAnchor(OfficeBatchCommand command)
        {
            if (command == null || command.Arguments == null)
            {
                return false;
            }
            JToken position = command.Arguments["position"];
            if (position == null || position.Type != JTokenType.String)
            {
                return false;
            }
            string value = position.Value<string>();
            return string.Equals(value, "cursor", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// office_batch 的顺序执行体：一次 Open、顺序执行全部命令、失败即停。
        /// Word 批次额外维护 cursorAnchorAvailable；不输出部分应用计数（T12 统一处理文案）。
        /// </summary>
        private static OperationResult ExecuteBatchCommands(
            OfficeWorkItem item,
            OfficeApp application,
            List<JObject> completed,
            BatchCursorState cursorState)
        {
            if (item == null || item.Commands == null || item.Commands.Count == 0)
            {
                return OperationResult.Failed(
                    OfficeErrorCode.INVALID_PARAMS,
                    "office_batch 需要非空 commands 数组。");
            }
            if (completed == null)
            {
                completed = new List<JObject>();
            }

            for (int index = 0; index < item.Commands.Count; index++)
            {
                OfficeBatchCommand command = item.Commands[index];
                if (command == null)
                {
                    OperationResult nullCommandFailure = OperationResult.Failed(
                        OfficeErrorCode.INVALID_PARAMS,
                        "office_batch 第 " + (index + 1).ToString() + " 项为空。");
                    return BuildBatchFailureResult(item, completed, index, string.Empty, nullCommandFailure);
                }

                string toolName = command.Tool == null ? string.Empty : command.Tool.Trim();
                if (toolName.Length == 0)
                {
                    OperationResult emptyToolFailure = OperationResult.Failed(
                        OfficeErrorCode.INVALID_PARAMS,
                        "office_batch 第 " + (index + 1).ToString() + " 项缺少 tool。");
                    return BuildBatchFailureResult(item, completed, index, string.Empty, emptyToolFailure);
                }

                // cursor 只在同一批次前置成功的 word_find_and_select 之后有效。
                if (cursorState != null && RequiresCursorAnchor(command) && !cursorState.AnchorAvailable)
                {
                    OperationResult cursorFailure = OperationResult.Failed(
                        OfficeErrorCode.INVALID_PARAMS,
                        BatchCursorUnavailableMessage);
                    return BuildBatchFailureResult(item, completed, index, toolName, cursorFailure);
                }

                JObject arguments = command.Arguments == null
                    ? new JObject()
                    : (JObject)command.Arguments.DeepClone();
                OperationResult stepResult = InvokeTool(toolName, arguments, application);
                if (stepResult == null || !stepResult.Success)
                {
                    if (stepResult == null)
                    {
                        stepResult = OperationResult.Failed(
                            OfficeErrorCode.INTERNAL_ERROR,
                            "office_batch 第 " + (index + 1).ToString() + " 项「" + toolName + "」未返回结果。");
                    }
                    return BuildBatchFailureResult(item, completed, index, toolName, stepResult);
                }

                completed.Add(BuildBatchStepRecord(index, toolName, stepResult));

                if (cursorState != null)
                {
                    if (string.Equals(toolName, "word_find_and_select", StringComparison.Ordinal))
                    {
                        cursorState.AnchorAvailable = true;
                    }
                    else if (!ParallelToolCatalog.IsReadOnlyTool(ParallelToolCatalog.Word, toolName))
                    {
                        // 任何写命令成功后锚点都可能失效，必须重新 find_and_select。
                        cursorState.AnchorAvailable = false;
                    }
                }
            }

            return BuildBatchSuccessResult(item, completed);
        }

        private static JObject BuildBatchStepRecord(int index, string toolName, OperationResult result)
        {
            JObject record = new JObject();
            record["index"] = index;
            record["tool"] = toolName ?? string.Empty;
            record["success"] = result != null && result.Success;
            record["errorCode"] = result == null ? "INTERNAL_ERROR" : (result.ErrorCode ?? string.Empty);
            record["message"] = result == null ? string.Empty : (result.UserMessage ?? string.Empty);
            if (result != null && result.Data != null && result.Data.HasValues)
            {
                record["data"] = result.Data.DeepClone();
            }
            return record;
        }

        private static OperationResult BuildBatchSuccessResult(OfficeWorkItem item, List<JObject> completed)
        {
            JArray results = new JArray();
            foreach (JObject record in completed)
            {
                results.Add(record);
            }
            JObject data = new JObject();
            data["requestedCount"] = item.Commands == null ? completed.Count : item.Commands.Count;
            data["completed"] = results;
            data["results"] = results.DeepClone();
            return OperationResult.Succeed(
                "office_batch 已完成 " + completed.Count.ToString() + " 项命令。",
                data);
        }

        private static OperationResult BuildBatchFailureResult(
            OfficeWorkItem item,
            List<JObject> completed,
            int failedIndex,
            string failedTool,
            OperationResult failedResult)
        {
            string errorCode = failedResult == null || string.IsNullOrWhiteSpace(failedResult.ErrorCode)
                ? "INTERNAL_ERROR"
                : failedResult.ErrorCode;
            string failedMessage = failedResult == null ? string.Empty : (failedResult.UserMessage ?? string.Empty);

            JArray completedArray = new JArray();
            foreach (JObject record in completed)
            {
                completedArray.Add(record);
            }
            JObject failedRecord = BuildBatchStepRecord(failedIndex, failedTool, failedResult);

            // data 只保留失败定位与详情；不输出 partialApply 或任何部分应用计数。
            JObject data = new JObject();
            data["requestedCount"] = item.Commands == null ? failedIndex + 1 : item.Commands.Count;
            data["completed"] = completedArray;
            data["failedIndex"] = failedIndex;
            data["failedTool"] = failedTool ?? string.Empty;
            data["failed"] = failedRecord;
            data["failedErrorCode"] = errorCode;
            data["failedMessage"] = failedMessage;
            if (failedResult != null && failedResult.Data != null && failedResult.Data.HasValues)
            {
                data["failedData"] = failedResult.Data.DeepClone();
            }

            string failureDetail = failedMessage.Trim();
            if (failureDetail.Length > 0 && !failureDetail.EndsWith("。", StringComparison.Ordinal))
            {
                failureDetail = failureDetail + "。";
            }
            const string rollbackSuffix =
                "已完成的命令不会自动回滚；失败项可能已对文档产生部分修改，请先回读确认后再决定重试或人工处理。";
            string rollbackNote = "批量命令按顺序执行，第 " +
                                  (failedIndex + 1).ToString() +
                                  " 项「" + (failedTool ?? string.Empty) + "」失败（" + errorCode + "）：" +
                                  failureDetail + rollbackSuffix;
            string childFailures = BuildBatchChildFailuresSummary(
                failedResult == null ? null : failedResult.Data);
            if (childFailures.Length > 0)
            {
                rollbackNote = rollbackNote + " " + childFailures;
            }

            string message;
            if (string.Equals(failedMessage, BatchCursorUnavailableMessage, StringComparison.Ordinal))
            {
                // cursor 规则使用任务规定的固定文案，不再包一层批次前缀。
                message = BatchCursorUnavailableMessage;
            }
            else
            {
                message = "office_batch 第 " +
                          (failedIndex + 1).ToString() +
                          " 项「" + (failedTool ?? string.Empty) + "」失败（" + errorCode + "）：" +
                          failureDetail + rollbackSuffix;
                if (childFailures.Length > 0)
                {
                    message = message + " " + childFailures;
                }
            }
            OperationResult failure = OperationResult.Failed(
                errorCode,
                message,
                failedResult == null || failedResult.Recoverable,
                rollbackNote);
            failure.Data = data;
            if (failedResult != null)
            {
                failure.Diagnostic = failedResult.Diagnostic ?? string.Empty;
            }
            return failure;
        }

        /// <summary>
        /// 子失败项最多摘要前 3 条；超出部分按数量指向 data.failedData.failures，避免错误消息无限膨胀。
        /// </summary>
        private static string BuildBatchChildFailuresSummary(JObject failedData)
        {
            if (failedData == null)
            {
                return string.Empty;
            }
            JArray failures = failedData["failures"] as JArray;
            if (failures == null || failures.Count == 0)
            {
                return string.Empty;
            }

            int limit = Math.Min(3, failures.Count);
            StringBuilder summary = new StringBuilder();
            summary.Append("子失败项：");
            for (int index = 0; index < limit; index++)
            {
                if (index > 0)
                {
                    summary.Append("；");
                }
                summary.Append(DescribeBatchChildFailure(failures[index]));
            }
            if (failures.Count > limit)
            {
                summary.Append("；另有 ")
                    .Append((failures.Count - limit).ToString())
                    .Append(" 项，见 data.failedData.failures");
            }
            summary.Append("。");
            return summary.ToString();
        }

        private static string DescribeBatchChildFailure(JToken failure)
        {
            JObject item = failure as JObject;
            if (item == null)
            {
                return failure == null ? string.Empty : failure.ToString();
            }

            string location = string.Empty;
            string[] locationKeys = { "blockIndex", "paragraphIndex", "sectionIndex", "slideIndex", "rowIndex", "index" };
            foreach (string key in locationKeys)
            {
                JToken value = item[key];
                if (value != null && value.Type != JTokenType.Null)
                {
                    location = key + "=" + value.ToString();
                    break;
                }
            }

            string detail = string.Empty;
            string[] detailKeys = { "reason", "message", "error" };
            foreach (string key in detailKeys)
            {
                JToken value = item[key];
                if (value != null && value.Type == JTokenType.String &&
                    !string.IsNullOrWhiteSpace(value.Value<string>()))
                {
                    detail = value.Value<string>().Trim();
                    break;
                }
            }
            if (detail.Length == 0)
            {
                return location.Length == 0 ? item.ToString() : location;
            }
            return location.Length == 0 ? detail : location + "：" + detail;
        }

        /// <summary>
        /// 失败也保存：仅在 savePolicy=save、非只读、文档仍可用且尚未保存时执行。
        /// catch 与 finally 各调用一次，靠 outcome.Saved 保证幂等。
        /// </summary>
        private static void SaveOnFailureIfRequested(
            OfficeWorkItem item,
            Excel.Workbook workbook,
            ParallelJobOutcome outcome)
        {
            if (!ShouldSaveOnFailure(item, outcome, ParallelToolCatalog.Excel) || workbook == null)
            {
                return;
            }
            try
            {
                FileIntegritySnapshot before = FileIntegrityVerifier.Capture(
                    item.FilePath,
                    Office.Config.AppConfig.Current.WorkerSaveVerifyMaxHashMb);
                workbook.Save();
                outcome.Saved = true;
                outcome.SaveSkippedReason = string.Empty;
                // 刷新缓存磁盘快照，避免下次作业把本次保存误判为外部改动而重开。
                WorkerResourceCache.RefreshDiskStamp(ParallelToolCatalog.Excel, item.FilePath);
                ApplySaveVerification(item.FilePath, before, outcome, out _);
            }
            catch (Exception ex)
            {
                outcome.Saved = false;
                outcome.SaveSkippedReason = "save_failed";
                Console.Error.WriteLine("[parallel] 失败后保存 Excel 工作簿失败：" + ex.Message);
            }
        }

        private static void SaveOnFailureIfRequested(
            OfficeWorkItem item,
            Word.Document document,
            ParallelJobOutcome outcome)
        {
            if (!ShouldSaveOnFailure(item, outcome, ParallelToolCatalog.Word) || document == null)
            {
                return;
            }
            try
            {
                FileIntegritySnapshot before = FileIntegrityVerifier.Capture(
                    item.FilePath,
                    Office.Config.AppConfig.Current.WorkerSaveVerifyMaxHashMb);
                document.Save();
                outcome.Saved = true;
                outcome.SaveSkippedReason = string.Empty;
                // 刷新缓存磁盘快照，避免下次作业把本次保存误判为外部改动而重开。
                WorkerResourceCache.RefreshDiskStamp(ParallelToolCatalog.Word, item.FilePath);
                ApplySaveVerification(item.FilePath, before, outcome, out _);
            }
            catch (Exception ex)
            {
                outcome.Saved = false;
                outcome.SaveSkippedReason = "save_failed";
                Console.Error.WriteLine("[parallel] 失败后保存 Word 文档失败：" + ex.Message);
            }
        }

        private static void SaveOnFailureIfRequested(
            OfficeWorkItem item,
            PowerPoint.Presentation presentation,
            ParallelJobOutcome outcome)
        {
            if (!ShouldSaveOnFailure(item, outcome, ParallelToolCatalog.Ppt) || presentation == null)
            {
                return;
            }
            try
            {
                FileIntegritySnapshot before = FileIntegrityVerifier.Capture(
                    item.FilePath,
                    Office.Config.AppConfig.Current.WorkerSaveVerifyMaxHashMb);
                presentation.Save();
                outcome.Saved = true;
                outcome.SaveSkippedReason = string.Empty;
                // 刷新缓存磁盘快照，避免下次作业把本次保存误判为外部改动而重开。
                WorkerResourceCache.RefreshDiskStamp(ParallelToolCatalog.Ppt, item.FilePath);
                ApplySaveVerification(item.FilePath, before, outcome, out _);
            }
            catch (Exception ex)
            {
                outcome.Saved = false;
                outcome.SaveSkippedReason = "save_failed";
                Console.Error.WriteLine("[parallel] 失败后保存 PowerPoint 演示文稿失败：" + ex.Message);
            }
        }

        private static bool ShouldSaveOnFailure(
            OfficeWorkItem item,
            ParallelJobOutcome outcome,
            string appType)
        {
            if (item == null || outcome == null)
            {
                return false;
            }
            if (!string.Equals(item.SavePolicy, ParallelToolCatalog.SavePolicySave, StringComparison.Ordinal))
            {
                return false;
            }
            if (outcome.Saved)
            {
                return false;
            }
            if (outcome.OpenedReadOnly || IsItemReadOnly(item, appType))
            {
                outcome.Saved = false;
                outcome.SaveSkippedReason = "opened_read_only";
                return false;
            }
            return true;
        }

        private static OperationResult InvokeTool(OfficeWorkItem item, OfficeApp application)
        {
            JObject arguments = item.Args == null ? new JObject() : (JObject)item.Args.DeepClone();
            return InvokeTool(item.ToolName, arguments, application);
        }

        private static OperationResult InvokeTool(
            string toolName,
            JObject arguments,
            OfficeApp application)
        {
            Func<string, JObject, ToolResult> invoker = ParallelDispatcher.ToolInvoker;
            if (invoker == null)
            {
                return OperationResult.Failed(
                    OfficeErrorCode.INTERNAL_ERROR,
                    "并行调度器未装配工具执行委托（Program 尚未注入 ParallelDispatcher.ToolInvoker），作业未执行。");
            }

            ToolResult toolResult;
            try
            {
                toolResult = invoker(toolName, arguments == null ? new JObject() : arguments);
            }
            catch (Exception ex)
            {
                return OfficeErrorMapper.ToOperationResult(
                    ex,
                    application,
                    "工具在池内实例上抛出未捕获异常；关闭实例可能丢弃未保存改动。");
            }
            return FromToolResult(toolResult, application);
        }

        private static OperationResult FromToolResult(ToolResult toolResult, OfficeApp application)
        {
            if (toolResult == null)
            {
                return OperationResult.Failed(
                    OfficeErrorCode.INTERNAL_ERROR,
                    "工具没有返回结果（执行器内部缺陷）。");
            }

            if (toolResult.Success)
            {
                return OperationResult.Succeed(toolResult.Message, toolResult.Data);
            }

            string errorCode = string.IsNullOrWhiteSpace(toolResult.ErrorCode)
                ? OfficeErrorMapper.ToCode(OfficeErrorCode.INTERNAL_ERROR)
                : toolResult.ErrorCode;
            OperationResult failure = OperationResult.Failed(
                errorCode,
                toolResult.Message,
                toolResult.Recoverable,
                null);
            failure.Data = toolResult.Data == null ? null : (JObject)toolResult.Data.DeepClone();
            failure.Diagnostic = toolResult.Diagnostic ?? string.Empty;
            return failure;
        }

        private static bool ApplySaveVerification(
            string filePath,
            FileIntegritySnapshot before,
            ParallelJobOutcome outcome,
            out string note)
        {
            FileIntegritySnapshot after = FileIntegrityVerifier.Capture(
                filePath,
                Office.Config.AppConfig.Current.WorkerSaveVerifyMaxHashMb);
            bool changedOnDisk;
            bool verified = FileIntegrityVerifier.Verify(before, after, out changedOnDisk, out note);
            outcome.SaveVerified = verified;
            outcome.SaveChangedOnDisk = changedOnDisk;
            outcome.SaveVerificationNote = note ?? string.Empty;
            outcome.SaveBeforeHash = before == null ? string.Empty : (before.Sha256 ?? string.Empty);
            outcome.SaveAfterHash = after == null ? string.Empty : (after.Sha256 ?? string.Empty);
            outcome.SaveBeforeLength = before == null ? 0 : before.Length;
            outcome.SaveAfterLength = after == null ? 0 : after.Length;
            outcome.SaveBeforeLastWriteUtc = before == null || before.LastWriteUtc == DateTime.MinValue
                ? string.Empty
                : before.LastWriteUtc.ToString("o");
            outcome.SaveAfterLastWriteUtc = after == null || after.LastWriteUtc == DateTime.MinValue
                ? string.Empty
                : after.LastWriteUtc.ToString("o");
            return verified;
        }

        private static void AttachToolDataToSaveFailure(OperationResult failure, OperationResult toolResult)
        {
            if (failure == null || toolResult == null)
            {
                return;
            }

            JObject data = failure.Data == null ? new JObject() : (JObject)failure.Data.DeepClone();
            data["toolSucceeded"] = true;
            if (toolResult.Data != null && toolResult.Data.HasValues)
            {
                data["toolData"] = toolResult.Data.DeepClone();
            }
            failure.Data = data;
        }

        private static ParallelJobOutcome FailureOutcome(OfficeErrorCode code, string message)
        {
            ParallelJobOutcome outcome = new ParallelJobOutcome();
            outcome.Result = OperationResult.Failed(code, message);
            return outcome;
        }
    }
}
