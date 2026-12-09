using System;
using System.Collections.Generic;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace Office.Parallel
{
    /// <summary>Gateway → worker 的单作业请求（一行 JSON）。</summary>
    public sealed class WorkerJobRequest
    {
        [JsonProperty("type")]
        public string Type { get; set; }

        [JsonProperty("jobId")]
        public string JobId { get; set; }

        [JsonProperty("userId")]
        public string UserId { get; set; }

        [JsonProperty("app")]
        public string App { get; set; }

        [JsonProperty("tool")]
        public string Tool { get; set; }

        [JsonProperty("file")]
        public string File { get; set; }

        [JsonProperty("arguments")]
        public JObject Arguments { get; set; }

        [JsonProperty("savePolicy")]
        public string SavePolicy { get; set; }

        /// <summary>null 表示按工具类型推导；true 只读打开，false 可写打开。</summary>
        [JsonProperty("readOnly")]
        public bool? ReadOnly { get; set; }

        /// <summary>open（worker 预打开 file）或 toolManaged（工具自行管理文档）。</summary>
        [JsonProperty("openMode")]
        public string OpenMode { get; set; }

        /// <summary>office_batch 的命令列表；单工具作业为 null。</summary>
        [JsonProperty("commands")]
        public List<OfficeBatchCommand> Commands { get; set; }

        [JsonProperty("timeoutSec")]
        public int TimeoutSec { get; set; }

        [JsonProperty("affinityKey")]
        public string AffinityKey { get; set; }

        [JsonProperty("priority")]
        public int Priority { get; set; }

        [JsonProperty("idempotencyKey")]
        public string IdempotencyKey { get; set; }

        public WorkerJobRequest()
        {
            Type = "job";
            JobId = string.Empty;
            UserId = string.Empty;
            App = string.Empty;
            Tool = string.Empty;
            File = string.Empty;
            Arguments = new JObject();
            SavePolicy = "none";
            ReadOnly = null;
            OpenMode = ParallelToolCatalog.OpenModeOpen;
            Commands = null;
            AffinityKey = string.Empty;
            IdempotencyKey = string.Empty;
        }
    }

    /// <summary>worker → Gateway 的作业结果（一行 JSON）。</summary>
    public sealed class WorkerJobResponse
    {
        [JsonProperty("type")]
        public string Type { get; set; }

        [JsonProperty("jobId")]
        public string JobId { get; set; }

        [JsonProperty("success")]
        public bool Success { get; set; }

        [JsonProperty("errorCode")]
        public string ErrorCode { get; set; }

        [JsonProperty("message")]
        public string Message { get; set; }

        [JsonProperty("recoverable")]
        public bool Recoverable { get; set; }

        [JsonProperty("data")]
        public JObject Data { get; set; }

        [JsonProperty("observation")]
        public JObject Observation { get; set; }

        [JsonProperty("rollbackNote")]
        public string RollbackNote { get; set; }

        /// <summary>内部诊断（异常链与堆栈）；只用于 Gateway 写入 stderr，不返回客户端。</summary>
        [JsonProperty("diagnostic")]
        public string Diagnostic { get; set; }

        [JsonProperty("saved")]
        public bool Saved { get; set; }

        [JsonProperty("openedReadOnly")]
        public bool OpenedReadOnly { get; set; }

        /// <summary>本次作业是否新建并拥有 Office 实例；false 表示附着用户实例，绝不 Quit。</summary>
        [JsonProperty("applicationOwned")]
        public bool ApplicationOwned { get; set; }

        /// <summary>创建 Application 或首次轻量调用失败；调度器据此为本次作业重试一个新 worker。</summary>
        [JsonProperty("applicationStartupFailed")]
        public bool ApplicationStartupFailed { get; set; }

        /// <summary>本次作业使用的 Office 进程 PID（仅 ApplicationOwned=true 时可用于强制清理）。</summary>
        [JsonProperty("officePid")]
        public int OfficePid { get; set; }

        [JsonProperty("saveSkippedReason")]
        public string SaveSkippedReason { get; set; }

        [JsonProperty("saveVerified")]
        public bool SaveVerified { get; set; }

        [JsonProperty("saveVerificationNote")]
        public string SaveVerificationNote { get; set; }

        [JsonProperty("saveChangedOnDisk")]
        public bool SaveChangedOnDisk { get; set; }

        [JsonProperty("saveBeforeHash")]
        public string SaveBeforeHash { get; set; }

        [JsonProperty("saveAfterHash")]
        public string SaveAfterHash { get; set; }

        [JsonProperty("saveBeforeLength")]
        public long SaveBeforeLength { get; set; }

        [JsonProperty("saveAfterLength")]
        public long SaveAfterLength { get; set; }

        [JsonProperty("saveBeforeLastWriteUtc")]
        public string SaveBeforeLastWriteUtc { get; set; }

        [JsonProperty("saveAfterLastWriteUtc")]
        public string SaveAfterLastWriteUtc { get; set; }

        public WorkerJobResponse()
        {
            Type = "result";
            JobId = string.Empty;
            ErrorCode = string.Empty;
            Message = string.Empty;
            Recoverable = true;
            Diagnostic = string.Empty;
            SaveSkippedReason = string.Empty;
            SaveVerificationNote = string.Empty;
            SaveBeforeHash = string.Empty;
            SaveAfterHash = string.Empty;
            SaveBeforeLastWriteUtc = string.Empty;
            SaveAfterLastWriteUtc = string.Empty;
        }
    }

    /// <summary>ready/heartbeat/shutdown/error 控制消息。</summary>
    public sealed class WorkerControlMessage
    {
        [JsonProperty("type")]
        public string Type { get; set; }

        [JsonProperty("jobId")]
        public string JobId { get; set; }

        [JsonProperty("message")]
        public string Message { get; set; }

        [JsonProperty("userId")]
        public string UserId { get; set; }

        [JsonProperty("app")]
        public string App { get; set; }

        [JsonProperty("officePid")]
        public int OfficePid { get; set; }

        /// <summary>officePid 是否为 worker 自建实例；true 时网关才允许在作业超时后强杀。</summary>
        [JsonProperty("applicationOwned")]
        public bool ApplicationOwned { get; set; }

        [JsonProperty("timestampUtc")]
        public string TimestampUtc { get; set; }

        public WorkerControlMessage()
        {
            Type = string.Empty;
            JobId = string.Empty;
            Message = string.Empty;
            UserId = string.Empty;
            App = string.Empty;
            OfficePid = 0;
            ApplicationOwned = false;
            TimestampUtc = string.Empty;
        }
    }

    public static class WorkerProtocol
    {
        public static string Serialize(object value)
        {
            return JsonConvert.SerializeObject(value, Formatting.None);
        }

        public static WorkerJobRequest DeserializeRequest(string line)
        {
            return JsonConvert.DeserializeObject<WorkerJobRequest>(line);
        }

        public static WorkerJobResponse DeserializeResponse(string line)
        {
            return JsonConvert.DeserializeObject<WorkerJobResponse>(line);
        }

        public static WorkerControlMessage DeserializeControl(string line)
        {
            return JsonConvert.DeserializeObject<WorkerControlMessage>(line);
        }

        public static string GetMessageType(string line)
        {
            if (string.IsNullOrWhiteSpace(line))
            {
                return string.Empty;
            }
            try
            {
                JObject root = JObject.Parse(line);
                return root.Value<string>("type") ?? string.Empty;
            }
            catch (Exception)
            {
                return string.Empty;
            }
        }
    }
}
