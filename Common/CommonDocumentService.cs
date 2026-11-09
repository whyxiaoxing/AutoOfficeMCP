using System;
using System.Collections.Generic;
using System.Globalization;
using Newtonsoft.Json.Linq;
using Office;
using Office.Contracts;
using Office.Parallel;

namespace AutoOfficeMCP.Common
{
    /// <summary>
    /// Common 文档查询：活动 worker/文档列表。
    ///
    /// 统一执行模型下没有跨调用持久打开的文档，也没有可读取的实时 Document.Saved；
    /// 因此本类只读取 ParallelDispatcher 的活动作业表，不执行任何 Office COM，
    /// 并彻底移除 saved/unsaved 字段。保存结果由作业响应 data.parallel 与文件完整性校验给出。
    /// </summary>
    internal static class CommonDocumentService
    {
        public static ToolResult ListDocuments(JObject arguments)
        {
            JArray documents = ParallelDispatcher.Instance.GetActiveJobs();
            HashSet<int> activeProcessIds = new HashSet<int>();
            int runningCount = 0;
            int closingCount = 0;
            int exitedCount = 0;

            foreach (JToken token in documents)
            {
                JObject document = token as JObject;
                if (document == null)
                {
                    continue;
                }

                string status = document.Value<string>("status") ?? string.Empty;
                if (string.Equals(status, "running", StringComparison.Ordinal))
                {
                    runningCount++;
                }
                else if (string.Equals(status, "closing", StringComparison.Ordinal))
                {
                    closingCount++;
                }
                else if (string.Equals(status, "exited", StringComparison.Ordinal))
                {
                    exitedCount++;
                }

                int processId = document.Value<int?>("processId") ?? 0;
                if (processId > 0 && !string.Equals(status, "exited", StringComparison.Ordinal))
                {
                    activeProcessIds.Add(processId);
                }
            }

            JObject data = new JObject();
            data["documents"] = documents;
            data["documentCount"] = documents.Count;
            data["runningCount"] = runningCount;
            data["closingCount"] = closingCount;
            data["exitedCount"] = exitedCount;
            data["activeWorkerProcessCount"] = activeProcessIds.Count;
            data["note"] = "数据源为并行调度器的活动作业表，不读取 Office COM；" +
                           "status=exited 的条目保留 30 秒后移除。" +
                           "保存结果见工具响应的 data.parallel（savePolicy/saved/文件校验），" +
                           "本列表不提供 saved/unsaved 字段。";

            string message;
            if (documents.Count == 0)
            {
                message = "当前没有活动 worker/文档作业。";
            }
            else
            {
                message = "活动 worker/文档作业 " + documents.Count.ToString(CultureInfo.InvariantCulture) + " 个" +
                          "（running " + runningCount.ToString(CultureInfo.InvariantCulture) +
                          "，closing " + closingCount.ToString(CultureInfo.InvariantCulture) +
                          "，exited tombstone " + exitedCount.ToString(CultureInfo.InvariantCulture) +
                          "）；活动 worker 进程 " + activeProcessIds.Count.ToString(CultureInfo.InvariantCulture) + " 个。";
            }

            Observation observation = Observation.Create("read", message, false);
            OperationResult result = OperationResult.Succeed(message, data, observation);
            return CommonResults.FromOperation(result);
        }
    }
}
