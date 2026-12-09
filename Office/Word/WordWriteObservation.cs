using System;
using System.Collections.Generic;
using Newtonsoft.Json.Linq;
using Word = Microsoft.Office.Interop.Word;

namespace Office.WordTools
{
    /// <summary>
    /// Word 写操作统一外壳：写前/写后文档指纹 + 真实 Observation。
    /// 成功必须由 Word 回读或明确副作用支撑；失败但文档已变化时只能上报 PARTIAL_APPLY。
    /// </summary>
    internal static class WordWriteObservation
    {
        public static OperationResult Run(
            Word.Application application,
            Word.Document document,
            string toolName,
            WordWriteTarget target,
            Func<WordWriteResult> action)
        {
            WordWriteTarget effectiveTarget = target ?? WordWriteTargets.None("Word 文档", "Word:Document");
            JObject beforeState = null;
            JObject afterState = null;
            WordWriteSession session = null;

            try
            {
                beforeState = WordDocumentState.Capture(application, document);

                session = WordWriteSession.Start(application);

                WordWriteResult result = null;
                Exception actionException = null;
                try
                {
                    result = action == null ? null : action();
                }
                catch (Exception ex)
                {
                    actionException = ex;
                }

                afterState = WordDocumentState.Capture(application, document);

                bool changed = DetermineChanged(result, beforeState, afterState);
                if (result == null && actionException == null)
                {
                    actionException = new InvalidOperationException("Word 写处理器未返回结果（执行器内部缺陷）。");
                }

                if (actionException != null)
                {
                    result = WordWriteResult.Fail(
                        OfficeErrorMapper.MapException(actionException, OfficeApp.Word),
                        OfficeErrorMapper.DescribeException(actionException, OfficeApp.Word),
                        null,
                        changed);
                }

                Observation observation = Observation.Create(
                    "write",
                    BuildObservationSummary(effectiveTarget, result, changed),
                    changed);
                AddTargetRefs(observation, effectiveTarget, result);

                JObject data = result != null && result.Data != null
                    ? (JObject)result.Data.DeepClone()
                    : new JObject();
                data["targetRefs"] = BuildRefArray(observation.TargetRefs);

                if (result == null)
                {
                    result = WordWriteResult.Fail(
                        OfficeErrorCode.INTERNAL_ERROR,
                        "Word 写处理器未返回结果。",
                        null,
                        changed);
                }

                if (result.Success)
                {
                    string successMessage = string.IsNullOrWhiteSpace(result.Message)
                        ? "Word 操作完成。"
                        : result.Message;
                    if (!changed)
                    {
                        successMessage = successMessage +
                                         "（写后观察未检测到文档内容或目标格式变化；目标可能已经是该状态）";
                    }
                    return OperationResult.Succeed(successMessage, data, observation);
                }

                string failureMessage = string.IsNullOrWhiteSpace(result.Message)
                    ? OfficeErrorMapper.GetUserMessage(result.ErrorCode)
                    : result.Message;
                OfficeErrorCode failureCode = result.ErrorCode == OfficeErrorCode.INTERNAL_ERROR &&
                                              actionException == null
                    ? OfficeErrorCode.INTERNAL_ERROR
                    : result.ErrorCode;

                if (changed)
                {
                    string rollback = "已检测到文档实际变化，未自动回放；请回读确认。原始失败：" + failureMessage + "。";
                    return OperationResult.PartialApplied(rollback, observation, data);
                }

                return OperationResult.Failed(failureCode, failureMessage, observation, data, null);
            }
            catch (Exception ex)
            {
                return OfficeErrorMapper.ToOperationResult(ex, OfficeApp.Word);
            }
            finally
            {
                if (session != null)
                {
                    session.Dispose();
                }
            }
        }

        private static bool DetermineChanged(
            WordWriteResult result,
            JObject beforeState,
            JObject afterState)
        {
            bool observed = WordDocumentState.HasChanged(beforeState, afterState);
            if (result != null && result.Changed.HasValue)
            {
                if (result.Changed.Value)
                {
                    return true;
                }

                // 处理器明确回读为“未改变”时，只接受文档内容/结构的变化，
                // 排除 Find/Select 造成的纯选区位移（否则未命中的替换会假报 changed=true）。
                return WordDocumentState.HasContentChanged(beforeState, afterState);
            }
            return observed;
        }

        private static string BuildObservationSummary(
            WordWriteTarget target,
            WordWriteResult result,
            bool changed)
        {
            string prefix = result != null && result.Success ? string.Empty : "未完成：";
            string message = result == null || string.IsNullOrWhiteSpace(result.Message)
                ? "Word 写操作"
                : result.Message;
            return prefix + message + "（目标：" + target.Label + "；changed=" +
                   (changed ? "true" : "false") + "）";
        }

        private static void AddTargetRefs(
            Observation observation,
            WordWriteTarget target,
            WordWriteResult result)
        {
            HashSet<string> seen = new HashSet<string>(StringComparer.Ordinal);
            if (target != null && target.TargetRefs != null)
            {
                foreach (string item in target.TargetRefs)
                {
                    if (seen.Add(item))
                    {
                        observation.AddTargetRef(item);
                    }
                }
            }
            if (result != null && result.TargetRefs != null)
            {
                foreach (string item in result.TargetRefs)
                {
                    if (seen.Add(item))
                    {
                        observation.AddTargetRef(item);
                    }
                }
            }
        }

        private static JArray BuildRefArray(List<string> refs)
        {
            JArray array = new JArray();
            if (refs == null)
            {
                return array;
            }
            foreach (string item in refs)
            {
                if (!string.IsNullOrWhiteSpace(item))
                {
                    array.Add(item);
                }
            }
            return array;
        }
    }
}
