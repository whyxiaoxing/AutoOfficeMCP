using System;
using Newtonsoft.Json.Linq;
using Office;
using Office.Contracts;

namespace AutoOfficeMCP.Common
{
    /// <summary>
    /// Common 结果工厂：统一把 OperationResult / 错误码转成协议层 ToolResult，
    /// 并给成功结果附加可选的图片字节。
    /// </summary>
    internal static class CommonResults
    {
        public static ToolResult FromOperation(OperationResult result)
        {
            if (result == null)
            {
                return ToolResult.Fail("INTERNAL_ERROR", "Common 执行器未返回操作结果。", false);
            }

            ToolResult toolResult = result.ToToolResult();
            if (!toolResult.Success)
            {
                // MCP content 只有 text；在 Data 中显式保留稳定错误码，便于客户端精确分支。
                if (toolResult.Data == null)
                {
                    toolResult.Data = new JObject();
                }
                toolResult.Data["errorCode"] = toolResult.ErrorCode ?? string.Empty;
            }
            return toolResult;
        }

        public static ToolResult FromOperation(OperationResult result, byte[] imageBytes)
        {
            ToolResult toolResult = FromOperation(result);
            if (toolResult.Success && imageBytes != null && imageBytes.Length > 0)
            {
                toolResult.ImageBytes = imageBytes;
            }
            return toolResult;
        }

        public static ToolResult Fail(OfficeErrorCode code, string message)
        {
            return FromOperation(OperationResult.Failed(code, message));
        }

        public static ToolResult Fail(OfficeErrorCode code, string message, bool recoverable)
        {
            return FromOperation(OperationResult.Failed(
                OfficeErrorMapper.ToCode(code),
                message,
                recoverable,
                null));
        }

        public static ToolResult AppNotRunning(string app, string detail)
        {
            string displayName = CommonOfficeAccess.GetDisplayName(app);
            string message = "未找到运行中的 " + displayName + "，且本工具不会自动启动 Office。";
            if (!string.IsNullOrWhiteSpace(detail))
            {
                message = message + " " + detail.Trim();
            }
            return Fail(OfficeErrorCode.APP_NOT_RUNNING, message);
        }

        public static ToolResult DocumentNotFound(string target, string detail)
        {
            string subject = string.IsNullOrWhiteSpace(target) ? "活动文档" : "文档「" + target.Trim() + "」";
            string message = "未找到" + subject + "。请先用 office_list_documents 查看已打开文档，或打开目标文档后重试。";
            if (!string.IsNullOrWhiteSpace(detail))
            {
                message = message + " " + detail.Trim();
            }
            return Fail(OfficeErrorCode.DOC_NOT_OPEN, message);
        }

        public static ToolResult InvalidParameters(string message)
        {
            return Fail(OfficeErrorCode.INVALID_PARAMS, message);
        }
    }
}
