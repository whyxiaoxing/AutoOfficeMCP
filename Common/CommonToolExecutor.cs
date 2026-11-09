using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using Office;
using Office.Contracts;

namespace AutoOfficeMCP.Common
{
    /// <summary>
    /// T06-Common 跨应用执行器。AppType 固定为 common，CanExecute 只认本类工具名集合。
    /// office_list_documents 走本地同步路由；office_batch 实现 IAsyncToolExecutor，
    /// 由协议线程 await CommonBatchService 投递 worker，Common 层不执行 COM。
    /// </summary>
    public sealed class CommonToolExecutor : IToolExecutor, IAsyncToolExecutor
    {
        private static readonly Dictionary<string, Func<JObject, ToolResult>> Handlers =
            new Dictionary<string, Func<JObject, ToolResult>>(StringComparer.Ordinal)
            {
                { CommonToolNames.ListDocuments, CommonDocumentService.ListDocuments }
            };

        public string AppType
        {
            get { return "common"; }
        }

        public bool CanExecute(string toolName)
        {
            return CommonToolNames.Contains(toolName);
        }

        public ToolResult Execute(string toolName, JObject arguments)
        {
            if (!CanExecute(toolName))
            {
                return ToolResult.Fail(
                    OfficeErrorMapper.ToCode(OfficeErrorCode.INVALID_PARAMS),
                    "Common 执行器不支持工具「" + (toolName ?? string.Empty) + "」。",
                    false);
            }

            Func<JObject, ToolResult> handler;
            if (!Handlers.TryGetValue(toolName.Trim(), out handler))
            {
                Console.Error.WriteLine("Common 执行器缺少处理器：" + toolName);
                return ToolResult.Fail(
                    OfficeErrorMapper.ToCode(OfficeErrorCode.INTERNAL_ERROR),
                    "Common 执行器没有为工具「" + toolName + "」注册处理器。",
                    false);
            }

            JObject safeArguments = arguments ?? new JObject();
            try
            {
                ToolResult result = handler(safeArguments);
                if (result == null)
                {
                    return ToolResult.Fail(
                        OfficeErrorMapper.ToCode(OfficeErrorCode.INTERNAL_ERROR),
                        "Common 工具「" + toolName + "」未返回结果。",
                        false);
                }
                return result;
            }
            catch (OfficeComException ex)
            {
                Console.Error.WriteLine("Common 工具 " + toolName + " 抛出 OfficeComException。" +
                                        Environment.NewLine + ex);
                ToolResult failure = ToolResult.Fail(
                    OfficeErrorMapper.ToCode(ex.Code),
                    ex.Message,
                    ex.Recoverable);
                failure.Diagnostic = OfficeErrorMapper.FormatExceptionChain(ex);
                return failure;
            }
            catch (COMException ex)
            {
                Console.Error.WriteLine("Common 工具 " + toolName + " 抛出 COMException。" +
                                        Environment.NewLine + ex);
                OfficeErrorCode code = OfficeErrorMapper.MapComException(ex);
                ToolResult failure = ToolResult.Fail(
                    OfficeErrorMapper.ToCode(code),
                    OfficeErrorMapper.GetUserMessage(code) + "（原始信息：" + ex.Message + "）",
                    OfficeErrorMapper.IsRecoverable(code));
                failure.Diagnostic = OfficeErrorMapper.FormatExceptionChain(ex);
                return failure;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Common 工具 " + toolName + " 抛出未捕获异常。" +
                                        Environment.NewLine + ex);
                ToolResult failure = ToolResult.Fail(
                    OfficeErrorMapper.ToCode(OfficeErrorCode.INTERNAL_ERROR),
                    "Common 工具执行异常：" + ex.Message,
                    false);
                failure.Diagnostic = OfficeErrorMapper.FormatExceptionChain(ex);
                return failure;
            }
        }

        /// <summary>
        /// office_batch 异步入口：协议线程 await 本方法，COM 由单个 worker 作业执行；
        /// 其余 common 工具（office_list_documents）仍走同步本地路由。
        /// </summary>
        public async Task<ToolResult> ExecuteAsync(string toolName, JObject arguments)
        {
            string normalized = string.IsNullOrWhiteSpace(toolName) ? string.Empty : toolName.Trim();
            if (string.Equals(normalized, CommonToolNames.Batch, StringComparison.Ordinal))
            {
                return await CommonBatchService.ExecuteAsync(arguments).ConfigureAwait(false);
            }
            return Execute(toolName, arguments);
        }
    }
}
