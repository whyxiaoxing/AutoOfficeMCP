using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using Office;
using Office.Config;
using Office.Contracts;
using Office.Parallel;

namespace AutoOfficeMCP.Common
{
    /// <summary>
    /// office_batch 入口：解析单个 file、必填 savePolicy、可选 app 与命令列表，
    /// 构造单个 OfficeWorkItem 交给 ParallelDispatcher；协议线程只 await，不执行 COM。
    /// 同一文件的全部命令进入同一个 worker 作业（一次 Open、顺序执行、一次 Close）。
    /// </summary>
    internal static class CommonBatchService
    {
        private const int MaxCommands = 50;

        /// <summary>
        /// office_batch 的异步入口：协议线程 await 本方法，COM 由单个 worker 作业执行。
        /// </summary>
        public static async Task<ToolResult> ExecuteAsync(JObject arguments)
        {
            if (arguments == null)
            {
                return CommonResults.InvalidParameters(
                    "office_batch 需要 file、savePolicy 与 commands 数组。");
            }

            string file;
            string fileError;
            if (!TryReadSingleFile(arguments, out file, out fileError))
            {
                return CommonResults.InvalidParameters(fileError);
            }

            string savePolicy;
            string savePolicyError;
            if (!TryReadSavePolicy(arguments, out savePolicy, out savePolicyError))
            {
                return CommonResults.InvalidParameters(savePolicyError);
            }

            string appType;
            string appError;
            if (!TryResolveAppType(arguments, file, out appType, out appError))
            {
                return CommonResults.InvalidParameters(appError);
            }

            string fullPath;
            string pathError;
            if (!WorkspacePathResolver.TryResolveDocument(appType, file, out fullPath, out pathError))
            {
                return CommonResults.InvalidParameters(
                    "file 必须是纯文件名、工作目录内相对子路径或本机绝对路径，且扩展名与 app=" +
                    appType + " 匹配：" + pathError);
            }
            if (!File.Exists(fullPath))
            {
                return CommonResults.Fail(
                    OfficeErrorCode.FILE_NOT_FOUND,
                    "文件不存在或路径不可访问：" + fullPath);
            }

            List<OfficeBatchCommand> commands;
            bool allReadOnly;
            string commandsError;
            if (!TryParseCommands(arguments, appType, out commands, out allReadOnly, out commandsError))
            {
                return CommonResults.InvalidParameters(commandsError);
            }

            // 全只读批次没有可保存的写操作，显式 save 属于矛盾请求，入口直接拒绝。
            if (allReadOnly
                && string.Equals(savePolicy, ParallelToolCatalog.SavePolicySave, StringComparison.Ordinal))
            {
                return CommonResults.InvalidParameters(
                    "本批次全部为只读命令，savePolicy 必须为 none；显式传 save 不会产生可保存的写入，已拒绝。");
            }

            OfficeWorkItem item = new OfficeWorkItem();
            item.AppType = appType;
            item.FilePath = fullPath;
            item.SavePolicy = savePolicy;
            item.ReadOnly = allReadOnly;
            item.OpenMode = ParallelToolCatalog.OpenModeOpen;
            item.Commands = commands;

            OperationResult operation = await ParallelDispatcher.Instance.Submit(item).ConfigureAwait(false);
            return CommonResults.FromOperation(operation);
        }

        /// <summary>file 必填，且只能是一个字符串路径。</summary>
        private static bool TryReadSingleFile(JObject arguments, out string file, out string error)
        {
            file = string.Empty;
            error = string.Empty;

            JToken token = arguments["file"];
            if (token == null || token.Type == JTokenType.Null || token.Type == JTokenType.Undefined)
            {
                error = "file 必填：office_batch 一次只能处理一个文件，请传入已存在的文件路径。";
                return false;
            }
            if (token.Type == JTokenType.Array)
            {
                error = "file 只能是单个文件路径，不支持数组或多文件；多文件请使用 office_batch_files。";
                return false;
            }
            if (token.Type != JTokenType.String)
            {
                error = "file 必须是字符串形式的单个文件路径。";
                return false;
            }

            string value = (token.Value<string>() ?? string.Empty).Trim();
            if (value.Length == 0)
            {
                error = "file 必填：office_batch 一次只能处理一个文件，请传入已存在的文件路径。";
                return false;
            }

            file = value;
            return true;
        }

        /// <summary>savePolicy 必填，且必须是 none 或 save。</summary>
        private static bool TryReadSavePolicy(JObject arguments, out string savePolicy, out string error)
        {
            savePolicy = string.Empty;
            error = string.Empty;

            JToken token = arguments["savePolicy"];
            if (token == null || token.Type != JTokenType.String)
            {
                error = "savePolicy 必填，只允许 none 或 save。";
                return false;
            }

            string value = (token.Value<string>() ?? string.Empty).Trim();
            if (value.Length == 0)
            {
                error = "savePolicy 必填，只允许 none 或 save。";
                return false;
            }

            string normalized = ParallelToolCatalog.NormalizeSavePolicy(value);
            if (normalized == null)
            {
                error = "savePolicy 只允许 none 或 save，收到「" + value + "」。";
                return false;
            }

            savePolicy = normalized;
            return true;
        }

        /// <summary>app 可选；缺省按扩展名推断：xlsx/xlsm→excel，docx/doc→word，pptx/ppt→ppt。</summary>
        private static bool TryResolveAppType(
            JObject arguments,
            string file,
            out string appType,
            out string error)
        {
            appType = string.Empty;
            error = string.Empty;

            JToken token = arguments["app"];
            if (token != null && token.Type != JTokenType.Null)
            {
                if (token.Type != JTokenType.String)
                {
                    error = "app 只允许 excel、word 或 ppt。";
                    return false;
                }

                string requested = (token.Value<string>() ?? string.Empty).Trim();
                if (requested.Length > 0)
                {
                    appType = ParallelToolCatalog.NormalizeApp(requested);
                    if (appType.Length == 0)
                    {
                        error = "app 只允许 excel、word 或 ppt，收到「" + requested + "」。";
                        return false;
                    }
                    return true;
                }
            }

            string extension = Path.GetExtension(file.Trim().Trim('"')).ToLowerInvariant();
            if (string.Equals(extension, ".xlsx", StringComparison.Ordinal)
                || string.Equals(extension, ".xlsm", StringComparison.Ordinal))
            {
                appType = ParallelToolCatalog.Excel;
                return true;
            }
            if (string.Equals(extension, ".docx", StringComparison.Ordinal)
                || string.Equals(extension, ".doc", StringComparison.Ordinal))
            {
                appType = ParallelToolCatalog.Word;
                return true;
            }
            if (string.Equals(extension, ".pptx", StringComparison.Ordinal)
                || string.Equals(extension, ".ppt", StringComparison.Ordinal))
            {
                appType = ParallelToolCatalog.Ppt;
                return true;
            }

            error = "无法从 file 扩展名「" + extension + "」推断 app，请显式传 app=excel|word|ppt。";
            return false;
        }

        /// <summary>
        /// 解析并校验命令列表：前缀必须与 appType 一致，禁止 toolManaged 工具，
        /// arguments 不允许重复携带 file/savePolicy/readOnly/openMode。
        /// </summary>
        private static bool TryParseCommands(
            JObject arguments,
            string appType,
            out List<OfficeBatchCommand> commands,
            out bool allReadOnly,
            out string error)
        {
            commands = new List<OfficeBatchCommand>();
            allReadOnly = true;
            error = string.Empty;

            JArray rawCommands = arguments["commands"] as JArray;
            if (rawCommands == null)
            {
                error = "commands 必须是数组，元素形状为 {\"tool\":\"...\",\"arguments\":{...}}。";
                return false;
            }
            if (rawCommands.Count == 0)
            {
                error = "commands 不能为空。";
                return false;
            }
            if (rawCommands.Count > MaxCommands)
            {
                error = "commands 最多 " + MaxCommands.ToString(CultureInfo.InvariantCulture) +
                        " 项，请拆分批次。";
                return false;
            }

            for (int index = 0; index < rawCommands.Count; index++)
            {
                JObject rawCommand = rawCommands[index] as JObject;
                if (rawCommand == null)
                {
                    error = "commands[" + FormatIndex(index) + "] 必须是对象。";
                    return false;
                }

                JToken toolToken = rawCommand["tool"];
                string toolName = toolToken != null && toolToken.Type == JTokenType.String
                    ? (toolToken.Value<string>() ?? string.Empty).Trim()
                    : string.Empty;
                if (toolName.Length == 0)
                {
                    error = "commands[" + FormatIndex(index) + "].tool 必须是非空字符串。";
                    return false;
                }
                if (string.Equals(toolName, CommonToolNames.Batch, StringComparison.OrdinalIgnoreCase))
                {
                    error = "office_batch 不允许递归调用自身。";
                    return false;
                }
                if (!ParallelToolCatalog.IsToolForApp(appType, toolName))
                {
                    error = "commands[" + FormatIndex(index) + "].tool「" + toolName +
                            "」与 app=" + appType + " 不匹配（工具名前缀必须为 " + appType + "_）。";
                    return false;
                }
                if (ParallelToolCatalog.ToolManagedTools.Contains(toolName))
                {
                    error = "commands[" + FormatIndex(index) + "].tool 不允许使用 toolManaged 工具「" +
                            toolName + "」；创建/对比请使用单工具调用。";
                    return false;
                }

                JToken argumentsToken = rawCommand["arguments"];
                JObject commandArguments = new JObject();
                if (argumentsToken != null && argumentsToken.Type != JTokenType.Null)
                {
                    JObject parsedArguments = argumentsToken as JObject;
                    if (parsedArguments == null)
                    {
                        error = "commands[" + FormatIndex(index) + "].arguments 必须是 JSON 对象。";
                        return false;
                    }
                    commandArguments = (JObject)parsedArguments.DeepClone();
                }

                string forbiddenField;
                if (TryFindForbiddenArgument(commandArguments, out forbiddenField))
                {
                    error = "commands[" + FormatIndex(index) + "].arguments 不允许包含「" + forbiddenField +
                            "」；file/savePolicy/readOnly/openMode 由 office_batch 入口统一提供。";
                    return false;
                }

                OfficeBatchCommand command = new OfficeBatchCommand();
                command.Index = index;
                command.Tool = toolName;
                command.Arguments = commandArguments;
                commands.Add(command);

                if (!ParallelToolCatalog.IsReadOnlyTool(appType, toolName))
                {
                    allReadOnly = false;
                }
            }

            return true;
        }

        private static bool TryFindForbiddenArgument(JObject arguments, out string field)
        {
            field = string.Empty;
            if (arguments == null)
            {
                return false;
            }
            if (arguments.ContainsKey("file"))
            {
                field = "file";
                return true;
            }
            if (arguments.ContainsKey("savePolicy"))
            {
                field = "savePolicy";
                return true;
            }
            if (arguments.ContainsKey("readOnly"))
            {
                field = "readOnly";
                return true;
            }
            if (arguments.ContainsKey("openMode"))
            {
                field = "openMode";
                return true;
            }
            return false;
        }

        private static string FormatIndex(int index)
        {
            return index.ToString(CultureInfo.InvariantCulture);
        }
    }
}
