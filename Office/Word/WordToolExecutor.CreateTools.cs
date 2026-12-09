using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Newtonsoft.Json.Linq;
using Office.Config;
using Word = Microsoft.Office.Interop.Word;

namespace Office.WordTools
{
    /// <summary>
    /// word_create_document（TODO #9：创建能力包含 VBA 文档）。
    /// toolManaged：从零新建文档（.docx/.docm，走 wordTemplatePath 模板），
    /// 可写初始 content，可选 vbaCode 注入（经 document.VBProject——2026-12-02 修复后的绑定路径），
    /// SaveAs2 后自行关闭；宏格式 wdFormatXMLDocumentMacroEnabled=13。
    /// </summary>
    public sealed partial class WordToolExecutor
    {
        private const int WdFormatXmlDocumentCreate = 12;
        private const int WdFormatXmlDocumentMacroEnabledCreate = 13;
        private const int WdFormatDocumentCreate = 0;
        private const int VbextCtStdModuleWordCreate = 1;

        private static readonly Regex WordCreateProcedureRegex = new Regex(
            @"^\s*(?:(?:Public|Private)\s+)?(?:Sub|Function)\s+([A-Za-z_][A-Za-z0-9_]*)",
            RegexOptions.Multiline | RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private void RegisterCreateHandlers(
            Dictionary<string, Func<Word.Application, JObject, OperationResult>> handlers)
        {
            handlers.Add(WordToolNames.CreateDocument, ExecuteCreateDocument);
        }

        private static OperationResult ExecuteCreateDocument(
            Word.Application application,
            JObject arguments)
        {
            WordArguments args = new WordArguments(arguments);
            string rawPath = (args.GetOptionalString("path", string.Empty) ??
                              args.GetOptionalString("filePath", string.Empty) ?? string.Empty).Trim();
            if (rawPath.Length == 0)
            {
                rawPath = (args.GetOptionalString("file", string.Empty) ??
                           args.GetOptionalString("saveAs", string.Empty) ?? string.Empty).Trim();
            }
            if (rawPath.Length == 0)
            {
                return OperationResult.Failed(OfficeErrorCode.INVALID_PARAMS, "缺少 path/filePath 参数。");
            }
            string fullPath;
            string pathError;
            if (!WorkspacePathResolver.TryResolve(rawPath, out fullPath, out pathError))
            {
                return OperationResult.Failed(OfficeErrorCode.INVALID_PARAMS, pathError);
            }

            int fileFormat;
            string extension = System.IO.Path.GetExtension(fullPath).ToLowerInvariant();
            if (extension == ".docx")
            {
                fileFormat = WdFormatXmlDocumentCreate;
            }
            else if (extension == ".docm")
            {
                fileFormat = WdFormatXmlDocumentMacroEnabledCreate;
            }
            else if (extension == ".doc")
            {
                fileFormat = WdFormatDocumentCreate;
            }
            else
            {
                return OperationResult.Failed(
                    OfficeErrorCode.INVALID_PARAMS,
                    "新建文档只支持 .docx/.docm/.doc，收到：" + fullPath);
            }

            string vbaCode = args.GetOptionalString("vbaCode", null) ??
                             args.GetOptionalString("vba", null);
            bool hasVba = !string.IsNullOrWhiteSpace(vbaCode);
            if (hasVba)
            {
                // 写 VBA 即 VBA 能力：受 security.allowVba 门禁；不新增 confirm（2026-11-27 裁定）。
                OperationResult denied = SecurityGate.CreateDenial(SecurityRisk.Vba, "word_create_document");
                if (denied != null)
                {
                    return denied;
                }
                if (extension != ".docm")
                {
                    return OperationResult.Failed(
                        OfficeErrorCode.INVALID_PARAMS,
                        "vbaCode 只能保存到 .docm（宏格式）；.docx/.doc 会静默丢弃宏。请改用 .docm 扩展名。");
                }
            }

            bool overwrite = args.GetOptionalBool("overwrite", false);
            if (System.IO.File.Exists(fullPath) && !overwrite)
            {
                return OperationResult.Failed(
                    OfficeErrorCode.INVALID_PARAMS,
                    "目标文件已存在：" + fullPath + "。如需覆盖请传 overwrite=true。");
            }

            // 目标文件已在当前 Word 中打开（例如本 worker 缓存持有它）：
            // 直接 COM 附着复用该文档，不重复创建、不 SaveAs 覆盖。
            // 扩展点：将来若要强制覆盖，可在此处按业务需要先关闭该文档再继续。
            Word.Document alreadyOpen = TryAttachOpenDocument(application, fullPath);
            if (alreadyOpen != null)
            {
                JObject openData = new JObject();
                openData["path"] = fullPath;
                openData["created"] = false;
                openData["attached"] = true;
                openData["note"] = "目标文件已在 Word 中打开，已直接附着复用该文档（未重新创建、未覆盖）。";
                Observation openObservation = Observation.Create(
                    "create_document", "目标文档已打开，已附着复用：" + fullPath, false);
                openObservation.AddTargetRef("word:" + fullPath);
                return OperationResult.Succeed(
                    "目标文档已打开，已附着复用：" + fullPath,
                    openData,
                    openObservation);
            }
            string directory = System.IO.Path.GetDirectoryName(fullPath);
            if (!string.IsNullOrWhiteSpace(directory))
            {
                string directoryError;
                if (!WorkspacePathResolver.TryEnsureOutputDirectory(directory, out directoryError))
                {
                    return OperationResult.Failed(OfficeErrorCode.READ_ONLY, directoryError);
                }
            }

            string content = args.GetOptionalString("content", null);

            Word.Document created = null;
            bool vbaInjected = false;
            string moduleName = string.Empty;
            object componentsObject = null;
            object componentObject = null;
            try
            {
                created = WordTemplateFactory.CreateDocument(application);
                if (created == null)
                {
                    return OperationResult.Failed(OfficeErrorCode.INTERNAL_ERROR,
                        "Word 没有返回新建文档对象。");
                }

                if (!string.IsNullOrEmpty(content))
                {
                    Word.Range bodyRange = created.Content;
                    bodyRange.Text = content + "\r";
                    ComHelper.Release(bodyRange);
                }

                if (hasVba)
                {
                    OperationResult injectResult = InjectWordVbaModule(
                        created, vbaCode, out moduleName, out componentsObject, out componentObject);
                    if (injectResult != null)
                    {
                        return injectResult;
                    }
                    vbaInjected = true;
                }

                created.SaveAs2(fullPath, fileFormat);

                JObject data = new JObject();
                data["path"] = fullPath;
                data["format"] = extension;
                data["created"] = true;
                data["saved"] = true;
                data["contentLength"] = content == null ? 0 : content.Length;
                data["vbaInjected"] = vbaInjected;
                if (vbaInjected)
                {
                    data["vbaModule"] = moduleName;
                    data["vbaNote"] = "模块为创建期初始化代码，已随文件保存；如需执行一次性逻辑请在 Office 中手动运行或另用 VBA 工具。";
                }
                Observation observation = Observation.Create(
                    "create_document",
                    "已创建文档：" + fullPath + (vbaInjected ? "（含 VBA 模块 " + moduleName + "）" : string.Empty),
                    true);
                observation.AddTargetRef("word:" + fullPath);
                return OperationResult.Succeed(
                    "已创建文档：" + fullPath + (vbaInjected ? "，含 VBA 模块 " + moduleName + "。" : "。"),
                    data,
                    observation);
            }
            catch (COMException ex)
            {
                OfficeErrorCode errorCode = OfficeErrorMapper.MapException(ex, OfficeApp.Word);
                if (errorCode == OfficeErrorCode.VBA_DISABLED)
                {
                    return OperationResult.Failed(OfficeErrorCode.VBA_DISABLED,
                        "VBA 注入被拒绝：security.allowVba 已放行，但 Word 拒绝访问 VBA 工程。" +
                        "请在“文件 > 选项 > 信任中心 > 信任中心设置 > 宏设置”中启用" +
                        "“信任对 VBA 工程对象模型的访问”。原始信息：" + ex.Message);
                }
                return OperationResult.Failed(errorCode,
                    "创建文档失败：" + OfficeErrorMapper.DescribeException(ex, OfficeApp.Word));
            }
            finally
            {
                if (!vbaInjected && componentsObject != null && componentObject != null)
                {
                    try
                    {
                        dynamic components = componentsObject;
                        components.Remove(componentObject);
                    }
                    catch (Exception cleanupError)
                    {
                        Console.Error.WriteLine("[word_create] 删除 VBA 临时模块失败：" + cleanupError.Message);
                    }
                }
                ComHelper.Release(componentObject, componentsObject);
                if (created != null)
                {
                    object saveChanges = Word.WdSaveOptions.wdDoNotSaveChanges;
                    object missing = Type.Missing;
                    try
                    {
                        created.Close(ref saveChanges, ref missing, ref missing);
                    }
                    catch (Exception closeError)
                    {
                        Console.Error.WriteLine("[word_create] 关闭新建文档失败：" + closeError.Message);
                    }
                }
                ComHelper.Release(created);
            }
        }

        /// <summary>
        /// 按完整路径在 Application.Documents 中查找已打开的文档（COM 附着）。
        /// 返回的 RCW 归调用方使用但不归其所有——切勿在工具内 Close。
        /// </summary>
        private static Word.Document TryAttachOpenDocument(Word.Application application, string fullPath)
        {
            if (string.IsNullOrWhiteSpace(fullPath))
            {
                return null;
            }
            Word.Documents documents = null;
            try
            {
                documents = application.Documents;
                int count = documents.Count;
                for (int index = 1; index <= count; index++)
                {
                    Word.Document candidate = documents[index];
                    bool release = true;
                    try
                    {
                        string name = candidate.FullName ?? string.Empty;
                        if (string.Equals(name, fullPath, StringComparison.OrdinalIgnoreCase))
                        {
                            release = false;
                            return candidate;
                        }
                    }
                    finally
                    {
                        if (release)
                        {
                            ComHelper.Release(candidate);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[word_create] 查找已打开文档失败：" + ex.Message);
            }
            finally
            {
                ComHelper.Release(documents);
            }
            return null;
        }

        /// <summary>把 vbaCode 注入为新文档模块；返回 null 表示成功，否则返回失败结果。</summary>
        private static OperationResult InjectWordVbaModule(
            Word.Document document,
            string vbaCode,
            out string moduleName,
            out object componentsObject,
            out object componentObject)
        {
            moduleName = "McpInit_" + DateTime.Now.ToString("HHmmssfff", CultureInfo.InvariantCulture);
            componentsObject = null;
            componentObject = null;
            try
            {
                // 2026-12-02 修复后的绑定路径：document.VBProject（不读 VBE.ActiveVBProject）。
                dynamic dynamicDocument = document;
                object projectObject = dynamicDocument.VBProject;
                if (projectObject == null)
                {
                    return OperationResult.Failed(OfficeErrorCode.VBA_DISABLED,
                        "文档没有可用的 VBA 工程，无法注入 vbaCode。");
                }
                try
                {
                    dynamic project = projectObject;
                    componentsObject = project.VBComponents;
                    dynamic components = componentsObject;
                    componentObject = components.Add(VbextCtStdModuleWordCreate);
                    dynamic component = componentObject;
                    component.Name = moduleName;

                    string procedureName;
                    string moduleCode = BuildWordModuleCode(vbaCode, out procedureName);
                    object codeModuleObject = component.CodeModule;
                    try
                    {
                        dynamic codeModule = codeModuleObject;
                        codeModule.AddFromString(moduleCode);
                    }
                    finally
                    {
                        ComHelper.Release(codeModuleObject);
                    }
                    return null;
                }
                finally
                {
                    ComHelper.Release(projectObject);
                }
            }
            catch (COMException ex)
            {
                OfficeErrorCode errorCode = OfficeErrorMapper.MapException(ex, OfficeApp.Word);
                if (errorCode == OfficeErrorCode.VBA_DISABLED)
                {
                    return OperationResult.Failed(OfficeErrorCode.VBA_DISABLED,
                        "VBA 注入被拒绝：security.allowVba 已放行，但 Word 拒绝访问 VBA 工程。" +
                        "请在“文件 > 选项 > 信任中心 > 信任中心设置 > 宏设置”中启用" +
                        "“信任对 VBA 工程对象模型的访问”。原始信息：" + ex.Message);
                }
                return OperationResult.Failed(errorCode,
                    "VBA 注入失败：" + OfficeErrorMapper.DescribeException(ex, OfficeApp.Word));
            }
        }

        private static string BuildWordModuleCode(string code, out string procedureName)
        {
            Match match = WordCreateProcedureRegex.Match(code ?? string.Empty);
            if (match.Success)
            {
                procedureName = match.Groups[1].Value;
                return code;
            }
            procedureName = "Auto_Run";
            return "Sub Auto_Run()" + Environment.NewLine +
                   (code ?? string.Empty) + Environment.NewLine +
                   "End Sub";
        }
    }
}
