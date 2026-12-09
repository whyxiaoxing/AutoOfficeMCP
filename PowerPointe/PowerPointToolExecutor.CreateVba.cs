using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Newtonsoft.Json.Linq;
using Office;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PowerPointe
{
    /// <summary>
    /// ppt_create_presentation（TODO #9：创建能力包含 VBA 文档）。
    /// toolManaged：从零新建演示文稿（.pptx/.pptm），可按 slides 规格建页，
    /// vbaCode 注入临时初始化模块（经 presentation.VBProject——2026-12-02 修复后的绑定路径），
    /// SaveAs 后自行关闭；宏格式保存用 ppSaveAsOpenXMLPresentationMacroEnabled=25（24 是 pptx）。
    /// </summary>
    public sealed partial class PowerPointToolExecutor
    {
        private const int PpSaveAsOpenXMLPresentation = 24;
        private const int PpSaveAsOpenXMLPresentationMacroEnabled = 25;
        private const int VbextCtStdModuleCreate = 1;

        private static readonly Regex CreateProcedureRegex = new Regex(
            @"^\s*(?:(?:Public|Private)\s+)?(?:Sub|Function)\s+([A-Za-z_][A-Za-z0-9_]*)",
            RegexOptions.Multiline | RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static OperationResult ExecuteCreatePresentation(
            PowerPoint.Application application,
            JObject arguments)
        {
            string rawPath = PowerPointArgumentReader.GetTrimmedString(
                arguments, "path", "filePath", "file", "saveAs");
            if (rawPath.Length == 0)
            {
                return Fail(OfficeErrorCode.INVALID_PARAMS, "缺少 path/filePath 参数。");
            }
            string fullPath;
            string pathError;
            if (!Office.Config.WorkspacePathResolver.TryResolve(rawPath, out fullPath, out pathError))
            {
                return Fail(OfficeErrorCode.INVALID_PARAMS, pathError);
            }

            int fileFormat;
            string extension = System.IO.Path.GetExtension(fullPath).ToLowerInvariant();
            if (extension == ".pptx")
            {
                fileFormat = PpSaveAsOpenXMLPresentation;
            }
            else if (extension == ".pptm")
            {
                fileFormat = PpSaveAsOpenXMLPresentationMacroEnabled;
            }
            else
            {
                return Fail(OfficeErrorCode.INVALID_PARAMS,
                    "新建演示文稿只支持 .pptx/.pptm，收到：" + fullPath);
            }

            string vbaCode = PowerPointArgumentReader.GetString(arguments, "vbaCode", "vba");
            bool hasVba = !string.IsNullOrWhiteSpace(vbaCode);
            if (hasVba)
            {
                // 写 VBA 即 VBA 能力：受 security.allowVba 门禁；不新增 confirm（2026-11-27 裁定）。
                OperationResult denied = SecurityGate.CreateDenial(SecurityRisk.Vba, "ppt_create_presentation");
                if (denied != null)
                {
                    return denied;
                }
                if (extension != ".pptm")
                {
                    return Fail(OfficeErrorCode.INVALID_PARAMS,
                        "vbaCode 只能保存到 .pptm（宏格式）；.pptx 会静默丢弃宏。请改用 .pptm 扩展名。");
                }
            }

            bool overwrite = PowerPointArgumentReader.GetBool(arguments, false, "overwrite");
            if (System.IO.File.Exists(fullPath) && !overwrite)
            {
                return Fail(OfficeErrorCode.INVALID_PARAMS,
                    "目标文件已存在：" + fullPath + "。如需覆盖请传 overwrite=true。");
            }

            // 目标文件已在当前 PowerPoint 中打开（例如本 worker 缓存持有它）：
            // 直接 COM 附着复用该文稿，不重复创建、不 SaveAs 覆盖。
            // 扩展点：将来若要强制覆盖，可在此处按业务需要先关闭该文稿再继续。
            PowerPoint.Presentation alreadyOpen = TryAttachOpenPresentation(application, fullPath);
            if (alreadyOpen != null)
            {
                JObject openData = new JObject();
                openData["path"] = fullPath;
                openData["created"] = false;
                openData["attached"] = true;
                openData["slideCount"] = alreadyOpen.Slides.Count;
                openData["note"] = "目标文件已在 PowerPoint 中打开，已直接附着复用该文稿（未重新创建、未覆盖）。";
                return Success(
                    "目标演示文稿已打开，已附着复用：" + fullPath,
                    "create_presentation",
                    false,
                    "ppt:" + fullPath,
                    openData);
            }
            string directory = System.IO.Path.GetDirectoryName(fullPath);
            if (!string.IsNullOrWhiteSpace(directory))
            {
                string directoryError;
                if (!Office.Config.WorkspacePathResolver.TryEnsureOutputDirectory(directory, out directoryError))
                {
                    return Fail(OfficeErrorCode.READ_ONLY, directoryError);
                }
            }

            JArray slideSpecs = PowerPointArgumentReader.GetArray(arguments, "slides");
            if (slideSpecs != null && slideSpecs.Count > 50)
            {
                return Fail(OfficeErrorCode.INVALID_PARAMS, "slides 最多 50 页。");
            }

            PowerPoint.Presentation created = null;
            bool vbaInjected = false;
            string moduleName = string.Empty;
            object componentsObject = null;
            object componentObject = null;
            JArray warnings = new JArray();
            try
            {
                // WithWindow=0：toolManaged 作业自建自关，不留窗口。
                dynamic presentations = application.Presentations;
                object openedCreated = presentations.Add(0);
                created = openedCreated as PowerPoint.Presentation;
                if (created == null)
                {
                    return Fail(OfficeErrorCode.INTERNAL_ERROR,
                        "PowerPoint 没有返回新建演示文稿对象。");
                }

                int createdSlides = 0;
                if (slideSpecs != null && slideSpecs.Count > 0)
                {
                    PowerPoint.Slides slides = null;
                    try
                    {
                        slides = created.Slides;
                        for (int index = 0; index < slideSpecs.Count; index++)
                        {
                            JObject spec = slideSpecs[index] as JObject;
                            if (spec == null)
                            {
                                warnings.Add("slides[" + index.ToString() + "] 不是对象，已跳过。");
                                continue;
                            }
                            PowerPoint.Slide slide = null;
                            try
                            {
                                string title = PowerPointArgumentReader.GetString(spec, "title");
                                string content = PowerPointArgumentReader.GetString(spec, "content");
                                string layout = PowerPointArgumentReader.GetString(spec, "layout");
                                slide = slides.Add(createdSlides + 1, PowerPointComUtil.MapLayout(layout));
                                PowerPointComUtil.SetPlaceholderText(
                                    slide,
                                    title,
                                    PowerPoint.PpPlaceholderType.ppPlaceholderTitle,
                                    PowerPoint.PpPlaceholderType.ppPlaceholderCenterTitle);
                                if (!string.IsNullOrWhiteSpace(content))
                                {
                                    bool filled = PowerPointComUtil.SetPlaceholderText(
                                        slide,
                                        content,
                                        PowerPoint.PpPlaceholderType.ppPlaceholderBody,
                                        PowerPoint.PpPlaceholderType.ppPlaceholderSubtitle);
                                    if (!filled)
                                    {
                                        PowerPoint.Shape fallbackText = PowerPointComUtil.AddTextBox(
                                            slide, content, 50, 150, 600, 300, 18);
                                        ComHelper.Release(fallbackText);
                                    }
                                }
                                createdSlides++;
                            }
                            finally
                            {
                                ComHelper.Release(slide);
                            }
                        }
                    }
                    finally
                    {
                        ComHelper.Release(slides);
                    }
                }

                if (hasVba)
                {
                    OperationResult injectResult = InjectVbaModule(
                        created, vbaCode, out moduleName, out componentsObject, out componentObject);
                    if (injectResult != null)
                    {
                        return injectResult;
                    }
                    vbaInjected = true;
                }

                // SaveAs 的可选参数含 MsoTriState（office.dll 类型，本项目未直接引用）：走 dynamic 调用。
                dynamic dynamicCreated = created;
                dynamicCreated.SaveAs(fullPath, fileFormat);

                JObject data = new JObject();
                data["path"] = fullPath;
                data["format"] = extension;
                data["created"] = true;
                data["saved"] = true;
                data["slideCount"] = createdSlides;
                data["vbaInjected"] = vbaInjected;
                if (vbaInjected)
                {
                    data["vbaModule"] = moduleName;
                    data["vbaNote"] = "模块为创建期初始化代码，已随文件保存；如需执行一次性逻辑请用 ppt_execute_vba。";
                }
                if (warnings.Count > 0)
                {
                    data["warnings"] = warnings;
                }
                return Success(
                    "已创建演示文稿：" + fullPath + (createdSlides > 0
                        ? "（" + createdSlides.ToString(CultureInfo.InvariantCulture) + " 页）"
                        : string.Empty) + (vbaInjected ? "，含 VBA 模块 " + moduleName + "。" : "。"),
                    "create_presentation",
                    true,
                    "ppt:" + fullPath,
                    data);
            }
            catch (COMException ex)
            {
                OfficeErrorCode errorCode = OfficeErrorMapper.MapException(ex, OfficeApp.PowerPoint);
                if (errorCode == OfficeErrorCode.VBA_DISABLED)
                {
                    return Fail(OfficeErrorCode.VBA_DISABLED,
                        "VBA 注入被拒绝：security.allowVba 已放行，但 PowerPoint 拒绝访问 VBA 工程。" +
                        "请在“文件 > 选项 > 信任中心 > 信任中心设置 > 宏设置”中启用" +
                        "“信任对 VBA 工程对象模型的访问”。原始信息：" + ex.Message);
                }
                return Fail(errorCode,
                    "创建演示文稿失败：" + OfficeErrorMapper.DescribeException(ex, OfficeApp.PowerPoint));
            }
            finally
            {
                // 注入失败时清理临时模块；SaveAs 成功后模块已随文件落盘，无需移除。
                if (!vbaInjected && componentsObject != null && componentObject != null)
                {
                    try
                    {
                        dynamic components = componentsObject;
                        components.Remove(componentObject);
                    }
                    catch (Exception cleanupError)
                    {
                        Console.Error.WriteLine("[ppt_create] 删除 VBA 临时模块失败：" + cleanupError.Message);
                    }
                }
                ComHelper.Release(componentObject, componentsObject);
                if (created != null)
                {
                    try
                    {
                        created.Close();
                    }
                    catch (Exception closeError)
                    {
                        Console.Error.WriteLine("[ppt_create] 关闭新建演示文稿失败：" + closeError.Message);
                    }
                }
                ComHelper.Release(created);
            }
        }

        /// <summary>
        /// 按完整路径在 Application.Presentations 中查找已打开的演示文稿（COM 附着）。
        /// 返回的 RCW 归调用方使用但不归其所有——切勿在工具内 Close。
        /// 留作扩展点：需要"已打开则复用"的工具都可复用本方法。
        /// </summary>
        private static PowerPoint.Presentation TryAttachOpenPresentation(
            PowerPoint.Application application,
            string fullPath)
        {
            if (string.IsNullOrWhiteSpace(fullPath))
            {
                return null;
            }
            dynamic presentations = null;
            try
            {
                presentations = application.Presentations;
                int count = Convert.ToInt32(presentations.Count);
                for (int index = 1; index <= count; index++)
                {
                    dynamic candidate = presentations.Item(index);
                    string name = Convert.ToString(candidate.FullName) ?? string.Empty;
                    if (string.Equals(name, fullPath, StringComparison.OrdinalIgnoreCase))
                    {
                        return candidate as PowerPoint.Presentation;
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[ppt_create] 查找已打开演示文稿失败：" + ex.Message);
            }
            finally
            {
                ComHelper.Release(presentations);
            }
            return null;
        }

        /// <summary>
        /// 把 vbaCode 注入为临时模块（裸语句自动包成 Sub Auto_Run）。返回 null 表示成功；
        /// 失败时返回失败结果（模块已由调用方 finally 清理）。
        /// </summary>
        private static OperationResult InjectVbaModule(
            PowerPoint.Presentation presentation,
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
                // 2026-12-02 修复后的绑定路径：presentation.VBProject（不读 VBE.ActiveVBProject）。
                dynamic dynamicPresentation = presentation;
                object projectObject = dynamicPresentation.VBProject;
                if (projectObject == null)
                {
                    return Fail(OfficeErrorCode.VBA_DISABLED,
                        "演示文稿没有可用的 VBA 工程，无法注入 vbaCode。");
                }
                try
                {
                    dynamic project = projectObject;
                    componentsObject = project.VBComponents;
                    dynamic components = componentsObject;
                    componentObject = components.Add(VbextCtStdModuleCreate);
                    dynamic component = componentObject;
                    component.Name = moduleName;

                    string procedureName;
                    string moduleCode = BuildCreateModuleCode(vbaCode, out procedureName);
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
                OfficeErrorCode errorCode = OfficeErrorMapper.MapException(ex, OfficeApp.PowerPoint);
                if (errorCode == OfficeErrorCode.VBA_DISABLED)
                {
                    return Fail(OfficeErrorCode.VBA_DISABLED,
                        "VBA 注入被拒绝：security.allowVba 已放行，但 PowerPoint 拒绝访问 VBA 工程。" +
                        "请在“文件 > 选项 > 信任中心 > 信任中心设置 > 宏设置”中启用" +
                        "“信任对 VBA 工程对象模型的访问”。原始信息：" + ex.Message);
                }
                return Fail(errorCode,
                    "VBA 注入失败：" + OfficeErrorMapper.DescribeException(ex, OfficeApp.PowerPoint));
            }
        }

        private static string BuildCreateModuleCode(string code, out string procedureName)
        {
            Match match = CreateProcedureRegex.Match(code ?? string.Empty);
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
