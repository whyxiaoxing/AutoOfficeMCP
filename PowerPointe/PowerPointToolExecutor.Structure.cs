using System;
using System.Globalization;
using Newtonsoft.Json.Linq;
using Office;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PowerPointe
{
    /// <summary>
    /// 结构类工具（TODO #6/#7/#8）：
    /// - ppt_section_manage：分节管理（list/add/rename/delete/move），COM SectionProperties；
    /// - ppt_hyperlink：形状级/文字级超链接（set/remove/list）；
    /// - ppt_insert_smartart：插入 SmartArt 并填充节点文本（旧式 Diagram 已被 SmartArt 取代，不做 ppt_insert_diagram）。
    /// </summary>
    public sealed partial class PowerPointToolExecutor
    {
        // ActionSettings 实测常量（2026-12-02 探针确认）：
        // 索引 = PpMouseActivation（1=ppMouseClick，2=ppMouseOver）；
        // .Action 取值 = PpActionType（0=ppActionNone，7=ppActionHyperlink）。
        private const int PpMouseClick = 1;
        private const int PpActionNone = 0;
        private const int PpActionHyperlink = 7;

        // ------------------------------------------------------------------
        // ppt_section_manage
        // ------------------------------------------------------------------

        private static OperationResult ExecuteSectionManage(
            PowerPoint.Application application,
            JObject arguments)
        {
            PowerPoint.Presentation presentation = null;
            try
            {
                presentation = PowerPointComUtil.RequireActivePresentation(application);
                // GetString 对缺失参数返回空串（非 null）：action 缺省按 list 处理。
                string action = PowerPointArgumentReader.GetTrimmedString(arguments, "action").ToLowerInvariant();
                if (action.Length == 0)
                {
                    action = "list";
                }
                // 2026-12-02 实测：COM 层成员名为 AddBeforeSlide/AddSection/Rename/Move/Delete/
                // Name/SlidesCount/FirstSlide（PIA 的 RenameSection/MoveSection 在晚期绑定下不存在）。
                // 未分节演示文稿 Count=0，所有写操作会报 Invalid request，必须先 AddBeforeSlide 建节。
                dynamic sections = presentation.SectionProperties;

                if (action == "list")
                {
                    return SectionList(presentation, sections);
                }

                int sectionCount = Convert.ToInt32(sections.Count);
                string sectionName = PowerPointArgumentReader.GetString(arguments, "name");
                int sectionIndex = PowerPointArgumentReader.GetInt(arguments, 0, "sectionIndex");

                if (action == "add")
                {
                    // add：在 slideIndex 页之前建立节边界（PowerPoint UI 的"新增节"语义）。
                    int slideIndex = PowerPointArgumentReader.GetInt(arguments, 0, "slideIndex");
                    int slideCount = presentation.Slides.Count;
                    if (slideIndex < 1 || slideIndex > slideCount)
                    {
                        return Fail(OfficeErrorCode.INVALID_PARAMS,
                            "add 需要有效 slideIndex（1.." + slideCount.ToString(CultureInfo.InvariantCulture) +
                            "），新节起点为该页。");
                    }
                    if (string.IsNullOrWhiteSpace(sectionName))
                    {
                        sectionName = "节" + (sectionCount + 1).ToString(CultureInfo.InvariantCulture);
                    }
                    int newCount = Convert.ToInt32(sections.AddBeforeSlide(slideIndex, sectionName));
                    JObject addData = new JObject();
                    addData["name"] = sectionName;
                    addData["slideIndex"] = slideIndex;
                    addData["sectionCount"] = newCount;
                    return Success(
                        "已在第 " + slideIndex.ToString(CultureInfo.InvariantCulture) + " 页处建立分节「" +
                        sectionName + "」，当前共 " + newCount.ToString(CultureInfo.InvariantCulture) + " 个分节。",
                        "section_add", true, "ppt:" + presentation.Name, addData);
                }

                if (action == "addsection")
                {
                    // addsection：按节序号插入一个不含幻灯片的新节（AddSection(sectionIndex, name)）。
                    if (sectionIndex < 1)
                    {
                        return Fail(OfficeErrorCode.INVALID_PARAMS,
                            "addsection 需要 sectionIndex 指明插入位置（1 基）。");
                    }
                    if (string.IsNullOrWhiteSpace(sectionName))
                    {
                        sectionName = "节" + (sectionCount + 1).ToString(CultureInfo.InvariantCulture);
                    }
                    int newCount = Convert.ToInt32(sections.AddSection(sectionIndex, sectionName));
                    JObject addSectionData = new JObject();
                    addSectionData["name"] = sectionName;
                    addSectionData["sectionIndex"] = sectionIndex;
                    addSectionData["sectionCount"] = newCount;
                    return Success(
                        "已插入分节「" + sectionName + "」到第 " + sectionIndex.ToString(CultureInfo.InvariantCulture) +
                        " 位，当前共 " + newCount.ToString(CultureInfo.InvariantCulture) + " 个分节。",
                        "section_add", true, "ppt:" + presentation.Name, addSectionData);
                }

                if (sectionCount == 0)
                {
                    return Fail(OfficeErrorCode.INVALID_PARAMS,
                        "当前演示文稿尚未分节（sectionCount=0）；请先 action=add 建立第一个分节。");
                }

                if (action == "rename")
                {
                    if (string.IsNullOrWhiteSpace(sectionName))
                    {
                        return Fail(OfficeErrorCode.INVALID_PARAMS, "rename 需要非空 name。");
                    }
                    if (sectionIndex < 1 || sectionIndex > sectionCount)
                    {
                        return Fail(OfficeErrorCode.INVALID_PARAMS,
                            "rename 需要有效 sectionIndex（1.." + sectionCount.ToString(CultureInfo.InvariantCulture) + "）。");
                    }
                    sections.Rename(sectionIndex, sectionName);
                    JObject renameData = new JObject();
                    renameData["sectionIndex"] = sectionIndex;
                    renameData["name"] = sectionName;
                    return Success(
                        "已把第 " + sectionIndex.ToString(CultureInfo.InvariantCulture) + " 节重命名为「" +
                        sectionName + "」。",
                        "section_rename", true, "ppt:" + presentation.Name, renameData);
                }
                if (action == "delete")
                {
                    bool deleteSlides = PowerPointArgumentReader.GetBool(arguments, false, "deleteSlides");
                    if (sectionIndex < 1 || sectionIndex > sectionCount)
                    {
                        return Fail(OfficeErrorCode.INVALID_PARAMS,
                            "delete 需要有效 sectionIndex（1.." + sectionCount.ToString(CultureInfo.InvariantCulture) + "）。");
                    }
                    if (sectionCount == 1)
                    {
                        return Fail(OfficeErrorCode.INVALID_PARAMS,
                            "只剩 1 个分节，删除会取消全部分节；如确需取消分节请在 PowerPoint 界面操作。");
                    }
                    sections.Delete(sectionIndex, deleteSlides ? -1 : 0);
                    JObject deleteData = new JObject();
                    deleteData["sectionIndex"] = sectionIndex;
                    deleteData["deleteSlides"] = deleteSlides;
                    deleteData["sectionCount"] = Convert.ToInt32(sections.Count);
                    return Success(
                        "已删除第 " + sectionIndex.ToString(CultureInfo.InvariantCulture) + " 节" +
                        (deleteSlides ? "（连同节内幻灯片）。" : "（节内幻灯片并入相邻节）。"),
                        "section_delete", true, "ppt:" + presentation.Name, deleteData);
                }
                if (action == "move")
                {
                    int toPosition = PowerPointArgumentReader.GetInt(arguments, 0, "toPosition");
                    if (sectionIndex < 1 || sectionIndex > sectionCount ||
                        toPosition < 1 || toPosition > sectionCount)
                    {
                        return Fail(OfficeErrorCode.INVALID_PARAMS,
                            "move 需要有效 sectionIndex 与 toPosition（1.." +
                            sectionCount.ToString(CultureInfo.InvariantCulture) + "）。");
                    }
                    // COM 参数序：Move(ToPos, FromPos)——实测 Move(1,3) 把第 3 节移到第 1 位。
                    sections.Move(toPosition, sectionIndex);
                    JObject moveData = new JObject();
                    moveData["fromPosition"] = sectionIndex;
                    moveData["toPosition"] = toPosition;
                    return Success(
                        "已把第 " + sectionIndex.ToString(CultureInfo.InvariantCulture) + " 节移动到第 " +
                        toPosition.ToString(CultureInfo.InvariantCulture) + " 位。",
                        "section_move", true, "ppt:" + presentation.Name, moveData);
                }
                return Fail(OfficeErrorCode.INVALID_PARAMS,
                    "action 只支持 list/add/addsection/rename/delete/move，收到「" + action + "」。");
            }
            catch (Exception ex)
            {
                // presentation 由 worker 持有，工具不得释放，否则 worker 保存时 RCW 失效。
                return Fail(OfficeErrorCode.INTERNAL_ERROR, "分节管理失败：" + ex.Message);
            }
        }

        private static OperationResult SectionList(PowerPoint.Presentation presentation, dynamic sections)
        {
            JArray items = new JArray();
            int count = Convert.ToInt32(sections.Count);
            for (int index = 1; index <= count; index++)
            {
                JObject item = new JObject();
                item["index"] = index;
                string name = string.Empty;
                try
                {
                    name = Convert.ToString(sections.Name(index)) ?? string.Empty;
                }
                catch (Exception)
                {
                    name = string.Empty;
                }
                item["name"] = name;
                int slideCount = 0;
                int firstSlideIndex = 0;
                try
                {
                    slideCount = Convert.ToInt32(sections.SlidesCount(index));
                }
                catch (Exception)
                {
                    slideCount = 0;
                }
                try
                {
                    firstSlideIndex = Convert.ToInt32(sections.FirstSlide(index));
                }
                catch (Exception)
                {
                    firstSlideIndex = 0;
                }
                item["slideCount"] = slideCount;
                item["firstSlideIndex"] = firstSlideIndex;
                items.Add(item);
            }
            JObject data = new JObject();
            data["sections"] = items;
            data["count"] = count;
            data["note"] = count == 0
                ? "当前演示文稿尚未分节（PowerPoint 未分组时 SectionProperties.Count=0）；用 action=add 建立分节。"
                : "index 为 1 基节序号；slideCount/firstSlideIndex 为该节覆盖的页数与首页序号。";
            return Success(
                count == 0
                    ? "当前演示文稿尚未分节。"
                    : "共 " + count.ToString(CultureInfo.InvariantCulture) + " 个分节。",
                "section_list", false, "ppt:" + presentation.Name, data);
        }

        // ------------------------------------------------------------------
        // ppt_hyperlink
        // ------------------------------------------------------------------

        private static OperationResult ExecuteHyperlink(
            PowerPoint.Application application,
            JObject arguments)
        {
            PowerPoint.Presentation presentation = null;
            PowerPoint.Slide slide = null;
            PowerPoint.Shape shape = null;
            try
            {
                presentation = PowerPointComUtil.RequireActivePresentation(application);
                int slideIndex = PowerPointArgumentReader.GetInt(arguments, 0, "slideIndex");
                if (slideIndex < 1 || slideIndex > presentation.Slides.Count)
                {
                    return Fail(OfficeErrorCode.INVALID_PARAMS,
                        "slideIndex 必须在 1.." + presentation.Slides.Count.ToString() + " 之间。");
                }
                slide = PowerPointComUtil.ResolveSlide(application, presentation, slideIndex);
                int shapeId = PowerPointArgumentReader.GetInt(arguments, 0, "shapeId");
                shape = FindShapeById(slide.Shapes, shapeId);
                if (shape == null)
                {
                    return Fail(OfficeErrorCode.INVALID_PARAMS,
                        "未在第 " + slideIndex.ToString() + " 页找到形状 shapeId=" +
                        shapeId.ToString(CultureInfo.InvariantCulture) +
                        "；请先调用 ppt_list_shapes。");
                }

                string action = PowerPointArgumentReader.GetTrimmedString(arguments, "action").ToLowerInvariant();
                if (action.Length == 0)
                {
                    action = "set";
                }

                if (action == "list")
                {
                    JObject currentAction = ReadShapeAction(shape);
                    JObject listData = new JObject();
                    listData["slideIndex"] = slideIndex;
                    listData["shapeId"] = shapeId;
                    listData["actionSettings"] = currentAction;
                    bool hasLink = currentAction.Value<bool?>("hasHyperlink") ?? false;
                    string currentAddress = hasLink
                        ? Convert.ToString(currentAction["address"] ?? string.Empty)
                        : string.Empty;
                    return Success(
                        hasLink
                            ? "形状超链接指向 " + currentAddress + "。"
                            : "形状当前没有超链接动作。",
                        "hyperlink_list", false, SlideRef(presentation, slide), listData);
                }

                bool remove = PowerPointArgumentReader.GetBool(arguments, false, "remove") || action == "remove";
                if (remove)
                {
                    // 2026-12-02 实测：ActionSettings 的索引是鼠标动作（1=ppMouseClick, 2=ppMouseOver），
                    // 不是 PpActionType；超链接是 .Action=ppActionHyperlink(7)，移除置 .Action=ppActionNone(0)。
                    dynamic dynamicShapeForRemove = shape;
                    dynamic actionSettings = dynamicShapeForRemove.ActionSettings(PpMouseClick);
                    try
                    {
                        actionSettings.Action = PpActionNone;
                    }
                    finally
                    {
                        ComHelper.Release(actionSettings);
                    }
                    JObject removeData = new JObject();
                    removeData["slideIndex"] = slideIndex;
                    removeData["shapeId"] = shapeId;
                    removeData["removed"] = true;
                    removeData["actionSettings"] = ReadShapeAction(shape);
                    return Success(
                        "已移除形状超链接动作。",
                        "hyperlink_remove", true, SlideRef(presentation, slide), removeData);
                }

                string url = PowerPointArgumentReader.GetString(arguments, "url", "address");
                if (string.IsNullOrWhiteSpace(url))
                {
                    return Fail(OfficeErrorCode.INVALID_PARAMS, "set 需要有效 url（或用 remove=true 移除）。");
                }
                int textStart = PowerPointArgumentReader.GetInt(arguments, 0, "textStart");
                int textLength = PowerPointArgumentReader.GetInt(arguments, 0, "textLength");

                dynamic target = shape;
                dynamic textRangeOwned = null;
                dynamic charactersOwned = null;
                try
                {
                    if (textStart > 0)
                    {
                        dynamic textRange = shape.TextFrame.TextRange;
                        textRangeOwned = textRange;
                        dynamic characters = textLength > 0
                            ? textRange.Characters(textStart, textLength)
                            : textRange.Characters(textStart);
                        charactersOwned = characters;
                        target = characters;
                    }
                    dynamic actionSettingsForSetInner = target.ActionSettings(PpMouseClick);
                    try
                    {
                        actionSettingsForSetInner.Action = PpActionHyperlink;
                        dynamic hyperlink = actionSettingsForSetInner.Hyperlink;
                        hyperlink.Address = url;
                    }
                    finally
                    {
                        ComHelper.Release(actionSettingsForSetInner);
                    }
                }
                finally
                {
                    ComHelper.Release(charactersOwned);
                    ComHelper.Release(textRangeOwned);
                }

                JObject data = new JObject();
                data["slideIndex"] = slideIndex;
                data["shapeId"] = shapeId;
                data["url"] = url;
                data["textScope"] = textStart > 0 ? "text" : "shape";
                data["actionSettings"] = ReadShapeAction(shape);
                return Success(
                    (textStart > 0 ? "文字范围" : "形状") + "超链接已指向 " + url + "。",
                    "hyperlink_set", true, SlideRef(presentation, slide), data);
            }
            finally
            {
                // presentation 由 worker 持有，工具不得释放（否则 worker 保存时 RCW 失效）。
                ComHelper.Release(shape);
                ComHelper.Release(slide);
            }
        }

        /// <summary>按 Id 在形状集合（含组内）中找形状；命中时所有权转移给调用方（不释放返回值）。</summary>
        private static PowerPoint.Shape FindShapeById(PowerPoint.Shapes shapes, int shapeId)
        {
            if (shapes == null || shapeId <= 0)
            {
                return null;
            }
            for (int index = 1; index <= shapes.Count; index++)
            {
                PowerPoint.Shape shape = shapes[index];
                bool releaseHere = true;
                try
                {
                    if (shape.Id == shapeId)
                    {
                        // 命中：所有权转移给调用方。
                        releaseHere = false;
                        return shape;
                    }
                    dynamic dynamicShape = shape;
                    if (Convert.ToInt32(dynamicShape.Type) == 6)
                    {
                        dynamic groupItems = dynamicShape.GroupItems;
                        PowerPoint.Shape found = null;
                        try
                        {
                            found = FindShapeById(groupItems, shapeId);
                        }
                        finally
                        {
                            ComHelper.Release(groupItems);
                        }
                        if (found != null)
                        {
                            return found;
                        }
                    }
                }
                finally
                {
                    if (releaseHere)
                    {
                        ComHelper.Release(shape);
                    }
                }
            }
            return null;
        }

        /// <summary>
        /// 读取形状单击动作的超链接状态（实测：形状级链接由 ActionSettings(ppMouseClick).Action
        /// 表达，TextRange.Hyperlinks 对其返回 0）。返回 {hasHyperlink,address,subAddress}。
        /// </summary>
        private static JObject ReadShapeAction(PowerPoint.Shape shape)
        {
            JObject result = new JObject();
            dynamic actionSettings = null;
            try
            {
                dynamic dynamicShape = shape;
                actionSettings = dynamicShape.ActionSettings(PpMouseClick);
                int actionValue = Convert.ToInt32(actionSettings.Action);
                result["actionValue"] = actionValue;
                result["hasHyperlink"] = actionValue == PpActionHyperlink;
                if (actionValue == PpActionHyperlink)
                {
                    dynamic hyperlink = actionSettings.Hyperlink;
                    try
                    {
                        result["address"] = Convert.ToString(hyperlink.Address) ?? string.Empty;
                    }
                    catch (Exception)
                    {
                        result["address"] = string.Empty;
                    }
                    try
                    {
                        result["subAddress"] = Convert.ToString(hyperlink.SubAddress) ?? string.Empty;
                    }
                    catch (Exception)
                    {
                        result["subAddress"] = string.Empty;
                    }
                }
            }
            catch (Exception ex)
            {
                result["error"] = ex.Message;
            }
            finally
            {
                ComHelper.Release(actionSettings);
            }
            return result;
        }

        // ------------------------------------------------------------------
        // ppt_insert_smartart
        // ------------------------------------------------------------------

        private static OperationResult ExecuteInsertSmartArt(
            PowerPoint.Application application,
            JObject arguments)
        {
            PowerPoint.Presentation presentation = null;
            PowerPoint.Slide slide = null;
            object layoutObject = null;
            try
            {
                presentation = PowerPointComUtil.RequireActivePresentation(application);
                int slideIndex = PowerPointArgumentReader.GetInt(arguments, 0, "slideIndex");
                if (slideIndex < 1 || slideIndex > presentation.Slides.Count)
                {
                    return Fail(OfficeErrorCode.INVALID_PARAMS,
                        "slideIndex 必须在 1.." + presentation.Slides.Count.ToString() + " 之间。");
                }
                slide = PowerPointComUtil.ResolveSlide(application, presentation, slideIndex);

                string layout = PowerPointArgumentReader.GetString(arguments, "layout", "layoutName");
                if (string.IsNullOrWhiteSpace(layout))
                {
                    return Fail(OfficeErrorCode.INVALID_PARAMS,
                        "缺少 layout：版式名称（如“基本流程”/“Basic Process”）、类别名或 1 基索引。");
                }
                layoutObject = ResolveSmartArtLayout(application, layout);
                if (layoutObject == null)
                {
                    return Fail(OfficeErrorCode.INVALID_PARAMS,
                        "未找到匹配的 SmartArt 版式「" + layout +
                        "」；可用 ppt_insert_smartart 传 layout 为整数索引，或先查看 ppt_list_layouts。");
                }

                float left = PowerPointArgumentReader.GetFloat(arguments, 60f, "left");
                float top = PowerPointArgumentReader.GetFloat(arguments, 60f, "top");
                float width = PowerPointArgumentReader.GetFloat(arguments, 0f, "width");
                float height = PowerPointArgumentReader.GetFloat(arguments, 0f, "height");
                JArray nodes = PowerPointArgumentReader.GetArray(arguments, "nodes", "texts");

                dynamic shapes = slide.Shapes;
                dynamic smartArtShape;
                if (width > 0f && height > 0f)
                {
                    smartArtShape = shapes.AddSmartArt(layoutObject, left, top, width, height);
                }
                else
                {
                    smartArtShape = shapes.AddSmartArt(layoutObject, left, top);
                }

                int insertedCount = 0;
                int truncatedNodes = 0;
                JArray warnings = new JArray();
                try
                {
                    dynamic smartArt = smartArtShape.SmartArt;
                    dynamic allNodes = smartArt.AllNodes;
                    int nodeCount = Convert.ToInt32(allNodes.Count);
                    int requestedCount = nodes == null ? 0 : nodes.Count;
                    if (requestedCount > nodeCount)
                    {
                        truncatedNodes = requestedCount - nodeCount;
                        warnings.Add("版式只有 " + nodeCount.ToString(CultureInfo.InvariantCulture) +
                                     " 个节点，多余的 " + truncatedNodes.ToString(CultureInfo.InvariantCulture) +
                                     " 条文本未写入。");
                    }
                    int fillCount = Math.Min(requestedCount, nodeCount);
                    for (int index = 1; index <= fillCount; index++)
                    {
                        JToken token = nodes[index - 1];
                        if (token == null || token.Type != JTokenType.String)
                        {
                            continue;
                        }
                        string nodeText = token.Value<string>() ?? string.Empty;
                        object node = allNodes.Item(index);
                        try
                        {
                            // 2026-12-02 实测：SmartArt 节点文本只能经 SmartArtNode.TextFrame2 写入；
                            // 节点的 Shapes(1).TextFrame.TextRange.Text 在 SmartArt 内部形状上只读。
                            if (TrySetSmartArtNodeText(node, nodeText))
                            {
                                insertedCount++;
                            }
                        }
                        finally
                        {
                            ComHelper.ReleaseOne(node);
                        }
                    }
                }
                catch (Exception fillError)
                {
                    warnings.Add("节点文本填充未全部完成：" + fillError.Message);
                }

                JObject data = new JObject();
                data["slideIndex"] = slideIndex;
                data["shapeId"] = Convert.ToInt32(smartArtShape.Id);
                data["layout"] = layout;
                data["filledNodes"] = insertedCount;
                if (truncatedNodes > 0)
                {
                    data["truncatedNodes"] = truncatedNodes;
                }
                if (warnings.Count > 0)
                {
                    data["warnings"] = warnings;
                }
                return Success(
                    "已在第 " + slideIndex.ToString() + " 页插入 SmartArt 并填充 " +
                    insertedCount.ToString(CultureInfo.InvariantCulture) + " 个节点。",
                    "insert_smartart", true, SlideRef(presentation, slide), data);
            }
            finally
            {
                // layout COM 对象由 SmartArtLayouts 集合生成，用完释放；
                // presentation 由 worker 持有，工具不得释放（否则 worker 保存时 RCW 失效）。
                ComHelper.Release(layoutObject);
                ComHelper.Release(slide);
            }
        }

        /// <summary>
        /// 写入 SmartArt 节点文本。优先 node.TextFrame2.TextRange.Text（实测唯一可写路径）；
        /// dynamic 失败时回退 IDispatch InvokeMember。返回是否写入成功。
        /// </summary>
        private static bool TrySetSmartArtNodeText(object node, string text)
        {
            // 路径 1：dynamic 属性链。
            try
            {
                dynamic dynamicNode = node;
                dynamic textFrame2 = dynamicNode.TextFrame2;
                dynamic textRange = textFrame2.TextRange;
                textRange.Text = text;
                return string.Equals(
                    Convert.ToString(textRange.Text) ?? string.Empty, text, StringComparison.Ordinal);
            }
            catch (Exception dynamicError)
            {
                Console.Error.WriteLine("[ppt] SmartArt 节点 dynamic 写入失败，回退 IDispatch：" +
                                        dynamicError.Message);
            }

            // 路径 2：IDispatch InvokeMember（绕过 .NET COM binder 的类型信息依赖）。
            try
            {
                object textFrame2 = node.GetType().InvokeMember(
                    "TextFrame2",
                    System.Reflection.BindingFlags.GetProperty,
                    null,
                    node,
                    null);
                object textRange = textFrame2.GetType().InvokeMember(
                    "TextRange",
                    System.Reflection.BindingFlags.GetProperty,
                    null,
                    textFrame2,
                    null);
                textRange.GetType().InvokeMember(
                    "Text",
                    System.Reflection.BindingFlags.SetProperty,
                    null,
                    textRange,
                    new object[] { text });
                object readBack = textRange.GetType().InvokeMember(
                    "Text",
                    System.Reflection.BindingFlags.GetProperty,
                    null,
                    textRange,
                    null);
                return string.Equals(Convert.ToString(readBack) ?? string.Empty, text, StringComparison.Ordinal);
            }
            catch (Exception invokeError)
            {
                Console.Error.WriteLine("[ppt] SmartArt 节点 IDispatch 写入也失败：" + invokeError.Message);
                return false;
            }
        }

        /// <summary>解析 SmartArtLayout：纯数字按 1 基索引；否则按名称精确→包含→类别包含匹配。返回的版式对象所有权归调用方。SmartArtLayouts 类型在本项目未引用的 Office PIA 中，全程走 dynamic。</summary>
        private static object ResolveSmartArtLayout(PowerPoint.Application application, string layout)
        {
            dynamic dynamicApplication = application;
            dynamic layouts = dynamicApplication.SmartArtLayouts;
            try
            {
                int count = 0;
                try
                {
                    count = Convert.ToInt32(layouts.Count);
                }
                catch (Exception)
                {
                    return null;
                }

                int index;
                if (int.TryParse(layout.Trim(), out index) && index >= 1 && index <= count)
                {
                    try
                    {
                        return layouts.Item(index);
                    }
                    catch (Exception)
                    {
                        return null;
                    }
                }

                string wanted = layout.Trim();
                object firstContains = null;
                object firstCategory = null;
                for (int scan = 1; scan <= count; scan++)
                {
                    object candidate = null;
                    string name = string.Empty;
                    string category = string.Empty;
                    try
                    {
                        candidate = layouts.Item(scan);
                        dynamic dynamicCandidate = candidate;
                        name = Convert.ToString(dynamicCandidate.Name) ?? string.Empty;
                        category = Convert.ToString(dynamicCandidate.Category) ?? string.Empty;
                    }
                    catch (Exception)
                    {
                        ComHelper.Release(candidate);
                        continue;
                    }
                    if (string.Equals(name, wanted, StringComparison.Ordinal))
                    {
                        return candidate;
                    }
                    if (firstContains == null && name.IndexOf(wanted, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        firstContains = candidate;
                        continue;
                    }
                    if (firstCategory == null && category.IndexOf(wanted, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        firstCategory = candidate;
                        continue;
                    }
                    ComHelper.Release(candidate);
                }
                if (firstContains != null)
                {
                    ComHelper.Release(firstCategory);
                    return firstContains;
                }
                return firstCategory;
            }
            finally
            {
                ComHelper.Release((object)layouts);
            }
        }
    }
}
