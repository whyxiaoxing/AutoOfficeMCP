using System;
using System.Collections.Generic;
using System.Globalization;
using Newtonsoft.Json.Linq;
using Office;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PowerPointe
{
    /// <summary>
    /// ppt_replace_text：全局查找替换（TODO #5）。遍历形状文字、表格单元格与（可选）备注页，
    /// TextRange.Replace 完成替换；不做母版/版式替换（写风险高）。零命中返回明确 message 而非失败。
    /// </summary>
    public sealed partial class PowerPointToolExecutor
    {
        private static OperationResult ExecuteReplaceText(
            PowerPoint.Application application,
            JObject arguments)
        {
            // presentation 由 worker 持有（OfficeSession 注入），工具不得释放，否则 worker 保存时 RCW 失效。
            PowerPoint.Presentation presentation = null;
            try
            {
                presentation = PowerPointComUtil.RequireActivePresentation(application);
                string find = PowerPointArgumentReader.GetString(arguments, "find", "searchText");
                if (string.IsNullOrEmpty(find))
                {
                    return Fail(OfficeErrorCode.INVALID_PARAMS, "缺少 find（要查找的文本）。");
                }
                // GetString 对缺失参数返回空串（非 null），默认值必须按空串判断。
                string replace = PowerPointArgumentReader.GetString(arguments, "replace", "newText");
                bool matchCase = PowerPointArgumentReader.GetBool(arguments, false, "matchCase");
                string scope = PowerPointArgumentReader.GetTrimmedString(arguments, "scope").ToLowerInvariant();
                if (scope.Length == 0)
                {
                    scope = "all";
                }
                if (scope != "slide" && scope != "notes" && scope != "all")
                {
                    return Fail(OfficeErrorCode.INVALID_PARAMS,
                        "scope 只允许 slide、notes 或 all，收到「" + scope + "」。");
                }
                int slideIndex = PowerPointArgumentReader.GetInt(arguments, -1, "slideIndex");
                if (slideIndex > presentation.Slides.Count)
                {
                    return Fail(OfficeErrorCode.INVALID_PARAMS,
                        "slideIndex 必须在 1.." + presentation.Slides.Count.ToString() + " 之间。");
                }

                JArray hits = new JArray();
                int replacedCount = 0;
                int scannedSlides = 0;

                int firstSlide = 1;
                int lastSlide = presentation.Slides.Count;
                if (slideIndex > 0)
                {
                    firstSlide = slideIndex;
                    lastSlide = slideIndex;
                }
                for (int index = firstSlide; index <= lastSlide; index++)
                {
                    PowerPoint.Slide slide = null;
                    try
                    {
                        slide = presentation.Slides[index];
                        scannedSlides++;
                        if (scope == "slide" || scope == "all")
                        {
                            replacedCount += ReplaceInShapes(slide.Shapes, find, replace, matchCase, hits);
                        }
                        if (scope == "notes" || scope == "all")
                        {
                            PowerPoint.SlideRange notesPage = slide.NotesPage;
                            try
                            {
                                replacedCount += ReplaceInShapes(notesPage.Shapes, find, replace, matchCase, hits);
                            }
                            finally
                            {
                                ComHelper.Release(notesPage);
                            }
                        }
                    }
                    finally
                    {
                        ComHelper.Release(slide);
                    }
                }

                JObject data = new JObject();
                data["replacedCount"] = replacedCount;
                data["hits"] = hits;
                data["scannedSlides"] = scannedSlides;
                data["scope"] = scope;
                data["matchCase"] = matchCase;
                data["note"] = "不做母版/版式替换；如需改模板请复制后手动处理。";

                string summary = replacedCount > 0
                    ? "已替换 " + replacedCount.ToString(CultureInfo.InvariantCulture) +
                      " 处「" + find + "」。"
                    : "未找到匹配文本「" + find + "」（本次未修改文档）。";
                return Success(summary, "replace_text", replacedCount > 0,
                    "ppt:" + presentation.Name, data);
            }
            catch (Exception ex)
            {
                return Fail(OfficeErrorCode.INTERNAL_ERROR, "替换文本失败：" + ex.Message);
            }
        }

        /// <summary>递归处理形状集合（Shapes 或组内 ShapeRange，含表格），返回本次替换的处数。</summary>
        private static int ReplaceInShapes(
            dynamic shapes,
            string find,
            string replace,
            bool matchCase,
            JArray hits)
        {
            int replaced = 0;
            if (shapes == null)
            {
                return 0;
            }
            int count = Convert.ToInt32(shapes.Count);
            for (int index = 1; index <= count; index++)
            {
                PowerPoint.Shape shape = null;
                try
                {
                    shape = shapes[index] as PowerPoint.Shape;
                    replaced += ReplaceInShape(shape, find, replace, matchCase, hits);
                }
                finally
                {
                    ComHelper.Release(shape);
                }
            }
            return replaced;
        }

        private static int ReplaceInShape(
            PowerPoint.Shape shape,
            string find,
            string replace,
            bool matchCase,
            JArray hits)
        {
            if (shape == null)
            {
                return 0;
            }
            dynamic dynamicShape = shape;
            int shapeType = Convert.ToInt32(dynamicShape.Type);

            // 组合形状：递归组内（msoGroup = 6；GroupItems 返回 ShapeRange）。
            if (shapeType == 6)
            {
                object groupItems = null;
                try
                {
                    groupItems = dynamicShape.GroupItems;
                    return ReplaceInShapes(groupItems, find, replace, matchCase, hits);
                }
                finally
                {
                    ComHelper.Release(groupItems);
                }
            }

            int replaced = 0;

            // 表格：逐单元格替换（HasTable = -1 表示 msoTrue）。
            int hasTable;
            try
            {
                hasTable = Convert.ToInt32(dynamicShape.HasTable);
            }
            catch (Exception)
            {
                hasTable = 0;
            }
            if (hasTable == -1)
            {
                replaced += ReplaceInTable(shape, find, replace, matchCase, hits);
            }

            // 文本形状。
            int hasTextFrame;
            try
            {
                hasTextFrame = Convert.ToInt32(dynamicShape.HasTextFrame);
            }
            catch (Exception)
            {
                hasTextFrame = 0;
            }
            if (hasTextFrame != 0)
            {
                replaced += ReplaceInTextHolder(shape, find, replace, matchCase, hits);
            }
            return replaced;
        }

        private static int ReplaceInTable(
            PowerPoint.Shape shape,
            string find,
            string replace,
            bool matchCase,
            JArray hits)
        {
            int replaced = 0;
            dynamic dynamicShape = shape;
            dynamic table = dynamicShape.Table;
            int rows = Convert.ToInt32(table.Rows.Count);
            int columns = Convert.ToInt32(table.Columns.Count);
            for (int row = 1; row <= rows; row++)
            {
                for (int column = 1; column <= columns; column++)
                {
                    dynamic cell = table.Cell(row, column);
                    dynamic cellShape = cell.Shape;
                    replaced += ReplaceInTextHolderDynamic(
                        cellShape, find, replace, matchCase, hits, shape, "cell:" +
                        row.ToString(CultureInfo.InvariantCulture) + "," +
                        column.ToString(CultureInfo.InvariantCulture));
                }
            }
            return replaced;
        }

        private static int ReplaceInTextHolder(
            PowerPoint.Shape shape,
            string find,
            string replace,
            bool matchCase,
            JArray hits)
        {
            return ReplaceInTextHolderDynamic(shape, find, replace, matchCase, hits, shape, null);
        }

        /// <summary>对持有 TextFrame 的形状（普通形状或表格单元格形状）执行替换。</summary>
        private static int ReplaceInTextHolderDynamic(
            dynamic holderShape,
            string find,
            string replace,
            bool matchCase,
            JArray hits,
            PowerPoint.Shape shapeForRef,
            string locationSuffix)
        {
            dynamic textFrame = holderShape.TextFrame;
            int hasText;
            try
            {
                hasText = Convert.ToInt32(textFrame.HasText);
            }
            catch (Exception)
            {
                hasText = 0;
            }
            if (hasText == 0)
            {
                return 0;
            }
            dynamic textRange = textFrame.TextRange;
            string before = Convert.ToString(textRange.Text) ?? string.Empty;
            int beforeCount = CountOccurrences(before, find, matchCase);
            if (beforeCount == 0)
            {
                return 0;
            }
            textRange.Replace(find, replace, matchCase ? -1 : 0, 0);
            string after = Convert.ToString(textRange.Text) ?? string.Empty;
            int afterCount = CountOccurrences(after, find, matchCase);
            int replacedHere = Math.Max(0, beforeCount - afterCount);
            if (replacedHere > 0 && hits != null)
            {
                JObject hit = new JObject();
                if (shapeForRef != null)
                {
                    hit["shapeId"] = shapeForRef.Id;
                    hit["shapeName"] = shapeForRef.Name;
                }
                if (!string.IsNullOrEmpty(locationSuffix))
                {
                    hit["location"] = locationSuffix;
                }
                hit["count"] = replacedHere;
                hits.Add(hit);
            }
            return replacedHere;
        }

        private static int CountOccurrences(string text, string find, bool matchCase)
        {
            if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(find))
            {
                return 0;
            }
            StringComparison comparison = matchCase
                ? StringComparison.Ordinal
                : StringComparison.OrdinalIgnoreCase;
            int count = 0;
            int index = 0;
            while ((index = text.IndexOf(find, index, comparison)) >= 0)
            {
                count++;
                index += find.Length;
            }
            return count;
        }
    }
}
