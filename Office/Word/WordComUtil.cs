using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using Newtonsoft.Json.Linq;
using Word = Microsoft.Office.Interop.Word;

namespace Office.WordTools
{
    /// <summary>
    /// 样式读取结果。区分“正常空样式”和“COM API 读取失败”：
    /// Empty 返回空字符串且不是错误；ApiError 必须由调用方显式处理，不能伪装成空样式。
    /// </summary>
    internal enum StyleReadStatus
    {
        Ok,
        Empty,
        ApiError
    }

    /// <summary>
    /// Word COM 通用操作：范围创建、段落定位、文本清洗、样式/表格/图片索引与轻量快照。
    /// 所有返回 COM 对象的方法都要求调用方 finally Release；本类内部对象一律自行释放。
    /// </summary>
    internal static class WordComUtil
    {
        private static readonly Regex WhitespaceRegex = new Regex(@"\s+", RegexOptions.Compiled);

        public static Word.Range CreateRange(Word.Document document, int start, int end)
        {
            if (document == null)
            {
                throw WordArguments.Invalid("当前没有活动文档，无法创建 Word 范围。");
            }
            object startObject = start;
            object endObject = end;
            return document.Range(ref startObject, ref endObject);
        }

        public static int GetContentEnd(Word.Document document)
        {
            if (document == null)
            {
                return 0;
            }
            Word.Range content = null;
            try
            {
                content = document.Content;
                return content.End;
            }
            finally
            {
                ComHelper.Release(content);
            }
        }

        public static int GetParagraphCount(Word.Document document)
        {
            if (document == null)
            {
                return 0;
            }
            Word.Paragraphs paragraphs = null;
            try
            {
                paragraphs = document.Paragraphs;
                return paragraphs == null ? 0 : paragraphs.Count;
            }
            finally
            {
                ComHelper.Release(paragraphs);
            }
        }

        public static int ValidateParagraphIndex(Word.Document document, int paragraphIndex)
        {
            if (paragraphIndex < 1)
            {
                throw WordArguments.Invalid(
                    "paragraphIndex 必须从 1 开始（1 基，指向文档当前真实段落序号）；收到 " +
                    paragraphIndex.ToString(CultureInfo.InvariantCulture) + "。");
            }

            int count = GetParagraphCount(document);
            if (paragraphIndex > count)
            {
                throw WordArguments.Invalid(
                    "第 " + paragraphIndex.ToString(CultureInfo.InvariantCulture) +
                    " 段不存在（当前共 " + count.ToString(CultureInfo.InvariantCulture) +
                    " 段）。请先用 word_list_paragraphs 或 word_get_context 读取真实段号。");
            }
            return count;
        }

        public static Word.Paragraph GetParagraph(Word.Document document, int paragraphIndex)
        {
            ValidateParagraphIndex(document, paragraphIndex);
            Word.Paragraphs paragraphs = null;
            try
            {
                paragraphs = document.Paragraphs;
                return paragraphs[paragraphIndex];
            }
            finally
            {
                ComHelper.Release(paragraphs);
            }
        }

        public static string GetParagraphText(Word.Paragraph paragraph)
        {
            if (paragraph == null)
            {
                return string.Empty;
            }
            Word.Range range = null;
            try
            {
                range = paragraph.Range;
                return CleanParagraphText(range.Text);
            }
            catch
            {
                return string.Empty;
            }
            finally
            {
                ComHelper.Release(range);
            }
        }

        public static int FindParagraphIndexAt(Word.Document document, int position)
        {
            if (document == null)
            {
                return 0;
            }
            Word.Paragraphs paragraphs = null;
            try
            {
                paragraphs = document.Paragraphs;
                int count = paragraphs.Count;
                if (count <= 0)
                {
                    return 0;
                }

                // 段落的 Start 单调递增；二分查找“最后一个 Start <= position 的段落”。
                // 500 段文档从逐段 COM 往返（约 20 秒）降到约 9 次，语义与原线性扫描一致：
                // 边界点归属下一段，文档末尾归属最后一段。
                int low = 1;
                int high = count;
                int candidate = 1;
                while (low <= high)
                {
                    int middle = low + (high - low) / 2;
                    Word.Paragraph paragraph = null;
                    Word.Range range = null;
                    try
                    {
                        paragraph = paragraphs[middle];
                        range = paragraph.Range;
                        if (range.Start <= position)
                        {
                            candidate = middle;
                            low = middle + 1;
                        }
                        else
                        {
                            high = middle - 1;
                        }
                    }
                    finally
                    {
                        ComHelper.Release(range, paragraph);
                    }
                }
                return candidate;
            }
            finally
            {
                ComHelper.Release(paragraphs);
            }
        }

        /// <summary>
        /// 读取范围样式名（兼容旧调用方）。
        /// Ok/Empty 返回样式名或空字符串；ApiError 抛出 OfficeComException（消息含原始 HRESULT），
        /// 不再把 COM 异常伪装成空字符串。需要区分 Empty 与 ApiError 时请用 TryReadStyleName。
        /// </summary>
        public static string ReadStyleName(Word.Range range)
        {
            string styleName;
            string errorMessage;
            StyleReadStatus status = TryReadStyleName(range, out styleName, out errorMessage);
            if (status == StyleReadStatus.ApiError)
            {
                throw new OfficeComException(
                    OfficeErrorCode.INTERNAL_ERROR,
                    "读取段落样式失败：" + errorMessage);
            }
            return styleName;
        }

        /// <summary>
        /// 尝试读取范围样式名，区分三种结果：
        /// Ok（正常返回非空样式名）、Empty（正常返回 null/空，返回 string.Empty，不是错误）、
        /// ApiError（get_Style 抛 COM 异常，errorMessage 含 HRESULT/原始消息）。
        /// </summary>
        internal static StyleReadStatus TryReadStyleName(
            Word.Range range,
            out string styleName,
            out string errorMessage)
        {
            styleName = string.Empty;
            errorMessage = string.Empty;
            if (range == null)
            {
                return StyleReadStatus.Empty;
            }
            object styleObject = null;
            Word.Style style = null;
            try
            {
                styleObject = range.get_Style();
                if (styleObject == null)
                {
                    return StyleReadStatus.Empty;
                }
                style = styleObject as Word.Style;
                string name = style != null
                    ? (style.NameLocal ?? string.Empty)
                    : (styleObject.ToString() ?? string.Empty);
                if (string.IsNullOrEmpty(name))
                {
                    return StyleReadStatus.Empty;
                }
                styleName = name;
                return StyleReadStatus.Ok;
            }
            catch (Exception ex)
            {
                errorMessage = DescribeStyleReadError(ex);
                return StyleReadStatus.ApiError;
            }
            finally
            {
                ComHelper.Release(styleObject, style);
            }
        }

        /// <summary>
        /// 生成样式读取错误文本：保留 OfficeErrorMapper 的中文说明，并确保异常链中的 COMException
        /// 即使被包装也带有 HRESULT。
        /// </summary>
        private static string DescribeStyleReadError(Exception exception)
        {
            string message = OfficeErrorMapper.DescribeException(exception, OfficeApp.Word);
            Exception current = exception;
            while (current != null)
            {
                if (current is System.Runtime.InteropServices.COMException)
                {
                    string hresult = "HRESULT: 0x" +
                        current.HResult.ToString("X8", CultureInfo.InvariantCulture);
                    if (message.IndexOf(hresult, StringComparison.OrdinalIgnoreCase) < 0)
                    {
                        message = message + "（" + hresult + "）";
                    }
                    break;
                }
                current = current.InnerException;
            }
            return message;
        }

        public static string ReadTableStyleName(Word.Table table)
        {
            if (table == null)
            {
                return string.Empty;
            }
            object styleObject = null;
            Word.Style style = null;
            try
            {
                styleObject = table.get_Style();
                if (styleObject == null)
                {
                    return string.Empty;
                }
                style = styleObject as Word.Style;
                return style != null ? (style.NameLocal ?? string.Empty) : styleObject.ToString();
            }
            catch
            {
                return string.Empty;
            }
            finally
            {
                ComHelper.Release(styleObject, style);
            }
        }

        public static bool StyleExists(Word.Document document, string styleName)
        {
            if (document == null || string.IsNullOrWhiteSpace(styleName))
            {
                return false;
            }
            Word.Styles styles = null;
            object styleObject = null;
            try
            {
                styles = document.Styles;
                styleObject = styles[styleName];
                return styleObject != null;
            }
            catch
            {
                return false;
            }
            finally
            {
                ComHelper.Release(styleObject, styles);
            }
        }

        public static string CleanParagraphText(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return string.Empty;
            }
            string cleaned = text.Replace("\r\a", string.Empty)
                                 .Replace("\a", string.Empty)
                                 .Replace("\r", "\n")
                                 .Replace('\v', '\n')
                                 .Replace('\f', '\n');
            return cleaned.TrimEnd('\n');
        }

        public static string CleanCellText(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return string.Empty;
            }
            string cleaned = text.Replace("\r\a", string.Empty)
                                 .Replace("\a", string.Empty)
                                 .Replace("\r", "\n")
                                 .Replace('\v', '\n')
                                 .Replace('\f', '\n');
            return cleaned.TrimEnd('\n');
        }

        /// <summary>
        /// 读取段落文本并按字符位置剔除内联对象（图片/OLE 等），供"可替换文本"场景使用。
        /// 关键：Range.Text 的字符索引与 range.Start 偏移一一对应；先收集
        /// InlineShapes[i].Range.Start - paragraph.Range.Start 作为剔除下标，
        /// 再按从后往前顺序删除，避免下标位移。按位置删除而不是按字符内容删除，
        /// 因此正文中合法的 "/" 不会被误删；仅额外剔除 \u0001 等对象控制字符。
        /// </summary>
        public static string CleanParagraphTextWithoutInlineShapes(
            Word.Paragraph paragraph,
            out int inlineShapeCount)
        {
            inlineShapeCount = 0;
            if (paragraph == null)
            {
                return string.Empty;
            }

            Word.Range range = null;
            Word.InlineShapes inlineShapes = null;
            try
            {
                range = paragraph.Range;
                string rawText = range.Text ?? string.Empty;
                int paragraphStart = range.Start;
                try
                {
                    inlineShapes = range.InlineShapes;
                    inlineShapeCount = inlineShapes == null ? 0 : inlineShapes.Count;
                }
                catch (Exception)
                {
                    // 个别文档/版本读取 InlineShapes 可能失败；此时按纯文本处理。
                    inlineShapes = null;
                    inlineShapeCount = 0;
                }

                if (inlineShapeCount > 0 && rawText.Length > 0)
                {
                    List<int> positions = new List<int>(inlineShapeCount);
                    for (int index = 1; index <= inlineShapeCount; index++)
                    {
                        Word.InlineShape shape = null;
                        Word.Range shapeRange = null;
                        try
                        {
                            shape = inlineShapes[index];
                            shapeRange = shape.Range;
                            int offset = shapeRange.Start - paragraphStart;
                            if (offset >= 0 && offset < rawText.Length)
                            {
                                positions.Add(offset);
                            }
                        }
                        catch (Exception)
                        {
                            // 单个对象位置读取失败时跳过，不影响其余文本提取。
                        }
                        finally
                        {
                            ComHelper.Release(shapeRange, shape);
                        }
                    }

                    positions.Sort();
                    StringBuilder builder = new StringBuilder(rawText);
                    for (int index = positions.Count - 1; index >= 0; index--)
                    {
                        builder.Remove(positions[index], 1);
                    }
                    rawText = builder.ToString();
                }

                string cleaned = CleanParagraphText(rawText);
                StringBuilder withoutControls = new StringBuilder(cleaned.Length);
                foreach (char value in cleaned)
                {
                    if (IsInlineObjectControlChar(value))
                    {
                        continue;
                    }
                    withoutControls.Append(value);
                }
                return withoutControls.ToString();
            }
            finally
            {
                ComHelper.Release(inlineShapes, range);
            }
        }

        private static bool IsInlineObjectControlChar(char value)
        {
            // Word 对象字符：\u0001 内嵌对象、\u0002 脚注/尾注引用、
            // \u0005 批注引用、\u0008 绘图对象。保留 \t/\n 等正常空白。
            return value == '\u0001' || value == '\u0002' ||
                   value == '\u0005' || value == '\u0008';
        }

        public static string NormalizePreview(string text, int maxLength)
        {
            if (string.IsNullOrEmpty(text))
            {
                return string.Empty;
            }
            string normalized = WhitespaceRegex.Replace(text, " ").Trim();
            return Truncate(normalized, maxLength);
        }

        public static string Truncate(string text, int maxLength)
        {
            if (string.IsNullOrEmpty(text))
            {
                return string.Empty;
            }
            if (maxLength <= 0 || text.Length <= maxLength)
            {
                return text;
            }
            return text.Substring(0, maxLength) + "...";
        }

        public static string HashText(string text)
        {
            byte[] bytes = Encoding.UTF8.GetBytes(text ?? string.Empty);
            using (SHA256 sha = SHA256.Create())
            {
                byte[] hash = sha.ComputeHash(bytes);
                StringBuilder builder = new StringBuilder(hash.Length * 2);
                foreach (byte item in hash)
                {
                    builder.Append(item.ToString("x2", CultureInfo.InvariantCulture));
                }
                return builder.ToString();
            }
        }

        public static int CountOccurrences(string text, string find, bool matchCase, bool matchWholeWord)
        {
            if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(find))
            {
                return 0;
            }

            StringComparison comparison = matchCase
                ? StringComparison.Ordinal
                : StringComparison.OrdinalIgnoreCase;
            int count = 0;
            int position = 0;
            while (position <= text.Length - find.Length)
            {
                int found = text.IndexOf(find, position, comparison);
                if (found < 0)
                {
                    break;
                }
                if (!matchWholeWord || IsWholeWordMatch(text, found, find.Length))
                {
                    count++;
                }
                position = found + Math.Max(1, find.Length);
            }
            return count;
        }

        public static JObject GetSelectionSnapshot(Word.Application application, Word.Document document)
        {
            JObject snapshot = new JObject();
            Word.Selection selection = null;
            Word.Range range = null;
            try
            {
                selection = application.Selection;
                if (selection == null)
                {
                    snapshot["exists"] = false;
                    snapshot["error"] = "当前没有有效选区。";
                    return snapshot;
                }
                range = selection.Range;
                string text = range.Text ?? string.Empty;
                snapshot["exists"] = true;
                snapshot["type"] = selection.Type.ToString();
                snapshot["start"] = range.Start;
                snapshot["end"] = range.End;
                snapshot["textLength"] = text.Length;
                snapshot["textHash"] = HashText(text);
                snapshot["preview"] = NormalizePreview(text, 120);
                snapshot["paragraphIndex"] = FindParagraphIndexAt(document, range.Start);
                snapshot["format"] = WordFormatUtil.CaptureRangeFormat(range);
                return snapshot;
            }
            catch (Exception ex)
            {
                snapshot["exists"] = false;
                snapshot["error"] = OfficeErrorMapper.DescribeException(ex, OfficeApp.Word);
                return snapshot;
            }
            finally
            {
                ComHelper.Release(range, selection);
            }
        }

        public static JObject TableSummary(Word.Table table)
        {
            JObject summary = new JObject();
            if (table == null)
            {
                return summary;
            }

            Word.Rows rows = null;
            Word.Columns columns = null;
            try
            {
                rows = table.Rows;
                columns = table.Columns;
                summary["rows"] = rows == null ? 0 : rows.Count;
                summary["columns"] = columns == null ? 0 : columns.Count;
                summary["style"] = ReadTableStyleName(table);
                summary["uniform"] = table.Uniform;
                summary["nestingLevel"] = table.NestingLevel;
                return summary;
            }
            catch (Exception ex)
            {
                summary["error"] = OfficeErrorMapper.DescribeException(ex, OfficeApp.Word);
                return summary;
            }
            finally
            {
                ComHelper.Release(rows, columns);
            }
        }

        public static void ValidateSectionIndex(Word.Document document, int sectionIndex)
        {
            if (sectionIndex < 1)
            {
                throw WordArguments.Invalid("sectionIndex 必须从 1 开始，收到 " + sectionIndex + "。");
            }
            Word.Sections sections = null;
            try
            {
                sections = document.Sections;
                int count = sections == null ? 0 : sections.Count;
                if (sectionIndex > count)
                {
                    throw WordArguments.Invalid(
                        "节索引 " + sectionIndex + " 不存在（当前共 " + count + " 节，1 基）。");
                }
            }
            finally
            {
                ComHelper.Release(sections);
            }
        }

        public static Word.Table GetTable(Word.Document document, int tableIndex)
        {
            if (document == null)
            {
                throw WordArguments.Invalid("当前没有活动文档，无法读取表格。");
            }
            Word.Tables tables = null;
            try
            {
                tables = document.Tables;
                int count = tables == null ? 0 : tables.Count;
                if (tableIndex < 1 || tableIndex > count)
                {
                    throw WordArguments.Invalid(
                        "表格索引 " + tableIndex.ToString(CultureInfo.InvariantCulture) +
                        " 不存在（当前共 " + count.ToString(CultureInfo.InvariantCulture) +
                        " 个表格，1 基）。注意页眉页脚与文本框内的表格不在 doc.Tables 集合。");
                }
                return tables[tableIndex];
            }
            finally
            {
                ComHelper.Release(tables);
            }
        }

        public static void ValidateCellIndex(Word.Table table, int row, int column)
        {
            if (table == null)
            {
                throw WordArguments.Invalid("表格对象为空，无法定位单元格。");
            }
            Word.Rows rows = null;
            Word.Columns columns = null;
            try
            {
                rows = table.Rows;
                columns = table.Columns;
                int rowCount = rows == null ? 0 : rows.Count;
                int columnCount = columns == null ? 0 : columns.Count;
                if (row < 1 || row > rowCount)
                {
                    throw WordArguments.Invalid(
                        "行号 " + row.ToString(CultureInfo.InvariantCulture) +
                        " 越界（当前表格共 " + rowCount.ToString(CultureInfo.InvariantCulture) + " 行，1 基）。");
                }
                if (column < 1 || column > columnCount)
                {
                    throw WordArguments.Invalid(
                        "列号 " + column.ToString(CultureInfo.InvariantCulture) +
                        " 越界（当前表格共 " + columnCount.ToString(CultureInfo.InvariantCulture) + " 列，1 基）。");
                }
            }
            finally
            {
                ComHelper.Release(rows, columns);
            }
        }

        public static Word.Cell GetCell(Word.Table table, int row, int column)
        {
            ValidateCellIndex(table, row, column);
            try
            {
                return table.Cell(row, column);
            }
            catch (Exception ex)
            {
                throw WordArguments.Invalid(
                    "无法读取表格第 " + row.ToString(CultureInfo.InvariantCulture) + " 行第 " +
                    column.ToString(CultureInfo.InvariantCulture) + " 列单元格（表格可能含合并单元格）：" +
                    OfficeErrorMapper.DescribeException(ex, OfficeApp.Word));
            }
        }

        public static int FindTableIndex(Word.Document document, Word.Table table)
        {
            if (document == null || table == null)
            {
                return 0;
            }
            Word.Tables tables = null;
            Word.Range targetRange = null;
            try
            {
                targetRange = table.Range;
                int targetStart = targetRange.Start;
                int targetEnd = targetRange.End;
                tables = document.Tables;
                int count = tables == null ? 0 : tables.Count;
                for (int index = 1; index <= count; index++)
                {
                    Word.Table candidate = null;
                    Word.Range candidateRange = null;
                    try
                    {
                        candidate = tables[index];
                        candidateRange = candidate.Range;
                        if (candidateRange.Start == targetStart && candidateRange.End == targetEnd)
                        {
                            return index;
                        }
                    }
                    finally
                    {
                        ComHelper.Release(candidateRange, candidate);
                    }
                }
                return count;
            }
            finally
            {
                ComHelper.Release(targetRange, tables);
            }
        }

        public static int FindInlineShapeIndex(Word.Document document, Word.InlineShape shape)
        {
            if (document == null || shape == null)
            {
                return 0;
            }
            Word.InlineShapes shapes = null;
            Word.Range targetRange = null;
            try
            {
                targetRange = shape.Range;
                int targetStart = targetRange.Start;
                int targetEnd = targetRange.End;
                shapes = document.InlineShapes;
                int count = shapes == null ? 0 : shapes.Count;
                for (int index = 1; index <= count; index++)
                {
                    Word.InlineShape candidate = null;
                    Word.Range candidateRange = null;
                    try
                    {
                        candidate = shapes[index];
                        candidateRange = candidate.Range;
                        if (candidateRange.Start == targetStart && candidateRange.End == targetEnd)
                        {
                            return index;
                        }
                    }
                    finally
                    {
                        ComHelper.Release(candidateRange, candidate);
                    }
                }
                return count;
            }
            finally
            {
                ComHelper.Release(targetRange, shapes);
            }
        }

        public static int FindShapeIndex(Word.Document document, Word.Shape shape)
        {
            if (document == null || shape == null)
            {
                return 0;
            }
            Word.Shapes shapes = null;
            try
            {
                int targetId = shape.ID;
                shapes = document.Shapes;
                int count = shapes == null ? 0 : shapes.Count;
                for (int index = 1; index <= count; index++)
                {
                    Word.Shape candidate = null;
                    try
                    {
                        candidate = shapes[index];
                        if (candidate.ID == targetId)
                        {
                            return index;
                        }
                    }
                    finally
                    {
                        ComHelper.Release(candidate);
                    }
                }
                return count;
            }
            finally
            {
                ComHelper.Release(shapes);
            }
        }

        public static bool IsPlainTextRange(Word.Range range)
        {
            if (range == null)
            {
                return false;
            }

            Word.Tables tables = null;
            Word.InlineShapes inlineShapes = null;
            Word.ShapeRange shapeRange = null;
            Word.Fields fields = null;
            Word.OMaths equations = null;
            try
            {
                tables = range.Tables;
                inlineShapes = range.InlineShapes;
                shapeRange = range.ShapeRange;
                fields = range.Fields;
                equations = range.OMaths;
                return (tables == null || tables.Count == 0) &&
                       (inlineShapes == null || inlineShapes.Count == 0) &&
                       (shapeRange == null || shapeRange.Count == 0) &&
                       (fields == null || fields.Count == 0) &&
                       (equations == null || equations.Count == 0);
            }
            catch
            {
                return false;
            }
            finally
            {
                ComHelper.Release(equations, fields, shapeRange, inlineShapes, tables);
            }
        }

        /// <summary>
        /// 判断段落是否位于表格单元格内，并返回 1 基表号与单元格行列号。
        /// 优先使用 range.Information[wdWithInTable]，辅以 range.Tables.Count 兜底；
        /// tableIndex 复用 FindTableIndex 的 1 基口径，供 T16 锚点校验复用。
        /// </summary>
        public static bool IsParagraphInTable(
            Word.Paragraph paragraph,
            out int tableIndex,
            out int row,
            out int col)
        {
            tableIndex = 0;
            row = 0;
            col = 0;
            if (paragraph == null)
            {
                return false;
            }

            Word.Range range = null;
            Word.Tables tables = null;
            Word.Table table = null;
            Word.Document rangeDocument = null;
            Word.Cells cells = null;
            Word.Cell cell = null;
            try
            {
                range = paragraph.Range;

                bool inTable;
                bool informationOk = true;
                try
                {
                    object information = range.Information[Word.WdInformation.wdWithInTable];
                    inTable = information != null && Convert.ToBoolean(information);
                }
                catch (Exception)
                {
                    inTable = false;
                    informationOk = false;
                }

                // Information 读取成功且明确不在表格内时直接返回，避免每段创建 Tables 集合。
                if (informationOk && !inTable)
                {
                    return false;
                }

                int tableCount = 0;
                try
                {
                    tables = range.Tables;
                    tableCount = tables == null ? 0 : tables.Count;
                }
                catch (Exception)
                {
                    tables = null;
                    tableCount = 0;
                }
                if (!inTable && tableCount == 0)
                {
                    return false;
                }

                if (tableCount > 0)
                {
                    table = tables[1];
                    rangeDocument = range.Document;
                    tableIndex = FindTableIndex(rangeDocument, table);
                }

                try
                {
                    cells = range.Cells;
                    if (cells != null && cells.Count > 0)
                    {
                        cell = cells[1];
                        row = cell.RowIndex;
                        col = cell.ColumnIndex;
                    }
                }
                catch (Exception)
                {
                    // 合并单元格等场景可能无法读取 Cells[1]；保留 inTable 基础判定。
                }
                return true;
            }
            finally
            {
                ComHelper.Release(cell, cells, table, rangeDocument, tables, range);
            }
        }

        public static void CheckWritable(Word.Document document, string toolName)
        {
            if (document == null)
            {
                throw new OfficeComException(OfficeErrorCode.DOC_NOT_OPEN, "当前没有活动 Word 文档。");
            }
            if (document.ReadOnly)
            {
                throw new OfficeComException(
                    OfficeErrorCode.READ_ONLY,
                    "文档「" + document.Name + "」处于只读状态，工具「" + toolName +
                    "」无法写入。请另存为可写副本，或检查文件属性/是否被其他程序占用。");
            }
            if (document.ProtectionType != Word.WdProtectionType.wdNoProtection)
            {
                throw new OfficeComException(
                    OfficeErrorCode.DOC_PROTECTED,
                    "文档「" + document.Name + "」受保护（ProtectionType=" + document.ProtectionType +
                    "），工具「" + toolName + "」无法写入。请先解除限制编辑/保护后重试。");
            }
        }

        public static int ComputeStatistics(Word.Document document, Word.WdStatistic statistic)
        {
            object missing = Type.Missing;
            return document.ComputeStatistics(statistic, ref missing);
        }

        public static JObject ReadPageSetup(Word.PageSetup pageSetup)
        {
            JObject json = new JObject();
            if (pageSetup == null)
            {
                return json;
            }
            json["topMarginPt"] = (double)pageSetup.TopMargin;
            json["bottomMarginPt"] = (double)pageSetup.BottomMargin;
            json["leftMarginPt"] = (double)pageSetup.LeftMargin;
            json["rightMarginPt"] = (double)pageSetup.RightMargin;
            json["paperSize"] = PaperSizeName(pageSetup.PaperSize);
            json["paperSizeCode"] = (int)pageSetup.PaperSize;
            json["orientation"] = pageSetup.Orientation.ToString();
            json["pageWidthPt"] = (double)pageSetup.PageWidth;
            json["pageHeightPt"] = (double)pageSetup.PageHeight;
            return json;
        }

        public static string PaperSizeName(Word.WdPaperSize paperSize)
        {
            switch (paperSize)
            {
                case Word.WdPaperSize.wdPaperA4:
                    return "A4";
                case Word.WdPaperSize.wdPaperA3:
                    return "A3";
                case Word.WdPaperSize.wdPaperA5:
                    return "A5";
                case Word.WdPaperSize.wdPaperLetter:
                    return "Letter";
                case Word.WdPaperSize.wdPaperLegal:
                    return "Legal";
                case Word.WdPaperSize.wdPaperB4:
                    return "B4";
                case Word.WdPaperSize.wdPaperB5:
                    return "B5";
                case Word.WdPaperSize.wdPaperExecutive:
                    return "Executive";
                default:
                    return paperSize.ToString();
            }
        }

        public static Word.WdPaperSize ParsePaperSize(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw))
            {
                throw WordArguments.Invalid("paperSize 不能为空；支持 A4/A3/A5/Letter/Legal/B4/B5/Executive");
            }
            switch (raw.Trim().ToLowerInvariant())
            {
                case "a4":
                    return Word.WdPaperSize.wdPaperA4;
                case "a3":
                    return Word.WdPaperSize.wdPaperA3;
                case "a5":
                    return Word.WdPaperSize.wdPaperA5;
                case "letter":
                    return Word.WdPaperSize.wdPaperLetter;
                case "legal":
                    return Word.WdPaperSize.wdPaperLegal;
                case "b4":
                    return Word.WdPaperSize.wdPaperB4;
                case "b5":
                    return Word.WdPaperSize.wdPaperB5;
                case "executive":
                    return Word.WdPaperSize.wdPaperExecutive;
                default:
                    throw WordArguments.Invalid("不支持的 paperSize=" + raw +
                                                "；支持 A4/A3/A5/Letter/Legal/B4/B5/Executive");
            }
        }

        public static bool TriStateIsTrue(int value)
        {
            return value != 0;
        }

        public static void Release(params object[] objects)
        {
            ComHelper.Release(objects);
        }

        private static bool IsWholeWordMatch(string text, int start, int length)
        {
            bool leftOk = start == 0 || !IsWordCharacter(text[start - 1]);
            int end = start + length;
            bool rightOk = end >= text.Length || !IsWordCharacter(text[end]);
            return leftOk && rightOk;
        }

        private static bool IsWordCharacter(char value)
        {
            return char.IsLetterOrDigit(value) || value == '_';
        }
    }
}
