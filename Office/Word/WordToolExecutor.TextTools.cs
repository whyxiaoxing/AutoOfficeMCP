using System;
using System.Collections.Generic;
using System.Globalization;
using Newtonsoft.Json.Linq;
using Word = Microsoft.Office.Interop.Word;

namespace Office.WordTools
{
    public sealed partial class WordToolExecutor
    {
        private void RegisterTextHandlers(
            Dictionary<string, Func<Word.Application, JObject, OperationResult>> handlers)
        {
            handlers[WordToolNames.InsertText] = HandleInsertText;
            handlers[WordToolNames.FormatText] = HandleFormatText;
            handlers[WordToolNames.ReplaceText] = HandleReplaceText;
            handlers[WordToolNames.DeleteText] = HandleDeleteText;
            handlers[WordToolNames.ApplyStyle] = HandleApplyStyle;
            handlers[WordToolNames.SetParagraphFormat] = HandleSetParagraphFormat;
            handlers[WordToolNames.ClearFormat] = HandleClearFormat;
            handlers[WordToolNames.ApplyAsRevision] = HandleApplyAsRevision;
        }

        private OperationResult HandleInsertText(Word.Application application, JObject arguments)
        {
            WordArguments args = new WordArguments(arguments);
            string content = args.RequireText("content");
            string position = (args.GetOptionalString("position", "cursor") ?? "cursor").Trim().ToLowerInvariant();
            if (position != "cursor" && position != "start" && position != "end" && position != "paragraph")
            {
                return OperationResult.Failed(
                    OfficeErrorCode.INVALID_PARAMS,
                    "position 只支持 cursor/start/end/paragraph，收到 " + position + "。");
            }
            int? paragraphIndex = args.GetOptionalInt("paragraphIndex");
            if (position == "paragraph" && !paragraphIndex.HasValue)
            {
                return OperationResult.Failed(
                    OfficeErrorCode.INVALID_PARAMS,
                    "position=paragraph 时必须提供 paragraphIndex（1 基，指向插入位置之前的段落）。");
            }
            bool ensureNewParagraph = args.GetOptionalBool("ensureNewParagraph", false);
            bool trimTrailingBreak = args.GetOptionalBool("trimTrailingBreak", false);

            string requestedContent = WordFormatUtil.NormalizeForWord(content);
            return RunWriteTool(
                application,
                WordToolNames.InsertText,
                false,
                delegate(Word.Document document)
                {
                    if (position == "start")
                    {
                        return new WordWriteTarget(0, 0, "文档开头", "Word:DocumentStart", true, false);
                    }
                    if (position == "end")
                    {
                        int end = Math.Max(0, WordComUtil.GetContentEnd(document) - 1);
                        return new WordWriteTarget(end, end, "文档末尾", "Word:DocumentEnd", true, false);
                    }
                    if (position == "paragraph")
                    {
                        Word.Paragraph paragraph = null;
                        Word.Range range = null;
                        try
                        {
                            paragraph = WordComUtil.GetParagraph(document, paragraphIndex.Value);
                            range = paragraph.Range;
                            int start = range.Start;
                            return new WordWriteTarget(
                                start,
                                start,
                                "第 " + paragraphIndex.Value + " 段起点",
                                "Word:Paragraph:" + paragraphIndex.Value,
                                true,
                                false);
                        }
                        finally
                        {
                            ComHelper.Release(range, paragraph);
                        }
                    }
                    return WordWriteTargets.Selection(application, "当前光标位置", "Word:Selection", false, false);
                },
                delegate(Word.Document document, WordWriteTarget target)
                {
                    Word.Selection selection = null;
                    Word.Range verificationRange = null;
                    try
                    {
                        string normalized = BuildInsertTextContent(
                            document, position, requestedContent, ensureNewParagraph, trimTrailingBreak);
                        int afterStart = target.Start;
                        int afterEnd = target.End;
                        if (position == "start")
                        {
                            int length = WordTextWriter.InsertAtStart(document, normalized);
                            afterStart = 0;
                            afterEnd = length;
                        }
                        else if (position == "end")
                        {
                            int beforeEnd = WordComUtil.GetContentEnd(document);
                            int length = WordTextWriter.InsertAtEnd(document, normalized);
                            afterStart = Math.Max(0, beforeEnd - 1);
                            afterEnd = afterStart + length;
                        }
                        else if (position == "paragraph")
                        {
                            int insertStart = target.Start;
                            int length = WordTextWriter.InsertAtPosition(document, insertStart, normalized);
                            afterStart = insertStart;
                            afterEnd = insertStart + length;
                        }
                        else
                        {
                            selection = application.Selection;
                            WordTextWriter.TypeText(selection, normalized);
                            Word.Range selectionRange = null;
                            try
                            {
                                selectionRange = selection.Range;
                                afterEnd = selectionRange.End;
                                afterStart = Math.Max(0, afterEnd - normalized.Length);
                            }
                            finally
                            {
                                ComHelper.Release(selectionRange);
                            }
                        }

                        string actualText = string.Empty;
                        try
                        {
                            verificationRange = WordComUtil.CreateRange(document, afterStart, afterEnd);
                            actualText = verificationRange.Text ?? string.Empty;
                        }
                        finally
                        {
                            ComHelper.Release(verificationRange);
                        }

                        bool verified = string.Equals(
                            WordFormatUtil.NormalizeForCompare(actualText),
                            WordFormatUtil.NormalizeForCompare(normalized),
                            StringComparison.Ordinal);

                        JObject data = new JObject();
                        data["position"] = position;
                        data["paragraphIndex"] = paragraphIndex.HasValue ? paragraphIndex.Value : 0;
                        data["ensureNewParagraph"] = ensureNewParagraph;
                        data["trimTrailingBreak"] = trimTrailingBreak;
                        data["requestedCharacters"] = normalized.Length;
                        data["insertedRangeStart"] = afterStart;
                        data["insertedRangeEnd"] = afterEnd;
                        data["verified"] = verified;
                        data["actualPreview"] = WordComUtil.NormalizePreview(actualText, 160);

                        if (!verified)
                        {
                            return WordWriteResult.Fail(
                                OfficeErrorCode.PARTIAL_APPLY,
                                "文本写入后回读不一致：期望 " + normalized.Length + " 个字符，实际回读「" +
                                WordComUtil.NormalizePreview(actualText, 80) + "」。请检查选区是否仍有效、文档是否受保护。",
                                data,
                                true);
                        }

                        string message = position == "start"
                            ? "已在文档开头插入 " + normalized.Length + " 个字符。"
                            : (position == "end"
                                ? "已在文档末尾追加 " + normalized.Length + " 个字符（Content.InsertAfter，不额外新建段落）。"
                                : (position == "paragraph"
                                    ? "已在第 " + paragraphIndex.Value + " 段起点前插入 " +
                                      normalized.Length + " 个字符。"
                                    : "已在光标处写入 " + normalized.Length + " 个字符。"));
                        WordWriteResult result = WordWriteResult.Ok(message, data, normalized.Length > 0);
                        result.WithAfterRange(afterStart, afterEnd);
                        result.AddTargetRef(position == "cursor"
                            ? "Word:Selection"
                            : (position == "paragraph"
                                ? "Word:Paragraph:" + paragraphIndex.Value
                                : "Word:Document"));
                        return result;
                    }
                    finally
                    {
                        ComHelper.Release(verificationRange, selection);
                    }
                });
        }

        /// <summary>
        /// position=end 的边界处理：ensureNewParagraph 在末尾非空段前补一个段落标记；
        /// trimTrailingBreak 去掉 content 末尾多余的段落标记，避免留下尾部空段。
        /// 其余 position 不做隐式增删，换行完全由 content 决定。
        /// </summary>
        private static string BuildInsertTextContent(
            Word.Document document,
            string position,
            string normalizedContent,
            bool ensureNewParagraph,
            bool trimTrailingBreak)
        {
            string content = normalizedContent ?? string.Empty;
            if (!string.Equals(position, "end", StringComparison.Ordinal))
            {
                return content;
            }
            if (ensureNewParagraph && content.Length > 0 &&
                !content.StartsWith("\r", StringComparison.Ordinal) &&
                !IsLastParagraphEmpty(document))
            {
                content = "\r" + content;
            }
            if (trimTrailingBreak)
            {
                content = content.TrimEnd('\r');
            }
            return content;
        }

        private static bool IsLastParagraphEmpty(Word.Document document)
        {
            int count = WordComUtil.GetParagraphCount(document);
            if (count <= 0)
            {
                return true;
            }
            Word.Paragraph paragraph = null;
            Word.Range range = null;
            try
            {
                paragraph = WordComUtil.GetParagraph(document, count);
                range = paragraph.Range;
                string text = WordComUtil.CleanParagraphText(range.Text);
                return string.IsNullOrWhiteSpace(text);
            }
            finally
            {
                ComHelper.Release(range, paragraph);
            }
        }

        private OperationResult HandleFormatText(Word.Application application, JObject arguments)
        {
            WordArguments args = new WordArguments(arguments);
            WordFontRequest request = new WordFontRequest();
            request.Bold = ReadNullableBool(args, "bold");
            request.Italic = ReadNullableBool(args, "italic");
            request.UnderlineStyle = args.Has("underlineStyle")
                ? args.GetOptionalString("underlineStyle", null)
                : null;
            request.UnderlineEnabled = ReadNullableBool(args, "underline");
            request.Subscript = ReadNullableBool(args, "subscript");
            request.Superscript = ReadNullableBool(args, "superscript");
            request.StrikeThrough = ReadNullableBool(args, "strikethrough");
            request.DoubleStrikeThrough = ReadNullableBool(args, "doubleStrikethrough");
            request.SmallCaps = ReadNullableBool(args, "smallCaps");
            request.AllCaps = ReadNullableBool(args, "allCaps");
            request.FontSize = args.GetOptionalDouble("fontSize");
            request.FontName = args.Has("fontName") ? args.GetOptionalString("fontName", null) : null;
            request.CharacterSpacing = args.GetOptionalDouble("characterSpacing");
            if (args.Has("color"))
            {
                request.Color = WordFormatUtil.ParseColor(args.GetOptionalString("color", null));
            }
            if (args.Has("highlightColor"))
            {
                request.HighlightColor = WordFormatUtil.ParseHighlight(args.GetOptionalString("highlightColor", null));
            }
            if (request.Subscript == true && request.Superscript == true)
            {
                return OperationResult.Failed(
                    OfficeErrorCode.INVALID_PARAMS,
                    "subscript 与 superscript 不能同时为 true。");
            }
            if (!request.HasAny)
            {
                return OperationResult.Failed(
                    OfficeErrorCode.INVALID_PARAMS,
                    "word_format_text 至少需要一个格式属性。收到 keys=" + args.DescribeKeys() +
                    "；支持 bold/italic/underlineStyle/subscript/superscript/strikethrough/" +
                    "doubleStrikethrough/fontSize/fontName/color/highlightColor/smallCaps/allCaps/characterSpacing");
            }

            string rangeMode = (args.GetOptionalString("range", "selection") ?? "selection")
                .Trim().ToLowerInvariant();
            if (rangeMode != "selection" && rangeMode != "all" && rangeMode != "document" && rangeMode != "全文")
            {
                return OperationResult.Failed(
                    OfficeErrorCode.INVALID_PARAMS,
                    "range 只支持 selection/all，收到 " + rangeMode + "。");
            }
            bool all = rangeMode == "all" || rangeMode == "document" || rangeMode == "全文";
            bool snapshotCapable = !request.HighlightColor.HasValue;

            return RunWriteTool(
                application,
                WordToolNames.FormatText,
                false,
                delegate(Word.Document document)
                {
                    if (all)
                    {
                        Word.Range content = null;
                        try
                        {
                            content = document.Content;
                            return new WordWriteTarget(
                                content.Start, content.End, "全文", "Word:Document",
                                snapshotCapable, false);
                        }
                        finally
                        {
                            ComHelper.Release(content);
                        }
                    }
                    Word.Selection selection = null;
                    Word.Range range = null;
                    try
                    {
                        selection = application.Selection;
                        range = selection == null ? null : selection.Range;
                        if (range == null)
                        {
                            throw WordArguments.Invalid("当前没有有效选区，无法设置字体格式。");
                        }
                        return new WordWriteTarget(
                            range.Start, range.End, "当前选区", "Word:Selection",
                            snapshotCapable, false);
                    }
                    finally
                    {
                        ComHelper.Release(range, selection);
                    }
                },
                delegate(Word.Document document, WordWriteTarget target)
                {
                    Word.Selection selection = null;
                    Word.Range range = null;
                    try
                    {
                        if (all)
                        {
                            range = document.Content;
                        }
                        else
                        {
                            selection = application.Selection;
                            range = selection == null ? null : selection.Range;
                        }
                        if (range == null)
                        {
                            return WordWriteResult.Fail(
                                OfficeErrorCode.INVALID_PARAMS,
                                "当前没有有效选区，range=selection 无法设置格式；可改用 range=all。",
                                null,
                                false);
                        }

                        WordFontApplyResult applied = WordFontApplier.ApplyAndVerify(range, request);
                        JObject data = new JObject();
                        data["range"] = all ? "all" : "selection";
                        data["rangeLength"] = range.End - range.Start;
                        data["applied"] = applied.Applied;
                        data["verification"] = applied.Verification;
                        data["allMatched"] = applied.AllMatched;

                        if (!applied.AllMatched)
                        {
                            return WordWriteResult.Fail(
                                OfficeErrorCode.INVALID_PARAMS,
                                "字体格式回读不一致：" + applied.FirstFailure +
                                "。请根据 verification 中 expected/actual 调整参数或检查选区。",
                                data,
                                applied.Changed);
                        }

                        string message = "已对" + (all ? "全文" : "当前选区") + "设置 " +
                                         (int)applied.Verification.Count + " 项字体格式，回读全部一致。";
                        return WordWriteResult.Ok(message, data, applied.Changed);
                    }
                    finally
                    {
                        ComHelper.Release(range, selection);
                    }
                });
        }

        private OperationResult HandleReplaceText(Word.Application application, JObject arguments)
        {
            WordArguments args = new WordArguments(arguments);
            string findText = args.RequireString("find");
            string replaceText = args.Has("replace") ? args.GetOptionalString("replace", string.Empty) : string.Empty;
            bool matchCase = args.GetOptionalBool("matchCase", false);
            bool matchWholeWord = args.GetOptionalBool("matchWholeWord", false);
            bool skipToc = args.GetOptionalBool("skipToc", true);
            JObject format = args.GetOptionalObject("format");
            if (format != null)
            {
                return HandleReplaceTextWithFormat(
                    application, findText, replaceText, matchCase, matchWholeWord, skipToc, format);
            }

            return RunWriteTool(
                application,
                WordToolNames.ReplaceText,
                false,
                delegate(Word.Document document)
                {
                    return WordWriteTargets.Document(
                        document, "文档正文", "Word:Document", true, false);
                },
                delegate(Word.Document document, WordWriteTarget target)
                {
                    Word.Range content = null;
                    try
                    {
                        int tocCount;
                        List<ReplaceTextSpan> spans = GetNonTocReplaceTextSpans(document, skipToc, out tocCount);
                        content = document.Content;
                        string text = content == null ? string.Empty : (content.Text ?? string.Empty);
                        int expectedCount = CountOccurrencesInSpans(
                            document, spans, findText, matchCase, matchWholeWord);
                        bool replacementContainsFind = !string.IsNullOrEmpty(replaceText) &&
                                                       WordComUtil.CountOccurrences(
                                                           replaceText, findText, matchCase, matchWholeWord) > 0;
                        bool executed = false;
                        // 从后往前替换：后段的长度变化不会移动前段的字符位置。
                        for (int index = spans.Count - 1; index >= 0; index--)
                        {
                            Word.Range segment = null;
                            Word.Find find = null;
                            try
                            {
                                segment = WordComUtil.CreateRange(
                                    document, spans[index].Start, spans[index].End);
                                find = segment.Find;
                                bool segmentExecuted = ReplaceAllInRange(
                                    find, findText, replaceText, matchCase, matchWholeWord);
                                executed = executed || segmentExecuted;
                            }
                            finally
                            {
                                ComHelper.Release(find, segment);
                            }
                        }

                        // ReplaceAll 返回后回读正文：changed 与替换次数都必须由写后事实支撑，
                        // 不能仅凭 Find.Execute 的返回值宣称成功。
                        string afterText;
                        Word.Range afterContent = null;
                        try
                        {
                            afterContent = document.Content;
                            afterText = afterContent == null ? string.Empty : (afterContent.Text ?? string.Empty);
                        }
                        finally
                        {
                            ComHelper.Release(afterContent);
                        }
                        bool changed = !string.Equals(text, afterText, StringComparison.Ordinal);
                        int remaining = 0;
                        if (changed && !replacementContainsFind)
                        {
                            // 替换会移动后续区段的字符位置，必须重新枚举 TOC 区间后再统计残留。
                            List<ReplaceTextSpan> afterSpans = GetNonTocReplaceTextSpans(document, skipToc, out _);
                            remaining = CountOccurrencesInSpans(
                                document, afterSpans, findText, matchCase, matchWholeWord);
                        }
                        bool tocSkipped = skipToc && tocCount > 0;
                        int actualCount = expectedCount;
                        bool countVerified = false;
                        string countSource = "pre-scan";
                        if (changed)
                        {
                            if (!replacementContainsFind)
                            {
                                actualCount = Math.Max(0, expectedCount - remaining);
                                countVerified = remaining == 0;
                                countSource = countVerified ? "content-diff" : "content-diff-partial";
                            }
                            else
                            {
                                int unit = replaceText.Length - findText.Length;
                                int delta = afterText.Length - text.Length;
                                if (unit != 0 && delta % unit == 0 && delta / unit >= 0)
                                {
                                    actualCount = delta / unit;
                                    countVerified = true;
                                    countSource = "length-delta";
                                }
                                else if (actualCount == 0)
                                {
                                    // 替换文本包含查找文本且长度相同（如大小写变化），无法用
                                    // 内容或长度差独立计数；至少发生了一次真实替换。
                                    actualCount = 1;
                                    countSource = "lower-bound";
                                }
                                else
                                {
                                    countSource = "pre-scan";
                                }
                            }
                        }
                        else
                        {
                            actualCount = 0;
                            countVerified = true;
                            countSource = "content-diff";
                        }

                        JObject data = new JObject();
                        data["find"] = findText;
                        data["replace"] = replaceText;
                        data["matchCase"] = matchCase;
                        data["matchWholeWord"] = matchWholeWord;
                        data["skipToc"] = skipToc;
                        data["tocSkipped"] = tocSkipped;
                        data["tocCount"] = tocCount;
                        data["replacementCount"] = actualCount;
                        data["replacementCountVerified"] = countVerified;
                        data["replacementCountSource"] = countSource;
                        data["preScanCount"] = expectedCount;
                        data["remainingMatches"] = remaining;
                        data["replaceAllExecuted"] = executed;
                        data["documentTextLengthBefore"] = text.Length;
                        data["documentTextLengthAfter"] = afterText.Length;
                        if (!skipToc && tocCount > 0)
                        {
                            data["warning"] =
                                "skipToc=false：目录可能被修改，请自行调用 " +
                                "word_field_update_all includeToc=true 刷新目录；本工具不会自动更新目录。";
                        }

                        if (!changed)
                        {
                            if (executed && expectedCount > 0)
                            {
                                return WordWriteResult.Fail(
                                    OfficeErrorCode.PARTIAL_APPLY,
                                    "Word 报告 ReplaceAll 已执行，但正文文本前后完全一致；未确认任何替换生效。" +
                                    "请用 word_read_selection 核对实际内容。",
                                    data,
                                    false);
                            }
                            return WordWriteResult.Ok(
                                "未找到匹配文本「" + WordComUtil.Truncate(findText, 40) + "」" +
                                (tocSkipped ? "（已跳过目录区段）" : string.Empty) + "，文档未修改。",
                                data,
                                false);
                        }

                        if (!executed)
                        {
                            return WordWriteResult.Fail(
                                OfficeErrorCode.PARTIAL_APPLY,
                                "正文已发生变化，但 Word ReplaceAll 返回 false；实际替换约 " + actualCount +
                                " 处。请用 word_read_selection 核对实际内容。",
                                data,
                                true);
                        }

                        if (remaining > 0)
                        {
                            return WordWriteResult.Fail(
                                OfficeErrorCode.PARTIAL_APPLY,
                                "ReplaceAll 执行后正文仍残留 " + remaining + " 处匹配「" +
                                WordComUtil.Truncate(findText, 40) + "」，已替换约 " + actualCount +
                                " 处；请核对 matchCase/matchWholeWord 或手动复查。",
                                data,
                                true);
                        }

                        string countNote = countVerified
                            ? string.Empty
                            : "（替换次数未能独立复核，来源：" + countSource + "）";
                        string tocNote = tocSkipped
                            ? "（已跳过 " + tocCount + " 个目录区段；目录未更新，如需同步请调用 " +
                              "word_field_update_all includeToc=true）"
                            : string.Empty;
                        return WordWriteResult.Ok(
                            "已替换 " + actualCount + " 处「" + WordComUtil.Truncate(findText, 30) +
                            "」→「" + WordComUtil.Truncate(replaceText, 30) + "」。" + countNote + tocNote,
                            data,
                            true);
                    }
                    finally
                    {
                        ComHelper.Release(content);
                    }
                },
                true);
        }

        /// <summary>TOC 之外的一段连续正文字符区间（与 Word Range 的字符位置一致）。</summary>
        private sealed class ReplaceTextSpan
        {
            public ReplaceTextSpan(int start, int end)
            {
                Start = start;
                End = end;
            }

            public int Start { get; private set; }

            public int End { get; private set; }
        }

        /// <summary>
        /// 计算非 TOC 正文区段。skipToc=true 时枚举 document.TablesOfContents，并把
        /// document.Content 按 TOC 字符区间切分成多段；skipToc=false 时返回整个正文区间。
        /// 区间按 Start 升序排列，互不重叠。
        /// </summary>
        private static List<ReplaceTextSpan> GetNonTocReplaceTextSpans(
            Word.Document document,
            bool skipToc,
            out int tocCount)
        {
            tocCount = 0;
            List<ReplaceTextSpan> tocSpans = new List<ReplaceTextSpan>();
            Word.TablesOfContents contents = null;
            try
            {
                contents = document.TablesOfContents;
                tocCount = contents == null ? 0 : contents.Count;
                if (skipToc)
                {
                    for (int index = 1; index <= tocCount; index++)
                    {
                        Word.TableOfContents toc = null;
                        Word.Range tocRange = null;
                        try
                        {
                            toc = contents[index];
                            tocRange = toc == null ? null : toc.Range;
                            if (tocRange != null)
                            {
                                tocSpans.Add(new ReplaceTextSpan(tocRange.Start, tocRange.End));
                            }
                        }
                        finally
                        {
                            ComHelper.Release(tocRange, toc);
                        }
                    }
                }
            }
            finally
            {
                ComHelper.Release(contents);
            }

            List<ReplaceTextSpan> spans = new List<ReplaceTextSpan>();
            Word.Range content = null;
            int contentStart;
            int contentEnd;
            try
            {
                content = document.Content;
                contentStart = content == null ? 0 : content.Start;
                contentEnd = content == null ? 0 : content.End;
            }
            finally
            {
                ComHelper.Release(content);
            }

            if (contentEnd <= contentStart)
            {
                return spans;
            }
            if (!skipToc || tocSpans.Count == 0)
            {
                spans.Add(new ReplaceTextSpan(contentStart, contentEnd));
                return spans;
            }

            tocSpans.Sort(delegate(ReplaceTextSpan left, ReplaceTextSpan right)
            {
                return left.Start.CompareTo(right.Start);
            });

            int cursor = contentStart;
            foreach (ReplaceTextSpan tocSpan in tocSpans)
            {
                int tocStart = Math.Min(contentEnd, Math.Max(contentStart, tocSpan.Start));
                int tocEnd = Math.Min(contentEnd, Math.Max(tocStart, tocSpan.End));
                if (tocEnd <= cursor)
                {
                    continue;
                }
                if (tocStart > cursor)
                {
                    spans.Add(new ReplaceTextSpan(cursor, tocStart));
                }
                cursor = Math.Max(cursor, tocEnd);
            }
            if (cursor < contentEnd)
            {
                spans.Add(new ReplaceTextSpan(cursor, contentEnd));
            }
            return spans;
        }

        /// <summary>只在非 TOC 区段内统计 find 出现次数，避免把目录域缓存文本计入。</summary>
        private static int CountOccurrencesInSpans(
            Word.Document document,
            List<ReplaceTextSpan> spans,
            string findText,
            bool matchCase,
            bool matchWholeWord)
        {
            int total = 0;
            foreach (ReplaceTextSpan span in spans)
            {
                Word.Range range = null;
                try
                {
                    range = WordComUtil.CreateRange(document, span.Start, span.End);
                    total += WordComUtil.CountOccurrences(
                        range.Text ?? string.Empty, findText, matchCase, matchWholeWord);
                }
                finally
                {
                    ComHelper.Release(range);
                }
            }
            return total;
        }

        /// <summary>
        /// 在单个 Range 内执行 ReplaceAll。必须使用 wdFindStop：TOC 区段已被切出，
        /// 不能让 Find 越过当前 Range 继续搜索。
        /// </summary>
        private static bool ReplaceAllInRange(
            Word.Find find,
            string findText,
            string replaceText,
            bool matchCase,
            bool matchWholeWord)
        {
            if (find == null)
            {
                throw WordArguments.Invalid("Word Find 对象不可用，无法执行查找替换。");
            }

            find.ClearFormatting();
            find.Replacement.ClearFormatting();
            find.Text = findText;
            find.Replacement.Text = replaceText ?? string.Empty;
            find.Forward = true;
            find.Wrap = Word.WdFindWrap.wdFindStop;
            find.MatchCase = matchCase;
            find.MatchWholeWord = matchWholeWord;
            find.MatchWildcards = false;
            find.Format = false;

            object missing = Type.Missing;
            object replaceAll = Word.WdReplace.wdReplaceAll;
            return find.Execute(
                ref missing, ref missing, ref missing, ref missing, ref missing,
                ref missing, ref missing, ref missing, ref missing, ref missing,
                ref replaceAll, ref missing, ref missing, ref missing, ref missing);
        }

        private OperationResult HandleDeleteText(Word.Application application, JObject arguments)
        {
            WordArguments args = new WordArguments(arguments);
            string rangeMode = (args.GetOptionalString("range", "selection") ?? "selection")
                .Trim().ToLowerInvariant();
            bool all = rangeMode == "all" || rangeMode == "document" || rangeMode == "全文";
            if (!all && rangeMode != "selection")
            {
                return OperationResult.Failed(
                    OfficeErrorCode.INVALID_PARAMS,
                    "range 只支持 selection/all，收到 " + rangeMode + "。");
            }

            return RunWriteTool(
                application,
                WordToolNames.DeleteText,
                false,
                delegate(Word.Document document)
                {
                    if (all)
                    {
                        Word.Range content = null;
                        try
                        {
                            content = document.Content;
                            return new WordWriteTarget(
                                content.Start, content.End, "全文", "Word:Document",
                                WordComUtil.IsPlainTextRange(content), false);
                        }
                        finally
                        {
                            ComHelper.Release(content);
                        }
                    }
                    return WordWriteTargets.Selection(
                        application, "当前选区", "Word:Selection", true, false);
                },
                delegate(Word.Document document, WordWriteTarget target)
                {
                    Word.Selection selection = null;
                    Word.Range range = null;
                    try
                    {
                        if (all)
                        {
                            range = document.Content;
                        }
                        else
                        {
                            selection = application.Selection;
                            range = selection == null ? null : selection.Range;
                        }
                        if (range == null)
                        {
                            return WordWriteResult.Fail(
                                OfficeErrorCode.INVALID_PARAMS,
                                "当前没有有效选区，range=selection 无法删除；可改用 range=all。",
                                null,
                                false);
                        }

                        string deletedText = range.Text ?? string.Empty;
                        int deletedCharacters = deletedText.Length;
                        if (deletedCharacters > 0)
                        {
                            object missing = Type.Missing;
                            range.Delete(ref missing, ref missing);
                        }

                        JObject data = new JObject();
                        data["range"] = all ? "all" : "selection";
                        data["deletedCharacters"] = deletedCharacters;
                        data["deletedPreview"] = WordComUtil.NormalizePreview(deletedText, 80);

                        WordWriteResult result = deletedCharacters == 0
                            ? WordWriteResult.Ok("目标选区为空，未删除任何内容。", data, false)
                            : WordWriteResult.Ok(
                                "已删除" + (all ? "全文" : "当前选区") + " " + deletedCharacters + " 个字符。",
                                data,
                                true);
                        result.WithAfterRange(target.Start, target.Start);
                        return result;
                    }
                    finally
                    {
                        ComHelper.Release(range, selection);
                    }
                });
        }

        private OperationResult HandleApplyStyle(Word.Application application, JObject arguments)
        {
            WordArguments args = new WordArguments(arguments);
            string styleRequested = args.RequireString("styleName");
            string rangeMode = (args.GetOptionalString("range", "selection") ?? "selection")
                .Trim().ToLowerInvariant();
            int? paragraphIndex = args.GetOptionalInt("paragraphIndex");
            List<int> paragraphIndexes = args.GetOptionalIntList("paragraphIndexes");
            bool paragraphBatch = paragraphIndexes != null && paragraphIndexes.Count > 0;
            if (!paragraphBatch && (rangeMode == "paragraph" || paragraphIndex.HasValue))
            {
                if (!paragraphIndex.HasValue)
                {
                    return OperationResult.Failed(
                        OfficeErrorCode.INVALID_PARAMS,
                        "range=paragraph 时必须提供 paragraphIndex（1 基）。");
                }
                paragraphBatch = true;
                paragraphIndexes = new List<int>();
                paragraphIndexes.Add(paragraphIndex.Value);
            }
            bool all = rangeMode == "all" || rangeMode == "document" || rangeMode == "全文";

            return RunWriteTool(
                application,
                WordToolNames.ApplyStyle,
                false,
                delegate(Word.Document document)
                {
                    if (paragraphBatch)
                    {
                        return WordWriteTargets.None("批量段落样式", "Word:Paragraphs");
                    }
                    if (all)
                    {
                        return WordWriteTargets.Document(
                            document, "全文", "Word:Document", false, true);
                    }
                    return WordWriteTargets.Selection(
                        application, "当前选区", "Word:Selection", false, true);
                },
                delegate(Word.Document document, WordWriteTarget target)
                {
                    string resolvedStyle = WordStyleCatalog.ResolveStyleName(document, styleRequested);
                    // failures 只收 set_Style 本身抛出的 API 异常（以及非法段号）；
                    // 回读 API 错误写 readbackErrors，仅作警告，不计失败。
                    JArray failures = new JArray();
                    JArray readbackErrors = new JArray();
                    JArray appliedTargets = new JArray();
                    int appliedParagraphs = 0;

                    if (paragraphBatch)
                    {
                        List<int> sorted = new List<int>(paragraphIndexes);
                        sorted.Sort();
                        sorted.Reverse();
                        int paragraphCount = WordComUtil.GetParagraphCount(document);
                        foreach (int index in sorted)
                        {
                            if (index < 1 || index > paragraphCount)
                            {
                                failures.Add(new JObject
                                {
                                    { "paragraphIndex", index },
                                    { "message", "第 " + index + " 段不存在（当前共 " + paragraphCount + " 段）" }
                                });
                                continue;
                            }
                            Word.Paragraph paragraph = null;
                            Word.Range range = null;
                            try
                            {
                                try
                                {
                                    paragraph = WordComUtil.GetParagraph(document, index);
                                    range = paragraph.Range;
                                    object styleObject = resolvedStyle;
                                    range.set_Style(ref styleObject);
                                }
                                catch (Exception ex)
                                {
                                    // 只有 set_Style 本身抛出的 API 异常才计为失败。
                                    failures.Add(new JObject
                                    {
                                        { "paragraphIndex", index },
                                        { "message", OfficeErrorMapper.DescribeException(ex, OfficeApp.Word) }
                                    });
                                    continue;
                                }

                                // set_Style 成功即视为写入成功；回读只用于补充实际样式。
                                appliedParagraphs++;
                                JObject appliedTarget = new JObject();
                                appliedTarget["paragraphIndex"] = index;
                                string actualStyle;
                                string styleReadError;
                                StyleReadStatus styleStatus = WordComUtil.TryReadStyleName(
                                    range, out actualStyle, out styleReadError);
                                if (styleStatus == StyleReadStatus.ApiError)
                                {
                                    // 写操作已经成功；回读 API 错误只记警告，不计 failures。
                                    appliedTarget["style"] = string.Empty;
                                    appliedTarget["styleReadError"] = styleReadError;
                                    readbackErrors.Add(new JObject
                                    {
                                        { "paragraphIndex", index },
                                        { "styleReadError", styleReadError }
                                    });
                                }
                                else
                                {
                                    appliedTarget["style"] = actualStyle;
                                }
                                appliedTargets.Add(appliedTarget);
                            }
                            finally
                            {
                                ComHelper.Release(range, paragraph);
                            }
                        }
                    }
                    else
                    {
                        Word.Selection selection = null;
                        Word.Range range = null;
                        try
                        {
                            if (all)
                            {
                                range = document.Content;
                            }
                            else
                            {
                                selection = application.Selection;
                                range = selection == null ? null : selection.Range;
                            }
                            if (range == null)
                            {
                                failures.Add(new JObject { { "message", "当前没有有效选区。" } });
                            }
                            else
                            {
                                bool styleApplied = false;
                                try
                                {
                                    object styleObject = resolvedStyle;
                                    range.set_Style(ref styleObject);
                                    styleApplied = true;
                                }
                                catch (Exception ex)
                                {
                                    failures.Add(new JObject
                                    {
                                        { "message", OfficeErrorMapper.DescribeException(ex, OfficeApp.Word) }
                                    });
                                }

                                if (styleApplied)
                                {
                                    appliedParagraphs = 1;
                                    JObject appliedTarget = new JObject();
                                    appliedTarget["range"] = all ? "all" : "selection";
                                    string actualStyle;
                                    string styleReadError;
                                    StyleReadStatus styleStatus = WordComUtil.TryReadStyleName(
                                        range, out actualStyle, out styleReadError);
                                    if (styleStatus == StyleReadStatus.ApiError)
                                    {
                                        appliedTarget["style"] = string.Empty;
                                        appliedTarget["styleReadError"] = styleReadError;
                                        readbackErrors.Add(new JObject
                                        {
                                            { "range", all ? "all" : "selection" },
                                            { "styleReadError", styleReadError }
                                        });
                                    }
                                    else
                                    {
                                        appliedTarget["style"] = actualStyle;
                                    }
                                    appliedTargets.Add(appliedTarget);
                                }
                            }
                        }
                        finally
                        {
                            ComHelper.Release(range, selection);
                        }
                    }

                    JObject data = new JObject();
                    data["styleRequested"] = styleRequested;
                    data["styleApplied"] = resolvedStyle;
                    data["appliedParagraphs"] = appliedParagraphs;
                    data["failedCount"] = failures.Count;
                    data["failures"] = failures;
                    data["readbackErrors"] = readbackErrors;
                    data["targets"] = appliedTargets;

                    if (appliedParagraphs == 0)
                    {
                        return WordWriteResult.Fail(
                            OfficeErrorCode.INVALID_PARAMS,
                            "样式「" + styleRequested + "」已解析为「" + resolvedStyle +
                            "」，但没有段落成功应用。首个失败：" +
                            (failures.Count > 0 ? failures[0]["message"].ToString() : "未知原因") +
                            "。请用 word_get_paragraph_info 核对真实段号/样式。",
                            data,
                            false);
                    }
                    if (failures.Count > 0)
                    {
                        return WordWriteResult.Fail(
                            OfficeErrorCode.PARTIAL_APPLY,
                            "批量应用样式部分成功：成功 " + appliedParagraphs + " 段，失败 " + failures.Count +
                            " 段；首个失败：" + failures[0]["message"].ToString() + "。失败项未中断后续段落。",
                            data,
                            true);
                    }

                    return WordWriteResult.Ok(
                        "已将" + (paragraphBatch ? " " + appliedParagraphs + " 个段落" : (all ? "全文" : "当前选区")) +
                        "应用样式「" + resolvedStyle + "」（请求：" + styleRequested + "）。" +
                        (readbackErrors.Count > 0
                            ? "其中 " + readbackErrors.Count + " 段回读样式失败（写入已完成，详见 readbackErrors）。"
                            : string.Empty),
                        data,
                        true);
                });
        }

        private OperationResult HandleSetParagraphFormat(Word.Application application, JObject arguments)
        {
            WordArguments args = new WordArguments(arguments);
            int paragraphIndex = args.RequireInt("paragraphIndex", 1, int.MaxValue);
            Word.WdParagraphAlignment? alignment = null;
            if (args.Has("alignment"))
            {
                alignment = WordFormatUtil.ParseAlignment(args.GetOptionalString("alignment", null));
            }
            double? firstLineIndent = args.GetOptionalDouble("firstLineIndent");
            double? beforeSpacing = args.GetOptionalDouble("beforeSpacing");
            double? afterSpacing = args.GetOptionalDouble("afterSpacing");
            double? fontSize = args.GetOptionalDouble("fontSize");
            string fontName = args.Has("fontName") ? args.GetOptionalString("fontName", null) : null;
            bool strictFontName = args.GetOptionalBool("strictFontName", false);
            bool verifyRuns = args.GetOptionalBool("verifyRuns", false);
            bool? bold = ReadNullableBool(args, "bold");
            bool? italic = ReadNullableBool(args, "italic");
            int? color = args.Has("color")
                ? WordFormatUtil.ParseColor(args.GetOptionalString("color", null))
                : (int?)null;

            bool hasAny = alignment.HasValue || firstLineIndent.HasValue || beforeSpacing.HasValue ||
                          afterSpacing.HasValue || fontSize.HasValue || !string.IsNullOrWhiteSpace(fontName) ||
                          bold.HasValue || italic.HasValue || color.HasValue;
            if (!hasAny)
            {
                return OperationResult.Failed(
                    OfficeErrorCode.INVALID_PARAMS,
                    "word_set_paragraph_format 至少需要一个格式属性。收到 keys=" + args.DescribeKeys() +
                    "；支持 alignment/firstLineIndent/beforeSpacing/afterSpacing/fontSize/fontName/bold/italic/color");
            }

            return RunWriteTool(
                application,
                WordToolNames.SetParagraphFormat,
                false,
                delegate(Word.Document document)
                {
                    WordComUtil.ValidateParagraphIndex(document, paragraphIndex);
                    return WordWriteTargets.Paragraph(
                        document, paragraphIndex, "Word:Paragraph:" + paragraphIndex, true);
                },
                delegate(Word.Document document, WordWriteTarget target)
                {
                    Word.Paragraph paragraph = null;
                    Word.Range range = null;
                    Word.Font font = null;
                    Word.ParagraphFormat format = null;
                    try
                    {
                        paragraph = WordComUtil.GetParagraph(document, paragraphIndex);
                        range = paragraph.Range;
                        format = paragraph.Format;
                        font = range.Font;
                        JObject before = CaptureParagraphFormatState(paragraph, font, format);
                        bool changed = false;
                        bool fontSetFailed = false;

                        if (alignment.HasValue)
                        {
                            paragraph.Alignment = alignment.Value;
                        }
                        if (firstLineIndent.HasValue)
                        {
                            format.CharacterUnitFirstLineIndent = (float)firstLineIndent.Value;
                        }
                        if (beforeSpacing.HasValue)
                        {
                            format.SpaceBefore = (float)beforeSpacing.Value;
                        }
                        if (afterSpacing.HasValue)
                        {
                            format.SpaceAfter = (float)afterSpacing.Value;
                        }
                        if (fontSize.HasValue)
                        {
                            font.Size = (float)fontSize.Value;
                        }
                        if (!string.IsNullOrWhiteSpace(fontName))
                        {
                            // 中英混排/多 run 段落需同时写 Name/NameAscii/NameFarEast 三个字体槽；
                            // 各槽独立 try/catch，单槽失败不阻塞其余槽，并记录失败供回读容错判断。
                            try
                            {
                                font.Name = fontName;
                            }
                            catch (Exception ex)
                            {
                                fontSetFailed = true;
                                Console.Error.WriteLine("[word] 段落字体 Name 设置失败：" + ex.Message);
                            }
                            try
                            {
                                font.NameAscii = fontName;
                            }
                            catch (Exception ex)
                            {
                                fontSetFailed = true;
                                Console.Error.WriteLine("[word] 段落字体 NameAscii 设置失败：" + ex.Message);
                            }
                            try
                            {
                                font.NameFarEast = fontName;
                            }
                            catch (Exception ex)
                            {
                                fontSetFailed = true;
                                Console.Error.WriteLine("[word] 段落字体 NameFarEast 设置失败：" + ex.Message);
                            }
                        }
                        if (bold.HasValue)
                        {
                            font.Bold = bold.Value ? -1 : 0;
                        }
                        if (italic.HasValue)
                        {
                            font.Italic = italic.Value ? -1 : 0;
                        }
                        if (color.HasValue)
                        {
                            font.Color = (Word.WdColor)color.Value;
                        }

                        JObject after = CaptureParagraphFormatState(paragraph, font, format);
                        JArray verification = new JArray();
                        JArray warnings = new JArray();
                        string firstFailure = string.Empty;
                        if (alignment.HasValue)
                        {
                            AddStringVerification(verification, ref firstFailure, "alignment",
                                WordFormatUtil.GetAlignmentName(alignment.Value),
                                after.Value<string>("alignment"));
                        }
                        if (firstLineIndent.HasValue)
                        {
                            AddDoubleVerification(verification, ref firstFailure, "firstLineIndent",
                                firstLineIndent.Value,
                                after.Value<double?>("characterUnitFirstLineIndent"),
                                0.05);
                        }
                        if (beforeSpacing.HasValue)
                        {
                            AddDoubleVerification(verification, ref firstFailure, "beforeSpacing",
                                beforeSpacing.Value, after.Value<double?>("spaceBefore"), 0.2);
                        }
                        if (afterSpacing.HasValue)
                        {
                            AddDoubleVerification(verification, ref firstFailure, "afterSpacing",
                                afterSpacing.Value, after.Value<double?>("spaceAfter"), 0.2);
                        }
                        if (fontSize.HasValue)
                        {
                            AddDoubleVerification(verification, ref firstFailure, "fontSize",
                                fontSize.Value, after.Value<double?>("fontSize"), 0.2);
                        }
                        if (!string.IsNullOrWhiteSpace(fontName))
                        {
                            string actualName = after.Value<string>("fontName");
                            string actualAscii = after.Value<string>("fontNameAscii");
                            string actualFarEast = after.Value<string>("fontNameFarEast");
                            // 中英混排段落的 Range.Font.Name 可能为空，只要任一字体槽匹配即视为设置成功。
                            bool matched =
                                string.Equals(actualName, fontName, StringComparison.OrdinalIgnoreCase) ||
                                string.Equals(actualAscii, fontName, StringComparison.OrdinalIgnoreCase) ||
                                string.Equals(actualFarEast, fontName, StringComparison.OrdinalIgnoreCase);
                            bool allSlotsEmpty = string.IsNullOrWhiteSpace(actualName) &&
                                                 string.IsNullOrWhiteSpace(actualAscii) &&
                                                 string.IsNullOrWhiteSpace(actualFarEast);
                            if (!matched && !strictFontName && allSlotsEmpty && !fontSetFailed)
                            {
                                // strictFontName=false：三个字体槽回读全空且设置未抛异常时放行，但仍返回 warning。
                                // 回读非空但与目标不匹配时不降级，仍然判失败。
                                matched = true;
                                warnings.Add(
                                    "fontName=" + fontName +
                                    " 的 Name/NameAscii/NameFarEast 三个字体槽回读均为空，已按 strictFontName=false 视为成功；" +
                                    "如需严格校验请设置 strictFontName=true。");
                            }
                            JObject fontActual = new JObject();
                            fontActual["fontName"] = actualName;
                            fontActual["fontNameAscii"] = actualAscii;
                            fontActual["fontNameFarEast"] = actualFarEast;
                            AddVerification(verification, ref firstFailure, "fontName", fontName, fontActual, matched);

                            if (verifyRuns)
                            {
                                JObject runState = VerifyParagraphRunFonts(range, fontName);
                                bool runsMatched = runState.Value<int>("mismatchedRunCount") == 0;
                                AddVerification(verification, ref firstFailure, "fontNameRuns",
                                    fontName, runState, runsMatched);
                            }
                        }
                        if (bold.HasValue)
                        {
                            AddBoolVerification(verification, ref firstFailure, "bold",
                                bold.Value, after["bold"]);
                        }
                        if (italic.HasValue)
                        {
                            AddBoolVerification(verification, ref firstFailure, "italic",
                                italic.Value, after["italic"]);
                        }
                        if (color.HasValue)
                        {
                            string expectedHex = WordFormatUtil.ColorToHex(color.Value);
                            string actualHex = after.Value<string>("colorHex");
                            bool matched = string.Equals(expectedHex, actualHex, StringComparison.OrdinalIgnoreCase);
                            AddVerification(verification, ref firstFailure, "color", expectedHex,
                                new JValue(actualHex), matched);
                        }

                        changed = !JToken.DeepEquals(before, after);
                        bool allMatched = string.IsNullOrWhiteSpace(firstFailure);
                        JObject data = new JObject();
                        data["paragraphIndex"] = paragraphIndex;
                        data["before"] = before;
                        data["after"] = after;
                        data["verification"] = verification;
                        data["allMatched"] = allMatched;
                        data["actual"] = after;
                        if (warnings.Count > 0)
                        {
                            data["warnings"] = warnings;
                        }

                        if (!allMatched)
                        {
                            return WordWriteResult.Fail(
                                OfficeErrorCode.INVALID_PARAMS,
                                "第 " + paragraphIndex + " 段格式回读不一致：" + firstFailure +
                                "。请根据 verification 调整参数。",
                                data,
                                changed);
                        }

                        string successMessage = "已设置第 " + paragraphIndex + " 段格式，" +
                                                verification.Count + " 项回读一致。";
                        if (warnings.Count > 0)
                        {
                            successMessage = successMessage + " 警告：" + warnings[0];
                        }
                        return WordWriteResult.Ok(successMessage, data, changed);
                    }
                    finally
                    {
                        ComHelper.Release(format, font, range, paragraph);
                    }
                });
        }

        private OperationResult HandleClearFormat(Word.Application application, JObject arguments)
        {
            WordArguments args = new WordArguments(arguments);
            string rangeMode = (args.GetOptionalString("range", "selection") ?? "selection")
                .Trim().ToLowerInvariant();
            bool all = rangeMode == "all" || rangeMode == "document" || rangeMode == "全文";
            if (!all && rangeMode != "selection")
            {
                return OperationResult.Failed(
                    OfficeErrorCode.INVALID_PARAMS,
                    "range 只支持 selection/all，收到 " + rangeMode + "。");
            }

            return RunWriteTool(
                application,
                WordToolNames.ClearFormat,
                false,
                delegate(Word.Document document)
                {
                    if (all)
                    {
                        return WordWriteTargets.Document(document, "全文", "Word:Document", false, true);
                    }
                    return WordWriteTargets.Selection(
                        application, "当前选区", "Word:Selection", false, true);
                },
                delegate(Word.Document document, WordWriteTarget target)
                {
                    Word.Selection selection = null;
                    Word.Range range = null;
                    Word.Font font = null;
                    Word.ParagraphFormat format = null;
                    Word.Paragraphs paragraphs = null;
                    try
                    {
                        if (all)
                        {
                            range = document.Content;
                        }
                        else
                        {
                            selection = application.Selection;
                            range = selection == null ? null : selection.Range;
                        }
                        if (range == null)
                        {
                            return WordWriteResult.Fail(
                                OfficeErrorCode.INVALID_PARAMS,
                                "当前没有有效选区，range=selection 无法清除格式；可改用 range=all。",
                                null,
                                false);
                        }

                        int characters = range.Text == null ? 0 : range.Text.Length;
                        paragraphs = range.Paragraphs;
                        int paragraphCount = paragraphs == null ? 0 : paragraphs.Count;
                        JObject before = WordFormatUtil.CaptureRangeFormat(range);
                        font = range.Font;
                        format = range.ParagraphFormat;
                        font.Reset();
                        format.Reset();
                        JObject after = WordFormatUtil.CaptureRangeFormat(range);
                        bool changed = !JToken.DeepEquals(before, after);

                        JObject data = new JObject();
                        data["range"] = all ? "all" : "selection";
                        data["clearedCharacters"] = characters;
                        data["clearedParagraphs"] = paragraphCount;
                        data["before"] = before;
                        data["after"] = after;
                        return WordWriteResult.Ok(
                            "已清除" + (all ? "全文" : "当前选区") + "的直接字符/段落格式（" +
                            characters + " 字符，" + paragraphCount + " 段）。",
                            data,
                            changed);
                    }
                    finally
                    {
                        ComHelper.Release(paragraphs, format, font, range, selection);
                    }
                });
        }

        private OperationResult HandleApplyAsRevision(Word.Application application, JObject arguments)
        {
            WordArguments args = new WordArguments(arguments);
            int paragraphIndex = args.RequireInt("paragraphIndex", 1, int.MaxValue);
            string original = args.RequireString("original");
            if (!args.Has("corrected"))
            {
                return OperationResult.Failed(
                    OfficeErrorCode.INVALID_PARAMS,
                    "缺少 corrected 参数（替换后的文本，可为空字符串）。");
            }
            string corrected = args.GetOptionalString("corrected", string.Empty);
            bool matchCase = args.GetOptionalBool("matchCase", true);

            return RunWriteTool(
                application,
                WordToolNames.ApplyAsRevision,
                false,
                delegate(Word.Document document)
                {
                    WordComUtil.ValidateParagraphIndex(document, paragraphIndex);
                    return WordWriteTargets.Paragraph(
                        document, paragraphIndex, "Word:Paragraph:" + paragraphIndex, true);
                },
                delegate(Word.Document document, WordWriteTarget target)
                {
                    Word.Paragraph paragraph = null;
                    Word.Range paragraphRange = null;
                    Word.Range replaceRange = null;
                    Word.Revisions revisions = null;
                    bool originalTracking = false;
                    bool trackingCaptured = false;
                    try
                    {
                        paragraph = WordComUtil.GetParagraph(document, paragraphIndex);
                        paragraphRange = paragraph.Range;
                        string paragraphText = paragraphRange.Text ?? string.Empty;
                        StringComparison comparison = matchCase
                            ? StringComparison.Ordinal
                            : StringComparison.OrdinalIgnoreCase;
                        int index = paragraphText.IndexOf(original, comparison);
                        if (index < 0)
                        {
                            JObject failureData = new JObject();
                            failureData["paragraphIndex"] = paragraphIndex;
                            failureData["original"] = original;
                            failureData["paragraphPreview"] = WordComUtil.NormalizePreview(paragraphText, 160);
                            return WordWriteResult.Fail(
                                OfficeErrorCode.INVALID_PARAMS,
                                "第 " + paragraphIndex + " 段中未找到原文「" +
                                WordComUtil.Truncate(original, 60) + "」。当前段文本：" +
                                WordComUtil.NormalizePreview(paragraphText, 120) +
                                "。请先用 word_get_paragraph_info 核对原文与 matchCase。",
                                failureData,
                                false);
                        }

                        revisions = document.Revisions;
                        int beforeCount = revisions == null ? 0 : revisions.Count;
                        trackingCaptured = true;
                        originalTracking = document.TrackRevisions;
                        document.TrackRevisions = true;

                        replaceRange = WordComUtil.CreateRange(
                            document,
                            paragraphRange.Start + index,
                            paragraphRange.Start + index + original.Length);
                        replaceRange.Text = corrected;

                        revisions = document.Revisions;
                        int afterCount = revisions == null ? 0 : revisions.Count;
                        JObject data = new JObject();
                        data["paragraphIndex"] = paragraphIndex;
                        data["original"] = original;
                        data["corrected"] = corrected;
                        data["revisionCountBefore"] = beforeCount;
                        data["revisionCountAfter"] = afterCount;
                        data["revisionDelta"] = afterCount - beforeCount;

                        if (afterCount <= beforeCount)
                        {
                            return WordWriteResult.Fail(
                                OfficeErrorCode.INTERNAL_ERROR,
                                "文本替换已提交，但修订集合没有增加（前 " + beforeCount + "，后 " +
                                afterCount + "）。请确认 Word 修订模式未被策略/文档保护禁用；" +
                                "本次改动可能已按直接编辑落入文档，请先核对。",
                                data,
                                true);
                        }

                        return WordWriteResult.Ok(
                            "已以修订模式替换第 " + paragraphIndex + " 段中的原文，产生 " +
                            (afterCount - beforeCount) + " 个修订。",
                            data,
                            true);
                    }
                    finally
                    {
                        if (trackingCaptured)
                        {
                            try
                            {
                                document.TrackRevisions = originalTracking;
                            }
                            catch (Exception ex)
                            {
                                Console.Error.WriteLine("[word] 恢复 TrackRevisions 失败：" + ex.Message);
                            }
                        }
                        ComHelper.Release(revisions, replaceRange, paragraphRange, paragraph);
                    }
                });
        }

        private static bool? ReadNullableBool(WordArguments args, string name)
        {
            return args.Has(name) ? new bool?(args.GetOptionalBool(name, false)) : (bool?)null;
        }

        private static JObject CaptureParagraphFormatState(
            Word.Paragraph paragraph,
            Word.Font font,
            Word.ParagraphFormat format)
        {
            JObject state = new JObject();
            state["alignment"] = WordFormatUtil.GetAlignmentName(paragraph.Alignment);
            state["firstLineIndent"] = (double)format.FirstLineIndent;
            state["characterUnitFirstLineIndent"] = (double)format.CharacterUnitFirstLineIndent;
            state["spaceBefore"] = (double)format.SpaceBefore;
            state["spaceAfter"] = (double)format.SpaceAfter;
            if (font != null)
            {
                JObject fontState = WordFormatUtil.CaptureFont(font);
                state["fontSize"] = fontState["fontSize"];
                state["fontName"] = fontState["fontName"];
                state["fontNameAscii"] = fontState["fontNameAscii"];
                state["fontNameFarEast"] = fontState["fontNameFarEast"];
                state["bold"] = fontState["bold"];
                state["italic"] = fontState["italic"];
                state["color"] = fontState["color"];
                state["colorHex"] = fontState["colorHex"];
            }
            return state;
        }

        /// <summary>
        /// 逐字符校验段落字体（verifyRuns=true 时启用）。
        /// 当前 Microsoft.Office.Interop.Word PIA 未暴露 Range.Runs，因此回退为 range.Characters；
        /// 只比较非空白字符，避免段落标记/空格造成误报，mismatches 最多保留 20 条样本。
        /// </summary>
        private static JObject VerifyParagraphRunFonts(Word.Range range, string fontName)
        {
            const int maxMismatchSamples = 20;
            JArray mismatches = new JArray();
            int checkedCount = 0;
            int mismatchedCount = 0;
            Word.Characters characters = null;
            try
            {
                characters = range.Characters;
                int count = characters == null ? 0 : characters.Count;
                for (int index = 1; index <= count; index++)
                {
                    Word.Range character = null;
                    Word.Font characterFont = null;
                    try
                    {
                        character = characters[index];
                        string text = character.Text ?? string.Empty;
                        if (string.IsNullOrWhiteSpace(text))
                        {
                            continue;
                        }
                        characterFont = character.Font;
                        string actualName = characterFont.Name ?? string.Empty;
                        string actualAscii = characterFont.NameAscii ?? string.Empty;
                        string actualFarEast = characterFont.NameFarEast ?? string.Empty;
                        bool matched =
                            string.Equals(actualName, fontName, StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(actualAscii, fontName, StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(actualFarEast, fontName, StringComparison.OrdinalIgnoreCase);
                        checkedCount++;
                        if (!matched)
                        {
                            mismatchedCount++;
                            if (mismatches.Count < maxMismatchSamples)
                            {
                                JObject sample = new JObject();
                                sample["text"] = text;
                                sample["fontName"] = actualName;
                                sample["fontNameAscii"] = actualAscii;
                                sample["fontNameFarEast"] = actualFarEast;
                                mismatches.Add(sample);
                            }
                        }
                    }
                    finally
                    {
                        ComHelper.Release(characterFont, character);
                    }
                }
            }
            finally
            {
                ComHelper.Release(characters);
            }

            JObject state = new JObject();
            state["method"] = "Characters";
            state["checkedRunCount"] = checkedCount;
            state["mismatchedRunCount"] = mismatchedCount;
            state["mismatches"] = mismatches;
            return state;
        }

        private static void AddStringVerification(
            JArray verification,
            ref string firstFailure,
            string property,
            string expected,
            string actual)
        {
            bool matched = string.Equals(expected, actual, StringComparison.OrdinalIgnoreCase);
            AddVerification(verification, ref firstFailure, property, expected, new JValue(actual), matched);
        }

        private static void AddDoubleVerification(
            JArray verification,
            ref string firstFailure,
            string property,
            double expected,
            double? actual,
            double tolerance)
        {
            bool matched = actual.HasValue && WordFormatUtil.CloseEnough(actual.Value, expected, tolerance);
            AddVerification(verification, ref firstFailure, property, expected,
                actual.HasValue ? new JValue(actual.Value) : JValue.CreateNull(), matched);
        }

        private static void AddBoolVerification(
            JArray verification,
            ref string firstFailure,
            string property,
            bool expected,
            JToken actual)
        {
            bool matched = actual != null && actual.Type == JTokenType.Boolean &&
                           actual.Value<bool>() == expected;
            AddVerification(verification, ref firstFailure, property, expected, actual, matched);
        }

        private static void AddVerification(
            JArray verification,
            ref string firstFailure,
            string property,
            JToken expected,
            JToken actual,
            bool matched)
        {
            JObject item = new JObject();
            item["property"] = property;
            item["expected"] = expected == null ? JValue.CreateNull() : expected.DeepClone();
            item["actual"] = actual == null ? JValue.CreateNull() : actual.DeepClone();
            item["matched"] = matched;
            verification.Add(item);
            if (!matched && string.IsNullOrWhiteSpace(firstFailure))
            {
                firstFailure = property + " 期望 " + (expected == null ? "null" : expected.ToString()) +
                               "，回读 " + (actual == null ? "null" : actual.ToString());
            }
        }
    }
}
