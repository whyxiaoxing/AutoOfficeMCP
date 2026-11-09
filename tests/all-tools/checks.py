# -*- coding: utf-8 -*-
"""按工具定制的语义断言。

每个 verifier 接收 ctx：
    ctx["case"], ctx["result"], ctx["pre"], ctx["post"],
    ctx["before"], ctx["after"], ctx["workspace"]
pre/post 是以工具名为键的 ToolCallResult 字典（同工具多次调用取最后一次）。
返回 failure 字符串列表；空列表表示通过。
"""

import os


def _data(ctx, tool, phase="post"):
    result = ctx[phase].get(tool)
    if result is None:
        return {}
    return result.data or {}


def _ok(ctx, tool, phase="post"):
    result = ctx[phase].get(tool)
    return bool(result is not None and not result.is_error)


def _fail(message):
    return [message]


def _values(data):
    """excel_read_range 的二维值。"""
    if not isinstance(data, dict):
        return []
    return data.get("values") or []


def _sheet_names(data):
    return [item.get("name") for item in (data.get("sheets") or [])]


def _shapes(data):
    return data.get("shapes") or []


def _text_of_shapes(data):
    return " ".join(str(item.get("text") or "") for item in _shapes(data))


def _stats(ctx, phase="post"):
    return _data(ctx, "word_document_stats", phase)


def _paragraphs_text(ctx, phase="post"):
    data = _data(ctx, "word_list_paragraphs", phase)
    return "\n".join(str(item.get("rawText") or item.get("summary") or "")
                     for item in (data.get("items") or []))


def _table_rows(ctx, phase="post"):
    data = _data(ctx, "word_table_read", phase)
    return data.get("rows") or []


# -------------------------------------------------------------------- Word
def word_revision_added(ctx):
    stats = _stats(ctx)
    if (stats.get("revisions") or 0) < 2:
        return _fail("revisions 未增加：%r" % stats.get("revisions"))
    return []


def word_paragraph_style(ctx):
    info = _data(ctx, "word_get_paragraph_info")
    style = str(info.get("style") or (info.get("paragraph") or {}).get("style") or "")
    if "标题 1" not in style and "Heading 1" not in style and "Heading1" not in style:
        return _fail("段落样式未变为 Heading1：%r" % style)
    return []


def word_comment_added(ctx):
    stats = _stats(ctx)
    if (stats.get("comments") or 0) < 3:
        return _fail("comments 未增加：%r" % stats.get("comments"))
    return []


def word_comment_deleted(ctx):
    stats = _stats(ctx)
    data = _data(ctx, "word_comments_read")
    texts = " ".join(str(item.get("text") or "") for item in (data.get("items") or []))
    if (stats.get("comments") or 0) > 1:
        return _fail("comments 未减少：%r" % stats.get("comments"))
    if "Base comment two" in texts:
        return _fail("批注 2 仍存在：%r" % texts)
    return []


def word_comment_resolved(ctx):
    data = _data(ctx, "word_comments_read")
    items = data.get("items") or []
    if not items:
        return _fail("未读到批注")
    target = next((item for item in items if item.get("index") == 1), items[0])
    if not target.get("done"):
        return _fail("批注 1 未标记完成：%r" % target.get("done"))
    return []


def word_compare_output(ctx):
    path = ctx["case"].get("_out_docx")
    if not path or not os.path.exists(path):
        return _fail("对比稿不存在：%r" % path)
    stats = _data(ctx, "word_document_stats")
    if not stats.get("paragraphsCollection"):
        return _fail("对比稿统计为空：%r" % stats)
    return []


def word_text_deleted(ctx):
    before = _paragraphs_text(ctx, "pre")
    after = _paragraphs_text(ctx, "post")
    if before == after:
        return _fail("删除后段落文本未变化")
    return []


def word_merge_added(ctx):
    before = _stats(ctx, "pre")
    after = _stats(ctx, "post")
    if (after.get("paragraphsCollection") or 0) <= (before.get("paragraphsCollection") or 0):
        return _fail("合并后段落数未增加：%r -> %r" % (
            before.get("paragraphsCollection"), after.get("paragraphsCollection")))
    return []


def word_export_file(ctx):
    path = ctx["case"].get("_out_txt")
    if not path or not os.path.exists(path) or os.path.getsize(path) == 0:
        return _fail("导出文件缺失或为空：%r" % path)
    return []


def word_md_export_file(ctx):
    path = ctx["case"].get("_out_md")
    if not path or not os.path.exists(path) or os.path.getsize(path) == 0:
        return _fail("Markdown 导出文件缺失或为空：%r" % path)
    return []


def word_extract_images(ctx):
    directory = ctx["case"].get("_outdir")
    if not directory or not os.path.isdir(directory):
        return _fail("图片输出目录不存在：%r" % directory)
    files = [name for name in os.listdir(directory)
             if os.path.splitext(name)[1].lower() in (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".emf", ".wmf")]
    if not files:
        return _fail("图片输出目录为空：%r" % directory)
    return []


def word_find_anchor(ctx):
    data = _data(ctx, "word_find_and_select")
    anchor = data.get("anchor") or {}
    if anchor.get("paragraphIndex") != 2 or "Alpha" not in str(anchor.get("matchedText")):
        return _fail("锚点不符合预期：%r" % anchor)
    return []


def word_image_width(ctx):
    data = _data(ctx, "word_images_list")
    shapes = data.get("inlineShapes") or []
    if not shapes:
        return _fail("未读到内嵌图片")
    width = shapes[0].get("widthPt")
    if width is None or abs(float(width) - 120.0) > 2.0:
        return _fail("图片宽度未变为 120pt：%r" % width)
    return []


def word_image_added(ctx):
    before = _stats(ctx, "pre").get("inlineShapes") or 0
    after = _stats(ctx).get("inlineShapes") or 0
    if after <= before:
        return _fail("inlineShapes 未增加：%r -> %r" % (before, after))
    return []


def word_table_added(ctx):
    before = _stats(ctx, "pre").get("tables") or 0
    after = _stats(ctx).get("tables") or 0
    listed = _data(ctx, "word_tables_list").get("total")
    if after <= before or (listed or 0) <= before:
        return _fail("表格数未增加：stats=%r->%r list=%r" % (before, after, listed))
    return []


def word_text_inserted(ctx):
    text = _paragraphs_text(ctx)
    if "CHECK inserted text" not in text:
        return _fail("回读未找到插入文本")
    return []


def word_md_imported(ctx):
    text = _paragraphs_text(ctx)
    if "CHECK Heading" not in text or "CHECK paragraph" not in text:
        return _fail("Markdown 导入内容未回读到")
    return []


def word_text_replaced(ctx):
    text = _paragraphs_text(ctx)
    if "Beta paragraph for testing" not in text:
        return _fail("未找到替换后的 Beta 段落")
    return []


def word_revision_deleted(ctx):
    stats = _stats(ctx)
    if (stats.get("revisions") or 0) != 0:
        return _fail("revisions 未清零：%r" % stats.get("revisions"))
    return []


def word_paragraph_bold(ctx):
    info = _data(ctx, "word_get_paragraph_info")
    bold = info.get("bold")
    if bold is None:
        bold = (info.get("paragraph") or {}).get("bold")
    if not bold:
        return _fail("段落未加粗：%r" % bold)
    return []


def word_table_rows_added(ctx):
    data = _data(ctx, "word_table_read")
    if (data.get("totalRows") or 0) != 4:
        return _fail("表格行数不是 4：%r" % data.get("totalRows"))
    return []


def word_table_removed(ctx):
    data = _data(ctx, "word_tables_list")
    stats = _stats(ctx)
    if (data.get("total") or 0) != 0 or (stats.get("tables") or 0) != 0:
        return _fail("表格未删除：list=%r stats=%r" % (data.get("total"), stats.get("tables")))
    return []


def word_table_cell_changed(ctx):
    rows = _table_rows(ctx)
    if len(rows) < 3 or len(rows[2]) < 3:
        return _fail("表格结构异常：%r" % rows)
    if str(rows[2][2]) in ("40", ""):
        return _fail("SUM(ABOVE) 未写入：%r" % rows[2][2])
    return []


def word_table_merged(ctx):
    data = _data(ctx, "word_table_read")
    if (data.get("mergedCellCount") or 0) < 1:
        return _fail("表格未合并：%r" % data.get("mergedCellCount"))
    return []


def word_table_cell_value(ctx):
    rows = _table_rows(ctx)
    if len(rows) < 2 or len(rows[1]) < 2 or str(rows[1][1]) != "Cell":
        return _fail("单元格值不是 Cell：%r" % rows)
    return []


# ------------------------------------------------------------------- Excel
def excel_formula_applied(ctx):
    values = _values(_data(ctx, "excel_read_range"))
    flat = [row[0] for row in values if row]
    if not flat or flat[0] not in (2, 2.0):
        return _fail("Calc!D2 公式结果不是 2：%r" % flat)
    return []


def excel_trimmed(ctx):
    values = _values(_data(ctx, "excel_read_range"))
    text = repr(values)
    if "padded" not in text or "  padded" in text:
        return _fail("trim 未生效：%r" % values)
    return []


def excel_range_cleared(ctx):
    values = _values(_data(ctx, "excel_read_range"))
    nonempty = [cell for row in values for cell in row if cell not in (None, "")]
    if nonempty:
        return _fail("区域未清空：%r" % nonempty)
    return []


def excel_comment_added(ctx):
    data = _data(ctx, "excel_comment_manage")
    if (data.get("count") or 0) < 2:
        return _fail("批注数未增加：%r" % data.get("count"))
    return []


def _sheet_verifier(name):
    def verify(ctx):
        data = _data(ctx, "excel_list_sheets")
        names = _sheet_names(data)
        if name not in names:
            return _fail("工作表 %r 不存在：%r" % (name, names))
        return []
    return verify


excel_sheet_added = _sheet_verifier("DataCopy")
excel_sheet_named_pivot = _sheet_verifier("Pivot")
excel_sheet_named_summary = _sheet_verifier("Summary")
excel_sheet_named_report = _sheet_verifier("Report")
excel_sheet_named_newsheet = _sheet_verifier("NewSheet")
excel_sheet_named_toc = _sheet_verifier("目录")
excel_sheet_renamed = _sheet_verifier("CalcRenamed")


def excel_chart_added(ctx):
    data = _data(ctx, "excel_list_charts")
    if (data.get("count") or 0) < 2:
        return _fail("图表数未增加：%r" % data.get("count"))
    return []


def excel_chart_deleted(ctx):
    data = _data(ctx, "excel_list_charts")
    if (data.get("count") or 0) != 0:
        return _fail("图表未删除：%r" % data.get("count"))
    return []


def excel_chart_updated(ctx):
    data = _data(ctx, "excel_list_charts")
    charts = data.get("charts") or []
    if not charts or charts[0].get("title") != "Updated Chart":
        return _fail("图表标题未更新：%r" % [item.get("title") for item in charts])
    return []


def excel_workbook_created(ctx):
    path = ctx["case"].get("_out_xlsx")
    if not path or not os.path.exists(path) or os.path.getsize(path) == 0:
        return _fail("新工作簿不存在或为空：%r" % path)
    data = _data(ctx, "excel_list_sheets")
    if not data.get("sheets"):
        return _fail("新工作簿未回读到工作表：%r" % data)
    return []


def excel_saved_as(ctx):
    path = ctx["case"].get("_out_xlsx")
    if not path or not os.path.exists(path):
        return _fail("另存文件不存在：%r" % path)
    return []


def excel_export_file(ctx):
    path = ctx["case"].get("_out_csv")
    if not path or not os.path.exists(path) or os.path.getsize(path) == 0:
        return _fail("CSV 导出文件缺失或为空：%r" % path)
    return []


def excel_replaced(ctx):
    values = _values(_data(ctx, "excel_read_range"))
    text = repr(values)
    if "Beta" not in text:
        return _fail("未找到 Beta：%r" % values)
    return []


def excel_formula_to_value(ctx):
    data = _data(ctx, "excel_read_range")
    formulas = []
    for row in (data.get("cells") or []):
        for cell in row:
            if isinstance(cell, dict) and cell.get("formula"):
                formulas.append(cell.get("formula"))
    if formulas:
        return _fail("公式未转换为值：%r" % formulas)
    return []


def excel_row_hidden(ctx):
    data = _data(ctx, "excel_hidden_inventory")
    if (data.get("hiddenRowCount") or 0) < 1:
        return _fail("隐藏行数为 0：%r" % data.get("hiddenRowCount"))
    return []


def excel_imported(ctx):
    values = _values(_data(ctx, "excel_read_range"))
    text = repr(values)
    if "Alpha" not in text:
        return _fail("导入数据未回读到：%r" % values)
    return []


def excel_merged_added(ctx):
    data = _data(ctx, "excel_list_merged_cells")
    if (data.get("count") or 0) < 1:
        return _fail("合并区域数为 0：%r" % data.get("count"))
    return []


def excel_sheet_protected(ctx):
    data = _data(ctx, "excel_get_protection_status")
    text = repr(data)
    if "true" not in text.lower() or "protect" not in text.lower():
        return _fail("保护状态未生效：%r" % data)
    return []


def excel_numbers_fixed(ctx):
    data = ctx["result"].data or {}
    if (data.get("detectedCount") or 0) < 1:
        return _fail("未检测到文本型数字：%r" % data.get("detectedCount"))
    if (data.get("fixedCount") or 0) < 1:
        return _fail("未修复文本型数字：%r" % data.get("fixedCount"))
    values = _values(_data(ctx, "excel_read_range"))
    cell = values[0][0] if values and values[0] else None
    if cell != 123 and cell != 123.0:
        return _fail("修复后单元格不是数字 123：%r" % cell)
    return []


def excel_duplicates_removed(ctx):
    values = _values(_data(ctx, "excel_read_range"))
    names = [row[0] for row in values if row and row[0] not in (None, "")]
    duplicates = sorted({name for name in names if names.count(name) > 1})
    if duplicates:
        return _fail("去重后仍有重复值：%r（非空行 %r）" % (duplicates, names))
    return []


def excel_analyze_output(ctx):
    values = _values(_data(ctx, "excel_read_range"))
    nonempty = [cell for row in values for cell in row if cell not in (None, "")]
    if not nonempty:
        return _fail("分析输出区域为空：%r" % values)
    return []


def excel_written(ctx):
    values = _values(_data(ctx, "excel_read_range"))
    if len(values) < 2 or len(values[0]) < 2:
        return _fail("写入后回读为空：%r" % values)
    if values[0][0] != "A" or values[0][1] != "B":
        return _fail("写入值不一致：%r" % values)
    return []


# --------------------------------------------------------------------- PPT
def ppt_animation_added(ctx):
    data = _data(ctx, "ppt_list_animations")
    if (data.get("animationCount") or 0) <= 2:
        return _fail("动画数未增加：%r" % data.get("animationCount"))
    return []


def ppt_transition_wipe(ctx):
    data = _data(ctx, "ppt_get_transition")
    name = str(data.get("entryEffectName") or "")
    if "wipe" not in name.lower():
        return _fail("切换效果未变为 wipe：%r" % name)
    return []


def ppt_slide_cleared(ctx):
    info = _data(ctx, "ppt_get_presentation_info")
    shapes = _data(ctx, "ppt_list_shapes")
    if (info.get("slideCount") or 0) != 2:
        return _fail("清空幻灯片改变了页数：%r" % info.get("slideCount"))
    remaining = _shapes(shapes)
    if any(item.get("hasTable") or item.get("hasChart") for item in remaining):
        return _fail("第 2 页仍保留表格/图表：%r" % remaining)
    if (shapes.get("shapeCount") or 0) > 2:
        return _fail("第 2 页仍有过多形状：%r" % shapes.get("shapeCount"))
    return []


def ppt_slide_added(ctx):
    before = _data(ctx, "ppt_get_presentation_info", "pre").get("slideCount") or 0
    after = _data(ctx, "ppt_get_presentation_info").get("slideCount") or 0
    if after != before + 1:
        return _fail("幻灯片数未 +1：%r -> %r" % (before, after))
    return []


def ppt_slide_deleted(ctx):
    data = _data(ctx, "ppt_get_presentation_info")
    if (data.get("slideCount") or 0) != 1:
        return _fail("幻灯片数不是 1：%r" % data.get("slideCount"))
    return []


def ppt_animation_deleted(ctx):
    data = _data(ctx, "ppt_list_animations")
    if (data.get("animationCount") or 0) >= 2:
        return _fail("动画数未减少：%r" % data.get("animationCount"))
    return []


def ppt_shape_deleted(ctx):
    data = _data(ctx, "ppt_list_shapes")
    ids = [item.get("id") for item in _shapes(data)]
    target = ctx["case"].get("_ppt_pic")
    if target in ids:
        return _fail("形状 %r 仍存在：%r" % (target, ids))
    return []


def ppt_export_images(ctx):
    directory = ctx["case"].get("_outdir")
    if not directory or not os.path.isdir(directory):
        return _fail("图片输出目录不存在：%r" % directory)
    files = [name for name in os.listdir(directory)
             if os.path.splitext(name)[1].lower() in (".png", ".jpg", ".jpeg", ".gif", ".bmp")]
    if not files:
        return _fail("图片输出目录为空：%r" % directory)
    return []


def ppt_export_pdf(ctx):
    path = ctx["case"].get("_out_pdf")
    if not path or not os.path.exists(path) or os.path.getsize(path) == 0:
        return _fail("PDF 导出文件缺失或为空：%r" % path)
    return []


def ppt_thumbnail_image(ctx):
    data = ctx["result"].data or {}
    if ctx["result"].has_image:
        return []
    if data.get("pngBytes"):
        return []
    return _fail("缩略图既无 image content 也无 pngBytes")


def ppt_group_added(ctx):
    before = [item for item in _shapes(_data(ctx, "ppt_list_shapes", "pre"))
              if item.get("type") == 6]
    after = [item for item in _shapes(_data(ctx, "ppt_list_shapes")) if item.get("type") == 6]
    if len(after) <= len(before):
        return _fail("未新增组合形状：%r -> %r" % (
            [(item.get("id"), item.get("type")) for item in before],
            [(item.get("id"), item.get("type")) for item in after]))
    return []


def ppt_slide_hidden(ctx):
    data = _data(ctx, "ppt_get_transition")
    if not data.get("hidden"):
        return _fail("第 2 页未隐藏：%r" % data.get("hidden"))
    return []


def ppt_chart_added(ctx):
    data = _data(ctx, "ppt_list_shapes")
    charts = [item for item in _shapes(data) if item.get("hasChart")]
    if not charts:
        return _fail("未生成图表形状")
    return []


def ppt_shape_added(ctx):
    before = _data(ctx, "ppt_list_shapes", "pre").get("shapeCount") or 0
    after = _data(ctx, "ppt_list_shapes").get("shapeCount") or 0
    if after <= before:
        return _fail("形状数未增加：%r -> %r" % (before, after))
    return []


def ppt_table_added(ctx):
    data = _data(ctx, "ppt_list_shapes")
    tables = [item for item in _shapes(data) if item.get("hasTable")]
    if not tables:
        return _fail("未生成表格形状")
    return []


def ppt_shape_moved(ctx):
    data = _data(ctx, "ppt_list_shapes")
    target = ctx["case"].get("_ppt_pic")
    item = next((shape for shape in _shapes(data) if shape.get("id") == target), None)
    if item is None:
        return _fail("未找到图片形状 %r" % target)
    if abs(float(item.get("left") or 0) - 20.0) > 1.0 or abs(float(item.get("top") or 0) - 20.0) > 1.0:
        return _fail("形状位置未更新：left=%r top=%r" % (item.get("left"), item.get("top")))
    return []


def ppt_slide_moved(ctx):
    data = _data(ctx, "ppt_get_slide_content")
    text = repr(data)
    if "Second Slide" not in text:
        return _fail("第 1 页不是原第 2 页：%r" % text[:300])
    return []


def ppt_shape_text(ctx):
    text = _text_of_shapes(_data(ctx, "ppt_list_shapes"))
    if "CHECK Title Text" not in text:
        return _fail("形状文本未更新：%r" % text[:300])
    return []


def ppt_slide_size(ctx):
    data = _data(ctx, "ppt_get_presentation_info")
    width = data.get("slideWidth")
    height = data.get("slideHeight")
    if width is None or height is None or abs(float(width) - 960.0) > 1.0 or abs(float(height) - 540.0) > 1.0:
        return _fail("幻灯片尺寸未更新：%r x %r" % (width, height))
    return []


def ppt_table_cell(ctx):
    data = _data(ctx, "ppt_get_table")
    table = data.get("data") or []
    if not table or not table[0] or str(table[0][0]) != "Cell":
        return _fail("表格单元格未更新：%r" % table[:2])
    return []


def ppt_zorder(ctx):
    data = _data(ctx, "ppt_list_shapes")
    target = ctx["case"].get("_ppt_pic")
    shapes = _shapes(data)
    item = next((shape for shape in shapes if shape.get("id") == target), None)
    if item is None:
        return _fail("未找到图片形状 %r" % target)
    zorders = [shape.get("zOrder") or 0 for shape in shapes]
    if (item.get("zOrder") or 0) < max(zorders or [0]):
        return _fail("图片未置顶：zOrder=%r，全部=%r" % (item.get("zOrder"), zorders))
    return []


def ppt_group_removed(ctx):
    data = _data(ctx, "ppt_list_shapes")
    target = ctx["case"].get("_ppt_group")
    item = next((shape for shape in _shapes(data) if shape.get("id") == target), None)
    if item is not None and item.get("type") == 6:
        return _fail("组合 %r 仍存在" % target)
    return []


VERIFIERS = {
    "word_revision_added": word_revision_added,
    "word_paragraph_style": word_paragraph_style,
    "word_comment_added": word_comment_added,
    "word_comment_deleted": word_comment_deleted,
    "word_comment_resolved": word_comment_resolved,
    "word_compare_output": word_compare_output,
    "word_text_deleted": word_text_deleted,
    "word_merge_added": word_merge_added,
    "word_export_file": word_export_file,
    "word_md_export_file": word_md_export_file,
    "word_extract_images": word_extract_images,
    "word_find_anchor": word_find_anchor,
    "word_image_width": word_image_width,
    "word_image_added": word_image_added,
    "word_table_added": word_table_added,
    "word_text_inserted": word_text_inserted,
    "word_md_imported": word_md_imported,
    "word_text_replaced": word_text_replaced,
    "word_revision_deleted": word_revision_deleted,
    "word_paragraph_bold": word_paragraph_bold,
    "word_table_rows_added": word_table_rows_added,
    "word_table_removed": word_table_removed,
    "word_table_cell_changed": word_table_cell_changed,
    "word_table_merged": word_table_merged,
    "word_table_cell_value": word_table_cell_value,
    "excel_formula_applied": excel_formula_applied,
    "excel_trimmed": excel_trimmed,
    "excel_range_cleared": excel_range_cleared,
    "excel_comment_added": excel_comment_added,
    "excel_sheet_added": excel_sheet_added,
    "excel_chart_added": excel_chart_added,
    "excel_sheet_named_pivot": excel_sheet_named_pivot,
    "excel_sheet_named_summary": excel_sheet_named_summary,
    "excel_sheet_named_report": excel_sheet_named_report,
    "excel_sheet_named_newsheet": excel_sheet_named_newsheet,
    "excel_sheet_named_toc": excel_sheet_named_toc,
    "excel_sheet_renamed": excel_sheet_renamed,
    "excel_chart_deleted": excel_chart_deleted,
    "excel_chart_updated": excel_chart_updated,
    "excel_workbook_created": excel_workbook_created,
    "excel_saved_as": excel_saved_as,
    "excel_export_file": excel_export_file,
    "excel_replaced": excel_replaced,
    "excel_formula_to_value": excel_formula_to_value,
    "excel_row_hidden": excel_row_hidden,
    "excel_imported": excel_imported,
    "excel_merged_added": excel_merged_added,
    "excel_sheet_protected": excel_sheet_protected,
    "excel_numbers_fixed": excel_numbers_fixed,
    "excel_analyze_output": excel_analyze_output,
    "excel_duplicates_removed": excel_duplicates_removed,
    "excel_written": excel_written,
    "ppt_animation_added": ppt_animation_added,
    "ppt_transition_wipe": ppt_transition_wipe,
    "ppt_slide_cleared": ppt_slide_cleared,
    "ppt_slide_added": ppt_slide_added,
    "ppt_slide_deleted": ppt_slide_deleted,
    "ppt_animation_deleted": ppt_animation_deleted,
    "ppt_shape_deleted": ppt_shape_deleted,
    "ppt_export_images": ppt_export_images,
    "ppt_export_pdf": ppt_export_pdf,
    "ppt_thumbnail_image": ppt_thumbnail_image,
    "ppt_group_added": ppt_group_added,
    "ppt_slide_hidden": ppt_slide_hidden,
    "ppt_chart_added": ppt_chart_added,
    "ppt_shape_added": ppt_shape_added,
    "ppt_table_added": ppt_table_added,
    "ppt_shape_moved": ppt_shape_moved,
    "ppt_slide_moved": ppt_slide_moved,
    "ppt_shape_text": ppt_shape_text,
    "ppt_slide_size": ppt_slide_size,
    "ppt_table_cell": ppt_table_cell,
    "ppt_zorder": ppt_zorder,
    "ppt_group_removed": ppt_group_removed,
}


def run_verifier(name, ctx):
    if not name:
        return []
    verifier = VERIFIERS.get(name)
    if verifier is None:
        return ["未知 verifier：%s" % name]
    try:
        return verifier(ctx) or []
    except Exception as error:
        return ["verifier %s 异常：%s" % (name, error)]
