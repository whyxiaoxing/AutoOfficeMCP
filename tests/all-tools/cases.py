# -*- coding: utf-8 -*-
"""Check.md 逐工具测试矩阵（数据驱动）。

每个 case 的字段：
    id         Check.md 编号（W/E/P/C）或 X-* 专项
    tool       MCP 工具名
    app        word/excel/ppt/common
    mode       C/U/D/R/F/O
    args       不含 file/savePolicy/confirm 的参数；支持 {占位符}
    readback   回读调用列表；默认按 app 生成
    verify     自定义断言键（checks.py）
    setup      目标调用前的预置 MCP 调用
    prep_a     场景 A 的最小预置调用（不同文件）
    needs      需要复制的辅助夹具（base_docx/base_docx2/base_xlsx/base_xlsx2/base_pptx）
    scenario   both / B / A
    save       "save"/"none"；缺省按 mode
    expect     可接受的错误码（GATED）
    expect_change 覆盖“写操作必须改变文件”判定
    note       备注
"""


def case(cid, tool, mode, args=None, **kwargs):
    app = kwargs.pop("app", None)
    if app is None:
        app = tool.split("_", 1)[0]
        if app == "office":
            app = "common"
    item = {
        "id": cid,
        "tool": tool,
        "app": app,
        "mode": mode,
        "args": args or {},
    }
    item.update(kwargs)
    return item


# ------------------------------------------------------------------ Word（72）
WORD_CASES = [
    case("W-01", "word_apply_as_revision", "U", {
        "paragraphIndex": 2,
        "original": "Alpha paragraph for testing.",
        "corrected": "Alpha paragraph revised.",
    }, verify="word_revision_added"),
    case("W-02", "word_apply_style", "U", {"paragraphIndex": 2, "styleName": "Heading1"},
         readback=[{"tool": "word_get_paragraph_info", "args": {"paragraphIndex": 2}}],
         verify="word_paragraph_style"),
    case("W-03", "word_beautify", "U", {
        "margins": {"left": 2.5, "top": 2.5, "right": 2.5, "bottom": 2.5},
    }),
    case("W-04", "word_caption_xref", "C", {
        "action": "add", "target": "tables", "captionText": "数据表",
    }),
    case("W-05", "word_cjk_spacing", "U", {"range": "all"}),
    case("W-06", "word_clear_format", "U", {"range": "all"}),
    case("W-07", "word_comment_add", "C", {"text": "CHECK comment", "paragraphIndex": 3},
         readback=[{"tool": "word_document_stats", "args": {}},
                   {"tool": "word_comments_read", "args": {"maxCount": 100}}],
         verify="word_comment_added"),
    case("W-08", "word_comment_delete", "D", {"commentIndexes": [2], "confirm": True},
         readback=[{"tool": "word_document_stats", "args": {}},
                   {"tool": "word_comments_read", "args": {"maxCount": 100}}],
         verify="word_comment_deleted"),
    case("W-09", "word_comment_resolve", "U", {"commentIndex": 1},
         readback=[{"tool": "word_document_stats", "args": {}},
                   {"tool": "word_comments_read", "args": {"maxCount": 100}}],
         verify="word_comment_resolved"),
    case("W-10", "word_comments_read", "R", {"maxCount": 100}),
    case("W-11", "word_compare_documents", "F", {
        "originalPath": "{aux_docx}",
        "revisedPath": "{aux_docx2}",
        "outputPath": "{out_docx}",
    }, skip_file=True, needs=["base_docx", "base_docx2"],
         setup=[{"tool": "word_replace_text",
                 "args": {"file": "{aux_docx2}", "find": "Alpha", "replace": "Beta"}}],
         readback=[{"tool": "word_document_stats", "args": {"file": "{out_docx}"}}],
         verify="word_compare_output"),
    case("W-12", "word_content_controls", "U", {
        "action": "add", "type": "text", "title": "CHECK", "tag": "CHECK", "text": "CHECK",
    }),
    case("W-13", "word_delete_text", "D", {"range": "all"},
         readback=[{"tool": "word_list_paragraphs", "args": {"maxCount": 50}}],
         verify="word_text_deleted",
         note="worker 无持久选区；range=selection 为空操作，改用 all 验证删除"),
    case("W-14", "word_doc_merge", "C", {"sourcePath": "{aux_docx}", "position": "end"},
         needs=["base_docx"], verify="word_merge_added"),
    case("W-15", "word_doc_properties", "U", {"title": "检查标题", "author": "AutoOfficeMCP"}),
    case("W-16", "word_document_stats", "R", {}),
    case("W-17", "word_equations_list", "R", {}),
    case("W-18", "word_export", "F", {
        "path": "{out_txt}", "format": "txt", "confirm": True,
    }, verify="word_export_file"),
    case("W-19", "word_extract_images", "F", {
        "outputDirectory": "{outdir}", "confirm": True,
    }, verify="word_extract_images"),
    case("W-20", "word_field_update_all", "U", {"includeToc": True},
         readback=[{"tool": "word_fields_list", "args": {}}], expect_change=False,
         note="基线无域/目录，刷新为合法空操作"),
    case("W-21", "word_fields_list", "R", {}),
    case("W-22", "word_find_and_select", "R", {"query": "Alpha"},
         readback=[{"tool": "word_find_and_select", "args": {"query": "Alpha"}}],
         verify="word_find_anchor"),
    case("W-23", "word_footnote_manage", "C", {
        "action": "add", "paragraphIndex": 2, "text": "Test footnote",
    }),
    case("W-24", "word_format_text", "U", {"range": "all", "bold": True}),
    case("W-25", "word_generate_toc", "C", {
        "position": "start", "levels": 3, "includePageNumbers": True,
    }, readback=[{"tool": "word_fields_list", "args": {}}]),
    case("W-26", "word_get_context", "R", {}),
    case("W-27", "word_get_paragraph_info", "R", {"paragraphIndex": 2}),
    case("W-28", "word_goto_page", "R", {"page": 1}),
    case("W-29", "word_header_footer", "U", {
        "headerText": "Check Header", "footerText": "Check Footer",
    }),
    case("W-30", "word_hidden_text_report", "R", {"maxItems": 50}),
    case("W-31", "word_image_layout", "U", {"collection": "inline", "wrap": "inline", "index": 1},
         readback=[{"tool": "word_images_list", "args": {}}],
         expect=["CLIPBOARD_DISABLED"], note="依赖剪贴板，allowClipboard=false"),
    case("W-32", "word_image_resize", "U", {
        "collection": "inline", "widthPt": 120, "index": 1,
    }, readback=[{"tool": "word_images_list", "args": {}}], verify="word_image_width"),
    case("W-33", "word_images_list", "R", {}),
    case("W-34", "word_insert_equation", "C", {
        "equation": "a^2+b^2=c^2", "position": "end",
    }, expect=["CLIPBOARD_DISABLED"], note="依赖剪贴板，allowClipboard=false"),
    case("W-35", "word_insert_image", "C", {
        "filePath": "{image}", "position": "end",
    }, readback=[{"tool": "word_document_stats", "args": {}},
                 {"tool": "word_images_list", "args": {}}], verify="word_image_added"),
    case("W-36", "word_insert_table", "C", {
        "rows": 2, "cols": 2, "data": [["C1", "C2"], ["1", "2"]], "position": "end",
    }, readback=[{"tool": "word_document_stats", "args": {}},
                 {"tool": "word_tables_list", "args": {}}],
         verify="word_table_added"),
    case("W-37", "word_insert_text", "C", {
        "content": "CHECK inserted text", "position": "end",
    }, readback=[{"tool": "word_list_paragraphs", "args": {"maxCount": 60}}],
         verify="word_text_inserted"),
    case("W-38", "word_line_numbering", "U", {
        "action": "set", "active": True, "countBy": 1,
    }),
    case("W-39", "word_list_paragraphs", "R", {"maxCount": 50}),
    case("W-40", "word_md_export", "F", {"outputPath": "{out_md}", "confirm": True},
         scenario="B", verify="word_md_export_file",
         note="空白文档导出 0 字节，场景 A 无意义；改在基线上验证非空"),
    case("W-41", "word_md_import", "C", {
        "markdown": "# CHECK Heading\r\n\r\nCHECK paragraph.", "position": "end",
    }, verify="word_md_imported"),
    case("W-42", "word_normalize_headings", "U", {
        "range": "all", "addNumbering": True, "maxLevel": 3,
    }),
    case("W-43", "word_page_map", "R", {}),
    case("W-44", "word_punctuation_normalize", "U", {"mode": "auto", "range": "all"}),
    case("W-45", "word_read_selection", "R", {}),
    case("W-46", "word_reading_time", "R", {}),
    case("W-47", "word_rebuild_numbering", "U", {"scope": "all"}, expect_change=False,
         note="基线无自动编号段落，合法空操作"),
    case("W-48", "word_repeat_check", "R", {}),
    case("W-49", "word_replace_text", "U", {"find": "Alpha", "replace": "Beta"},
         readback=[{"tool": "word_list_paragraphs", "args": {"maxCount": 60}}],
         verify="word_text_replaced"),
    case("W-50", "word_revision_accept", "D", {"revisionIndex": 1},
         readback=[{"tool": "word_revisions_list", "args": {"maxCount": 100}}],
         verify="word_revision_deleted"),
    case("W-51", "word_revision_reject", "D", {"revisionIndex": 1},
         readback=[{"tool": "word_revisions_list", "args": {"maxCount": 100}}],
         verify="word_revision_deleted"),
    case("W-52", "word_revisions_list", "R", {"maxCount": 100}),
    case("W-53", "word_section_manage", "U", {
        "action": "format", "sectionIndex": 1, "orientation": "landscape",
    }),
    case("W-54", "word_set_page_setup", "U", {
        "topMarginCm": 2.5, "paperSize": "A4", "leftMarginCm": 2.5,
        "orientation": "portrait", "rightMarginCm": 2.5, "bottomMarginCm": 2.5,
    }),
    case("W-55", "word_set_paragraph_format", "U", {"bold": True, "paragraphIndex": 2},
         readback=[{"tool": "word_get_paragraph_info", "args": {"paragraphIndex": 2}}],
         verify="word_paragraph_bold"),
    case("W-56", "word_style_audit", "R", {"range": "all", "maxFindings": 50}),
    case("W-57", "word_style_modify", "U", {"bold": True, "name": "Normal"}),
    case("W-58", "word_styles_list", "R", {"type": "paragraph"}),
    case("W-59", "word_table_add_row_col", "C", {
        "tableIndex": 1, "rowCount": 1, "colCount": 0,
    }, readback=[{"tool": "word_table_read", "args": {"tableIndex": 1}}],
         verify="word_table_rows_added"),
    case("W-60", "word_table_convert", "U", {
        "direction": "tableToText", "tableIndex": 1, "separator": "tab", "confirm": True,
    }, readback=[{"tool": "word_tables_list", "args": {}}], verify="word_table_removed"),
    case("W-61", "word_table_delete_row_col", "D", {
        "tableIndex": 1, "index": 3, "target": "row", "confirm": True,
    }, expect=["CANCELLED"], readback=[{"tool": "word_table_read", "args": {"tableIndex": 1}}]),
    case("W-62", "word_table_format", "U", {
        "borderStyle": "single", "repeatHeaderRow": True, "tableIndex": 1,
        "autofit": "window", "borderColor": "#808080",
    }),
    case("W-63", "word_table_formula", "U", {
        "row": 3, "col": 3, "tableIndex": 1, "formula": "=SUM(ABOVE)",
    }, readback=[{"tool": "word_table_read", "args": {"tableIndex": 1}}],
         verify="word_table_cell_changed"),
    case("W-64", "word_table_merge_cells", "C", {
        "endRow": 1, "tableIndex": 1, "startRow": 1, "confirm": True,
        "startCol": 1, "endCol": 2,
    }, readback=[{"tool": "word_table_read", "args": {"tableIndex": 1}}],
         verify="word_table_merged"),
    case("W-65", "word_table_read", "R", {"tableIndex": 1}),
    case("W-66", "word_table_set_cell", "U", {
        "row": 2, "col": 2, "tableIndex": 1, "text": "Cell",
    }, readback=[{"tool": "word_table_read", "args": {"tableIndex": 1}}],
         verify="word_table_cell_value"),
    case("W-67", "word_table_set_col", "U", {
        "col": 2, "tableIndex": 1, "values": ["A", "B", "C"],
    }, readback=[{"tool": "word_table_read", "args": {"tableIndex": 1}}]),
    case("W-68", "word_table_set_row", "U", {
        "row": 2, "tableIndex": 1, "values": ["A", "B", "C"],
    }, readback=[{"tool": "word_table_read", "args": {"tableIndex": 1}}]),
    case("W-69", "word_tables_list", "R", {}),
    case("W-70", "word_track_changes_toggle", "U", {"enabled": True}),
    case("W-71", "word_vertical_text", "U", {
        "action": "set", "target": "shape", "shapeIndex": 1, "direction": "vertical",
    }, expect=["INVALID_PARAMS"], note="base.docx 无文本框/浮动形状，按门禁记录"),
    case("W-72", "word_watermark", "C", {"action": "add", "text": "AutoOfficeMCP"}),
    # 2026-12-02 新增：创建文档（vbaCode 需 Word 信任中心开启 AccessVBOM，默认不含）
    case("W-73", "word_create_document", "F", {
        "path": "{outdir}/created-doc.docx", "overwrite": True,
        "content": "由 all-tools 创建的文档",
    }, skip_file=True),
]


# ----------------------------------------------------------------- Excel（73）
EXCEL_CASES = [
    case("E-01", "excel_analyze_data", "R", {"type": "summary", "sourceRange": "Data!A1:C9"}),
    case("E-02", "excel_apply_formula", "U", {
        "targetRange": "Calc!D2", "fillDown": True, "formula": "=A2*B2",
    }, readback=[{"tool": "excel_read_range", "args": {"range": "Calc!D2:D4"}}],
         verify="excel_formula_applied"),
    case("E-03", "excel_autofit", "U", {"range": "Data!A1:C5"}),
    case("E-04", "excel_batch_rename_sheets", "U", {
        "replacement": "DataRenamed", "mode": "regex", "pattern": "^Data$", "dryRun": False,
    }, expect=["CANCELLED"]),
    case("E-05", "excel_camera_picture", "U", {
        "sourceRange": "Data!A1:B2", "targetCell": "Format!E1",
    }, expect=["CLIPBOARD_DISABLED"]),
    case("E-06", "excel_clean_data", "U", {"range": "Data!F1:F2", "operation": "trim"},
         setup=[{"tool": "excel_write_data",
                 "args": {"file": "{file}", "targetRange": "Data!F1",
                          "data": [["  padded  "], ["  second  "]]}}],
         readback=[{"tool": "excel_read_range", "args": {"range": "Data!F1:F2"}}],
         verify="excel_trimmed"),
    case("E-07", "excel_clear_range", "D", {"range": "Data!E1:E2"},
         setup=[{"tool": "excel_write_data",
                 "args": {"file": "{file}", "targetRange": "Data!E1",
                          "data": [["x"], ["y"]]}}],
         readback=[{"tool": "excel_read_range", "args": {"range": "Data!E1:E2"}}],
         verify="excel_range_cleared"),
    case("E-08", "excel_comment_manage", "U", {
        "range": "Data!C3", "action": "add", "text": "CHECK comment",
    }, readback=[{"tool": "excel_comment_manage", "args": {"action": "list"}}],
         verify="excel_comment_added"),
    case("E-09", "excel_conditional_format", "U", {
        "range": "Data!A1:C5", "action": "add", "rule": "highlight", "condition": "0",
    }),
    case("E-10", "excel_copy_format", "U", {
        "sourceRange": "Data!A1", "targetRange": "Data!E1",
    }),
    case("E-11", "excel_copy_sheet", "C", {"newName": "DataCopy", "sourceName": "Data"},
         readback=[{"tool": "excel_list_sheets", "args": {}}], verify="excel_sheet_added"),
    case("E-12", "excel_create_chart", "C", {
        "type": "column", "dataRange": "Data!A1:B5", "position": "Data!H2",
        "title": "CHECK Chart",
    }, readback=[{"tool": "excel_list_charts", "args": {}}], verify="excel_chart_added"),
    case("E-13", "excel_create_pivot_table", "C", {
        "rowFields": ["Name"], "targetSheet": "Pivot", "sourceRange": "Data!A1:C9",
        "valueFields": ["Q1"],
    }, readback=[{"tool": "excel_list_sheets", "args": {}}], verify="excel_sheet_named_pivot"),
    case("E-14", "excel_create_sheet", "C", {"name": "NewSheet"},
         readback=[{"tool": "excel_list_sheets", "args": {}}], verify="excel_sheet_named_newsheet"),
    case("E-15", "excel_create_workbook", "F", {
        "open": True, "path": "{out_xlsx}", "sheets": ["Data", "Calc"], "overwrite": True,
    }, skip_file=True, verify="excel_workbook_created",
         readback=[{"tool": "excel_list_sheets", "args": {"file": "{out_xlsx}"}}]),
    case("E-16", "excel_cross_sheet_consolidate", "U", {
        "targetSheet": "Summary", "sheets": ["Data", "Calc"], "range": "A1:C5",
    }, readback=[{"tool": "excel_list_sheets", "args": {}}], verify="excel_sheet_named_summary"),
    case("E-17", "excel_data_validation_manage", "U", {
        "type": "list", "range": "Data!E1", "action": "set", "values": ["A", "B"],
    }),
    case("E-18", "excel_delete_chart", "D", {
        "sheetName": "Format", "chartName": "{chart_plain}", "confirm": True,
    }, readback=[{"tool": "excel_list_charts", "args": {}}], verify="excel_chart_deleted",
         note="list_charts 返回 Format!Chart 1；带 sheetName 时必须传裸名 Chart 1"),
    case("E-19", "excel_delete_row_col", "D", {
        "type": "row", "confirm": True, "position": 2,
    }, expect=["CANCELLED"]),
    case("E-20", "excel_delete_sheet", "D", {"name": "Calc", "confirm": True},
         expect=["CANCELLED"]),
    case("E-21", "excel_diff_sheets", "R", {"sheet1": "Data", "sheet2": "Calc"}),
    case("E-22", "excel_error_scan", "R", {"range": "Data!A1:H20"}),
    case("E-23", "excel_evaluate", "R", {"formula": "=1+1"}),
    case("E-24", "excel_export", "F", {
        "overwrite": True, "range": "Data!A1:C5", "format": "csv", "path": "{out_csv}",
    }, expect=["CLIPBOARD_DISABLED"], verify="excel_export_file",
         note="CSV 导出也被工具级剪贴板门禁拦截（仅 PNG 需要剪贴板）"),
    case("E-25", "excel_filter_data", "U", {
        "criteria": ">0", "range": "Calc!A1:C4", "column": 1,
    }, note="Data!A1:C9 与 Excel 表 TestTable 部分重叠时 AutoFilter 返回 INVALID_RANGE"),
    case("E-26", "excel_find_replace", "U", {"find": "Alpha", "replace": "Beta"},
         readback=[{"tool": "excel_read_range", "args": {"range": "Data!A1:B3"}}],
         verify="excel_replaced"),
    case("E-27", "excel_format_range", "U", {"range": "Data!A1:C1", "bold": True}),
    case("E-28", "excel_formula_audit", "R", {
        "mode": "scan", "sheetName": "Data", "maxResults": 300,
    }),
    case("E-29", "excel_formula_reference_audit", "R", {
        "targetRange": "Calc!C2:C4", "expectedMode": "row",
    }),
    case("E-30", "excel_formula_to_value", "U", {
        "range": "Calc!C2:C4", "confirm": True,
    }, readback=[{"tool": "excel_read_range", "args": {"range": "Calc!C2:C4", "includeFormula": True}}],
         verify="excel_formula_to_value"),
    case("E-31", "excel_freeze_and_view", "U", {"freezePane": "A2"}, missing=True),
    case("E-32", "excel_function_catalog", "R", {"keyword": "SUM"}),
    case("E-33", "excel_generate_report", "U", {
        "sourceRange": "Data!A1:C5", "targetSheet": "Report",
    }, readback=[{"tool": "excel_list_sheets", "args": {}}], verify="excel_sheet_named_report"),
    case("E-34", "excel_get_context", "R", {}),
    case("E-35", "excel_get_protection_status", "R", {"sheetName": "Data"}),
    case("E-36", "excel_get_selection", "R", {}),
    case("E-37", "excel_goal_seek", "U", {
        "goalValue": 30, "changingCell": "Calc!A2", "targetCell": "Calc!C2",
    }),
    case("E-38", "excel_hidden_inventory", "R", {}),
    case("E-39", "excel_hide_row_col", "U", {"position": 2, "type": "row"},
         readback=[{"tool": "excel_hidden_inventory", "args": {}}],
         verify="excel_row_hidden"),
    case("E-40", "excel_hyperlink_manage", "U", {
        "range": "Data!E2", "action": "set", "address": "https://example.org",
        "displayText": "Example",
    }, readback=[{"tool": "excel_hyperlink_manage", "args": {"action": "list"}}]),
    case("E-41", "excel_import", "F", {
        "targetRange": "Import!A1", "createSheet": True, "format": "csv", "path": "{csv}",
    }, save="save", expect_change=True,
         readback=[{"tool": "excel_read_range", "args": {"range": "Import!A1:C4"}}],
         verify="excel_imported", note="导入会写目标工作簿；源 CSV 不变"),
    case("E-42", "excel_insert_row_col", "C", {"position": 2, "type": "row"}),
    case("E-43", "excel_list_charts", "R", {}),
    case("E-44", "excel_list_merged_cells", "R", {
        "range": "Format!A1:H200", "sheetName": "Format",
    }),
    case("E-45", "excel_list_sheets", "R", {}),
    case("E-46", "excel_macro_list", "R", {}),
    case("E-47", "excel_merge_cells", "C", {"range": "Data!E1:F1"},
         readback=[{"tool": "excel_list_merged_cells",
                    "args": {"range": "Data!E1:F5", "sheetName": "Data"}}],
         verify="excel_merged_added"),
    case("E-48", "excel_named_range_manage", "U", {
        "name": "TestRange2", "action": "add", "refersTo": "=Data!$A$1:$C$3",
    }),
    case("E-49", "excel_numbers_as_text_fix", "U", {
        "range": "Data!F1", "fix": True, "preserveLeadingZeros": True,
    }, setup=[{"tool": "excel_write_data",
               "args": {"file": "{file}", "targetRange": "Data!F1",
                        "data": [["123"]], "numberFormat": "@"}}],
         readback=[{"tool": "excel_read_range", "args": {"range": "Data!F1"}}],
         verify="excel_numbers_fixed",
         note="带前导零的 007 按 preserveLeadingZeros 设计跳过；用 123 验证修复"),
    case("E-50", "excel_paste_special", "U", {
        "targetRange": "Data!E1", "mode": "values", "sourceRange": "Data!A1:B3",
    }),
    case("E-51", "excel_powerquery_refresh", "U", {
        "action": "refresh", "refreshAll": True,
    }, expect_change=False),
    case("E-52", "excel_precision_check", "R", {"range": "Calc!A1:C5"}),
    case("E-53", "excel_print_setup", "U", {
        "action": "set", "sheetName": "Data", "orientation": "landscape",
    }, expect=["PARTIAL_APPLY"], note="worker 环境无默认打印机，Orientation 无法设置"),
    case("E-54", "excel_profile_files", "R", {
        "backend": "openxml", "files": ["{aux_xlsx}", "{aux_xlsx2}"],
    }, needs=["base_xlsx", "base_xlsx2"]),
    case("E-55", "excel_protect_sheet", "U", {
        "password": "test", "sheetName": "Data",
    }, readback=[{"tool": "excel_get_protection_status", "args": {"sheetName": "Data"}}],
         verify="excel_sheet_protected"),
    case("E-56", "excel_protect_workbook", "U", {"protect": True, "password": "test"},
         readback=[{"tool": "excel_get_protection_status", "args": {}}]),
    case("E-57", "excel_query_files", "R", {
        "backend": "openxml", "files": ["{aux_xlsx}", "{aux_xlsx2}"],
    }, needs=["base_xlsx", "base_xlsx2"]),
    case("E-58", "excel_range_profile", "R", {
        "range": "Data!A1:F20", "maxRows": 30, "maxColumns": 8,
    }),
    case("E-59", "excel_read_range", "R", {"range": "Data!A1:C5"}),
    case("E-60", "excel_recalculate", "U", {
        "scope": "range", "range": "Calc!A1:F100", "fullRebuild": True,
    }, expect_change=False),
    case("E-61", "excel_regex_extract", "U", {"range": "Data!F1:F2", "pattern": "\\d+"},
         setup=[{"tool": "excel_write_data",
                 "args": {"file": "{file}", "targetRange": "Data!F1",
                          "data": [["A123"], ["B456"]]}}]),
    case("E-62", "excel_remove_duplicates", "D", {
        "range": "Data!A1:C6", "hasHeader": True,
    }, setup=[{"tool": "excel_write_data",
               "args": {"file": "{file}", "targetRange": "Data!A1", "data": [
                   ["Name", "Q1", "Q2"], ["Dup", 1, 2], ["Dup", 1, 2],
                   ["Uniq", 3, 4], ["Dup", 1, 2], ["Other", 5, 6]]}}],
         readback=[{"tool": "excel_read_range", "args": {"range": "Data!A1:C9"}}],
         verify="excel_duplicates_removed"),
    case("E-63", "excel_rename_sheet", "U", {"oldName": "Calc", "newName": "CalcRenamed"},
         readback=[{"tool": "excel_list_sheets", "args": {}}], verify="excel_sheet_renamed"),
    case("E-64", "excel_rmb_upper", "U", {"range": "Data!B2:B3"}),
    case("E-65", "excel_run_vba", "U", {
        "code": "Sub Test()\r\nEnd Sub", "confirm": True,
    }, expect=["VBA_DISABLED"]),
    case("E-66", "excel_save_as", "F", {"path": "{out_xlsx}"},
         verify="excel_saved_as",
         readback=[{"tool": "excel_list_sheets", "args": {"file": "{out_xlsx}"}}]),
    case("E-67", "excel_search_all", "R", {"query": "Alpha"}),
    case("E-68", "excel_sheet_toc", "C", {
        "targetSheet": "目录", "includeHidden": False, "position": "first", "overwrite": True,
    }, readback=[{"tool": "excel_list_sheets", "args": {}}], verify="excel_sheet_named_toc"),
    case("E-69", "excel_sort_data", "U", {
        "sortKeys": [{"column": "Name", "order": "desc"}],
        "range": "Data!A1:C5", "hasHeader": True,
    }, note="Data!A1:C9 超出 Excel 表边界时 Range._Sort 返回 INVALID_RANGE"),
    case("E-70", "excel_sparkline_manage", "U", {
        "targetRange": "Data!D2:D5", "type": "line", "action": "add",
        "sourceRange": "Data!A2:C5",
    }),
    case("E-71", "excel_table_manage", "U", {
        "range": "Data!A6:C9", "action": "create", "tableName": "CheckTable",
        "sheetName": "Data",
    }),
    case("E-72", "excel_transform_data", "U", {
        "targetRange": "Data!E1", "operation": "transpose", "sourceRange": "Data!A1:B3",
    }, expect=["CLIPBOARD_DISABLED"], note="依赖剪贴板，allowClipboard=false"),
    case("E-73", "excel_update_chart", "U", {
        "sheetName": "Format", "title": "Updated Chart", "chartName": "{chart_plain}",
    }, readback=[{"tool": "excel_list_charts", "args": {}}], verify="excel_chart_updated"),
    case("E-74", "excel_write_data", "U", {
        "targetRange": "Data!E1", "data": [["A", "B"], [1, 2]],
    }, readback=[{"tool": "excel_read_range", "args": {"range": "Data!E1:F2"}}],
         verify="excel_written"),
]


# ------------------------------------------------------------------ PPT（52）
PPT_CASES = [
    case("P-01", "ppt_add_animation", "C", {
        "effect": "fadeIn", "slideIndex": 1, "targetShapes": "all",
    }, readback=[{"tool": "ppt_list_animations", "args": {"slideIndex": 1}}],
         verify="ppt_animation_added"),
    case("P-02", "ppt_add_speaker_notes", "C", {
        "slideIndex": 2, "notes": "CHECK speaker notes",
    }, readback=[{"tool": "ppt_get_slide_content", "args": {"slideIndex": 2, "includeShapes": True}}]),
    case("P-03", "ppt_align_shapes", "U", {"slideIndex": 1, "align": "left"}),
    case("P-04", "ppt_apply_theme", "U", {"themeFile": "{theme}"},
         readback=[{"tool": "ppt_list_themes", "args": {}}]),
    case("P-05", "ppt_apply_transition", "U", {
        "scope": "all", "transitionType": "wipe",
    }, readback=[{"tool": "ppt_get_transition", "args": {"slideIndex": 1}}],
         verify="ppt_transition_wipe"),
    case("P-06", "ppt_beautify_slides", "U", {
        "scope": "all",
        "theme": {"background": "#F7F3EA",
                  "titleFont": {"name": "Microsoft YaHei", "size": 30, "bold": True}},
    }),
    case("P-07", "ppt_clear_slide", "D", {"slideIndex": 2, "confirm": True},
         readback=[{"tool": "ppt_get_presentation_info", "args": {}},
                   {"tool": "ppt_list_shapes", "args": {"slideIndex": 2}}],
         verify="ppt_slide_cleared"),
    case("P-08", "ppt_copy_slide_from_file", "C", {
        "sourceSlideIndex": 1, "sourceFile": "{aux_pptx}", "insertAfter": 1,
    }, needs=["base_pptx"], readback=[{"tool": "ppt_get_presentation_info", "args": {}}],
         verify="ppt_slide_added"),
    case("P-09", "ppt_create_slides", "C", {
        "slides": [{"layout": "{ppt_layout}", "title": "CHECK Slide", "content": "Body"}],
    }, readback=[{"tool": "ppt_get_presentation_info", "args": {}}],
         verify="ppt_slide_added"),
    case("P-10", "ppt_crop_image", "U", {
        "shapeId": "{ppt_pic}", "cropLeft": 0.05, "cropTop": 0.05, "slideIndex": 1,
        "cropBottom": 0.05, "cropRight": 0.05,
    }, readback=[{"tool": "ppt_list_shapes", "args": {"slideIndex": 1}}]),
    case("P-11", "ppt_delete_animation", "D", {
        "slideIndex": 1, "confirm": True, "animationIndex": 1,
    }, readback=[{"tool": "ppt_list_animations", "args": {"slideIndex": 1}}],
         verify="ppt_animation_deleted"),
    case("P-12", "ppt_delete_shape", "D", {
        "slideIndex": 1, "shapeId": "{ppt_pic}", "confirm": True,
    }, readback=[{"tool": "ppt_list_shapes", "args": {"slideIndex": 1}}],
         verify="ppt_shape_deleted"),
    case("P-13", "ppt_delete_slide", "D", {"slideIndex": 2, "confirm": True},
         readback=[{"tool": "ppt_get_presentation_info", "args": {}}],
         verify="ppt_slide_deleted"),
    case("P-14", "ppt_duplicate_slide", "C", {"slideIndex": 1},
         readback=[{"tool": "ppt_get_presentation_info", "args": {}}],
         verify="ppt_slide_added"),
    case("P-15", "ppt_execute_vba", "U", {
        "code": "Sub Test()\r\nEnd Sub", "confirm": True,
    }, expect=["VBA_DISABLED"]),
    case("P-16", "ppt_export_images", "F", {
        "format": "png", "scope": "all", "outputDir": "{outdir}",
    }, verify="ppt_export_images"),
    case("P-17", "ppt_export_pdf", "F", {
        "outputFile": "{out_pdf}", "confirm": True,
    }, verify="ppt_export_pdf"),
    case("P-18", "ppt_format_slide", "U", {"slideIndex": 1, "background": "#EEEEEE"}),
    case("P-19", "ppt_format_table", "U", {
        "headerFillColor": "#1F4E79", "slideIndex": 2, "shapeId": "{ppt_table}",
        "headerBold": True,
    }, readback=[{"tool": "ppt_get_table", "args": {"slideIndex": 2, "shapeId": "{ppt_table}"}}]),
    case("P-20", "ppt_format_text", "U", {
        "slideIndex": 1, "shapeId": "{ppt_title}", "bold": True,
    }, readback=[{"tool": "ppt_get_slide_content",
                  "args": {"slideIndex": 1, "includeShapes": True, "includeFormat": True}}]),
    case("P-21", "ppt_get_presentation_info", "R", {}),
    case("P-22", "ppt_get_slide_content", "R", {"includeShapes": True, "slideIndex": 1}),
    case("P-23", "ppt_get_table", "R", {"shapeId": "{ppt_table}", "slideIndex": 2}),
    case("P-24", "ppt_get_thumbnail", "R", {"slideIndex": 1}, verify="ppt_thumbnail_image"),
    case("P-25", "ppt_get_transition", "R", {"slideIndex": 1}),
    case("P-26", "ppt_group_shapes", "C", {
        "slideIndex": 1, "shapeIds": ["{ppt_new_a}", "{ppt_new_b}"],
    }, setup=[
        {"tool": "ppt_insert_shape",
         "args": {"slideIndex": 1, "shapeType": "rectangle", "x": 500, "y": 100,
                  "width": 60, "height": 40},
         "capture": "ppt_new_a"},
        {"tool": "ppt_insert_shape",
         "args": {"slideIndex": 1, "shapeType": "ellipse", "x": 580, "y": 100,
                  "width": 60, "height": 40},
         "capture": "ppt_new_b"},
    ], readback=[{"tool": "ppt_list_shapes", "args": {"slideIndex": 1}}],
         verify="ppt_group_added",
         note="模板形状是占位符，禁用组合；预置两个普通形状后验证"),
    case("P-27", "ppt_hide_slide", "U", {"slideIndex": 2, "hidden": True},
         readback=[{"tool": "ppt_get_transition", "args": {"slideIndex": 2}}],
         verify="ppt_slide_hidden"),
    case("P-28", "ppt_insert_chart", "C", {
        "chartType": "column", "slideIndex": 1, "title": "CHECK Chart",
        "data": [["Month", "Value"], ["Jan", 100], ["Feb", 120]],
    }, readback=[{"tool": "ppt_list_shapes", "args": {"slideIndex": 1}}],
         verify="ppt_chart_added", note="夹具阶段已观察到 AddChart2 E_FAIL"),
    case("P-29", "ppt_insert_chart_from_excel", "C", {
        "excelFile": "{aux_xlsx}", "slideIndex": 1, "range": "Data!A1:B5",
    }, missing=True),
    case("P-30", "ppt_insert_image", "C", {
        "slideIndex": 1, "source": "{image}",
    }, readback=[{"tool": "ppt_list_shapes", "args": {"slideIndex": 1}}],
         verify="ppt_shape_added"),
    case("P-31", "ppt_insert_shape", "C", {
        "slideIndex": 1, "width": 100, "height": 50, "x": 10,
        "shapeType": "rectangle", "y": 10,
    }, readback=[{"tool": "ppt_list_shapes", "args": {"slideIndex": 1}}],
         verify="ppt_shape_added"),
    case("P-32", "ppt_insert_slide", "C", {
        "position": "end", "layout": "{ppt_layout}", "title": "CHECK Inserted",
        "content": "Body",
    }, readback=[{"tool": "ppt_get_presentation_info", "args": {}}],
         verify="ppt_slide_added"),
    case("P-33", "ppt_insert_table", "C", {
        "slideIndex": 1, "rows": 2, "data": [["A", "B"], ["1", "2"]], "cols": 2,
    }, readback=[{"tool": "ppt_list_shapes", "args": {"slideIndex": 1}}],
         verify="ppt_table_added"),
    case("P-34", "ppt_insert_table_from_excel", "C", {
        "excelFile": "{aux_xlsx}", "slideIndex": 1, "range": "Data!A1:B3",
    }, missing=True),
    case("P-35", "ppt_insert_text", "C", {
        "content": "CHECK text", "slideIndex": 1,
    }, readback=[{"tool": "ppt_list_shapes", "args": {"slideIndex": 1}}],
         verify="ppt_shape_added"),
    case("P-36", "ppt_list_animations", "R", {"slideIndex": 1}),
    case("P-37", "ppt_list_layouts", "R", {}),
    case("P-38", "ppt_list_shapes", "R", {"slideIndex": 1}),
    case("P-39", "ppt_list_themes", "R", {}),
    case("P-40", "ppt_move_resize_shape", "U", {
        "slideIndex": 1, "width": 120, "height": 60, "shapeId": "{ppt_pic}",
        "x": 20, "y": 20,
    }, readback=[{"tool": "ppt_list_shapes", "args": {"slideIndex": 1}}],
         verify="ppt_shape_moved"),
    case("P-41", "ppt_move_slide", "U", {"toIndex": 1, "fromIndex": 2},
         readback=[{"tool": "ppt_get_slide_content", "args": {"slideIndex": 1}}],
         verify="ppt_slide_moved"),
    case("P-42", "ppt_reorder_slides", "U", {"order": [2, 1], "confirm": True},
         readback=[{"tool": "ppt_get_slide_content", "args": {"slideIndex": 1}}],
         verify="ppt_slide_moved"),
    case("P-43", "ppt_replace_image", "U", {
        "source": "{image}", "slideIndex": 1, "shapeId": "{ppt_pic}",
    }, readback=[{"tool": "ppt_list_shapes", "args": {"slideIndex": 1}}]),
    case("P-44", "ppt_set_bullet", "U", {
        "slideIndex": 1, "shapeId": "{ppt_title}", "enabled": True,
    }),
    case("P-45", "ppt_set_image_format", "U", {
        "borderColor": "#FFFFFF", "borderWidth": 2, "slideIndex": 1, "shapeId": "{ppt_pic}",
    }),
    case("P-46", "ppt_set_paragraph", "U", {
        "align": "left", "slideIndex": 1, "shapeId": "{ppt_title}",
    }),
    case("P-47", "ppt_set_shape_format", "U", {
        "fillColor": "#2E86DE", "slideIndex": 1, "shapeId": "{ppt_title}",
    }),
    case("P-48", "ppt_set_shape_text", "U", {
        "slideIndex": 1, "shapeId": "{ppt_title}", "content": "CHECK Title Text",
    }, readback=[{"tool": "ppt_list_shapes", "args": {"slideIndex": 1}}],
         verify="ppt_shape_text"),
    case("P-49", "ppt_set_slide_layout", "U", {
        "slideIndex": 1, "layout": "{ppt_alt_layout}",
    }),
    case("P-50", "ppt_set_slide_size", "U", {
        "width": 960, "height": 540, "confirm": True,
    }, readback=[{"tool": "ppt_get_presentation_info", "args": {}}],
         verify="ppt_slide_size"),
    case("P-51", "ppt_set_table_cell", "U", {
        "row": 1, "col": 1, "slideIndex": 2, "shapeId": "{ppt_table}", "text": "Cell",
    }, readback=[{"tool": "ppt_get_table", "args": {"slideIndex": 2, "shapeId": "{ppt_table}"}}],
         verify="ppt_table_cell"),
    case("P-52", "ppt_set_zorder", "U", {
        "position": "front", "slideIndex": 1, "shapeId": "{ppt_pic}",
    }, readback=[{"tool": "ppt_list_shapes", "args": {"slideIndex": 1}}],
         verify="ppt_zorder"),
    case("P-53", "ppt_ungroup_shapes", "D", {
        "shapeId": "{ppt_group}", "slideIndex": 1,
    }, readback=[{"tool": "ppt_list_shapes", "args": {"slideIndex": 1}}],
         verify="ppt_group_removed"),
    case("P-54", "ppt_validate_layout", "R", {"slideIndex": 1}),
    # 2026-12-02 新增工具
    case("P-55", "ppt_replace_text", "W", {
        "find": "占位", "replace": "占位词", "scope": "all",
    }),
    case("P-56", "ppt_section_manage", "R", {"action": "list"}),
    case("P-57", "ppt_section_manage", "W", {
        "action": "add", "slideIndex": 1, "name": "测试节",
    }),
    case("P-58", "ppt_hyperlink", "R", {"slideIndex": 1, "shapeId": "{ppt_title}",
                                        "action": "list"}),
    case("P-59", "ppt_hyperlink", "W", {
        "slideIndex": 1, "shapeId": "{ppt_title}",
        "url": "https://example.com",
    }),
    case("P-60", "ppt_insert_smartart", "W", {
        "slideIndex": 1, "layout": "1", "nodes": ["节点一", "节点二"],
    }),
    case("P-61", "ppt_create_presentation", "F", {
        "path": "{outdir}/created-pres.pptx", "overwrite": True,
        "slides": [{"title": "用例创建", "content": "由 all-tools 创建"}],
    }, skip_file=True),
]


# ---------------------------------------------------------------- Common（5）
COMMON_CASES = [
    case("C-01", "office_activate_document", "O", {
        "document": "check-common.pptx", "app": "ppt",
    }, missing=True),
    case("C-02", "office_batch", "O", {
        "confirm": True,
        "savePolicy": "none",
        "commands": [{"tool": "excel_read_range", "arguments": {"range": "Data!A1:B2"}}],
    }, base_app="excel", save="none", scenario="B",
         readback=[{"tool": "excel_read_range", "args": {"range": "Data!A1:B2"}}]),
    case("C-03", "office_batch_files", "O", {
        "confirm": True,
        "items": [{"tool": "ppt_get_presentation_info", "app": "ppt",
                   "file": "{aux_pptx}", "savePolicy": "none"}],
    }, base_app="ppt", needs=["base_pptx"], save="none", skip_file=True, scenario="B"),
    case("C-04", "office_close_document", "O", {
        "app": "ppt", "saveChanges": True, "document": "check-common.pptx", "confirm": True,
    }, missing=True),
    case("C-05", "office_get_window_info", "R", {"app": "ppt"}, missing=True),
    case("C-06", "office_list_documents", "R", {}),
    case("C-07", "office_open_document", "O", {
        "readOnly": False, "app": "ppt", "path": "check-common.pptx",
    }, missing=True),
    case("C-08", "office_pool_status", "R", {}),
    case("C-09", "office_save_all", "O", {}, missing=True),
    case("C-10", "office_save_document", "O", {
        "saveAs": "check-common-out-saveas.pptx", "app": "ppt",
        "document": "check-common.pptx", "confirm": True,
    }, missing=True),
    case("C-11", "office_screenshot", "R", {"app": "ppt"}, missing=True),
    case("C-12", "office_stub_probe", "R", {}, expect=["EXECUTOR_NOT_AVAILABLE"]),
    case("C-13", "office_undo", "O", {"steps": 1}, missing=True),
    case("C-14", "office_undo_last", "O", {}, missing=True),
    case("C-15", "office_undo_list", "R", {"limit": 10}, missing=True),
]


# ------------------------------------------------------------ 专项 / 回归（X）
SPECIAL_CASES = [
    case("X-01", "word_insert_text", "U", {
        "content": "CHECK cursor", "position": "cursor",
    }, expect=["INVALID_PARAMS"], save="save", skip_file=False,
         note="单工具显式 position=cursor 必须拒绝（DEBUG 13.1.8）"),
    case("X-02", "office_batch", "O", {
        "confirm": True, "savePolicy": "save",
        "commands": [{"tool": "excel_read_range", "arguments": {"range": "Data!A1:B2"}}],
    }, app="common", base_app="excel", expect=["INVALID_PARAMS"], save="none", scenario="B",
         note="全只读批次 + savePolicy=save 必须拒绝"),
    case("X-03", "office_batch", "O", {
        "confirm": True, "savePolicy": "save",
        "commands": [{"tool": "excel_write_data",
                      "arguments": {"targetRange": "Data!E1", "data": [["A", "B"], [1, 2]]}}],
    }, app="common", base_app="excel", save="none", verify="excel_written", scenario="B",
         readback=[{"tool": "excel_read_range", "args": {"range": "Data!E1:F2"}}],
         note="含写命令批次应成功并落盘"),
    case("X-05", "office_batch", "O", {
        "confirm": True, "savePolicy": "none",
        "commands": [{"tool": "excel_read_range", "arguments": {"range": "Data!A1:B2"}}],
    }, app="common", base_app="excel", save="none", scenario="B",
         note="office_batch 合法只读批次基线"),
    case("X-04", "office_batch", "O", {
        "confirm": True, "savePolicy": "none",
        "commands": [{"tool": "excel_read_range",
                      "arguments": {"range": "Data!A1:B2", "file": "{file}"}}],
    }, app="common", base_app="excel", expect=["INVALID_PARAMS"], save="none",
         note="commands[].arguments 不允许携带 file"),
    case("X-06", "excel_analyze_data", "U", {
        "type": "summary", "sourceRange": "Data!A1:C9", "targetRange": "Data!H1",
    }, app="excel", scenario="B", save="save",
         readback=[{"tool": "excel_read_range", "args": {"range": "Data!H1:I11"}}],
         verify="excel_analyze_output",
         note="Check.md 把该工具记为 R，但传 targetRange 时会写工作表；验证落盘"),
    case("X-07", "word_style_modify", "U", {"name": "正文", "bold": True},
         app="word", scenario="B", save="save",
         note="与 W-57 对照：中文 Office 下可用本地化样式名 正文"),
]

CASES = WORD_CASES + EXCEL_CASES + PPT_CASES + COMMON_CASES + SPECIAL_CASES


def cases_by_tool():
    result = {}
    for item in CASES:
        result[item["tool"]] = item
    return result
