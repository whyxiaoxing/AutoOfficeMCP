# -*- coding: utf-8 -*-
"""准备 Check.md 所需测试夹具。

用法：
    py -X utf8 tests\\all-tools\\prepare_fixtures.py [--base-url http://127.0.0.1:8010] [--force]

产物写入 server /health 返回的 workspace：
    image.png / data.csv / test.thmx
    base.docx / base.pptx / base.xlsx
    blank.docx / blank.pptx
并在 tests/all-tools/fixtures.json 记录路径与关键对象 ID。

注意：base.xlsx 通过 MCP 工具创建（图表/命名区域/批注需要 Office COM 语义）；
base.docx/base.pptx 先用标准库写最小 OOXML，再用 MCP 工具富化。
"""

import argparse
import io
import json
import os
import shutil
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import fixtures
from mcp_client import McpClient, McpTransportError

STATE_PATH = os.path.join(HERE, "fixtures.json")
DEFAULT_BASE_URL = "http://127.0.0.1:8010"

THEME_CANDIDATES = [
    r"C:\Program Files\Microsoft Office\root\Document Themes 16\Office Theme.thmx",
    r"C:\Program Files\Microsoft Office\root\Document Themes 16\Archway.thmx",
    r"C:\Program Files\Microsoft Office\root\Document Themes 16\Axis.thmx",
]

PPT_TEMPLATE_CANDIDATES = [
    r"C:\Program Files\Microsoft Office\root\Templates\2052\WidescreenPresentation.potx",
    r"C:\Program Files\Microsoft Office\root\Templates\1033\WidescreenPresentation.potx",
    r"C:\Program Files\Microsoft Office\root\Templates\2052\Training.potx",
]

EXCEL_DATA = [
    ["Name", "Q1", "Q2"],
    ["Alpha", 10, 20],
    ["Beta", 30, 40],
    ["Gamma", 50, 60],
    ["Delta", 70, 80],
    ["Epsilon", 90, 100],
    [" Zeta ", 110, 120],
    ["Eta", 130, 140],
    ["Theta", 150, 160],
]


def log(message):
    print(message, flush=True)


def slim(value):
    """去掉响应中的 parallel/observation 大块，只保留业务字段。"""
    if isinstance(value, dict):
        return {key: slim(item) for key, item in value.items()
                if key not in ("parallel", "observation")}
    if isinstance(value, list):
        return [slim(item) for item in value]
    return value


def call(client, steps, label, tool, arguments, required=True):
    """执行一步夹具构建调用并记录；required=False 时失败只记录。"""
    result = client.call(tool, arguments)
    record = {
        "label": label,
        "tool": tool,
        "isError": result.is_error,
        "errorCode": result.error_code,
        "message": result.text.split("\n", 1)[0][:300],
    }
    if result.is_error:
        record["detail"] = result.text[:800]
    steps.append(record)
    marker = "OK " if not result.is_error or not required else "FAIL"
    log("[%s] %-32s %s %s" % (marker, label, tool,
                              ("errorCode=" + result.error_code) if result.is_error else ""))
    if result.is_error and required:
        log("    " + result.text[:800].replace("\n", "\n    "))
    return result


def absolutize(path):
    return os.path.abspath(path)


def build_word(client, workspace, steps):
    path = os.path.join(workspace, "base.docx")
    fixtures.make_base_docx(path)
    image = os.path.join(workspace, "image.png")

    call(client, steps, "word insert image", "word_insert_image", {
        "file": path, "filePath": image, "position": "paragraph", "paragraphIndex": 2,
    })
    call(client, steps, "word comment 1", "word_comment_add", {
        "file": path, "text": "Base comment one", "paragraphIndex": 2,
    })
    call(client, steps, "word comment 2", "word_comment_add", {
        "file": path, "text": "Base comment two", "paragraphIndex": 3,
    })
    call(client, steps, "word header/footer", "word_header_footer", {
        "file": path, "headerText": "AutoOfficeMCP Header", "footerText": "AutoOfficeMCP Footer",
    })
    call(client, steps, "word track on", "word_track_changes_toggle", {
        "file": path, "enabled": True,
    })
    call(client, steps, "word revision insert", "word_insert_text", {
        "file": path, "position": "end", "content": "Revision candidate line.",
    })
    call(client, steps, "word track off", "word_track_changes_toggle", {
        "file": path, "enabled": False,
    })

    stats = call(client, steps, "word stats", "word_document_stats",
                 {"file": path, "savePolicy": "none"})
    meta = {"path": path, "stats": slim(stats.data or {})}

    images = client.call("word_images_list", {"file": path, "savePolicy": "none"})
    meta["images"] = slim(images.data or {})
    revisions = client.call("word_revisions_list", {"file": path, "savePolicy": "none"})
    meta["revisions"] = slim(revisions.data or {})
    comments = client.call("word_comments_read", {"file": path, "savePolicy": "none"})
    meta["comments"] = slim(comments.data or {})
    return meta


def build_ppt(client, workspace, steps):
    path = os.path.join(workspace, "base.pptx")
    image = os.path.join(workspace, "image.png")
    meta = {"path": path}

    template = next((item for item in PPT_TEMPLATE_CANDIDATES if os.path.exists(item)), None)
    if template:
        fixtures.convert_potx_to_pptx(template, path)
        meta["template"] = template
        info = call(client, steps, "ppt template info", "ppt_get_presentation_info",
                    {"file": path, "savePolicy": "none"})
        slide_count = (info.data or {}).get("slideCount") or 0
        for index in range(slide_count, 1, -1):
            call(client, steps, "ppt reduce slide %d" % index, "ppt_delete_slide", {
                "file": path, "slideIndex": index, "confirm": True,
            })
        layouts = client.call("ppt_list_layouts", {"file": path, "savePolicy": "none"})
        names = [item.get("name") for item in ((layouts.data or {}).get("layouts") or [])]
        layout = next((name for name in names if "内容" in str(name)), None)
        if layout is None:
            layout = next((name for name in names if "Content" in str(name)), names[-1] if names else "Blank")
        meta["layout"] = layout
        call(client, steps, "ppt insert second slide", "ppt_insert_slide", {
            "file": path, "position": "end", "layout": layout,
            "title": "Second Slide", "content": "Slide two body: Beta content for editing.",
        })
    else:
        fixtures.make_base_pptx(path)

    table = call(client, steps, "ppt table", "ppt_insert_table", {
        "file": path, "slideIndex": 2, "rows": 3, "cols": 3,
        "data": [["A", "B", "C"], ["1", "2", "3"], ["4", "5", "6"]],
    })
    if not table.is_error and table.data:
        meta["table_shape_slide2"] = table.data.get("shapeId")

    call(client, steps, "ppt notes", "ppt_add_speaker_notes", {
        "file": path, "slideIndex": 2, "notes": "Base speaker notes for slide two.",
    })
    image_result = call(client, steps, "ppt image", "ppt_insert_image", {
        "file": path, "slideIndex": 1, "source": image,
        "x": 20, "y": 20, "width": 120, "height": 80,
    })
    if not image_result.is_error and image_result.data:
        meta["picture_shape"] = image_result.data.get("shapeId")

    shape_a = call(client, steps, "ppt shape A", "ppt_insert_shape", {
        "file": path, "slideIndex": 1, "shapeType": "rectangle",
        "x": 200, "y": 300, "width": 100, "height": 50,
    })
    shape_b = call(client, steps, "ppt shape B", "ppt_insert_shape", {
        "file": path, "slideIndex": 1, "shapeType": "ellipse",
        "x": 320, "y": 300, "width": 100, "height": 50,
    })
    if not shape_a.is_error and shape_a.data:
        meta["shape_a"] = shape_a.data.get("shapeId")
    if not shape_b.is_error and shape_b.data:
        meta["shape_b"] = shape_b.data.get("shapeId")

    if meta.get("shape_a") and meta.get("shape_b"):
        group = call(client, steps, "ppt group", "ppt_group_shapes", {
            "file": path, "slideIndex": 1,
            "shapeIds": [meta["shape_a"], meta["shape_b"]],
        })
        if not group.is_error and group.data:
            meta["group_shape"] = group.data.get("shapeId") or group.data.get("groupId")

    call(client, steps, "ppt animation", "ppt_add_animation", {
        "file": path, "slideIndex": 1, "effect": "fadeIn", "targetShapes": "all",
    })
    call(client, steps, "ppt transition", "ppt_apply_transition", {
        "file": path, "scope": "all", "transitionType": "fade",
    })

    shapes = client.call("ppt_list_shapes", {"file": path, "slideIndex": 1, "savePolicy": "none"})
    meta["shapes_slide1"] = slim(shapes.data or {})
    shapes2 = client.call("ppt_list_shapes", {"file": path, "slideIndex": 2, "savePolicy": "none"})
    meta["shapes_slide2"] = slim(shapes2.data or {})
    if not meta.get("group_shape"):
        for shape in (meta["shapes_slide1"].get("shapes") or []):
            name = str(shape.get("name") or "")
            if name.startswith("Group"):
                meta["group_shape"] = shape.get("id") or shape.get("shapeId")
                break
    animations = client.call("ppt_list_animations", {"file": path, "slideIndex": 1, "savePolicy": "none"})
    meta["animations"] = slim(animations.data or {})
    layouts = client.call("ppt_list_layouts", {"file": path, "savePolicy": "none"})
    meta["layouts"] = slim(layouts.data or {})
    return meta


def build_excel(client, workspace, steps):
    path = os.path.join(workspace, "base.xlsx")
    if os.path.exists(path):
        os.remove(path)
    create = call(client, steps, "excel create", "excel_create_workbook", {
        "path": path, "sheets": ["Data", "Calc", "Format"],
        "overwrite": True, "open": True,
    })
    if create.is_error:
        return {"path": path}

    call(client, steps, "excel data", "excel_write_data", {
        "file": path, "targetRange": "Data!A1", "data": EXCEL_DATA,
    })
    call(client, steps, "excel calc values", "excel_write_data", {
        "file": path, "targetRange": "Calc!A1", "data": [
            ["A", "B", "C"], [1, 2, None], [3, 4, None], [5, 6, None],
        ],
    })
    call(client, steps, "excel calc formula", "excel_apply_formula", {
        "file": path, "targetRange": "Calc!C2", "formula": "=A2+B2", "fillDown": True,
    })
    call(client, steps, "excel merge", "excel_merge_cells", {
        "file": path, "range": "Format!A1:B1",
    })
    call(client, steps, "excel comment", "excel_comment_manage", {
        "file": path, "action": "add", "range": "Data!A1", "text": "Base comment",
    })
    call(client, steps, "excel chart", "excel_create_chart", {
        "file": path, "type": "column", "dataRange": "Data!A1:B5",
        "position": "Format!E2", "title": "TestChart",
    })
    call(client, steps, "excel named range", "excel_named_range_manage", {
        "file": path, "action": "add", "name": "TestRange",
        "refersTo": "=Data!$A$1:$C$3",
    })
    call(client, steps, "excel table", "excel_table_manage", {
        "file": path, "action": "create", "range": "Data!A1:C5",
        "tableName": "TestTable", "sheetName": "Data",
    })
    call(client, steps, "excel hyperlink", "excel_hyperlink_manage", {
        "file": path, "action": "set", "range": "Data!E2",
        "address": "https://example.com", "displayText": "Example",
    })

    meta = {"path": path}
    sheets = client.call("excel_list_sheets", {"file": path, "savePolicy": "none"})
    meta["sheets"] = slim(sheets.data or {})
    charts = client.call("excel_list_charts", {"file": path, "savePolicy": "none"})
    meta["charts"] = slim(charts.data or {})
    if not charts.is_error and charts.data and charts.data.get("charts"):
        meta["chart_name"] = charts.data["charts"][0].get("chartName")
    merged = client.call("excel_list_merged_cells", {
        "file": path, "range": "Format!A1:H200", "sheetName": "Format", "savePolicy": "none",
    })
    meta["merged"] = slim(merged.data or {})
    return meta


def main():
    parser = argparse.ArgumentParser(description="准备 AutoOfficeMCP 测试夹具")
    parser.add_argument("--base-url", default=DEFAULT_BASE_URL)
    parser.add_argument("--force", action="store_true", help="即使 fixtures.json 已存在也重建")
    parser.add_argument("--skip-excel", action="store_true")
    parser.add_argument("--skip-word", action="store_true")
    parser.add_argument("--skip-ppt", action="store_true")
    args = parser.parse_args()

    if os.path.exists(STATE_PATH) and not args.force:
        with io.open(STATE_PATH, encoding="utf-8") as handle:
            state = json.load(handle)
        if state.get("baseUrl") == args.base_url:
            log("夹具已存在：%s（使用 --force 重建）" % STATE_PATH)
            return 0

    client = McpClient(args.base_url, timeout=180)
    client.initialize()
    health = client.health()
    workspace = health["workspace"]
    log("workspace = %s" % workspace)

    steps = []
    start = time.time()

    image = os.path.join(workspace, "image.png")
    csv_path = os.path.join(workspace, "data.csv")
    fixtures.make_base_image(image)
    fixtures.make_base_csv(csv_path)
    fixtures.make_blank_docx(os.path.join(workspace, "blank.docx"))
    fixtures.make_blank_pptx(os.path.join(workspace, "blank.pptx"))

    theme = None
    for candidate in THEME_CANDIDATES:
        if os.path.exists(candidate):
            theme = os.path.join(workspace, "test.thmx")
            shutil.copyfile(candidate, theme)
            break
    if theme is None:
        log("[WARN] 未找到 .thmx 主题文件，ppt_apply_theme 将被标记为夹具缺失")

    state = {
        "baseUrl": args.base_url,
        "workspace": workspace,
        "createdAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "files": {
            "image": image,
            "csv": csv_path,
            "theme": theme,
            "blankDocx": os.path.join(workspace, "blank.docx"),
            "blankPptx": os.path.join(workspace, "blank.pptx"),
        },
        "word": None,
        "excel": None,
        "ppt": None,
        "steps": steps,
    }

    if not args.skip_word:
        log("\n---- Word 基线 ----")
        state["word"] = build_word(client, workspace, steps)
    if not args.skip_excel:
        log("\n---- Excel 基线 ----")
        state["excel"] = build_excel(client, workspace, steps)
    if not args.skip_ppt:
        log("\n---- PowerPoint 基线 ----")
        state["ppt"] = build_ppt(client, workspace, steps)

    state["elapsedSec"] = round(time.time() - start, 2)
    failures = [step for step in steps if step.get("isError")]
    state["failedSteps"] = [
        {"label": step["label"], "tool": step["tool"], "errorCode": step["errorCode"]}
        for step in failures
    ]

    with io.open(STATE_PATH, "w", encoding="utf-8") as handle:
        handle.write(json.dumps(state, ensure_ascii=False, indent=2))

    log("\n夹具完成：%s（%.1fs）" % (STATE_PATH, state["elapsedSec"]))
    if failures:
        log("失败步骤 %d 个：" % len(failures))
        for step in failures:
            log("  - %s %s %s" % (step["label"], step["tool"], step["errorCode"]))
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
