# -*- coding: utf-8 -*-
"""AutoOfficeMCP 全工具功能测试执行器（Check.md 数据驱动）。

用法示例：
    py -X utf8 tests\\all-tools\\run_all.py --prepare
    py -X utf8 tests\\all-tools\\run_all.py --scenario B --parallel 4
    py -X utf8 tests\\all-tools\\run_all.py --app word --mode C --scenario both
    py -X utf8 tests\\all-tools\\run_all.py --tool word_insert_text --tool excel_write_data

结果：
    tests/all-tools/results/run-<timestamp>.json
    tests/all-tools/results/run-<timestamp>.md
"""

import argparse
import concurrent.futures
import hashlib
import io
import json
import os
import shutil
import subprocess
import sys
import time
import traceback

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import checks
import fixtures
from cases import CASES
from mcp_client import McpClient, McpTransportError

STATE_PATH = os.path.join(HERE, "fixtures.json")
RESULT_DIR = os.path.join(HERE, "results")
DEFAULT_BASE_URL = "http://127.0.0.1:8010"

WRITE_MODES = ("C", "U", "D")
MODE_SCENARIOS = {
    "C": "both",
    "F": "both",
    "R": "both",
    "O": "both",
    "U": "B",
    "D": "B",
}

# 场景 A 是全新空白文档；下列用例的工具必须依赖基线中的既有对象，
# 或空白文档天然没有可回读产物，只执行场景 B。
SCENARIO_OVERRIDES = {
    "W-04": "B", "W-07": "B", "W-19": "B", "W-22": "B", "W-23": "B",
    "W-27": "B", "W-59": "B", "W-64": "B", "W-65": "B",
    "E-01": "B", "E-11": "B", "E-12": "B", "E-13": "B", "E-21": "B",
    "E-22": "B", "E-24": "B", "E-28": "B", "E-29": "B", "E-35": "B",
    "E-44": "B", "E-47": "B", "E-52": "B", "E-58": "B", "E-59": "B",
    "P-01": "B", "P-02": "B", "P-08": "B", "P-16": "B", "P-23": "B",
    "P-26": "B", "P-09": "B", "P-32": "B",
    "X-02": "B", "X-03": "B", "X-04": "B", "X-05": "B",
}


def log(message):
    print(message, flush=True)


def sha256_file(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def snapshot(path):
    if not path or not os.path.exists(path):
        return {"exists": False, "sha256": "", "size": 0, "mtimeNs": 0}
    stat = os.stat(path)
    return {
        "exists": True,
        "sha256": sha256_file(path),
        "size": stat.st_size,
        "mtimeNs": stat.st_mtime_ns,
    }


def same_snapshot(before, after):
    return (before.get("exists") == after.get("exists")
            and before.get("sha256") == after.get("sha256")
            and before.get("size") == after.get("size")
            and before.get("mtimeNs") == after.get("mtimeNs"))


def copy_file(source, target):
    if not os.path.exists(source):
        raise FileNotFoundError(source)
    parent = os.path.dirname(target)
    if parent and not os.path.isdir(parent):
        os.makedirs(parent)
    shutil.copy2(source, target)
    return target


# ---------------------------------------------------------------- placeholders
class Context(object):
    def __init__(self, state, case, target, scenario, case_dir):
        self.state = state
        self.case = case
        self.target = target or ""
        self.scenario = scenario
        self.case_dir = case_dir
        self.outdir = os.path.join(case_dir, "outdir")
        self.paths = {
            "file": target or "",
            "image": state["files"]["image"],
            "csv": state["files"]["csv"],
            "theme": state["files"].get("theme") or "",
            "outdir": self.outdir,
            "out_xlsx": os.path.join(case_dir, "out.xlsx"),
            "out_csv": os.path.join(case_dir, "out.csv"),
            "out_txt": os.path.join(case_dir, "out.txt"),
            "out_md": os.path.join(case_dir, "out.md"),
            "out_pdf": os.path.join(case_dir, "out.pdf"),
            "out_docx": os.path.join(case_dir, "out.docx"),
            "aux_docx": os.path.join(case_dir, "aux-base.docx"),
            "aux_docx2": os.path.join(case_dir, "aux-base2.docx"),
            "aux_xlsx": os.path.join(case_dir, "aux-base.xlsx"),
            "aux_xlsx2": os.path.join(case_dir, "aux-base2.xlsx"),
            "aux_pptx": os.path.join(case_dir, "aux-base.pptx"),
        }
        excel = state.get("excel") or {}
        ppt = state.get("ppt") or {}
        self.paths["chart"] = excel.get("chart_name") or "Format!Chart 1"
        self.paths["chart_plain"] = str(self.paths["chart"]).split("!")[-1]
        self.paths["ppt_pic"] = str(ppt.get("picture_shape") or 3)
        self.paths["ppt_table"] = str(ppt.get("table_shape_slide2") or 4)
        self.paths["ppt_group"] = str(ppt.get("group_shape") or 7)
        self.paths["ppt_layout"] = str(ppt.get("layout") or "两栏内容")
        layouts = [item.get("name") for item in
                   ((ppt.get("layouts") or {}).get("layouts") or [])]
        self.paths["ppt_alt_layout"] = next(
            (name for name in layouts if "标题" in str(name) and "内容" not in str(name)),
            layouts[2] if len(layouts) > 2 else self.paths["ppt_layout"])
        shapes1 = (ppt.get("shapes_slide1") or {}).get("shapes") or []
        text_shapes = [item.get("id") for item in shapes1
                       if item.get("hasText") and item.get("type") != 13]
        self.paths["ppt_title"] = str(text_shapes[0] if text_shapes else 4)
        self.paths["ppt_body"] = str(text_shapes[1] if len(text_shapes) > 1 else 5)
        # 让 verifier 能拿到解析后的关键路径。
        case["_out_xlsx"] = self.paths["out_xlsx"]
        case["_out_csv"] = self.paths["out_csv"]
        case["_out_txt"] = self.paths["out_txt"]
        case["_out_md"] = self.paths["out_md"]
        case["_out_pdf"] = self.paths["out_pdf"]
        case["_out_docx"] = self.paths["out_docx"]
        case["_outdir"] = self.paths["outdir"]
        case["_ppt_pic"] = int(self.paths["ppt_pic"])
        case["_ppt_group"] = int(self.paths["ppt_group"])

    def resolve(self, value):
        if isinstance(value, str):
            text = value
            for key, replacement in self.paths.items():
                text = text.replace("{" + key + "}", str(replacement))
            return text
        if isinstance(value, list):
            return [self.resolve(item) for item in value]
        if isinstance(value, dict):
            return {key: self.resolve(item) for key, item in value.items()}
        return value


# ------------------------------------------------------------------- fixtures
def load_state(base_url, prepare):
    if not os.path.exists(STATE_PATH):
        if not prepare:
            raise SystemExit("缺少夹具状态 %s；请先运行 prepare_fixtures.py 或加 --prepare。" % STATE_PATH)
        run_prepare(base_url, force=False)
    with io.open(STATE_PATH, encoding="utf-8") as handle:
        state = json.load(handle)
    if state.get("baseUrl") != base_url:
        if prepare:
            run_prepare(base_url, force=True)
            with io.open(STATE_PATH, encoding="utf-8") as handle:
                state = json.load(handle)
        else:
            raise SystemExit("夹具状态 baseUrl=%r 与目标 %r 不一致；请重建。" %
                             (state.get("baseUrl"), base_url))
    return state


def run_prepare(base_url, force):
    command = [sys.executable, "-X", "utf8",
               os.path.join(HERE, "prepare_fixtures.py"), "--base-url", base_url]
    if force:
        command.append("--force")
    log("构建夹具：%s" % " ".join(command))
    code = subprocess.call(command)
    if code != 0:
        raise SystemExit("夹具构建失败，退出码 %d" % code)


def prepare_case_files(state, case, scenario, case_dir):
    """复制/创建场景目标文件和辅助文件。返回 target 路径（可为 None）。"""
    app = case.get("app") if case.get("app") != "common" else case.get("base_app", "ppt")
    needs = case.get("needs") or []
    extensions = {"word": "docx", "excel": "xlsx", "ppt": "pptx"}
    target = None
    if not case.get("skip_file"):
        ext = extensions.get(app)
        if ext:
            target = os.path.join(case_dir, "check-%s-%s.%s" % (scenario, case["id"], ext))
            if scenario == "A":
                if app == "word":
                    copy_file(state["files"]["blankDocx"], target)
                elif app == "ppt":
                    copy_file(state["files"]["blankPptx"], target)
                # Excel 场景 A 由调用方用 excel_create_workbook 创建。
            else:
                source = {"word": state.get("word"), "excel": state.get("excel"),
                          "ppt": state.get("ppt")}.get(app)
                if not source or not source.get("path"):
                    raise RuntimeError("缺少 %s 基线夹具" % app)
                copy_file(source["path"], target)

    for need in needs:
        if need == "base_docx":
            source, target_name = state["word"]["path"], "aux-base.docx"
        elif need == "base_docx2":
            source, target_name = state["word"]["path"], "aux-base2.docx"
        elif need == "base_xlsx":
            source, target_name = state["excel"]["path"], "aux-base.xlsx"
        elif need == "base_xlsx2":
            source, target_name = state["excel"]["path"], "aux-base2.xlsx"
        elif need == "base_pptx":
            source, target_name = state["ppt"]["path"], "aux-base.pptx"
        else:
            raise RuntimeError("未知辅助夹具 %r" % need)
        copy_file(source, os.path.join(case_dir, target_name))
    return target


# ------------------------------------------------------------------- executor
class CaseRunner(object):
    def __init__(self, base_url, state, server_tools, run_id, timeout):
        self.base_url = base_url
        self.state = state
        self.server_tools = server_tools
        self.run_id = run_id
        self.timeout = timeout
        self.workspace = state["workspace"]

    def run(self, case, scenario):
        started = time.time()
        # 每个用例独立副本：Context 会写入 _out_*、_ppt_* 等运行期字段，
        # 同一工具的 A/B 场景可能并发执行，不能共享原字典。
        case = dict(case)
        cid = case["id"]
        result = {
            "id": cid,
            "tool": case["tool"],
            "app": case.get("app"),
            "mode": case.get("mode"),
            "scenario": scenario,
            "status": "",
            "durationSec": 0,
            "errorCode": "",
            "message": "",
            "failures": [],
            "fileBefore": {},
            "fileAfter": {},
            "outputs": [],
            "note": case.get("note", ""),
        }
        if case.get("missing") or case["tool"] not in self.server_tools:
            result["status"] = "SKIP_REMOVED"
            result["message"] = "工具不在当前 tools/list 中（Check.md 6.5 / T11 清理）"
            result["durationSec"] = round(time.time() - started, 2)
            return result

        case_dir = os.path.join(self.workspace, "_check_runs", self.run_id,
                                "%s-%s" % (cid, scenario))
        client = McpClient(self.base_url, timeout=self.timeout)
        try:
            os.makedirs(case_dir, exist_ok=True)
            target = prepare_case_files(self.state, case, scenario, case_dir)
            ctx = Context(self.state, case, target, scenario, case_dir)

            if scenario == "A" and target and target.lower().endswith(".xlsx"):
                created = client.call("excel_create_workbook", {
                    "path": target, "sheets": ["Sheet1"], "overwrite": True, "open": True,
                })
                if created.is_error:
                    result["status"] = "SKIP_FIXTURE"
                    result["message"] = "场景 A 创建工作簿失败：%s %s" % (
                        created.error_code, created.text[:300])
                    return self._finish(result, started)

            setup_failures = self._run_setup(client, case, ctx, target)
            if setup_failures:
                result["status"] = "SKIP_FIXTURE"
                result["message"] = "预置步骤失败：" + "；".join(setup_failures)
                return self._finish(result, started)

            before = snapshot(target)
            result["fileBefore"] = before
            aux_before = self._snapshot_aux(ctx)

            readback_specs = self._readback_specs(case)
            pre = self._run_readbacks(client, ctx, readback_specs, target, phase="pre")
            call_args = self._build_call_args(case, ctx, target)
            save_policy = call_args.get("savePolicy")

            try:
                call_result = client.call(case["tool"], call_args,
                                          timeout=case.get("timeout", self.timeout))
            except McpTransportError as error:
                result["status"] = "ERROR"
                result["message"] = "传输失败：%s" % error
                result["failures"].append(result["message"])
                return self._finish(result, started)

            after = snapshot(target)
            result["fileAfter"] = after
            aux_after = self._snapshot_aux(ctx)
            post = self._run_readbacks(client, ctx, readback_specs, target, phase="post")

            result["errorCode"] = call_result.error_code
            result["message"] = call_result.text.split("\n", 1)[0][:500]
            outputs = self._collect_outputs(ctx)
            result["outputs"] = outputs
            result["readback"] = {
                tool: {
                    "isError": bool(item is not None and item.is_error),
                    "errorCode": (item.error_code if item is not None else "TRANSPORT"),
                    "dataKeys": sorted((item.data or {}).keys())
                    if item is not None and isinstance(item.data, dict) else [],
                }
                for tool, item in post.items()
            }

            expected = case.get("expect") or []
            failures = []
            if call_result.is_error:
                if call_result.error_code in expected:
                    status = "GATED"
                else:
                    status = "FAIL"
                    failures.append("工具返回错误 %s：%s" % (
                        call_result.error_code or "-", result["message"]))
            else:
                if expected:
                    status = "FAIL"
                    failures.append("预期错误码 %r，但调用成功" % (expected,))
                else:
                    status = "PASS"

            if status != "GATED":
                failures.extend(self._generic_checks(
                    case, scenario, target, before, after, aux_before, aux_after,
                    save_policy, post, call_result, expected))
                check_ctx = {
                    "case": case,
                    "pre": pre,
                    "post": post,
                    "result": call_result,
                    "before": before,
                    "after": after,
                    "workspace": self.workspace,
                }
                failures.extend(checks.run_verifier(case.get("verify"), check_ctx))

            if failures:
                if status == "PASS":
                    status = "FAIL"
                failure_text = "；".join(failures)
                result["failures"].extend(failures)
            else:
                failure_text = ""
            result["status"] = status
            if failure_text:
                result["message"] = (result["message"] + " | " if result["message"] else "") + failure_text
            return self._finish(result, started)
        except Exception as error:
            result["status"] = "ERROR"
            result["message"] = "%s: %s" % (type(error).__name__, error)
            result["failures"].append(traceback.format_exc(limit=4))
            return self._finish(result, started)
        finally:
            client.delete_session()
            self._cleanup(case_dir)

    def _finish(self, result, started):
        result["durationSec"] = round(time.time() - started, 2)
        return result

    def _cleanup(self, case_dir):
        try:
            if os.path.isdir(case_dir):
                shutil.rmtree(case_dir, ignore_errors=True)
        except Exception:
            pass

    def _snapshot_aux(self, ctx):
        values = {}
        for key, path in ctx.paths.items():
            if key.startswith("aux_") and path and os.path.exists(path):
                values[path] = snapshot(path)
        return values

    def _collect_outputs(self, ctx):
        outputs = []
        for key, path in ctx.paths.items():
            if key.startswith("out") and path:
                if key == "outdir":
                    if os.path.isdir(path):
                        outputs.append({"path": path, "files": os.listdir(path)})
                elif os.path.exists(path):
                    outputs.append({"path": path, "size": os.path.getsize(path)})
        return outputs

    def _run_setup(self, client, case, ctx, target):
        failures = []
        for step in case.get("setup") or []:
            args = ctx.resolve(step.get("args") or {})
            if target and "file" not in args:
                args["file"] = target
            args.setdefault("savePolicy", "save")
            args.setdefault("confirm", True)
            try:
                result = client.call(step["tool"], args, timeout=self.timeout)
            except McpTransportError as error:
                failures.append("%s 传输失败：%s" % (step["tool"], error))
                continue
            if result.is_error:
                failures.append("%s -> %s %s" % (
                    step["tool"], result.error_code, result.text[:200]))
                continue
            capture = step.get("capture")
            if capture and isinstance(result.data, dict):
                value = result.data.get("shapeId")
                if value is None:
                    value = result.data.get("id")
                if value is not None:
                    ctx.paths[capture] = str(value)
        return failures

    def _readback_specs(self, case):
        specs = case.get("readback")
        if specs is None:
            app = case.get("app")
            if app == "word":
                specs = [{"tool": "word_document_stats", "args": {}},
                         {"tool": "word_list_paragraphs", "args": {"maxCount": 60}}]
            elif app == "excel":
                specs = [{"tool": "excel_get_context", "args": {}},
                         {"tool": "excel_list_sheets", "args": {}}]
            elif app == "ppt":
                specs = [{"tool": "ppt_get_presentation_info", "args": {}},
                         {"tool": "ppt_list_shapes", "args": {"slideIndex": 1}}]
            elif app == "common":
                specs = [{"tool": "office_list_documents", "args": {}}]
            else:
                specs = []
        return specs or []

    def _run_readbacks(self, client, ctx, specs, target, phase):
        results = {}
        for spec in specs:
            args = ctx.resolve(spec.get("args") or {})
            if target and "file" not in args:
                args["file"] = target
            if "savePolicy" not in args:
                args["savePolicy"] = "none"
            try:
                results[spec["tool"]] = client.call(
                    spec["tool"], args, timeout=min(self.timeout, 240))
            except McpTransportError as error:
                results[spec["tool"]] = None
                log("[readback:%s] %s 传输失败：%s" % (phase, spec["tool"], error))
        return results

    def _build_call_args(self, case, ctx, target):
        args = ctx.resolve(case.get("args") or {})
        if target and not case.get("skip_file") and "file" not in args:
            args["file"] = target
        mode = case.get("mode")
        if "savePolicy" not in args:
            if case.get("save"):
                args["savePolicy"] = case["save"]
            elif mode == "R":
                args["savePolicy"] = "none"
            elif mode in WRITE_MODES:
                args["savePolicy"] = "save"
            else:
                args["savePolicy"] = "none"
        if mode in ("C", "U", "D", "F") and "confirm" not in args:
            args["confirm"] = True
        return args

    def _generic_checks(self, case, scenario, target, before, after,
                        aux_before, aux_after, save_policy, post, call_result, expected):
        failures = []
        mode = case.get("mode")
        if target:
            if mode == "R" and before.get("exists") and not same_snapshot(before, after):
                failures.append("只读工具改变了文件（SHA/长度/mtime）")
            if mode in WRITE_MODES or (mode == "O" and save_policy == "save"):
                if (save_policy == "save" and case.get("expect_change") is not False
                        and before.get("exists") and after.get("exists")
                        and same_snapshot(before, after)):
                    failures.append("写工具返回成功但文件未变化（未落盘）")
            if mode == "F" and case.get("expect_change") is not True:
                if before.get("exists") and not same_snapshot(before, after):
                    failures.append("文件类工具修改了源文件")
            if mode == "F" and case.get("expect_change") is True:
                if before.get("exists") and after.get("exists") and same_snapshot(before, after):
                    failures.append("导入类工具未改变目标文件")
        for path, old in aux_before.items():
            new = aux_after.get(path, {})
            if not same_snapshot(old, new):
                failures.append("辅助源文件被修改：%s" % os.path.basename(path))
        if post:
            successes = [result for result in post.values()
                         if result is not None and not result.is_error]
            if not successes:
                failures.append("所有回读工具均失败")
        if not call_result.is_error and expected:
            failures.append("预期门禁未触发")
        return failures


def discover_tools(base_url):
    client = McpClient(base_url, timeout=30)
    client.initialize()
    tools = client.list_tools()
    client.delete_session()
    return {item.get("name") for item in tools}


def select_cases(args):
    selected = []
    for case in CASES:
        if args.tool and case["tool"] not in args.tool:
            continue
        if args.app and case.get("app") not in args.app and case.get("base_app") not in args.app:
            continue
        if args.mode and case.get("mode") not in args.mode:
            continue
        selected.append(case)
    return selected


def scenarios_for(case, requested):
    configured = (case.get("scenario")
                  or SCENARIO_OVERRIDES.get(case.get("id"))
                  or MODE_SCENARIOS.get(case.get("mode"), "both"))
    if requested == "both":
        if configured == "both":
            return ["A", "B"]
        return [configured]
    if configured == "both":
        return [requested]
    return [requested] if requested == configured else []


def baseline_locks(workspace):
    locks = set()
    for dirpath, _, filenames in os.walk(workspace):
        for name in filenames:
            if name.startswith("~$"):
                locks.add(os.path.join(dirpath, name))
    return locks


def process_counts():
    counts = {}
    for image in ("WINWORD.EXE", "EXCEL.EXE", "POWERPNT.EXE"):
        try:
            output = subprocess.check_output(
                ["tasklist", "/FI", "IMAGENAME eq " + image, "/NH"],
                stderr=subprocess.DEVNULL).decode("mbcs", "replace")
        except Exception:
            output = ""
        counts[image] = output.lower().count(image.lower())
    return counts


def global_checks(state, health_before, health_after, locks_before, locks_after,
                  processes_before, processes_after):
    findings = []
    new_locks = sorted(locks_after - locks_before)
    if new_locks:
        findings.append("残留 ~$ 锁文件：%r" % new_locks[:10])
    if health_after.get("runningJobCount"):
        findings.append("结束后仍有运行中作业：%r" % health_after.get("runningJobCount"))
    if health_after.get("activeWorkerProcessCount"):
        findings.append("结束后仍有活动 worker 进程：%r" %
                        health_after.get("activeWorkerProcessCount"))
    grew = {image: processes_after.get(image, 0) - processes_before.get(image, 0)
            for image in processes_after
            if processes_after.get(image, 0) > processes_before.get(image, 0)}
    if grew:
        findings.append("Office 进程数增加：%r" % grew)
    return findings


def write_reports(results, run_id, base_url, summary, findings, state):
    os.makedirs(RESULT_DIR, exist_ok=True)
    json_path = os.path.join(RESULT_DIR, "run-%s.json" % run_id)
    md_path = os.path.join(RESULT_DIR, "run-%s.md" % run_id)
    payload = {
        "runId": run_id,
        "baseUrl": base_url,
        "workspace": state.get("workspace"),
        "createdAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "fixtureFailures": state.get("failedSteps") or [],
        "summary": summary,
        "globalFindings": findings,
        "results": results,
    }
    with io.open(json_path, "w", encoding="utf-8") as handle:
        handle.write(json.dumps(payload, ensure_ascii=False, indent=2))

    lines = []
    lines.append("# AutoOfficeMCP Check.md 测试报告 %s" % run_id)
    lines.append("")
    lines.append("- BaseUrl: `%s`" % base_url)
    lines.append("- Workspace: `%s`" % state.get("workspace"))
    lines.append("- 用例: %d；PASS %d / GATED %d / FAIL %d / SKIP %d / ERROR %d" % (
        summary["total"], summary["PASS"], summary["GATED"], summary["FAIL"],
        summary["SKIP"], summary["ERROR"]))
    lines.append("")
    if findings:
        lines.append("## 全局发现")
        lines.append("")
        for item in findings:
            lines.append("- %s" % item)
        lines.append("")
    if state.get("failedSteps"):
        lines.append("## 夹具构建失败")
        lines.append("")
        for item in state["failedSteps"]:
            lines.append("- %s / %s / %s" % (item.get("label"), item.get("tool"),
                                             item.get("errorCode")))
        lines.append("")

    problems = [item for item in results
                if item["status"] in ("FAIL", "GATED", "SKIP_REMOVED", "ERROR", "SKIP_FIXTURE")]
    lines.append("## 问题清单（%d）" % len(problems))
    lines.append("")
    lines.append("| ID | 工具 | 场景 | 状态 | 错误码 | 说明 |")
    lines.append("| :--- | :--- | :--- | :--- | :--- | :--- |")
    for item in problems:
        message = (item.get("message") or "").replace("|", "\\|").replace("\n", " ")[:300]
        lines.append("| %s | `%s` | %s | %s | %s | %s |" % (
            item["id"], item["tool"], item["scenario"], item["status"],
            item.get("errorCode") or "", message))
    lines.append("")

    lines.append("## 全部用例")
    lines.append("")
    lines.append("| ID | 工具 | 模式 | 场景 | 状态 | 耗时(s) |")
    lines.append("| :--- | :--- | :--- | :--- | :--- | :--- |")
    for item in results:
        lines.append("| %s | `%s` | %s | %s | %s | %.2f |" % (
            item["id"], item["tool"], item.get("mode"), item["scenario"],
            item["status"], item.get("durationSec") or 0))
    with io.open(md_path, "w", encoding="utf-8") as handle:
        handle.write("\n".join(lines))
    return json_path, md_path


def main():
    parser = argparse.ArgumentParser(description="AutoOfficeMCP 全工具功能测试")
    parser.add_argument("--base-url", default=DEFAULT_BASE_URL)
    parser.add_argument("--prepare", action="store_true", help="运行前重建夹具")
    parser.add_argument("--tool", action="append", default=[], help="只测指定工具（可多次）")
    parser.add_argument("--app", action="append", default=[],
                        choices=["word", "excel", "ppt", "common"])
    parser.add_argument("--mode", action="append", default=[],
                        choices=["C", "U", "D", "R", "F", "O"])
    parser.add_argument("--scenario", choices=["A", "B", "both"], default="both")
    parser.add_argument("--parallel", type=int, default=3)
    parser.add_argument("--timeout", type=float, default=240.0)
    parser.add_argument("--max-cases", type=int, default=0)
    args = parser.parse_args()

    if args.prepare:
        run_prepare(args.base_url, force=True)
    state = load_state(args.base_url, prepare=True)

    try:
        server_tools = discover_tools(args.base_url)
    except McpTransportError as error:
        raise SystemExit("无法连接 server：%s" % error)
    log("server tools = %d；夹具 workspace = %s" % (len(server_tools), state["workspace"]))

    client = McpClient(args.base_url, timeout=30)
    health_before = client.health()
    client.delete_session()
    locks_before = baseline_locks(state["workspace"])
    processes_before = process_counts()

    cases = select_cases(args)
    tasks = []
    for case in cases:
        for scenario in scenarios_for(case, args.scenario):
            tasks.append((case, scenario))
    if args.max_cases > 0:
        tasks = tasks[:args.max_cases]
    if not tasks:
        raise SystemExit("没有匹配的用例。")

    run_id = time.strftime("%Y%m%d-%H%M%S")
    runner = CaseRunner(args.base_url, state, server_tools, run_id, args.timeout)
    log("开始执行 %d 个用例（parallel=%d，run=%s）" % (len(tasks), args.parallel, run_id))

    results = []
    started = time.time()
    with concurrent.futures.ThreadPoolExecutor(max_workers=max(1, args.parallel)) as pool:
        future_map = {pool.submit(runner.run, case, scenario): (case, scenario)
                      for case, scenario in tasks}
        for future in concurrent.futures.as_completed(future_map):
            case, scenario = future_map[future]
            try:
                result = future.result()
            except Exception as error:
                result = {
                    "id": case["id"], "tool": case["tool"], "app": case.get("app"),
                    "mode": case.get("mode"), "scenario": scenario, "status": "ERROR",
                    "durationSec": 0, "errorCode": "", "message": str(error),
                    "failures": [traceback.format_exc(limit=4)], "fileBefore": {},
                    "fileAfter": {}, "outputs": [], "note": case.get("note", ""),
                }
            results.append(result)
            flag = {"PASS": " ", "GATED": "G", "FAIL": "F", "ERROR": "E"}.get(result["status"], "S")
            log("[%s] %-5s %-9s %-40s %s" % (
                flag, result["id"], result["scenario"], result["tool"],
                (result.get("errorCode") or "") + " " + (result.get("message") or "")[:160]))

    results.sort(key=lambda item: (item["id"], item["scenario"]))
    summary = {"total": len(results), "PASS": 0, "GATED": 0, "FAIL": 0,
               "SKIP": 0, "ERROR": 0, "SKIP_REMOVED": 0, "SKIP_FIXTURE": 0}
    for item in results:
        status = item["status"]
        if status in ("SKIP_REMOVED", "SKIP_FIXTURE"):
            summary["SKIP"] += 1
            summary[status] += 1
        else:
            summary[status] = summary.get(status, 0) + 1

    time.sleep(3)
    client = McpClient(args.base_url, timeout=30)
    health_after = client.health()
    client.delete_session()
    locks_after = baseline_locks(state["workspace"])
    processes_after = process_counts()
    findings = global_checks(state, health_before, health_after,
                             locks_before, locks_after,
                             processes_before, processes_after)

    json_path, md_path = write_reports(results, run_id, args.base_url, summary, findings, state)
    elapsed = time.time() - started

    log("")
    log("==== 汇总 ====")
    log("用例 %d：PASS %d / GATED %d / FAIL %d / SKIP %d / ERROR %d，用时 %.1fs" % (
        summary["total"], summary["PASS"], summary["GATED"], summary["FAIL"],
        summary["SKIP"], summary["ERROR"], elapsed))
    failures = [item for item in results if item["status"] in ("FAIL", "ERROR")]
    if failures:
        log("失败 %d 个：" % len(failures))
        for item in failures:
            log("  - %s %s %s: %s" % (item["id"], item["tool"], item["scenario"],
                                      item.get("message") or "")[:400])
    if findings:
        log("全局发现：")
        for item in findings:
            log("  - " + item)
    log("报告：%s" % json_path)
    log("      %s" % md_path)
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
