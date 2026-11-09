# -*- coding: utf-8 -*-
"""校验 cases.py 是否覆盖当前 server 的全部 tools/list 工具。

用法：
    py -X utf8 tests\\all-tools\\validate_matrix.py [--base-url http://127.0.0.1:8010]
"""

import argparse
import sys

from cases import CASES
from mcp_client import McpClient, McpTransportError


def main():
    parser = argparse.ArgumentParser(description="校验测试矩阵覆盖率")
    parser.add_argument("--base-url", default="http://127.0.0.1:8010")
    args = parser.parse_args()

    client = McpClient(args.base_url, timeout=30)
    try:
        client.initialize()
        tools = client.list_tools()
    except McpTransportError as error:
        print("无法连接 server：%s" % error)
        return 2
    finally:
        client.delete_session()

    actual = {item.get("name") for item in tools}
    covered = {item["tool"] for item in CASES if not item.get("missing")}
    missing = sorted(actual - covered)
    extra = sorted(covered - actual)
    missing_expected = sorted(item["tool"] for item in CASES if item.get("missing"))

    print("tools/list = %d，cases 覆盖 = %d" % (len(actual), len(actual & covered)))
    if missing:
        print("未被 cases.py 覆盖的工具（%d）：" % len(missing))
        for name in missing:
            print("  - " + name)
    if extra:
        print("cases.py 中存在但 server 没有的工具（%d）：" % len(extra))
        for name in extra:
            print("  - " + name)
    if missing_expected:
        print("标记为 missing 的工具（%d）：%s" % (len(missing_expected), ", ".join(missing_expected)))
    return 1 if (missing or extra) else 0


if __name__ == "__main__":
    sys.exit(main())
