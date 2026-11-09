# -*- coding: utf-8 -*-
"""AutoOfficeMCP 测试用 MCP HTTP 客户端（仅标准库）。

协议事实来源：
- Transport/HttpTransportHost.cs：POST /mcp，Mcp-Session-Id 绑定会话；GET /health。
- Protocol/McpProtocolHandler.cs：JSON-RPC 2.0；initialize/tools/list/tools/call。
- 工具结果：result.content[0].text = message + "\n" + dataJson；失败时 result.errorCode。
"""

import json
import socket
import time
import urllib.error
import urllib.request


DEFAULT_BASE_URL = "http://127.0.0.1:8010"


class McpTransportError(RuntimeError):
    """HTTP/连接层失败（不是工具执行失败）。"""

    def __init__(self, message, status=None, payload=None):
        RuntimeError.__init__(self, message)
        self.status = status
        self.payload = payload


class ToolCallResult(object):
    """一次 tools/call 的归一化结果。"""

    def __init__(self, tool, arguments, response):
        self.tool = tool
        self.arguments = arguments
        self.response = response or {}
        result = self.response.get("result") or {}
        self.is_error = bool(result.get("isError"))
        self.content = result.get("content") or []
        self.text = self._join_text(self.content)
        self.data = extract_data(self.text)
        self.error_code = result.get("errorCode") or ""
        self.error_message = result.get("errorMessage") or ""
        self.recoverable = result.get("recoverable")
        self.has_image = any(item.get("type") == "image" for item in self.content
                             if isinstance(item, dict))
        self.jsonrpc_error = self.response.get("error")

    @staticmethod
    def _join_text(content):
        parts = []
        for item in content:
            if isinstance(item, dict) and item.get("type") == "text":
                parts.append(item.get("text") or "")
        return "\n".join(parts)

    def __repr__(self):
        return "<ToolCallResult tool=%s is_error=%s code=%s>" % (
            self.tool, self.is_error, self.error_code or "-")


def extract_data(text):
    """从 message + JSON 拼接文本中提取 data 对象。

    服务器把 data 以紧凑 JSON 追加在换行之后；消息本身也可能含花括号。
    解析顺序：整段 JSON → 每一行 JSON → 最后一个 "\n{" 起的后缀。
    """
    if not text:
        return None
    stripped = text.strip()
    if not stripped:
        return None
    try:
        value = json.loads(stripped)
        return value if isinstance(value, (dict, list)) else None
    except ValueError:
        pass

    lines = stripped.splitlines()
    for line in reversed(lines):
        candidate = line.strip()
        if not candidate.startswith("{") and not candidate.startswith("["):
            continue
        try:
            value = json.loads(candidate)
        except ValueError:
            continue
        if isinstance(value, (dict, list)):
            return value

    index = stripped.rfind("\n{")
    while index >= 0:
        try:
            value = json.loads(stripped[index + 1:])
        except ValueError:
            index = stripped.rfind("\n{", 0, index)
            continue
        if isinstance(value, (dict, list)):
            return value
    return None


class McpClient(object):
    """单会话 MCP 客户端；非线程共享。"""

    def __init__(self, base_url=DEFAULT_BASE_URL, timeout=180.0, verbose=False):
        self.base_url = (base_url or DEFAULT_BASE_URL).rstrip("/")
        self.timeout = timeout
        self.verbose = verbose
        self.session_id = None
        self._next_id = 1
        self.server_info = None

    # ------------------------------------------------------------------ HTTP
    def _resolve(self, path):
        if path.startswith("http://") or path.startswith("https://"):
            return path
        return self.base_url + path

    def _request(self, method, path, body=None, headers=None, timeout=None):
        url = self._resolve(path)
        data = None
        request_headers = {
            "Accept": "application/json",
            "Connection": "close",
        }
        if body is not None:
            data = json.dumps(body, ensure_ascii=False).encode("utf-8")
            request_headers["Content-Type"] = "application/json; charset=utf-8"
        if headers:
            request_headers.update(headers)
        if self.session_id:
            request_headers["Mcp-Session-Id"] = self.session_id

        request = urllib.request.Request(url, data=data, headers=request_headers, method=method)
        try:
            with urllib.request.urlopen(request, timeout=timeout or self.timeout) as response:
                raw = response.read()
                content_type = response.headers.get("Content-Type", "")
                session_id = response.headers.get("Mcp-Session-Id")
                if session_id:
                    self.session_id = session_id
                text = raw.decode("utf-8", "replace")
                if "text/event-stream" in content_type.lower():
                    text = self._decode_sse(text)
                payload = json.loads(text) if text.strip() else {}
                return response.status, payload
        except urllib.error.HTTPError as error:
            try:
                text = error.read().decode("utf-8", "replace")
                payload = json.loads(text) if text.strip() else {}
            except Exception:
                payload = {}
            session_id = error.headers.get("Mcp-Session-Id") if error.headers else None
            if session_id:
                self.session_id = session_id
            raise McpTransportError(
                "HTTP %s: %s" % (error.code, text[:500]), error.code, payload)
        except (urllib.error.URLError, socket.timeout, ConnectionError) as error:
            raise McpTransportError("连接 %s 失败：%s" % (url, error))

    @staticmethod
    def _decode_sse(text):
        chunks = []
        for line in text.splitlines():
            if line.startswith("data:"):
                chunks.append(line[5:].lstrip())
        return "\n".join(chunks)

    # ------------------------------------------------------------ JSON-RPC
    def _next_request_id(self):
        value = self._next_id
        self._next_id += 1
        return value

    def raw_rpc(self, method, params=None, timeout=None):
        body = {
            "jsonrpc": "2.0",
            "id": self._next_request_id(),
            "method": method,
        }
        if params is not None:
            body["params"] = params
        if self.verbose:
            print("->", json.dumps(body, ensure_ascii=False)[:600])
        status, payload = self._request("POST", "/mcp", body, timeout=timeout)
        if self.verbose:
            print("<-", json.dumps(payload, ensure_ascii=False)[:1000])
        return status, payload

    def initialize(self):
        status, payload = self.raw_rpc("initialize", {
            "protocolVersion": "2024-11-05",
            "capabilities": {},
            "clientInfo": {"name": "AutoOfficeMCP-python-tests", "version": "1.0"},
        })
        if payload.get("error"):
            raise McpTransportError("initialize 失败：%s" % payload["error"])
        self.server_info = (payload.get("result") or {}).get("serverInfo") or {}
        try:
            self.raw_rpc("notifications/initialized", {})
        except McpTransportError:
            # 通知即使失败也不影响后续调用。
            pass
        return payload

    def ensure_session(self):
        if not self.session_id:
            self.initialize()
        return self.session_id

    def list_tools(self):
        self.ensure_session()
        _, payload = self.raw_rpc("tools/list", {})
        if payload.get("error"):
            raise McpTransportError("tools/list 失败：%s" % payload["error"])
        result = payload.get("result") or {}
        tools = result.get("tools") or []
        return tools

    def call(self, tool, arguments=None, timeout=None):
        self.ensure_session()
        body = {
            "name": tool,
            "arguments": arguments or {},
        }
        try:
            _, payload = self.raw_rpc("tools/call", body, timeout=timeout)
        except McpTransportError as error:
            if error.payload and error.payload.get("errorCode") == "SESSION_NOT_FOUND":
                self.session_id = None
                self.initialize()
                _, payload = self.raw_rpc("tools/call", body, timeout=timeout)
            else:
                raise
        if payload.get("error"):
            return ToolCallResult(tool, arguments, {
                "result": {
                    "isError": True,
                    "content": [{"type": "text", "text": json.dumps(payload["error"], ensure_ascii=False)}],
                    "errorCode": payload["error"].get("code"),
                    "errorMessage": payload["error"].get("message"),
                }
            })
        return ToolCallResult(tool, arguments, payload)

    # --------------------------------------------------------------- health
    def health(self, timeout=10.0):
        status, payload = self._request("GET", "/health", timeout=timeout)
        return payload

    def upload(self, filename, data):
        """POST /files/upload?name=...；测试夹具上传用。"""
        from urllib.parse import quote
        path = "/files/upload?name=" + quote(filename) + "&overwrite=true"
        request = urllib.request.Request(
            self._resolve(path), data=data,
            headers={"Content-Type": "application/octet-stream"}, method="POST")
        with urllib.request.urlopen(request, timeout=self.timeout) as response:
            return json.loads(response.read().decode("utf-8"))

    def delete_session(self):
        if not self.session_id:
            return
        try:
            self._request("DELETE", "/mcp")
        except Exception:
            pass
        finally:
            self.session_id = None


def wait_health(base_url=DEFAULT_BASE_URL, timeout=120.0, interval=1.0):
    """等待 server /health 可用。返回 health 字典。"""
    client = McpClient(base_url, timeout=5.0)
    deadline = time.time() + timeout
    last_error = None
    while time.time() < deadline:
        try:
            health = client.health()
            if health.get("ok"):
                return health
        except Exception as error:
            last_error = error
        time.sleep(interval)
    raise McpTransportError("等待 %s /health 超时：%s" % (base_url, last_error))
