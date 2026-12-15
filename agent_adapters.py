"""Adapters all accept one audit task and return the same validated JSON."""

from ipaddress import ip_address
import json
import os
from pathlib import Path
import re
from shutil import which
import subprocess
import sys
from tempfile import TemporaryDirectory
from urllib.error import HTTPError, URLError
from urllib.parse import urlsplit
from urllib.request import HTTPRedirectHandler, ProxyHandler, Request, build_opener

from audit import encode


class InvalidReply(ValueError):
    """The model returned unusable JSON, as distinct from a transport failure."""


ROOT = Path(__file__).resolve().parent
RUNTIME = ROOT / "data" / "agent-runtime"
CODEX_RUNTIME = RUNTIME / "codex"
TIMEOUT = 150
RESPONSE_SCHEMA = {
    "type": "object", "additionalProperties": False, "required": ["run_id", "task_id", "items"],
    "properties": {
        "run_id": {"type": "integer"}, "task_id": {"type": "string"},
        "items": {"type": "array", "items": {
            "type": "object", "additionalProperties": False,
            "required": ["metric", "assessment", "next_check", "evidence_ids"],
            "properties": {
                "metric": {"type": "string"}, "assessment": {"type": "string"}, "next_check": {"type": "string"},
                "evidence_ids": {"type": "array", "items": {"type": "string"}},
            },
        }},
    },
}


def local_url(value):
    try:
        url = urlsplit(value)
        if url.hostname == "localhost":
            value = value.replace("://localhost", "://127.0.0.1", 1)
            url = urlsplit(value)
        if (url.scheme != "http" or not ip_address(url.hostname).is_loopback or url.port is None
                or url.username or url.password or url.query or url.fragment):
            return None
        return value.rstrip("/")
    except ValueError:
        return None


def executable(value):
    found = which(value)
    return found if found and Path(found).suffix.lower() not in {".cmd", ".bat", ".ps1"} else None


def desktop_workbuddy_roots():
    override = os.getenv("METRIC_AUDIT_WORKBUDDY_DIR")
    if override:
        yield Path(override)
    if os.name != "nt":
        return
    import winreg

    uninstall_key = r"Software\Microsoft\Windows\CurrentVersion\Uninstall"
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for view in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
            try:
                with winreg.OpenKey(hive, uninstall_key, 0, winreg.KEY_READ | view) as registry:
                    for index in range(winreg.QueryInfoKey(registry)[0]):
                        with winreg.OpenKey(registry, winreg.EnumKey(registry, index)) as product:
                            try:
                                name = winreg.QueryValueEx(product, "DisplayName")[0]
                                if not isinstance(name, str) or not re.match(r"WorkBuddy(?:\s|$)", name):
                                    continue
                                icon = winreg.QueryValueEx(product, "DisplayIcon")[0]
                                candidate = Path(str(icon).split(",", 1)[0].strip('" '))
                                if candidate.name.lower() == "workbuddy.exe" and candidate.is_file():
                                    yield candidate.parent
                            except OSError:
                                continue
            except OSError:
                continue


def workbuddy_command():
    configured = os.getenv("METRIC_AUDIT_WORKBUDDY_EXE")
    if configured:
        return [native] if (native := executable(configured)) else None
    portable = RUNTIME / "workbuddy-bin" / "codebuddy.exe"
    if portable.is_file():
        return [str(portable)]
    if native := executable("codebuddy"):
        return [native]
    if not (node := executable("node")):
        return None
    for root in desktop_workbuddy_roots():
        versions = [path for path in (root / "versions").glob("*") if re.fullmatch(r"\d+(?:\.\d+)+", path.name)]
        for version in sorted(versions, key=lambda path: tuple(map(int, path.name.split("."))), reverse=True):
            entry = version / "resources" / "app.asar.unpacked" / "cli" / "dist" / "codebuddy-lite-wb.mjs"
            if entry.is_file():
                return [node, str(entry)]
    return None


def adapters():
    configured = {}
    if codex := executable(os.getenv("METRIC_AUDIT_CODEX_EXE", "codex")):
        configured["codex"] = ("Codex CLI", codex)
    if workbuddy := workbuddy_command():
        configured["workbuddy"] = ("WorkBuddy Code CLI", workbuddy)
    command_text = os.getenv("METRIC_AUDIT_AGENT_COMMAND", "")
    if command_text:
        try:
            command = json.loads(command_text)
            if (isinstance(command, list) and command and all(isinstance(arg, str) and arg for arg in command)
                    and (program := executable(command[0]))):
                configured["command"] = ("自定义 Agent 命令", [program, *command[1:]])
        except json.JSONDecodeError:
            pass
    if endpoint := local_url(os.getenv("METRIC_AUDIT_AGENT_BRIDGE_URL", "")):
        configured["bridge"] = ("本地 Agent 桥接", endpoint)
    endpoint = local_url(os.getenv("METRIC_AUDIT_AGENT_URL", "http://127.0.0.1:11434/v1"))
    model = os.getenv("METRIC_AUDIT_AGENT_MODEL", "").strip()
    if endpoint and model:
        configured["openai"] = ("本地兼容模型", (endpoint, model))
    preferred = os.getenv("METRIC_AUDIT_DEFAULT_AGENT")
    if preferred in configured:
        return {preferred: configured[preferred], **configured}
    return configured


def describe():
    return [{"id": key, "label": name} for key, (name, _) in adapters().items()] + [
        {"id": "cloud", "label": "自定义云端模型"},
    ]


def cloud_target(value):
    if not isinstance(value, dict) or not all(isinstance(value.get(field), str) for field in ("url", "model")):
        raise ValueError("请填写云端 API Base URL 和模型 ID。")
    url, model = (value[field].strip() for field in ("url", "model"))
    try:
        parsed = urlsplit(url)
        if (parsed.scheme != "https" or not parsed.hostname or parsed.username or parsed.password
                or parsed.query or parsed.fragment or len(url) > 2048 or any(char.isspace() for char in url)):
            raise ValueError
        if parsed.hostname.casefold() == "localhost":
            raise ValueError
        try:
            address = ip_address(parsed.hostname)
        except ValueError:
            address = None
        if address is not None and not address.is_global:
            raise ValueError
        parsed.port  # Validate any supplied port.
    except ValueError:
        raise ValueError("请填写服务商提供的 HTTPS API Base URL，地址中不要包含密钥或查询参数。") from None
    if not model or len(model) > 200:
        raise ValueError("请填写服务商控制台显示的模型 ID。")
    if parsed.hostname == "api.deepseek.com":
        if parsed.path.rstrip("/") not in ("", "/v1", "/chat/completions", "/v1/chat/completions"):
            raise ValueError("DeepSeek 官方直连请填写 https://api.deepseek.com，工作台会补齐 Chat Completions 路径。")
        if model.casefold() in ("deepseek-chat", "deepseek-reasoner"):
            raise ValueError("DeepSeek 官方接口已停用该旧模型名，请改用 deepseek-flash 或 deepseek-v4-pro。")
    url = url.rstrip("/")
    endpoint = url if parsed.path.rstrip("/").endswith("/chat/completions") else url + "/chat/completions"
    return endpoint, model


def cloud_settings(value):
    endpoint, model = cloud_target(value)
    key = value.get("api_key")
    if not isinstance(key, str) or not key or len(key) > 2000 or not re.fullmatch(r"[!-~]+", key):
        raise ValueError("请粘贴有效的 API Key，勿包含空格或换行。")
    return endpoint, model, key


class NoRedirect(HTTPRedirectHandler):
    def redirect_request(self, *args, **kwargs):
        return None


def cloud_error_hint(error):
    # Provider messages may echo the workbook, prompt or credentials. Return only known diagnostics.
    hints = {
        401: "认证失败，请检查该服务商的 API Key。",
        402: "账号余额不足，请检查服务商账户。",
        403: "访问被拒绝，请核对模型权限和服务商访问限制。",
        404: "未找到接口或模型，请核对 API 地址和模型 ID。",
        413: "请求体过大，请缩小工作簿或拆分数据。",
        429: "达到调用频率或配额限制，请检查额度并稍后重试。",
    }
    if error.code not in (400, 404, 422):
        return hints.get(error.code, "服务暂时不可用，请检查服务状态。" if error.code >= 500 else "请检查服务商配置。")
    try:
        body = json.loads(error.read(16_384))
        info = body.get("error", body) if isinstance(body, dict) else {}
        detail = str(info).casefold()
    except (ValueError, OSError, RecursionError):
        detail = ""
    if any(word in detail for word in ("context length", "context_length", "context window", "too many tokens",
                                        "input too long", "上下文", "输入过长")):
        return "输入超出模型上下文，请使用长上下文模型或拆分数据。"
    if "response_format" in detail or "json_object" in detail or "json mode" in detail:
        return "服务商拒绝 JSON 输出参数，请选择支持 JSON 对象输出的 Chat Completions 模型。"
    if "thinking" in detail or "reasoning_effort" in detail:
        return "服务商拒绝了思考模式参数，请检查模型版本与接口兼容性。"
    if "model" in detail or "模型" in detail:
        return "服务商提示模型参数异常，请核对模型 ID 是否存在、是否已停用及账号权限。"
    return hints.get(error.code, "请求格式或参数不被接受。请先在云端模型设置中测试连接，核对接口与模型 ID。")


def call_http(url, payload, api_key=None):
    headers = {"Content-Type": "application/json"}
    if api_key:
        headers["Authorization"] = "Bearer " + api_key
    request = Request(url, headers=headers, data=encode(payload).encode())
    label = "云端模型" if api_key else "本地 Agent"
    try:
        with build_opener(ProxyHandler({}), NoRedirect()).open(request, timeout=TIMEOUT) as response:
            return json.loads(response.read(250_000))
    except HTTPError as error:
        with error:
            hint = cloud_error_hint(error) if api_key else "请核对服务配置。"
        raise ValueError(f"{label}返回 HTTP {error.code}。{hint}") from error
    except (URLError, TimeoutError) as error:
        raise ValueError(f"{label}连接失败或超时，请检查服务后重试。") from error
    except json.JSONDecodeError as error:
        raise InvalidReply(f"{label}没有返回有效 JSON（第 {error.lineno} 行第 {error.colno} 列，{error.msg}）。") from error


def child_environment(scratch):
    env = os.environ.copy()
    env.update(TEMP=str(scratch), TMP=str(scratch), TMPDIR=str(scratch))
    return env


def call_program(command, input_text, scratch, env, timeout=TIMEOUT):
    options = {"creationflags": subprocess.CREATE_NO_WINDOW} if os.name == "nt" else {}
    try:
        return subprocess.run(command, input=input_text.encode(), capture_output=True,
                              timeout=timeout, cwd=scratch, env=env, **options)
    except subprocess.TimeoutExpired as error:
        raise ValueError("Agent 命令超过等待时限。") from error
    except OSError as error:
        raise ValueError(f"无法启动 Agent 命令（系统错误 {error.errno}）。") from error


def codex_environment(scratch):
    env = child_environment(scratch)
    # Use Codex's own documented state location only for this separate worker.
    env["CODEX_HOME"] = str(CODEX_RUNTIME)
    env["CODEX_SQLITE_HOME"] = str(CODEX_RUNTIME)
    for name in ("CODEX_APP_TOOLS_PIPE_PATH", "CODEX_THREAD_ID", "CODEX_SESSION_ID", "CODEX_TOOL_CALL_ID"):
        env.pop(name, None)
    return env


def codex_args(exe, scratch, schema, output):
    args = [
        exe, "exec", "--ephemeral", "--ignore-rules", "--ignore-user-config", "--skip-git-repo-check",
        "--sandbox", "read-only", "--cd", str(scratch), "--output-schema", str(schema),
        "--output-last-message", str(output), "--color", "never", "--json",
        "-c", 'approval_policy="never"', "-c", "features.shell_tool=false",
    ]
    if os.getenv("METRIC_AUDIT_CODEX_REMOTE"):
        args.extend(("--remote", os.environ["METRIC_AUDIT_CODEX_REMOTE"]))
        if os.getenv("METRIC_AUDIT_CODEX_REMOTE_TOKEN"):
            args.extend(("--remote-auth-token-env", "METRIC_AUDIT_CODEX_REMOTE_TOKEN"))
    if os.getenv("METRIC_AUDIT_CODEX_MODEL"):
        args.extend(("--model", os.environ["METRIC_AUDIT_CODEX_MODEL"]))
    return [*args, "-"]


def codex_error(process):
    diagnostic = (process.stdout[-32000:] + process.stderr[-16000:]).decode("utf-8", errors="replace").lower()
    if any(word in diagnostic for word in ("401", "unauthorized", "missing bearer", "not logged", "login required")):
        return "Codex 工作进程需要登录。请在目录内运行「登录稽核 Codex.cmd」，完成后重新提交。"
    if any(word in diagnostic for word in ("stream disconnected", "failed to connect", "connection refused",
                                          "network is unreachable", "error sending request", "10013", "10060")):
        return "已启动本机 Codex，但模型服务连接失败。请检查登录、网络或配置的 Codex 服务后重试。"
    if "unknown feature" in diagnostic:
        return "当前 Codex 版本不支持所需执行选项，请更新 Codex CLI。"
    if any(word in diagnostic for word in ("access is denied", "拒绝访问", "read-only file system")):
        return "Codex 启动或运行时遇到本机访问权限错误。"
    return f"Codex 没有完成复核（退出码 {process.returncode}）。请确认工作进程已登录且模型可用。"


def call_codex(exe, instruction, task, scratch):
    CODEX_RUNTIME.mkdir(parents=True, exist_ok=True)
    env = codex_environment(scratch)
    if not any(env.get(key) for key in ("METRIC_AUDIT_CODEX_REMOTE", "CODEX_API_KEY", "OPENAI_API_KEY")):
        login = call_program([exe, "login", "status"], "", scratch, env, timeout=12)
        if login.returncode:
            raise ValueError("稽核 Codex 尚未登录。请运行「登录稽核 Codex.cmd」完成一次登录，再点击后台分析。")
    schema = scratch / "reply-schema.json"
    output = scratch / "reply.json"
    schema.write_text(encode(RESPONSE_SCHEMA), encoding="utf-8")
    prompt = instruction + "\n此任务所需证据已包含在下列 JSON 中。直接返回归纳，不调用工具或读取文件。\n" + encode(task)
    run = call_program(codex_args(exe, scratch, schema, output), prompt, scratch, env)
    if run.returncode or not output.is_file():
        raise ValueError(codex_error(run))
    return json.loads(output.read_text(encoding="utf-8"))


def workbuddy_environment(scratch, launcher=None):
    runtime = RUNTIME / ("workbuddy-native" if launcher and len(launcher) == 1 else "workbuddy")
    runtime.mkdir(parents=True, exist_ok=True)
    env = child_environment(scratch)
    env.update(CODEBUDDY_CONFIG_DIR=str(runtime), CODEBUDDY_CODE_DEBUG_LOGS_DIR=str(runtime / "logs"),
               DISABLE_AUTOUPDATER="1", CODEBUDDY_CODE_DISABLE_BACKGROUND_TASKS="1")
    return env


def workbuddy_json_text(text):
    decoder = json.JSONDecoder()
    matches = []
    for candidate in re.finditer(r"(?m)^[ \t]*(?=\{)", text):
        try:
            value, _ = decoder.raw_decode(text, candidate.end())
        except json.JSONDecodeError:
            continue
        if isinstance(value, dict) and {"run_id", "task_id", "items"}.issubset(value):
            matches.append(value)
    if len(matches) != 1:
        raise InvalidReply("WorkBuddy 的文字结果缺少唯一、可校验的复核 JSON。")
    return matches[0]


def call_workbuddy(launcher, instruction, task, scratch):
    command = [
        *launcher, "-p", "--output-format", "json", "--json-schema", encode(RESPONSE_SCHEMA),
        "--no-session-persistence",
        "--tools", "StructuredOutput", "--strict-mcp-config", "--permission-mode", "dontAsk",
    ]
    prompt = instruction + "\n若 StructuredOutput 可用，请用它返回；否则直接返回一个 JSON 对象。\n" + encode(task)
    run = call_program(command, prompt, scratch, workbuddy_environment(scratch, launcher))
    if run.returncode or not run.stdout.strip():
        text = (run.stdout[-12000:] + run.stderr[-10000:]).decode("utf-8", errors="replace").lower()
        if any(phrase in text for phrase in ("login", "unauthorized", "authentication required", "登录", "未授权", "401")):
            raise ValueError("WorkBuddy 工作进程需要登录。请在项目目录运行 python -B agent_adapters.py --workbuddy，输入 /login 后重试。")
        if any(phrase in text for phrase in ("enotfound", "eai_again", "enetwork", "network error", "fetch failed")):
            raise ValueError("WorkBuddy 无法连接腾讯服务。请检查其网络和登录状态。")
        raise ValueError(f"WorkBuddy Code CLI 未返回复核结果（退出码 {run.returncode}）。请检查登录和模型配置。")
    result = json.loads(run.stdout)
    if isinstance(result, list):
        result = next((event for event in reversed(result)
                       if isinstance(event, dict) and event.get("type") == "result"), None)
    if not isinstance(result, dict):
        raise ValueError("WorkBuddy 的输出缺少最终结果事件。")
    if result.get("is_error"):
        raise ValueError("WorkBuddy Code CLI 返回了任务错误。请检查登录和模型配置。")
    if {"run_id", "task_id", "items"}.issubset(result):
        return result
    structured = result.get("structured_output")
    if isinstance(structured, dict):
        return structured
    text = result.get("result")
    if not isinstance(text, str) or not text.strip():
        raise ValueError("WorkBuddy 的最终结果没有结构化内容。")
    return workbuddy_json_text(text)


def run_adapter(key, settings, instruction, task):
    envelope = {"instruction": instruction, "task": task}
    try:
        if key == "bridge":
            return call_http(settings, envelope)
        if key in {"openai", "cloud"}:
            if key == "cloud":
                endpoint, model, api_key = settings
            else:
                url, model = settings
                endpoint, api_key = url + "/chat/completions", None
            body = {
                "model": model, "stream": False, "response_format": {"type": "json_object"},
                "messages": [{"role": "system", "content": instruction}, {"role": "user", "content": encode(task)}],
            }
            if key == "cloud" and urlsplit(endpoint).hostname == "api.deepseek.com":
                body.update(thinking={"type": "disabled"}, max_tokens=8192)
                body["messages"][0]["content"] += '\n仅返回一个合法的 json 对象，遵守上面的字段要求。'
            reply = call_http(endpoint, body, api_key)
            choice = reply["choices"][0]
            if not isinstance(choice, dict):
                raise ValueError("服务商没有返回有效的 Chat Completions 结果。")
            if choice.get("finish_reason") == "length":
                raise InvalidReply("模型输出达到长度限制，JSON 未完整返回。请缩短分析要求。")
            content = choice["message"]["content"]
            if not isinstance(content, str) or not content.strip():
                raise InvalidReply("模型未返回有效内容，请检查该模型的 JSON 输出支持。")
            return json.loads(content)
        RUNTIME.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(prefix="review-", dir=RUNTIME) as directory:
            scratch = Path(directory)
            if key == "codex":
                return call_codex(settings, instruction, task, scratch)
            if key == "workbuddy":
                return call_workbuddy(settings, instruction, task, scratch)
            run = call_program(settings, encode(envelope), scratch, child_environment(scratch))
            if run.returncode:
                raise ValueError(f"Agent 适配命令返回退出码 {run.returncode}。")
            return json.loads(run.stdout)
    except json.JSONDecodeError as error:
        raise InvalidReply(f"Agent 返回的 JSON 解析失败（第 {error.lineno} 行第 {error.colno} 列，{error.msg}）。") from error
    except (UnicodeError, KeyError, IndexError, TypeError) as error:
        raise ValueError("Agent 没有返回符合约定的 JSON。") from error
    except OSError as error:
        raise ValueError(f"无法读取或写入 Agent 任务文件（系统错误 {error.errno}）。") from error


def login_codex():
    codex = adapters().get("codex")
    if not codex:
        print("没有找到 Codex CLI。")
        return 1
    CODEX_RUNTIME.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix="login-", dir=RUNTIME) as directory:
        scratch = Path(directory)
        command = [codex[1], "login", "status"] if "--status" in sys.argv[1:] else [codex[1], "login", "--device-auth"]
        return subprocess.call(command, cwd=scratch, env=codex_environment(scratch))


def login_workbuddy():
    launcher = workbuddy_command()
    if not launcher:
        print("没有找到可调用的 WorkBuddy Code CLI。")
        return 1
    print("按终端提示登录。若已经看到命令提示符，请输入 /login。登录后可输入 /status 检查。",
          flush=True)
    RUNTIME.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix="workbuddy-login-", dir=RUNTIME) as directory:
        scratch = Path(directory)
        return subprocess.call(launcher, cwd=scratch, env=workbuddy_environment(scratch, launcher))


if __name__ == "__main__":
    raise SystemExit(login_workbuddy() if "--workbuddy" in sys.argv[1:] else login_codex())
