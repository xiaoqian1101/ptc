#!/usr/bin/env python3
from __future__ import annotations

import argparse
import importlib.util
import json
import os
import re
import sys
import threading
import time
import traceback
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from types import ModuleType
from typing import Any
from urllib.parse import urlencode

try:
    import requests
except ImportError as exc:  # pragma: no cover - startup guard
    raise SystemExit("缺少依赖 requests，请先执行: pip install -r requirements-feishu-bot.txt") from exc


DEFAULT_CODEX_DIR = Path(os.environ.get("CODEX_REPORT_HOME", Path(__file__).resolve().parents[1])).resolve()
DEFAULT_ENGINE_PATH = DEFAULT_CODEX_DIR / "test-output-result.py"
DEFAULT_HOST = "0.0.0.0"
DEFAULT_PORT = 8787
FEISHU_API_BASE = "https://open.feishu.cn/open-apis"
BOT_NAME = "百事通机器人"
EVENT_LOG_PATH = DEFAULT_CODEX_DIR / "feishu-report-bot-events.log"
FEISHU_UPLOAD_DIR = DEFAULT_CODEX_DIR / "web_uploads" / "feishu"
PTC_ID_RE = re.compile(r"PTC(?:-TA)?-\d{8}(?:-\d{3})?-TP\d{3}", re.IGNORECASE)
IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}
SOURCE_REPORT_SUFFIXES = {".xlsx", ".xlsm", ".xltx", ".xltm", ".xls", ".csv"}

SEEN_EVENTS: dict[str, float] = {}
SEEN_LOCK = threading.Lock()
CHAT_STATES: dict[str, dict[str, Any]] = {}
CHAT_STATES_LOCK = threading.Lock()


def event_log(message: str) -> None:
    stamp = time.strftime("%Y-%m-%d %H:%M:%S")
    try:
        EVENT_LOG_PATH.parent.mkdir(parents=True, exist_ok=True)
        with EVENT_LOG_PATH.open("a", encoding="utf-8") as file_obj:
            file_obj.write(f"[{stamp}] {message}\n")
    except OSError:
        pass


def env(name: str, default: str = "") -> str:
    value = os.environ.get(name, "").strip()
    return value or default


def load_dotenv(path: Path) -> None:
    if not path.exists():
        return
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        os.environ.setdefault(key, value)


def load_engine(engine_path: Path) -> ModuleType:
    if not engine_path.exists():
        raise RuntimeError(f"找不到报告引擎: {engine_path}")
    spec = importlib.util.spec_from_file_location("test_output_result_runtime", engine_path)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"无法加载报告引擎: {engine_path}")
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


def json_response(handler: BaseHTTPRequestHandler, payload: dict[str, Any], status: int = 200) -> None:
    data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    handler.send_response(status)
    handler.send_header("Content-Type", "application/json; charset=utf-8")
    handler.send_header("Content-Length", str(len(data)))
    handler.end_headers()
    handler.wfile.write(data)


def text_response(handler: BaseHTTPRequestHandler, text: str, status: int = 200) -> None:
    data = text.encode("utf-8")
    handler.send_response(status)
    handler.send_header("Content-Type", "text/plain; charset=utf-8")
    handler.send_header("Content-Length", str(len(data)))
    handler.end_headers()
    handler.wfile.write(data)


def clean_seen_events() -> None:
    now = time.time()
    with SEEN_LOCK:
        expired = [event_id for event_id, ts in SEEN_EVENTS.items() if now - ts > 3600]
        for event_id in expired:
            SEEN_EVENTS.pop(event_id, None)


def remember_event(event_id: str) -> bool:
    if not event_id:
        return True
    clean_seen_events()
    with SEEN_LOCK:
        if event_id in SEEN_EVENTS:
            return False
        SEEN_EVENTS[event_id] = time.time()
        return True


class FeishuClient:
    def __init__(self, app_id: str, app_secret: str) -> None:
        if not app_id or not app_secret:
            raise RuntimeError("请先配置 FEISHU_APP_ID 和 FEISHU_APP_SECRET")
        self.app_id = app_id
        self.app_secret = app_secret
        self._tenant_token = ""
        self._tenant_token_expire_at = 0.0

    def tenant_access_token(self) -> str:
        if self._tenant_token and time.time() < self._tenant_token_expire_at - 120:
            return self._tenant_token
        response = requests.post(
            f"{FEISHU_API_BASE}/auth/v3/tenant_access_token/internal",
            json={"app_id": self.app_id, "app_secret": self.app_secret},
            timeout=20,
        )
        payload = response.json()
        if response.status_code >= 400 or payload.get("code") != 0:
            raise RuntimeError(f"获取 tenant_access_token 失败: {payload}")
        self._tenant_token = payload["tenant_access_token"]
        self._tenant_token_expire_at = time.time() + int(payload.get("expire", 7200))
        return self._tenant_token

    def headers(self) -> dict[str, str]:
        return {"Authorization": f"Bearer {self.tenant_access_token()}"}

    def send_text(self, chat_id: str, text: str) -> dict[str, Any]:
        query = urlencode({"receive_id_type": "chat_id"})
        response = requests.post(
            f"{FEISHU_API_BASE}/im/v1/messages?{query}",
            headers={**self.headers(), "Content-Type": "application/json; charset=utf-8"},
            json={
                "receive_id": chat_id,
                "msg_type": "text",
                "content": json.dumps({"text": text}, ensure_ascii=False),
            },
            timeout=20,
        )
        payload = response.json()
        if response.status_code >= 400 or payload.get("code") != 0:
            raise RuntimeError(f"发送飞书文本失败: {payload}")
        return payload

    def upload_file(self, path: Path) -> str:
        with path.open("rb") as file_obj:
            response = requests.post(
                f"{FEISHU_API_BASE}/im/v1/files",
                headers=self.headers(),
                data={"file_type": "stream", "file_name": path.name},
                files={"file": (path.name, file_obj, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
                timeout=120,
            )
        payload = response.json()
        if response.status_code >= 400 or payload.get("code") != 0:
            raise RuntimeError(f"上传飞书文件失败: {payload}")
        return payload["data"]["file_key"]

    def send_file(self, chat_id: str, file_key: str) -> dict[str, Any]:
        query = urlencode({"receive_id_type": "chat_id"})
        response = requests.post(
            f"{FEISHU_API_BASE}/im/v1/messages?{query}",
            headers={**self.headers(), "Content-Type": "application/json; charset=utf-8"},
            json={
                "receive_id": chat_id,
                "msg_type": "file",
                "content": json.dumps({"file_key": file_key}, ensure_ascii=False),
            },
            timeout=20,
        )
        payload = response.json()
        if response.status_code >= 400 or payload.get("code") != 0:
            raise RuntimeError(f"发送飞书文件失败: {payload}")
        return payload

    def download_message_resource(
        self,
        message_id: str,
        file_key: str,
        resource_type: str,
        file_name: str,
    ) -> Path:
        safe_name = sanitize_filename(file_name or f"{resource_type}-{file_key}")
        suffix = Path(safe_name).suffix
        if not suffix and resource_type == "image":
            safe_name += ".png"
        stamp = time.strftime("%Y%m%d-%H%M%S")
        FEISHU_UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
        target = FEISHU_UPLOAD_DIR / f"{stamp}-{safe_name}"
        query = urlencode({"type": resource_type})
        response = requests.get(
            f"{FEISHU_API_BASE}/im/v1/messages/{message_id}/resources/{file_key}?{query}",
            headers=self.headers(),
            timeout=120,
        )
        if response.status_code >= 400:
            raise RuntimeError(f"下载飞书附件失败: HTTP {response.status_code} {response.text[:300]}")
        target.write_bytes(response.content)
        return target


def sanitize_filename(name: str) -> str:
    cleaned = "".join(ch if ch.isalnum() or ch in {"-", "_", ".", " "} else "_" for ch in name.strip())
    return cleaned.strip() or "feishu-upload.bin"


class ReportBot:
    def __init__(self, engine_path: Path, feishu: FeishuClient, ptc_token: str = "") -> None:
        self.engine = load_engine(engine_path)
        self.feishu = feishu
        self.ptc_token = ptc_token

    def extract_instruction(self, text: str) -> str:
        cleaned = " ".join(text.replace("\n", " ").split())
        ptc_ids = PTC_ID_RE.findall(cleaned)
        if ptc_ids:
            unique_ids = list(dict.fromkeys(ptc_id.upper() for ptc_id in ptc_ids))
            return "输出 " + "、".join(unique_ids) + " 的测试报告"
        for prefix in ("/报告", "报告", "生成报告", "输出报告"):
            if cleaned.startswith(prefix):
                cleaned = cleaned[len(prefix):].strip(" ：:")
                break
        if not cleaned:
            return ""
        if "PTC-" in cleaned.upper() and not any(word in cleaned for word in ("输出", "生成", "报告")):
            return f"输出 {cleaned} 的测试报告"
        return cleaned

    def normalize_empty_answer(self, text: str) -> str:
        value = text.strip()
        if value.lower() in {"", "无", "没有", "默认", "跳过", "不填", "none", "no", "n"}:
            return ""
        return value

    def state_summary(self, state: dict[str, str]) -> str:
        return (
            f"PTC/指令：{state.get('instruction', '')}\n"
            f"真实机型：{state.get('actual_model') or '默认使用 PTC 机型'}\n"
            f"审核人：{state.get('reviewer') or '默认'}\n"
            f"版本图片：{state.get('version_image') or '无'}\n"
            f"源报告/用例结果：{state.get('source_report') or '无'}"
        )

    def start_report_flow(self, chat_id: str, instruction: str) -> None:
        with CHAT_STATES_LOCK:
            CHAT_STATES[chat_id] = {
                "step": "actual_model",
                "instruction": instruction,
                "actual_model": "",
                "reviewer": "",
                "version_image": "",
                "source_report": "",
            }
        self.feishu.send_text(
            chat_id,
            f"{BOT_NAME} 收到：{instruction}\n\n"
            "生成前先确认几个会影响报告准确性的参数。\n"
            "1/4 请回复真实机型名。\n"
            "如果使用 PTC 中的机型，回复：默认\n"
            "随时可回复：取消",
        )

    def attachment_label(self, message: dict[str, str]) -> str:
        return message.get("file_name") or message.get("file_key") or "附件"

    def save_attachment_for_step(self, message: dict[str, str]) -> Path:
        message_id = message.get("message_id", "")
        file_key = message.get("file_key", "")
        resource_type = message.get("resource_type", "")
        file_name = message.get("file_name", "")
        if not message_id or not file_key or not resource_type:
            raise RuntimeError("飞书附件信息不完整，无法下载")
        return self.feishu.download_message_resource(
            message_id=message_id,
            file_key=file_key,
            resource_type=resource_type,
            file_name=file_name,
        )

    def handle_report_flow(self, chat_id: str, text: str, message: dict[str, str] | None = None) -> bool:
        message = message or {}
        cleaned = text.strip()
        if cleaned in {"取消", "退出", "重置"}:
            with CHAT_STATES_LOCK:
                existed = CHAT_STATES.pop(chat_id, None)
            self.feishu.send_text(chat_id, "已取消当前报告生成流程。" if existed else "当前没有进行中的报告生成流程。")
            return True

        with CHAT_STATES_LOCK:
            state = CHAT_STATES.get(chat_id)
        if not state:
            return False

        step = state.get("step", "")
        if cleaned == "状态":
            self.feishu.send_text(chat_id, "当前待确认信息：\n" + self.state_summary(state))
            return True

        if step == "actual_model":
            state["actual_model"] = self.normalize_empty_answer(cleaned)
            state["step"] = "reviewer"
            with CHAT_STATES_LOCK:
                CHAT_STATES[chat_id] = state
            self.feishu.send_text(chat_id, "2/4 请回复审核人姓名。\n如果使用脚本默认审核人，回复：默认")
            return True

        if step == "reviewer":
            state["reviewer"] = self.normalize_empty_answer(cleaned)
            state["step"] = "version_image"
            with CHAT_STATES_LOCK:
                CHAT_STATES[chat_id] = state
            self.feishu.send_text(
                chat_id,
                "3/4 是否有版本图片？\n"
                "无版本图片回复：无\n"
                "如果有，可以直接发送图片附件，或回复这台电脑上的图片完整路径。",
            )
            return True

        if step == "version_image":
            if message.get("resource_type") == "image":
                try:
                    path = self.save_attachment_for_step(message)
                except Exception as exc:
                    self.feishu.send_text(chat_id, f"版本图片下载失败：{exc}\n请重新发送图片，或回复：无")
                    return True
                state["version_image"] = str(path)
                state["step"] = "source_report"
                with CHAT_STATES_LOCK:
                    CHAT_STATES[chat_id] = state
                self.feishu.send_text(chat_id, f"已收到版本图片：{path.name}\n\n" + self.source_report_prompt())
                return True

            value = self.normalize_empty_answer(cleaned)
            if not value and not cleaned:
                self.feishu.send_text(chat_id, "请发送版本图片附件、回复图片完整路径，或回复：无")
                return True
            if value and not Path(value).exists():
                self.feishu.send_text(
                    chat_id,
                    "我没有在这台电脑上找到这个版本图片路径。\n"
                    "请回复图片完整路径，或回复：无",
                )
                return True
            state["version_image"] = value
            state["step"] = "source_report"
            with CHAT_STATES_LOCK:
                CHAT_STATES[chat_id] = state
            self.feishu.send_text(chat_id, self.source_report_prompt())
            return True

        if step == "source_report":
            if message.get("resource_type") == "file":
                file_name = self.attachment_label(message)
                suffix = Path(file_name).suffix.lower()
                if suffix and suffix not in SOURCE_REPORT_SUFFIXES:
                    self.feishu.send_text(chat_id, "源报告附件需要是 Excel/CSV 文件。请重新发送文件，或回复：无")
                    return True
                try:
                    path = self.save_attachment_for_step(message)
                except Exception as exc:
                    self.feishu.send_text(chat_id, f"源报告下载失败：{exc}\n请重新发送文件，或回复：无")
                    return True
                state["source_report"] = str(path)
                state["step"] = "confirm"
                with CHAT_STATES_LOCK:
                    CHAT_STATES[chat_id] = state
                self.feishu.send_text(
                    chat_id,
                    "请确认生成信息：\n"
                    + self.state_summary(state)
                    + "\n\n确认无误回复：确认\n需要放弃回复：取消",
                )
                return True

            value = self.normalize_empty_answer(cleaned)
            if not value and not cleaned:
                self.feishu.send_text(chat_id, "请发送源报告 Excel 附件、回复文件/目录完整路径，或回复：无")
                return True
            if value and not Path(value).exists():
                self.feishu.send_text(
                    chat_id,
                    "我没有在这台电脑上找到这个源报告/目录路径。\n"
                    "请回复完整路径，或回复：无",
                )
                return True
            state["source_report"] = value
            state["step"] = "confirm"
            with CHAT_STATES_LOCK:
                CHAT_STATES[chat_id] = state
            self.feishu.send_text(
                chat_id,
                "请确认生成信息：\n"
                + self.state_summary(state)
                + "\n\n确认无误回复：确认\n需要放弃回复：取消",
            )
            return True

        if step == "confirm":
            if cleaned != "确认":
                self.feishu.send_text(chat_id, "请回复“确认”开始生成，或回复“取消”放弃本次生成。")
                return True
            with CHAT_STATES_LOCK:
                state = CHAT_STATES.pop(chat_id, state)
            self.generate_report(chat_id, state)
            return True

        if step == "upload_confirm":
            if cleaned in {"确认上传", "确认", "上传"}:
                with CHAT_STATES_LOCK:
                    state = CHAT_STATES.pop(chat_id, state)
                self.do_upload_to_ptc(chat_id, state)
                return True
            if cleaned in {"取消", "不上传", "跳过"}:
                with CHAT_STATES_LOCK:
                    CHAT_STATES.pop(chat_id, None)
                self.feishu.send_text(chat_id, "已跳过上传，报告不会上传至 PTC。")
                return True
            self.feishu.send_text(chat_id, "请回复“确认上传”将报告上传至 PTC，或回复“取消”跳过上传。")
            return True

        return False

    def source_report_prompt(self) -> str:
        return (
            "4/4 是否有源报告/用例结果？\n"
            "没有回复：无\n"
            "如果是兼容性源报告、EVT/DVT/MP 用例结果报告，可以直接发送 Excel 附件，"
            "或回复这台电脑上的文件/目录完整路径。\n"
            "试产、PID、压力测试通常可回复：无"
        )

    def do_upload_to_ptc(self, chat_id: str, state: dict[str, Any]) -> None:
        upload_pending = state.get("upload_pending") or []
        token = state.get("token", "")
        if not upload_pending:
            self.feishu.send_text(chat_id, "没有可上传的报告。")
            return
        for item in upload_pending:
            plan_id = item["plan_id"]
            testplan_id = item["testplan_id"]
            report_path = Path(item["report_path"])
            reviewer_name = item["reviewer_name"]
            try:
                audit_account = self.engine.resolve_audit_account(reviewer_name)
                self.engine.upload_report_to_ptc(
                    token=token,
                    testplan_id=testplan_id,
                    report_path=report_path,
                    inner_audit_name=reviewer_name,
                    inner_audit_account=audit_account,
                )
                event_log(f"报告已上传PTC plan_id={plan_id} testplan_id={testplan_id}")
                self.feishu.send_text(chat_id, f"✅ {plan_id} 已成功上传至 PTC（审核人：{reviewer_name}）")
            except Exception as upload_exc:
                event_log(f"PTC上传失败 plan_id={plan_id} error={upload_exc}")
                self.feishu.send_text(chat_id, f"⚠️ {plan_id} 上传 PTC 失败：{upload_exc}")

    def generate_report(self, chat_id: str, state: dict[str, Any]) -> None:
        instruction = state["instruction"]

        try:
            self.feishu.send_text(chat_id, f"{BOT_NAME} 收到：{instruction}\n正在生成报告，完成后会把 Excel 发回来。")
            token = self.engine.resolve_token(self.ptc_token or None)
            tasks = self.engine.build_tasks_from_instruction(instruction=instruction, token=token)
            event_log(f"PTC 任务解析完成 count={len(tasks)} instruction={instruction!r}")
            report_paths: list[Path] = []
            upload_pending: list[dict[str, Any]] = []
            for task in tasks:
                self.engine.apply_runtime_overrides(
                    task,
                    actual_model=state.get("actual_model", ""),
                    version_image=state.get("version_image", ""),
                    reviewer=state.get("reviewer", ""),
                    source_report=state.get("source_report", ""),
                )
                report_path = Path(self.engine.run_generate(task))
                report_paths.append(report_path)
                event_log(f"报告生成完成 plan_id={task.plan_id} path={report_path}")
                file_key = self.feishu.upload_file(report_path)
                self.feishu.send_file(chat_id, file_key)
                event_log(f"报告已回发 plan_id={task.plan_id} file_key={file_key}")
                if task.testplan_id:
                    reviewer_name = self.engine.report_reviewer(task)
                    upload_pending.append({
                        "plan_id": task.plan_id,
                        "testplan_id": task.testplan_id,
                        "report_path": str(report_path),
                        "reviewer_name": reviewer_name,
                    })

            names = "\n".join(f"- {path.name}" for path in report_paths)
            if upload_pending:
                upload_list = "\n".join(f"- {item['plan_id']}（审核人：{item['reviewer_name']}）" for item in upload_pending)
                with CHAT_STATES_LOCK:
                    CHAT_STATES[chat_id] = {
                        "step": "upload_confirm",
                        "upload_pending": upload_pending,
                        "token": token,
                    }
                self.feishu.send_text(
                    chat_id,
                    f"报告生成完成：\n{names}\n\n"
                    f"以下报告可上传至 PTC：\n{upload_list}\n\n"
                    "请检查报告无误后回复：确认上传\n"
                    "不需要上传回复：取消",
                )
            else:
                self.feishu.send_text(chat_id, f"报告生成完成：\n{names}")
        except Exception as exc:
            traceback.print_exc()
            event_log(f"报告生成失败 chat_id={chat_id} error={exc}")
            error_text = str(exc)
            if "Failed to resolve 'ptcapi.gz.cvte.cn'" in error_text or "nodename nor servname" in error_text:
                error_text += "\n\n请确认这台电脑已连接公司内网/VPN，且浏览器能打开 PTC。"
            self.feishu.send_text(chat_id, f"报告生成失败：{error_text}")

    def generate_and_send(self, chat_id: str, text: str, message: dict[str, str] | None = None) -> None:
        message = message or {"text": text}
        event_log(f"收到消息 chat_id={chat_id} text={text!r}")
        if self.handle_report_flow(chat_id, text, message):
            return

        instruction = self.extract_instruction(text)
        event_log(f"解析新指令 chat_id={chat_id} instruction={instruction!r}")
        if not instruction:
            self.feishu.send_text(
                chat_id,
                "请发送 PTC 编号或指令，例如：PTC-20260514-TP010\n"
                "我会先确认机型、审核人、版本图片和源报告，再生成报告。",
            )
            return
        self.start_report_flow(chat_id, instruction)


def parse_message_input(event: dict[str, Any]) -> dict[str, str]:
    message = event.get("message") or {}
    content = message.get("content") or ""
    message_type = str(message.get("message_type") or "")
    parsed: dict[str, str] = {
        "message_id": str(message.get("message_id") or ""),
        "message_type": message_type,
        "text": "",
        "file_key": "",
        "file_name": "",
        "resource_type": "",
    }
    try:
        content_obj = json.loads(content)
    except json.JSONDecodeError:
        parsed["text"] = str(content).strip()
        return parsed
    text = str(content_obj.get("text") or content_obj.get("title") or "").strip()
    # 群聊 @ 机器人时，飞书会把 @ 信息混在文本里；简单去掉常见标签残留。
    parsed["text"] = text.replace("@_user_1", "").strip()
    if content_obj.get("image_key"):
        parsed["file_key"] = str(content_obj.get("image_key") or "")
        parsed["file_name"] = str(content_obj.get("file_name") or content_obj.get("name") or f"{parsed['file_key']}.png")
        parsed["resource_type"] = "image"
    elif content_obj.get("file_key"):
        parsed["file_key"] = str(content_obj.get("file_key") or "")
        parsed["file_name"] = str(content_obj.get("file_name") or content_obj.get("name") or parsed["file_key"])
        parsed["resource_type"] = "file"
    return parsed


def parse_message_text(event: dict[str, Any]) -> str:
    return parse_message_input(event)["text"]


def build_handler(bot: ReportBot, verification_token: str):
    class FeishuEventHandler(BaseHTTPRequestHandler):
        server_version = "FeishuReportBot/1.0"

        def log_message(self, fmt: str, *args: Any) -> None:
            print(f"[{self.log_date_time_string()}] {fmt % args}")

        def do_GET(self) -> None:
            if self.path == "/health":
                text_response(self, "ok")
                return
            text_response(self, "Feishu report bot is running.")

        def do_POST(self) -> None:
            length = int(self.headers.get("Content-Length", "0"))
            raw = self.rfile.read(length)
            try:
                payload = json.loads(raw.decode("utf-8"))
            except json.JSONDecodeError:
                json_response(self, {"error": "invalid json"}, HTTPStatus.BAD_REQUEST)
                return

            if payload.get("type") == "url_verification":
                event_log("收到飞书 URL verification 请求")
                if verification_token and payload.get("token") != verification_token:
                    json_response(self, {"error": "invalid verification token"}, HTTPStatus.FORBIDDEN)
                    return
                json_response(self, {"challenge": payload.get("challenge")})
                return

            header = payload.get("header") or {}
            if verification_token and header.get("token") not in {"", None, verification_token}:
                json_response(self, {"error": "invalid event token"}, HTTPStatus.FORBIDDEN)
                return

            event_type = header.get("event_type")
            event_id = header.get("event_id", "")
            event = payload.get("event") or {}
            if event_type != "im.message.receive_v1":
                event_log(f"忽略事件 event_type={event_type}")
                json_response(self, {"success": True, "ignored": event_type})
                return
            if not remember_event(event_id):
                event_log(f"忽略重复事件 event_id={event_id}")
                json_response(self, {"success": True, "duplicate": event_id})
                return

            message = event.get("message") or {}
            chat_id = message.get("chat_id")
            message_input = parse_message_input(event)
            text = message_input["text"]
            event_log(
                "收到飞书事件 "
                f"event_id={event_id} chat_id={chat_id} "
                f"message_type={message_input.get('message_type')} "
                f"resource_type={message_input.get('resource_type')} "
                f"file_name={message_input.get('file_name')!r} "
                f"text={text!r}"
            )
            if not chat_id:
                json_response(self, {"success": False, "error": "missing chat_id"}, HTTPStatus.BAD_REQUEST)
                return

            threading.Thread(target=bot.generate_and_send, args=(chat_id, text, message_input), daemon=True).start()
            json_response(self, {"success": True})

    return FeishuEventHandler


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="百事通机器人：飞书 PTC 测试报告生成回调服务")
    parser.add_argument("--host", default=env("FEISHU_BOT_HOST", DEFAULT_HOST))
    parser.add_argument("--port", default=int(env("FEISHU_BOT_PORT", str(DEFAULT_PORT))), type=int)
    parser.add_argument("--env-file", default=str(DEFAULT_CODEX_DIR / ".env.feishu-bot"))
    parser.add_argument("--engine-path", default=env("REPORT_ENGINE_PATH", str(DEFAULT_ENGINE_PATH)))
    return parser


def main() -> int:
    args = build_parser().parse_args()
    load_dotenv(Path(args.env_file))

    feishu = FeishuClient(app_id=env("FEISHU_APP_ID"), app_secret=env("FEISHU_APP_SECRET"))
    bot = ReportBot(
        engine_path=Path(env("REPORT_ENGINE_PATH", args.engine_path)),
        feishu=feishu,
        ptc_token=env("PTC_TOKEN"),
    )
    handler = build_handler(bot, verification_token=env("FEISHU_VERIFICATION_TOKEN"))
    server = ThreadingHTTPServer((args.host, args.port), handler)
    print(f"{BOT_NAME} 回调服务已启动: http://{args.host}:{args.port}")
    print("健康检查: /health；飞书事件订阅回调路径直接填根路径 /")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n服务已停止")
    finally:
        server.server_close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
