#!/usr/bin/env python3
from __future__ import annotations

import argparse
import base64
import importlib.util
import json
import mimetypes
import os
import socket
import subprocess
import sys
import traceback
from datetime import datetime
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from types import ModuleType
from typing import Any
from urllib.parse import quote, unquote


BASE_DIR = Path(os.environ.get("CODEX_REPORT_HOME", Path(__file__).resolve().parent)).resolve()
WEB_DIR = BASE_DIR / "web-app"
OUTPUT_DIR = BASE_DIR / "testoutput"
JSON_DIR = BASE_DIR / "ptc-json-output"
UPLOAD_DIR = BASE_DIR / "web_uploads"
ENGINE_PATH = BASE_DIR / "test-output-result.py"
DEFAULT_HOST = "0.0.0.0"
DEFAULT_PORT = 8765
AUDIT_ACCOUNT_MAP = {
    "覃敏": "qinmin",
}


def load_engine() -> ModuleType:
    spec = importlib.util.spec_from_file_location("test_output_result_runtime", ENGINE_PATH)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"无法加载报告引擎: {ENGINE_PATH}")
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


ENGINE = load_engine()


def ensure_runtime_dirs() -> None:
    JSON_DIR.mkdir(parents=True, exist_ok=True)
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


def local_lan_ip() -> str:
    sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        sock.connect(("8.8.8.8", 80))
        return sock.getsockname()[0]
    except OSError:
        return "127.0.0.1"
    finally:
        sock.close()


def sanitize_filename(name: str) -> str:
    cleaned = "".join(ch if ch.isalnum() or ch in {"-", "_", "."} else "_" for ch in name.strip())
    return cleaned or "upload.bin"


def decode_uploaded_file(file_name: str, content_base64: str) -> Path:
    ensure_runtime_dirs()
    payload = content_base64.strip()
    if "," in payload and "base64" in payload.split(",", 1)[0]:
        payload = payload.split(",", 1)[1]
    data = base64.b64decode(payload)
    safe_name = sanitize_filename(file_name)
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    target = UPLOAD_DIR / f"{stamp}-{safe_name}"
    target.write_bytes(data)
    return target


def decode_uploaded_image(file_name: str, content_base64: str) -> Path:
    return decode_uploaded_file(file_name, content_base64)


def normalize_bool(value: Any) -> bool:
    if isinstance(value, bool):
        return value
    text = str(value or "").strip().lower()
    return text in {"1", "true", "yes", "y", "on"}


def build_instruction(payload: dict[str, Any]) -> str:
    instruction = str(payload.get("instruction") or "").strip()
    ptc_id = str(payload.get("ptc_id") or "").strip()
    if instruction:
        return instruction
    if ptc_id:
        return f"输出 {ptc_id} 的测试报告"
    raise ValueError("请填写 PTC 编号或中文指令")


def apply_web_overrides(
    task: Any,
    payload: dict[str, Any],
    uploaded_image: Path | None,
    uploaded_source_report: Path | None,
) -> Any:
    return ENGINE.apply_runtime_overrides(
        task,
        actual_model=str(payload.get("actual_model") or "").strip(),
        version_image=str(uploaded_image or ""),
        reviewer=str(payload.get("reviewer") or "").strip(),
        source_report=str(uploaded_source_report or payload.get("source_report_path") or "").strip(),
    )


def download_entry(path: Path, kind: str) -> dict[str, str]:
    return {
        "name": path.name,
        "path": str(path),
        "url": f"/files/{kind}/{path.name}",
        "open_url": f"/api/open?kind={quote(kind)}&name={quote(path.name)}" if kind == "report" else "",
    }


def resolve_storage_path(kind: str, raw_name: str) -> Path:
    file_name = Path(unquote(raw_name)).name
    root = OUTPUT_DIR if kind == "report" else JSON_DIR if kind == "json" else None
    if root is None:
        raise ValueError("文件类型无效")
    path = root / file_name
    if not path.exists() or not path.is_file():
        raise FileNotFoundError("文件不存在")
    return path


def open_local_file(path: Path) -> None:
    subprocess.run(["open", str(path)], check=True)


def resolve_audit_account(reviewer: str, payload: dict[str, Any]) -> str:
    explicit = str(payload.get("audit_account") or "").strip()
    if explicit:
        return explicit
    mapped = AUDIT_ACCOUNT_MAP.get(reviewer)
    if mapped:
        return mapped
    raise ValueError("勾选上传至 PTC 时，必须填写审核人工号，或在内置映射中存在该审核人")


def handle_generate(payload: dict[str, Any]) -> dict[str, Any]:
    ensure_runtime_dirs()
    token = ENGINE.resolve_token(str(payload.get("token") or "").strip() or None)
    instruction = build_instruction(payload)
    tasks = ENGINE.build_tasks_from_instruction(instruction=instruction, token=token)

    uploaded_image = None
    image_name = str(payload.get("version_image_name") or "").strip()
    image_base64 = str(payload.get("version_image_base64") or "").strip()
    if image_name and image_base64:
        uploaded_image = decode_uploaded_image(image_name, image_base64)

    uploaded_source_report = None
    source_name = str(payload.get("source_report_name") or "").strip()
    source_base64 = str(payload.get("source_report_base64") or "").strip()
    if source_name and source_base64:
        uploaded_source_report = decode_uploaded_file(source_name, source_base64)

    confirm_upload = normalize_bool(payload.get("confirm_upload"))
    generated_jsons: list[Path] = []
    generated_reports: list[Path] = []
    uploads: list[dict[str, Any]] = []
    applied_tasks: list[dict[str, str]] = []

    for task in tasks:
        apply_web_overrides(task, payload, uploaded_image, uploaded_source_report)
        applied_tasks.append(
            {
                "plan_id": task.plan_id,
                "test_post": str(task.test_post),
                "actual_model": str(task.actual_model or task.product_model),
                "version_image": str(task.version_image or ""),
                "source_report": str(task.source_report or ""),
                "reviewer": str(task.reporter),
            }
        )
        json_path = JSON_DIR / f"{task.plan_id}.json"
        ENGINE.write_task_json(task, json_path)
        generated_jsons.append(json_path)

        report_path = ENGINE.run_generate(task)
        generated_reports.append(report_path)

        if confirm_upload:
            plan_record = ENGINE.fetch_test_plan_record(token, task.plan_id)
            audit_account = resolve_audit_account(task.reporter, payload)
            upload_result = ENGINE.upload_report_to_ptc(
                token=token,
                testplan_id=int(plan_record["id"]),
                report_path=report_path,
                inner_audit_name=task.reporter,
                inner_audit_account=audit_account,
            )
            uploads.append(
                {
                    "plan_id": task.plan_id,
                    "report_path": str(report_path),
                    "response": upload_result,
                }
            )

    return {
        "success": True,
        "instruction": instruction,
        "ptc_ids": [task.plan_id for task in tasks],
        "document_link": str(payload.get("document_link") or "").strip(),
        "report_files": [download_entry(path, "report") for path in generated_reports],
        "json_files": [download_entry(path, "json") for path in generated_jsons],
        "uploaded_image": str(uploaded_image) if uploaded_image else "",
        "applied_tasks": applied_tasks,
        "uploads": uploads,
    }


def handle_auth_status(payload: dict[str, Any] | None = None) -> dict[str, Any]:
    status = ENGINE.get_ptc_auth_status(str((payload or {}).get("token") or "").strip() or None)
    return {"success": True, **status}


class ReportWebHandler(BaseHTTPRequestHandler):
    server_version = "CodexReportWeb/1.0"

    def do_GET(self) -> None:
        if self.path in {"/", "/index.html"}:
            self.serve_index()
            return
        if self.path == "/health":
            self.send_json(HTTPStatus.OK, {"ok": True, "time": datetime.now().isoformat()})
            return
        if self.path == "/api/auth/status":
            self.send_json(HTTPStatus.OK, handle_auth_status())
            return
        if self.path.startswith("/files/"):
            self.serve_file()
            return
        if self.path.startswith("/api/open"):
            self.open_file()
            return
        self.send_json(HTTPStatus.NOT_FOUND, {"success": False, "error": "未找到页面"})

    def do_POST(self) -> None:
        if self.path == "/api/open":
            try:
                length = int(self.headers.get("Content-Length", "0"))
                raw = self.rfile.read(length) if length else b"{}"
                payload = json.loads(raw.decode("utf-8") or "{}")
                path = resolve_storage_path(str(payload.get("kind") or "report"), str(payload.get("name") or ""))
                open_local_file(path)
                self.send_json(HTTPStatus.OK, {"success": True, "path": str(path)})
            except Exception as exc:  # noqa: BLE001
                self.send_json(
                    HTTPStatus.BAD_REQUEST,
                    {
                        "success": False,
                        "error": str(exc),
                        "traceback": traceback.format_exc(),
                    },
                )
            return

        if self.path == "/api/auth/status":
            try:
                length = int(self.headers.get("Content-Length", "0"))
                raw = self.rfile.read(length) if length else b"{}"
                payload = json.loads(raw.decode("utf-8") or "{}")
                self.send_json(HTTPStatus.OK, handle_auth_status(payload))
            except Exception as exc:  # noqa: BLE001
                self.send_json(
                    HTTPStatus.BAD_REQUEST,
                    {
                        "success": False,
                        "error": str(exc),
                        "traceback": traceback.format_exc(),
                    },
                )
            return

        if self.path != "/api/generate":
            self.send_json(HTTPStatus.NOT_FOUND, {"success": False, "error": "未找到接口"})
            return

        try:
            length = int(self.headers.get("Content-Length", "0"))
            raw = self.rfile.read(length)
            payload = json.loads(raw.decode("utf-8"))
            result = handle_generate(payload)
            self.send_json(HTTPStatus.OK, result)
        except Exception as exc:  # noqa: BLE001
            self.send_json(
                HTTPStatus.BAD_REQUEST,
                {
                    "success": False,
                    "error": str(exc),
                    "traceback": traceback.format_exc(),
                },
            )

    def serve_index(self) -> None:
        content = (WEB_DIR / "index.html").read_text(encoding="utf-8")
        content = content.replace("__LAN_IP__", local_lan_ip())
        content = content.replace("__PORT__", str(self.server.server_port))
        body = content.encode("utf-8")
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def serve_file(self) -> None:
        parts = self.path.split("/", 3)
        if len(parts) != 4:
            self.send_json(HTTPStatus.NOT_FOUND, {"success": False, "error": "文件地址无效"})
            return
        _, _, kind, raw_name = parts
        try:
            path = resolve_storage_path(kind, raw_name)
        except Exception as exc:  # noqa: BLE001
            self.send_json(HTTPStatus.NOT_FOUND, {"success": False, "error": str(exc)})
            return
        content = path.read_bytes()
        mime = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(len(content)))
        self.send_header("Content-Disposition", f'attachment; filename="{path.name}"')
        self.end_headers()
        self.wfile.write(content)

    def send_json(self, status: HTTPStatus, payload: dict[str, Any]) -> None:
        body = json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def open_file(self) -> None:
        self.send_json(HTTPStatus.METHOD_NOT_ALLOWED, {"success": False, "error": "请使用 POST 调用打开接口"})

    def log_message(self, format: str, *args: Any) -> None:  # noqa: A003
        sys.stdout.write(
            "[%s] %s\n"
            % (
                self.log_date_time_string(),
                format % args,
            )
        )


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="测试报告 Web 服务")
    parser.add_argument("--host", default=DEFAULT_HOST, help="监听地址，默认 0.0.0.0")
    parser.add_argument("--port", type=int, default=DEFAULT_PORT, help="监听端口，默认 8765")
    return parser


def main() -> int:
    ensure_runtime_dirs()
    args = build_parser().parse_args()
    server = ThreadingHTTPServer((args.host, args.port), ReportWebHandler)
    lan_ip = local_lan_ip()
    print(f"Web 地址(本机): http://127.0.0.1:{args.port}")
    print(f"Web 地址(局域网): http://{lan_ip}:{args.port}")
    print("按 Ctrl+C 停止服务。")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n收到停止信号，正在关闭服务。")
    finally:
        server.server_close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
