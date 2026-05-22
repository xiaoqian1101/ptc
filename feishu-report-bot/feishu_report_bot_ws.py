#!/usr/bin/env python3
from __future__ import annotations

import argparse
import os
import sys
import threading
import time
from pathlib import Path
from typing import Any

sys.path.insert(0, str(Path(__file__).resolve().parent))

import lark_oapi as lark
from lark_oapi.api.im.v1 import P2ImMessageReceiveV1

from feishu_report_bot import (
    BOT_NAME,
    DEFAULT_CODEX_DIR,
    DEFAULT_ENGINE_PATH,
    EVENT_LOG_PATH,
    FeishuClient,
    ReportBot,
    env,
    event_log,
    load_dotenv,
)


WS_LOG_PATH = DEFAULT_CODEX_DIR / "feishu-report-bot-ws.log"


def ws_log(message: str) -> None:
    stamp = time.strftime("%Y-%m-%d %H:%M:%S")
    try:
        with WS_LOG_PATH.open("a", encoding="utf-8") as file_obj:
            file_obj.write(f"[{stamp}] {message}\n")
    except OSError:
        pass
    event_log("[ws] " + message)


def object_to_message_input(data: P2ImMessageReceiveV1) -> tuple[str, str, dict[str, str]]:
    message = data.event.message
    content = message.content or ""
    message_input: dict[str, str] = {
        "message_id": message.message_id or "",
        "message_type": message.message_type or "",
        "text": "",
        "file_key": "",
        "file_name": "",
        "resource_type": "",
    }
    try:
        import json

        content_obj: dict[str, Any] = json.loads(content)
    except Exception:
        content_obj = {"text": content}

    text = str(content_obj.get("text") or content_obj.get("title") or "").strip()
    message_input["text"] = text.replace("@_user_1", "").strip()

    if content_obj.get("image_key"):
        message_input["file_key"] = str(content_obj.get("image_key") or "")
        message_input["file_name"] = str(
            content_obj.get("file_name") or content_obj.get("name") or f"{message_input['file_key']}.png"
        )
        message_input["resource_type"] = "image"
    elif content_obj.get("file_key"):
        message_input["file_key"] = str(content_obj.get("file_key") or "")
        message_input["file_name"] = str(content_obj.get("file_name") or content_obj.get("name") or message_input["file_key"])
        message_input["resource_type"] = "file"

    return message.chat_id or "", message_input["text"], message_input


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="百事通机器人：飞书长连接版，无需公网回调地址")
    parser.add_argument("--env-file", default=str(DEFAULT_CODEX_DIR / ".env.feishu-bot"))
    parser.add_argument("--engine-path", default=env("REPORT_ENGINE_PATH", str(DEFAULT_ENGINE_PATH)))
    return parser


def main() -> int:
    args = build_parser().parse_args()
    load_dotenv(Path(args.env_file))

    app_id = env("FEISHU_APP_ID")
    app_secret = env("FEISHU_APP_SECRET")
    verification_token = env("FEISHU_VERIFICATION_TOKEN")
    if not app_id or not app_secret:
        raise RuntimeError(f"请先在 {DEFAULT_CODEX_DIR / '.env.feishu-bot'} 配置 FEISHU_APP_ID 和 FEISHU_APP_SECRET")

    feishu = FeishuClient(app_id=app_id, app_secret=app_secret)
    bot = ReportBot(
        engine_path=Path(env("REPORT_ENGINE_PATH", args.engine_path)),
        feishu=feishu,
        ptc_token=env("PTC_TOKEN"),
    )

    def on_message(data: P2ImMessageReceiveV1) -> None:
        try:
            chat_id, text, message_input = object_to_message_input(data)
            ws_log(
                f"收到长连接消息 event_id={getattr(data.header, 'event_id', '')} "
                f"chat_id={chat_id} type={message_input.get('message_type')} "
                f"resource={message_input.get('resource_type')} file={message_input.get('file_name')!r} "
                f"text={text!r}"
            )
            if not chat_id:
                ws_log("消息缺少 chat_id，已忽略")
                return
            threading.Thread(target=bot.generate_and_send, args=(chat_id, text, message_input), daemon=True).start()
        except Exception as exc:
            ws_log(f"处理长连接消息失败：{exc}")
            raise

    handler = (
        lark.EventDispatcherHandler.builder("", verification_token)
        .register_p2_im_message_receive_v1(on_message)
        .build()
    )
    client = lark.ws.Client(
        app_id,
        app_secret,
        event_handler=handler,
        log_level=lark.LogLevel.INFO,
    )

    ws_log(f"{BOT_NAME} 长连接服务启动中。事件日志：{EVENT_LOG_PATH}")
    print(f"{BOT_NAME} 长连接服务已启动。")
    print("飞书后台订阅方式请使用：长连接接收事件")
    print(f"日志: {WS_LOG_PATH}")
    client.start()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
