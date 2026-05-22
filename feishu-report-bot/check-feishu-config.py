#!/usr/bin/env python3
from __future__ import annotations

import json
import os
from pathlib import Path

import requests


ENV_FILE = Path(os.environ.get("CODEX_REPORT_HOME", Path(__file__).resolve().parents[1])).resolve() / ".env.feishu-bot"
API_URL = "https://open.feishu.cn/open-apis/auth/v3/tenant_access_token/internal"


def load_env(path: Path) -> None:
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        os.environ.setdefault(key.strip(), value.strip().strip('"').strip("'"))


def main() -> int:
    load_env(ENV_FILE)
    app_id = os.environ.get("FEISHU_APP_ID", "").strip()
    app_secret = os.environ.get("FEISHU_APP_SECRET", "").strip()
    verification_token = os.environ.get("FEISHU_VERIFICATION_TOKEN", "").strip()
    missing = [
        name
        for name, value in {
            "FEISHU_APP_ID": app_id,
            "FEISHU_APP_SECRET": app_secret,
            "FEISHU_VERIFICATION_TOKEN": verification_token,
        }.items()
        if not value or value.startswith("xxx")
    ]
    if missing:
        print("配置缺失: " + ", ".join(missing))
        return 2

    response = requests.post(API_URL, json={"app_id": app_id, "app_secret": app_secret}, timeout=20)
    try:
        payload = response.json()
    except json.JSONDecodeError:
        print(f"飞书返回非 JSON，HTTP {response.status_code}")
        return 1

    if response.status_code >= 400 or payload.get("code") != 0:
        print("飞书凭证校验失败:")
        print(json.dumps({"code": payload.get("code"), "msg": payload.get("msg")}, ensure_ascii=False, indent=2))
        return 1

    print("飞书凭证校验通过，tenant_access_token 可正常获取。")
    print("Verification Token 已配置。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
