#!/usr/bin/env python3
from __future__ import annotations

import argparse
import hashlib
import html as html_lib
import json
import os
import re
import shlex
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import time
import zipfile
from urllib.parse import parse_qs, quote, unquote, urlparse
from copy import copy
from dataclasses import asdict, dataclass, field
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Literal

import xlrd
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.utils.units import pixels_to_EMU


BASE_DIR = Path(os.environ.get("CODEX_REPORT_HOME", Path(__file__).resolve().parent)).resolve()
OUTPUT_DIR = BASE_DIR / "testoutput"
PTC_URL = "https://ptc.gz.cvte.cn/testtaskcalendar/testtaskcalendar"
PTC_LOGIN_URL = "https://ptc.gz.cvte.cn/projecttaskmanage/testplan"
PTC_PLAN_API_URL = "https://ptcapi.gz.cvte.cn/api/v1/cost_control/test_plan"
PTC_SUB_PLAN_API_URL = "https://ptcapi.gz.cvte.cn/api/v1/cost_control/test_sub_plan"
PTC_UPLOAD_API_URL = "https://ptcapi.gz.cvte.cn/api/v1/cost_control/test_plan/upload_testport"
DEFAULT_PTC_TOKEN = os.environ.get("PTC_DEFAULT_TOKEN", "")
PTC_TOKEN_COOKIE_NAME = "VisualQA-Token"
PTC_TOKEN_CACHE_PATH = BASE_DIR / ".ptc-token-cache.json"
PTC_CHROME_PROFILE_DIR = BASE_DIR / "chrome_data"
PTC_LOGIN_TIMEOUT_SECONDS = int(os.environ.get("PTC_LOGIN_TIMEOUT_SECONDS", "300"))
PTC_PROBE_TIMEOUT_SECONDS = int(os.environ.get("PTC_PROBE_TIMEOUT_SECONDS", "15"))
PTC_AUTH_FAILURE_KEYWORDS = (
    "认证令牌失效",
    "令牌失效",
    "token失效",
    "token invalid",
    "invalid token",
    "unauthorized",
    "未登录",
    "未登入",
    "登录失效",
    "请登录",
    "login required",
)
JIRA_BASE_URL = "https://jira.cvte.com"
DEFAULT_JIRA_COOKIE_HEADER = os.environ.get("JIRA_COOKIE_HEADER_DEFAULT", "")
JIRA_COOKIE_CACHE_PATH = BASE_DIR / ".jira_cookie_header.txt"
CHROME_JIRA_COOKIE_DB_CANDIDATES = (
    PTC_CHROME_PROFILE_DIR / "Default/Cookies",
)
CHROME_USER_DATA_DIR = Path.home() / "Library/Application Support/Google/Chrome"

INTEGRATION_TRIAL_DIR = BASE_DIR / "试产测试报告模版"
INTEGRATION_GUIDE_DIR = BASE_DIR / "生产测试指南模版"
INTEGRATION_PID_DIR = BASE_DIR / "简测PID模版"
INTEGRATION_PROJECT_DIR = BASE_DIR / "项目测试报告模版"
PROJECT_HEADER_TEMPLATE = BASE_DIR / "项目测试报告模版.xlsx"
PROJECT_HEADER_TEMPLATE_FALLBACK = INTEGRATION_PROJECT_DIR / "测试报告模版.xlsx"
TRIAL_FALLBACK_TEMPLATE = INTEGRATION_TRIAL_DIR / "CG75WA-CS6176B-G 试产软件测试用例_20251031_FAIL.xlsx"
COMPATIBILITY_DIR = BASE_DIR / "兼容性测试报告模版"
PRESSURE_DIR = BASE_DIR / "压力测试报告模版"
TEMPLATE_REFRESH_POLICY = "每次生成均从模板目录重新扫描并读取磁盘最新版模板，不复用历史输出、缓存副本或中间文件"

COMPATIBILITY_TEMPLATE = COMPATIBILITY_DIR / "兼容性测试报告-PASS-20260409.xlsx"
PRESSURE_TEMPLATE = PRESSURE_DIR / "压力测试报告_FAIL_20250320.xlsx"
PID_TEMPLATE = INTEGRATION_PID_DIR / "量产PID测试--PASS.xlsx"
PROJECT_ID_PID_TEMPLATE = INTEGRATION_PID_DIR / "海外_ project ID 测试用例 V1.1-20251009.xlsx"
GUIDE_TEMPLATE = INTEGRATION_GUIDE_DIR / "生产指南测试报告模板_试产.xlsx"

VERSION_IMAGE_RANGE = "A3:F4"
REPORT_REVISION = "1.0"
DEFAULT_REVIEWER = "覃敏"
DEFAULT_TESTER = "曾孝谦"
CASE_RESULT_OPTIONS = ("PASS", "FAIL", "N/A", "ToDo", "测试中断", "测试终止")
CASE_RESULT_FORMULA = '"' + ",".join(CASE_RESULT_OPTIONS) + '"'
OUTLINE_RESULT_OPTIONS = ("PASS", "FAIL", "N/A", "测试中断", "测试终止")
OUTLINE_RESULT_FORMULA = '"' + ",".join(OUTLINE_RESULT_OPTIONS) + '"'
RESULT_FILL_MAP = {
    "PASS": PatternFill(fill_type="solid", fgColor="C6EFCE"),
    "FAIL": PatternFill(fill_type="solid", fgColor="FFC7CE"),
    "N/A": PatternFill(fill_type="solid", fgColor="FFF2CC"),
    "TODO": PatternFill(fill_type="solid", fgColor="D9E2F3"),
    "测试中断": PatternFill(fill_type="solid", fgColor="F4B183"),
    "测试终止": PatternFill(fill_type="solid", fgColor="F4B183"),
    "测试通过": PatternFill(fill_type="solid", fgColor="C6EFCE"),
    "测试失败": PatternFill(fill_type="solid", fgColor="FFC7CE"),
    "未测试": PatternFill(fill_type="solid", fgColor="D9E2F3"),
    "不支持": PatternFill(fill_type="solid", fgColor="FFF2CC"),
}
RESULT_FONT_COLOR_MAP = {
    "PASS": "006100",
    "FAIL": "9C0006",
    "N/A": "7F6000",
    "TODO": "1F1F1F",
    "测试中断": "7F6000",
    "测试终止": "7F6000",
    "测试通过": "006100",
    "测试失败": "9C0006",
    "未测试": "1F1F1F",
    "不支持": "7F6000",
}
SUPPORTED_EXCEL_SUFFIXES = {".xlsx", ".xlsm", ".xltx", ".xltm", ".xls"}
SUPPORTED_SIZES = {"43", "50", "55", "65", "75", "86", "98", "105", "110"}
KEEP_COMPATIBILITY_SHEETS = {"封面", "测试大纲", "问题清单"}
KEEP_EVT_DVT_HEADER_SHEETS = {"封面", "测试大纲", "问题清单"}
EVT_DVT_SOURCE_SKIP_SHEETS = {"封面", "首页", "修订", "修订 ", "测试大纲", "测试大纲 ", "问题清单", "测试问题点", "测试问题点 ", "履历", "迭代履历", "修订履历", "设备清单"}
EVT_DVT_SOURCE_SKIP_KEYWORDS = ("设置方法", "一览表", "测试数据", "参考", "说明", "模板", "模版", "changelog", "history")
PID_KEYWORDS = ("pid 测试", "pid差异测试", "pid 差异测试", "pid")
REGION_FILE_KEYWORDS = ("区域文件测试", "区域文件", "区域测试")
GUIDE_KEYWORDS = ("生产测试指南", "生产指南测试", "生产指南", "生成测试指南")
TRIAL_KEYWORDS = ("试产测试", "试产软件测试", "试产用例测试", "试产用例", "DQE测试", "DQE软件测试", "VSQA验货", "VSQA测试", "软件测试用例测试")
MODULE_KEYWORDS = ("模块-", "模块测试", "pc模块", "PC模块")
PROJECT_ID_KEYWORDS = ("project id", "projectid", "升级-project id", "升级project id", "project id功能")
PRESSURE_TITLE_KEYWORDS: dict[str, tuple[str, ...]] = {
    "硬开关机压测": ("硬开关机", "开关机", "系统开关机"),
    "软开关机压测": ("软开关机", "系统开关机"),
    "通道切换": ("通道切换", "切换通道"),
    "熄屏唤醒": ("熄屏唤醒",),
    "工厂菜单升级压测": ("工厂菜单升级", "工厂菜单升级压测"),
    "按键升级压测": ("按键升级", "按键升级压测"),
    "线上OTA升级压测": ("ota", "在线升级", "线上ota"),
    "整机复位压测": ("复位",),
    "热点AP开/关压测": ("热点ap", "热点ap开关", "热点开关"),
    "WiFi切换压测": ("wifi切换", "wi-fi切换", "切换wifi", "切换wi-fi"),
    "蓝牙压测": ("蓝牙压测", "蓝牙测试"),
    "NFC刷卡压测": ("nfc", "nfc刷卡", "nfc测试", "nfc压测", "nfc压力测试"),
    "工厂菜单煲机": ("工厂菜单煲机", "burn video"),
    "U盘视频煲机": ("u盘视频煲机", "u盘煲机"),
    "联网播放在线视频煲机（WIFI/有线）": ("在线视频", "联网播放"),
    "长时间开启会议，调用摄像头麦克风测试（通道：安卓/PC ）": ("会议", "摄像头", "麦克风"),
    "前置Typec端口煲机": ("前置typec端口", "前置type-c端口", "typec端口煲机", "type-c端口煲机", "主板type-c端口", "主板typec端口"),
}

ResultLiteral = Literal["PASS", "FAIL", "测试中断", "测试终止"]
RouteKind = Literal[
    "pressure",
    "compatibility",
    "integration_evt_dvt",
    "integration_mp_project_merge",
    "integration_trial_lt3",
    "integration_pid_guide_only",
    "integration_mixed",
]


class RuleError(ValueError):
    pass


@dataclass
class IssueItem:
    url: str
    issue_type: str = "缺陷"
    level: str = "B"
    issue_id: str | None = None
    remark: str | None = None
    created_at: str | None = None
    summary: str | None = None
    description: str | None = None


@dataclass
class SubTask:
    name: str
    status: str
    note: str = ""


@dataclass
class TaskContext:
    plan_id: str
    task_name: str
    product_model: str
    test_post: str
    result: str
    tester: str
    actual_model: str | None = None
    reporter: str = DEFAULT_REVIEWER
    reviewer_override: str | None = None
    date_value: str | None = None
    actual_start_value: str | None = None
    project_stage: str | None = None
    jira_url: str | None = None
    bug_links: Any = ""
    version_image: str | None = None
    source_report: str | None = None
    testplan_id: int | None = None
    subtasks: list[SubTask] = field(default_factory=list)
    issues: list[IssueItem] = field(default_factory=list)


@dataclass
class RouteDecision:
    kind: RouteKind
    template_paths: list[str]
    template_candidates: list[str]
    template_hint: str
    notes: list[str] = field(default_factory=list)


PTC_RUNTIME_TOKEN: str | None = None


def normalize_text(value: str | None) -> str:
    if value is None:
        return ""
    return str(value).strip()


def is_placeholder_model(value: str | None) -> bool:
    text = normalize_text(value).upper()
    if not text:
        return True
    prefixes = ("COMPAT-", "COMPAT_", "MANUAL-", "MANUAL_", "PRESSURE-", "PRESSURE_")
    if text.startswith(prefixes):
        return True
    if "-WEB-" in text or text.endswith("-WEB") or text.startswith("WEB-"):
        return True
    return False


def normalize_result(value: str) -> ResultLiteral:
    text = normalize_text(value).upper()
    if text in {"PASS", "测试完成PASS", "PASSED"}:
        return "PASS"
    if text in {"FAIL", "测试完成FAIL", "FAILED"}:
        return "FAIL"
    if "测试中断" in text:
        return "测试中断"
    if "测试终止" in text:
        return "测试终止"
    raise RuleError(f"无法识别测试结果: {value}")


def is_fail_like(result: str) -> bool:
    normalized = normalize_result(result)
    return normalized in {"FAIL", "测试中断", "测试终止"}


def report_reviewer(task: TaskContext | None = None) -> str:
    """报告审核人默认固定按 skill 规则取覃敏，只有显式传入 reviewer_override 才覆盖。"""
    if task is None:
        return DEFAULT_REVIEWER
    return normalize_text(task.reviewer_override) or DEFAULT_REVIEWER


def has_bug_link_value(value: Any) -> bool:
    if isinstance(value, list):
        return any(normalize_text(item) for item in value)
    return bool(normalize_text(value))


def normalize_status_for_cell(value: str) -> str:
    normalized = normalize_result(value)
    if normalized == "PASS":
        return "PASS"
    if normalized == "FAIL":
        return "FAIL"
    return normalized


def integration_outline_result_text(value: str) -> str:
    return normalize_status_for_cell(value)


def parse_project_stage(task_name: str, project_stage: str | None = None) -> str:
    explicit_stage = normalize_text(project_stage).upper()
    if explicit_stage in {"EVT", "DVT", "PVT", "MP"}:
        return explicit_stage
    text = normalize_text(task_name).upper()
    if "EVT" in text:
        return "EVT"
    if "DVT" in text:
        return "DVT"
    if "试产" in task_name:
        return "试产"
    if "PVT" in text:
        return "PVT"
    return "量产"


def parse_a_round(task_name: str) -> int | None:
    text = normalize_text(task_name).upper()
    matches = re.findall(r"(?<![A-Z0-9])A\s*(\d+)(?![A-Z0-9])", text)
    if not matches:
        matches = re.findall(r"A(\d+)", text)
    if not matches:
        return None
    return max(int(item) for item in matches)


def task_project_stage(task: TaskContext) -> str:
    return parse_project_stage(task.task_name, task.project_stage)


def is_dvt_a6_or_later(task: TaskContext) -> bool:
    return task_project_stage(task) == "DVT" and (parse_a_round(task.task_name) or 0) >= 6


def trial_stage_text(task: TaskContext) -> str:
    stage = task_project_stage(task)
    round_no = parse_a_round(task.task_name)
    if round_no:
        return f"{stage} A{round_no}"
    return stage


def has_project_id_content(task: TaskContext) -> bool:
    subtask_text = " ".join(compact_subtask_names(task.subtasks)).casefold()
    task_text = task.task_name.casefold()
    return any(keyword in subtask_text or keyword in task_text for keyword in PROJECT_ID_KEYWORDS)


def is_trial_report_path(task: TaskContext) -> bool:
    return has_trial_content(task) or is_dvt_a6_or_later(task)


def sanitize_output_name(value: str) -> str:
    return re.sub(r'[\\/:*?"<>|]+', "_", normalize_text(value))


def compact_subtask_names(subtasks: list[SubTask]) -> list[str]:
    return [normalize_text(item.name) for item in subtasks if normalize_text(item.name)]


def contains_any_keyword(text: str, keywords: tuple[str, ...]) -> bool:
    lowered = text.casefold()
    return any(keyword.casefold() in lowered for keyword in keywords)


def any_subtask_matches(subtasks: list[SubTask], keywords: tuple[str, ...]) -> bool:
    return any(contains_any_keyword(item.name, keywords) for item in subtasks)


_ALL_KNOWN_SUBTASK_KEYWORDS = PID_KEYWORDS + REGION_FILE_KEYWORDS + GUIDE_KEYWORDS + TRIAL_KEYWORDS + MODULE_KEYWORDS + PROJECT_ID_KEYWORDS

# 单个 Jira 缺陷最多映射到的测试用例行数，防止泛词 alias 导致大面积误匹配
MAX_ISSUE_ROW_MAPPINGS = 3


def _is_recognized_subtask(name: str) -> bool:
    lowered = name.casefold()
    return any(keyword.casefold() in lowered for keyword in _ALL_KNOWN_SUBTASK_KEYWORDS)


def pid_or_guide_only(subtasks: list[SubTask]) -> bool:
    if not subtasks:
        return False
    has_guide_pid = False
    for item in subtasks:
        name = item.name.casefold()
        is_guide_pid = any(keyword.casefold() in name for keyword in PID_KEYWORDS + REGION_FILE_KEYWORDS + GUIDE_KEYWORDS)
        if is_guide_pid:
            has_guide_pid = True
            continue
        if _is_recognized_subtask(name):
            return False
    return has_guide_pid


def product_family_tokens(value: str | None) -> set[str]:
    text = normalize_text(value).upper()
    if not text:
        return set()
    tokens: set[str] = set()
    for match in re.finditer(
        rf"\b([A-Z]{{2,}})({'|'.join(sorted(SUPPORTED_SIZES, key=len, reverse=True))})([A-Z0-9-]*)\b",
        text,
    ):
        prefix, size, suffix = match.groups()
        tail = suffix.lstrip("-")
        if not tail:
            continue
        tokens.add(f"{prefix}XX{tail}")
        tokens.add(f"{prefix}{tail}")
        if "-" in tail:
            first_tail = tail.split("-", 1)[0]
            tokens.add(f"{prefix}XX{first_tail}")
            tokens.add(f"{prefix}{first_tail}")
        if len(tail) >= 2:
            tokens.add(f"{prefix}{tail[:2]}")
            tokens.add(f"{prefix}XX{tail[:2]}")
    return tokens


def explicit_family_tokens(value: str | None) -> set[str]:
    text = normalize_text(value).upper()
    if not text:
        return set()
    return set(re.findall(r"\b[A-Z]{2,}(?:XX)?\d{2}(?:-[A-Z0-9]+)?\b", text))


# \u5ba2\u6237\u540d\u5173\u952e\u5b57\uff1a\u6a21\u7248\u6587\u4ef6\u540d\u6216\u4efb\u52a1\u540d\u4e2d\u5305\u542b\u8fd9\u4e9b\u8bcd\u65f6\uff0c\u7528\u4e8e\u5ba2\u6237\u5339\u914d
# \u6ce8\uff1aNEC \u9700\u8981\u652f\u6301\u4e2d\u82f1\u6587\u672f\u8bed\u6865\u63a5\uff1a
#  - \u4efb\u52a1/\u4ea7\u54c1\u578b\u53f7\u4e2d\u51fa\u73b0 NT65ND / NT75ND / NT86ND \u7b49 NT{2-3}\u4f4d\u6570\u5b57\uND \u53ef\u89c6\u4e3a NTXXND \u673a\u578b\u5bb6\u65cf\u2192NEC \u5ba2\u6237
#  - \u4efb\u52a1\u540d\u5305\u542b Aladdin\uff08\u5982 Sharp Aladdin\uff09\u2192NEC \u5ba2\u6237
_CUSTOMER_KEYWORDS: dict[str, tuple[str, ...]] = {
    "viewsonic": ("viewsonic", "\u4f18\u6d3e", "\u3010vs\u3011", "[vs]"),
    "benq": ("benq",),
    "nec": ("nec", "ntxxnd", "aladdin"),
    "lumien": ("lumien",),
    "ek": ("ekxxwa", "ek-"),
}


def _alias_in_text(alias: str, text: str) -> bool:
    """\u7eaf\u5b57\u6bcd/\u6570\u5b57\u7684\u522b\u540d\u6309\u6574\u8bcd\u8fb9\u754c\u5339\u914d\uff0c\u907f\u514d 'nec' \u8bef\u547d\u4e2d 'teconnect' \u7b49\u5b50\u4e32\u3002

    'cvtk_edla_teconnect' \u8fd9\u7c7b\u8bcd\u6c47\u91cc\u5d4c\u6709 'nec'\uff0c\u82e5\u7528\u88f8\u5b50\u4e32\u4f1a\u628a EK \u4efb\u52a1\u8bef\u5224\u6210 NEC\uff0c
    \u8fdb\u800c\u9519\u8bef\u5339\u914d\u5230 NEC \u5ba2\u6237\u6a21\u677f\u3002\u5e26\u62ec\u53f7/\u8fde\u5b57\u7b26\u7684\u522b\u540d\uff08\u5982 'ek-'\u3001'\u3010vs\u3011'\uff09\u4ecd\u7528\u5b50\u4e32\u3002

    \u8fb9\u754c\u9650\u5b9a\u4e3a ASCII \u5b57\u6bcd/\u6570\u5b57\uff1aCJK \u5b57\u7b26\uff08\u5982 'NEC\u5ba2\u6237' \u7684 '\u5ba2'\uff09\u4e0d\u7b97\u8fb9\u754c\uff0c
    \u8fd9\u6837\u65e2\u80fd\u62e6\u4f4f 'teconnect' \u91cc\u7684 'nec'\uff0c\u53c8\u80fd\u8bc6\u522b 'NEC\u5ba2\u6237'/'ntxxnd' \u7b49\u771f\u5b9e\u573a\u5408\u3002
    """
    if re.fullmatch(r"[a-z0-9]+", alias) is None:
        return alias in text
    return re.search(rf"(?<![A-Za-z0-9]){re.escape(alias)}(?![A-Za-z0-9])", text) is not None


def extract_task_customer(task_text: str) -> set[str]:
    """\u4ece\u4efb\u52a1\u6587\u672c\u4e2d\u63d0\u53d6\u5339\u914d\u7684\u5ba2\u6237\u540d\u96c6\u5408\u3002

    \u4e3b\u5339\u914d\u901a\u8fc7\u5b50\u4e32\u522b\u540d\uff1b\u4e3a\u4e86\u8ba9 NT65ND \u7b49\u578b\u53f7\u80fd\u88ab\u8ba4\u51fa\u4e3a NTXXND\u2192NEC\u3001
    EK86WA \u7b49\u88ab\u8ba4\u51fa\u4e3a EKXXWA\u2192EK\uff0c\u518d\u8d70\u4ea7\u54c1\u5bb6\u65cf\u4ee3\u5e01\u68c0\u67e5\u3002
    """
    text = task_text.casefold()
    matched: set[str] = set()
    for customer, aliases in _CUSTOMER_KEYWORDS.items():
        if any(_alias_in_text(alias, text) for alias in aliases):
            matched.add(customer)
    # \u8865\u5145\uff1a\u901a\u8fc7\u4ea7\u54c1\u5bb6\u65cf\u4ee3\u5e01\u8bc6\u522b NTXXND\u2192NEC\u3001EKXXWA\u2192EK
    family_tokens = product_family_tokens(task_text)
    if "NTXXND" in family_tokens:
        matched.add("nec")
    if "EKXXWA" in family_tokens:
        matched.add("ek")
    return matched


def score_template(path: Path, task: TaskContext) -> int:
    haystack = f"{path.name.casefold()} {path.stem.casefold()}"
    task_text = f"{task.task_name} {task.product_model} {task.actual_model or ''}"
    score = 0
    strong_tokens: set[str] = set()
    strong_tokens.update(product_family_tokens(task.product_model))
    strong_tokens.update(product_family_tokens(task.actual_model))
    strong_tokens.update(product_family_tokens(task.task_name))
    strong_tokens.update(explicit_family_tokens(task.task_name))
    subtask_tokens = {
        token
        for name in compact_subtask_names(task.subtasks)
        for token in re.findall(r"[a-z0-9\u4e00-\u9fff]+", name.casefold())
    }
    for token in strong_tokens:
        normalized = token.casefold().strip()
        if normalized and normalized in haystack:
            score += max(30, len(normalized) * 6)
    for token in {
        task.product_model.casefold(),
        (task.actual_model or "").casefold(),
        *re.findall(r"[a-z0-9]+", task.task_name.casefold()),
        *re.findall(r"[a-z0-9一-鿿]+", task.task_name.casefold()),
        *subtask_tokens,
        *((task.test_post or "").casefold(),),
    }:
        token = token.strip()
        if token and token in haystack:
            score += max(1, len(token))

    # \u5ba2\u6237\u540d\u5339\u914d\uff1a\u6a21\u7248\u5e26\u5ba2\u6237\u540d\u4f46\u4efb\u52a1\u4e0d\u5e26 \u2192 \u91cd\u7f5a\uff1b\u53cc\u65b9\u5339\u914d \u2192 \u52a0\u5206
    template_customers = extract_task_customer(haystack)
    task_customers = extract_task_customer(task_text)
    for cust in template_customers:
        if cust in task_customers:
            score += 500  # \u5ba2\u6237\u5339\u914d\u52a0\u5206
        else:
            score -= 1000  # \u5ba2\u6237\u4e0d\u5339\u914d\u91cd\u7f5a
    return score


def list_templates(directory: Path) -> list[Path]:
    if not directory.exists():
        return []
    return sorted(path for path in directory.iterdir() if path.suffix.lower() in {".xlsx", ".xlsm"})


def template_mtime(path: Path) -> float:
    try:
        return path.stat().st_mtime
    except OSError:
        return 0.0


def pick_best_template(directory: Path, task: TaskContext, fallback: Path | None = None) -> Path:
    candidates = list_templates(directory)
    if fallback and fallback.exists():
        candidates = [fallback, *[item for item in candidates if item != fallback]]
    if not candidates:
        raise RuleError(f"模板目录为空: {directory}")
    scored_with_values = [(score_template(item, task), item) for item in candidates]
    scored = sorted(scored_with_values, key=lambda item: (item[0], template_mtime(item[1]), item[1].name), reverse=True)
    if fallback and fallback.exists() and scored and scored[0][0] <= 0:
        return fallback
    return scored[0][1]


def is_region_file_template(path: Path) -> bool:
    name = path.name.casefold()
    return "区域" in name and ("测试用例" in name or "区域文件" in name)


def region_file_template_score(path: Path, task: TaskContext) -> int:
    task_text = f"{task.task_name} {task.product_model} {task.actual_model or ''}".casefold()
    name = path.name.casefold()
    score = score_template(path, task)
    if "区域" in name:
        score += 50
    if ("nec" in name or "ntxxnd" in name) and (
        "ntxxnd" in task_text
        or re.search(r"\bnt(?:43|50|55|65|75|86|98|105|110)nd\b", task_text)
    ):
        score += 500
    if ("viewsonic" in name or "优派" in name) and ("viewsonic" in task_text or "优派" in task_text):
        score += 500
    return score


def pick_region_file_template(task: TaskContext) -> Path:
    candidates = [path for path in list_templates(INTEGRATION_PID_DIR) if is_region_file_template(path)]
    if not candidates:
        raise RuleError(f"未在简测PID模板目录中找到区域文件测试用例模板: {INTEGRATION_PID_DIR}")
    return sorted(
        candidates,
        key=lambda item: (region_file_template_score(item, task), template_mtime(item), item.name),
        reverse=True,
    )[0]


def build_route_decision(task: TaskContext) -> RouteDecision:
    post = normalize_text(task.test_post)
    subtasks = task.subtasks
    notes: list[str] = []
    has_trial = any_subtask_matches(subtasks, TRIAL_KEYWORDS)
    has_guide = any_subtask_matches(subtasks, GUIDE_KEYWORDS)
    has_pid = any_subtask_matches(subtasks, PID_KEYWORDS)
    has_region_file = any_subtask_matches(subtasks, REGION_FILE_KEYWORDS)
    has_project_id = has_project_id_content(task)
    dvt_a6_trial = is_dvt_a6_or_later(task)
    # 只使用项目阶段判断是否为 EVT/DVT 项目，任务名称中的 EVT/DVT 字样（可能来自测试方案文件名）不作为判断依据
    is_evt_dvt_project = task_project_stage(task) in {"EVT", "DVT"}

    if post == "压力测试":
        return RouteDecision(
            kind="pressure",
            template_paths=[str(PRESSURE_DIR)],
            template_candidates=[str(PRESSURE_TEMPLATE)],
            template_hint="固定使用压力测试模板",
            notes=notes,
        )

    if post == "兼容性测试":
        return RouteDecision(
            kind="compatibility",
            template_paths=[str(COMPATIBILITY_DIR)],
            template_candidates=[str(COMPATIBILITY_TEMPLATE)],
            template_hint="固定使用兼容性模板",
            notes=notes,
        )

    if post != "集成测试":
        raise RuleError(f"当前脚本仅支持 压力测试 / 兼容性测试 / 集成测试，收到: {post}")

    if task_project_stage(task) == "MP" and normalize_text(task.source_report):
        template = PROJECT_HEADER_TEMPLATE if PROJECT_HEADER_TEMPLATE.exists() else PROJECT_HEADER_TEMPLATE_FALLBACK
        notes.append("项目阶段为 MP 且用户提供本地测试结果报告路径，按 MP 项目合并例外路径处理")
        return RouteDecision(
            kind="integration_mp_project_merge",
            template_paths=[str(PROJECT_HEADER_TEMPLATE), str(PROJECT_HEADER_TEMPLATE_FALLBACK)],
            template_candidates=[str(template)],
            template_hint="MP 项目合并例外：固定使用项目测试报告表头模板并合并本地结果报告",
            notes=notes,
        )

    if pid_or_guide_only(subtasks):
        notes.append("子任务只包含 生产测试指南 / PID / 区域文件，禁止误检索试产模板")
        return RouteDecision(
            kind="integration_pid_guide_only",
            template_paths=[str(INTEGRATION_GUIDE_DIR), str(INTEGRATION_PID_DIR)],
            template_candidates=[
                str(GUIDE_TEMPLATE) if GUIDE_TEMPLATE.exists() else "",
                str(pick_pid_template(task)) if pick_pid_template(task).exists() else "",
                str(pick_region_file_template(task)) if has_region_file else "",
            ],
            template_hint="生产指南 / PID 纯组合任务",
            notes=notes,
        )

    if is_evt_dvt_project and not dvt_a6_trial:
        template = PROJECT_HEADER_TEMPLATE if PROJECT_HEADER_TEMPLATE.exists() else PROJECT_HEADER_TEMPLATE_FALLBACK
        return RouteDecision(
            kind="integration_evt_dvt",
            template_paths=[str(PROJECT_HEADER_TEMPLATE), str(PROJECT_HEADER_TEMPLATE_FALLBACK)],
            template_candidates=[str(template)],
            template_hint="任务名或项目阶段带 EVT / DVT，且未命中 DVT A6+ 试产例外，固定使用项目测试报告表头模板",
            notes=notes,
        )

    if has_trial or dvt_a6_trial:
        if dvt_a6_trial:
            notes.append("项目阶段为 DVT 且轮次为 A6 及以上，强制走试产报告路径")
        trial_template = pick_best_template(INTEGRATION_TRIAL_DIR, task, TRIAL_FALLBACK_TEMPLATE)
        return RouteDecision(
            kind="integration_trial_lt3",
            template_paths=[
                str(INTEGRATION_TRIAL_DIR),
                str(INTEGRATION_GUIDE_DIR),
                str(INTEGRATION_PID_DIR),
                str(INTEGRATION_PROJECT_DIR),
            ],
            template_candidates=[
                str(trial_template),
                str(GUIDE_TEMPLATE) if GUIDE_TEMPLATE.exists() else "",
                str(pick_pid_template(task)) if pick_pid_template(task).exists() else "",
                str(pick_region_file_template(task)) if has_region_file else "",
                str(pick_best_template(INTEGRATION_PROJECT_DIR, task)) if has_project_id else "",
            ],
            template_hint="试产报告路径：子任务含试产或 DVT A6及以上",
            notes=notes,
        )

    template_paths: list[str] = []
    template_candidates: list[str] = []

    if has_trial:
        template_paths.append(str(INTEGRATION_TRIAL_DIR))
        template_candidates.append(str(pick_best_template(INTEGRATION_TRIAL_DIR, task)))
        notes.append("子任务明确包含试产内容，允许检索试产测试报告模板")
    else:
        notes.append("子任务未命中试产，禁止误检索试产测试报告模板")

    template_paths.append(str(INTEGRATION_PROJECT_DIR))
    template_candidates.append(str(pick_best_template(INTEGRATION_PROJECT_DIR, task)))

    if has_guide:
        template_paths.append(str(INTEGRATION_GUIDE_DIR))
        template_candidates.append(str(GUIDE_TEMPLATE) if GUIDE_TEMPLATE.exists() else "")
    if has_pid:
        template_paths.append(str(INTEGRATION_PID_DIR))
        template_candidates.append(str(pick_pid_template(task)) if pick_pid_template(task).exists() else "")
    if has_region_file:
        template_paths.append(str(INTEGRATION_PID_DIR))
        template_candidates.append(str(pick_region_file_template(task)))
    if has_project_id:
        template_paths.append(str(INTEGRATION_PROJECT_DIR))
        template_candidates.append(str(pick_best_template(INTEGRATION_PROJECT_DIR, task)))

    return RouteDecision(
        kind="integration_mixed",
        template_paths=template_paths,
        template_candidates=template_candidates,
        template_hint="其他集成测试任务，按子任务和关键词组合检索",
        notes=notes,
    )


def validate_task_context(task: TaskContext) -> None:
    if not normalize_text(task.plan_id):
        raise RuleError("plan_id 不能为空")
    if not normalize_text(task.task_name):
        raise RuleError("task_name 不能为空")
    if not normalize_text(task.product_model):
        raise RuleError("product_model 不能为空")
    if not normalize_text(task.test_post):
        raise RuleError("test_post 不能为空")
    if not normalize_text(task.tester):
        raise RuleError("tester 不能为空")
    normalize_result(task.result)

    if not task.subtasks:
        raise RuleError("缺少 PTC 测试子任务，禁止仅凭版本图片或模板默认值生成正式报告")
    for index, item in enumerate(task.subtasks, start=1):
        if not normalize_text(item.name):
            raise RuleError(f"第 {index} 个测试子任务名称为空，禁止生成正式报告")
        if not normalize_text(item.status):
            raise RuleError(f"测试子任务「{item.name}」状态为空，禁止生成正式报告")
        normalize_result(item.status)

    if is_fail_like(task.result) and not normalize_text(task.jira_url) and not has_bug_link_value(task.bug_links) and not task.issues:
        raise RuleError("FAIL / 测试中断 / 测试终止 场景必须提供当前任务缺陷详情 / bug_links / jira_url")

    if task.version_image and not Path(task.version_image).exists():
        raise RuleError(f"版本图片不存在: {task.version_image}")

    if task.source_report and not Path(task.source_report).exists():
        raise RuleError(f"源报告不存在: {task.source_report}")

    if task.test_post == "兼容性测试":
        if is_placeholder_model(task.actual_model) and is_placeholder_model(task.product_model):
            raise RuleError(
                "兼容性报告缺少真实机型。禁止使用 PTC 占位机型或源报告文件名推断最终机型，"
                "请显式传入 actual_model，并以用户当次提供的版本信息图对应机型为准。"
            )
    if task.test_post == "压力测试":
        if is_placeholder_model(task.actual_model or task.product_model):
            raise RuleError(
                "压力测试报告缺少真实机型。禁止使用占位机型继续生成，"
                "请显式传入 actual_model，并以用户当次确认的真实机型为准。"
            )
    # 版本图片校验仅在 codex 客户端 skills 技能中触发，.py 直接运行时不阻断
    # 只有项目阶段为 EVT/DVT 时才要求提供源报告，任务名称中的 EVT/DVT 字样（可能来自测试方案文件名）不作为判断依据
    if (
        task.test_post == "集成测试"
        and task_project_stage(task) in {"EVT", "DVT"}
        and not is_dvt_a6_or_later(task)
        and not pid_or_guide_only(task.subtasks)
    ):
        if not normalize_text(task.source_report):
            raise RuleError("EVT/DVT 项目测试报告必须提供本地测试用例结果报告路径，路径可以是单个 Excel 或目录")
    if task.test_post == "集成测试" and task_project_stage(task) == "MP" and normalize_text(task.source_report):
        # MP 默认仍走普通集成/试产路径；只有显式给出本地结果报告路径时才走项目合并例外。
        source_path = Path(task.source_report)
        if not source_path.exists():
            raise RuleError(f"MP 项目合并本地测试结果报告路径不存在: {task.source_report}")


def load_task_from_json(path: Path) -> TaskContext:
    payload = json.loads(path.read_text(encoding="utf-8"))
    # 旧 JSON 中的 reporter/reviewer_override 可能来自 PTC 报告人或历史交互，不视为本次用户显式指定。
    # 如需覆盖审核人，请在本次 generate/auto 命令中传 --reviewer。
    payload["reviewer_override"] = None
    subtasks = [SubTask(**item) for item in payload.get("subtasks", [])]
    issues = [IssueItem(**item) for item in payload.get("issues", [])]
    payload["subtasks"] = subtasks
    payload["issues"] = issues
    return TaskContext(**payload)


def resolve_excel_input_path(path_value: str, purpose: str) -> str:
    path = Path(path_value)
    if not path.exists():
        raise RuleError(f"{purpose}不存在: {path_value}")

    if path.is_dir():
        excel_files = sorted(
            [
                item for item in path.iterdir()
                if item.is_file() and item.suffix.lower() in SUPPORTED_EXCEL_SUFFIXES
            ],
            key=lambda item: item.name.casefold(),
        )
        if len(excel_files) == 1:
            return str(excel_files[0])
        if not excel_files:
            raise RuleError(
                f"{purpose}路径是目录，但目录内没有可用 Excel 文件。请提供单个 .xlsx/.xlsm 文件路径: {path_value}"
            )
        names = "；".join(item.name for item in excel_files[:5])
        raise RuleError(
            f"{purpose}路径是目录，且包含多个 Excel 文件，请直接指定文件路径。候选: {names}"
        )

    if path.suffix.lower() not in SUPPORTED_EXCEL_SUFFIXES:
        raise RuleError(
            f"{purpose}格式不支持: {path.name}。请提供 .xlsx/.xlsm/.xls 文件"
        )
    return str(path)


def ensure_output_dir() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


def date_token(value: str | None) -> str:
    if not value:
        return datetime.now().strftime("%Y%m%d")
    text = normalize_text(value)
    if re.fullmatch(r"\d{8}", text):
        return text
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d"):
        try:
            return datetime.strptime(text, fmt).strftime("%Y%m%d")
        except ValueError:
            continue
    return re.sub(r"\D+", "", text) or datetime.now().strftime("%Y%m%d")


def iso_date_token(value: str | None) -> str:
    parsed = parse_datetime_text(value)
    if parsed is not None:
        return parsed.strftime("%Y-%m-%d")
    token = date_token(value)
    if len(token) >= 8:
        return f"{token[:4]}-{token[4:6]}-{token[6:8]}"
    return ""


def parse_target_dates_from_instruction(instruction: str) -> list[str]:
    text = normalize_text(instruction)
    if not text:
        return []
    today = datetime.now()
    dates: list[str] = []
    seen: set[str] = set()

    def add(dt: datetime) -> None:
        value = dt.strftime("%Y-%m-%d")
        if value not in seen:
            seen.add(value)
            dates.append(value)

    if "今天" in text or "今日" in text:
        add(today)
    if "昨天" in text or "昨日" in text:
        add(today - timedelta(days=1))
    if "前天" in text:
        add(today - timedelta(days=2))

    for match in re.finditer(r"(?<!\d)(?:(20\d{2})[./-])?(\d{1,2})[./-](\d{1,2})(?!\d)", text):
        year_text, month_text, day_text = match.groups()
        year = int(year_text) if year_text else today.year
        try:
            add(datetime(year, int(month_text), int(day_text)))
        except ValueError:
            continue
    for match in re.finditer(r"(20\d{2})年\s*(\d{1,2})月\s*(\d{1,2})日?", text):
        year_text, month_text, day_text = match.groups()
        try:
            add(datetime(int(year_text), int(month_text), int(day_text)))
        except ValueError:
            continue
    return dates


def parse_datetime_text(value: str | None) -> datetime | None:
    text = normalize_text(value)
    if not text:
        return None

    normalized = text.replace("Z", "+0000")
    for fmt in (
        "%Y-%m-%d %H:%M:%S",
        "%Y/%m/%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y/%m/%d %H:%M",
        "%Y-%m-%d",
        "%Y/%m/%d",
        "%Y.%m.%d",
        "%Y-%m-%dT%H:%M:%S.%f%z",
        "%Y-%m-%dT%H:%M:%S%z",
        "%Y-%m-%dT%H:%M:%S.%f",
        "%Y-%m-%dT%H:%M:%S",
    ):
        try:
            parsed = datetime.strptime(normalized, fmt)
            if parsed.tzinfo is not None:
                return parsed.astimezone().replace(tzinfo=None)
            return parsed
        except ValueError:
            continue
    digits = re.sub(r"\D+", "", text)
    if len(digits) == 8:
        try:
            return datetime.strptime(digits, "%Y%m%d")
        except ValueError:
            return None
    return None


def result_priority(value: str) -> int:
    normalized = normalize_result(value)
    if normalized == "FAIL":
        return 3
    if normalized == "测试中断":
        return 2
    if normalized == "测试终止":
        return 1
    return 0


def worst_result(values: list[str]) -> str:
    if not values:
        raise RuleError("无法从空结果集合中汇总测试结果")
    return max(values, key=result_priority)


def col_width_to_pixels(width: float | None) -> int:
    value = 8.43 if width is None else width
    if value <= 1:
        return int(value * 12 + 0.5)
    return int(value * 7 + 5)


def row_height_to_pixels(height: float | None) -> int:
    value = 15 if height is None else height
    return int(value * 96 / 72)


def target_box_pixels(ws: Any, range_ref: str) -> tuple[int, int]:
    min_col, min_row, max_col, max_row = range_boundaries(range_ref)
    width = 0
    for col in range(min_col, max_col + 1):
        width += col_width_to_pixels(ws.column_dimensions[get_column_letter(col)].width)
    height = 0
    for row in range(min_row, max_row + 1):
        height += row_height_to_pixels(ws.row_dimensions[row].height)
    return width, height


def place_version_image(ws: Any, image_path: Path, target_range: str = VERSION_IMAGE_RANGE) -> None:
    width_px, height_px = target_box_pixels(ws, target_range)
    ws._images = []
    image = XLImage(str(image_path))
    image.width = max(1, int(width_px))
    image.height = max(1, int(height_px))
    min_col, min_row, _, _ = range_boundaries(target_range)
    image.anchor = OneCellAnchor(
        _from=AnchorMarker(
            col=min_col - 1,
            row=min_row - 1,
            colOff=0,
            rowOff=0,
        ),
        ext=XDRPositiveSize2D(
            cx=pixels_to_EMU(int(image.width)),
            cy=pixels_to_EMU(int(image.height)),
        ),
    )
    ws.add_image(image)


def update_workbook_metadata(wb: Workbook, reporter: str) -> None:
    wb.properties.creator = reporter
    wb.properties.lastModifiedBy = reporter


def sync_workbook_header_fields(wb: Workbook, task: TaskContext, file_no: str) -> None:
    for ws in wb.worksheets:
        update_sheet_header_fields(ws, task, file_no)


def remove_generated_history_sheet(wb: Workbook) -> None:
    history = get_sheet(wb, "履历")
    if history is not None:
        wb.remove(history)


def resolve_target_cell(ws: Any, coordinate: str) -> str:
    for merged_range in ws.merged_cells.ranges:
        if coordinate in merged_range:
            min_col, min_row, _, _ = range_boundaries(str(merged_range))
            return f"{get_column_letter(min_col)}{min_row}"
    return coordinate


def get_sheet(wb: Workbook, *aliases: str) -> Any | None:
    normalized = {alias.strip(): alias for alias in aliases}
    for sheet_name in wb.sheetnames:
        if sheet_name.strip() in normalized:
            return wb[sheet_name]
    return None


def set_if_present(ws: Any, cell: str, value: Any) -> None:
    ws[resolve_target_cell(ws, cell)] = value


def writable_cell(ws: Any, row: int, col: int) -> Any:
    cell = ws.cell(row, col)
    if not isinstance(cell, MergedCell):
        return cell
    coordinate = cell.coordinate
    for merged_range in ws.merged_cells.ranges:
        if coordinate in merged_range:
            min_col, min_row, _, _ = range_boundaries(str(merged_range))
            return ws.cell(min_row, min_col)
    return cell


def set_cell_value(ws: Any, row: int, col: int, value: Any) -> Any:
    cell = writable_cell(ws, row, col)
    if isinstance(cell, MergedCell):
        return cell
    cell.value = value
    return cell


def build_file_no(model: str, sequence: int = 1) -> str:
    return f"{normalize_text(model)}-{sequence:02d}"


def extract_product_from_ocr_text(text: str) -> str:
    for line in text.splitlines():
        normalized = normalize_text(line)
        if not normalized:
            continue
        if "product" not in normalized.casefold() and "产品型号" not in normalized:
            continue
        candidates = re.findall(r"\b[A-Z]{2,}[A-Z0-9_-]*\d{2,}[A-Z0-9_-]*(?:-[A-Z0-9]+)*\b", normalized.upper())
        if candidates:
            return candidates[-1]
    return ""


def extract_product_from_version_image(image_path: str | None) -> str:
    path_text = normalize_terminal_path(image_path or "")
    if not path_text:
        return ""
    path = Path(path_text)
    if not path.exists() or shutil.which("tesseract") is None:
        return ""
    try:
        result = subprocess.run(
            ["tesseract", str(path), "stdout", "-l", "eng"],
            check=False,
            capture_output=True,
            text=True,
            timeout=20,
        )
    except Exception:
        return ""
    if result.returncode != 0:
        return ""
    return extract_product_from_ocr_text(result.stdout)


def apply_version_image_product_override(task: TaskContext) -> None:
    product = extract_product_from_version_image(task.version_image)
    if not product:
        return
    task.actual_model = product
    task.product_model = product


def update_cover_sheet(ws: Any, task: TaskContext, file_no: str) -> None:
    set_if_present(ws, "C14", file_no)
    set_if_present(ws, "E14", REPORT_REVISION)
    set_if_present(ws, "C16", report_reviewer(task))
    if hasattr(ws, "_images"):
        ws._images = []
    if hasattr(ws, "_charts"):
        ws._charts = []
    display_model = task.actual_model or task.product_model
    for row in range(1, min(ws.max_row, 12) + 1):
        for col in range(1, min(ws.max_column, 10) + 1):
            cell = ws.cell(row, col)
            text = normalize_text(cell.value)
            if not text or "测试报告" not in text:
                continue
            match = re.search(r"[A-Za-z0-9][A-Za-z0-9_-]+机型", text)
            if match:
                cell.value = text.replace(match.group(0), f"{display_model}机型")


def update_outline_sheet(ws: Any, task: TaskContext, file_no: str) -> None:
    display_model = task.actual_model or task.product_model
    items = [item for item in task.subtasks if normalize_text(item.name)] or [
        SubTask(name="量产PID测试", status=task.result)
    ]
    set_if_present(ws, "C2", display_model)
    set_if_present(ws, "E2", "/")
    set_if_present(ws, "G3", normalize_result(task.result))
    set_if_present(ws, "C5", task.tester)
    set_if_present(ws, "E5", date_token(task.date_value))
    apply_result_visual_state(ws["G3"], normalize_result(task.result))

    start_row = 8
    note_row = next(
        (row for row in range(start_row, ws.max_row + 1) if "注：" in normalize_text(ws.cell(row, 1).value)),
        start_row + 1,
    )
    current_rows = max(1, note_row - start_row)
    required_rows = max(1, len(items))
    sample_row = start_row
    if required_rows > current_rows:
        ws.insert_rows(note_row, required_rows - current_rows)
        for row in range(note_row, note_row + required_rows - current_rows):
            copy_row_style(ws, sample_row, row)
    elif required_rows < current_rows:
        ws.delete_rows(start_row + required_rows, current_rows - required_rows)

    end_row = start_row + required_rows - 1
    for merged_range in list(ws.merged_cells.ranges):
        min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
        if min_row >= start_row and max_row <= end_row:
            ws.unmerge_cells(str(merged_range))

    for index, item in enumerate(items, start=1):
        row = start_row + index - 1
        copy_row_style(ws, sample_row, row)
        for col in range(1, 8):
            ws.cell(row, col).value = None
        ws.cell(row, 1).value = index
        ws.cell(row, 2).value = build_file_no(task.actual_model or task.product_model, index)
        ws.cell(row, 3).value = item.name
        ws.cell(row, 5).value = "√"
        result_text = normalize_status_for_cell(item.status)
        ws.cell(row, 6).value = result_text
        ws.cell(row, 7).value = None
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=4)
        apply_result_visual_state(ws.cell(row, 6), result_text)

    ensure_outline_fixed_result_validation(ws)
    reset_outline_result_validation(ws, start_row, end_row)
    reset_outline_result_conditional_formatting(ws, start_row, end_row)


def merged_range_bounds_for_cell(ws: Any, row: int, col: int) -> tuple[int, int, int, int] | None:
    coordinate = f"{get_column_letter(col)}{row}"
    for merged_range in ws.merged_cells.ranges:
        if coordinate in merged_range:
            return range_boundaries(str(merged_range))
    return None


def first_module_subtask_name(task: TaskContext) -> str:
    for item in task.subtasks:
        name = normalize_text(item.name)
        if name and contains_any_keyword(name, MODULE_KEYWORDS):
            return name
    return ""


def sheet_header_value_for_label(label: str, task: TaskContext, file_no: str) -> str | None:
    display_model = task.actual_model or task.product_model
    mapping = {
        "产品型号": display_model,
        "版次": REPORT_REVISION,
        "测试日期": date_token(task.date_value),
        "测试时间": date_token(task.date_value),
        "测试人员": task.tester,
        "审核人": report_reviewer(task),
        "文件编号": file_no,
        "测试用例编号": file_no,
        "模块名": first_module_subtask_name(task),
    }
    return mapping.get(label)


def update_sheet_header_fields(ws: Any, task: TaskContext, file_no: str) -> None:
    table_header_row = None
    search_limit = min(ws.max_row, 15)
    for row in range(1, search_limit + 1):
        for col in range(1, min(ws.max_column, 20) + 1):
            if normalize_text(ws.cell(row, col).value) == "序号":
                table_header_row = row
                break
        if table_header_row is not None:
            break
    max_row = min((table_header_row - 1) if table_header_row else ws.max_row, 12)
    max_col = min(ws.max_column, 20)
    for row in range(1, max_row + 1):
        for col in range(1, max_col + 1):
            label = normalize_text(ws.cell(row, col).value)
            if not label:
                continue
            value = sheet_header_value_for_label(label, task, file_no)
            if value in {None, ""}:
                continue
            merged_bounds = merged_range_bounds_for_cell(ws, row, col)
            next_col = (merged_bounds[2] + 1) if merged_bounds else (col + 1)
            if next_col > ws.max_column:
                continue
            target = resolve_target_cell(ws, f"{get_column_letter(next_col)}{row}")
            ws[target] = value


def update_integration_outline(ws: Any, task: TaskContext, file_no: str) -> None:
    items = [item for item in task.subtasks if normalize_text(item.name)]
    if not items:
        return
    base_start_row = 8
    total_row = next(
        (row for row in range(base_start_row, ws.max_row + 1) if normalize_text(ws.cell(row, 1).value) == "总计"),
        None,
    )
    note_row = next(
        (row for row in range(base_start_row, ws.max_row + 1) if "注：" in normalize_text(ws.cell(row, 1).value)),
        None,
    )
    if note_row is None:
        return

    has_total_row = total_row is not None and total_row < note_row
    total_text = ws.cell(total_row, 1).value if has_total_row else "总计"
    note_text = ws.cell(note_row, 1).value or '注:“√”表示需要测试'
    current_rows = max(0, (total_row if has_total_row else note_row) - base_start_row)
    required_rows = len(items)
    sample_row = base_start_row

    if required_rows > current_rows:
        insert_at = total_row if has_total_row else note_row
        ws.insert_rows(insert_at, required_rows - current_rows)
        for row in range(insert_at, insert_at + required_rows - current_rows):
            copy_row_style(ws, sample_row, row)
    elif required_rows < current_rows:
        ws.delete_rows(base_start_row + required_rows, current_rows - required_rows)

    total_row = base_start_row + required_rows if has_total_row else None
    note_row = (total_row + 1) if has_total_row else (base_start_row + required_rows)

    for merged_range in list(ws.merged_cells.ranges):
        min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
        if min_row >= base_start_row and max_row <= note_row:
            ws.unmerge_cells(str(merged_range))
    for merged_range in list(ws.merged_cells.ranges):
        min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
        if (
            max_row >= base_start_row
            and (
                (total_row is not None and min_row <= total_row <= max_row)
                or min_row <= note_row <= max_row
            )
        ):
            ws.unmerge_cells(str(merged_range))

    for row in range(base_start_row, base_start_row + required_rows):
        for col in range(1, 8):
            ws.cell(row, col).value = None
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=4)

    if total_row is not None:
        ws.cell(total_row, 1).value = total_text
    ws.cell(note_row, 1).value = note_text
    if total_row is not None:
        ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=4)
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=7)
    reset_outline_result_validation(ws, base_start_row, base_start_row + required_rows - 1)
    reset_outline_result_conditional_formatting(ws, base_start_row, base_start_row + required_rows - 1)

    for index, item in enumerate(items, start=base_start_row):
        for col in range(1, 8):
            sample = ws.cell(base_start_row, col)
            target = ws.cell(index, col)
            if sample.has_style:
                target.font = copy(sample.font)
                target.fill = copy(sample.fill)
                target.border = copy(sample.border)
                target.alignment = copy(sample.alignment)
                target.number_format = copy(sample.number_format)
                target.protection = copy(sample.protection)
        ws.cell(index, 1).value = index - base_start_row + 1
        ws.cell(index, 2).value = build_file_no(task.actual_model or task.product_model, index - base_start_row + 1)
        ws.cell(index, 3).value = item.name
        ws.cell(index, 5).value = "√"
        status_text = integration_outline_result_text(item.status)
        ws.cell(index, 6).value = status_text
        apply_result_visual_state(ws.cell(index, 6), status_text)
        ws.cell(index, 7).value = None


def parse_issue_id(url: str) -> str | None:
    match = re.search(r"/browse/([^/?#]+)", url)
    if match:
        return match.group(1)
    return None


def extract_browse_url_from_jql(jira_url: str) -> str:
    """从JQL查询URL中提取第一个issue的browse URL"""
    jql = parse_jql_from_jira_url(jira_url)
    if not jql:
        return jira_url
    
    # 尝试从 "key in (ID1,ID2,...)" 中提取ID
    match = re.search(r'key\s+in\s*\(\s*([^)]+)\s*\)', jql)
    if match:
        ids = [id.strip() for id in match.group(1).split(',')]
        if ids:
            return f"{JIRA_BASE_URL}/browse/{ids[0]}"
    
    # 尝试从 "key = ID" 中提取ID
    match = re.search(r'key\s*=\s*(\S+)', jql)
    if match:
        return f"{JIRA_BASE_URL}/browse/{match.group(1)}"
    
    return jira_url


def issue_items_from_task(task: TaskContext) -> list[IssueItem]:
    if not is_fail_like(task.result):
        return []
    jira_url = normalize_text(task.jira_url)
    if task.test_post == "压力测试" and jira_url:
        final_url = canonicalize_jira_url(jira_url)
        return [IssueItem(url=final_url, issue_id=parse_issue_id(final_url), remark="")]
    if task.issues:
        return sorted(task.issues, key=lambda item: normalize_text(item.created_at) or normalize_text(item.issue_id) or item.url)
    if jira_url:
        if parse_jql_from_jira_url(jira_url):
            browse_url = extract_browse_url_from_jql(jira_url)
            return [IssueItem(url=browse_url, issue_id=None, remark="")]
        return [IssueItem(url=jira_url, issue_id=parse_issue_id(jira_url), remark="")]
    return []


def write_single_issue_url_sheet(ws: Any, task: TaskContext, *, missing_message: str) -> None:
    clear_issue_rows(ws)
    if not is_fail_like(task.result):
        return
    final_url = aggregate_issue_url(task)
    if not final_url:
        raise RuleError(missing_message)
    columns = find_issue_sheet_columns(ws)
    type_col = columns.get("type", 2)
    level_col = columns.get("level", 3)
    description_col = columns.get("description", 4)
    issue_id_col = columns.get("issue_id")
    # 备注列回退不能撞上已占用的列：3 列布局的模版里 ws.max_column==description_col，
    # 早期版本会把刚写进描述列的 URL 值又清空（hyperlink 残留 → 单元格“显示空白但可点击”）。
    known_cols = {1, type_col, level_col, description_col}
    if issue_id_col:
        known_cols.add(issue_id_col)
    remark_col = columns.get("remark")
    if remark_col in known_cols:
        remark_col = None
    ws.cell(3, 1).value = 1
    ws.cell(3, type_col).value = "缺陷"
    ws.cell(3, level_col).value = "B"
    ws.cell(3, description_col).value = final_url
    ws.cell(3, description_col).hyperlink = final_url
    if issue_id_col:
        ws.cell(3, issue_id_col).value = None
    if remark_col:
        ws.cell(3, remark_col).value = None


def clear_issue_rows(ws: Any, start_row: int = 3) -> None:
    for row in range(start_row, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            ws.cell(row, col).value = None
            # 历史模版的问题描述常自带 Jira 超链接，只清值会留下“幽灵链接”
            ws.cell(row, col).hyperlink = None


def find_issue_sheet_columns(ws: Any) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for col in range(1, ws.max_column + 1):
        header = normalize_text(ws.cell(2, col).value)
        if not header:
            continue
        if "问题类型" in header and "type" not in mapping:
            mapping["type"] = col
        elif "缺陷等级" in header or "等级" in header:
            mapping["level"] = col
        elif "问题描述" in header or "jira" in header.casefold() or "链接" in header:
            mapping["description"] = col
        elif "问题ID" in header or "缺陷ID" in header or "jira id" in header.casefold():
            mapping["issue_id"] = col
        elif "备注" in header:
            mapping["remark"] = col
    return mapping


def write_issue_sheet(ws: Any, task: TaskContext) -> None:
    clear_issue_rows(ws)
    items = issue_items_from_task(task)
    columns = find_issue_sheet_columns(ws)
    type_col = columns.get("type", 2)
    level_col = columns.get("level", 3)
    description_col = columns.get("description", 4)
    issue_id_col = columns.get("issue_id")
    remark_col = columns.get("remark", 5 if ws.max_column >= 5 else ws.max_column)
    for index, item in enumerate(items, start=3):
        if index > ws.max_row:
            ws.insert_rows(index, 1)
            copy_row_style(ws, max(3, index - 1), index)
        ws.cell(index, 1).value = index - 2
        ws.cell(index, type_col).value = item.issue_type
        ws.cell(index, level_col).value = item.level
        ws.cell(index, description_col).value = item.url
        ws.cell(index, description_col).hyperlink = item.url
        if issue_id_col:
            ws.cell(index, issue_id_col).value = item.issue_id
        if remark_col:
            ws.cell(index, remark_col).value = None


def jira_search_url_for_jql(jql: str) -> str:
    return f"{JIRA_BASE_URL}/issues/?jql={quote(normalize_text(jql), safe='(),')}"


def aggregate_issue_url(task: TaskContext) -> str:
    bug_keys = parse_bug_keys(task.bug_links)
    bug_links = ""
    if isinstance(task.bug_links, list):
        bug_links = normalize_text(task.bug_links[0]) if task.bug_links else ""
    else:
        bug_links = normalize_text(task.bug_links)

    # 问题清单按 skill 使用当前任务"缺陷详情 -> 跳转"的聚合链接，不降级成首个 browse 链接。
    if bug_links:
        if bug_links.startswith("http://") or bug_links.startswith("https://"):
            jql = parse_jql_from_jira_url(bug_links)
            if jql and parse_bug_keys(jql):
                return jira_search_url_for_jql(jql)
            return bug_links
        if bug_keys:
            return jira_search_url_for_jql(f"key in ({','.join(bug_keys)})")

    issue_ids = sorted(
        {
            normalize_text(item.issue_id) or parse_issue_id(item.url)
            for item in task.issues
            if normalize_text(item.issue_id) or parse_issue_id(item.url)
        }
    )
    if issue_ids:
        return jira_search_url_for_jql(f"key in ({','.join(issue_ids)})")

    jira_url = normalize_text(task.jira_url)
    if jira_url:
        jql = parse_jql_from_jira_url(jira_url)
        if jql and parse_bug_keys(jql):
            return jira_search_url_for_jql(jql)
        if jql:
            return canonicalize_jira_url(jira_url)
        return jira_url
    return ""


def write_trial_issue_url_sheet(ws: Any, task: TaskContext) -> None:
    write_single_issue_url_sheet(
        ws,
        task,
        missing_message="试产 FAIL / 测试中断 / 测试终止 场景缺少缺陷详情跳转 URL",
    )


def copy_row_style(ws: Any, source_row: int, target_row: int) -> None:
    for col in range(1, ws.max_column + 1):
        source = ws.cell(source_row, col)
        target = ws.cell(target_row, col)
        if source.has_style:
            target.font = copy(source.font)
            target.fill = copy(source.fill)
            target.border = copy(source.border)
            target.alignment = copy(source.alignment)
            target.number_format = copy(source.number_format)
            target.protection = copy(source.protection)
    ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height
    ws.row_dimensions[target_row].hidden = ws.row_dimensions[source_row].hidden


def reset_outline_result_validation(ws: Any, start_row: int, end_row: int) -> None:
    target_sqref = f"F{start_row}:F{end_row}"
    preserved: list[Any] = []
    formula1 = OUTLINE_RESULT_FORMULA
    for dv in ws.data_validations.dataValidation:
        sqref_text = str(dv.sqref)
        if dv.type == "list" and "F8" in sqref_text and "G3" not in sqref_text:
            continue
        preserved.append(dv)

    ws.data_validations.dataValidation = preserved
    result_dv = DataValidation(
        type="list",
        formula1=formula1,
        allow_blank=True,
    )
    ws.add_data_validation(result_dv)
    result_dv.add(target_sqref)


def ensure_outline_fixed_result_validation(ws: Any) -> None:
    targets = ("G3:G5", "F8")
    preserved: list[Any] = []
    for dv in ws.data_validations.dataValidation:
        sqref_text = str(dv.sqref)
        if dv.type == "list" and any(target in sqref_text for target in targets):
            continue
        preserved.append(dv)
    ws.data_validations.dataValidation = preserved

    for target_sqref in targets:
        result_dv = DataValidation(type="list", formula1=OUTLINE_RESULT_FORMULA, allow_blank=True)
        ws.add_data_validation(result_dv)
        result_dv.add(target_sqref)


def reset_outline_result_conditional_formatting(ws: Any, start_row: int, end_row: int) -> None:
    target_sqref = f"F{start_row}:F{end_row}"
    source_rules: list[Any] = []
    preserved: dict[Any, list[Any]] = {}
    overall_rules: list[Any] = []

    for key, rules in ws.conditional_formatting._cf_rules.items():
        sqref_text = str(key.sqref)
        if "F8" in sqref_text:
            source_rules.extend(copy(rule) for rule in rules)
            if "G3" in sqref_text:
                overall_rules.extend(copy(rule) for rule in rules)
        else:
            preserved[key] = [copy(rule) for rule in rules]

    ws.conditional_formatting._cf_rules.clear()
    for key, rules in preserved.items():
        for rule in rules:
            ws.conditional_formatting.add(str(key.sqref), rule)
    for rule in overall_rules:
        ws.conditional_formatting.add("G3:G5", rule)

    if source_rules:
        for rule in source_rules:
            ws.conditional_formatting.add(target_sqref, rule)


def clear_execution_columns(
    ws: Any,
    *,
    start_row: int,
    data_col: int,
    result_col: int,
) -> None:
    for row in range(start_row, ws.max_row + 1):
        title = normalize_text(ws.cell(row, 4).value) if ws.max_column >= 4 else ""
        if not title and not normalize_text(ws.cell(row, 1).value):
            continue
        if data_col <= ws.max_column:
            set_cell_value(ws, row, data_col, None)
        if result_col <= ws.max_column:
            set_cell_value(ws, row, result_col, None)


def sanitize_pid_case_sheet(ws: Any) -> None:
    # PID 明细页没有从 PTC 到用例行的精确映射时，不能整页灌写通过/失败。
    clear_execution_columns(ws, start_row=7, data_col=9, result_col=10)


def is_ntxxnd_model(task: TaskContext) -> bool:
    """检测是否为 NTXXND 机型（从任务名称或产品型号中识别）。"""
    text = f"{task.task_name} {task.product_model} {task.actual_model or ''}".upper()
    return "NTXXND" in text or bool(re.search(r"\bNT\d{2,3}ND\b", text))


# NTXXND 机型不支持的测试用例关键词（测试标题/测试项中包含这些关键词的行标记为 N/A）
NTXXND_UNSUPPORTED_KEYWORDS = (
    "热点",
    "hotspot",
    "edid",
    "edid_checksum",
    "edid 版本",
    "monitor name",
    "显示器名称",
)


def apply_ntxxnd_na_override(ws: Any, task: TaskContext) -> None:
    """NTXXND 机型特殊处理：将不支持的测试用例标记为 N/A。"""
    if not is_ntxxnd_model(task):
        return
    header_row, result_col = find_case_sheet_layout(ws)
    if header_row is None or result_col is None:
        return
    allowed_values = allowed_result_values_for_column(ws, result_col)
    # 从允许值中查找 N/A 对应的文本（可能是 "N/A"、"不支持" 等）
    na_candidates = ("N/A", "n/a", "不支持", "未测试")
    na_token = None
    for candidate in na_candidates:
        if candidate in allowed_values:
            na_token = candidate
            break
    if na_token is None:
        na_token = na_candidates[0]
    na_fill = RESULT_FILL_MAP.get("N/A")
    na_font_color = RESULT_FONT_COLOR_MAP.get("N/A")

    for row in range(header_row + 1, ws.max_row + 1):
        # 检查该行是否有测试用例内容
        row_text = " ".join(
            normalize_text(ws.cell(row, col).value)
            for col in range(1, result_col)
            if normalize_text(ws.cell(row, col).value)
        )
        if not row_text:
            continue
        # 如果包含 NTXXND 不支持的关键词，标记为 N/A
        if any(kw in row_text.casefold() for kw in NTXXND_UNSUPPORTED_KEYWORDS):
            target = set_cell_value(ws, row, result_col, na_token)
            if na_fill is not None:
                target.fill = copy(na_fill)
            if na_font_color:
                font = copy(target.font)
                font.color = na_font_color
                target.font = font


def is_ehxxvq_model(task: TaskContext) -> bool:
    """检测是否为 EHXXVQ 机型（EH65/75/86VQ 均定义为 EHXXVQ）。"""
    text = f"{task.task_name} {task.product_model} {task.actual_model or ''}".upper()
    return "EHXXVQ" in text or bool(re.search(r"\bEH\d{2,3}VQ\b", text))


def is_ntxxvb_model(task: TaskContext) -> bool:
    """检测是否为 NTXXVB 机型（NT43/50/55/65/75/86VB 均定义为 NTXXVB）。"""
    text = f"{task.task_name} {task.product_model} {task.actual_model or ''}".upper()
    return "NTXXVB" in text or bool(re.search(r"\bNT\d{2,3}VB\b", text))


def _region_file_result_token(ws: Any, result_col: int, token: str) -> str:
    """从结果列的允许值中找到最匹配的 token 文本。"""
    allowed = allowed_result_values_for_column(ws, result_col)
    if token in allowed:
        return token
    lower_allowed = {v.lower(): v for v in allowed}
    if token.lower() in lower_allowed:
        return lower_allowed[token.lower()]
    return token


def apply_region_file_model_exclusion(ws: Any, task: TaskContext) -> None:
    """区域文件测试互斥规则：EHXXVQ 和 NTXXVB 的测试项不能互相输出 PASS。

    - 当任务为 EHXXVQ 时：NTXXVB 测试项标记为"不支持"
    - 当任务为 NTXXVB 时：EHXXVQ 测试项标记为"未测试"
    """
    is_eh = is_ehxxvq_model(task)
    is_nt = is_ntxxvb_model(task)
    if not (is_eh or is_nt):
        return

    header_row, result_col = find_case_sheet_layout(ws)
    if header_row is None or result_col is None:
        return

    # 确定互斥标记：EHXXVQ 任务→NTXXVB 行标"不支持"；NTXXVB 任务→EHXXVQ 行标"未测试"
    if is_eh:
        exclude_keyword = "ntxxvb"
        override_token = _region_file_result_token(ws, result_col, "不支持")
        override_fill = RESULT_FILL_MAP.get("不支持")
        override_font_color = RESULT_FONT_COLOR_MAP.get("不支持")
    else:
        exclude_keyword = "ehxxvq"
        override_token = _region_file_result_token(ws, result_col, "未测试")
        override_fill = RESULT_FILL_MAP.get("未测试")
        override_font_color = RESULT_FONT_COLOR_MAP.get("未测试")

    for row in range(header_row + 1, ws.max_row + 1):
        row_text = " ".join(
            normalize_text(ws.cell(row, col).value)
            for col in range(1, result_col)
            if normalize_text(ws.cell(row, col).value)
        )
        if not row_text:
            continue
        if exclude_keyword not in row_text.casefold():
            continue
        target = set_cell_value(ws, row, result_col, override_token)
        if override_fill is not None:
            target.fill = copy(override_fill)
        if override_font_color:
            font = copy(target.font)
            font.color = override_font_color
            target.font = font


def overall_case_result_text(task_result: str) -> str:
    return normalize_status_for_cell(task_result)


def case_result_token(value: str, allowed_values: list[str] | None = None) -> str:
    normalized = normalize_result(value)
    allowed = {item.strip() for item in (allowed_values or []) if item and item.strip()}
    if allowed:
        if normalized in allowed:
            return normalized
        capitalized = normalized.capitalize()
        if capitalized in allowed:
            return capitalized
        localized_map = {
            "PASS": "测试通过",
            "FAIL": "测试失败",
            "测试中断": "未测试",
            "测试终止": "未测试",
        }
        localized = localized_map.get(normalized)
        if localized in allowed:
            return localized
    return normalized


def find_case_sheet_layout(ws: Any) -> tuple[int | None, int | None]:
    fallback: tuple[int | None, int | None] = (None, None)
    for row in range(1, min(ws.max_row, 20) + 1):
        for col in range(1, ws.max_column + 1):
            header = normalize_text(ws.cell(row, col).value)
            if header == "测试结果":
                return row, col
            if header == "实际结果" and fallback == (None, None):
                fallback = (row, col)
    return fallback


def allowed_result_values_for_column(ws: Any, result_col: int) -> list[str]:
    col_letter = get_column_letter(result_col)
    values: list[str] = []
    seen: set[str] = set()
    for dv in ws.data_validations.dataValidation:
        sqref_text = str(dv.sqref)
        if col_letter not in sqref_text:
            continue
        formula = normalize_text(getattr(dv, "formula1", ""))
        if not (formula.startswith('"') and formula.endswith('"')):
            continue
        for item in formula.strip('"').split(","):
            token = normalize_text(item)
            if token and token not in seen:
                seen.add(token)
                values.append(token)
    if not values:
        localized_values = ("测试通过", "测试失败", "未测试", "不支持")
        for row in range(1, min(ws.max_row, 10) + 1):
            for col in range(result_col, min(ws.max_column, result_col + 3) + 1):
                token = normalize_text(ws.cell(row, col).value)
                if token in localized_values and token not in seen:
                    seen.add(token)
                    values.append(token)
    if not values:
        return list(CASE_RESULT_OPTIONS)
    return values


def iter_case_data_rows(ws: Any, header_row: int, result_col: int) -> list[int]:
    rows: list[int] = []
    for row in range(header_row + 1, ws.max_row + 1):
        has_case_content = any(
            normalize_text(ws.cell(row, col).value)
            for col in range(1, result_col)
        )
        if has_case_content:
            rows.append(row)
    return rows


def contiguous_ranges(rows: list[int], col_letter: str) -> list[str]:
    if not rows:
        return []
    ranges: list[str] = []
    start = prev = rows[0]
    for row in rows[1:]:
        if row == prev + 1:
            prev = row
            continue
        ranges.append(f"{col_letter}{start}:{col_letter}{prev}" if start != prev else f"{col_letter}{start}")
        start = prev = row
    ranges.append(f"{col_letter}{start}:{col_letter}{prev}" if start != prev else f"{col_letter}{start}")
    return ranges


def ensure_case_sheet_result_validation(
    ws: Any,
    *,
    header_row: int,
    result_col: int,
    formula1: str = CASE_RESULT_FORMULA,
) -> None:
    col_letter = get_column_letter(result_col)
    target_rows = iter_case_data_rows(ws, header_row, result_col)
    if not target_rows:
        return

    preserved: list[Any] = []
    for dv in ws.data_validations.dataValidation:
        sqref_text = str(dv.sqref)
        if dv.type == "list" and col_letter in sqref_text:
            continue
        preserved.append(dv)
    ws.data_validations.dataValidation = preserved

    result_dv = DataValidation(type="list", formula1=formula1, allow_blank=True)
    ws.add_data_validation(result_dv)
    for target_sqref in contiguous_ranges(target_rows, col_letter):
        result_dv.add(target_sqref)


def result_validation_formula(values: list[str]) -> str:
    cleaned = [normalize_text(item) for item in values if normalize_text(item)]
    return '"' + ",".join(cleaned or list(CASE_RESULT_OPTIONS)) + '"'


def apply_result_visual_state(cell: Any, value: str | None) -> None:
    token = normalize_text(value)
    if not token:
        return
    key = token.upper() if token.upper() == "TODO" else token
    fill = RESULT_FILL_MAP.get(key)
    font_color = RESULT_FONT_COLOR_MAP.get(key)
    if fill is not None:
        cell.fill = copy(fill)
    if font_color:
        font = copy(cell.font)
        font.color = font_color
        font.bold = True
        cell.font = font


def ensure_case_sheet_result_conditional_formatting(
    ws: Any,
    *,
    header_row: int,
    result_col: int,
) -> None:
    target_rows = iter_case_data_rows(ws, header_row, result_col)
    if not target_rows:
        return
    target_sqref = " ".join(contiguous_ranges(target_rows, get_column_letter(result_col)))
    preserved: dict[Any, list[Any]] = {}
    for key, rules in ws.conditional_formatting._cf_rules.items():
        keep_rules = True
        for single_range in str(key.sqref).split():
            try:
                min_col, _, max_col, _ = range_boundaries(single_range)
            except ValueError:
                continue
            if min_col == result_col and max_col == result_col:
                keep_rules = False
                break
        if keep_rules:
            preserved[key] = [copy(rule) for rule in rules]

    ws.conditional_formatting._cf_rules.clear()
    for key, rules in preserved.items():
        for rule in rules:
            ws.conditional_formatting.add(str(key.sqref), rule)

    for token in (*CASE_RESULT_OPTIONS, "测试通过", "测试失败", "未测试", "不支持"):
        key = token.upper() if token.upper() == "TODO" else token
        ws.conditional_formatting.add(
            target_sqref,
            CellIsRule(
                operator="equal",
                formula=[f'"{token}"'],
                fill=copy(RESULT_FILL_MAP[key]),
                font=Font(color=RESULT_FONT_COLOR_MAP[key], bold=True),
            ),
        )


def apply_overall_result_to_case_sheet(ws: Any, task: TaskContext) -> None:
    header_row, result_col = find_case_sheet_layout(ws)
    if header_row is None or result_col is None:
        return

    allowed_values = allowed_result_values_for_column(ws, result_col)
    result_text = case_result_token(task.result, allowed_values)
    for row in iter_case_data_rows(ws, header_row, result_col):
        target = set_cell_value(ws, row, result_col, result_text)
        apply_result_visual_state(target, result_text)
    ensure_case_sheet_result_validation(
        ws,
        header_row=header_row,
        result_col=result_col,
        formula1=result_validation_formula(allowed_values),
    )
    ensure_case_sheet_result_conditional_formatting(ws, header_row=header_row, result_col=result_col)


def apply_named_result_to_case_sheet(ws: Any, result_value: str) -> None:
    header_row, result_col = find_case_sheet_layout(ws)
    if header_row is None or result_col is None:
        return

    allowed_values = allowed_result_values_for_column(ws, result_col)
    result_text = case_result_token(result_value, allowed_values)
    for row in iter_case_data_rows(ws, header_row, result_col):
        target = set_cell_value(ws, row, result_col, result_text)
        apply_result_visual_state(target, result_text)
    ensure_case_sheet_result_validation(
        ws,
        header_row=header_row,
        result_col=result_col,
        formula1=result_validation_formula(allowed_values),
    )
    ensure_case_sheet_result_conditional_formatting(ws, header_row=header_row, result_col=result_col)


def apply_row_level_results_to_case_sheet(
    ws: Any,
    *,
    default_result: str | None,
    row_results: dict[int, str],
) -> None:
    header_row, result_col = find_case_sheet_layout(ws)
    if header_row is None or result_col is None:
        return
    allowed_values = allowed_result_values_for_column(ws, result_col)
    for row in iter_case_data_rows(ws, header_row, result_col):
        value = row_results.get(row, default_result)
        if value is None:
            continue
        result_text = case_result_token(value, allowed_values)
        target = set_cell_value(ws, row, result_col, result_text)
        apply_result_visual_state(target, result_text)
    ensure_case_sheet_result_validation(
        ws,
        header_row=header_row,
        result_col=result_col,
        formula1=result_validation_formula(allowed_values),
    )
    ensure_case_sheet_result_conditional_formatting(ws, header_row=header_row, result_col=result_col)


def category_result(task: TaskContext, keywords: tuple[str, ...]) -> str | None:
    matched = [item.status for item in task.subtasks if contains_any_keyword(item.name, keywords)]
    if not matched:
        return None
    return worst_result(matched)


def integration_sheet_result(task: TaskContext, sheet_title: str) -> str | None:
    title = sheet_title.strip()
    if (
        title in {"DQE测试用例", "VSQA验货测试用例", "试产软件测试", "试产测试", "软件测试"}
        or "软件测试用例" in title
        or "试产测试用例" in title
        or "试产软件测试" in title
        or "验货测试用例" in title
        or ("试产" in title and "测试用例" in title)
        or ("试产" in title and "测试" in title and "大纲" not in title and "问题" not in title)
    ):
        return category_result(task, TRIAL_KEYWORDS)
    if "PC模块测试" in title or "高频画面" in title:
        return category_result(task, MODULE_KEYWORDS)
    if "生产指南" in title:
        return category_result(task, GUIDE_KEYWORDS)
    if "PROJECT ID" in title.upper() or "PROJECTID" in title.upper():
        return category_result(task, PROJECT_ID_KEYWORDS)
    if "区域" in title and "测试用例" in title:
        return category_result(task, REGION_FILE_KEYWORDS)
    if title == "测试用例":
        return category_result(task, PID_KEYWORDS)
    return None


def case_row_search_text(ws: Any, row: int, result_col: int) -> str:
    parts = [
        normalize_text(ws.cell(row, col).value)
        for col in range(1, result_col)
        if normalize_text(ws.cell(row, col).value)
    ]
    return normalize_match_text(" ".join(parts))


def case_row_title_text(ws: Any, row: int, result_col: int) -> str:
    """只取用例标题列（col 4）的文本，用于 Jira 映射时减少步骤文本带来的泛词误匹配。"""
    title = normalize_text(ws.cell(row, 4).value) if ws.max_column >= 4 else ""
    # 补充 col 2-3（文件编号、测试类别）以提供更多上下文
    extra = " ".join(
        normalize_text(ws.cell(row, col).value)
        for col in range(2, min(4, result_col))
        if normalize_text(ws.cell(row, col).value)
    )
    return normalize_match_text(f"{title} {extra}".strip())


def issue_search_text(issue: IssueItem) -> str:
    summary = normalize_text(issue.summary)
    if summary:
        # Jira 主题常带完整任务名前缀，先去掉 `【...】` 包裹的计划信息，保留真实异常描述。
        previous = None
        while previous != summary:
            previous = summary
            summary = re.sub(r"【[^【】]*】", " ", summary)
        summary = re.sub(r"^[^】]*】", " ", summary)
        summary = re.sub(r"\s+", " ", summary).strip()
    # 集成测试映射必须以 Jira 真实主题/摘要为准，不能拿任务名或描述做兜底猜测。
    return normalize_match_text(summary)


def task_issue_search_texts(task: TaskContext) -> list[str]:
    texts: list[str] = []
    seen: set[str] = set()

    for issue in task.issues:
        text = issue_search_text(issue)
        if text and text not in seen:
            seen.add(text)
            texts.append(text)
    return texts


def task_issue_filter_tokens(task: TaskContext) -> list[str]:
    seen: set[str] = set()
    tokens: list[str] = []

    def add(value: str | None) -> None:
        token = normalize_match_text(value)
        raw = normalize_text(value)
        if not token or token in seen:
            return
        if is_placeholder_model(raw):
            return
        seen.add(token)
        tokens.append(token)

    add(task.actual_model)
    add(task.product_model)

    for segment in re.findall(r"【([^】]+)】", task.task_name):
        raw = normalize_text(segment)
        token = normalize_match_text(raw)
        if not token or token in seen:
            continue
        if (
            ("-" in raw or "_" in raw)
            and re.search(r"[A-Za-z]", raw)
            and re.search(r"\d", raw)
        ):
            seen.add(token)
            tokens.append(token)
    return tokens


def issue_matches_current_task(issue: IssueItem, task: TaskContext) -> bool:
    raw_summary = normalize_text(issue.summary)
    raw_description = normalize_text(issue.description)
    if task.test_post == "集成测试" and "兼容性测试" in raw_summary:
        return False
    if task.test_post == "兼容性测试" and any(keyword in raw_summary for keyword in ("集成测试", "集成+压力测试", "压力测试")):
        return False
    if task.test_post == "压力测试" and "兼容性测试" in raw_summary and "压力测试" not in raw_summary:
        return False

    summary_text = normalize_match_text(" ".join([raw_summary, raw_description]))
    if not summary_text:
        return False

    model_tokens = task_issue_filter_tokens(task)
    if not model_tokens:
        return True
    return any(token in summary_text for token in model_tokens)


ISSUE_WEIGHTED_ALIASES: list[tuple[int, tuple[str, ...]]] = [
    (12, ("edid", "版本标识", "monitorname")),
    (6, ("版本信息", "软件版本")),
    (2, ("softwareinformation", "软件信息")),
    (8, ("遥控器", "remote")),
    (8, ("rs232", "串口")),
    (8, ("网口", "lanin", "lanout", "rj45", "一网通")),
    (8, ("wifi", "wi-fi", "无线网")),
    (8, ("蓝牙", "bluetooth")),
    (8, ("白平衡", "whitebalance")),
    (8, ("批注", "writeaway")),
    (8, ("触摸", "touch")),
    (8, ("logo", "开机logo")),
    (8, ("升级", "ota", "upgrade")),
    (10, ("cec", "透传", "hdmiwithonewire", "onewire")),
    (12, ("ssp",)),
    (8, ("传屏", "传屏器", "屏幕投射")),
    (8, ("投屏", "投屏器")),
    (6, ("benq",)),
    (8, ("不出图", "无画面", "无图", "不显示", "黑屏")),
    (4, ("dvd",)),
    (2, ("开关机", "重启", "reboot")),
    (2, ("vga",)),
    (6, ("typea", "type-a", "type_a")),
    (2, ("typec", "type-c", "usbc", "usb-c")),
    (2, ("hdmi2",)),
    (2, ("hdmi3",)),
    (6, ("hdmi",)),  # 提高权重：从 1 → 6，HDMI 是具体接口类型，不应太泛
    (10, ("色温", "colortemperature", "colortemperate")),
    (8, ("暖色", "warm", "warn")),
    (8, ("冷色", "cool")),
    (6, ("亮度", "brightness", "backlight")),
    (6, ("对比度", "contrast")),
    (6, ("音量", "volume")),
    (6, ("静音", "mute")),
    (6, ("分辨率", "resolution")),
    (6, ("待机", "standby")),
    (6, ("功耗", "powerconsumption")),
    # 去掉泛词 "信号源/source/input"——"input" 在英文步骤描述中太常见
    # (6, ("信号源", "source", "input")),
    (6, ("信号源",)),
    (6, ("osd", "osd菜单")),
    # 2026-09-03 TP040 踩坑补齐：多窗口/高亮/3D LUT/视频播放类缺陷此前零覆盖，全被 hdmi/osd 裸词误映射
    (8, ("多窗口", "multiwindow", "multi_window")),
    (6, ("高亮",)),
    (8, ("3dlut", "3d_lut")),
    (6, ("视频播放", "播放器", "player")),
    (6, ("定时", "timer", "关机定时", "sleeptimer")),
    (6, ("lan", "网络", "network")),
    (6, ("usb", "u盘")),
    (6, ("音频", "audio", "speaker", "喇叭")),
    (6, ("光感", "lightsensor", "环境光")),
]


def issue_case_match_score(issue_text: str, row_text: str) -> int:
    if not issue_text or not row_text:
        return 0
    score = 0
    for weight, aliases in ISSUE_WEIGHTED_ALIASES:
        if any(alias in issue_text for alias in aliases) and any(alias in row_text for alias in aliases):
            score += weight
    if issue_text in row_text or row_text in issue_text:
        score += 6
    # 系统设置/setting 类缺陷（如端口版本选择）应优先落在“设置”用例行，
    # 而不是被同名接口裸词拉进“功能检查/触摸测试”等平级行（曾致 TP040 HDMI 缺陷误映射 3 行）。
    if score >= 6 and ("设置" in issue_text or "setting" in issue_text) and "设置" in row_text:
        score += 4
    return score


def find_case_sheet_remark_col(ws: Any, header_row: int) -> int | None:
    for col in range(1, ws.max_column + 1):
        if normalize_text(ws.cell(header_row, col).value) == "备注":
            return col
    return None


def build_case_sheet_issue_row_map(ws: Any, task: TaskContext) -> dict[int, list[str]]:
    header_row, result_col = find_case_sheet_layout(ws)
    if header_row is None or result_col is None:
        return {}

    data_rows = iter_case_data_rows(ws, header_row, result_col)
    if not data_rows:
        return {}

    # 用标题文本匹配（不含步骤正文），避免泛词在几百字步骤中大面积误匹配
    row_texts: dict[int, str] = {
        row: case_row_title_text(ws, row, result_col) for row in data_rows
    }

    # 值存 Jira 单号（而非主题文本），供备注列按行精确写入各自的缺陷号
    refs_by_text: dict[str, list[str]] = {}
    for issue in task.issues:
        text = issue_search_text(issue)
        ref = normalize_text(issue.issue_id) or normalize_text(issue.url)
        if text and ref and ref not in refs_by_text.setdefault(text, []):
            refs_by_text[text].append(ref)

    result: dict[int, set[str]] = {}
    for issue_text in refs_by_text:
        scored = [(issue_case_match_score(issue_text, row_texts[row]), row) for row in data_rows]
        scored.sort(key=lambda x: -x[0])
        if not scored or scored[0][0] < 6:
            continue

        # Gap-based filter: keep the top group only when there is a clear score drop-off.
        top_score = scored[0][0]
        cut = 1
        while cut < len(scored) and scored[cut][0] == top_score:
            cut += 1
        while cut < len(scored):
            gap_abs = scored[cut - 1][0] - scored[cut][0]
            gap_rel = gap_abs / max(scored[0][0], 1)
            if gap_abs >= 4 or gap_rel >= 0.25:
                break
            cut += 1
        candidates = [row for sc, row in scored[:cut] if sc >= 6]

        # 硬性上限：单个 Jira 缺陷最多映射到 MAX_ISSUE_ROW_MAPPINGS 行
        if len(candidates) > MAX_ISSUE_ROW_MAPPINGS:
            def _max_alias_weight(row: int) -> int:
                rt = row_texts[row]
                return max(
                    (w for w, aliases in ISSUE_WEIGHTED_ALIASES
                     if any(a in issue_text for a in aliases) and any(a in rt for a in aliases)),
                    default=0,
                )
            candidates.sort(key=lambda r: (-_max_alias_weight(r), r))
            candidates = candidates[:MAX_ISSUE_ROW_MAPPINGS]

        for row in candidates:
            result.setdefault(row, set()).update(refs_by_text[issue_text])

    return {row: sorted(refs) for row, refs in result.items()}


def issue_reference_tokens(task: TaskContext) -> list[str]:
    refs: list[str] = []
    seen: set[str] = set()
    for issue in task.issues:
        value = normalize_text(issue.issue_id) or normalize_text(issue.url)
        if value and value not in seen:
            seen.add(value)
            refs.append(value)
    if not refs and normalize_text(task.jira_url):
        refs.append(normalize_text(task.jira_url))
    return refs


def apply_issue_refs_to_case_sheet(ws: Any, row_map: dict[int, list[str]], task: TaskContext) -> None:
    if not row_map:
        return
    header_row, _ = find_case_sheet_layout(ws)
    if header_row is None:
        return
    remark_col = find_case_sheet_remark_col(ws, header_row)
    if remark_col is None:
        return
    # 按行写入该行实际映射到的 Jira 单号；不能用全任务并集，否则每个 FAIL 行都会挂上全部缺陷（TP040 误映射观感来源之一）。
    for row, refs in row_map.items():
        ref_text = "；".join(refs)
        if not ref_text:
            continue
        current = normalize_text(ws.cell(row, remark_col).value)
        if current:
            if ref_text not in current:
                ws.cell(row, remark_col).value = f"{current}；{ref_text}"
        else:
            ws.cell(row, remark_col).value = ref_text


# 模版多由历史报告转制而来，「实际结果/测试数据/执行方式」列常残留上一次的 PASS/FAIL 等结果值。
# 新报告必须以 PTC 真实状态回写，这些残留一律清空（非结果类的正常数据内容保留，不整列清除）。
_STALE_RESULT_RE = re.compile(
    r"^(?:p\.?a\.?s\.?s\.?|f\.?a\.?i\.?l\.?(?:ed)?|测试通过|测试不通过|不通过|通过|正常|异常|n/?a|nr|—|-|/|√|×|x)$",
    re.IGNORECASE,
)


def _is_stale_result_value(value: object) -> bool:
    text = normalize_text(value)
    return bool(text) and _STALE_RESULT_RE.match(text) is not None


def clear_remark_data_columns(wb: Workbook) -> None:
    for ws in wb.worksheets:
        remark_headers: list[tuple[int, int]] = []
        result_headers: list[tuple[int, int]] = []
        for row in ws.iter_rows():
            for cell in row:
                header = normalize_text(cell.value)
                if header == "备注":
                    remark_headers.append((cell.row, cell.column))
                elif header in {"实际结果", "测试数据", "执行方式"}:
                    result_headers.append((cell.row, cell.column))
        for header_row, col in remark_headers:
            for row in range(header_row + 1, ws.max_row + 1):
                cell = ws.cell(row, col)
                if isinstance(cell, MergedCell):
                    continue
                cell.value = None
                cell.hyperlink = None
        for header_row, col in result_headers:
            for row in range(header_row + 1, ws.max_row + 1):
                cell = ws.cell(row, col)
                if isinstance(cell, MergedCell):
                    continue
                if _is_stale_result_value(cell.value):
                    cell.value = None
                    cell.hyperlink = None


def detect_size_token(task: TaskContext) -> str | None:
    candidates = [task.actual_model or "", task.product_model, task.task_name]
    for source in candidates:
        for token in sorted(SUPPORTED_SIZES, key=len, reverse=True):
            if re.search(rf"(?<!\d){re.escape(token)}(?!\d)", source):
                return token
    return None


def has_size_differentiation(text: str) -> bool:
    """Check if text uses size-differentiated format like '65:xxx 75:xxx'."""
    pattern = rf"(?<!\d)({'|'.join(sorted(SUPPORTED_SIZES, key=len, reverse=True))})\s*[:：]"
    return bool(re.search(pattern, text))


def detect_line_size_markers(line: str) -> set[str]:
    """Detect size markers in a line — only when followed by ':' or '寸' to avoid false positives like '50次'."""
    markers: set[str] = set()
    for token in SUPPORTED_SIZES:
        if re.search(rf"(?<!\d){re.escape(token)}\s*[:：]", line):
            markers.add(token)
        elif re.search(rf"(?<!\d){re.escape(token)}寸(?!\d)", line):
            markers.add(token)
    return markers


def crop_text_for_size(text: str | None, size_token: str | None) -> str | None:
    if not text or not size_token:
        return text
    text_str = str(text)
    if not has_size_differentiation(text_str):
        return text
    kept: list[str] = []
    for line in text_str.splitlines():
        sizes = detect_line_size_markers(line)
        if not sizes:
            kept.append(line)
            continue
        if size_token not in sizes:
            continue
        if len(sizes) > 1:
            extracted = extract_size_specific_value(line, size_token)
            if extracted:
                kept.append(extracted)
            else:
                kept.append(line)
        else:
            kept.append(line)
    return "\n".join(kept) if kept else text


def extract_note_segment(note: str, start_label: str, stop_labels: tuple[str, ...]) -> str:
    start = note.find(start_label)
    if start < 0:
        return ""
    segment = note[start + len(start_label):]
    stop_positions = [segment.find(label) for label in stop_labels if segment.find(label) >= 0]
    if stop_positions:
        segment = segment[: min(stop_positions)]
    return normalize_text(segment)


def extract_size_specific_value(note: str, size_token: str | None) -> str:
    if not size_token:
        return ""
    match = re.search(
        rf"{re.escape(size_token)}\s*:\s*(.*?)(?=(?:43|50|55|65|75|86|98|105|110)\s*:|软开关机次数|硬开关机次数|次数：|检查项：|$)",
        note,
        flags=re.IGNORECASE,
    )
    if not match:
        return ""
    return normalize_text(match.group(1))


def extract_named_count(note: str, label: str) -> str:
    match = re.search(rf"{re.escape(label)}\s*[:：]?\s*(\d+\s*次)", note, flags=re.IGNORECASE)
    return normalize_text(match.group(1)) if match else ""


def extract_general_count(note: str) -> str:
    match = re.search(r"次数\s*[:：]?\s*(\d+\s*次)", note, flags=re.IGNORECASE)
    return normalize_text(match.group(1)) if match else ""


def extract_check_items(note: str) -> list[str]:
    raw = extract_note_segment(note, "检查项：", ())
    if not raw:
        return []
    parts = re.split(r"\s*(?:\d+\.\s*|[；;、]\s*)", raw)
    return [normalize_text(item) for item in parts if normalize_text(item)]


def extract_channel_from_note(note: str) -> str:
    match = re.search(r"(?:开关机|测试)?通道\s*[:：]\s*([^\n,，;；]+)", note)
    return normalize_text(match.group(1)) if match else ""


def extract_power_count(note: str) -> str:
    match = re.search(r"(?:硬开关机|软开关机|开关机|快速开关机)?\s*次数[^：:\n]*[:：]\s*(\d+\s*次)", note)
    return normalize_text(match.group(1)) if match else ""


_STEP_CHECK_KEYWORDS: dict[str, tuple[str, ...]] = {
    "触摸": ("触摸",),
    "u盘": ("u盘", "usb"),
    "usb": ("u盘", "usb"),
    "录音": ("录音", "录制"),
    "声音": ("录音", "声音", "音色", "播放"),
    "音频": ("录音", "声音", "音色", "播放"),
    "播放": ("播放", "片源"),
    "视频": ("播放", "视频", "片源"),
    "画面": ("画面",),
    "网络": ("网络", "wifi", "有线"),
}


def filter_steps_by_checks(step_text: str | None, expect_text: str | None, checks: list[str]) -> tuple[str | None, str | None]:
    if not checks or not step_text:
        return step_text, expect_text
    relevant_keywords: set[str] = set()
    for check in checks:
        check_lower = check.casefold()
        for key, kws in _STEP_CHECK_KEYWORDS.items():
            if key in check_lower:
                relevant_keywords.update(kws)
    lines = step_text.strip().splitlines()
    kept_steps: list[str] = []
    for i, line in enumerate(lines):
        stripped = line.strip()
        if i == 0:
            first_line = line
            if relevant_keywords:
                if "u盘" not in relevant_keywords and "usb" not in relevant_keywords:
                    first_line = re.sub(r"[，,]?\s*并且所有USB端口插入U盘", "", first_line)
                    first_line = re.sub(r"[，,]?\s*所有USB端口插入U盘", "", first_line)
            kept_steps.append(first_line)
            continue
        if "重复进行" in stripped:
            kept_steps.append(line)
            continue
        if not relevant_keywords:
            kept_steps.append(line)
            continue
        line_lower = stripped.casefold()
        if any(kw in line_lower for kw in relevant_keywords):
            kept_steps.append(line)
    for idx, line in enumerate(kept_steps):
        kept_steps[idx] = re.sub(r"^\d+[、.．]\s*", f"{idx + 1}.", line, count=1)
    new_step_text = "\n".join(kept_steps) if kept_steps else step_text
    if not expect_text or not relevant_keywords:
        return new_step_text, expect_text
    expect_lines = expect_text.strip().splitlines()
    kept_expects: list[str] = []
    for line in expect_lines:
        line_lower = line.strip().casefold()
        if any(kw in line_lower for kw in relevant_keywords):
            kept_expects.append(line)
        elif "重点检查" in line_lower:
            kept_expects.append(line)
    for idx, line in enumerate(kept_expects):
        kept_expects[idx] = re.sub(r"^\d+[、.．]\s*", f"{idx + 1}.", line, count=1)
    new_expect_text = "\n".join(kept_expects) if kept_expects else expect_text
    return new_step_text, new_expect_text


def replace_repeat_count(text: str | None, count_text: str) -> str | None:
    if not text or not count_text:
        return text
    return re.sub(r"重复进行\d+次", f"重复进行{count_text}", text)


def parse_switch_channels(channel_string: str) -> list[str]:
    if not channel_string:
        return []
    text = channel_string.strip()
    placeholder = "\x00"
    text = re.sub(r"([Tt]ype)\s*-\s*([a-zA-Z])", rf"\1{placeholder}\2", text)
    parts = re.split(r"-+", text)
    return [p.replace(placeholder, "-").strip() for p in parts if p.strip()]


def rewrite_channel_switch_steps(step_text: str, switch_channels: str, switch_count: str, checks_text: str) -> str:
    new_channels = parse_switch_channels(switch_channels)
    target_channels = new_channels[1:] if len(new_channels) > 1 else new_channels
    if not target_channels:
        target_channels = new_channels

    lines = (step_text or "").strip().splitlines()
    overview_line_idx: int | None = None
    channel_step_data: list[tuple[int, str]] = []

    for i, line in enumerate(lines):
        stripped = line.strip()
        if ("循环切换" in stripped or "OSD" in stripped) and overview_line_idx is None:
            overview_line_idx = i
        elif re.match(r"\d+\.\s*切换", stripped):
            suffix_match = re.search(r"通道(.+)$", stripped)
            suffix = suffix_match.group(1) if suffix_match else "检查USB识别，触摸功能和麦克风功能是否正常"
            channel_step_data.append((i, suffix))

    if overview_line_idx is None or not channel_step_data:
        count_token = switch_count or "1次"
        check_line = f"\n2.每次切换后重点检查：{checks_text}" if checks_text else ""
        return f"1.OSD菜单按如下通道顺序循环切换{count_token}：{switch_channels}{check_line}"

    count_token = switch_count or "1次"
    new_overview = f"1.OSD菜单按如下通道顺序循环切换{count_token}：{switch_channels}"

    new_steps: list[str] = []
    for idx, channel in enumerate(target_channels):
        step_num = idx + 2
        if idx < len(channel_step_data):
            suffix = channel_step_data[idx][1]
        else:
            suffix = channel_step_data[-1][1]
        prefix = "切换" if idx == 0 else "切换到"
        new_steps.append(f"{step_num}.{prefix}{channel}通道{suffix}")

    return "\n".join([new_overview] + new_steps)


def rewrite_pressure_note_by_template(
    row_title: str,
    step_text: str | None,
    expect_text: str | None,
    note: str,
    size_token: str | None,
) -> tuple[str | None, str | None]:
    note = normalize_text(note)
    if not note:
        return step_text, expect_text

    selected_channels = extract_size_specific_value(note, size_token)
    checks = extract_check_items(note)
    checks_text = "、".join(checks)

    if row_title == "硬开关机压测":
        hard_count = extract_named_count(note, "硬开关机次数")
        if not hard_count:
            hard_count = extract_power_count(note)
        channels = selected_channels or extract_channel_from_note(note)
        if step_text and channels:
            step_text = re.sub(r"按input键切至.*?通道", f"按input键切至{channels}通道", step_text, count=1)
        step_text = replace_repeat_count(step_text, hard_count)
        if checks:
            step_text, expect_text = filter_steps_by_checks(step_text, expect_text, checks)
        if expect_text and checks_text:
            expect_text = f"{expect_text}\n重点检查：{checks_text}"
        return step_text, expect_text

    if row_title == "软开关机压测":
        soft_count = extract_named_count(note, "软开关机次数")
        if not soft_count:
            soft_count = extract_power_count(note)
        channels = selected_channels or extract_channel_from_note(note)
        if step_text and channels:
            step_text = re.sub(r"1\.\s*整机开机运行状态", f"1.整机切至{channels}通道并保持开机运行状态", step_text, count=1)
        step_text = replace_repeat_count(step_text, soft_count)
        if checks:
            step_text, expect_text = filter_steps_by_checks(step_text, expect_text, checks)
        if expect_text and checks_text:
            expect_text = f"{expect_text}\n重点检查：{checks_text}"
        return step_text, expect_text

    if row_title == "通道切换":
        switch_channels_raw = extract_note_segment(note, "切换通道：", ("次数：", "检查项："))
        switch_channels = extract_size_specific_value(switch_channels_raw, size_token) if size_token and switch_channels_raw else ""
        if not switch_channels:
            switch_channels = extract_size_specific_value(note, size_token)
        if not switch_channels:
            switch_channels = switch_channels_raw
        switch_count = extract_general_count(note)
        if switch_channels:
            step_text = rewrite_channel_switch_steps(step_text or "", switch_channels, switch_count, checks_text)
        if expect_text and checks_text:
            expect_text = f"各通道切换后，{checks_text}均正常。"
        return step_text, expect_text

    if row_title in {"工厂菜单煲机", "前置Typec端口煲机"}:
        hours_match = re.search(rf"{re.escape(row_title.replace('前置Typec端口煲机', '主板Type-c端口接入信号稳定性煲机测试').replace('工厂菜单煲机', '工厂菜单煲机'))}\s*-\s*(\d+\s*H)", note, flags=re.IGNORECASE)
        if hours_match:
            hours_text = normalize_text(hours_match.group(1))
            if step_text:
                step_text = re.sub(r"\d+\s*H", hours_text, step_text)
            if expect_text:
                expect_text = re.sub(r"\d+\s*H", hours_text, expect_text)
        return step_text, expect_text

    return step_text, expect_text


def apply_special_note(step_text: str | None, expect_text: str | None, note: str) -> tuple[str | None, str | None]:
    note = normalize_text(note)
    if not note:
        return step_text, expect_text
    if "步骤:" in note and "预期:" in note:
        step_part, expect_part = note.split("预期:", 1)
        step_text = step_part.split("步骤:", 1)[1].strip()
        expect_text = expect_part.strip()
        return step_text, expect_text
    step_text = f"{step_text}\n{note}" if step_text else note
    return step_text, expect_text


def normalize_match_text(text: str) -> str:
    return re.sub(r"[\s_\-:：()（）/]+", "", text.casefold())


def cell_merge_id(ws: Any, row: int, col: int) -> str | None:
    coordinate = f"{get_column_letter(col)}{row}"
    for merged_range in ws.merged_cells.ranges:
        if coordinate in merged_range:
            return str(merged_range)
    return None


def merged_cell_value(ws: Any, row: int, col: int) -> str:
    coordinate = resolve_target_cell(ws, f"{get_column_letter(col)}{row}")
    return normalize_text(ws[coordinate].value)


def pressure_outline_title(name: str) -> str:
    return normalize_text(name)


def pressure_outline_items(task: TaskContext) -> list[dict[str, str]]:
    return [
        {"title": pressure_outline_title(item.name), "status": item.status}
        for item in task.subtasks
        if pressure_outline_title(item.name)
    ]


def match_pressure_subtasks(row_title: str, subtasks: list[SubTask]) -> list[SubTask]:
    keywords = PRESSURE_TITLE_KEYWORDS.get(row_title, (row_title,))
    matched: list[SubTask] = []
    for subtask in subtasks:
        note_for_match = re.split(r"检查项[：:]", subtask.note, maxsplit=1)[0] if subtask.note else ""
        normalized = normalize_match_text(f"{subtask.name} {note_for_match}")
        if any(normalize_match_text(keyword) in normalized for keyword in keywords):
            matched.append(subtask)
    return matched


def build_pressure_case_blocks(ws: Any) -> list[dict[str, Any]]:
    blocks: list[dict[str, Any]] = []
    row = 3
    while row <= ws.max_row:
        title = merged_cell_value(ws, row, 4)
        if not title:
            row += 1
            continue
        d_merge_id = cell_merge_id(ws, row, 4)
        start_row = row
        end_row = row
        if d_merge_id:
            min_col, min_row, _, max_row = range_boundaries(d_merge_id)
            if min_col == 4 and min_row <= row <= max_row:
                start_row = min_row
                end_row = max_row
        else:
            while end_row + 1 <= ws.max_row and merged_cell_value(ws, end_row + 1, 4) == title:
                end_row += 1

        block_rows = list(range(start_row, end_row + 1))
        if blocks and start_row <= blocks[-1]["end_row"]:
            row = end_row + 1
            continue

        blocks.append(
            {
                "start_row": start_row,
                "end_row": end_row,
                "rows": block_rows,
                "row_count": len(block_rows),
                "group_title": merged_cell_value(ws, start_row, 2),
                "test_type": merged_cell_value(ws, start_row, 3),
                "title": title,
                "b_merge_id": cell_merge_id(ws, start_row, 2),
                "c_merge_id": cell_merge_id(ws, start_row, 3),
                "d_merge_id": d_merge_id,
            }
        )
        row = end_row + 1
    return blocks


def aggregate_pressure_block_result(subtasks: list[SubTask]) -> str | None:
    normalized_statuses = [normalize_result(item.status) for item in subtasks]
    if not normalized_statuses:
        return None
    if "测试中断" in normalized_statuses:
        return "测试中断"
    if "测试终止" in normalized_statuses and all(status == "测试终止" for status in normalized_statuses):
        return None
    if "测试终止" in normalized_statuses:
        return "测试终止"
    if "FAIL" in normalized_statuses:
        return "FAIL"
    return "PASS"


def restore_pressure_case_merges(ws: Any, blocks: list[dict[str, Any]]) -> None:
    unmerge_all_cells(ws)
    ws.merge_cells("A1:J1")
    for block in blocks:
        new_rows = block["new_rows"]
        if not new_rows:
            continue
        start_row = new_rows[0]
        end_row = new_rows[-1]
        ws.cell(start_row, 2).value = block["group_title"]
        ws.cell(start_row, 3).value = block["test_type"]
        ws.cell(start_row, 4).value = block["title"]
        for row in new_rows[1:]:
            if block["b_merge_id"]:
                ws.cell(row, 2).value = None
            if block["c_merge_id"]:
                ws.cell(row, 3).value = None
            if block["d_merge_id"]:
                ws.cell(row, 4).value = None
        if block["b_merge_id"] and start_row < end_row:
            ws.merge_cells(start_row=start_row, start_column=2, end_row=end_row, end_column=2)
        if block["c_merge_id"] and start_row < end_row:
            ws.merge_cells(start_row=start_row, start_column=3, end_row=end_row, end_column=3)
        if block["d_merge_id"] and start_row < end_row:
            ws.merge_cells(start_row=start_row, start_column=4, end_row=end_row, end_column=4)


def note_describes_hdmiout(note: str) -> bool:
    return "hdmiout" in normalize_text(note).casefold()


def trim_channel_switch_block(ws: Any, block: dict[str, Any], note: str, size_token: str | None) -> dict[str, Any]:
    if block["title"] != "通道切换" or block["row_count"] <= 1:
        return block
    if note_describes_hdmiout(note):
        return block
    kept_rows: list[int] = []
    for row in block["rows"]:
        step_text = normalize_text(ws.cell(row, 7).value)
        if "hdmiout" in step_text.casefold():
            continue
        kept_rows.append(row)
    if not kept_rows:
        kept_rows = [block["rows"][0]]
    if len(kept_rows) > 1:
        kept_rows = [kept_rows[0]]
    block = {**block, "rows": kept_rows, "row_count": len(kept_rows)}
    return block


def rewrite_channel_switch_row(ws: Any, row: int, note: str, size_token: str | None) -> None:
    step_text = normalize_text(ws.cell(row, 7).value)
    if not step_text:
        return
    switch_channels_raw = extract_note_segment(note, "切换通道：", ("次数：", "检查项："))
    switch_channels = extract_size_specific_value(switch_channels_raw, size_token) if size_token and switch_channels_raw else ""
    if not switch_channels:
        switch_channels = extract_size_specific_value(note, size_token)
    if not switch_channels:
        switch_channels = switch_channels_raw
    if not switch_channels:
        return
    switch_count = extract_general_count(note)
    count_token = switch_count or ""
    count_match = re.search(r"各?\s*(\d+)\s*次", step_text)
    if count_token and count_match:
        step_text = step_text[:count_match.start()] + count_token + step_text[count_match.end():]
    elif count_token:
        step_text = re.sub(r"\d+\s*次", count_token, step_text)
    channel_pattern = r"分别插入[^，,\n]*信号源"
    if re.search(channel_pattern, step_text):
        step_text = re.sub(channel_pattern, f"分别插入{switch_channels}信号源", step_text)
    else:
        old_channel_pattern = r"(HDMI\d*|Type-C\d*|DP|PC|安卓|Android)(?:[，,、]\s*(HDMI\d*|Type-C\d*|DP|PC|安卓|Android))+"
        if re.search(old_channel_pattern, step_text, flags=re.IGNORECASE):
            step_text = re.sub(old_channel_pattern, switch_channels, step_text, count=1, flags=re.IGNORECASE)
    sub_step_lines: list[str] = []
    for line in step_text.splitlines():
        if re.match(r"\s*\d+\.\s*切换到", line):
            continue
        sub_step_lines.append(line)
    if sub_step_lines:
        checks = extract_check_items(note)
        if checks:
            checks_text = "、".join(checks)
            sub_step_lines.append(f"2.每次切换后重点检查：{checks_text}")
        step_text = "\n".join(sub_step_lines)
    ws.cell(row, 7).value = step_text


def compress_pressure_case_sheet(ws: Any, task: TaskContext) -> list[dict[str, Any]]:
    original_blocks = build_pressure_case_blocks(ws)
    size_token = detect_size_token(task)
    kept_blocks: list[dict[str, Any]] = []
    rows_to_delete: list[int] = []

    for block in original_blocks:
        matched_subtasks = match_pressure_subtasks(block["title"], task.subtasks)
        aggregated_result = aggregate_pressure_block_result(matched_subtasks)
        if aggregated_result is None:
            rows_to_delete.extend(block["rows"])
            continue

        preferred_note = ""
        if matched_subtasks:
            preferred_note = max(matched_subtasks, key=lambda item: result_priority(item.status)).note

        trimmed_block = trim_channel_switch_block(ws, block, preferred_note, size_token)
        removed_rows = set(block["rows"]) - set(trimmed_block["rows"])
        rows_to_delete.extend(removed_rows)

        kept_blocks.append(
            {
                **trimmed_block,
                "matched_subtasks": matched_subtasks,
                "aggregated_result": aggregated_result,
            }
        )

    kept_row_set = {row for block in kept_blocks for row in block["rows"]}
    for row in range(3, ws.max_row + 1):
        if row not in kept_row_set:
            rows_to_delete.append(row)

    rows_to_delete = sorted(set(rows_to_delete))
    unmerge_all_cells(ws)
    for row in reversed(rows_to_delete):
        ws.delete_rows(row, 1)

    next_row = 3
    kept_items: list[dict[str, Any]] = []
    for block in kept_blocks:
        new_rows = list(range(next_row, next_row + block["row_count"]))
        block["new_rows"] = new_rows
        result_text = normalize_status_for_cell(block["aggregated_result"])
        preferred_note = ""
        if block["matched_subtasks"]:
            preferred_note = max(block["matched_subtasks"], key=lambda item: result_priority(item.status)).note

        for row in new_rows:
            ws.cell(row, 7).value = crop_text_for_size(ws.cell(row, 7).value, size_token)
            ws.cell(row, 8).value = crop_text_for_size(ws.cell(row, 8).value, size_token)
            if preferred_note and row == new_rows[0]:
                step_text, expect_text = rewrite_pressure_note_by_template(
                    block["title"],
                    ws.cell(row, 7).value,
                    ws.cell(row, 8).value,
                    preferred_note,
                    size_token,
                )
                if "步骤:" in preferred_note and "预期:" in preferred_note:
                    step_text, expect_text = apply_special_note(step_text, expect_text, preferred_note)
                ws.cell(row, 7).value = step_text
                ws.cell(row, 8).value = expect_text
            elif preferred_note and block["title"] == "通道切换":
                rewrite_channel_switch_row(ws, row, preferred_note, size_token)
            ws.cell(row, 9).value = result_text

        kept_items.append({"title": block["title"], "status": block["aggregated_result"]})
        next_row += block["row_count"]

    restore_pressure_case_merges(ws, kept_blocks)

    serial = 1
    for row in range(3, ws.max_row + 1):
        row_has_content = any(
            normalize_text(ws.cell(row, col).value)
            for col in range(2, min(ws.max_column, 9) + 1)
        )
        ws.cell(row, 1).value = serial if row_has_content else None
        if row_has_content:
            serial += 1
    return kept_items


def update_pressure_outline(ws: Any, task: TaskContext, file_no: str, items: list[dict[str, Any]]) -> None:
    base_start_row = 8
    note_row = next(
        (row for row in range(base_start_row, ws.max_row + 1) if "注：" in normalize_text(ws.cell(row, 1).value)),
        11,
    )
    required_rows = len(items)
    current_rows = max(0, note_row - base_start_row)
    sample_row = min(max(base_start_row, note_row - 1), ws.max_row)

    if required_rows > current_rows:
        ws.insert_rows(note_row, required_rows - current_rows)
        for row in range(note_row, note_row + required_rows - current_rows):
            copy_row_style(ws, sample_row, row)
    elif required_rows < current_rows:
        ws.delete_rows(base_start_row + required_rows, current_rows - required_rows)

    note_row = base_start_row + required_rows
    for merged_range in list(ws.merged_cells.ranges):
        min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
        if min_row >= base_start_row and max_row < note_row and min_col == 3 and max_col == 4:
            ws.unmerge_cells(str(merged_range))
    if required_rows > 0:
        reset_outline_result_validation(ws, base_start_row, base_start_row + required_rows - 1)
        reset_outline_result_conditional_formatting(ws, base_start_row, base_start_row + required_rows - 1)

    for index in range(base_start_row, base_start_row + required_rows):
        for col in range(1, 8):
            ws.cell(index, col).value = None
        ws.merge_cells(start_row=index, start_column=3, end_row=index, end_column=4)

    for idx, item in enumerate(items, start=base_start_row):
        ws.cell(idx, 1).value = idx - base_start_row + 1
        ws.cell(idx, 2).value = build_file_no(task.actual_model or task.product_model, idx - base_start_row + 1)
        ws.cell(idx, 3).value = item["title"]
        ws.cell(idx, 5).value = "√"
        status_text = normalize_status_for_cell(item["status"])
        ws.cell(idx, 6).value = status_text
        apply_result_visual_state(ws.cell(idx, 6), status_text)


def unique_sheet_title(wb: Workbook, desired_title: str) -> str:
    base = normalize_text(desired_title)[:31] or "测试用例"
    if base not in wb.sheetnames:
        return base
    for index in range(2, 100):
        suffix = f"_{index}"
        candidate = f"{base[:31 - len(suffix)]}{suffix}"
        if candidate not in wb.sheetnames:
            return candidate
    raise RuleError(f"无法生成唯一 sheet 名称: {desired_title}")


def merge_content_sheet_from_template(
    target_wb: Workbook,
    source_template: Path,
    sheet_name: str,
    target_sheet_name: str | None = None,
) -> None:
    source_wb = load_workbook(source_template)
    source_ws = get_sheet(source_wb, sheet_name)
    if source_ws is None:
        return
    target_title = normalize_text(target_sheet_name) or sheet_name
    existing = get_sheet(target_wb, target_title)
    if existing is not None:
        target_wb.remove(existing)
    new_sheet = target_wb.create_sheet(unique_sheet_title(target_wb, target_title))
    clone_sheet(source_ws, new_sheet)


def region_file_target_sheet_title(source_template: Path, source_sheet_name: str) -> str:
    if source_sheet_name.strip() != "测试用例":
        return source_sheet_name.strip()
    name = source_template.name.casefold()
    if "viewsonic" in name or "优派" in name:
        return "Viewsonic客户区域文件测试用例"
    if "nec" in name or "ntxxnd" in name:
        return "NEC客户区域文件测试用例"
    return "区域文件测试用例"


def region_file_case_sheet_names(source_template: Path) -> list[str]:
    source_wb = load_workbook(source_template, read_only=True)
    skip = {"封面", "首页", "修订", "迭代履历", "履历", "测试大纲", "问题清单", "测试问题点"}
    names = [
        name
        for name in source_wb.sheetnames
        if name.strip() not in skip and "测试用例" in name
    ]
    return names or [name for name in source_wb.sheetnames if name.strip() == "测试用例"]


def merge_region_file_content_sheets(wb: Workbook, task: TaskContext) -> list[str]:
    if not has_region_file_content(task):
        return []
    source_template = pick_region_file_template(task)
    merged_titles: list[str] = []
    for sheet_name in region_file_case_sheet_names(source_template):
        target_title = region_file_target_sheet_title(source_template, sheet_name)
        merge_content_sheet_from_template(wb, source_template, sheet_name, target_title)
        merged_titles.append(target_title)
    return merged_titles


def unmerge_all_cells(ws: Any) -> None:
    for merged_range in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(merged_range))


_XLS_BORDER_STYLES = {
    0: None, 1: "thin", 2: "medium", 3: "dashed", 4: "dotted",
    5: "thick", 6: "double", 7: "hair",
}
_XLS_HORIZ_ALIGN = {
    0: "general", 1: "left", 2: "center", 3: "right", 4: "fill",
    5: "justify", 6: "centerContinuous", 7: "distributed",
}
_XLS_VERT_ALIGN = {0: "top", 1: "center", 2: "bottom", 3: "justify", 4: "distributed"}


def _xls_side(style_id: int) -> Side:
    border_style = _XLS_BORDER_STYLES.get(style_id)
    if not border_style:
        return Side()
    return Side(border_style=border_style)


def clone_xls_sheet(xls_sheet: Any, target_ws: Any) -> None:
    """Clone an xlrd sheet into an openpyxl worksheet with formatting."""
    xls_book = xls_sheet.book
    for row_idx in range(xls_sheet.nrows):
        for col_idx in range(xls_sheet.ncols):
            cell_value = xls_sheet.cell_value(row_idx, col_idx)
            cell_type = xls_sheet.cell_type(row_idx, col_idx)
            target_cell = target_ws.cell(row=row_idx + 1, column=col_idx + 1)
            if cell_type != xlrd.XL_CELL_EMPTY:
                target_cell.value = cell_value
            xf_idx = xls_sheet.cell_xf_index(row_idx, col_idx)
            xf = xls_book.xf_list[xf_idx]
            font_rec = xls_book.font_list[xf.font_index]
            target_cell.font = Font(
                name=font_rec.name,
                size=font_rec.height / 20,
                bold=font_rec.bold,
                italic=font_rec.italic,
                underline="single" if font_rec.underline_type else None,
            )
            target_cell.alignment = Alignment(
                horizontal=_XLS_HORIZ_ALIGN.get(xf.alignment.hor_align, "general"),
                vertical=_XLS_VERT_ALIGN.get(xf.alignment.vert_align, "bottom"),
                wrap_text=bool(xf.alignment.text_wrapped),
            )
            target_cell.border = Border(
                top=_xls_side(xf.border.top_line_style),
                bottom=_xls_side(xf.border.bottom_line_style),
                left=_xls_side(xf.border.left_line_style),
                right=_xls_side(xf.border.right_line_style),
            )
    for merged_range in xls_sheet.merged_cells:
        r1, r2, c1, c2 = merged_range
        target_ws.merge_cells(
            start_row=r1 + 1, start_column=c1 + 1,
            end_row=r2, end_column=c2
        )
    for col_idx, col_info in xls_sheet.colinfo_map.items():
        col_letter = get_column_letter(col_idx + 1)
        target_ws.column_dimensions[col_letter].width = col_info.width / 256
    for row_idx, row_info in xls_sheet.rowinfo_map.items():
        target_ws.row_dimensions[row_idx + 1].height = row_info.height / 20


def clone_sheet(source_ws: Any, target_ws: Any) -> None:
    for row in source_ws.iter_rows():
        for cell in row:
            new_cell = target_ws[cell.coordinate]
            new_cell.value = cell.value
            if cell.has_style:
                new_cell.font = copy(cell.font)
                new_cell.fill = copy(cell.fill)
                new_cell.border = copy(cell.border)
                new_cell.alignment = copy(cell.alignment)
                new_cell.number_format = copy(cell.number_format)
                new_cell.protection = copy(cell.protection)
            if cell.hyperlink:
                new_cell._hyperlink = copy(cell.hyperlink)
            if cell.comment:
                new_cell.comment = copy(cell.comment)

    for key, dim in source_ws.column_dimensions.items():
        target_ws.column_dimensions[key].width = dim.width
        target_ws.column_dimensions[key].hidden = dim.hidden

    for key, dim in source_ws.row_dimensions.items():
        target_ws.row_dimensions[key].height = dim.height
        target_ws.row_dimensions[key].hidden = dim.hidden

    for merged in source_ws.merged_cells.ranges:
        target_ws.merge_cells(str(merged))

    try:
        for dv in source_ws.data_validations.dataValidation:
            target_ws.add_data_validation(copy(dv))
    except Exception:
        pass
    try:
        for key, rules in source_ws.conditional_formatting._cf_rules.items():
            for rule in rules:
                target_ws.conditional_formatting.add(str(key.sqref), copy(rule))
    except Exception:
        pass

    target_ws.sheet_properties = copy(source_ws.sheet_properties)
    target_ws.page_margins = copy(source_ws.page_margins)
    target_ws.page_setup = copy(source_ws.page_setup)
    target_ws.print_options = copy(source_ws.print_options)
    target_ws.freeze_panes = source_ws.freeze_panes


def create_pc_module_sheet_from_vsqa(target_wb: Workbook) -> None:
    source_ws = get_sheet(target_wb, "VSQA验货测试用例")
    if source_ws is None:
        return

    existing = get_sheet(target_wb, "PC模块测试")
    if existing is not None:
        target_wb.remove(existing)

    new_sheet = target_wb.create_sheet("PC模块测试")
    clone_sheet(source_ws, new_sheet)
    if normalize_text(new_sheet["A1"].value):
        new_sheet["A1"] = "PC模块测试用例"

    header_row, result_col = find_case_sheet_layout(new_sheet)
    if header_row is None or result_col is None:
        return

    keep_rows = set(range(1, header_row + 1))
    for row in range(header_row + 1, new_sheet.max_row + 1):
        row_text = normalize_match_text(" ".join(
            normalize_text(new_sheet.cell(row, col).value)
            for col in range(1, min(result_col, 8) + 1)
        ))
        if any(token in row_text for token in ("pc通道", "ops模块")):
            keep_rows.add(row)

    for row in range(new_sheet.max_row, header_row, -1):
        if row not in keep_rows:
            new_sheet.delete_rows(row, 1)

    header_row, result_col = find_case_sheet_layout(new_sheet)
    if header_row is None or result_col is None:
        return

    for serial, row in enumerate(iter_case_data_rows(new_sheet, header_row, result_col), start=1):
        new_sheet.cell(row, 1).value = serial


def apply_results_to_content_sheets(wb: Workbook, task: TaskContext) -> None:
    if task.test_post == "兼容性测试":
        return
    if task.test_post == "集成测试":
        has_jira_summary = any(normalize_text(item.summary) for item in task.issues)
        if is_fail_like(task.result) and task.issues and not has_jira_summary:
            log_jira_warning(
                f"{task.plan_id} 当前仅拿到 Jira 链接/缺陷 key，占位数据中缺少真实 bug 主题；"
                "本次不会把 FAIL 强行映射到测试项。"
            )
        for ws in wb.worksheets:
            if ws.title.strip() in {"封面", "首页", "测试大纲", "测试大纲 ", "问题清单", "履历"}:
                continue
            mapped_result = integration_sheet_result(task, ws.title)
            if not mapped_result:
                header_row, result_col = find_case_sheet_layout(ws)
                if header_row is None or result_col is None:
                    continue
                mapped_result = normalize_result(task.result)
            if normalize_result(mapped_result) == "FAIL":
                row_map = build_case_sheet_issue_row_map(ws, task) if has_jira_summary else {}
                if row_map:
                    apply_issue_refs_to_case_sheet(ws, row_map, task)
                    apply_row_level_results_to_case_sheet(
                        ws,
                        default_result="PASS",
                        row_results={row: "FAIL" for row in row_map},
                    )
                else:
                    apply_named_result_to_case_sheet(ws, "PASS")
                continue
            apply_named_result_to_case_sheet(ws, mapped_result)
        # 区域文件测试互斥规则：EHXXVQ 和 NTXXVB 的测试项不能互相输出 PASS
        for ws in wb.worksheets:
            if ws.title.strip() in {"封面", "首页", "测试大纲", "测试大纲 ", "问题清单", "履历"}:
                continue
            apply_region_file_model_exclusion(ws, task)
        return
    for ws in wb.worksheets:
        if ws.title.strip() in {"封面", "首页", "测试大纲", "测试大纲 ", "问题清单", "压力测试用例"}:
            continue
        apply_overall_result_to_case_sheet(ws, task)
    # 区域文件测试互斥规则：EHXXVQ 和 NTXXVB 的测试项不能互相输出 PASS
    for ws in wb.worksheets:
        if ws.title.strip() in {"封面", "首页", "测试大纲", "测试大纲 ", "问题清单", "履历"}:
            continue
        apply_region_file_model_exclusion(ws, task)


def resolve_jira_cookie_header(explicit_cookie: str | None = None) -> str:
    cached_cookie = ""
    if JIRA_COOKIE_CACHE_PATH.exists():
        cached_cookie = normalize_text(JIRA_COOKIE_CACHE_PATH.read_text(encoding="utf-8"))
    browser_cookie = read_jira_cookie_header_from_browser()
    if browser_cookie:
        try:
            JIRA_COOKIE_CACHE_PATH.write_text(browser_cookie, encoding="utf-8")
        except OSError:
            pass
    cookie = explicit_cookie or os.environ.get("JIRA_COOKIE_HEADER") or browser_cookie or cached_cookie or DEFAULT_JIRA_COOKIE_HEADER
    if not cookie:
        raise RuleError("缺少 Jira 登录态，请通过环境变量 JIRA_COOKIE_HEADER 提供")
    return cookie


def create_jira_session(cookie_header: str | None = None) -> Any:
    try:
        import requests
    except ImportError as exc:
        raise RuleError("Jira 缺陷检索依赖 requests，请先安装: pip install requests") from exc

    session = requests.Session()
    session.headers.update(
        {
            "Cookie": resolve_jira_cookie_header(cookie_header),
            "Referer": f"{JIRA_BASE_URL}/issues/",
            "User-Agent": (
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/147.0.0.0 Safari/537.36"
            ),
            "Accept": "application/json, text/javascript, */*; q=0.01",
        }
    )
    return session


def jira_issue_type_name(fields: dict[str, Any]) -> str:
    issue_type = fields.get("issuetype") or {}
    return normalize_text(issue_type.get("name")) or "缺陷"


def jira_issue_level(fields: dict[str, Any]) -> str:
    priority = fields.get("priority") or {}
    return normalize_text(priority.get("name")) or "B"


def is_valid_defect_issue(fields: dict[str, Any]) -> bool:
    issue_type = jira_issue_type_name(fields)
    lowered = issue_type.casefold()
    return "缺陷" in issue_type or lowered in {"bug", "defect"}


def parse_jql_from_jira_url(jira_url: str) -> str | None:
    parsed = urlparse(jira_url)
    if "/issues" not in parsed.path:
        return None
    query = parse_qs(parsed.query)
    jql_values = query.get("jql")
    if not jql_values:
        return None
    return unquote(jql_values[0]).strip()


def parse_bug_keys(text: str | None) -> list[str]:
    seen: set[str] = set()
    keys: list[str] = []
    for match in re.findall(r"\b[A-Z][A-Z0-9]+-\d+\b", normalize_text(text).upper()):
        if match not in seen:
            seen.add(match)
            keys.append(match)
    return keys


def canonicalize_jira_url(jira_url: str) -> str:
    text = normalize_text(jira_url)
    jql = parse_jql_from_jira_url(text)
    if not jql:
        return text
    return f"{JIRA_BASE_URL}/issues/?jql={quote(jql, safe='')}"


def append_created_sort(jql: str) -> str:
    if re.search(r"\border\s+by\b", jql, flags=re.IGNORECASE):
        return jql
    return f"{jql} ORDER BY created ASC"


def append_start_date_filter_to_jql(jql: str, actual_start_value: str | None) -> str:
    start_dt = parse_datetime_text(actual_start_value)
    if start_dt is None:
        return jql
    if re.search(r"\bcreated\s*[><=]", jql, flags=re.IGNORECASE):
        return jql
    start_text = start_dt.strftime("%Y-%m-%d")
    return f"({jql}) AND created >= '{start_text}'"


def issue_item_from_jira_record(issue: dict[str, Any]) -> IssueItem:
    fields = issue.get("fields") or {}
    key = normalize_text(issue.get("key"))
    url = f"{JIRA_BASE_URL}/browse/{key}" if key else normalize_text(issue.get("self"))
    return IssueItem(
        url=url,
        issue_type=jira_issue_type_name(fields),
        level=jira_issue_level(fields),
        issue_id=key or parse_issue_id(url),
        remark="",
        created_at=normalize_text(fields.get("created")),
        summary=normalize_text(fields.get("summary")),
        description=normalize_text(fields.get("description")),
    )


def filter_issue_items_by_start_time(items: list[IssueItem], actual_start_value: str | None) -> list[IssueItem]:
    start_dt = parse_datetime_text(actual_start_value)
    if start_dt is None:
        return items
    filtered: list[IssueItem] = []
    for item in items:
        created_dt = parse_datetime_text(item.created_at)
        if created_dt is None:
            filtered.append(item)
            continue
        if created_dt >= start_dt:
            filtered.append(item)
    return filtered


def fallback_issue_items_from_bug_keys(bug_keys: list[str], remark: str = "") -> list[IssueItem]:
    return [
        IssueItem(
            url=f"{JIRA_BASE_URL}/browse/{issue_key}",
            issue_id=issue_key,
            remark=remark,
        )
        for issue_key in bug_keys
    ]


def fallback_issue_items_from_jira_url(jira_url: str, remark: str = "") -> list[IssueItem]:
    canonical = canonicalize_jira_url(jira_url)
    issue_id = parse_issue_id(canonical)
    return [IssueItem(url=canonical, issue_id=issue_id, remark=remark)]


def log_jira_warning(message: str) -> None:
    print(f"[WARN] {message}", file=sys.stderr)


def compact_error_excerpt(text: str, limit: int = 160) -> str:
    normalized = re.sub(r"\s+", " ", normalize_text(text))
    if len(normalized) <= limit:
        return normalized
    return normalized[: limit - 3] + "..."


def chrome_cookie_db_candidates() -> list[Path]:
    seen: set[Path] = set()
    candidates: list[Path] = []

    def _add(path: Path) -> None:
        if path not in seen:
            seen.add(path)
            candidates.append(path)

    # Auto-discover all Chrome profiles (Default, Profile 1, Profile 2, …)
    if CHROME_USER_DATA_DIR.is_dir():
        for profile_dir in sorted(CHROME_USER_DATA_DIR.iterdir()):
            cookie_db = profile_dir / "Cookies"
            if cookie_db.is_file():
                _add(cookie_db)

    # Fallback / embedded Chrome profiles (e.g. PTC chrome_data)
    for path in CHROME_JIRA_COOKIE_DB_CANDIDATES:
        _add(path)

    return candidates


def load_chrome_safe_storage_password() -> str:
    try:
        result = subprocess.run(
            ["security", "find-generic-password", "-wa", "Chrome"],
            check=True,
            capture_output=True,
            text=True,
        )
    except Exception as exc:
        raise RuleError(f"无法从系统钥匙串读取 Chrome 凭据: {exc}") from exc
    return normalize_text(result.stdout)


def decrypt_chrome_cookie_value(encrypted_value: bytes, password: str) -> str:
    if not encrypted_value:
        return ""

    payload = encrypted_value
    if payload.startswith(b"v10"):
        payload = payload[3:]

    key = hashlib.pbkdf2_hmac("sha1", password.encode("utf-8"), b"saltysalt", 1003, dklen=16)
    iv = (b" " * 16).hex()
    result = subprocess.run(
        ["openssl", "enc", "-aes-128-cbc", "-d", "-K", key.hex(), "-iv", iv],
        input=payload,
        capture_output=True,
        check=True,
    )
    plaintext = result.stdout
    if len(plaintext) >= 32:
        plaintext = plaintext[32:]
    return plaintext.decode("utf-8", errors="ignore")


def read_jira_cookie_header_from_cookie_db(cookie_db_path: Path, password: str) -> str:
    if not cookie_db_path.exists():
        return ""

    temp_copy: str | None = None
    try:
        fd, temp_copy = tempfile.mkstemp(suffix=".sqlite")
        os.close(fd)
        shutil.copy2(cookie_db_path, temp_copy)
        # Chrome 运行中时最新 cookie（含 JSESSIONID 会话 cookie）往往还在 -wal 里，
        # 只拷主 DB 会读到旧快照甚至 0 行，必须连 -wal/-shm 一起拷。
        for suffix in ("-wal", "-shm"):
            sidecar = Path(str(cookie_db_path) + suffix)
            if sidecar.is_file():
                try:
                    shutil.copy2(sidecar, temp_copy + suffix)
                except OSError:
                    pass

        conn = sqlite3.connect(temp_copy)
        try:
            rows = conn.execute(
                """
                SELECT name, value, encrypted_value
                FROM cookies
                WHERE host_key = 'jira.cvte.com'
                """
            ).fetchall()
        finally:
            conn.close()
    finally:
        if temp_copy and os.path.exists(temp_copy):
            for extra in ("", "-wal", "-shm"):
                try:
                    os.unlink(temp_copy + extra)
                except OSError:
                    pass

    parts: list[str] = []
    for name, value, encrypted_value in rows:
        cookie_name = normalize_text(name)
        cookie_value = normalize_text(value)
        if not cookie_value:
            try:
                cookie_value = decrypt_chrome_cookie_value(encrypted_value or b"", password)
            except Exception as exc:
                log_jira_warning(f"解密 Chrome Jira cookie 失败({cookie_name}): {exc}")
                cookie_value = ""
        cookie_value = cookie_value.strip()
        if not cookie_name or not cookie_value:
            continue
        parts.append(f"{cookie_name}={cookie_value}")
    return "; ".join(parts)


def read_jira_cookie_header_from_browser() -> str:
    try:
        password = load_chrome_safe_storage_password()
    except Exception as exc:
        log_jira_warning(str(exc))
        return ""

    for cookie_db_path in chrome_cookie_db_candidates():
        try:
            header = read_jira_cookie_header_from_cookie_db(cookie_db_path, password)
        except Exception as exc:
            log_jira_warning(f"读取 Chrome Jira cookie 失败({cookie_db_path}): {exc}")
            continue
        if header:
            return header
    return ""


def strip_html_tags(text: str) -> str:
    return re.sub(r"<[^>]+>", " ", text or "")


def extract_jira_summary_from_html(html_text: str, issue_key: str) -> str:
    patterns = [
        r'<title>\s*([^<]+?)\s*-\s*Jira',
        r'id="summary-val"[^>]*>(.*?)<',
        r'issue-header-content.*?<h1[^>]*>(.*?)</h1>',
        rf'{re.escape(issue_key)}\s*</a>\s*[:：-]?\s*(.*?)\s*(?:</h1>|</title>|<)',
    ]
    for pattern in patterns:
        match = re.search(pattern, html_text, flags=re.IGNORECASE | re.DOTALL)
        if not match:
            continue
        summary = html_lib.unescape(strip_html_tags(match.group(1)))
        summary = re.sub(r"\s+", " ", summary).strip()
        if summary and summary.upper() != issue_key.upper():
            return summary
    return ""


def extract_jira_issue_items_from_search_html(html_text: str) -> list[IssueItem]:
    items: list[IssueItem] = []
    seen: set[str] = set()
    block_pattern = re.compile(
        r'(?P<block><(?:li|tr|div)[^>]+(?:data-issuekey|data-key)="(?P<key>[A-Z][A-Z0-9]+-\d+)"[^>]*>.*?</(?:li|tr|div)>)',
        flags=re.IGNORECASE | re.DOTALL,
    )
    summary_patterns = [
        r'class="[^"]*(?:summary|issue-link-key)[^"]*"[^>]*title="([^"]+)"',
        r'class="[^"]*(?:summary|issue-link-key)[^"]*"[^>]*>(.*?)</a>',
        r'href="/browse/[A-Z][A-Z0-9]+-\d+"[^>]*title="([^"]+)"',
        r'href="/browse/[A-Z][A-Z0-9]+-\d+"[^>]*>(.*?)</a>',
    ]
    for match in block_pattern.finditer(html_text):
        issue_key = normalize_text(match.group("key")).upper()
        if not issue_key or issue_key in seen:
            continue
        block = match.group("block")
        summary = ""
        for pattern in summary_patterns:
            summary_match = re.search(pattern, block, flags=re.IGNORECASE | re.DOTALL)
            if not summary_match:
                continue
            summary = html_lib.unescape(strip_html_tags(summary_match.group(1)))
            summary = re.sub(r"\s+", " ", summary).strip()
            if summary and summary.upper() != issue_key:
                break
            summary = ""
        if not summary:
            continue
        seen.add(issue_key)
        items.append(
            IssueItem(
                url=f"{JIRA_BASE_URL}/browse/{issue_key}",
                issue_id=issue_key,
                summary=summary,
                remark="Jira 搜索页摘要回退抓取",
            )
        )
    return items


def fetch_single_jira_issue_from_html(session: Any, issue_key: str) -> list[IssueItem]:
    url = f"{JIRA_BASE_URL}/browse/{issue_key}"
    response = session.get(url, timeout=30)
    if response.status_code == 401:
        raise RuleError(
            f"Jira cookie 已失效（HTTP 401），无法获取缺陷 {issue_key} 的详细信息。"
            f"\n请在 Chrome 里打开 https://jira.cvte.com 重新登录一次（脚本会自动从 Chrome 提取并刷新登录态），"
            f"或设置环境变量 JIRA_COOKIE_HEADER 后重试。"
        )
    if response.status_code != 200:
        detail = compact_error_excerpt(response.text)
        raise RuleError(f"Jira 页面抓取失败: {issue_key} - {detail}")
    summary = extract_jira_summary_from_html(response.text, issue_key)
    if not summary:
        raise RuleError(f"Jira 页面中未解析到主题: {issue_key}")
    return [
        IssueItem(
            url=url,
            issue_id=issue_key,
            summary=summary,
            remark="Jira 页面摘要回退抓取",
        )
    ]


def fetch_single_jira_issue(session: Any, issue_key: str) -> list[IssueItem]:
    try:
        response = session.get(
            f"{JIRA_BASE_URL}/rest/api/2/issue/{issue_key}",
            params={"fields": "issuetype,priority,summary,description,created"},
            timeout=30,
        )
        payload = parse_json_safely(response)
        if response.status_code == 401:
            raise RuleError(
                f"Jira cookie 已失效（HTTP 401），无法获取缺陷 {issue_key} 的详细信息。"
                f"\n请在 Chrome 里打开 https://jira.cvte.com 重新登录一次（脚本会自动从 Chrome 提取并刷新登录态），"
                f"或设置环境变量 JIRA_COOKIE_HEADER 后重试。"
            )
        if response.status_code != 200:
            detail = compact_error_excerpt(payload_text(payload) or response.text)
            raise RuleError(f"Jira 缺陷检索失败: {issue_key} - {detail}")
        if not isinstance(payload, dict):
            raise RuleError(f"Jira 缺陷检索返回非 JSON 响应: {issue_key}")
        return [issue_item_from_jira_record(payload)]
    except Exception as exc:
        if "Jira cookie 已失效" in str(exc):
            raise
        log_jira_warning(f"{issue_key} REST API 抓取失败，尝试回退抓取 Jira 页面摘要: {exc}")
        return fetch_single_jira_issue_from_html(session, issue_key)


def fetch_jira_issues_by_jql(session: Any, jql: str) -> list[IssueItem]:
    response = session.get(
        f"{JIRA_BASE_URL}/rest/api/2/search",
        params={
            "jql": append_created_sort(jql),
            "maxResults": 1000,
            "fields": "issuetype,priority,summary,description,created",
        },
        timeout=60,
    )
    payload = parse_json_safely(response)
    if response.status_code != 200:
        detail = compact_error_excerpt(payload_text(payload) or response.text)
        raise RuleError(f"Jira 查询失败: {jql} - {detail}")
    if not isinstance(payload, dict):
        raise RuleError(f"Jira 查询返回非 JSON 响应: {jql}")
    records = payload.get("issues") or []
    defect_records = [item for item in records if is_valid_defect_issue(item.get("fields") or {})]
    picked = defect_records or records
    return sorted(
        [issue_item_from_jira_record(item) for item in picked],
        key=lambda item: normalize_text(item.created_at) or item.url,
    )


def fetch_jira_issues_by_jql_from_html(session: Any, jira_url: str) -> list[IssueItem]:
    response = session.get(canonicalize_jira_url(jira_url), timeout=60)
    if response.status_code != 200:
        detail = compact_error_excerpt(response.text)
        raise RuleError(f"Jira 搜索页抓取失败: {jira_url} - {detail}")
    items = extract_jira_issue_items_from_search_html(response.text)
    if not items:
        raise RuleError(f"Jira 搜索页中未解析到缺陷摘要: {jira_url}")
    return items


def fetch_issue_items_from_jira_url(
    jira_url: str,
    cookie_header: str | None = None,
    actual_start_value: str | None = None,
) -> list[IssueItem]:
    issue_key = parse_issue_id(jira_url)
    session = create_jira_session(cookie_header)
    if issue_key and "/browse/" in jira_url:
        return filter_issue_items_by_start_time(fetch_single_jira_issue(session, issue_key), actual_start_value)
    jql = parse_jql_from_jira_url(jira_url)
    if jql:
        effective_jql = append_start_date_filter_to_jql(jql, actual_start_value)
        try:
            items = fetch_jira_issues_by_jql(session, effective_jql)
        except Exception as exc:
            log_jira_warning(f"Jira REST 搜索失败，尝试回退抓取 Jira 搜索页面: {exc}")
            fallback_url = f"{JIRA_BASE_URL}/issues/?jql={quote(append_created_sort(effective_jql), safe='')}"
            items = fetch_jira_issues_by_jql_from_html(session, fallback_url)
        return filter_issue_items_by_start_time(items, actual_start_value)
    raise RuleError(f"无法识别 Jira 链接格式: {jira_url}")


def hydrate_task_issues(task: TaskContext, cookie_header: str | None = None) -> TaskContext:
    if not is_fail_like(task.result):
        task.issues = []
        task.jira_url = ""
        return task

    if task.test_post == "压力测试":
        task.issues = issue_items_from_task(task)
        return task

    def has_complete_issue_details(items: list[IssueItem]) -> bool:
        return bool(items) and all(
            normalize_text(item.summary)
            for item in items
        )

    if has_complete_issue_details(task.issues):
        relevant = [item for item in task.issues if issue_matches_current_task(item, task)]
        task.issues = sorted((relevant or task.issues), key=lambda item: normalize_text(item.created_at) or item.url)
        return task

    session = create_jira_session(cookie_header)
    jira_url = normalize_text(task.jira_url)
    bug_keys = parse_bug_keys(task.bug_links)

    # 集成/兼容 FAIL 必须优先使用当前 PTC 任务"缺陷详情 -> 跳转"(bug_links)，
    # 不能先拿项目 Jira 空间检索后把无关缺陷映射进本次报告。
    if bug_keys:
        fetched = []
        try:
            for issue_key in bug_keys:
                fetched.extend(fetch_single_jira_issue(session, issue_key))
        except Exception as exc:
            raise RuleError(
                f"{task.plan_id} Jira 明细抓取失败，无法取得真实 bug 主题，已停止生成以避免错误映射。"
                f"请刷新 Jira 登录态/cookie 后重试。原始错误: {exc}"
            ) from exc
        filtered = filter_issue_items_by_start_time(fetched, task.actual_start_value)
        relevant = [item for item in filtered if issue_matches_current_task(item, task)]
        task.issues = sorted((relevant or filtered), key=lambda item: normalize_text(item.created_at) or item.url)
        return task

    # 只有当前任务没有缺陷详情时，才退回项目 Jira 空间/缺陷提交链接。
    if task.test_post in {"集成测试", "兼容性测试"} and jira_url:
        try:
            fetched = fetch_issue_items_from_jira_url(
                jira_url,
                cookie_header,
                actual_start_value=task.actual_start_value,
            )
            relevant = [item for item in fetched if issue_matches_current_task(item, task)]
            task.issues = sorted((relevant or fetched), key=lambda item: normalize_text(item.created_at) or item.url)
            return task
        except Exception as exc:
            raise RuleError(
                f"{task.plan_id} Jira 查询失败，无法取得真实 bug 主题，已停止生成以避免错误映射。"
                f"请刷新 Jira 登录态/cookie 后重试。原始错误: {exc}"
            ) from exc

    if not jira_url:
        raise RuleError("FAIL / 测试中断 / 测试终止 场景必须提供当前任务缺陷详情 / bug_links / jira_url")
    try:
        task.issues = fetch_issue_items_from_jira_url(
            jira_url,
            cookie_header,
            actual_start_value=task.actual_start_value,
        )
    except Exception as exc:
        raise RuleError(
            f"{task.plan_id} Jira 查询失败，无法取得真实 bug 主题，已停止生成以避免错误映射。"
            f"请刷新 Jira 登录态/cookie 后重试。原始错误: {exc}"
        ) from exc
    relevant = [item for item in task.issues if issue_matches_current_task(item, task)]
    task.issues = sorted((relevant or task.issues), key=lambda item: normalize_text(item.created_at) or item.url)
    return task


def build_output_path(task: TaskContext, stem: str) -> Path:
    ensure_output_dir()
    return OUTPUT_DIR / sanitize_output_name(stem)


def generate_pid_report(task: TaskContext, template: Path = PID_TEMPLATE) -> Path:
    if not template.exists():
        raise RuleError(f"PID 模板不存在: {template}")
    if not task.actual_model:
        raise RuleError("PID 报告必须提供 actual_model")

    wb = load_workbook(template)
    update_workbook_metadata(wb, report_reviewer(task))

    file_no = f"{task.actual_model}-01"
    cover_ws = get_sheet(wb, "首页")
    outline_ws = get_sheet(wb, "测试大纲")
    issue_ws = get_sheet(wb, "问题清单")
    case_ws = get_sheet(wb, "测试用例")
    if cover_ws is not None:
        update_cover_sheet(cover_ws, task, file_no)
    if outline_ws is not None:
        update_outline_sheet(outline_ws, task, file_no)
        if task.version_image:
            place_version_image(outline_ws, Path(task.version_image))
    if issue_ws is not None:
        write_single_issue_url_sheet(
            issue_ws,
            task,
            missing_message="兼容性 FAIL / 测试中断 / 测试终止 场景缺少真实 Jira 最终跳转链接",
        )
    if case_ws is not None:
        sanitize_pid_case_sheet(case_ws)
    if has_region_file_content(task):
        merge_region_file_content_sheets(wb, task)
        if not has_pid_content(task) and case_ws is not None:
            wb.remove(case_ws)
    apply_results_to_content_sheets(wb, task)
    # NTXXND 机型特殊处理：热点、EDID 等不支持的测试用例标记为 N/A（必须在 apply_results 之后）
    if case_ws is not None:
        apply_ntxxnd_na_override(case_ws, task)
    sync_workbook_header_fields(wb, task, file_no)
    remove_generated_history_sheet(wb)

    output_name = f"{task.actual_model}量产测试PID--{normalize_result(task.result)}_{date_token(task.date_value)}.xlsx"
    output_path = build_output_path(task, output_name)
    wb.save(output_path)
    return output_path


COMPATIBILITY_SKIP_SHEETS = {"封面", "首页", "测试大纲", "测试大纲 ", "问题清单", "测试问题点", "测试问题点 ", "修订", "修订 ", "修订履历", "设备清单", "履历"}


def compatibility_subtask_keywords(subtasks: list[SubTask]) -> list[str]:
    keywords: list[str] = []
    for item in subtasks:
        name = normalize_text(item.name).casefold()
        name = re.sub(r"^兼容性[-\s]*", "", name)
        if name:
            keywords.append(name)
    return keywords


def compatibility_sheet_matches_subtasks(sheet_name: str, subtasks: list[SubTask]) -> bool:
    normalized_name = normalize_text(sheet_name)
    if normalized_name.strip() in COMPATIBILITY_SKIP_SHEETS:
        return False
    keywords = compatibility_subtask_keywords(subtasks)
    if not keywords:
        return True
    sheet_lower = normalize_match_text(normalized_name)
    for keyword in keywords:
        keyword_normalized = normalize_match_text(keyword)
        if keyword_normalized in sheet_lower or sheet_lower in keyword_normalized:
            return True
        keyword_with_case = keyword_normalized + "用例"
        if keyword_with_case in sheet_lower:
            return True
    return False


def filter_compatibility_preferred_sheets(sheet_names: list[str], subtasks: list[SubTask]) -> list[str]:
    matched = [name for name in sheet_names if compatibility_sheet_matches_subtasks(name, subtasks)]
    if not matched:
        return []
    case_sheets = [name for name in matched if "测试用例" in name or "用例" in name]
    result = case_sheets if case_sheets else matched
    if result and any(normalize_text(name).strip() == "设备清单" for name in sheet_names):
        device_sheet = next(name for name in sheet_names if normalize_text(name).strip() == "设备清单")
        if device_sheet not in result:
            result.append(device_sheet)
    return result


def select_compatibility_content_sheets(sheet_names: list[str]) -> list[str]:
    skip_exact = {"封面", "首页", "修订", "修订 ", "测试大纲", "测试大纲 ", "问题清单", "测试问题点",
                  "测试问题点 ", "修订履历", "迭代履历", "版本信息", "Sheet1"}
    skip_keywords = ("芯片厂商", "线材导入", "替换指南")
    content_keywords = ("兼容性", "测试用例", "设备清单")
    result = []
    for name in sheet_names:
        normalized = name.strip()
        if normalized in skip_exact:
            continue
        if any(kw in normalized for kw in skip_keywords):
            continue
        if normalized.startswith("SR-"):
            continue
        if any(kw in normalized for kw in content_keywords):
            result.append(name)
        elif normalized.endswith("设备"):
            result.append(name)
    return result


def iter_compatibility_source_files(source_path: Path) -> list[Path]:
    if source_path.is_file():
        return [source_path]
    if not source_path.is_dir():
        raise RuleError(f"兼容性源报告路径不存在: {source_path}")
    files = sorted(
        [
            f for f in source_path.iterdir()
            if f.is_file()
            and not f.name.startswith("~$")
            and not f.name.startswith(".")
            and f.suffix.lower() in SUPPORTED_EXCEL_SUFFIXES
        ],
        key=lambda f: f.name.casefold(),
    )
    if not files:
        raise RuleError(f"兼容性源报告目录中没有可用 Excel 文件: {source_path}")
    return files


def generate_compatibility_report(task: TaskContext, source_report: Path, template: Path = COMPATIBILITY_TEMPLATE) -> Path:
    if not template.exists():
        raise RuleError(f"兼容性模板不存在: {template}")

    source_files = iter_compatibility_source_files(source_report)
    target_wb = load_workbook(template)
    update_workbook_metadata(target_wb, report_reviewer(task))

    for sheet_name in list(target_wb.sheetnames):
        if sheet_name not in KEEP_COMPATIBILITY_SHEETS:
            target_wb.remove(target_wb[sheet_name])

    for source_file in source_files:
        if source_file.suffix.lower() == ".xls":
            xls_wb = xlrd.open_workbook(str(source_file), formatting_info=True)
            content_sheets = select_compatibility_content_sheets(xls_wb.sheet_names())
            for sheet_name in content_sheets:
                target_title = unique_sheet_title(target_wb, sheet_name)
                new_sheet = target_wb.create_sheet(target_title)
                clone_xls_sheet(xls_wb.sheet_by_name(sheet_name), new_sheet)
        else:
            try:
                source_wb = load_workbook(source_file)
            except InvalidFileException as exc:
                raise RuleError(
                    f"兼容性源报告不是 openpyxl 支持的 Excel 文件: {source_file.name}"
                ) from exc
            content_sheets = select_compatibility_content_sheets(source_wb.sheetnames)
            for sheet_name in content_sheets:
                target_title = unique_sheet_title(target_wb, sheet_name)
                new_sheet = target_wb.create_sheet(target_title)
                clone_sheet(source_wb[sheet_name], new_sheet)

    actual_model = task.actual_model or task.product_model
    if is_placeholder_model(actual_model):
        raise RuleError(
            "兼容性报告的 actual_model 仍是占位值。"
            "禁止引用实测源报告文件名或历史上传报告名推断机型，请显式传入真实机型。"
        )
    file_no = f"{actual_model}-01"
    cover_ws = get_sheet(target_wb, "封面")
    outline_ws = get_sheet(target_wb, "测试大纲")
    issue_ws = get_sheet(target_wb, "问题清单")
    if cover_ws is not None:
        update_cover_sheet(cover_ws, task, file_no)
    if outline_ws is not None:
        update_outline_sheet(outline_ws, task, file_no)
        if task.version_image:
            place_version_image(outline_ws, Path(task.version_image))
    if issue_ws is not None:
        write_issue_sheet(issue_ws, task)
    for ws in target_wb.worksheets:
        if ws.title.strip() in KEEP_COMPATIBILITY_SHEETS:
            update_sheet_header_fields(ws, task, file_no)
    remove_generated_history_sheet(target_wb)

    output_name = f"{actual_model}兼容性测试报告-{normalize_result(task.result)}-{date_token(task.date_value)}.xlsx"
    output_path = build_output_path(task, output_name)
    target_wb.save(output_path)
    return output_path


def generate_pressure_report(task: TaskContext, template: Path = PRESSURE_TEMPLATE) -> Path:
    if not template.exists():
        raise RuleError(f"压力模板不存在: {template}")

    wb = load_workbook(template)
    update_workbook_metadata(wb, report_reviewer(task))

    actual_model = task.actual_model or task.product_model
    file_no = f"{actual_model}-01"
    cover_ws = get_sheet(wb, "封面")
    outline_ws = get_sheet(wb, "测试大纲")
    issue_ws = get_sheet(wb, "问题清单")
    case_ws = get_sheet(wb, "压力测试用例")
    if cover_ws is not None:
        update_cover_sheet(cover_ws, task, file_no)
    if outline_ws is not None:
        update_outline_sheet(outline_ws, task, file_no)
        set_if_present(outline_ws, "C6", task_project_stage(task))
        if task.version_image:
            place_version_image(outline_ws, Path(task.version_image))
    outline_items = pressure_outline_items(task)
    if case_ws is not None:
        compress_pressure_case_sheet(case_ws, task)
    if outline_ws is not None:
        update_pressure_outline(outline_ws, task, file_no, outline_items)
    if issue_ws is not None:
        write_single_issue_url_sheet(
            issue_ws,
            task,
            missing_message="压力测试 FAIL / 测试中断 / 测试终止 场景缺少缺陷提交 JIRA 总链接",
        )
    apply_results_to_content_sheets(wb, task)
    sync_workbook_header_fields(wb, task, file_no)
    remove_generated_history_sheet(wb)

    output_name = f"{date_token(task.date_value)}_{actual_model}压力测试报告-{normalize_result(task.result)}.xlsx"
    output_path = build_output_path(task, output_name)
    wb.save(output_path)
    return output_path


def generate_guide_report(task: TaskContext, template: Path = GUIDE_TEMPLATE) -> Path:
    if not template.exists():
        raise RuleError(f"生产指南模板不存在: {template}")

    wb = load_workbook(template)
    update_workbook_metadata(wb, report_reviewer(task))

    actual_model = task.actual_model or task.product_model
    file_no = f"{actual_model}-01"
    cover_ws = get_sheet(wb, "首页")
    outline_ws = get_sheet(wb, "测试大纲", "测试大纲 ")
    issue_ws = get_sheet(wb, "问题清单")
    if cover_ws is not None:
        update_cover_sheet(cover_ws, task, file_no)
    if outline_ws is not None:
        update_outline_sheet(outline_ws, task, file_no)
        if task.version_image:
            place_version_image(outline_ws, Path(task.version_image))
    if issue_ws is not None:
        write_issue_sheet(issue_ws, task)
    apply_results_to_content_sheets(wb, task)
    sync_workbook_header_fields(wb, task, file_no)
    remove_generated_history_sheet(wb)

    output_name = f"{date_token(task.date_value)}_{actual_model}_生产指南测试报告_{normalize_result(task.result)}.xlsx"
    output_path = build_output_path(task, output_name)
    wb.save(output_path)
    return output_path


def generate_project_report(task: TaskContext, template: Path) -> Path:
    if not template.exists():
        raise RuleError(f"项目测试模板不存在: {template}")

    wb = load_workbook(template)
    update_workbook_metadata(wb, report_reviewer(task))
    actual_model = task.actual_model or task.product_model
    file_no = f"{actual_model}-01"

    cover_ws = get_sheet(wb, "封面", "首页")
    outline_ws = get_sheet(wb, "测试大纲", "测试大纲 ")
    issue_ws = get_sheet(wb, "问题清单")
    if cover_ws is not None:
        update_cover_sheet(cover_ws, task, file_no)
    if outline_ws is not None:
        update_outline_sheet(outline_ws, task, file_no)
        set_if_present(outline_ws, "C6", task_project_stage(task))
        if task.version_image:
            place_version_image(outline_ws, Path(task.version_image))
    if issue_ws is not None:
        write_issue_sheet(issue_ws, task)
    apply_results_to_content_sheets(wb, task)
    sync_workbook_header_fields(wb, task, file_no)
    remove_generated_history_sheet(wb)

    stage = task_project_stage(task)
    output_name = f"{actual_model}_{stage}_项目测试报告_{normalize_result(task.result)}_{date_token(task.date_value)}.xlsx"
    output_path = build_output_path(task, output_name)
    wb.save(output_path)
    return output_path


def resolve_evt_dvt_header_template() -> Path:
    if PROJECT_HEADER_TEMPLATE.exists():
        return PROJECT_HEADER_TEMPLATE
    if PROJECT_HEADER_TEMPLATE_FALLBACK.exists():
        return PROJECT_HEADER_TEMPLATE_FALLBACK
    raise RuleError(
        f"EVT/DVT 项目测试报告表头模板不存在: {PROJECT_HEADER_TEMPLATE}；"
        f"兼容路径也不存在: {PROJECT_HEADER_TEMPLATE_FALLBACK}"
    )


def strip_sheet_sequence_prefix(title: str) -> str:
    return re.sub(r"^\s*\d{1,2}\s*[-_．.、]\s*", "", normalize_text(title)) or "测试用例"


def unique_sheet_title(wb: Workbook, title: str) -> str:
    base = re.sub(r'[\\/*?:\[\]]+', "_", strip_sheet_sequence_prefix(title))[:31] or "测试用例"
    if base not in wb.sheetnames:
        return base
    for index in range(2, 100):
        suffix = f"_{index}"
        candidate = f"{base[:31 - len(suffix)]}{suffix}"
        if candidate not in wb.sheetnames:
            return candidate
    raise RuleError(f"无法生成唯一 sheet 名: {title}")


def iter_evt_dvt_source_reports(path_value: str) -> list[Path]:
    path = Path(path_value)
    if not path.exists():
        raise RuleError(f"EVT/DVT 本地测试用例结果报告不存在: {path_value}")
    if path.is_file():
        if path.suffix.lower() not in SUPPORTED_EXCEL_SUFFIXES:
            raise RuleError(f"EVT/DVT 源报告格式不支持: {path.name}")
        return [path]
    if not path.is_dir():
        raise RuleError(f"EVT/DVT 源报告路径既不是文件也不是目录: {path}")
    files = sorted(
        item for item in path.rglob("*")
        if item.is_file()
        and not item.name.startswith("~$")
        and not item.name.startswith(".")
        and item.suffix.lower() in SUPPORTED_EXCEL_SUFFIXES
    )
    if not files:
        raise RuleError(f"EVT/DVT 源目录中没有可用 Excel 报告: {path}")
    return files


def remove_non_evt_dvt_header_sheets(wb: Workbook) -> None:
    for sheet_name in list(wb.sheetnames):
        if sheet_name.strip() not in KEEP_EVT_DVT_HEADER_SHEETS:
            wb.remove(wb[sheet_name])


def write_evt_dvt_issue_url_sheet(ws: Any, task: TaskContext) -> None:
    write_single_issue_url_sheet(
        ws,
        task,
        missing_message="EVT/DVT FAIL / 测试中断 / 测试终止 场景缺少缺陷提交JIRA链接",
    )


def clone_evt_dvt_source_sheet(source_ws: Any, target_ws: Any) -> None:
    clone_sheet(source_ws, target_ws)
    try:
        for dv in source_ws.data_validations.dataValidation:
            target_ws.add_data_validation(copy(dv))
    except Exception:
        pass
    try:
        for key, rules in source_ws.conditional_formatting._cf_rules.items():
            for rule in rules:
                target_ws.conditional_formatting.add(str(key.sqref), copy(rule))
    except Exception:
        pass


def is_evt_dvt_case_sheet(sheet_name: str, source_file: Path | None = None) -> bool:
    name = normalize_text(sheet_name)
    if name.strip() in EVT_DVT_SOURCE_SKIP_SHEETS:
        return False
    name_lower = name.casefold()
    if any(keyword in name_lower for keyword in EVT_DVT_SOURCE_SKIP_KEYWORDS):
        return False
    if source_file is not None and "红线" in source_file.stem:
        return True
    if "测试用例" in name or "用例" in name:
        return True
    if "测试" in name and "用例" not in name and "大纲" not in name and "问题" not in name:
        return True
    return False


def derive_evt_dvt_sheet_title(source_file: Path, sheet_name: str) -> str:
    stripped = sheet_name.strip()
    if stripped != "测试用例":
        return stripped
    stem = source_file.stem
    stem = re.sub(r"^[A-Za-z0-9_-]+[-_]", "", stem, count=1)
    stem = re.sub(r"[-_]?[Vv]\d+\.\d+.*$", "", stem)
    stem = re.sub(r"\s*\(\d+\)\s*$", "", stem)
    stem = normalize_text(stem)
    if stem and "测试用例" in stem:
        return stem
    if stem:
        return f"{stem}测试用例" if "用例" not in stem else stem
    return stripped


def copy_evt_dvt_case_sheets_after_issue(target_wb: Workbook, source_report_path: str) -> list[tuple[str, str, str]]:
    issue_ws = get_sheet(target_wb, "问题清单", "测试问题点")
    insert_index = target_wb.index(issue_ws) + 1 if issue_ws is not None else len(target_wb.worksheets)
    copied: list[tuple[str, str, str]] = []
    for path in iter_evt_dvt_source_reports(source_report_path):
        try:
            source_wb = load_workbook(path, data_only=False)
        except InvalidFileException as exc:
            raise RuleError(f"EVT/DVT 源报告不是 openpyxl 支持的 Excel 文件: {path}") from exc
        for sheet_name in source_wb.sheetnames:
            if not is_evt_dvt_case_sheet(sheet_name, source_file=path):
                continue
            desired_title = derive_evt_dvt_sheet_title(path, sheet_name)
            target_title = unique_sheet_title(target_wb, desired_title)
            new_sheet = target_wb.create_sheet(target_title, insert_index + len(copied))
            clone_evt_dvt_source_sheet(source_wb[sheet_name], new_sheet)
            copied.append((path.name, sheet_name, target_title))
    if not copied:
        raise RuleError(f"EVT/DVT 源报告未找到可复制的测试用例 sheet: {source_report_path}")
    return copied


def collect_template_result_rules(ws: Any) -> list[Any]:
    rules: list[Any] = []
    for key, rule_list in ws.conditional_formatting._cf_rules.items():
        sqref = str(key.sqref)
        if "F8" in sqref or "G3" in sqref:
            rules.extend(copy(rule) for rule in rule_list)
    return rules


def reset_evt_dvt_result_validation(ws: Any, start_row: int, end_row: int) -> None:
    preserved: list[Any] = []
    for dv in ws.data_validations.dataValidation:
        sqref_text = str(dv.sqref)
        if dv.type == "list" and ("F8" in sqref_text or "G3" in sqref_text):
            continue
        preserved.append(dv)
    ws.data_validations.dataValidation = preserved
    result_dv = DataValidation(type="list", formula1=OUTLINE_RESULT_FORMULA, allow_blank=True)
    ws.add_data_validation(result_dv)
    result_dv.add(f"F{start_row}:F{end_row}")


def reset_evt_dvt_result_conditional_formatting(
    ws: Any,
    *,
    target_range: str,
    overall_range: str,
    template_rules: list[Any],
) -> None:
    preserved: list[tuple[str, list[Any]]] = []
    for key, rules in ws.conditional_formatting._cf_rules.items():
        sqref = str(key.sqref)
        if "F8" in sqref or "G3" in sqref:
            continue
        preserved.append((sqref, [copy(rule) for rule in rules]))
    ws.conditional_formatting._cf_rules.clear()
    for sqref, rules in preserved:
        for rule in rules:
            ws.conditional_formatting.add(sqref, rule)
    for rule in template_rules:
        ws.conditional_formatting.add(target_range, copy(rule))
        ws.conditional_formatting.add(overall_range, copy(rule))
    ws.conditional_formatting.add(
        target_range,
        CellIsRule(operator="equal", formula=['"测试中断"'], fill=PatternFill(fill_type="solid", fgColor="FFFF00")),
    )
    ws.conditional_formatting.add(
        target_range,
        CellIsRule(operator="equal", formula=['"测试终止"'], fill=PatternFill(fill_type="solid", fgColor="00B0F0")),
    )


def ensure_project_outline_result_rules(ws: Any, start_row: int, end_row: int) -> None:
    """Keep project-report result cells consistent with the first result row.

    Static style copying is not enough for Excel: the green PASS fill and the
    dropdown live in conditional formatting and data validation ranges.
    """
    if end_row < start_row:
        return
    reset_evt_dvt_result_validation(ws, start_row, end_row)
    template_rules = collect_template_result_rules(ws)
    if not template_rules:
        template_rules = [
            CellIsRule(operator="equal", formula=['"FAIL"'], fill=copy(RESULT_FILL_MAP["FAIL"]), font=Font(color=RESULT_FONT_COLOR_MAP["FAIL"], bold=True)),
            CellIsRule(operator="equal", formula=['"PASS"'], fill=copy(RESULT_FILL_MAP["PASS"]), font=Font(color=RESULT_FONT_COLOR_MAP["PASS"], bold=True)),
            CellIsRule(operator="equal", formula=['"N/A"'], fill=copy(RESULT_FILL_MAP["N/A"]), font=Font(color=RESULT_FONT_COLOR_MAP["N/A"], bold=True)),
        ]
    reset_evt_dvt_result_conditional_formatting(
        ws,
        target_range=f"F{start_row}:F{end_row}",
        overall_range="G3:G5",
        template_rules=template_rules,
    )


def safe_unmerge_cells(ws: Any, ref: str) -> None:
    try:
        ws.unmerge_cells(ref)
    except Exception:
        for merged_range in list(ws.merged_cells.ranges):
            if str(merged_range) == ref:
                ws.merged_cells.ranges.remove(merged_range)
                break


def update_evt_dvt_outline_sheet(ws: Any, task: TaskContext, file_no: str) -> None:
    update_outline_sheet(ws, task, file_no)
    set_if_present(ws, "C6", task_project_stage(task))
    if task.version_image:
        place_version_image(ws, Path(task.version_image))

    items = [item for item in task.subtasks if normalize_text(item.name)]
    if not items:
        return
    start_row = 8
    sample_row = 8
    note_row = 9
    template_rules = collect_template_result_rules(ws)
    result_base_style = copy(ws.cell(sample_row, 6)._style)

    for merged_range in list(ws.merged_cells.ranges):
        min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
        if min_row >= start_row:
            safe_unmerge_cells(ws, str(merged_range))

    if len(items) > 1:
        ws.insert_rows(note_row, len(items) - 1)

    for idx, item in enumerate(items, start=1):
        row = start_row + idx - 1
        copy_row_style(ws, sample_row, row)
        for col in range(1, 8):
            set_cell_value(ws, row, col, None)
        set_cell_value(ws, row, 1, idx)
        set_cell_value(ws, row, 2, build_file_no(task.actual_model or task.product_model, idx))
        set_cell_value(ws, row, 3, item.name)
        set_cell_value(ws, row, 5, "√")
        result_cell = set_cell_value(ws, row, 6, normalize_status_for_cell(item.status))
        if not isinstance(result_cell, MergedCell):
            result_cell._style = copy(result_base_style)
        set_cell_value(ws, row, 7, None)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=4)

    note_row = start_row + len(items)
    for col in range(1, 8):
        set_cell_value(ws, note_row, col, None)
    set_cell_value(ws, note_row, 1, '注:"√"表示需要测试')
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=7)
    if ws.max_row > note_row:
        ws.delete_rows(note_row + 1, ws.max_row - note_row)

    end_row = start_row + len(items) - 1
    ensure_project_outline_result_rules(ws, start_row, end_row)


def clear_broken_workbook_refs(wb: Workbook) -> None:
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                if isinstance(value, str) and ("#REF!" in value or (value.startswith("=") and "[" in value and "]" in value)):
                    cell.value = None


def sheet_issue_url_value(ws: Any) -> str:
    columns = find_issue_sheet_columns(ws)
    description_col = columns.get("description", 4)
    return normalize_text(ws.cell(3, description_col).value)


def result_is_fail(value: Any) -> bool:
    text = normalize_text(value).upper()
    return text in {"FAIL", "测试失败"}


def _is_trial_category_sheet(sheet_title: str) -> bool:
    title = sheet_title.strip()
    return (
        title in {"DQE测试用例", "VSQA验货测试用例", "试产软件测试", "试产测试", "软件测试"}
        or "软件测试用例" in title
        or "试产测试用例" in title
        or "试产软件测试" in title
        or "验货测试用例" in title
        or ("试产" in title and "测试用例" in title)
        or ("试产" in title and "测试" in title and "大纲" not in title and "问题" not in title)
    )


def _is_evt_dvt_project(task: TaskContext) -> bool:
    # 只使用项目阶段判断，任务名称中的 EVT/DVT 字样（可能来自测试方案文件名）不作为判断依据
    return task_project_stage(task) in {"EVT", "DVT"} and not is_dvt_a6_or_later(task)


def verify_trial_fail_mappings(wb: Workbook, task: TaskContext) -> None:
    if task.test_post != "集成测试" or not is_fail_like(task.result):
        return
    if not any(normalize_text(item.summary) for item in task.issues):
        return
    if _is_evt_dvt_project(task):
        # EVT/DVT 项目报告无法通过标题可靠映射 Jira→用例行，输出以实际（源）报告为准；
        # Jira 只需挂在问题清单 sheet（generate_evt_dvt_project_report 已写入），不做行级追溯校验。
        return
    for ws in wb.worksheets:
        if ws.title.strip() in {"封面", "首页", "测试大纲", "测试大纲 ", "问题清单", "履历"}:
            continue
        mapped_result = integration_sheet_result(task, ws.title)
        if not mapped_result or normalize_result(mapped_result) != "FAIL":
            continue
        header_row, result_col = find_case_sheet_layout(ws)
        if header_row is None or result_col is None:
            continue
        allowed_fail_rows = set(build_case_sheet_issue_row_map(ws, task))
        actual_fail_rows = {
            row
            for row in iter_case_data_rows(ws, header_row, result_col)
            if result_is_fail(ws.cell(row, result_col).value)
        }
        unexpected = sorted(actual_fail_rows - allowed_fail_rows)
        if unexpected:
            raise RuleError(
                f"{ws.title} 存在无法追溯到当前 Jira 主题的 FAIL 行: {unexpected}，已阻止输出错误报告"
            )


def verify_remark_columns_blank(wb: Workbook, task: TaskContext) -> None:
    if not is_trial_report_path(task):
        return
    skip_trial_sheets = _is_evt_dvt_project(task)
    for ws in wb.worksheets:
        if skip_trial_sheets and _is_trial_category_sheet(ws.title):
            continue
        header_row, _ = find_case_sheet_layout(ws)
        if header_row is None:
            continue
        remark_col = find_case_sheet_remark_col(ws, header_row)
        if remark_col is None:
            continue
        non_blank_rows = [
            row
            for row in iter_case_data_rows(ws, header_row, remark_col)
            if normalize_text(ws.cell(row, remark_col).value)
        ]
        if non_blank_rows:
            raise RuleError(f"{ws.title} 备注列存在非空数据行: {non_blank_rows[:10]}")


def verify_issue_sheet_url(wb: Workbook, task: TaskContext) -> None:
    if not is_fail_like(task.result):
        return
    issue_ws = get_sheet(wb, "问题清单", "测试问题点")
    if issue_ws is None:
        raise RuleError("FAIL / 测试中断 / 测试终止 报告缺少问题清单 sheet")
    expected = aggregate_issue_url(task)
    actual = sheet_issue_url_value(issue_ws)
    if not expected or actual == expected:
        return
    actual_issue_id = parse_issue_id(actual)
    expected_keys = set(parse_bug_keys(expected))
    if actual_issue_id and expected_keys and actual_issue_id in expected_keys:
        return
    raise RuleError(f"问题清单 Jira URL 不符合当前任务事实。期望: {expected}；实际: {actual}")


def verify_version_image_placed(wb: Workbook, task: TaskContext) -> None:
    if not normalize_text(task.version_image):
        return
    outline_ws = get_sheet(wb, "测试大纲", "测试大纲 ")
    if outline_ws is None or not getattr(outline_ws, "_images", []):
        raise RuleError("用户提供了版本信息图片，但输出报告测试大纲中未嵌入图片")


_XML_CELL_RE = re.compile(r'<c\b((?:[^>"]|"[^"]*")*?)(?:/>|>(.*?)</c>)', re.DOTALL)
_XML_HYPERLINK_RE = re.compile(r'<hyperlink\b[^>]*\bref="([A-Z]+[0-9]+)(?::[A-Z]+[0-9]+)?"')


def verify_no_ghost_hyperlinks(output_path: Path) -> None:
    """XML 层终检：任何携带 hyperlink 的单元格必须有可见文字。

    openpyxl 回读时会在 cell.value 为 None 的情况下把 hyperlink target 回填为
    value（2026-09-03 TP040 踩坑），"空白但可点击"的幽灵链接对它不可见，
    而 Excel/WPS 会原样展示给用户。因此最终复检必须直接解析保存后的 sheet XML。
    """
    ghosts: list[str] = []
    with zipfile.ZipFile(output_path) as zf:
        # 用 zip 内的 workbook.xml + rels 建立 sheet part -> 标题 映射
        # （不能依赖 openpyxl 的 ws.path：3.1.5 会给出 sheetNone.xml 这类坏路径）
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8", "replace")
        rels_xml = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8", "replace")
        rid_to_target: dict[str, str] = {}
        for rm in re.finditer(r"<Relationship\b[^>]*>", rels_xml):
            tag = rm.group(0)
            idm = re.search(r'Id="([^"]+)"', tag)
            tgt = re.search(r'Target="([^"]+)"', tag)
            if idm and tgt:
                target = tgt.group(1).lstrip("/")
                if not target.startswith("xl/"):
                    target = "xl/" + target
                rid_to_target[idm.group(1)] = target
        sheet_parts: dict[str, str] = {}
        for sm in re.finditer(r"<sheet\b[^>]*?/?>", wb_xml):
            tag = sm.group(0)
            nm = re.search(r'name="([^"]+)"', tag)
            rid = re.search(r'r:id="([^"]+)"', tag)
            if nm and rid and rid.group(1) in rid_to_target:
                sheet_parts[rid_to_target[rid.group(1)]] = nm.group(1)
        for part, title in sheet_parts.items():
            if not re.match(r"xl/worksheets/sheet\d+\.xml$", part):
                continue
            xml = zf.read(part).decode("utf-8", "replace")
            refs = _XML_HYPERLINK_RE.findall(xml)
            if not refs:
                continue
            cells: dict[str, str] = {}
            for m in _XML_CELL_RE.finditer(xml):
                attrs, body = m.group(1), m.group(2) or ""
                rm = re.search(r'\br="([A-Z]+[0-9]+)"', attrs)
                if rm:
                    cells[rm.group(1)] = body
            for ref in refs:
                anchor = ref.split(":")[0]
                body = cells.get(anchor)
                if body is None:
                    has_text = False
                elif re.search(r"<v>\s*[!-~]", body):  # 非空 <v>（数字或共享字符串索引）
                    has_text = True
                else:
                    tm = re.search(r"<t[^>]*>(.*?)</t>", body, re.DOTALL)
                    has_text = bool(tm and tm.group(1).strip())
                if not has_text:
                    ghosts.append(f"{title}!{anchor}")
    if ghosts:
        raise RuleError(
            "幽灵链接自检失败（单元格带超链接但无可见文字，Excel 中显示空白却可点击）: "
            + "、".join(ghosts[:20])
        )


def verify_no_stale_result_tokens(wb: Workbook) -> None:
    """生成后终检：被清空的模板历史结果列（测试数据/执行方式）不允许残留
    PASS/FAIL 类整值——clear_remark_data_columns 的清除必须真正落地。
    （实际结果由生成器主动回写，不在本检查范围。）"""
    violations: list[str] = []
    for ws in wb.worksheets:
        header_cells: list[tuple[int, int]] = []
        for row in ws.iter_rows():
            for cell in row:
                if normalize_text(cell.value) in {"测试数据", "执行方式"}:
                    header_cells.append((cell.row, cell.column))
        for header_row, col in header_cells:
            for row in range(header_row + 1, ws.max_row + 1):
                value = ws.cell(row, col).value
                if _is_stale_result_value(value):
                    violations.append(
                        f"{ws.title}!{get_column_letter(col)}{row}={normalize_text(value)}"
                    )
    if violations:
        raise RuleError(
            "结果残留自检失败（测试数据/执行方式列不允许残留模板历史 PASS/FAIL）: "
            + "、".join(violations[:20])
        )


def verify_generated_report(output_path: Path, task: TaskContext) -> None:
    wb = load_workbook(output_path, data_only=False)
    verify_version_image_placed(wb, task)
    verify_issue_sheet_url(wb, task)
    verify_trial_fail_mappings(wb, task)
    if not _is_evt_dvt_project(task):
        # EVT/DVT 以测试员源报告为准，其结果列是真实数据而非模板残留，不做残留拦截
        verify_no_stale_result_tokens(wb)
    verify_no_ghost_hyperlinks(output_path)


def finish_generated_report(output_path: Path, task: TaskContext) -> Path:
    verify_generated_report(output_path, task)
    return output_path


def generate_evt_dvt_project_report(task: TaskContext, template: Path) -> Path:
    if not template.exists():
        raise RuleError(f"EVT/DVT 项目测试模板不存在: {template}")
    if not task.source_report:
        raise RuleError("项目测试报告必须提供本地测试用例结果报告路径")

    wb = load_workbook(template)
    update_workbook_metadata(wb, report_reviewer(task))
    remove_non_evt_dvt_header_sheets(wb)

    actual_model = task.actual_model or task.product_model
    file_no = f"{actual_model}-01"
    cover_ws = get_sheet(wb, "封面", "首页")
    outline_ws = get_sheet(wb, "测试大纲", "测试大纲 ")
    issue_ws = get_sheet(wb, "问题清单", "测试问题点")
    if cover_ws is not None:
        update_cover_sheet(cover_ws, task, file_no)
    if outline_ws is not None:
        update_evt_dvt_outline_sheet(outline_ws, task, file_no)
    if issue_ws is not None:
        write_evt_dvt_issue_url_sheet(issue_ws, task)

    copy_evt_dvt_case_sheets_after_issue(wb, task.source_report)
    remove_generated_history_sheet(wb)
    clear_broken_workbook_refs(wb)

    stage = task_project_stage(task)
    output_name = f"{actual_model}_{stage}_项目测试报告_{normalize_result(task.result)}_{date_token(task.date_value)}.xlsx"
    output_path = build_output_path(task, output_name)
    wb.save(output_path)
    return output_path


def generate_trial_report(task: TaskContext, template: Path) -> Path:
    if not template.exists():
        raise RuleError(f"试产模板不存在: {template}")

    wb = load_workbook(template)
    update_workbook_metadata(wb, report_reviewer(task))
    actual_model = task.actual_model or task.product_model
    file_no = f"{actual_model}-01"

    cover_ws = get_sheet(wb, "封面", "首页")
    outline_ws = get_sheet(wb, "测试大纲", "测试大纲 ")
    issue_ws = get_sheet(wb, "问题清单")
    if cover_ws is not None:
        update_cover_sheet(cover_ws, task, file_no)
    if outline_ws is not None:
        update_outline_sheet(outline_ws, task, file_no)
        update_integration_outline(outline_ws, task, file_no)
        set_if_present(outline_ws, "C6", trial_stage_text(task))
        if task.version_image:
            place_version_image(outline_ws, Path(task.version_image))
    if issue_ws is not None:
        write_trial_issue_url_sheet(issue_ws, task)
    # 先清空模板中的旧备注数据，再写入 Jira 映射（顺序不能反，否则映射会被清空）
    clear_remark_data_columns(wb)
    apply_results_to_content_sheets(wb, task)
    sync_workbook_header_fields(wb, task, file_no)
    if outline_ws is not None:
        set_if_present(outline_ws, "C6", trial_stage_text(task))
    remove_unrequested_integration_sheets(wb, task)
    remove_generated_history_sheet(wb)

    output_name = f"{actual_model}_试产测试报告_{normalize_result(task.result)}_{date_token(task.date_value)}.xlsx"
    output_path = build_output_path(task, output_name)
    wb.save(output_path)
    return output_path


def create_execution_plan(task: TaskContext, decision: RouteDecision) -> dict[str, Any]:
    return {
        "ptc_url": PTC_URL,
        "task": asdict(task),
        "route": asdict(decision),
        "constraints": {
            "output_dir": str(OUTPUT_DIR),
            "version_image_range": VERSION_IMAGE_RANGE,
            "template_refresh_policy": TEMPLATE_REFRESH_POLICY,
            "single_final_file_only": True,
            "jira_required_when_fail_like": is_fail_like(task.result),
        },
    }


def has_pid_content(task: TaskContext) -> bool:
    return any_subtask_matches(task.subtasks, PID_KEYWORDS)


def has_project_id_pid_content(task: TaskContext) -> bool:
    """检查子任务是否包含 Project ID 相关内容（用于选择 Project ID PID 模板）。"""
    subtask_text = " ".join(normalize_text(s.name) for s in task.subtasks).casefold()
    return "project id" in subtask_text or "projectid" in subtask_text


def pick_pid_template(task: TaskContext) -> Path:
    """根据子任务类型选择 PID 模板：
    - Project ID 相关 → 海外_project ID 测试用例 V1.1-20251009.xlsx
    - PID 差异/PID 测试等 → 量产 PID 测试--PASS.xlsx（默认）
    """
    if has_project_id_pid_content(task) and PROJECT_ID_PID_TEMPLATE.exists():
        return PROJECT_ID_PID_TEMPLATE
    return PID_TEMPLATE


def has_region_file_content(task: TaskContext) -> bool:
    return any_subtask_matches(task.subtasks, REGION_FILE_KEYWORDS)


def has_guide_content(task: TaskContext) -> bool:
    return any_subtask_matches(task.subtasks, GUIDE_KEYWORDS)


def has_trial_content(task: TaskContext) -> bool:
    return any_subtask_matches(task.subtasks, TRIAL_KEYWORDS)


def has_module_content(task: TaskContext) -> bool:
    return any_subtask_matches(task.subtasks, MODULE_KEYWORDS)


def has_high_frequency_content(task: TaskContext) -> bool:
    return any("高频画面" in normalize_text(item.name) for item in task.subtasks)


def has_pc_module_content(task: TaskContext) -> bool:
    return any(
        "pc模块" in normalize_match_text(item.name)
        or "ops模块" in normalize_match_text(item.name)
        for item in task.subtasks
    )


def should_merge_trial_related_content(task: TaskContext) -> bool:
    return is_trial_report_path(task) and len(task.subtasks) > 1


_STRUCTURAL_SHEET_NAMES = {
    "封面", "首页", "测试大纲", "测试大纲 ", "问题清单", "测试问题点",
    "测试问题点 ", "修订", "修订 ", "修订履历", "迭代履历", "履历", "设备清单",
}


def _strip_test_suffixes(text: str) -> str:
    for suffix in ("测试用例", "用例测试", "功能测试", "测试", "用例"):
        if text.endswith(suffix) and len(text) > len(suffix):
            return text[:-len(suffix)]
    return text


def _content_sheet_has_matching_subtask(sheet_title: str, task: TaskContext) -> bool:
    normalized = sheet_title.strip()
    if normalized in _STRUCTURAL_SHEET_NAMES:
        return True
    if _is_trial_category_sheet(normalized):
        if has_trial_content(task) or is_trial_report_path(task):
            return True
        # 任务名型号匹配试产模板时（如 IFP41、CGXXVT），保留试产类别 sheet
        task_text_lower = f"{task.task_name} {task.product_model} {task.actual_model or ''}".casefold()
        if re.search(r"ifp\d+|cgxx\w+", task_text_lower):
            return True
        trial_sheet_keywords = ("dqe", "vsqa", "验货", "软件测试", "软件用例")
        subtask_text_all = normalize_match_text(" ".join(normalize_text(s.name) for s in task.subtasks))
        if any(kw in subtask_text_all for kw in trial_sheet_keywords):
            return True
        return False
    title_text = normalize_match_text(normalized)
    title_core = _strip_test_suffixes(title_text)
    for subtask in task.subtasks:
        subtask_text = normalize_match_text(subtask.name)
        if not subtask_text:
            continue
        subtask_core = _strip_test_suffixes(subtask_text)
        if title_text in subtask_text or subtask_text in title_text:
            return True
        if title_core and len(title_core) >= 2 and (title_core in subtask_text or title_core in subtask_core):
            return True
        if subtask_core and len(subtask_core) >= 2 and (subtask_core in title_text or subtask_core in title_core):
            return True
    return False


def remove_unrequested_integration_sheets(wb: Workbook, task: TaskContext) -> None:
    for sheet_name in list(wb.sheetnames):
        normalized = sheet_name.strip()
        upper = normalized.upper()
        remove = False
        if normalized == "高频画面测试判定" and not has_high_frequency_content(task):
            remove = True
        elif normalized == "PC模块测试" and not has_pc_module_content(task):
            remove = True
        elif ("PROJECT ID" in upper or "PROJECTID" in upper) and not has_project_id_content(task):
            remove = True
        elif normalized == "生产指南" and not has_guide_content(task):
            remove = True
        elif "区域文件测试用例" in normalized and not has_region_file_content(task):
            remove = True
        elif not remove and normalized not in _STRUCTURAL_SHEET_NAMES:
            if not _content_sheet_has_matching_subtask(sheet_name, task):
                remove = True
        if remove and normalized not in {"封面", "首页", "测试大纲", "问题清单"}:
            wb.remove(wb[sheet_name])


def merge_project_related_content(wb: Workbook, task: TaskContext) -> None:
    if not has_module_content(task) and not has_project_id_content(task):
        return
    project_templates = list_templates(INTEGRATION_PROJECT_DIR)
    subtask_text = " ".join(compact_subtask_names(task.subtasks)).casefold()
    if has_project_id_content(task):
        merged_project_id = False
        project_id_candidates: list[Path] = []
        for template in project_templates:
            source_wb = load_workbook(template, read_only=True)
            sheet = get_sheet(source_wb, "Project ID测试用例", "ProjectID测试用例")
            if sheet is None:
                continue
            project_id_candidates.append(template)
        if project_id_candidates:
            best_template = sorted(
                project_id_candidates,
                key=lambda item: (score_template(item, task), item.name),
                reverse=True,
            )[0]
            source_wb = load_workbook(best_template, read_only=True)
            sheet = get_sheet(source_wb, "Project ID测试用例", "ProjectID测试用例")
            merge_content_sheet_from_template(wb, best_template, sheet.title)
            merged_project_id = True
        if not merged_project_id:
            raise RuleError(f"未找到包含 Project ID测试用例 sheet 的项目模板: {INTEGRATION_PROJECT_DIR}")
    if "pc模块" in subtask_text or "pc 模块" in subtask_text:
        for template in project_templates:
            source_wb = load_workbook(template, read_only=True)
            if get_sheet(source_wb, "PC模块测试") is None:
                continue
            merge_content_sheet_from_template(wb, template, "PC模块测试")
            return
        raise RuleError(f"未找到包含 PC模块测试 sheet 的项目模板: {INTEGRATION_PROJECT_DIR}")
    if "高频画面" in subtask_text:
        for template in project_templates:
            source_wb = load_workbook(template, read_only=True)
            if get_sheet(source_wb, "高频画面测试判定") is None:
                continue
            merge_content_sheet_from_template(wb, template, "高频画面测试判定")
            break


def extract_ptc_ids(instruction: str) -> list[str]:
    seen: set[str] = set()
    ids: list[str] = []
    pattern = re.compile(r"PTC(?:-TA)?-\d{8}(?:-\d{3})?-TP\d{3}", re.IGNORECASE)
    for match in pattern.findall(instruction):
        normalized = match.upper()
        if normalized not in seen:
            seen.add(normalized)
            ids.append(normalized)
    return ids


def get_requests_module():
    import os
    # 核心修复：针对单层/双层代理环境的终极解决办法。
    # 强制让 Python 在执行此脚本时，完全无视系统的 HTTP/HTTPS 代理。
    # 这样请求内部域名（cvte.cn / cvte.com）就会直接走 VPN 的底层网卡，而不被代理软件拦截和意外掐断。
    os.environ["no_proxy"] = "cvte.cn,cvte.com,localhost,127.0.0.1,*"
    os.environ["NO_PROXY"] = "cvte.cn,cvte.com,localhost,127.0.0.1,*"

    try:
        import requests
        import ssl
        import urllib3.util.ssl_
        from requests.adapters import HTTPAdapter

        # 兼容 Python 3.13 严格的 SSL 校验机制（保留底层补丁，双保险应对老旧服务器）
        if not hasattr(HTTPAdapter, '_cvte_ssl_patched'):
            _orig_init = HTTPAdapter.init_poolmanager

            def _patched_init(self, connections, maxsize, block=False, **pool_kwargs):
                ctx = urllib3.util.ssl_.create_urllib3_context()
                if hasattr(ssl, 'OP_IGNORE_UNEXPECTED_EOF'):
                    ctx.options |= ssl.OP_IGNORE_UNEXPECTED_EOF
                pool_kwargs['ssl_context'] = ctx
                _orig_init(self, connections, maxsize, block=block, **pool_kwargs)

            HTTPAdapter.init_poolmanager = _patched_init
            HTTPAdapter._cvte_ssl_patched = True

    except ImportError as exc:
        raise RuleError("自动拉取 PTC 数据依赖 requests，请先安装: pip install requests") from exc
    
    return requests


def build_ptc_auth_headers(token: str, extra_headers: dict[str, str] | None = None) -> dict[str, str]:
    headers = dict(extra_headers or {})
    headers["authorization"] = f"Token {token}"
    return headers


def parse_json_safely(response: Any) -> Any:
    try:
        return response.json()
    except Exception:  # noqa: BLE001
        return None


def payload_text(payload: Any) -> str:
    if payload is None:
        return ""
    if isinstance(payload, str):
        return payload
    try:
        return json.dumps(payload, ensure_ascii=False)
    except TypeError:
        return str(payload)


def is_ptc_auth_failure(response: Any, payload: Any) -> bool:
    if getattr(response, "status_code", None) in {401, 403}:
        return True
    text = payload_text(payload).casefold()
    return any(keyword.casefold() in text for keyword in PTC_AUTH_FAILURE_KEYWORDS)


def ptc_error_message(response: Any, payload: Any) -> str:
    body = payload_text(payload).strip()
    if body:
        return body
    return f"HTTP {getattr(response, 'status_code', 'unknown')}"


def read_cached_ptc_token() -> str:
    if not PTC_TOKEN_CACHE_PATH.exists():
        return ""
    try:
        payload = json.loads(PTC_TOKEN_CACHE_PATH.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return ""
    return normalize_text(payload.get("token"))


def persist_ptc_token(token: str, source: str = "") -> str:
    global PTC_RUNTIME_TOKEN
    normalized = normalize_text(token)
    if not normalized:
        return ""
    PTC_RUNTIME_TOKEN = normalized
    os.environ["PTC_TOKEN"] = normalized
    PTC_TOKEN_CACHE_PATH.parent.mkdir(parents=True, exist_ok=True)
    cache_payload = {
        "token": normalized,
        "source": source,
        "updated_at": datetime.now().isoformat(timespec="seconds"),
    }
    PTC_TOKEN_CACHE_PATH.write_text(json.dumps(cache_payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return normalized


def iter_ptc_token_candidates(explicit_token: str | None) -> list[tuple[str, str]]:
    pairs = [
        (explicit_token or "", "explicit"),
        (PTC_RUNTIME_TOKEN or "", "runtime"),
        (os.environ.get("PTC_TOKEN") or "", "env:PTC_TOKEN"),
        (os.environ.get("VISUALQA_TOKEN") or "", "env:VISUALQA_TOKEN"),
        (read_cached_ptc_token(), "cache"),
        (DEFAULT_PTC_TOKEN, "default"),
    ]
    seen: set[str] = set()
    candidates: list[tuple[str, str]] = []
    for raw_token, source in pairs:
        token = normalize_text(raw_token)
        if token and token not in seen:
            seen.add(token)
            candidates.append((token, source))
    return candidates


def validate_ptc_token(token: str) -> tuple[bool, str]:
    requests = get_requests_module()
    params = {
        "pageNo": 1,
        "pageSize": 1,
        "productModel": "",
        "testPost": "",
        "projectType": "",
        "testTaskName": "",
        "testPlanIdentifier": "",
        "testTaskState": "",
        "testSubTaskState": "",
        "testPmName": "",
        "assignerName": "",
        "reporterNameAccount": "",
    }
    try:
        response = requests.get(
            PTC_PLAN_API_URL,
            params=params,
            headers=build_ptc_auth_headers(token),
            timeout=PTC_PROBE_TIMEOUT_SECONDS,
        )
    except requests.RequestException as exc:
        raise RuleError(f"PTC 接口访问失败: {exc}") from exc
    payload = parse_json_safely(response)
    if is_ptc_auth_failure(response, payload):
        return False, ptc_error_message(response, payload)
    if not response.ok:
        raise RuleError(f"PTC 接口访问失败: HTTP {response.status_code} - {payload_text(payload) or response.text[:200]}")
    if isinstance(payload, dict) and payload.get("success") is False:
        raise RuleError(f"PTC 登录状态探测失败: {payload_text(payload)}")
    return True, "PTC 已登录"


def activate_chrome_window() -> None:
    if sys.platform != "darwin":
        return
    try:
        subprocess.run(
            ["osascript", "-e", 'tell application "Google Chrome" to activate'],
            check=False,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
    except OSError:
        return


def launch_chrome_login(timeout_seconds: int = PTC_LOGIN_TIMEOUT_SECONDS) -> str:
    try:
        from selenium import webdriver
        from selenium.common.exceptions import WebDriverException
    except ImportError as exc:
        raise RuleError("自动拉起 Chrome 登录依赖 selenium，请先安装: pip install selenium") from exc

    PTC_CHROME_PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    options = webdriver.ChromeOptions()
    options.add_argument(f"--user-data-dir={PTC_CHROME_PROFILE_DIR}")
    options.add_argument("--start-maximized")
    
    # ======= 核心修正：代理环境特供 =======
    # 强制 Selenium 启动的 Chrome 无视所有的系统代理软件（Clash/V2ray等）
    # 要求它强制走直连，这样就能通过 EasyConnect/GlobalProtect 等 VPN 访问内网
    options.add_argument("--no-proxy-server")
    options.add_argument("--proxy-server='direct://'")
    options.add_argument("--proxy-bypass-list=*")
    # ==================================

    # Chrome 刚升级后 selenium-manager 需联网匹配/下载驱动，慢网下会静默数分钟——必须提前告知用户。
    print("正在启动 Chrome 自动登录（若 Chrome 刚升级，首次需联网下载驱动，可能耗时数分钟，请耐心等待）…", flush=True)
    try:
        driver = webdriver.Chrome(options=options)
    except WebDriverException as exc:
        raise RuleError(f"无法启动 Chrome 自动登录流程: {exc}") from exc

    try:
        driver.get(PTC_LOGIN_URL)
        activate_chrome_window()
        print("检测到 PTC 未登录或令牌失效，已自动拉起 Chrome。请在浏览器中完成登录。")
        deadline = time.time() + max(30, timeout_seconds)
        last_seen_token = ""
        while time.time() < deadline:
            cookie = driver.get_cookie(PTC_TOKEN_COOKIE_NAME)
            candidate = normalize_text((cookie or {}).get("value"))
            if candidate and candidate != last_seen_token:
                last_seen_token = candidate
                is_valid, _ = validate_ptc_token(candidate)
                if is_valid:
                    return persist_ptc_token(candidate, source="chrome-login")
            time.sleep(1)
        raise RuleError(f"等待 Chrome 登录超时：{timeout_seconds} 秒内未检测到有效登录状态")
    finally:
        try:
            driver.quit()
        except Exception:  # noqa: BLE001
            pass


def ensure_valid_ptc_token(
    explicit_token: str | None,
    *,
    allow_login: bool = True,
    force_login: bool = False,
) -> str:
    last_invalid_message = "未找到可用的 PTC token"
    if not force_login:
        for token, source in iter_ptc_token_candidates(explicit_token):
            is_valid, message = validate_ptc_token(token)
            if is_valid:
                return persist_ptc_token(token, source=source)
            last_invalid_message = f"{source} token 无效: {message}"
    if allow_login:
        print(f"未检测到有效 PTC 登录（{last_invalid_message}），转入自动登录流程。", flush=True)
        return launch_chrome_login()
    raise RuleError(last_invalid_message)


def resolve_token(explicit_token: str | None) -> str:
    return ensure_valid_ptc_token(explicit_token, allow_login=True)


def get_ptc_auth_status(explicit_token: str | None = None) -> dict[str, Any]:
    candidates = iter_ptc_token_candidates(explicit_token)
    if not candidates:
        return {
            "logged_in": False,
            "token_valid": False,
            "message": "当前未发现可用 token；生成时会自动拉起 Chrome 登录",
            "token_source": "",
        }
    last_message = ""
    last_source = ""
    for token, source in candidates:
        last_source = source
        try:
            is_valid, message = validate_ptc_token(token)
        except RuleError as exc:
            last_message = str(exc)
            continue
        if is_valid:
            persist_ptc_token(token, source=source)
            return {
                "logged_in": True,
                "token_valid": True,
                "message": message,
                "token_source": source,
            }
        last_message = f"{source} token 已失效，生成时会自动拉起 Chrome 登录"
    return {
        "logged_in": False,
        "token_valid": False,
        "message": last_message or "当前登录状态不可用，生成时会自动拉起 Chrome 登录",
        "token_source": last_source,
    }


def ptc_request_json(
    method: str,
    url: str,
    *,
    token: str | None = None,
    allow_auto_login: bool = True,
    retry_on_auth_failure: bool = True,
    **kwargs: Any,
) -> Any:
    requests = get_requests_module()
    active_token = PTC_RUNTIME_TOKEN or normalize_text(token) or os.environ.get("PTC_TOKEN") or read_cached_ptc_token()
    if not active_token:
        active_token = ensure_valid_ptc_token(None, allow_login=allow_auto_login)

    timeout = kwargs.pop("timeout", 30)
    connect_timeout = min(timeout, 15) if isinstance(timeout, (int, float)) else 15
    read_timeout = timeout if isinstance(timeout, (int, float)) else 30
    headers = dict(kwargs.pop("headers", {}) or {})

    def send(current_token: str) -> tuple[Any, Any]:
        response = requests.request(
            method=method,
            url=url,
            headers=build_ptc_auth_headers(current_token, headers),
            timeout=(connect_timeout, read_timeout),
            **kwargs,
        )
        return response, parse_json_safely(response)

    response, payload = send(active_token)
    if is_ptc_auth_failure(response, payload):
        if not retry_on_auth_failure:
            raise RuleError(f"PTC 登录已失效: {ptc_error_message(response, payload)}")
        refreshed_token = ensure_valid_ptc_token(
            active_token,
            allow_login=allow_auto_login,
            force_login=True,
        )
        response, payload = send(refreshed_token)
        if is_ptc_auth_failure(response, payload):
            raise RuleError(f"PTC 登录恢复后仍失败: {ptc_error_message(response, payload)}")
        active_token = refreshed_token
    if not response.ok:
        raise RuleError(f"PTC 请求失败: HTTP {response.status_code} - {payload_text(payload) or response.text[:200]}")
    persist_ptc_token(active_token, source="runtime")
    return payload


def infer_actual_model(record: dict[str, Any]) -> str:
    product_model = normalize_text(record.get("productModel"))
    if product_model:
        return product_model
    testport_name = normalize_text(record.get("testportName"))
    if testport_name:
        patterns = [
            r"^([A-Za-z0-9_-]+)量产测试PID",
            r"^([A-Za-z0-9_-]+)兼容性测试报告",
            r"^\d{8}_([A-Za-z0-9_-]+)_生产指南测试报告",
            r"^\d{8}_([A-Za-z0-9_-]+)压力测试报告",
        ]
        for pattern in patterns:
            match = re.search(pattern, testport_name)
            if match:
                return match.group(1)
    return product_model


def compatibility_search_roots() -> list[Path]:
    roots = [
        BASE_DIR,
        OUTPUT_DIR,
        Path.home() / "Desktop",
        Path.home() / "Downloads",
        Path.home() / "Documents",
    ]
    seen: set[Path] = set()
    unique: list[Path] = []
    for root in roots:
        if root not in seen and root.exists():
            seen.add(root)
            unique.append(root)
    return unique


def extract_embedded_xlsx_names(text: str) -> list[str]:
    names: list[str] = []
    seen: set[str] = set()
    for match in re.findall(r"([^\[\]【】]+?\.xlsx)", text, flags=re.IGNORECASE):
        name = normalize_text(match)
        if name and name not in seen:
            seen.add(name)
            names.append(name)
    return names


def find_existing_file_by_name(file_name: str, roots: list[Path]) -> list[Path]:
    hits: list[Path] = []
    for root in roots:
        hits.extend(path for path in root.rglob(file_name) if path.is_file())
    return hits


def compatibility_candidate_paths(task: TaskContext) -> list[Path]:
    roots = compatibility_search_roots()
    candidates: list[Path] = []
    seen: set[Path] = set()

    def add(path: Path) -> None:
        resolved = path.resolve()
        if resolved == COMPATIBILITY_TEMPLATE.resolve():
            return
        if resolved not in seen and path.is_file():
            seen.add(resolved)
            candidates.append(path)

    for file_name in extract_embedded_xlsx_names(task.task_name):
        for path in find_existing_file_by_name(file_name, roots):
            add(path)

    model_tokens = [normalize_text(task.actual_model), normalize_text(task.product_model)]
    for root in roots:
        for path in root.rglob("*.xlsx"):
            name = path.name
            if "兼容性" not in name:
                continue
            if not any(token and token.casefold() in name.casefold() for token in model_tokens):
                continue
            add(path)
    return sorted(candidates, key=lambda path: path.stat().st_mtime, reverse=True)


def pick_best_compatibility_file(paths: list[Path], task: TaskContext) -> Path | None:
    if not paths:
        return None

    def score(path: Path) -> tuple[int, float]:
        name = path.name.casefold()
        points = 0
        embedded_names = extract_embedded_xlsx_names(task.task_name)
        if any(item.casefold() == path.name.casefold() for item in embedded_names):
            points += 1000
        actual_model = normalize_text(task.actual_model).casefold()
        product_model = normalize_text(task.product_model).casefold()
        if actual_model and actual_model in name:
            points += 200
        if product_model and product_model in name:
            points += 120
        if "兼容性" in name:
            points += 80
        if "report" in name or "报告" in name:
            points += 20
        return (points, path.stat().st_mtime)

    return sorted(paths, key=score, reverse=True)[0]


def resolve_compatibility_source_path(path: Path, task: TaskContext) -> Path:
    if path.is_file():
        return path
    if path.is_dir():
        candidates = sorted(
            [item for item in path.rglob("*.xlsx") if item.is_file()],
            key=lambda item: item.stat().st_mtime,
            reverse=True,
        )
        picked = pick_best_compatibility_file(candidates, task)
        if picked is not None:
            return picked
    raise RuleError(f"兼容性源报告不存在或不是可用 Excel 文件: {path}")


def resolve_compatibility_source_report(task: TaskContext) -> str:
    if task.test_post != "兼容性测试":
        return task.source_report or ""
    if normalize_text(task.source_report):
        source_path = Path(task.source_report)
        if source_path.exists():
            return str(resolve_compatibility_source_path(source_path, task))
    candidates = compatibility_candidate_paths(task)
    picked = pick_best_compatibility_file(candidates, task)
    if picked is not None:
        return str(picked)
    raise RuleError(
        f"兼容性任务未找到可用 source_report。任务: {task.plan_id}；"
        f"已尝试从任务名中的源文件名和本地兼容性报告候选自动匹配。"
    )


def fetch_test_plan_record(token: str, plan_id: str) -> dict[str, Any]:
    params = {
        "pageNo": 1,
        "pageSize": 15,
        "productModel": "",
        "testPost": "",
        "projectType": "",
        "testTaskName": "",
        "testPlanIdentifier": plan_id,
        "testTaskState": "",
        "testSubTaskState": "",
        "assignerName": "",
        "reporterNameAccount": "",
    }
    print(f"正在从 PTC 获取任务信息: {plan_id}...")
    payload = ptc_request_json("GET", PTC_PLAN_API_URL, token=token, params=params, timeout=30)
    if not payload.get("success"):
        raise RuleError(f"获取主任务失败: {plan_id} - {payload}")
    data = payload.get("data") or []
    if not data:
        raise RuleError(f"未找到测试计划: {plan_id}")
    return data[0]


def record_matches_target_date(record: dict[str, Any], target_date: str) -> bool:
    date_fields = (
        "testplanActStartDate",
        "testplanStartDate",
        "testplanActStopDate",
        "testplanStopDate",
        "startDate",
        "endDate",
        "planStartDate",
        "planEndDate",
    )
    return any(iso_date_token(normalize_text(record.get(field))) == target_date for field in date_fields)


def fetch_test_plan_records_for_date(
    token: str,
    target_date: str,
    *,
    tester: str = DEFAULT_TESTER,
) -> list[dict[str, Any]]:
    page_no = 1
    page_size = 200
    matched: list[dict[str, Any]] = []
    seen_ids: set[str] = set()
    while True:
        params = {
            "pageNo": page_no,
            "pageSize": page_size,
            "productModel": "",
            "testPost": "",
            "projectType": "",
            "testTaskName": "",
            "testPlanIdentifier": "",
            "testTaskState": "",
            "testSubTaskState": "",
            "testPmName": "",
            "assignerName": tester,
            "reporterNameAccount": "",
        }
        payload = ptc_request_json("GET", PTC_PLAN_API_URL, token=token, params=params, timeout=30)
        if not payload.get("success"):
            raise RuleError(f"按日期获取 PTC 任务失败: {target_date} - {payload}")
        data = payload.get("data") or []
        for record in data:
            plan_id = normalize_text(record.get("testPlanIdentifier"))
            if plan_id and plan_id not in seen_ids and record_matches_target_date(record, target_date):
                seen_ids.add(plan_id)
                matched.append(record)
        if len(data) < page_size:
            break
        page_no += 1
        if page_no > 50:
            raise RuleError(f"按日期检索 PTC 任务页数过多，已停止: {target_date}")
    if not matched:
        raise RuleError(f"未在 PTC 中找到 {target_date} 经办人 {tester} 的真实任务")
    return matched


def fetch_test_subtasks(token: str, testplan_id: int, test_post: str) -> list[dict[str, Any]]:
    print(f"正在获取测试子任务 (ID: {testplan_id})...")
    params = {
        "pageNo": 1,
        "pageSize": 200,
        "testplanId": testplan_id,
        "testPost": test_post,
    }
    payload = ptc_request_json("GET", PTC_SUB_PLAN_API_URL, token=token, params=params, timeout=30)
    if not payload.get("success"):
        raise RuleError(f"获取子任务失败: {testplan_id} - {payload}")
    return payload.get("data") or []


def task_result_from_record(record: dict[str, Any]) -> str:
    state = normalize_text(record.get("testTaskState"))
    if "PASS" in state.upper():
        return "PASS"
    if "FAIL" in state.upper():
        return "FAIL"
    if "测试中断" in state:
        return "测试中断"
    if "测试终止" in state:
        return "测试终止"
    return "PASS"


def subtask_status_from_record(record: dict[str, Any]) -> str:
    state = normalize_text(record.get("testSubtaskState"))
    if "PASS" in state.upper():
        return "PASS"
    if "FAIL" in state.upper():
        return "FAIL"
    if "测试中断" in state:
        return "测试中断"
    if "测试终止" in state:
        return "测试终止"
    return state or "PASS"


def first_record_text(record: dict[str, Any], *keys: str) -> str:
    for key in keys:
        value = normalize_text(record.get(key))
        if value:
            return value
    return ""


def project_stage_from_record(record: dict[str, Any]) -> str:
    return first_record_text(
        record,
        "projectStage",
        "projectPhase",
        "projectStageName",
        "projectPhaseName",
        "stageName",
        "phaseName",
        "projectStageRemark",
        "projectPhaseRemark",
        "项目阶段",
    )


def bug_links_from_record(record: dict[str, Any]) -> Any:
    value = record.get("bugLinks")
    if isinstance(value, list):
        return [normalize_text(item) for item in value if normalize_text(item)]
    return normalize_text(value)


def build_task_context_from_ptc(plan_record: dict[str, Any], subtask_records: list[dict[str, Any]]) -> TaskContext:
    jira_url = normalize_text(plan_record.get("jiraSpaceNumber")) or normalize_text(plan_record.get("testBugs"))
    bug_links = bug_links_from_record(plan_record)
    task_result = task_result_from_record(plan_record)
    issues: list[IssueItem] = []

    subtasks = [
        SubTask(
            name=normalize_text(item.get("testSubtaskName")),
            status=subtask_status_from_record(item),
            note=normalize_text(item.get("specialInstructions")),
        )
        for item in subtask_records
        if normalize_text(item.get("testSubtaskName"))
    ]

    task = TaskContext(
        plan_id=normalize_text(plan_record.get("testPlanIdentifier")),
        task_name=normalize_text(plan_record.get("testTaskName")),
        product_model=normalize_text(plan_record.get("productModel")),
        actual_model=infer_actual_model(plan_record),
        test_post=normalize_text(plan_record.get("testPost")),
        result=task_result,
        tester=normalize_text(plan_record.get("assignerName")) or DEFAULT_TESTER,
        reporter=DEFAULT_REVIEWER,
        date_value=normalize_text(plan_record.get("testplanActStopDate")) or normalize_text(plan_record.get("testplanStopDate")),
        actual_start_value=normalize_text(plan_record.get("testplanActStartDate")) or normalize_text(plan_record.get("testplanStartDate")),
        project_stage=project_stage_from_record(plan_record),
        jira_url=jira_url if task_result != "PASS" else "",
        bug_links=bug_links if task_result != "PASS" else "",
        version_image="",
        source_report="",
        testplan_id=int(plan_record["id"]) if plan_record.get("id") else None,
        subtasks=subtasks,
        issues=issues,
    )
    if is_fail_like(task.result):
        hydrate_task_issues(task)
    return task


def write_task_json(task: TaskContext, output_path: Path) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    payload = asdict(task)
    output_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return output_path


def generate_task_jsons_from_instruction(
    *,
    instruction: str,
    token: str,
    output_dir: Path,
) -> list[Path]:
    plan_ids = extract_ptc_ids(instruction)
    target_dates = parse_target_dates_from_instruction(instruction)
    plan_records: list[dict[str, Any]] = []
    if plan_ids:
        plan_records = [fetch_test_plan_record(token, plan_id) for plan_id in plan_ids]
    elif target_dates:
        for target_date in target_dates:
            plan_records.extend(fetch_test_plan_records_for_date(token, target_date))
    else:
        raise unrecognized_instruction_error(instruction)

    result_paths: list[Path] = []
    seen_plan_ids: set[str] = set()
    for plan_record in plan_records:
        plan_id = normalize_text(plan_record.get("testPlanIdentifier"))
        if plan_id in seen_plan_ids:
            continue
        seen_plan_ids.add(plan_id)
        subtask_records = fetch_test_subtasks(token, int(plan_record["id"]), normalize_text(plan_record.get("testPost")))
        task = build_task_context_from_ptc(plan_record, subtask_records)
        output_path = output_dir / f"{plan_id}.json"
        write_task_json(task, output_path)
        result_paths.append(output_path)
    return result_paths


def unrecognized_instruction_error(instruction: str) -> RuleError:
    """指令解析失败时的可操作提示：区分「机型名/Jira 关键字」误输入与格式提醒。"""
    hint = ""
    if re.fullmatch(r"[A-Z][A-Z0-9]+-\d+", normalize_text(instruction).upper()):
        hint = (
            f"\n你输入的“{normalize_text(instruction)}”更像机型名/Jira 关键字（报告文件名前缀），不是 PTC 编号；"
            f"如果不知道对应 PTC 编号，可输入该任务的目标日期（如 2026-08-17 或「今天」）让脚本列出当天全部任务。"
        )
    return RuleError(
        "指令中没有识别到 PTC 编号或目标日期。"
        "\n支持形式：PTC 编号（如 PTC-20260817-TP040，可多个）、日期（如 2026-08-17、今天、周五，列出当天全部任务）。"
        + hint
    )


def build_tasks_from_instruction(
    *,
    instruction: str,
    token: str,
) -> list[TaskContext]:
    plan_ids = extract_ptc_ids(instruction)
    target_dates = parse_target_dates_from_instruction(instruction)
    plan_records: list[dict[str, Any]] = []
    if plan_ids:
        plan_records = [fetch_test_plan_record(token, plan_id) for plan_id in plan_ids]
    elif target_dates:
        for target_date in target_dates:
            plan_records.extend(fetch_test_plan_records_for_date(token, target_date))
    else:
        raise unrecognized_instruction_error(instruction)

    tasks: list[TaskContext] = []
    seen_plan_ids: set[str] = set()
    for plan_record in plan_records:
        plan_id = normalize_text(plan_record.get("testPlanIdentifier"))
        if plan_id in seen_plan_ids:
            continue
        seen_plan_ids.add(plan_id)
        subtask_records = fetch_test_subtasks(token, int(plan_record["id"]), normalize_text(plan_record.get("testPost")))
        tasks.append(build_task_context_from_ptc(plan_record, subtask_records))
    return tasks


def generate_reports_from_instruction(
    *,
    instruction: str,
    token: str,
    output_dir: Path,
) -> dict[str, list[str]]:
    tasks = build_tasks_from_instruction(instruction=instruction, token=token)
    json_paths: list[Path] = []
    report_paths: list[str] = []
    for task in tasks:
        json_path = output_dir / f"{task.plan_id}.json"
        write_task_json(task, json_path)
        json_paths.append(json_path)
        report_path = run_generate(task)
        report_paths.append(str(report_path))
    return {
        "json_files": [str(path) for path in json_paths],
        "report_files": report_paths,
    }


def normalize_terminal_path(value: str) -> str:
    text = normalize_text(value)
    if not text:
        return ""
    if text.startswith("file://"):
        parsed = urlparse(text)
        text = unquote(parsed.path or "")
    else:
        try:
            parts = shlex.split(text)
            if len(parts) == 1:
                text = parts[0]
        except ValueError:
            pass
    if (text.startswith("'") and text.endswith("'")) or (text.startswith('"') and text.endswith('"')):
        text = text[1:-1]
    return os.path.expanduser(text)


def prompt_text(message: str, default: str = "") -> str:
    suffix = f"（直接回车保留默认值：{default}）" if default else ""
    try:
        value = input(f"{message}{suffix}: ").strip()
    except EOFError as exc:
        raise RuleError("终端输入被中断") from exc
    return value or default


def prompt_yes_no(message: str, default_yes: bool = False) -> bool:
    """询问用户是/否问题，返回 True 表示是，False 表示否。"""
    suffix = "（Y/n）" if default_yes else "（y/N）"
    try:
        value = input(f"{message}{suffix}: ").strip().lower()
    except EOFError as exc:
        raise RuleError("终端输入被中断") from exc
    if not value:
        return default_yes
    return value in {"y", "yes", "是", "对", "好"}


def open_file_for_editing(file_path: Path) -> None:
    """使用系统默认应用程序打开文件以供编辑。"""
    import platform
    system = platform.system()
    try:
        if system == "Darwin":
            subprocess.run(["open", str(file_path)], check=False)
        elif system == "Windows":
            os.startfile(str(file_path))
        else:
            subprocess.run(["xdg-open", str(file_path)], check=False)
        print(f"已打开文件: {file_path.name}")
    except Exception as exc:
        print(f"警告: 无法自动打开文件: {exc}")
        print(f"请手动打开: {file_path}")


def interactive_fill_task(task: TaskContext) -> TaskContext:
    print(f"\n处理任务: {task.plan_id}")
    print(f"任务名称: {task.task_name}")
    print(f"测试岗位: {task.test_post}")
    print(f"当前机型: {task.actual_model or task.product_model}")

    actual_model = prompt_text("如需覆盖真实机型请直接输入，回车保持当前值", task.actual_model or task.product_model)
    task.actual_model = normalize_text(actual_model)
    if task.actual_model:
        task.product_model = task.actual_model

    # 只使用项目阶段判断，任务名称中的 EVT/DVT 字样（可能来自测试方案文件名）不作为判断依据
    is_evt_dvt = (
        task.test_post == "集成测试"
        and task_project_stage(task) in {"EVT", "DVT"}
        and not is_dvt_a6_or_later(task)
    )
    is_mp_project_candidate = task.test_post == "集成测试" and task_project_stage(task) == "MP"
    if task.test_post == "兼容性测试":
        source_prompt = "请拖入兼容性源报告文件路径，或手输绝对路径"
    elif is_evt_dvt:
        source_prompt = "请拖入 EVT/DVT 本地测试用例结果报告文件或目录，或手输绝对路径"
    elif is_mp_project_candidate:
        source_prompt = "如需按 MP 项目合并方式生成，请拖入本地测试结果报告文件或目录；否则直接回车走普通集成测试"
    else:
        source_prompt = "非兼容性/EVT/DVT 测试直接回车"
    source_report = prompt_text(source_prompt, task.source_report or "")
    task.source_report = normalize_terminal_path(source_report)
    if task.source_report and task.test_post == "兼容性测试":
        path = Path(task.source_report)
        if not path.exists():
            raise RuleError(f"兼容性源报告路径不存在: {task.source_report}")
    elif not is_evt_dvt and not is_mp_project_candidate:
        task.source_report = ""

    image_path = prompt_text("如有版本信息图片，请把图片拖入终端后回车；没有则直接回车", task.version_image or "")
    task.version_image = normalize_terminal_path(image_path)

    reporter = prompt_text("审核人", task.reporter)
    task.reporter = reporter
    task.reviewer_override = normalize_text(reporter)
    print("本次实际带入:")
    print(f"  机型: {task.actual_model or task.product_model}")
    print(f"  源报告/目录: {task.source_report or '未提供'}")
    print(f"  版本图片: {task.version_image or '未提供'}")
    print(f"  审核人: {report_reviewer(task)}")
    return task


def apply_runtime_overrides(
    task: TaskContext,
    *,
    actual_model: str = "",
    version_image: str = "",
    reviewer: str = "",
    source_report: str = "",
) -> TaskContext:
    model_text = normalize_text(actual_model)
    if model_text:
        task.actual_model = model_text
        task.product_model = model_text

    image_text = normalize_terminal_path(version_image) if normalize_text(version_image) else ""
    if image_text:
        task.version_image = image_text
        if not model_text:
            apply_version_image_product_override(task)

    reviewer_text = normalize_text(reviewer)
    if reviewer_text:
        task.reporter = reviewer_text
        task.reviewer_override = reviewer_text

    source_text = normalize_terminal_path(source_report) if normalize_text(source_report) else ""
    if source_text:
        task.source_report = source_text
        if task.test_post == "兼容性测试":
            path = Path(task.source_report)
            if not path.exists():
                raise RuleError(f"兼容性源报告路径不存在: {task.source_report}")
        else:
            task.source_report = resolve_excel_input_path(task.source_report, "源报告")
    return task


def run_interactive_mode() -> int:
    print("进入中文终端模式。")
    print("支持直接输入一句中文，例如：生成 PTC-20260420-TP005 和 PTC-20260420-TP006 的报告")
    print("如果需要版本图片，请在后续提示时把图片文件直接拖入终端。")

    instruction = prompt_text("请输入中文指令")
    token = resolve_token(None)
    tasks = build_tasks_from_instruction(instruction=instruction, token=token)

    output_dir = BASE_DIR / "ptc-json-output"
    output_dir.mkdir(parents=True, exist_ok=True)
    json_files: list[str] = []
    report_files: list[str] = []

    for task in tasks:
        task = interactive_fill_task(task)
        json_path = write_task_json(task, output_dir / f"{task.plan_id}.json")
        report_path = run_generate(task)
        json_files.append(str(json_path))
        report_files.append(str(report_path))

    # 报告生成完成后，逐个询问用户是否需要修改，然后自动上传
    # 审核人优先使用每个 task 中用户实际输入的 reviewer_override，没有则用默认值
    upload_results: list[dict[str, Any]] = []

    for task, report_str in zip(tasks, report_files):
        report_path = Path(report_str)
        # 每个任务使用各自的审核人，优先取用户输入的 reviewer_override
        task_reviewer = normalize_text(task.reviewer_override) or report_reviewer(task)
        print(f"\n{'='*60}")
        print(f"报告已生成：{report_path.name}")
        print(f"任务编号：{task.plan_id}")
        print(f"审核人：{task_reviewer}")
        print(f"{'='*60}")

        # 询问用户是否需要修改
        needs_modification = prompt_yes_no("是否需要修改此报告？", default_yes=False)

        if needs_modification:
            # 打开文件供用户编辑
            open_file_for_editing(report_path)
            # 等待用户确认修改完成
            prompt_text("修改完成后请按回车确认（确保已保存文件）")

        # 询问用户是否上传此报告
        should_upload = prompt_yes_no("是否上传此报告到 PTC？", default_yes=True)
        if not should_upload:
            print(f"跳过上传：{report_path.name}")
            upload_results.append({"success": False, "plan_id": task.plan_id, "skipped": True, "message": "用户跳过上传"})
            continue

        # 自动上传，使用当前任务的审核人
        print(f"\n正在上传报告，审核人：{task_reviewer}...")
        try:
            payload = upload_report_via_browser(
                report_path=report_path,
                testplan_id=task.testplan_id,
                plan_id=task.plan_id,
                inner_audit_name=task_reviewer,
            )
            upload_results.append(payload)
            print(f"✓ 报告上传成功")
        except RuleError as exc:
            upload_results.append({"success": False, "plan_id": task.plan_id, "error": str(exc)})
            print(f"✗ 报告上传失败：{exc}")

    result_output: dict[str, Any] = {
        "success": True,
        "instruction": instruction,
        "ptc_ids": [task.plan_id for task in tasks],
        "json_files": json_files,
        "report_files": report_files,
        "browser_uploads": upload_results,
    }

    print(
        json.dumps(
            result_output,
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


def upload_report_to_ptc(
    *,
    token: str,
    testplan_id: int,
    report_path: Path,
    inner_audit_name: str = "覃敏",
    inner_audit_account: str = "qinmin",
    report_type: str = "内部测试报告",
) -> dict[str, Any]:
    if not report_path.exists():
        raise RuleError(f"待上传文件不存在: {report_path}")

    data = {
        "testplanId": str(testplan_id),
        "reportType": report_type,
        "innerAuditName": inner_audit_name,
        "innerAuditAccount": inner_audit_account,
        "pqlAuditName": "",
        "pqlAuditAccount": "",
    }
    with report_path.open("rb") as fh:
        files = {
            "file": (
                report_path.name,
                fh,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        }
        payload = ptc_request_json(
            "POST",
            PTC_UPLOAD_API_URL,
            token=token,
            data=data,
            files=files,
            timeout=120,
        )
    if not payload.get("success"):
        raise RuleError(f"上传失败: {payload}")
    return payload


def reviewer_account_map() -> dict[str, str]:
    return {
        "覃敏": "qinmin",
        "曾孝谦": "zengxiaoqian",
        "刘凰": "liuhuang",
        "张涛": "zhangtao",
    }


def resolve_audit_account(name: str) -> str:
    mapping = reviewer_account_map()
    normalized = normalize_text(name)
    if normalized in mapping:
        return mapping[normalized]
    return normalized


def _wait_for_ptc_login(driver: Any, timeout_seconds: int = 300) -> None:
    """等待用户在 Chrome 中完成 PTC 登录（扫码/账号密码）。

    检测方式：
    1. 页面不再包含登录关键词（未登录/请登录等）
    2. 或者 Cookie 中出现 PTC_TOKEN_COOKIE_NAME
    """
    from selenium.webdriver.common.by import By

    deadline = time.time() + max(60, timeout_seconds)
    print("请在弹出的 Chrome 窗口中完成 PTC 登录（扫码或账号密码）...")

    while time.time() < deadline:
        # 方式 1: 检查 Cookie 中是否有 token
        try:
            cookie = driver.get_cookie(PTC_TOKEN_COOKIE_NAME)
            if cookie and normalize_text(cookie.get("value", "")):
                print("检测到 PTC 登录 Cookie，登录成功。")
                return
        except Exception:
            pass

        # 方式 2: 检查页面是否还包含登录提示关键词
        try:
            page_text = driver.find_element(By.TAG_NAME, "body").text
            if not any(kw in page_text for kw in PTC_AUTH_FAILURE_KEYWORDS):
                # 页面没有登录失败关键词，可能已登录
                # 再等等看 URL 是否跳转到非登录页
                current = driver.current_url
                if "login" not in current.lower() and "sso" not in current.lower():
                    print("检测到已登录状态。")
                    return
        except Exception:
            pass

        time.sleep(2)

    raise RuleError(f"等待 PTC 登录超时（{timeout_seconds} 秒），请确认是否已完成登录。")


def _read_report_reviewer_from_excel(report_path: Path) -> str:
    """从报告 Excel 的元数据或封面页读取审核人。"""
    try:
        wb = load_workbook(str(report_path), read_only=True, data_only=True)
        # 优先从 workbook properties 读取
        creator = normalize_text(getattr(wb.properties, "creator", ""))
        if creator:
            wb.close()
            return creator
        # 尝试从封面页 C16 单元格读取（测试报告模板中审核人位置）
        for ws_name in wb.sheetnames[:3]:
            ws = wb[ws_name]
            val = normalize_text(ws["C16"].value) if "C16" in ws else ""
            if val:
                wb.close()
                return val
        wb.close()
    except Exception:
        pass
    return DEFAULT_REVIEWER


def upload_report_via_browser(
    *,
    report_path: Path,
    testplan_id: int | None = None,
    plan_id: str = "",
    inner_audit_name: str = "覃敏",
    report_type: str = "内部测试报告",
    timeout_seconds: int = 120,
    wait_for_login: bool = True,
    driver: Any = None,
) -> dict[str, Any]:
    """通过浏览器自动化上传测试报告到 PTC。

    流程：
    1. 启动 Chrome 并访问 PTC 登录/测试任务页面
    2. 如 wait_for_login=True，等待用户扫码登录后再继续
    3. 右键点击测试计划编号，选择「上传测试报告」
    4. 在上传页面选择报告文件、设置内部审核人
    5. 点击上传按钮并验证提交结果

    如果传入了 driver，则复用该 driver（不自动退出）；否则自行管理生命周期。
    """
    if not report_path.exists():
        raise RuleError(f"待上传文件不存在: {report_path}")

    try:
        from selenium import webdriver
        from selenium.webdriver.common.action_chains import ActionChains
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC
        from selenium.common.exceptions import WebDriverException, TimeoutException
    except ImportError as exc:
        raise RuleError("浏览器上传依赖 selenium，请先安装: pip install selenium") from exc

    own_driver = driver is None
    if own_driver:
        PTC_CHROME_PROFILE_DIR.mkdir(parents=True, exist_ok=True)
        options = webdriver.ChromeOptions()
        options.add_argument(f"--user-data-dir={PTC_CHROME_PROFILE_DIR}")
        options.add_argument("--start-maximized")
        options.add_argument("--no-proxy-server")
        options.add_argument("--proxy-server='direct://'")
        options.add_argument("--proxy-bypass-list=*")
        # Chrome 刚自动升级时 selenium-manager 需联网下载匹配的 chromedriver，内网直连 Google 可能耗时十分钟级。
        print("正在启动上传用 Chrome（若 Chrome 刚升级，首次需联网下载驱动，可能耗时数分钟）…", flush=True)
        driver = webdriver.Chrome(options=options)
        activate_chrome_window()

    try:
        # Step 0: 导航到 PTC 并等待登录
        target_url = f"{PTC_LOGIN_URL}?testplanId={testplan_id}" if testplan_id else PTC_LOGIN_URL
        print(f"正在访问 PTC: {target_url}")
        driver.get(target_url)

        if wait_for_login:
            _wait_for_ptc_login(driver, timeout_seconds)

        # Step 1: 在 testplan 页面通过搜索框查找测试计划
        # 直接用 PTC_LOGIN_URL (testplan 页面)，在搜索框输入 plan_id 后点查询
        search_url = PTC_LOGIN_URL
        print(f"在测试计划页面搜索: {plan_id}")
        driver.get(search_url)
        time.sleep(2)

        # 尝试在搜索框中输入计划编号
        _searched = False
        if plan_id:
            search_selectors = [
                (By.XPATH, "//input[@placeholder='测试计划编号']"),
                (By.XPATH, "//input[contains(@placeholder, '计划编号')]"),
                (By.XPATH, "//input[contains(@placeholder, '请输入')]"),
                (By.XPATH, "//input[@name='testplanId' or @name='planId']"),
                (By.CSS_SELECTOR, "input[type='text'], input[type='search']"),
            ]
            for by, value in search_selectors:
                try:
                    search_input = driver.find_element(by, value)
                    search_input.clear()
                    search_input.send_keys(plan_id)
                    print(f"已在搜索框输入: {plan_id}")
                    _searched = True
                    break
                except Exception:
                    continue

        # 点击查询按钮
        if _searched:
            btn_selectors = [
                (By.XPATH, "//button[contains(text(), '查询') or contains(text(), '搜索') or contains(text(), '搜索')]"),
                (By.XPATH, "//span[contains(text(), '查询') or contains(text(), '搜索')]/parent::button"),
                (By.XPATH, "//a[contains(text(), '查询')]"),
                (By.XPATH, "//*[contains(@class, 'btn') and (contains(text(), '查询') or contains(text(), '搜索'))]"),
            ]
            for by, value in btn_selectors:
                try:
                    search_btn = driver.find_element(by, value)
                    search_btn.click()
                    print("已点击查询按钮")
                    break
                except Exception:
                    continue

        # 等待搜索结果加载
        print("等待搜索结果加载...")
        time.sleep(3)

        # Step 2: 在搜索结果中找到测试计划编号并右键点击
        plan_link = None
        selectors = [
            (By.LINK_TEXT, plan_id),
            (By.PARTIAL_LINK_TEXT, plan_id),
            (By.XPATH, f"//a[contains(text(), '{plan_id}')]"),
            (By.XPATH, f"//span[contains(text(), '{plan_id}')]"),
            (By.XPATH, f"//td[contains(text(), '{plan_id}')]"),
            (By.XPATH, f"//*[contains(text(), '{plan_id}')]"),
        ]
        for by, value in selectors:
            try:
                plan_link = WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((by, value))
                )
                if plan_link:
                    break
            except TimeoutException:
                continue

        if not plan_link:
            # 如果找不到特定计划编号，尝试查找第一个测试计划链接
            try:
                plan_link = WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located(
                        (By.XPATH, "//a[contains(@href, 'testplan') or contains(@href, 'testtask') or contains(@href, 'PTC-')]")
                    )
                )
            except TimeoutException:
                raise RuleError(f"无法在页面上找到测试计划编号 '{plan_id}'")

        # 右键点击测试计划编号
        print(f"右键点击测试计划编号: {plan_id}")
        ActionChains(driver).context_click(plan_link).perform()
        time.sleep(1.5)

        # Step 3: 点击「上传测试报告」菜单项
        # PTC 可能使用自定义右键菜单（div/ul/li）或浏览器原生菜单
        print("查找「上传测试报告」菜单项...")
        upload_menu = None

        # 先尝试关闭可能的浏览器原生右键菜单（按 ESC）再重新触发
        # 因为 selenium 的 context_click 可能触发的是浏览器原生菜单而非网页自定义菜单
        # 网页自定义菜单通常需要通过 mousedown 事件触发
        menu_selectors = [
            # 自定义菜单项（右键后出现的浮层）
            (By.XPATH, "//*[contains(text(), '上传测试报告') and not(self::script) and not(self::style)]"),
            (By.XPATH, "//li[contains(text(), '上传测试报告')]"),
            (By.XPATH, "//div[contains(text(), '上传测试报告')]"),
            (By.XPATH, "//span[contains(text(), '上传测试报告')]"),
            (By.XPATH, "//a[contains(text(), '上传测试报告')]"),
            # 右键菜单容器内的项
            (By.XPATH, "//*[contains(@class, 'menu') or contains(@class, 'context') or contains(@class, 'dropdown')]//*[contains(text(), '上传测试报告')]"),
        ]
        for by, value in menu_selectors:
            try:
                elements = driver.find_elements(by, value)
                for el in elements:
                    if el.is_displayed():
                        upload_menu = el
                        break
                if upload_menu:
                    break
            except Exception:
                continue

        # 如果找不到，尝试通过 JavaScript 点击
        if not upload_menu:
            try:
                driver.execute_script("""
                    var items = document.querySelectorAll('*');
                    for (var i = 0; i < items.length; i++) {
                        if (items[i].textContent.trim() === '上传测试报告' && items[i].offsetParent !== null) {
                            items[i].click();
                            return true;
                        }
                    }
                    return false;
                """)
                time.sleep(1)
                # 检查是否成功导航
                if "upload" in driver.current_url.lower() or "testport" in driver.current_url.lower():
                    print("通过 JavaScript 成功触发上传")
                    upload_menu = True  # 标记为已处理
            except Exception:
                pass

        if not upload_menu:
            # 截图调试
            screenshot_path = "/tmp/ptc_debug_menu.png"
            driver.save_screenshot(screenshot_path)
            raise RuleError(
                f"无法找到「上传测试报告」菜单项。"
                f"已保存调试截图: {screenshot_path}。"
                f"请确认: 1) 右键菜单是否正常弹出 2) 菜单项文字是否完全匹配"
            )

        if isinstance(upload_menu, bool):
            # JavaScript 方式已处理
            pass
        else:
            upload_menu.click()
        time.sleep(3)

        # Step 4: 在上传对话框/页面中操作
        print("等待上传对话框加载...")

        # 等待上传对话框出现
        dialog_selectors = [
            (By.XPATH, "//*[contains(text(), '选取文件') or contains(text(), '选择文件')]"),
            (By.XPATH, "//*[contains(@class, 'upload') or contains(@class, 'modal')]"),
            (By.XPATH, "//input[@type='file']"),
        ]
        dialog_found = False
        for by, value in dialog_selectors:
            try:
                WebDriverWait(driver, 15).until(
                    EC.presence_of_element_located((by, value))
                )
                dialog_found = True
                break
            except TimeoutException:
                continue

        if not dialog_found:
            # 可能已经导航到了新的上传页面
            print("未找到对话框，检查是否已导航到上传页面...")

        # Step 5: 选择报告文件
        print(f"选择报告文件: {report_path.name}")
        file_input = None
        try:
            file_input = driver.find_element(By.XPATH, "//input[@type='file']")
        except Exception:
            pass

        if file_input:
            file_input.send_keys(str(report_path.resolve()))
        else:
            # 尝试点击「选取文件」按钮
            try:
                select_btn = driver.find_element(
                    By.XPATH, "//*[contains(text(), '选取文件') or contains(text(), '选择文件')]"
                )
                select_btn.click()
                time.sleep(1)
                # 尝试使用 pyautogui 或其他方式处理文件选择对话框
                # 这里使用 JavaScript 方式作为备选
                driver.execute_script(
                    """
                    var input = document.createElement('input');
                    input.type = 'file';
                    input.style.display = 'none';
                    document.body.appendChild(input);
                    window._fileInput = input;
                    """
                )
                js_input = driver.find_element(By.ID, "")  # 获取刚创建的 input
                js_input.send_keys(str(report_path.resolve()))
            except Exception as exc:
                raise RuleError(f"无法选择文件: {exc}")

        time.sleep(2)

        # Step 6: 设置报告类型（如果需要）
        print(f"设置报告类型: {report_type}")
        try:
            if "内部测试报告" in report_type:
                radio = driver.find_element(
                    By.XPATH,
                    "//label[contains(text(), '内部测试报告')]//input | "
                    "//input[@value='内部测试报告'] | "
                    "//*[contains(text(), '内部测试报告')]/preceding-sibling::input",
                )
                if not radio.is_selected():
                    radio.click()
        except Exception:
            pass  # 默认可能就是内部测试报告

        # Step 7: 设置内部审核人
        print(f"设置内部审核人: {inner_audit_name}")
        reviewer_set_ok = False
        try:
            reviewer_input = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((
                    By.XPATH,
                    "//input[@placeholder='请输入关键词' and ancestor::*/label[contains(text(), '内部审核人')]] | "
                    "//label[contains(text(), '内部审核人')]/following-sibling::input | "
                    "//label[contains(text(), '内部审核人')]/following::input[1]"
                ))
            )

            def _check_reviewer_selected() -> bool:
                """验证审核人是否真的被选中——检查输入框的 value 或其父容器内是否出现审核人名。"""
                # 方式 1: 检查 input 的 value
                val = reviewer_input.get_attribute("value") or ""
                if inner_audit_name in val:
                    return True
                # 方式 2: 检查 el-select 容器内是否有包含审核人名的标签（el-tag / selected item）
                container_text = driver.execute_script("""
                    var input = arguments[0];
                    var container = input.closest('.el-select') || input.parentElement;
                    return container ? container.innerText : '';
                """, reviewer_input)
                if inner_audit_name in str(container_text):
                    return True
                return False

            def _click_dropdown_item(item_el: Any) -> None:
                """用原生事件点击下拉项，确保 Vue/React 框架正确响应。"""
                try:
                    ActionChains(driver).move_to_element(item_el).click().perform()
                except Exception:
                    driver.execute_script("""
                        var el = arguments[0];
                        el.dispatchEvent(new MouseEvent('mousedown', {bubbles: true, cancelable: true}));
                        el.dispatchEvent(new MouseEvent('mouseup', {bubbles: true, cancelable: true}));
                        el.dispatchEvent(new MouseEvent('click', {bubbles: true, cancelable: true}));
                    """, item_el)

            # 最多重试 3 轮选择
            for attempt in range(1, 4):
                if reviewer_set_ok:
                    break

                # 点击激活输入框，触发下拉
                reviewer_input.click()
                time.sleep(0.5)
                # 清空已有内容（用 Ctrl+A + Delete 确保清空）
                reviewer_input.clear()
                time.sleep(0.3)

                # 逐字输入审核人姓名，触发联想下拉列表
                for char in inner_audit_name:
                    reviewer_input.send_keys(char)
                    time.sleep(0.15)
                time.sleep(1.5)

                # 策略 1: 用多种选择器找到下拉联想项并点击
                dropdown_selectors = [
                    "//div[contains(@class, 'el-select-dropdown')]//li[contains(., '" + inner_audit_name + "')]",
                    "//div[contains(@class, 'el-select-dropdown')]//span[contains(., '" + inner_audit_name + "')]",
                    "//ul[contains(@class, 'el-scrollbar')]//li[contains(., '" + inner_audit_name + "')]",
                    "//div[contains(@class, 'dropdown-menu') or contains(@class, 'select-dropdown')]//*[contains(., '" + inner_audit_name + "')]",
                    "//li[contains(@class, 'option') or contains(@class, 'item')][contains(., '" + inner_audit_name + "')]",
                    "//div[contains(@class, 'popup') or contains(@class, 'popover')]//*[contains(., '" + inner_audit_name + "')]",
                ]
                for selector in dropdown_selectors:
                    try:
                        dropdown_item = WebDriverWait(driver, 2).until(
                            EC.presence_of_element_located((By.XPATH, selector))
                        )
                        if dropdown_item and dropdown_item.is_displayed():
                            _click_dropdown_item(dropdown_item)
                            time.sleep(0.8)
                            # 关键验证：选完后检查审核人是否真的出现在输入框中
                            if _check_reviewer_selected():
                                reviewer_set_ok = True
                                print(f"第 {attempt} 轮: 已选择审核人并验证成功: {inner_audit_name}")
                                break
                            else:
                                print(f"第 {attempt} 轮: 点击了下拉项但审核人未出现在输入框中，继续重试...")
                    except Exception:
                        continue

                if reviewer_set_ok:
                    break

                # 策略 2: 遍历页面元素
                try:
                    all_elements = driver.find_elements(By.XPATH, "//*[contains(., '" + inner_audit_name + "')]")
                    for el in reversed(all_elements):
                        try:
                            if el.is_displayed() and el.tag_name in ("li", "div", "span"):
                                _click_dropdown_item(el)
                                time.sleep(0.8)
                                if _check_reviewer_selected():
                                    reviewer_set_ok = True
                                    print(f"第 {attempt} 轮: 通过遍历选择审核人并验证成功: {inner_audit_name}")
                                    break
                        except Exception:
                            continue
                except Exception:
                    pass

                if reviewer_set_ok:
                    break

                # 策略 3: 键盘方向键 + 回车
                try:
                    from selenium.webdriver.common.keys import Keys
                    reviewer_input.send_keys(Keys.ARROW_DOWN)
                    time.sleep(0.3)
                    reviewer_input.send_keys(Keys.ENTER)
                    time.sleep(0.8)
                    if _check_reviewer_selected():
                        reviewer_set_ok = True
                        print(f"第 {attempt} 轮: 通过键盘选择审核人并验证成功: {inner_audit_name}")
                except Exception:
                    pass

                if attempt < 3:
                    time.sleep(1)

        except Exception as exc:
            print(f"警告: 自动设置内部审核人失败: {exc}")

        if not reviewer_set_ok:
            # 最后一次兜底：截图保存现场
            try:
                debug_path = "/tmp/ptc_reviewer_debug.png"
                driver.save_screenshot(debug_path)
                print(f"警告: 未能自动选择审核人「{inner_audit_name}」，已保存调试截图: {debug_path}")
            except Exception:
                pass
            print(f"警告: 请在浏览器中手动点击下拉联想项选择审核人")

        # 上传前最终验证：审核人必须已选中
        if not reviewer_set_ok:
            raise RuleError(
                f"审核人「{inner_audit_name}」未被选中，无法上传。"
                f"请确认下拉列表中有该审核人，或手动选择后重试。"
            )

        # Step 8: 点击上传按钮
        print("点击「上传」按钮...")
        submit_btn = None
        submit_selectors = [
            (By.XPATH, "//button[contains(text(), '上传') and not(contains(text(), '取消'))]"),
            (By.XPATH, "//button[normalize-space()='上传']"),
            (By.XPATH, "//*[contains(@class, 'btn') and contains(text(), '上传')]"),
            (By.XPATH, "//button[contains(@class, 'primary') and contains(text(), '上传')]"),
        ]
        for by, value in submit_selectors:
            try:
                submit_btn = driver.find_element(by, value)
                if submit_btn:
                    break
            except Exception:
                continue

        if not submit_btn:
            raise RuleError("无法找到「上传」按钮")

        # 先关闭可能的下拉菜单/弹窗遮罩，避免遮挡上传按钮
        try:
            driver.execute_script("document.querySelectorAll('.el-select-dropdown, .el-popper, .dropdown-menu, .popover').forEach(el => el.style.display = 'none');")
        except Exception:
            pass
        time.sleep(0.3)

        # 滚动按钮到可视区域
        try:
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", submit_btn)
            time.sleep(0.3)
        except Exception:
            pass

        # 多重点击策略：ActionChains → JS click → JS dispatchEvent
        submit_clicked = False
        for attempt in range(3):
            try:
                # 先尝试 ActionChains 原生点击
                ActionChains(driver).move_to_element(submit_btn).click().perform()
                submit_clicked = True
                break
            except Exception:
                try:
                    # 回退到 JS click
                    driver.execute_script("arguments[0].click();", submit_btn)
                    submit_clicked = True
                    break
                except Exception:
                    if attempt < 2:
                        time.sleep(0.5)
                        # 再次滚动到可视区域
                        try:
                            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", submit_btn)
                        except Exception:
                            pass
        if not submit_clicked:
            # 最后兜底：dispatchEvent
            driver.execute_script("""
                var el = arguments[0];
                el.dispatchEvent(new MouseEvent('mousedown', {bubbles: true, cancelable: true}));
                el.dispatchEvent(new MouseEvent('mouseup', {bubbles: true, cancelable: true}));
                el.dispatchEvent(new MouseEvent('click', {bubbles: true, cancelable: true}));
            """, submit_btn)
            print("通过 dispatchEvent 触发上传按钮点击")

        # Step 9: 等待并验证上传结果
        print("等待上传完成并验证...")

        # 轮询等待上传对话框关闭或出现成功/失败提示（服务器处理可能需要 10~30 秒）
        upload_done = False
        upload_error = ""
        deadline = time.time() + 60  # 最多等 60 秒
        while time.time() < deadline:
            try:
                # 检查对话框是否还存在
                dialog = driver.find_elements(By.XPATH, "//*[contains(@class, 'modal') or contains(@class, 'dialog') or contains(@class, 'el-dialog')]//*[contains(text(), '上传测试报告')]")
                if not dialog:
                    upload_done = True
                    break

                # 检查对话框内是否有成功/失败提示
                dialog_text = driver.execute_script("""
                    var dialogs = document.querySelectorAll('.el-dialog, .modal, [role=dialog]');
                    for (var d of dialogs) {
                        if (d.innerText.includes('上传测试报告')) return d.innerText;
                    }
                    return '';
                """)
                if any(kw in str(dialog_text) for kw in ("已提交", "上传成功", "提交成功", "上传完成")):
                    upload_done = True
                    break
                if any(kw in str(dialog_text) for kw in ("失败", "错误", "不能为空", "请选择")):
                    upload_error = str(dialog_text)[:200]
                    upload_done = True
                    break

                # "上传中"状态继续等待
                if "上传中" in str(dialog_text):
                    time.sleep(2)
                    continue

                # 如果对话框存在但没有"上传中"也没有成功/失败，可能已经处理完了
                upload_done = True
                break
            except Exception:
                time.sleep(2)

        if not upload_done:
            print("警告: 等待上传完成超时（60 秒）")

        time.sleep(2)  # 额外等待确保页面稳定

        # 检查页面可见文本中的成功/失败提示
        try:
            visible_text = driver.find_element(By.TAG_NAME, "body").text
        except Exception:
            visible_text = ""

        # 成功提示：PTC 上传成功后页面顶部 toast 显示 "上传测试报告成功，等待审核"
        upload_success = "成功" in visible_text and ("上传" in visible_text or "提交" in visible_text)

        # 错误提示（包括轮询期间捕获的对话框内错误）
        error_indicators = ["请选择", "不能为空", "请填写", "验证失败"]
        has_error = any(indicator in visible_text for indicator in error_indicators) or bool(upload_error)

        if upload_success and not has_error:
            result = {"success": True, "status": "已提交", "message": "报告已成功上传并提交"}
        elif has_error:
            error_msg = upload_error or "; ".join(ind for ind in error_indicators if ind in visible_text)
            result = {
                "success": False,
                "status": "上传失败",
                "message": f"表单验证未通过: {error_msg}",
            }
            print(f"⚠ 上传失败 - 表单验证错误: {error_msg}")
        else:
            result = {
                "success": False,
                "status": "待确认",
                "message": "未检测到成功或失败提示，请手动确认提交状态",
            }

        print(f"上传结果: {result}")
        return result

    except WebDriverException as exc:
        raise RuleError(f"浏览器操作失败: {exc}")
    finally:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass


def run_generate(task: TaskContext) -> Path:
    apply_version_image_product_override(task)
    decision = build_route_decision(task)
    if decision.kind not in {"integration_evt_dvt", "integration_mp_project_merge"}:
        hydrate_task_issues(task)
    validate_task_context(task)

    if decision.kind == "pressure":
        return finish_generated_report(generate_pressure_report(task, PRESSURE_TEMPLATE), task)

    if decision.kind == "compatibility":
        source_report = Path(task.source_report or "")
        if not task.source_report:
            raise RuleError("兼容性报告必须由用户手动提供 source_report 路径")
        source_report = Path(task.source_report)
        if not source_report.exists():
            raise RuleError(f"兼容性源报告路径不存在: {task.source_report}")
        return finish_generated_report(generate_compatibility_report(task, source_report, COMPATIBILITY_TEMPLATE), task)

    if decision.kind == "integration_pid_guide_only":
        if has_guide_content(task):
            output_path = generate_guide_report(task, GUIDE_TEMPLATE)
            if has_pid_content(task) or has_region_file_content(task):
                wb = load_workbook(output_path)
                if has_pid_content(task):
                    merge_content_sheet_from_template(wb, PID_TEMPLATE, "测试用例")
                    merged_case_ws = get_sheet(wb, "测试用例")
                    if merged_case_ws is not None:
                        sanitize_pid_case_sheet(merged_case_ws)
                if has_region_file_content(task):
                    merge_region_file_content_sheets(wb, task)
                apply_results_to_content_sheets(wb, task)
                sync_workbook_header_fields(wb, task, f"{task.actual_model or task.product_model}-01")
                remove_generated_history_sheet(wb)
                wb.save(output_path)
            return finish_generated_report(output_path, task)
        return finish_generated_report(generate_pid_report(task, PID_TEMPLATE), task)

    if decision.kind in {"integration_evt_dvt", "integration_mp_project_merge"}:
        template = Path(decision.template_candidates[0])
        return finish_generated_report(generate_evt_dvt_project_report(task, template), task)

    if decision.kind == "integration_trial_lt3":
        template = Path(decision.template_candidates[0])
        output_path = generate_trial_report(task, template)
        if should_merge_trial_related_content(task):
            wb = load_workbook(output_path)
            merge_project_related_content(wb, task)
            if has_guide_content(task):
                merge_content_sheet_from_template(wb, GUIDE_TEMPLATE, "生产指南")
            if has_pid_content(task):
                merge_content_sheet_from_template(wb, PID_TEMPLATE, "测试用例")
                merged_case_ws = get_sheet(wb, "测试用例")
                if merged_case_ws is not None:
                    sanitize_pid_case_sheet(merged_case_ws)
            if has_region_file_content(task):
                merge_region_file_content_sheets(wb, task)
            # 先清空旧备注，再写入 Jira 映射
            clear_remark_data_columns(wb)
            apply_results_to_content_sheets(wb, task)
            sync_workbook_header_fields(wb, task, f"{task.actual_model or task.product_model}-01")
            outline_ws = get_sheet(wb, "测试大纲", "测试大纲 ")
            if outline_ws is not None:
                set_if_present(outline_ws, "C6", trial_stage_text(task))
            issue_ws = get_sheet(wb, "问题清单", "测试问题点")
            if issue_ws is not None:
                write_trial_issue_url_sheet(issue_ws, task)
            remove_unrequested_integration_sheets(wb, task)
            remove_generated_history_sheet(wb)
            wb.save(output_path)
        return finish_generated_report(output_path, task)

    if decision.kind == "integration_mixed":
        primary_template = Path(decision.template_candidates[0])
        output_path = (
            generate_trial_report(task, primary_template)
            if has_trial_content(task)
            else generate_project_report(task, primary_template)
        )
        wb = load_workbook(output_path)
        merge_project_related_content(wb, task)
        if should_merge_trial_related_content(task) and has_guide_content(task):
            merge_content_sheet_from_template(wb, GUIDE_TEMPLATE, "生产指南")
        if should_merge_trial_related_content(task) and has_pid_content(task):
            merge_content_sheet_from_template(wb, PID_TEMPLATE, "测试用例")
            merged_case_ws = get_sheet(wb, "测试用例")
            if merged_case_ws is not None:
                sanitize_pid_case_sheet(merged_case_ws)
        if should_merge_trial_related_content(task) and has_region_file_content(task):
            merge_region_file_content_sheets(wb, task)
        # 先清空旧备注，再写入 Jira 映射
        clear_remark_data_columns(wb)
        apply_results_to_content_sheets(wb, task)
        sync_workbook_header_fields(wb, task, f"{task.actual_model or task.product_model}-01")
        if is_trial_report_path(task):
            outline_ws = get_sheet(wb, "测试大纲", "测试大纲 ")
            if outline_ws is not None:
                set_if_present(outline_ws, "C6", trial_stage_text(task))
            issue_ws = get_sheet(wb, "问题清单", "测试问题点")
            if issue_ws is not None:
                write_trial_issue_url_sheet(issue_ws, task)
            remove_unrequested_integration_sheets(wb, task)
            remove_generated_history_sheet(wb)
            wb.save(output_path)
        return finish_generated_report(output_path, task)

    raise RuleError(f"未处理的路由类型: {decision.kind}")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="将测试报告技能规则落成可执行 Python 脚本")
    subparsers = parser.add_subparsers(dest="command", required=True)

    instruction_parser = subparsers.add_parser("instruction", help="从自然语言指令提取 PTC 并自动生成 JSON")
    instruction_parser.add_argument("--instruction", required=True, help="自然语言指令文本")
    instruction_parser.add_argument("--token", help="PTC VisualQA-Token；不传则读取环境变量")
    instruction_parser.add_argument(
        "--output-dir",
        type=Path,
        default=BASE_DIR / "ptc-json-output",
        help="自动生成 JSON 的输出目录",
    )

    auto_parser = subparsers.add_parser("auto", help="从自然语言指令直接生成 JSON 并输出最终报告（生成后询问是否修改，然后自动上传）")
    auto_parser.add_argument("--instruction", required=True, help="自然语言指令文本")
    auto_parser.add_argument("--token", help="PTC VisualQA-Token；不传则读取环境变量或自动登录缓存")
    auto_parser.add_argument(
        "--output-dir",
        type=Path,
        default=BASE_DIR / "ptc-json-output",
        help="自动生成 JSON 的输出目录",
    )
    auto_parser.add_argument("--actual-model", default="", help="可选：覆盖真实机型")
    auto_parser.add_argument("--version-image", default="", help="可选：版本信息图片路径")
    auto_parser.add_argument("--reviewer", default="", help="可选：覆盖审核人")
    auto_parser.add_argument("--source-report", default="", help="可选：兼容性源报告路径；EVT/DVT/MP 项目合并可传本地测试用例结果报告文件或目录")
    auto_parser.add_argument("--upload", action="store_true", help="跳过修改确认，生成报告后直接上传到 PTC")
    auto_parser.add_argument("--upload-reviewer", default="", help="浏览器上传时的内部审核人（默认使用报告审核人）")

    route_parser = subparsers.add_parser("route", help="仅输出任务路由与执行计划")
    route_parser.add_argument("--task-json", required=True, type=Path, help="任务 JSON 文件路径")

    gen_parser = subparsers.add_parser("generate", help="按路由规则生成报告")
    gen_parser.add_argument("--task-json", required=True, type=Path, help="任务 JSON 文件路径")
    gen_parser.add_argument("--actual-model", default="", help="可选：覆盖真实机型")
    gen_parser.add_argument("--version-image", default="", help="可选：版本信息图片路径")
    gen_parser.add_argument("--reviewer", default="", help="可选：覆盖审核人")
    gen_parser.add_argument("--source-report", default="", help="可选：兼容性源报告路径；EVT/DVT/MP 项目合并可传本地测试用例结果报告文件或目录")

    auth_parser = subparsers.add_parser("auth-status", help="检测当前 PTC 登录状态")
    auth_parser.add_argument("--token", help="可选：显式传入待检测 token")

    upload_parser = subparsers.add_parser("upload", help="把已生成的报告上传到 PTC")
    upload_parser.add_argument("--token", help="PTC VisualQA-Token；不传则自动检测登录状态并在必要时拉起 Chrome")
    upload_parser.add_argument("--testplan-id", required=True, type=int, help="testplanId 数值")
    upload_parser.add_argument("--report-path", required=True, type=Path, help="待上传报告路径")
    upload_parser.add_argument("--audit-name", default="覃敏", help="内部审核人姓名")
    upload_parser.add_argument("--audit-account", default="qinmin", help="内部审核人工号账号")
    upload_parser.add_argument("--report-type", default="内部测试报告", help="报告类型")

    browser_upload_parser = subparsers.add_parser(
        "browser-upload",
        help="通过浏览器自动化上传已生成的报告到 PTC（右键测试计划编号 → 上传测试报告）",
    )
    browser_upload_parser.add_argument("--report-path", required=True, type=Path, help="待上传报告路径")
    browser_upload_parser.add_argument("--plan-id", default="", help="测试计划编号（如 PTC-20260612-TP028），用于定位页面上的计划链接")
    browser_upload_parser.add_argument("--testplan-id", type=int, default=None, help="testplanId 数值（用于构造直链）")
    browser_upload_parser.add_argument("--audit-name", default="", help="内部审核人姓名（默认从报告元数据读取，最终默认覃敏）")
    browser_upload_parser.add_argument("--report-type", default="内部测试报告", help="报告类型")
    browser_upload_parser.add_argument("--timeout", type=int, default=120, help="浏览器操作超时秒数")

    login_upload_parser = subparsers.add_parser(
        "login-and-upload",
        help="启动 Chrome → 等待扫码登录 PTC → 自动上传报告（完整交互流程）",
    )
    login_upload_parser.add_argument("--report-path", required=True, type=Path, help="待上传报告路径")
    login_upload_parser.add_argument("--plan-id", default="", help="测试计划编号")
    login_upload_parser.add_argument("--testplan-id", type=int, default=None, help="testplanId 数值")
    login_upload_parser.add_argument("--audit-name", default="", help="内部审核人姓名（默认从报告元数据读取，最终默认覃敏）")
    login_upload_parser.add_argument("--report-type", default="内部测试报告", help="报告类型")
    login_upload_parser.add_argument("--login-timeout", type=int, default=300, help="等待登录超时秒数")
    login_upload_parser.add_argument("--upload-timeout", type=int, default=120, help="上传操作超时秒数")

    return parser


def main() -> int:
    if len(sys.argv) == 1:
        return run_interactive_mode()

    parser = build_parser()
    args = parser.parse_args()

    if args.command == "instruction":
        token = resolve_token(args.token)
        paths = generate_task_jsons_from_instruction(
            instruction=args.instruction,
            token=token,
            output_dir=args.output_dir,
        )
        print(
            json.dumps(
                {
                    "success": True,
                    "instruction": args.instruction,
                    "ptc_ids": [path.stem for path in paths],
                    "json_files": [str(path) for path in paths],
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return 0

    if args.command == "auto":
        token = resolve_token(args.token)
        tasks = build_tasks_from_instruction(instruction=args.instruction, token=token)
        json_paths: list[Path] = []
        report_paths: list[str] = []
        for task in tasks:
            apply_runtime_overrides(
                task,
                actual_model=args.actual_model,
                version_image=args.version_image,
                reviewer=args.reviewer,
                source_report=args.source_report,
            )
            json_path = args.output_dir / f"{task.plan_id}.json"
            write_task_json(task, json_path)
            json_paths.append(json_path)
            report_paths.append(str(run_generate(task)))
        result: dict[str, Any] = {
            "json_files": [str(path) for path in json_paths],
            "report_files": report_paths,
        }

        # 生成报告后的处理逻辑
        upload_results: list[dict[str, Any]] = []
        # 全局默认审核人（--upload-reviewer 指定的），每个任务可被自身 reviewer_override 覆盖
        global_reviewer = normalize_text(args.upload_reviewer) or DEFAULT_REVIEWER

        if args.upload:
            # --upload 标志：直接上传所有报告，不询问
            for task, report_str in zip(tasks, report_paths):
                report_path = Path(report_str)
                task_reviewer = normalize_text(task.reviewer_override) or report_reviewer(task) or global_reviewer
                try:
                    payload = upload_report_via_browser(
                        report_path=report_path,
                        testplan_id=task.testplan_id,
                        plan_id=task.plan_id,
                        inner_audit_name=task_reviewer,
                    )
                    upload_results.append(payload)
                except RuleError as exc:
                    upload_results.append({"success": False, "plan_id": task.plan_id, "error": str(exc)})
        else:
            # 默认流程：逐个询问用户是否需要修改，然后自动上传
            for task, report_str in zip(tasks, report_paths):
                report_path = Path(report_str)
                # 每个任务使用各自的审核人
                task_reviewer = normalize_text(task.reviewer_override) or report_reviewer(task) or global_reviewer
                print(f"\n{'='*60}")
                print(f"报告已生成: {report_path.name}")
                print(f"任务编号: {task.plan_id}")
                print(f"审核人: {task_reviewer}")
                print(f"{'='*60}")

                # 询问用户是否需要修改
                needs_modification = prompt_yes_no("是否需要修改此报告？", default_yes=False)

                if needs_modification:
                    # 打开文件供用户编辑
                    open_file_for_editing(report_path)
                    # 等待用户确认修改完成
                    prompt_text("修改完成后请按回车确认（确保已保存文件）")

                # 询问用户是否上传此报告
                should_upload = prompt_yes_no("是否上传此报告到 PTC？", default_yes=True)
                if not should_upload:
                    print(f"跳过上传：{report_path.name}")
                    upload_results.append({"success": False, "plan_id": task.plan_id, "skipped": True, "message": "用户跳过上传"})
                    continue

                # 自动上传，使用当前任务的审核人
                print(f"\n正在上传报告，审核人: {task_reviewer}...")
                try:
                    payload = upload_report_via_browser(
                        report_path=report_path,
                        testplan_id=task.testplan_id,
                        plan_id=task.plan_id,
                        inner_audit_name=task_reviewer,
                    )
                    upload_results.append(payload)
                    print(f"✓ 报告上传成功")
                except RuleError as exc:
                    upload_results.append({"success": False, "plan_id": task.plan_id, "error": str(exc)})
                    print(f"✗ 报告上传失败: {exc}")

        result["browser_uploads"] = upload_results

        print(
            json.dumps(
                {
                    "success": True,
                    "instruction": args.instruction,
                    "ptc_ids": [task.plan_id for task in tasks],
                    **result,
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return 0

    if args.command == "route":
        task = load_task_from_json(args.task_json)
        validate_task_context(task)
        decision = build_route_decision(task)
        print(json.dumps(create_execution_plan(task, decision), ensure_ascii=False, indent=2))
        return 0

    if args.command == "generate":
        task = load_task_from_json(args.task_json)
        apply_runtime_overrides(
            task,
            actual_model=args.actual_model,
            version_image=args.version_image,
            reviewer=args.reviewer,
            source_report=args.source_report,
        )
        output_path = run_generate(task)
        print(json.dumps({"success": True, "output_path": str(output_path)}, ensure_ascii=False, indent=2))
        return 0

    if args.command == "auth-status":
        print(json.dumps({"success": True, **get_ptc_auth_status(args.token)}, ensure_ascii=False, indent=2))
        return 0

    if args.command == "upload":
        token = resolve_token(args.token)
        payload = upload_report_to_ptc(
            token=token,
            testplan_id=args.testplan_id,
            report_path=args.report_path,
            inner_audit_name=args.audit_name,
            inner_audit_account=args.audit_account,
            report_type=args.report_type,
        )
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return 0

    if args.command == "browser-upload":
        reviewer = normalize_text(args.audit_name) or _read_report_reviewer_from_excel(args.report_path)
        payload = upload_report_via_browser(
            report_path=args.report_path,
            testplan_id=args.testplan_id,
            plan_id=args.plan_id,
            inner_audit_name=reviewer,
            report_type=args.report_type,
            timeout_seconds=args.timeout,
        )
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return 0

    if args.command == "login-and-upload":
        reviewer = normalize_text(args.audit_name) or _read_report_reviewer_from_excel(args.report_path)
        payload = upload_report_via_browser(
            report_path=args.report_path,
            testplan_id=args.testplan_id,
            plan_id=args.plan_id,
            inner_audit_name=reviewer,
            report_type=args.report_type,
            timeout_seconds=args.upload_timeout,
            wait_for_login=True,
        )
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return 0

    parser.error("未知命令")
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
