#!/usr/bin/env python3
"""Fast local history index for PTC report generation.

The index is intentionally small and boring: generation-time work should read a
single JSON file first, and only fall back to PTC/Jira/log scans when the entry is
missing or stale.
"""

from __future__ import annotations

import argparse
import json
import re
from datetime import datetime, timezone
from pathlib import Path
from typing import Any


ROOT = Path(__file__).resolve().parents[1]
PTC_DIR = ROOT / "ptc-json-output"
OUTPUT_DIR = ROOT / "testoutput"
INDEX_PATH = ROOT / "report-history-index.json"
OVERRIDES_PATH = ROOT / "report-history-overrides.json"

TEMPLATE_DIRS = {
    "trial": ROOT / "试产测试报告模版",
    "compatibility": ROOT / "兼容性测试报告模版",
    "pressure": ROOT / "压力测试报告模版",
    "pid": ROOT / "简测PID模版",
    "production_guide": ROOT / "生产测试指南模版",
    "project": ROOT / "项目测试报告模版",
}

MODEL_RE = re.compile(r"[A-Z]{1,5}\d{2,3}[A-Z0-9-]*")
SIZE_RE = re.compile(r"(43|50|55|65|75|86|98|105|110)")


def load_json(path: Path, default: Any) -> Any:
    if not path.exists():
        return default
    with path.open("r", encoding="utf-8") as fh:
        return json.load(fh)


def save_json(path: Path, data: Any) -> None:
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def norm_text(value: Any) -> str:
    return str(value or "").strip()


def date_token(value: str) -> str:
    return re.sub(r"\D", "", value or "")[:8]


def result_token(value: str) -> str:
    text = norm_text(value).upper()
    if "FAIL" in text or "测试完成FAIL" in text:
        return "FAIL"
    if "PASS" in text or "测试完成PASS" in text:
        return "PASS"
    if "中断" in text:
        return "测试中断"
    return norm_text(value)


def model_aliases(record: dict[str, Any]) -> list[str]:
    aliases: list[str] = []
    for key in ("actual_model", "product_model"):
        value = norm_text(record.get(key))
        if value and value not in aliases:
            aliases.append(value)
    for value in MODEL_RE.findall(norm_text(record.get("task_name"))):
        if value not in aliases:
            aliases.append(value)
    return aliases


def series_aliases(model: str) -> list[str]:
    aliases = [model]
    without_size = SIZE_RE.sub("XX", model, count=1)
    if without_size != model:
        aliases.append(without_size)
    short = re.sub(r"\d{2,3}", "XX", model, count=1)
    if short != model and short not in aliases:
        aliases.append(short)
    return aliases


def task_keywords(record: dict[str, Any]) -> list[str]:
    text = " ".join(
        [
            norm_text(record.get("task_name")),
            norm_text(record.get("actual_model")),
            norm_text(record.get("product_model")),
            " ".join(norm_text(s.get("name")) for s in record.get("subtasks", []) if isinstance(s, dict)),
        ]
    )
    keywords: list[str] = []
    for model in model_aliases(record):
        keywords.extend(series_aliases(model))
    for token in ("MAXXVL", "CDE31", "CDE14", "Project ID", "PC模块", "PID", "压力", "兼容性"):
        if token.lower() in text.lower() and token not in keywords:
            keywords.append(token)
    return [k for k in keywords if k]


def score_template(path: Path, keywords: list[str]) -> int:
    name = path.name.lower()
    score = 0
    for kw in keywords:
        key = kw.lower()
        if key and key in name:
            score += 10 + min(len(key), 12)
    if "fail" in name:
        score += 1
    return score


def best_templates(kind: str, record: dict[str, Any], limit: int = 4) -> list[str]:
    folder = TEMPLATE_DIRS[kind]
    if not folder.exists():
        return []
    keywords = task_keywords(record)
    candidates = []
    for path in folder.glob("*.xls*"):
        candidates.append((score_template(path, keywords), path.stat().st_mtime, path))
    candidates.sort(key=lambda item: (item[0], item[1]), reverse=True)
    return [str(path) for score, _mtime, path in candidates[:limit] if score > 0][:limit]


def route(record: dict[str, Any]) -> dict[str, Any]:
    post = norm_text(record.get("test_post"))
    task = norm_text(record.get("task_name"))
    subtasks = [norm_text(s.get("name")) for s in record.get("subtasks", []) if isinstance(s, dict)]
    subtext = " ".join(subtasks)
    result = result_token(norm_text(record.get("result")))

    if "兼容性" in post:
        return {
            "report_kind": "compatibility",
            "skill": "compatibility-test-report",
            "template_candidates": best_templates("compatibility", record),
        }
    if "压力" in post or (not post and "压力测试" in task):
        return {
            "report_kind": "pressure",
            "skill": "pressure-test-report",
            "template_candidates": best_templates("pressure", record),
        }

    templates: list[str] = []
    kind = "integration"
    if "试产测试" in subtext or "试产软件测试" in subtext or "集成" in post:
        templates.extend(best_templates("trial", record))
        kind = "trial_integration"
    if "PC模块" in subtext or "PC 模块" in subtext:
        templates.extend(best_templates("project", {**record, "task_name": task + " PC模块"}))
    if "PID" in subtext:
        templates.extend(best_templates("pid", record))
    if "生产测试指南" in subtext:
        templates.extend(best_templates("production_guide", record))

    seen: set[str] = set()
    unique_templates = []
    for item in templates:
        if item not in seen:
            seen.add(item)
            unique_templates.append(item)

    return {
        "report_kind": kind,
        "skill": "integration-test-report",
        "template_candidates": unique_templates,
        "result": result,
    }


def output_matches(record: dict[str, Any]) -> list[str]:
    if not OUTPUT_DIR.exists():
        return []
    aliases = model_aliases(record)
    date = date_token(norm_text(record.get("date_value")))
    result = result_token(norm_text(record.get("result")))
    matches = []
    for path in OUTPUT_DIR.glob("*.xls*"):
        name = path.name
        name_upper = name.upper()
        model_hit = any(alias and alias in name for alias in aliases)
        date_hit = not date or date in name
        result_hit = not result or result.upper() in name_upper or result in name
        if model_hit and date_hit and result_hit:
            matches.append((path.stat().st_mtime, str(path)))
    matches.sort(reverse=True)
    return [path for _mtime, path in matches]


def issue_cache_from(record: dict[str, Any]) -> dict[str, Any]:
    cache: dict[str, Any] = {}
    for issue in record.get("issues", []) or []:
        if not isinstance(issue, dict):
            continue
        issue_id = norm_text(issue.get("issue_id"))
        if not issue_id:
            continue
        cache[issue_id] = {
            "url": issue.get("url"),
            "issue_type": issue.get("issue_type"),
            "level": issue.get("level"),
            "summary": issue.get("summary"),
            "description": issue.get("description"),
            "created_at": issue.get("created_at"),
            "source": "ptc-json-output",
        }
    return cache


def build_index() -> dict[str, Any]:
    overrides = load_json(OVERRIDES_PATH, {"tasks": {}, "issues": {}})
    tasks: dict[str, Any] = {}
    issues: dict[str, Any] = {}

    for path in sorted(PTC_DIR.glob("*.json")):
        record = load_json(path, {})
        plan_id = norm_text(record.get("plan_id")) or path.stem
        if plan_id.startswith("_"):
            continue
        route_info = route(record)
        entry = {
            "plan_id": plan_id,
            "history_index_contract": "lookup_only_follow_active_skill_for_generation",
            "task_json": str(path),
            "task_name": record.get("task_name"),
            "product_model": record.get("product_model"),
            "actual_model": record.get("actual_model"),
            "test_post": record.get("test_post"),
            "project_phase": record.get("project_phase"),
            "round_label": record.get("round_label"),
            "result": result_token(norm_text(record.get("result"))),
            "tester": record.get("tester"),
            "reporter": record.get("reporter"),
            "date_value": record.get("date_value"),
            "actual_start_value": record.get("actual_start_value"),
            "jira_url": record.get("jira_url"),
            "bug_links": record.get("bug_links"),
            "version_image": record.get("version_image"),
            "source_report": record.get("source_report"),
            "subtasks": record.get("subtasks", []),
            "route": route_info,
            "outputs": output_matches(record),
            "model_aliases": model_aliases(record),
            "must_validate_output_against_skill": True,
        }
        entry.update(overrides.get("tasks", {}).get(plan_id, {}))
        tasks[plan_id] = entry
        issues.update(issue_cache_from(record))

    issues.update(overrides.get("issues", {}))
    return {
        "schema_version": 1,
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "root": str(ROOT),
        "task_count": len(tasks),
        "tasks": tasks,
        "issues": issues,
    }


def print_lookup(index: dict[str, Any], plan_id: str) -> int:
    task = index.get("tasks", {}).get(plan_id)
    if not task:
        print(json.dumps({"found": False, "plan_id": plan_id}, ensure_ascii=False, indent=2))
        return 1
    bug_ids = re.findall(r"[A-Z]\d+-\d+|[A-Z]+-\d+", norm_text(task.get("bug_links")))
    issue_details = {issue_id: index.get("issues", {}).get(issue_id) for issue_id in bug_ids}
    payload = {
        "found": True,
        "plan_id": plan_id,
        "task_json": task.get("task_json"),
        "actual_model": task.get("actual_model"),
        "test_post": task.get("test_post"),
        "result": task.get("result"),
        "date_value": task.get("date_value"),
        "route": task.get("route"),
        "outputs": task.get("outputs"),
        "bug_links": task.get("bug_links"),
        "issues": issue_details,
        "version_image": task.get("version_image"),
    }
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Build and query the PTC report history index.")
    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("rebuild", help="Rebuild report-history-index.json")
    lookup = sub.add_parser("lookup", help="Lookup one plan id")
    lookup.add_argument("plan_id")
    args = parser.parse_args()

    if args.command == "rebuild":
        index = build_index()
        save_json(INDEX_PATH, index)
        print(json.dumps({"index": str(INDEX_PATH), "task_count": index["task_count"]}, ensure_ascii=False, indent=2))
        return 0

    if args.command == "lookup":
        index = load_json(INDEX_PATH, None)
        if index is None:
            index = build_index()
            save_json(INDEX_PATH, index)
        return print_lookup(index, args.plan_id)

    return 2


if __name__ == "__main__":
    raise SystemExit(main())
