# PTC report history fast path

Use this local index before scanning logs, opening Jira, or browsing PTC.
It is a lookup accelerator only. It must never replace the active report skill's
generation, sheet cleanup, image insertion, issue-list, or final QA rules.

## Files

- `report-history-index.json`: generated fast lookup cache.
- `report-history-overrides.json`: manual confirmed mappings that must survive index rebuilds.
- `scripts/report_history.py`: rebuilds and queries the cache.

## Commands

```bash
python3 scripts/report_history.py rebuild
```

```bash
python3 scripts/report_history.py lookup PTC-TA-20260409-001-TP004
```

## Workflow

1. Query `report-history-index.json` by PTC plan id.
2. If found, use the cached route, template candidates, output matches, and confirmed issue mappings only as input facts.
3. Read the matching `ptc-json-output/*.json` only for full task details.
4. Rebuild the index only after new PTC JSON files, templates, or output reports are added.
5. Use logs and Chrome/Jira only when the index has no entry or no confirmed issue mapping.
6. Generate or repair the workbook by following the active skill, especially the
   required kept sheets, removed sheets, version image placement, issue list URL
   format, remarks policy, and result-column verification.

## Guardrail

Never return an indexed historical output without opening and validating it
against the current skill checklist. A cached output can be reused only after it
passes the same checks as a freshly generated report.

Version image paths in the index are metadata only. For report generation, still follow the current report-skill rule: use the current prompt image or an explicitly supplied local image path.
