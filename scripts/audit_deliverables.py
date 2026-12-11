#!/usr/bin/env python3
"""Audit institutional research deliverables without modifying source files."""

import argparse
import html as html_lib
import json
import math
import re
import shutil
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path

DISCLAIMER = "内容仅供参考，不构成任何投资建议"
ERROR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")
FORBIDDEN_PATTERNS = (
    r"目标价\s*[:：]\s*(?:[¥$￥]|\d)",
    r"(?:给予|给出|维持).{0,12}(?:买入|卖出|增持|减持).{0,6}(?:评级|建议)",
    r"建议.{0,8}(?:买入|卖出|增持|减持)",
    r"(?:买入|卖出|增持|减持)\s*评级",
)
EXTERNAL_RESOURCE_PATTERNS = (
    r"<(?:script|link|img)\b[^>]*(?:src|href)\s*=\s*[\"'](?:https?:)?//",
    r"@import\s+(?:url\()?\s*[\"']?(?:https?:)?//",
    r"url\(\s*[\"']?(?:https?:)?//",
)


def read_text(path):
    return Path(path).read_text(encoding="utf-8")


def normalize_space(text):
    return re.sub(r"\s+", "", text)


def visible_text(text):
    return normalize_space(html_lib.unescape(re.sub(r"<[^>]+>", "", text)))


def parse_number(value):
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    match = re.search(r"[-+]?\d+(?:\.\d+)?", str(value).replace(",", "").replace("−", "-"))
    return float(match.group()) if match else None


def numbers_match(actual, expected, tolerance):
    left, right = parse_number(actual), parse_number(expected)
    if left is None or right is None:
        return False
    return math.isclose(left, right, rel_tol=tolerance, abs_tol=tolerance)


def script_blocks(text):
    blocks = []
    for match in re.finditer(r"<script\b([^>]*)>(.*?)</script>", text, re.S | re.I):
        attrs, body = match.group(1), match.group(2)
        if re.search(r"type\s*=\s*[\"']application/json[\"']", attrs, re.I):
            continue
        if re.search(r"\bsrc\s*=", attrs, re.I):
            continue
        blocks.append(body)
    return blocks


def json_payload(text):
    fallback = None
    for match in re.finditer(r"<script\b([^>]*)>(.*?)</script>", text, re.S | re.I):
        attrs, body = match.group(1), match.group(2)
        if not re.search(r"type\s*=\s*[\"']application/json[\"']", attrs, re.I):
            continue
        payload = json.loads(html_lib.unescape(body))
        if re.search(r"id\s*=\s*[\"']verified-data[\"']", attrs, re.I):
            return payload
        if fallback is None:
            fallback = payload
    if fallback is None:
        raise ValueError("未找到 application/json 数据块")
    return fallback


def get_path(payload, path):
    value = payload
    for part in path.split("."):
        value = value[int(part)] if isinstance(value, list) else value[part]
    return value


def compliance_issues(text):
    issues = []
    for line in text.splitlines():
        if any(token in line for token in ("不构成", "不含", "禁止", "不得", "无目标价")):
            continue
        for pattern in FORBIDDEN_PATTERNS:
            if re.search(pattern, line):
                issues.append({"pattern": pattern, "line": line.strip()[:160]})
    return issues


def formula_key_variants(filename, sheet, coord):
    return {
        f"'[{filename}]{sheet}'!{coord}".lower(),
        f"'[{filename}]{sheet}'!{coord}".replace("'", "").lower(),
        f"[{filename}]{sheet}!{coord}".lower(),
        f"{sheet}!{coord}".lower(),
    }


def scalar_value(raw):
    if hasattr(raw, "value"):
        raw = raw.value
    if hasattr(raw, "shape") and getattr(raw, "size", 0) == 1:
        raw = raw.flat[0]
    if isinstance(raw, (list, tuple)):
        while isinstance(raw, (list, tuple)) and len(raw) == 1:
            raw = raw[0]
        if isinstance(raw, (list, tuple)) and raw and isinstance(raw[0], (list, tuple)):
            raw = raw[0][0]
    if hasattr(raw, "item"):
        raw = raw.item()
    return raw


def audit_formulas(path, checks, details):
    try:
        import formulas
        from openpyxl import load_workbook
    except ImportError as exc:
        checks.append({"name": "excel_dependencies", "status": "FAIL", "detail": str(exc)})
        return None, None

    path = Path(path)
    wf = load_workbook(path, data_only=False)
    wv = load_workbook(path, data_only=True)
    formula_cells = []
    errors = []
    missing_cache = []
    for ws in wf.worksheets:
        cached_ws = wv[ws.title]
        for row in ws.iter_rows():
            for cell in row:
                cached = cached_ws[cell.coordinate].value
                if cell.data_type == "f":
                    formula_cells.append((ws.title, cell.coordinate, cell.value))
                    if cached is None:
                        missing_cache.append(f"{ws.title}!{cell.coordinate}")
                for value in (cell.value, cached):
                    if isinstance(value, str) and any(token in value for token in ERROR_TOKENS):
                        errors.append({"sheet": ws.title, "cell": cell.coordinate, "value": value})

    checks.append({
        "name": "excel_formula_errors",
        "status": "PASS" if not errors else "FAIL",
        "detail": {"count": len(errors), "items": errors[:20]},
    })
    checks.append({
        "name": "excel_formula_cache",
        "status": "PASS" if not missing_cache else "FAIL",
        "detail": {"formula_count": len(formula_cells), "missing_count": len(missing_cache), "items": missing_cache[:20]},
    })
    if not formula_cells:
        checks.append({"name": "excel_has_formulas", "status": "FAIL", "detail": "工作簿中没有公式"})
        return wf, wv

    try:
        model = formulas.ExcelModel().loads(str(path)).finish()
        solution = model.calculate()
    except Exception as exc:
        checks.append({"name": "excel_real_evaluation", "status": "FAIL", "detail": repr(exc)})
        return wf, wv

    normalized_solution = {key.replace("'", "").lower(): key for key in solution}
    evaluation_errors = []
    mismatches = []
    max_deviation = 0.0
    for sheet, coord, formula in formula_cells:
        variants = formula_key_variants(path.name, sheet, coord)
        key = next((normalized_solution[v] for v in variants if v in normalized_solution), None)
        if key is None:
            evaluation_errors.append({"sheet": sheet, "cell": coord, "formula": formula, "error": "missing solution key"})
            continue
        try:
            evaluated = scalar_value(solution[key])
            cached = wv[sheet][coord].value
            if isinstance(evaluated, str) and any(token in evaluated for token in ERROR_TOKENS):
                raise ValueError(evaluated)
            if isinstance(evaluated, (int, float)) and not isinstance(evaluated, bool):
                deviation = abs(float(evaluated) - float(cached))
                max_deviation = max(max_deviation, deviation)
                if not math.isclose(float(evaluated), float(cached), rel_tol=1e-9, abs_tol=1e-7):
                    mismatches.append({"sheet": sheet, "cell": coord, "evaluated": evaluated, "cached": cached, "deviation": deviation})
            elif str(evaluated) != str(cached):
                mismatches.append({"sheet": sheet, "cell": coord, "evaluated": evaluated, "cached": cached})
        except Exception as exc:
            evaluation_errors.append({"sheet": sheet, "cell": coord, "formula": formula, "error": repr(exc)})

    details["formula_evaluation"] = {
        "formula_count": len(formula_cells),
        "evaluation_errors": evaluation_errors[:20],
        "cache_mismatches": mismatches[:20],
        "max_abs_deviation": max_deviation,
    }
    checks.append({
        "name": "excel_real_evaluation",
        "status": "PASS" if not evaluation_errors else "FAIL",
        "detail": {"evaluated": len(formula_cells) - len(evaluation_errors), "errors": evaluation_errors[:20]},
    })
    checks.append({
        "name": "excel_cache_consistency",
        "status": "PASS" if not mismatches else "FAIL",
        "detail": {"mismatch_count": len(mismatches), "max_abs_deviation": max_deviation, "items": mismatches[:20]},
    })
    return wf, wv


def audit_html(path, label, checks):
    text = read_text(path)
    external = [pattern for pattern in EXTERNAL_RESOURCE_PATTERNS if re.search(pattern, text, re.I)]
    checks.append({"name": f"{label}_zero_external_dependencies", "status": "PASS" if not external else "FAIL", "detail": {"matched_patterns": external}})

    node = shutil.which("node")
    if not node:
        checks.append({"name": f"{label}_js_syntax", "status": "FAIL", "detail": "未找到 Node.js"})
    else:
        failures = []
        blocks = script_blocks(text)
        for index, block in enumerate(blocks, 1):
            result = subprocess.run([node, "--check"], input=block, text=True, capture_output=True)
            if result.returncode:
                failures.append({"script": index, "error": result.stderr.strip()[:500]})
        checks.append({"name": f"{label}_js_syntax", "status": "PASS" if not failures else "FAIL", "detail": {"script_count": len(blocks), "failures": failures}})
    return text


def audit_metrics(config_path, research_path, model_path, pitch_path, dashboard_path, cached_workbook, checks, details):
    config = json.loads(read_text(config_path))
    metrics = config.get("metrics", [])
    if not metrics:
        checks.append({"name": "core_metrics", "status": "FAIL", "detail": "指标配置为空"})
        return
    if not all((research_path, model_path, pitch_path, dashboard_path)):
        checks.append({"name": "core_metrics", "status": "FAIL", "detail": "四端指标校验需要研报、Excel、HTML 与看板路径"})
        return

    report = read_text(research_path)
    pitch = read_text(pitch_path)
    dashboard = read_text(dashboard_path)
    report_visible = visible_text(report)
    pitch_visible = visible_text(pitch)
    dashboard_visible = visible_text(dashboard)
    pitch_data = json_payload(pitch)
    dashboard_data = json_payload(dashboard)
    if cached_workbook is None:
        from openpyxl import load_workbook
        cached_workbook = load_workbook(model_path, data_only=True)

    rows = []
    for metric in metrics:
        expected = float(metric["expected"])
        tolerance = float(metric.get("tolerance", 1e-6))
        row = {"key": metric.get("key", metric.get("label", "unnamed")), "label": metric.get("label", ""), "checks": {}}

        excel = metric.get("excel", {})
        sheet, ref = excel.get("sheet"), excel.get("cell", "")
        if sheet and ref:
            if ref.upper().startswith("SUM(") and ref.endswith(")"):
                value = sum(cell.value for row_cells in cached_workbook[sheet][ref[4:-1]] for cell in row_cells)
            else:
                value = cached_workbook[sheet][ref].value
            row["checks"]["excel"] = {"value": value, "pass": numbers_match(value, expected, tolerance)}

        token = metric.get("report_token")
        if token is not None:
            found = normalize_space(str(token)) in report_visible
            row["checks"]["report"] = {"token": token, "found": found, "pass": found and numbers_match(token, expected, tolerance)}

        for label, payload, visible in (("pitch", pitch_data, pitch_visible), ("dashboard", dashboard_data, dashboard_visible)):
            spec = metric.get(label)
            if not spec:
                continue
            if isinstance(spec, str):
                spec = {"path": spec}
            raw = get_path(payload, spec["path"])
            raw_pass = numbers_match(raw, expected, tolerance)
            visible_token = spec.get("visible_token")
            visible_pass = None if visible_token is None else normalize_space(str(visible_token)) in visible
            row["checks"][label] = {"raw": raw, "raw_pass": raw_pass, "visible_token": visible_token, "visible_pass": visible_pass}

        def passed(item):
            return all(item.get(key, True) is not False for key in ("pass", "raw_pass", "visible_pass"))

        row["status"] = "PASS" if row["checks"] and all(passed(item) for item in row["checks"].values()) else "FAIL"
        rows.append(row)

    failed = [row for row in rows if row["status"] != "PASS"]
    details["metrics"] = rows
    checks.append({"name": "core_metrics_four_way", "status": "PASS" if not failed else "FAIL", "detail": {"metric_count": len(rows), "failed_count": len(failed), "failed_keys": [row["key"] for row in failed]}})


def build_parser():
    parser = argparse.ArgumentParser(description="审计机构级投研交付：真实公式求值、四端一致性、零外链、JS 语法与合规检查。")
    parser.add_argument("--research", type=Path, help="研报 Markdown 路径")
    parser.add_argument("--model", type=Path, help="Excel 模型路径")
    parser.add_argument("--pitch", type=Path, help="路演 HTML 路径")
    parser.add_argument("--dashboard", type=Path, help="交互看板 HTML 路径")
    parser.add_argument("--metrics", type=Path, help="核心指标配置 JSON")
    parser.add_argument("--output", type=Path, default=Path("audit_report.json"), help="JSON 报告输出路径")
    return parser


def main(argv=None):
    args = build_parser().parse_args(argv)
    if not any((args.research, args.model, args.pitch, args.dashboard, args.metrics)):
        print("错误：至少提供一个待审计文件或指标配置。", file=sys.stderr)
        return 2

    checks = []
    details = {}
    cached_workbook = None
    texts = {}
    try:
        for path in (args.research, args.model, args.pitch, args.dashboard, args.metrics):
            if path and not path.is_file():
                raise FileNotFoundError(f"文件不存在：{path}")

        if args.research:
            texts["research"] = read_text(args.research)
        if args.pitch:
            texts["pitch"] = audit_html(args.pitch, "pitch", checks)
        if args.dashboard:
            texts["dashboard"] = audit_html(args.dashboard, "dashboard", checks)
        if args.model:
            _, cached_workbook = audit_formulas(args.model, checks, details)
        if args.metrics:
            audit_metrics(args.metrics, args.research, args.model, args.pitch, args.dashboard, cached_workbook, checks, details)

        compliance = {label: compliance_issues(text) for label, text in texts.items()}
        checks.append({"name": "compliance_forbidden_recommendations", "status": "PASS" if not any(compliance.values()) else "FAIL", "detail": compliance})
        disclaimers = {label: DISCLAIMER in text for label, text in texts.items()}
        checks.append({"name": "compliance_disclaimer", "status": "PASS" if texts and all(disclaimers.values()) else "FAIL", "detail": disclaimers})
    except Exception as exc:
        checks.append({"name": "audit_execution", "status": "FAIL", "detail": repr(exc)})

    failed = [check for check in checks if check["status"] != "PASS"]
    report = {
        "status": "PASS" if not failed else "FAIL",
        "checked_at": datetime.now(timezone.utc).isoformat(),
        "summary": {"checks": len(checks), "passed": len(checks) - len(failed), "failed": len(failed)},
        "checks": checks,
        "details": details,
    }
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"status": report["status"], "summary": report["summary"], "failed_checks": [check["name"] for check in failed], "report": str(args.output)}, ensure_ascii=False, indent=2))
    return 0 if not failed else 1


if __name__ == "__main__":
    sys.exit(main())
