"""Temporary audit tool: compare raw unfiltered data with filtered results.

This file is intentionally separated from normal scraping/export code. It can
be deleted after the filtering rules are finalized.
"""
from __future__ import annotations

import argparse
import inspect
import sys
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import run_all
from scraper_common import DATE_FILTER, is_material_candidate_title, normalize_date, parse_date_filter, safe_text


DEFAULT_START_DATE = "2026-05-16"
DEFAULT_OUTPUT = str(ROOT / "原始数据过滤比对.xlsx")

RAW_HEADERS = [
    "平台编号", "平台名称", "标题", "发布时间", "详情链接",
    "标题过滤通过", "详情有物资明细", "过滤原因",
    "原始明细数", "有效明细数", "代表性明细名称",
]

FILTERED_HEADERS = [
    "平台编号", "平台名称", "项目名称", "发布时间", "详情链接",
    "物资名称", "型号规格", "数量", "单位", "备注",
]

DIFF_HEADERS = [
    "类型", *RAW_HEADERS,
]

SUMMARY_HEADERS = ["平台编号", "平台名称", "原始项目数", "正式项目数", "疑似漏抓", "疑似误收", "疑似误排"]


def row_key(platform_no: int, title: str, publish_time: str, detail_url: str) -> tuple:
    url = safe_text(detail_url)
    if url:
        return ("url", platform_no, url)
    return (
        "text",
        platform_no,
        safe_text(title),
        normalize_date(publish_time),
    )


def raw_key(row: dict) -> tuple:
    return row_key(
        int(row.get("platform_no") or 0),
        row.get("title", ""),
        row.get("publish_time", ""),
        row.get("detail_url", ""),
    )


def filtered_key(row: dict) -> tuple:
    return row_key(
        int(row.get("platform_no") or 0),
        row.get("project_name", ""),
        row.get("publish_time", ""),
        row.get("detail_url", ""),
    )


def load_platform_scraper(platform: dict):
    scraper = run_all.load_scraper(platform["script"])
    module = inspect.getmodule(scraper)
    if module is None or not hasattr(module, "scrape_raw"):
        raise AttributeError(f"{platform['script']} 未提供 scrape_raw()")
    return scraper, module.scrape_raw


def collect_audit_data(platforms: list[dict], start_date: str) -> tuple[list[dict], list[dict]]:
    raw_rows = []
    filtered_rows = []
    for platform in platforms:
        print("=" * 70)
        print(f"[AUDIT] 平台 {platform['platform_no']} {platform['platform_name']} 原始采集")
        try:
            scraper, scrape_raw = load_platform_scraper(platform)
            raw_result = scrape_raw(start_date=start_date)
            if not isinstance(raw_result, list):
                raise TypeError("scrape_raw() 必须返回 list[dict]")
            raw_rows.extend(raw_result)
            print(f"[AUDIT] 原始记录 {len(raw_result)} 条")
        except Exception as exc:
            print(f"[AUDIT-ERR] 平台 {platform['platform_no']} 原始采集失败: {exc}")
            raw_rows.append({
                "platform_no": platform["platform_no"],
                "platform_name": platform["platform_name"],
                "title": "[原始采集失败]",
                "publish_time": "",
                "detail_url": "",
                "title_filter_passed": "否",
                "detail_has_material": "否",
                "filter_reason": f"原始采集失败: {exc}",
                "raw_material_count": 0,
                "valid_material_count": 0,
                "sample_material_names": "",
            })
            continue

        print(f"[AUDIT] 平台 {platform['platform_no']} {platform['platform_name']} 正式过滤采集")
        try:
            filtered_result = scraper(start_date=start_date)
            if not isinstance(filtered_result, list):
                raise TypeError("scrape() 必须返回 list[dict]")
            filtered_rows.extend(filtered_result)
            print(f"[AUDIT] 正式明细 {len(filtered_result)} 行")
        except Exception as exc:
            print(f"[AUDIT-ERR] 平台 {platform['platform_no']} 正式过滤采集失败: {exc}")
    return raw_rows, filtered_rows


def collect_filtered_data(platforms: list[dict], start_date: str) -> list[dict]:
    filtered_rows = []
    for platform in platforms:
        print("=" * 70)
        print(f"[AUDIT] 平台 {platform['platform_no']} {platform['platform_name']} 正式过滤采集")
        try:
            scraper = run_all.load_scraper(platform["script"])
            filtered_result = scraper(start_date=start_date)
            if not isinstance(filtered_result, list):
                raise TypeError("scrape() 必须返回 list[dict]")
            filtered_rows.extend(filtered_result)
            print(f"[AUDIT] 正式明细 {len(filtered_result)} 行")
        except Exception as exc:
            print(f"[AUDIT-ERR] 平台 {platform['platform_no']} 正式过滤采集失败: {exc}")
    return filtered_rows


def load_raw_rows_from_report(filename: str, platform_no: int | None = None) -> list[dict]:
    path = Path(filename)
    if not path.exists():
        raise FileNotFoundError(f"未找到原始审计报告: {path}")
    wb = load_workbook(path, read_only=True, data_only=True)
    if not wb.worksheets:
        raise ValueError(f"审计报告没有工作表: {path}")
    ws = wb.worksheets[0]
    raw_rows = []
    for values in ws.iter_rows(min_row=2, values_only=True):
        if not values or not any(values):
            continue
        row = {
            "platform_no": values[0] if len(values) > 0 else "",
            "platform_name": values[1] if len(values) > 1 else "",
            "title": values[2] if len(values) > 2 else "",
            "publish_time": values[3] if len(values) > 3 else "",
            "detail_url": values[4] if len(values) > 4 else "",
            "title_filter_passed": values[5] if len(values) > 5 else "",
            "detail_has_material": values[6] if len(values) > 6 else "",
            "filter_reason": values[7] if len(values) > 7 else "",
            "raw_material_count": values[8] if len(values) > 8 else "",
            "valid_material_count": values[9] if len(values) > 9 else "",
            "sample_material_names": values[10] if len(values) > 10 else "",
        }
        try:
            row_platform_no = int(row.get("platform_no") or 0)
        except ValueError:
            row_platform_no = 0
        if platform_no is not None and row_platform_no != platform_no:
            continue
        row["title_filter_passed"] = "是" if is_material_candidate_title(row.get("title", "")) else "否"
        try:
            valid_count = int(row.get("valid_material_count") or 0)
        except (TypeError, ValueError):
            valid_count = 0
        row["detail_has_material"] = "是" if valid_count > 0 else "否"
        raw_rows.append(row)
    wb.close()
    print(f"[AUDIT] 已复用原始审计记录 {len(raw_rows)} 条: {path.resolve()}")
    return raw_rows


def build_diff_rows(raw_rows: list[dict], filtered_rows: list[dict]) -> tuple[list[dict], list[dict], list[dict]]:
    filtered_by_key = defaultdict(list)
    for row in filtered_rows:
        filtered_by_key[filtered_key(row)].append(row)
    raw_by_key = {raw_key(row): row for row in raw_rows}

    missing = []
    false_positive = []
    wrongly_excluded = []

    for row in raw_rows:
        key = raw_key(row)
        has_material = row.get("detail_has_material") == "是"
        title_passed = row.get("title_filter_passed") == "是"
        in_filtered = key in filtered_by_key
        if has_material and not in_filtered:
            missing.append(row)
        if has_material and not title_passed:
            wrongly_excluded.append(row)

    for row in filtered_rows:
        key = filtered_key(row)
        raw = raw_by_key.get(key)
        if raw and (raw.get("title_filter_passed") != "是" or raw.get("detail_has_material") != "是"):
            false_positive.append(raw)

    return missing, false_positive, wrongly_excluded


def raw_values(row: dict) -> list:
    return [
        row.get("platform_no", ""),
        row.get("platform_name", ""),
        row.get("title", ""),
        row.get("publish_time", ""),
        row.get("detail_url", ""),
        row.get("title_filter_passed", ""),
        row.get("detail_has_material", ""),
        row.get("filter_reason", ""),
        row.get("raw_material_count", ""),
        row.get("valid_material_count", ""),
        row.get("sample_material_names", ""),
    ]


def filtered_values(row: dict) -> list:
    return [
        row.get("platform_no", ""),
        row.get("platform_name", ""),
        row.get("project_name", ""),
        row.get("publish_time", ""),
        row.get("detail_url", ""),
        row.get("material_name", ""),
        row.get("spec", ""),
        row.get("quantity", ""),
        row.get("unit", ""),
        row.get("remark", ""),
    ]


def write_sheet(wb: Workbook, title: str, headers: list[str], rows: list[list]) -> None:
    ws = wb.create_sheet(title)
    header_fill = PatternFill("solid", fgColor="4472C4")
    header_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="微软雅黑", size=10)
    border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    for col, header in enumerate(headers, 1):
        cell = ws.cell(1, col, header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    for row_index, values in enumerate(rows, 2):
        for col, value in enumerate(values, 1):
            cell = ws.cell(row_index, col, value)
            cell.font = body_font
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = border
    for col, header in enumerate(headers, 1):
        width = 14
        if any(key in header for key in ["标题", "名称", "原因", "链接"]):
            width = 45
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def export_audit_report(raw_rows: list[dict], filtered_rows: list[dict], filename: str) -> str:
    missing, false_positive, wrongly_excluded = build_diff_rows(raw_rows, filtered_rows)
    wb = Workbook()
    wb.remove(wb.active)

    write_sheet(wb, "原始项目列表", RAW_HEADERS, [raw_values(row) for row in raw_rows])
    write_sheet(wb, "过滤后结果", FILTERED_HEADERS, [filtered_values(row) for row in filtered_rows])
    write_sheet(wb, "疑似漏抓", DIFF_HEADERS, [["疑似漏抓", *raw_values(row)] for row in missing])
    write_sheet(wb, "疑似误收", DIFF_HEADERS, [["疑似误收", *raw_values(row)] for row in false_positive])
    write_sheet(wb, "疑似误排", DIFF_HEADERS, [["疑似误排", *raw_values(row)] for row in wrongly_excluded])

    raw_counter = Counter(int(row.get("platform_no") or 0) for row in raw_rows)
    filtered_projects = {filtered_key(row) for row in filtered_rows}
    filtered_counter = Counter(key[1] for key in filtered_projects)
    missing_counter = Counter(int(row.get("platform_no") or 0) for row in missing)
    false_positive_counter = Counter(int(row.get("platform_no") or 0) for row in false_positive)
    wrongly_excluded_counter = Counter(int(row.get("platform_no") or 0) for row in wrongly_excluded)
    summary_rows = []
    for platform in run_all.PLATFORMS:
        platform_no = platform["platform_no"]
        summary_rows.append([
            platform_no,
            platform["platform_name"],
            raw_counter[platform_no],
            filtered_counter[platform_no],
            missing_counter[platform_no],
            false_positive_counter[platform_no],
            wrongly_excluded_counter[platform_no],
        ])
    write_sheet(wb, "统计汇总", SUMMARY_HEADERS, summary_rows)

    wb.save(filename)
    output = str(Path(filename).resolve())
    print(f"[OK] 审计报告已导出: {output}")
    return output


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--platform", type=int, choices=[p["platform_no"] for p in run_all.PLATFORMS])
    parser.add_argument("--start-date", default=DEFAULT_START_DATE)
    parser.add_argument("--output", default=DEFAULT_OUTPUT)
    parser.add_argument(
        "--reuse-raw-from",
        help="复用已有审计 Excel 的原始项目列表，只重新执行正式过滤采集",
    )
    args = parser.parse_args()

    start_date = parse_date_filter(args.start_date, default=parse_date_filter(DEFAULT_START_DATE)).isoformat()
    platforms = [
        platform for platform in run_all.PLATFORMS
        if args.platform is None or args.platform == platform["platform_no"]
    ]
    if args.reuse_raw_from:
        raw_rows = load_raw_rows_from_report(args.reuse_raw_from, platform_no=args.platform)
        filtered_rows = collect_filtered_data(platforms, start_date)
    else:
        raw_rows, filtered_rows = collect_audit_data(platforms, start_date)
    print(f"[AUDIT] 即将导出审计报告: {Path(args.output).resolve()}")
    export_audit_report(raw_rows, filtered_rows, args.output)


if __name__ == "__main__":
    main()
