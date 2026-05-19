"""Run registered procurement platform scrapers and export the summary Excel."""
from __future__ import annotations

import argparse
import inspect
import importlib.util
import sys
import traceback
from pathlib import Path

from excel_export import export_summary_excel
from scraper_common import DATE_FILTER, parse_date_filter


ROOT = Path(__file__).resolve().parent

PLATFORMS = [
    # {
    #     "platform_no": 1,
    #     "platform_name": "大唐电子商务平台",
    #     "script": ROOT / "1_2scripts" / "scrape_fzb_0506.py",
    # },
    {
        "platform_no": 2,
        "platform_name": "黔招云平台",
        "script": ROOT / "1_2scripts" / "scrape_gzny_0506.py",
    },
    # {
    #     "platform_no": 3,
    #     "platform_name": "国家电投平台项目",
    #     "script": ROOT / "3国家电投平台项目" / "scraper.py",
    # },
    # {
    #     "platform_no": 4,
    #     "platform_name": "陕投电子招标平台",
    #     "script": ROOT / "4陕投电子招标平台" / "scraper.py",
    # },
    # {
    #     "platform_no": 5,
    #     "platform_name": "铁建汇平台",
    #     "script": ROOT / "5铁建汇平台" / "scraper.py",
    # },
    # {
    #     "platform_no": 6,
    #     "platform_name": "冀中能源平台",
    #     "script": ROOT / "6冀中能源平台" / "scraper.py",
    # },
    {
        "platform_no": 7,
        "platform_name": "中国有色平台项目",
        "script": ROOT / "7中国有色平台项目" / "scraper.py",
    },
]


def load_scraper(script_path: Path):
    module_name = f"scraper_{abs(hash(script_path))}"
    spec = importlib.util.spec_from_file_location(module_name, script_path)
    if spec is None or spec.loader is None:
        raise ImportError(f"无法加载脚本: {script_path}")
    module = importlib.util.module_from_spec(spec)
    sys.modules[module_name] = module
    spec.loader.exec_module(module)
    if not hasattr(module, "scrape"):
        raise AttributeError(f"{script_path} 未提供 scrape() 函数")
    return module.scrape


def run_platform(platform: dict, start_date: str | None = None) -> list[dict]:
    print("=" * 70)
    print(f"开始采集: {platform['platform_no']} {platform['platform_name']}")
    scraper = load_scraper(platform["script"])
    signature = inspect.signature(scraper)
    if "start_date" in signature.parameters:
        rows = scraper(start_date=start_date)
    else:
        rows = scraper()
    if not isinstance(rows, list):
        raise TypeError("scrape() 必须返回 list[dict]")
    print(f"[OK] {platform['platform_name']} 返回 {len(rows)} 行明细")
    return rows


def ask_start_date(default_date=DATE_FILTER) -> str:
    """Ask the operator for the shared date filter before scraping."""
    default_text = default_date.isoformat()
    try:
        import tkinter as tk
        from tkinter import simpledialog

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        value = simpledialog.askstring(
            "采集开始日期",
            "请输入筛选开始日期 (YYYY-MM-DD)：",
            initialvalue=default_text,
            parent=root,
        )
        root.destroy()
    except Exception as exc:
        print(f"[WARN] 日期弹窗不可用，改用默认日期 {default_text}: {exc}")
        value = default_text

    if value is None or not str(value).strip():
        value = default_text
    parsed = parse_date_filter(value)
    return parsed.isoformat()


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--platform",
        type=int,
        choices=[p["platform_no"] for p in PLATFORMS],
        help="只运行指定平台编号，例如 1、2、4、6 或 7",
    )
    parser.add_argument(
        "--start-date",
        help="开始日期，格式 YYYY-MM-DD；支持第 4 平台，默认使用公共 DATE_FILTER",
    )
    parser.add_argument(
        "--output",
        default=str(ROOT / "采购项目信息汇总.xlsx"),
        help="输出 Excel 文件路径",
    )
    args = parser.parse_args()
    start_date = args.start_date or ask_start_date()
    print(f"[INFO] 本次采集开始日期: {start_date}")

    selected = [
        p for p in PLATFORMS
        if args.platform is None or p["platform_no"] == args.platform
    ]

    all_rows = []
    for platform in selected:
        try:
            all_rows.extend(run_platform(platform, start_date=start_date))
        except Exception as exc:
            print(f"[ERR] {platform['platform_name']} 采集失败: {exc}")
            traceback.print_exc()

    export_summary_excel(all_rows, args.output)


if __name__ == "__main__":
    main()
