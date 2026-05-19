"""Unified scraper adapter for 铁建汇采工程物资设备电商平台."""
from __future__ import annotations

import re
import sys
import time
from pathlib import Path
from urllib.parse import urljoin, urlparse

import requests
import urllib3
from openpyxl import load_workbook
from selenium.webdriver.common.by import By
try:
    from docx import Document
except ImportError:
    Document = None

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from scraper_common import (  # noqa: E402
    DATE_FILTER,
    build_rows,
    build_raw_audit_record,
    click_first,
    click_next_page,
    close_driver,
    collect_links_with_dates,
    collect_projects_from_body,
    create_driver,
    date_in_range,
    filter_material_projects,
    has_confirmed_material_detail,
    normalize_date,
    parse_date_filter,
    safe_text,
    wait_ready,
)

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


PLATFORM_NO = 5
PLATFORM_NAME = "铁建汇平台"
HOME_URL = "https://www.crcchc.com/zthcw/"
INQUIRY_URL = "https://www.crcchc.com/zthcw/zbxx/004003/"
DOWNLOAD_DIR = Path(__file__).resolve().parent / "downloads"
CURRENT_DATE_FILTER = DATE_FILTER
DATE_FILTER_TEXT = DATE_FILTER.isoformat()


def configure_date_filter(start_date=None):
    global CURRENT_DATE_FILTER, DATE_FILTER_TEXT
    CURRENT_DATE_FILTER = parse_date_filter(start_date)
    DATE_FILTER_TEXT = CURRENT_DATE_FILTER.isoformat()
    print(f"[{PLATFORM_NAME}] 筛选开始日期: {DATE_FILTER_TEXT}")
    return CURRENT_DATE_FILTER


def open_announcement_list(driver) -> None:
    driver.get(HOME_URL)
    wait_ready(driver)
    clicked = click_first(
        driver,
        [
            "//*[contains(normalize-space(.), '询价公告')]/ancestor::*[self::div or self::li or self::section][1]//*[contains(normalize-space(.), '更多')]",
            "//a[contains(normalize-space(.), '更多') and contains(@href, '004003')]",
            "//a[contains(normalize-space(.), '询价公告')]",
            "//a[contains(@href, '004003')]",
        ],
        "进入询价公告更多页",
        timeout=8,
    )
    if not clicked or "004003" not in driver.current_url:
        print("[WARN] 点击询价公告失败或未进入列表，直接访问询价公告列表页")
        driver.get(INQUIRY_URL)
        wait_ready(driver)


def collect_projects(driver) -> list[dict]:
    projects = collect_raw_projects(driver)
    return filter_material_projects(
        projects,
        date_filter=CURRENT_DATE_FILTER,
        platform_name=PLATFORM_NAME,
    )


def collect_raw_projects(driver) -> list[dict]:
    projects = []
    page_no = 0
    while True:
        page_no += 1
        print(f"\n[{PLATFORM_NAME}] 列表第 {page_no} 页")
        wait_ready(driver)
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight)")
        time.sleep(1)
        driver.execute_script("window.scrollTo(0, 0)")
        time.sleep(0.5)

        page_projects = collect_links_with_dates(driver, driver.current_url)
        page_projects.extend(collect_projects_from_body(driver, driver.current_url))
        valid_dates = []
        for project in page_projects:
            publish_time = normalize_date(project.get("publish_time", ""))
            if publish_time:
                valid_dates.append(publish_time)
            if not publish_time or not date_in_range(publish_time, CURRENT_DATE_FILTER):
                continue
            project["publish_time"] = publish_time
            projects.append(project)

        print(f"  本页候选 {len(page_projects)}，累计日期命中 {len(projects)}")
        if valid_dates and min(valid_dates) < DATE_FILTER_TEXT:
            print(f"  [OK] 已翻到 {DATE_FILTER_TEXT} 之前，停止翻页")
            break
        if not click_next_page(driver):
            print("  [OK] 无下一页，停止翻页")
            break

    return projects


def extract_detail_with_attachments(driver, fallback_title: str = "") -> dict:
    detail = extract_platform5_detail(driver, fallback_title)
    if not detail.get("materials"):
        detail["materials"] = parse_excel_attachment_materials(driver)
    return detail


def extract_platform5_detail(driver, fallback_title: str = "") -> dict:
    wait_ready(driver)
    body_text = safe_text(driver.find_element(By.TAG_NAME, "body").text)
    project_name = fallback_title
    for selector in [".bigtitle", ".detail-content h3", "h1", "h2"]:
        try:
            text = safe_text(driver.find_element(By.CSS_SELECTOR, selector).text)
            if is_valid_platform5_project_name(text):
                project_name = text
                break
        except Exception:
            continue

    publish_time = ""
    try:
        time_text = driver.find_element(By.CSS_SELECTOR, ".sub-cp").text
        match = re.search(r"信息时间[：:]\s*(\d{4}[/-]\d{1,2}[/-]\d{1,2})", time_text)
        if match:
            publish_time = match.group(1)
    except Exception:
        pass

    deadline = ""
    for pattern in [
        r"报价单递交上传截止时间[：:]\s*(\d{4}[-/年]\d{1,2}[-/月]\d{1,2}[日]?\s*\d{1,2}:\d{2})",
        r"递交上传截止时间[：:]\s*(\d{4}[-/年]\d{1,2}[-/月]\d{1,2}[日]?\s*\d{1,2}:\d{2})",
        r"截止时间[：:]\s*(\d{4}[-/年]\d{1,2}[-/月]\d{1,2}[日]?\s*\d{1,2}:\d{2})",
    ]:
        match = re.search(pattern, body_text)
        if match:
            deadline = match.group(1)
            break

    contact = ""
    organization = ""
    substance_text = body_text
    try:
        substance_text = driver.find_element(By.CSS_SELECTOR, ".substance").text
    except Exception:
        pass
    for pattern in [
        r"采\s*购\s*人[：:]\s*([^\n]+)",
        r"采购人[：:]\s*([^\n]+)",
        r"联系人[：:]\s*([^\n]+)",
    ]:
        match = re.search(pattern, substance_text)
        if match:
            contact = safe_text(match.group(1))
            break
    for pattern in [
        r"组织机构[：:]\s*([^\n]+)",
        r"组织单位[：:]\s*([^\n]+)",
        r"采购组织机构[：:]\s*([^\n]+)",
    ]:
        match = re.search(pattern, substance_text)
        if match:
            organization = safe_text(match.group(1))
            break

    materials = parse_platform5_html_tables(driver)
    return {
        "project_name": project_name,
        "publish_time": normalize_date(publish_time),
        "deadline": deadline,
        "contact": contact,
        "organization": organization,
        "materials": materials,
        "body_text": body_text,
    }


def is_valid_platform5_project_name(text: str) -> bool:
    text = safe_text(text)
    if len(text) <= 5:
        return False
    if any(key in text for key in ["当前位置", "首页", "招标信息", ">"]):
        return False
    return True


def parse_platform5_html_tables(driver) -> list[dict]:
    materials = []
    for table in driver.find_elements(By.CSS_SELECTOR, ".substance table, .MsoNormalTable"):
        materials.extend(parse_legacy_table_element(table))
    return materials


def parse_legacy_table_element(table_element) -> list[dict]:
    rows_data = []
    try:
        rows = table_element.find_elements(By.CSS_SELECTOR, "tr")
        if len(rows) < 2:
            return rows_data

        headers = []
        first_row_cells = rows[0].find_elements(By.CSS_SELECTOR, "th, td")
        for cell in first_row_cells:
            header_text = re.sub(r"[\s\u3000]+", "", cell.text.strip())
            headers.append(header_text)
        if not headers or len(headers) < 2:
            headers = ["序号", "包件号", "材料名称", "规格型号", "单位", "数量", "交货地点", "需求时间", "备注"]

        for row in rows[1:]:
            cells = row.find_elements(By.TAG_NAME, "td")
            if not cells:
                continue
            row_dict = map_legacy_cells(headers, [cell.text.strip() for cell in cells])
            if row_dict.get("材料名称") or row_dict.get("序号"):
                rows_data.append(row_dict)
    except Exception as exc:
        print(f"    [WARN] 解析HTML表格失败: {exc}")
    return rows_data


def map_legacy_cells(headers: list[str], values: list[str]) -> dict:
    row_data = {}
    for index, cell_text in enumerate(values):
        if "说明" in cell_text or "附件" in cell_text:
            continue
        col_name = headers[index] if index < len(headers) else f"列{index + 1}"
        if "序号" in col_name:
            row_data["序号"] = cell_text
        elif "包件" in col_name:
            row_data["包件号"] = cell_text
        elif "材料" in col_name or "物资" in col_name or "名称" in col_name or "产品" in col_name:
            row_data["材料名称"] = cell_text
        elif "规格" in col_name or "型号" in col_name:
            row_data["规格型号"] = cell_text
        elif "单位" in col_name:
            row_data["单位"] = cell_text
        elif "数量" in col_name or "拟定量" in col_name:
            row_data["数量"] = str(cell_text).replace(",", "")
        elif "时间" in col_name or "需求时间" in col_name:
            row_data["时间要求"] = cell_text
        elif "交货" in col_name or "地点" in col_name or "地址" in col_name:
            row_data["收货地址"] = cell_text
        elif "备注" in col_name:
            row_data["备注"] = cell_text
    for field in ["序号", "包件号", "材料名称", "规格型号", "单位", "数量", "时间要求", "收货地址", "备注"]:
        row_data.setdefault(field, "")
    return row_data


def parse_excel_attachment_materials(driver) -> list[dict]:
    attachment_urls = find_attachment_urls(driver)
    if not attachment_urls:
        return []

    DOWNLOAD_DIR.mkdir(exist_ok=True)
    cookies = {cookie["name"]: cookie["value"] for cookie in driver.get_cookies()}
    materials = []
    for index, url in enumerate(attachment_urls, 1):
        path = download_attachment(url, cookies, index)
        if not path:
            continue
        rows = parse_attachment_materials(path)
        materials.extend(rows)
        print(f"    [附件] {path.name} 提取物资表 {len(rows)} 行")
    return materials


def find_attachment_urls(driver) -> list[str]:
    urls = []
    seen = set()
    for anchor in driver.find_elements(By.TAG_NAME, "a"):
        try:
            href = anchor.get_attribute("href") or ""
            text = safe_text(anchor.text or anchor.get_attribute("title"))
            if not href:
                continue
            candidate = urljoin(driver.current_url, href)
            lower = candidate.lower()
            is_supported = any(ext in lower for ext in [".doc", ".docx", ".xls", ".xlsx", "readattachfile", "attachid"])
            is_quote = any(key in text for key in ["报价", "物资", "附件", "清单", "询价", "材料"])
            if not is_supported or not is_quote or candidate in seen:
                continue
            seen.add(candidate)
            urls.append(candidate)
        except Exception:
            continue
    return urls


def download_attachment(url: str, cookies: dict[str, str], index: int) -> Path | None:
    try:
        response = requests.get(url, cookies=cookies, timeout=30, verify=False)
        response.raise_for_status()
    except Exception as exc:
        print(f"    [WARN] 附件下载失败: {url} {exc}")
        return None

    suffix = infer_attachment_suffix(url, response.headers.get("content-type", ""))
    filename = f"attachment_{int(time.time())}_{index}{suffix}"
    path = DOWNLOAD_DIR / filename
    with open(path, "wb") as file:
        file.write(response.content)
    return path


def infer_attachment_suffix(url: str, content_type: str) -> str:
    path = urlparse(url).path.lower()
    for suffix in [".docx", ".doc", ".xlsx", ".xlsm", ".xls"]:
        if path.endswith(suffix):
            return suffix
    lowered_type = content_type.lower()
    if "wordprocessingml" in lowered_type:
        return ".docx"
    if "msword" in lowered_type:
        return ".doc"
    if "spreadsheetml" in lowered_type:
        return ".xlsx"
    if "ms-excel" in lowered_type:
        return ".xls"
    return ".xlsx"


def parse_attachment_materials(path: Path) -> list[dict]:
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        return parse_excel_materials(path)
    if suffix in {".doc", ".docx"}:
        return parse_word_materials(path)
    return []


def parse_word_materials(path: Path) -> list[dict]:
    if Document is None:
        print("    [WARN] 未安装 python-docx，跳过 Word 附件解析")
        return []
    try:
        document = Document(str(path))
    except Exception as exc:
        print(f"    [WARN] Word 打开失败: {path.name} {exc}")
        return []
    materials = []
    for table in document.tables:
        if len(table.rows) < 2:
            continue
        headers = [re.sub(r"[\s\u3000]+", "", cell.text.strip()) for cell in table.rows[0].cells]
        for row in table.rows[1:]:
            values = [cell.text.strip() for cell in row.cells]
            item = map_legacy_cells(headers, values)
            if item.get("材料名称") or item.get("序号"):
                materials.append(item)
    return materials


def parse_excel_materials(path: Path) -> list[dict]:
    if path.suffix.lower() == ".xls":
        try:
            import pandas as pd
        except ImportError:
            print("    [WARN] 未安装 pandas，跳过 xls 附件解析")
            return []
        materials = []
        for sheet in pd.read_excel(path, sheet_name=None, header=None).values():
            materials.extend(parse_table_values(sheet.fillna("").astype(str).values.tolist()))
        return materials

    try:
        workbook = load_workbook(path, data_only=True, read_only=True)
    except Exception as exc:
        print(f"    [WARN] Excel 打开失败: {path.name} {exc}")
        return []
    try:
        materials = []
        for sheet in workbook.worksheets:
            values = [
                [safe_text(cell) for cell in row]
                for row in sheet.iter_rows(values_only=True)
                if any(safe_text(cell) for cell in row)
            ]
            materials.extend(parse_table_values(values))
        return materials
    finally:
        workbook.close()


def parse_table_values(rows: list[list[str]]) -> list[dict]:
    materials = []
    header_index = -1
    headers: list[str] = []
    for index, row in enumerate(rows[:30]):
        row_text = "|".join(row)
        if any(key in row_text for key in ["物资", "材料", "设备", "名称", "规格", "型号", "数量", "单位", "包件"]):
            header_index = index
            headers = row
            break
    if header_index < 0:
        return materials

    for row in rows[header_index + 1:]:
        values = [safe_text(value) for value in row]
        if not looks_like_material_row(values):
            continue
        item = map_legacy_cells(headers, values)
        if item.get("材料名称") or item.get("数量") or item.get("序号"):
            materials.append(item)
    return materials


def looks_like_material_row(values: list[str]) -> bool:
    if not values or not any(values):
        return False
    row_text = "|".join(values)
    if any(key in row_text for key in ["合计", "备注", "说明", "报价人", "联系人", "联系电话"]):
        return False
    return bool(re.search(r"\d", row_text)) or len([value for value in values if value]) >= 3


def platform5_field_value(row: dict, *keys: str) -> str:
    fields = row.get("material_fields") or {}
    for key in keys:
        value = safe_text(fields.get(key, ""))
        if value:
            return value
    return ""


def attach_platform5_fields(rows: list[dict], project: dict, detail: dict) -> list[dict]:
    for row in rows:
        row["platform5_fields"] = {
            "项目序号": row.get("project_seq", ""),
            "项目名称": row.get("project_name", ""),
            "开始时间": row.get("publish_time", ""),
            "截止时间": row.get("deadline", ""),
            "联系人": row.get("contact", ""),
            "组织机构": detail.get("organization", "") or platform5_field_value(row, "组织机构", "采购组织机构", "组织单位"),
            "物资序号": row.get("material_seq", ""),
            "包件号": platform5_field_value(row, "包件号", "包件", "包号"),
            "材料名称": platform5_field_value(row, "材料名称", "物资名称", "产品名称") or row.get("material_name", ""),
            "规格型号": platform5_field_value(row, "规格型号", "型号规格", "规格", "型号") or row.get("spec", ""),
            "单位": platform5_field_value(row, "单位", "计量单位") or row.get("unit", ""),
            "数量": platform5_field_value(row, "数量", "拟定量", "需求数量") or row.get("quantity", ""),
            "时间要求": platform5_field_value(row, "时间要求", "需求时间", "需用日期", "交货时间"),
            "收货地址": platform5_field_value(row, "收货地址", "交货地点", "到货地点", "交货地址"),
            "备注": platform5_field_value(row, "备注", "备注说明") or row.get("remark", ""),
            "列表标题": project.get("title", ""),
            "列表日期": project.get("publish_time", ""),
            "详情页链接": project.get("href", ""),
        }
    return rows


def scrape(start_date: str | None = None) -> list[dict]:
    configure_date_filter(start_date)
    driver = create_driver()
    all_rows = []
    try:
        open_announcement_list(driver)
        projects = collect_projects(driver)
        print(f"\n[{PLATFORM_NAME}] 进入详情页提取，共 {len(projects)} 个候选项目")

        for index, project in enumerate(projects, 1):
            print(f"\n[{index}/{len(projects)}] {project['title'][:80]}")
            try:
                project["project_seq"] = str(index)
                driver.get(project["href"])
                detail = extract_detail_with_attachments(driver, project["title"])
                if not has_confirmed_material_detail(detail):
                    print("  [SKIP] 未提取到物资明细，跳过写入")
                    continue
                rows = build_rows(PLATFORM_NO, PLATFORM_NAME, project, detail, project_seq=index)
                rows = attach_platform5_fields(rows, project, detail)
                all_rows.extend(rows)
                print(f"  [OK] 写入 {len(rows)} 行物资明细")
            except Exception as exc:
                print(f"  [ERR] 详情提取失败: {exc}")
    finally:
        close_driver(driver)
    return all_rows


def scrape_raw(start_date: str | None = None) -> list[dict]:
    configure_date_filter(start_date)
    driver = create_driver()
    audit_rows = []
    try:
        open_announcement_list(driver)
        raw_projects = collect_raw_projects(driver)
        print(f"\n[{PLATFORM_NAME}] 原始详情审计，共 {len(raw_projects)} 个日期命中项目")
        for index, project in enumerate(raw_projects, 1):
            print(f"\n[RAW {index}/{len(raw_projects)}] {project.get('title', '')[:80]}")
            try:
                driver.get(project["href"])
                detail = extract_detail_with_attachments(driver, project.get("title", ""))
                audit_rows.append(build_raw_audit_record(
                    PLATFORM_NO, PLATFORM_NAME, project, detail
                ))
            except Exception as exc:
                audit_rows.append(build_raw_audit_record(
                    PLATFORM_NO, PLATFORM_NAME, project, {
                        "materials": [],
                        "project_name": project.get("title", ""),
                    }
                ))
                audit_rows[-1]["filter_reason"] += f"；详情提取失败: {exc}"
    finally:
        close_driver(driver)
    return audit_rows


if __name__ == "__main__":
    from excel_export import export_summary_excel

    export_summary_excel(scrape())
