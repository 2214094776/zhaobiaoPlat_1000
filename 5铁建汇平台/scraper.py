"""Unified scraper adapter for 铁建汇采工程物资设备电商平台."""
from __future__ import annotations

import re
import sys
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import unquote, urljoin, urlparse

import requests
import urllib3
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
    build_raw_audit_record,
    close_driver,
    create_driver,
    filter_material_projects,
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
    driver.get(INQUIRY_URL)
    wait_ready(driver)


def collect_projects(driver) -> list[dict]:
    raw_projects = collect_raw_projects(driver)
    return filter_material_projects(
        raw_projects,
        date_filter=CURRENT_DATE_FILTER,
        platform_name=PLATFORM_NAME,
    )


def collect_raw_projects(driver) -> list[dict]:
    projects = []
    page_no = 1
    reached_early_date = False
    while not reached_early_date:
        current_url = INQUIRY_URL if page_no == 1 else f"{INQUIRY_URL}?Paging={page_no}"
        print(f"\n[{PLATFORM_NAME}] 正在处理第 {page_no} 页")
        driver.get(current_url)
        wait_ready(driver)
        time.sleep(2)

        news_items = driver.find_elements(By.CSS_SELECTOR, ".news-list li")
        if not news_items:
            break

        page_links = []
        stop_this_page = False
        for item in news_items:
            try:
                link_elem = item.find_element(By.TAG_NAME, "a")
                href = link_elem.get_attribute("href")
                title = link_elem.text.strip()
                date_elem = item.find_element(By.CSS_SELECTOR, ".date")
                date_str = date_elem.text.strip()
                item_date = datetime.strptime(date_str, "%Y-%m-%d").date()
                if item_date >= CURRENT_DATE_FILTER:
                    page_links.append({
                        "title": title,
                        "publish_time": date_str,
                        "href": href,
                    })
                    print(f"  [OK] 收录: {title[:50]}... ({date_str})")
                else:
                    print(f"  [SKIP] 跳过: {title[:50]}... ({date_str}) - 早于目标日期")
                    stop_this_page = True
                    reached_early_date = True
                    break
            except Exception:
                continue

        projects.extend(page_links)
        print(f"第 {page_no} 页符合条件 {len(page_links)} 条，累计 {len(projects)} 条")

        if stop_this_page:
            break
        page_no += 1
        if page_no > 50:
            break
        time.sleep(1)

    return projects


def extract_detail_with_attachments(driver, fallback_title: str = "") -> dict:
    detail = extract_platform5_detail(driver, fallback_title)
    attachment_materials = parse_excel_attachment_materials(driver)
    if attachment_materials:
        detail["materials"] = attachment_materials
    elif not detail.get("materials"):
        detail["materials"] = [{
            "物资序号": "",
            "包件号": "",
            "材料名称": "",
            "规格型号": "",
            "单位": "",
            "数量": "",
            "时间要求": "",
            "收货地址": "",
            "备注": "未找到物资表格",
        }]
    return detail


def extract_platform5_detail(driver, fallback_title: str = "") -> dict:
    wait_ready(driver)
    raw_body_text = driver.find_element(By.TAG_NAME, "body").text
    body_text = safe_text(raw_body_text)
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

    deadline = extract_platform5_deadline(raw_body_text)

    contact = ""
    organization = ""
    for pattern in [
        r"采购人[：:]\s*([^\n]+?)(?:\n|$)",
        r"采\s*购\s*人[：:]\s*([^\n]+)",
        r"联系人[：:]\s*([^\n]+)",
    ]:
        match = re.search(pattern, raw_body_text)
        if match:
            contact = clean_platform5_line_field(match.group(1))
            break
    for pattern in [
        r"组织机构[：:]\s*([^\n]+?)(?:\n|$)",
        r"组织单位[：:]\s*([^\n]+)",
        r"采购组织机构[：:]\s*([^\n]+)",
    ]:
        match = re.search(pattern, raw_body_text)
        if match:
            organization = clean_platform5_line_field(match.group(1))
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


def extract_platform5_deadline(page_text: str) -> str:
    """Match text98.py deadline extraction and output format."""
    patterns = [
        r"报价单递交上传截止时间[：:]\s*(\d{4})年\s*(\d{1,2})月\s*(\d{1,2})日\s*(\d{1,2})[：:](\d{2})",
        r"报价单递交上传截止时间[：:]\s*(\d{4})年\s*(\d{1,2})月\s*(\d{1,2})\s*日\s*(\d{1,2})[：:](\d{2})",
        r"报价单递交上传截止时间[：:]\s*(\d{4})年\s*(\d{1,2})月\s*(\d{1,2})日\s*(\d{1,2})[：:](\d{2})",
        r"报价单递交上传截止时间[：:]\s*(\d{4})[-/](\d{1,2})[-/](\d{1,2})\s+(\d{1,2})[:：](\d{2})",
        r"递交上传截止时间[：:]\s*(\d{4})年\s*(\d{1,2})月\s*(\d{1,2})日\s*(\d{1,2})[：:](\d{2})",
        r"递交上传截止时间[：:]\s*(\d{4})年\s*(\d{1,2})月\s*(\d{1,2})日\s*(\d{1,2})[：:](\d{2})",
        r"截止时间[：:]\s*(\d{4})年\s*(\d{1,2})月\s*(\d{1,2})日\s*(\d{1,2})[：:](\d{2})",
        r"截止时间[：:]\s*(\d{4})年\s*(\d{1,2})月\s*(\d{1,2})日\s*(\d{1,2})[：:](\d{2})",
    ]
    for pattern in patterns:
        match = re.search(pattern, page_text)
        if match:
            year = match.group(1)
            month = match.group(2).zfill(2)
            day = match.group(3).zfill(2)
            hour = match.group(4).zfill(2)
            minute = match.group(5)
            return f"{year}年{month}月{day}日{hour}:{minute}"

    date_patterns = [
        r"报价单递交上传截止时间[：:]\s*(\d{4})年\s*(\d{1,2})月\s*(\d{1,2})日",
        r"递交上传截止时间[：:]\s*(\d{4})年\s*(\d{1,2})月\s*(\d{1,2})日",
        r"截止时间[：:]\s*(\d{4})年\s*(\d{1,2})月\s*(\d{1,2})日",
    ]
    for pattern in date_patterns:
        match = re.search(pattern, page_text)
        if match:
            year = match.group(1)
            month = match.group(2).zfill(2)
            day = match.group(3).zfill(2)
            return f"{year}年{month}月{day}日"
    return ""


def clean_platform5_line_field(value: str) -> str:
    text = re.sub(r"\s+", " ", str(value or "").strip())
    stop_words = [
        "报价单递交上传截止时间", "递交上传截止时间", "截止时间",
        "报价要求", "投标人资格要求", "询价文件", "附件", "网站介绍",
        "联系方式", "交通指引", "版权声明", "隐私保护", "使用帮助", "网站导航",
        "铁建汇采工程物资设备电商平台", "日期：", "日期:",
    ]
    for stop_word in stop_words:
        index = text.find(stop_word)
        if index > 0:
            text = text[:index].strip()
    return text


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
            if row_dict.get("材料名称") or row_dict.get("物资序号"):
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
            row_data["物资序号"] = cell_text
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
    for field in ["物资序号", "包件号", "材料名称", "规格型号", "单位", "数量", "时间要求", "收货地址", "备注"]:
        row_data.setdefault(field, "")
    return row_data


def parse_excel_attachment_materials(driver) -> list[dict]:
    attachment_urls = find_attachment_urls(driver)
    if not attachment_urls:
        print("    [附件] 未发现可解析附件")
        return []

    DOWNLOAD_DIR.mkdir(exist_ok=True)
    cookies = {cookie["name"]: cookie["value"] for cookie in driver.get_cookies()}
    materials = []
    for index, url in enumerate(attachment_urls, 1):
        path = download_attachment(url, cookies, index)
        if not path:
            continue
        try:
            rows = parse_attachment_materials(path)
            materials.extend(rows)
            print(f"    [附件] {path.name} 提取物资表 {len(rows)} 行")
        finally:
            try:
                path.unlink(missing_ok=True)
            except Exception:
                pass
    return materials


def find_attachment_urls(driver) -> list[str]:
    urls = []
    seen = set()
    selector = "a[href*='.doc'], a[href*='.xlsx'], a[href*='.xls'], a[href*='ReadAttachFile'], a[href*='AttachID']"
    for anchor in driver.find_elements(By.CSS_SELECTOR, selector):
        try:
            href = anchor.get_attribute("href") or ""
            if not href:
                continue
            if not ("doc" in href or "xlsx" in href or "xls" in href or "ReadAttachFile" in href or "AttachID" in href):
                continue
            candidate = urljoin(driver.current_url, href)
            if candidate in seen:
                continue
            seen.add(candidate)
            urls.append(candidate)
        except Exception:
            continue
    print(f"    [附件] 发现 {len(urls)} 个候选附件")
    return urls


def download_attachment(url: str, cookies: dict[str, str], index: int) -> Path | None:
    try:
        response = requests.get(
            url,
            cookies=cookies,
            headers={
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
                "Referer": HOME_URL,
            },
            timeout=30,
            verify=False,
        )
        response.raise_for_status()
    except Exception as exc:
        print(f"    [WARN] 附件下载失败: {url} {exc}")
        return None

    if is_html_response(response):
        print(f"    [WARN] 附件返回HTML页面，跳过: {url}")
        return None

    filename_hint = filename_from_headers(response.headers.get("content-disposition", ""))
    suffix = infer_attachment_suffix(url, response.headers.get("content-type", ""), response.content, filename_hint)
    filename = f"attachment_{int(time.time())}_{index}{suffix}"
    path = DOWNLOAD_DIR / filename
    with open(path, "wb") as file:
        file.write(response.content)
    return path


def filename_from_headers(content_disposition: str) -> str:
    if not content_disposition:
        return ""
    match = re.search(r"filename\*=UTF-8''([^;]+)", content_disposition, re.I)
    if match:
        return unquote(match.group(1))
    match = re.search(r'filename="?([^";]+)"?', content_disposition, re.I)
    if match:
        return unquote(match.group(1))
    return ""


def is_html_response(response) -> bool:
    content_type = response.headers.get("content-type", "").lower()
    sample = response.content[:300].lstrip().lower()
    return "text/html" in content_type or sample.startswith((b"<!doctype html", b"<html"))


def infer_attachment_suffix(url: str, content_type: str, content: bytes = b"", filename_hint: str = "") -> str:
    path = (urlparse(url).path + " " + filename_hint).lower()
    for suffix in [".docx", ".doc", ".xlsx", ".xlsm", ".xls"]:
        if suffix in path:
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
    if content.startswith(b"PK\x03\x04"):
        return ".xlsx"
    if content.startswith(b"\xd0\xcf\x11\xe0"):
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
            if item.get("材料名称") or item.get("物资序号"):
                materials.append(item)
    return materials


def parse_excel_materials(path: Path) -> list[dict]:
    return parse_text98_excel_table(path)


def parse_text98_excel_table(path: Path) -> list[dict]:
    """Match text98.py Excel parsing logic for platform 5 attachments."""
    try:
        import pandas as pd
    except ImportError:
        print("    [WARN] 未安装 pandas，跳过Excel附件解析")
        return []

    materials = []
    try:
        df_raw = pd.read_excel(path, header=None, engine="openpyxl")
        print(f"    Excel总行数: {len(df_raw)}")

        header_row = None
        for i in range(min(100, len(df_raw))):
            row_values = [str(v) for v in df_raw.iloc[i].values if pd.notna(v)]
            row_text = " ".join(row_values)
            if ("序号" in row_text or "编号" in row_text) and ("产品名称" in row_text or "名称" in row_text):
                header_row = i
                print(f"    找到表头在第 {i + 1} 行")
                break

        if header_row is None:
            for i in range(min(100, len(df_raw))):
                row_values = [str(v) for v in df_raw.iloc[i].values if pd.notna(v)]
                if "序号" in " ".join(row_values) or "编号" in " ".join(row_values):
                    header_row = i
                    print(f"    找到表头(序号/编号)在第 {i + 1} 行")
                    break

        if header_row is None:
            for i in range(min(100, len(df_raw))):
                row_values = [str(v) for v in df_raw.iloc[i].values if pd.notna(v)]
                if "产品名称" in " ".join(row_values):
                    header_row = i
                    print(f"    找到表头(产品名称)在第 {i + 1} 行")
                    break

        if header_row is None:
            for i in range(min(100, len(df_raw))):
                row_values = [str(v) for v in df_raw.iloc[i].values if pd.notna(v)]
                row_text = " ".join(row_values)
                if "物资名称" in row_text or "材料名称" in row_text:
                    header_row = i
                    print(f"    找到表头(物资/材料名称)在第 {i + 1} 行")
                    break

        if header_row is None:
            for i in range(min(100, len(df_raw))):
                row_values = [str(v) for v in df_raw.iloc[i].values if pd.notna(v)]
                row_text = " ".join(row_values)
                if "规格" in row_text and "单位" in row_text:
                    header_row = i
                    print(f"    找到表头(规格/单位)在第 {i + 1} 行")
                    break

        if header_row is not None:
            df = pd.read_excel(path, header=header_row, engine="openpyxl")
            columns = [str(col).strip().replace("\n", "").strip() for col in df.columns]
            print(f"    表头列名: {columns}")
        else:
            print("    ⚠ 未找到表头行，尝试跳过前5行")
            df = None
            columns = []
            for skip_rows in range(1, 10):
                try:
                    candidate_df = pd.read_excel(path, header=0, skiprows=skip_rows, engine="openpyxl")
                    candidate_columns = [str(col).strip() for col in candidate_df.columns]
                    if any("序号" in col or "编号" in col or "产品名称" in col or "名称" in col for col in candidate_columns):
                        df = candidate_df
                        columns = candidate_columns
                        print(f"    跳过{skip_rows}行后找到表头: {columns}")
                        break
                except Exception:
                    continue
            if df is None:
                print("    使用默认方式读取")
                df = pd.read_excel(path, header=0, engine="openpyxl")
                columns = [str(col).strip().replace("\n", "").strip() for col in df.columns]
                print(f"    使用第一行作为表头: {columns}")

        col_mapping = {
            "序号": None,
            "产品名称": None,
            "规格型号": None,
            "单位": None,
            "数量": None,
        }
        for idx, col in enumerate(columns):
            col_lower = col.lower().replace("\n", "")
            if ("序号" in col_lower or "编号" in col_lower) and col_mapping["序号"] is None:
                col_mapping["序号"] = idx
                print(f"    找到序号/编号列: {col} (索引{idx})")
            elif (
                "产品名称" in col_lower
                or "物资名称" in col_lower
                or "材料名称" in col_lower
                or ("名称" in col_lower and "产品" not in col_lower and "规格" not in col_lower and "项目" not in col_lower)
            ):
                if col_mapping["产品名称"] is None:
                    col_mapping["产品名称"] = idx
                    print(f"    找到产品名称列: {col} (索引{idx})")
            elif "规格" in col_lower or "型号" in col_lower:
                if col_mapping["规格型号"] is None:
                    col_mapping["规格型号"] = idx
                    print(f"    找到规格型号列: {col} (索引{idx})")
            elif "单位" in col_lower:
                if col_mapping["单位"] is None:
                    col_mapping["单位"] = idx
                    print(f"    找到单位列: {col} (索引{idx})")
            elif "数量" in col_lower:
                if col_mapping["数量"] is None:
                    col_mapping["数量"] = idx
                    print(f"    找到数量列: {col} (索引{idx})")

        print(f"    列映射: {col_mapping}")

        data_row_count = 0
        for _, row in df.iterrows():
            row_data = {
                "物资序号": "",
                "材料名称": "",
                "规格型号": "",
                "单位": "",
                "数量": "",
            }
            if col_mapping["序号"] is not None:
                try:
                    value = row.iloc[col_mapping["序号"]]
                    if pd.notna(value) and str(value).strip() and str(value) != "nan":
                        row_data["物资序号"] = str(value).strip()
                except Exception:
                    pass
            if col_mapping["产品名称"] is not None:
                try:
                    value = row.iloc[col_mapping["产品名称"]]
                    if pd.notna(value) and str(value).strip() and str(value) != "nan":
                        row_data["材料名称"] = str(value).strip()
                except Exception:
                    pass
            if col_mapping["规格型号"] is not None:
                try:
                    value = row.iloc[col_mapping["规格型号"]]
                    if pd.notna(value) and str(value).strip() and str(value) != "nan":
                        row_data["规格型号"] = str(value).strip()
                except Exception:
                    pass
            if col_mapping["单位"] is not None:
                try:
                    value = row.iloc[col_mapping["单位"]]
                    if pd.notna(value) and str(value).strip() and str(value) != "nan":
                        row_data["单位"] = str(value).strip()
                except Exception:
                    pass
            if col_mapping["数量"] is not None:
                try:
                    value = row.iloc[col_mapping["数量"]]
                    if pd.notna(value) and str(value).strip() and str(value) != "nan":
                        numbers = re.findall(r"[\d.]+", str(value))
                        row_data["数量"] = numbers[0] if numbers else str(value).strip()
                except Exception:
                    pass

            if row_data["材料名称"]:
                skip_keywords = ["产品名称", "物资名称", "材料名称", "名称", "规格型号", "单位", "数量"]
                is_header_row = False
                for keyword in skip_keywords:
                    if row_data["材料名称"] == keyword:
                        is_header_row = True
                        break
                if not is_header_row:
                    materials.append(row_data)
                    data_row_count += 1

        print(f"    共处理 {data_row_count} 行数据")
        print(f"    ✓ 解析出 {len(materials)} 条物资数据")
        for i, material in enumerate(materials[:5]):
            print(
                f"      示例{i + 1}: 序号={material.get('物资序号', '')}, "
                f"名称={material.get('材料名称', '')[:40]}, 数量={material.get('数量', '')}"
            )
        return materials
    except Exception as exc:
        print(f"    解析Excel文件时出错: {exc}")
        return []


def build_platform5_rows(project: dict, detail: dict, project_seq: int | str) -> list[dict]:
    """Build rows with text98.py semantics instead of shared material filtering."""
    rows = []
    materials = detail.get("materials") or []
    for material in materials:
        material_fields = normalize_platform5_material_fields(material)
        row = {
            "project_seq": project_seq,
            "material_seq": material_fields.get("物资序号", ""),
            "platform_no": PLATFORM_NO,
            "platform_name": PLATFORM_NAME,
            "project_name": detail.get("project_name") or project.get("title", ""),
            "publish_time": detail.get("publish_time", "") or project.get("publish_time", ""),
            "deadline": detail.get("deadline", ""),
            "contact_person": "",
            "contact": detail.get("contact", ""),
            "material_name": material_fields.get("材料名称", ""),
            "spec": material_fields.get("规格型号", ""),
            "quantity": material_fields.get("数量", ""),
            "unit": material_fields.get("单位", ""),
            "remark": material_fields.get("备注", ""),
            "detail_url": project.get("href", ""),
            "material_fields": material_fields,
        }
        row["platform5_fields"] = text98_platform5_fields(row, project, detail, material_fields)
        rows.append(row)
    return rows


def normalize_platform5_material_fields(material: dict) -> dict:
    fields = {
        "物资序号": "",
        "包件号": "",
        "材料名称": "",
        "规格型号": "",
        "单位": "",
        "数量": "",
        "时间要求": "",
        "收货地址": "",
        "备注": "",
    }
    if not isinstance(material, dict):
        return fields
    for key in fields:
        value = safe_text(material.get(key, ""))
        if value:
            fields[key] = value
    return fields


def text98_platform5_fields(row: dict, project: dict, detail: dict, material_fields: dict) -> dict:
    remark = material_fields.get("备注", "")
    if "说明" in remark or "附件" in remark:
        remark = ""
    return {
        "项目序号": row.get("project_seq", ""),
        "项目名称": row.get("project_name", ""),
        "开始时间": row.get("publish_time", ""),
        "截止时间": row.get("deadline", ""),
        "联系人": row.get("contact", ""),
        "组织机构": detail.get("organization", ""),
        "物资序号": material_fields.get("物资序号", ""),
        "包件号": material_fields.get("包件号", ""),
        "材料名称": material_fields.get("材料名称", ""),
        "规格型号": material_fields.get("规格型号", ""),
        "单位": material_fields.get("单位", ""),
        "数量": material_fields.get("数量", ""),
        "时间要求": material_fields.get("时间要求", ""),
        "收货地址": material_fields.get("收货地址", ""),
        "备注": remark,
        "列表标题": project.get("title", ""),
        "列表日期": project.get("publish_time", ""),
        "详情页链接": project.get("href", ""),
    }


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
                rows = build_platform5_rows(project, detail, index)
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
