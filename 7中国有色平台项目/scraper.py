"""Scraper for 中国有色集团采购招标电子商务平台."""

import os
import re
import sys
import tempfile
import time
from urllib.parse import parse_qs, unquote, urljoin, urlparse
from pathlib import Path

import requests
import urllib3
from selenium.webdriver.common.by import By

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from scraper_common import (  # noqa: E402
    DATE_FILTER,
    build_raw_audit_record,
    build_rows,
    close_driver,
    collect_links_with_dates,
    collect_projects_from_body,
    create_driver,
    date_in_range,
    dedupe_materials,
    has_confirmed_material_detail,
    is_material_candidate_title,
    is_non_material_detail_name,
    normalize_date,
    parse_date_filter,
    wait_ready,
)

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


PLATFORM_NO = 7
PLATFORM_NAME = "中国有色平台项目"
HOME_URL = "https://ecp.cnmc.com.cn/"
LIST_URL = (
    "https://ecp.cnmc.com.cn/zgyscms/category/bulletinList.html"
    "?categoryId=2&page=1"
)
PDF_DIR = Path(__file__).resolve().parent / "pdfs"
CURRENT_DATE_FILTER = DATE_FILTER
DATE_FILTER_TEXT = DATE_FILTER.isoformat()


def configure_date_filter(start_date=None):
    global CURRENT_DATE_FILTER, DATE_FILTER_TEXT
    CURRENT_DATE_FILTER = parse_date_filter(start_date)
    DATE_FILTER_TEXT = CURRENT_DATE_FILTER.isoformat()
    print(f"[{PLATFORM_NAME}] 筛选开始日期: {DATE_FILTER_TEXT}")
    return CURRENT_DATE_FILTER


def safe_text(value) -> str:
    if value is None:
        return ""
    text = re.sub(r"\s+", " ", str(value)).strip()
    return re.sub(r"(?<=[\u4e00-\u9fff])\s+(?=[\u4e00-\u9fff])", "", text)


def clean_header(value) -> str:
    return safe_text(value).replace(" ", "")


def extract_deadline(text: str) -> str:
    patterns = [
        r"(?:截止时间|报价截止时间|报名截止时间|响应文件递交截止时间|投标截止时间|开标时间)"
        r"[：:\s]*(20\d{2}[-/.年]\d{1,2}[-/.月]\d{1,2}日?\s*\d{0,2}:?\d{0,2}:?\d{0,2})",
        r"(20\d{2}[-/.年]\d{1,2}[-/.月]\d{1,2}日?\s*\d{1,2}:\d{1,2}(?::\d{1,2})?)",
    ]
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            return safe_text(match.group(1))
    return ""


CONTACT_NAME_LABELS = "联系人|采购联系人|招标联系人|联系人姓名"
CONTACT_VALUE_LABELS = (
    "联系方式|联系电话|联系电话及邮箱|电话|手机|邮箱|电子邮箱|联系邮箱"
)
CONTACT_PHONE_LABELS = "联系方式|联系电话|联系电话及邮箱|手机"


def extract_contact_person(text: str) -> str:
    pattern = (
        rf"(?:{CONTACT_NAME_LABELS})[：:\s]*"
        rf"([\u4e00-\u9fa5A-Za-z·]{{2,20}}?)"
        rf"(?=(?:{CONTACT_VALUE_LABELS})[：:\s]*|$|[，,；;。])"
    )
    match = re.search(pattern, text)
    if not match:
        return ""
    name = re.sub(rf"(?:{CONTACT_VALUE_LABELS}).*$", "", match.group(1))
    return safe_text(name)


def extract_contact(text: str) -> str:
    contact_parts = []
    phone_pattern = r"((?:1[3-9]\d{9})|(?:0\d{2,3}-?\d{7,8})|(?:\d{3,4}-\d{7,8}))"
    contact_person = extract_contact_person(text)
    person_index = text.find(contact_person) if contact_person else -1
    person_context = text[person_index:person_index + 200] if person_index >= 0 else ""
    phone_match = re.search(
        rf"(?:{CONTACT_PHONE_LABELS})[：:\s]*{phone_pattern}",
        person_context or text,
    ) or re.search(phone_pattern, person_context) or re.search(phone_pattern, text)
    if phone_match:
        contact_parts.append(phone_match.group(1))
    email_match = re.search(r"[\w.\-+]+@[\w.\-]+\.\w+", text)
    if email_match:
        contact_parts.append(email_match.group(0))
    return " ".join(dict.fromkeys(contact_parts))


def extract_project_name(driver, fallback: str = "") -> str:
    selectors = ["h1", ".title", ".article-title", ".detail-title"]
    for selector in selectors:
        try:
            text = safe_text(driver.find_element(By.CSS_SELECTOR, selector).text)
            if len(text) > 5:
                return text
        except Exception:
            continue
    body_text = safe_text(driver.find_element(By.TAG_NAME, "body").text)
    for pattern in [
        r"项目名称[：:\s]*(.+?)(?:\s{2,}|$)",
        r"采购项目名称[：:\s]*(.+?)(?:\s{2,}|$)",
        r"招标项目名称[：:\s]*(.+?)(?:\s{2,}|$)",
    ]:
        match = re.search(pattern, body_text)
        if match:
            return safe_text(match.group(1))
    return fallback


def extract_detail(driver, fallback_title: str = "") -> dict:
    """Extract detail fields and validate material rows from page/PDF tables."""
    wait_ready(driver)
    body_text = safe_text(driver.find_element(By.TAG_NAME, "body").text)
    html_materials = parse_cnmc_html_material_tables(driver)
    pdf_detail = parse_cnmc_pdf_detail(driver, fallback_title, body_text)
    pdf_materials = pdf_detail.get("materials", [])
    materials = dedupe_materials(html_materials + pdf_materials)
    if materials:
        print_material_preview("页面HTML表格/PDF", materials)

    return {
        "project_name": extract_project_name(driver, fallback_title),
        "deadline": extract_deadline(body_text),
        "contact_person": pdf_detail.get("contact_person", ""),
        "contact": pdf_detail.get("contact", ""),
        "materials": materials,
        "body_text": body_text,
    }

def parse_cnmc_html_material_tables(driver) -> list[dict]:
    """Parse detail-page material tables with CNMC-local dynamic headers."""
    materials = []
    for table in driver.find_elements(By.TAG_NAME, "table"):
        try:
            raw_rows = []
            for tr in table.find_elements(By.TAG_NAME, "tr"):
                cells = tr.find_elements(By.XPATH, "./th|./td")
                values = [safe_text(cell.text) for cell in cells]
                if any(values):
                    raw_rows.append(values)
            materials.extend(parse_cnmc_dynamic_table(raw_rows, "", 0, 0))
        except Exception:
            continue
    return materials


def parse_cnmc_pdf_materials(driver, project_title: str = "", detail_text: str = "") -> list[dict]:
    return parse_cnmc_pdf_detail(driver, project_title, detail_text).get("materials", [])


def parse_cnmc_pdf_detail(driver, project_title: str = "", detail_text: str = "") -> dict:
    pdf_urls = find_cnmc_pdf_urls(driver)
    if not pdf_urls:
        return {"materials": [], "contact_person": "", "contact": ""}

    PDF_DIR.mkdir(exist_ok=True)
    cookies = {cookie["name"]: cookie["value"] for cookie in driver.get_cookies()}
    best_rows: list[dict] = []
    best_label = ""
    contact_person = ""
    contact = ""
    for index, url in enumerate(pdf_urls, 1):
        attachment_path = download_attachment(url, cookies, index)
        if not attachment_path:
            continue
        try:
            if attachment_path.suffix.lower() == ".pdf":
                pdf_text = extract_pdf_text(attachment_path)
                contact_person = contact_person or extract_contact_person(pdf_text)
                contact = contact or extract_contact(pdf_text)
                rows = extract_pdf_material_rows(attachment_path)
                matched = pdf_matches_current_project(attachment_path, project_title, detail_text)
                if not matched and not rows:
                    print(f"    [PDF] {attachment_path.name} 与当前项目不匹配，且未提取到表格，跳过")
                    continue
                if not matched and rows:
                    print(f"    [PDF] {attachment_path.name} 标题未匹配，但已提取到明细表，按当前附件保留")
                print(f"    [PDF] {attachment_path.name} 提取表格行 {len(rows)}")
            else:
                rows = extract_excel_material_rows(attachment_path)
                print(f"    [ATTACH] {attachment_path.name} 提取表格行 {len(rows)}")
            if len(rows) > len(best_rows):
                best_rows = rows
                best_label = attachment_path.name
        finally:
            try:
                attachment_path.unlink()
            except OSError:
                pass

    if best_rows:
        print_material_preview(best_label, best_rows)
    return {
        "materials": best_rows,
        "contact_person": contact_person,
        "contact": contact,
    }


def extract_pdf_text(pdf_path: Path, max_pages: int | None = None) -> str:
    try:
        import pdfplumber
    except ImportError:
        return ""

    try:
        with pdfplumber.open(pdf_path) as pdf:
            pages = pdf.pages[:max_pages] if max_pages else pdf.pages
            return safe_text("\n".join((page.extract_text() or "") for page in pages))
    except Exception:
        return ""


def pdf_matches_current_project(pdf_path: Path, project_title: str, detail_text: str) -> bool:
    """Skip unrelated PDFs collected from page chrome or recommendation links."""
    pdf_text = extract_pdf_text(pdf_path, max_pages=2)
    if not pdf_text:
        return False

    normalized_pdf_text = normalize_match_text(pdf_text)
    normalized_detail_text = normalize_match_text(detail_text)
    normalized_title = normalize_match_text(project_title)

    detail_keys = set(re.findall(r"[A-Z]{2,}[A-Z0-9-]{4,}", detail_text or ""))
    detail_keys.update(re.findall(r"\b\d{7,}\b", detail_text or ""))
    pdf_keys = set(re.findall(r"[A-Z]{2,}[A-Z0-9-]{4,}", pdf_text or ""))
    pdf_keys.update(re.findall(r"\b\d{7,}\b", pdf_text or ""))
    if detail_keys and detail_keys.intersection(pdf_keys):
        return True

    title_keys = extract_cnmc_title_keys(project_title)
    if detail_keys and any(key in pdf_text for key in detail_keys):
        return True
    if title_keys and any(normalize_match_text(key) in normalized_pdf_text for key in title_keys):
        return True
    if normalized_title and normalized_title in normalized_pdf_text:
        return True
    title_hit_count = sum(1 for key in title_keys if normalize_match_text(key) in normalized_pdf_text)
    if len(title_keys) >= 2 and title_hit_count >= 2:
        return True
    if looks_like_current_cnmc_inquiry_pdf(pdf_text) and title_hit_count >= 1:
        return True
    if looks_like_current_cnmc_inquiry_pdf(pdf_text) and not detail_keys and not title_keys:
        return True
    return False


def normalize_match_text(value: str) -> str:
    return re.sub(r"\s+", "", safe_text(value))


def extract_cnmc_title_keys(project_title: str) -> list[str]:
    stop_words = {
        "采购", "项目", "公告", "询比", "询价", "招标", "有限公司",
        "中国", "有色", "集团", "公司",
    }
    keys = []
    for key in re.split(r"[-\s（）()、，,；;：:《》\\/]+", project_title or ""):
        key = safe_text(key)
        if len(key) < 2 or key in stop_words:
            continue
        if key.endswith("有限公司") and len(key) > 4:
            key = key[:-4]
        if key and key not in stop_words:
            keys.append(key)
    return list(dict.fromkeys(keys))


def looks_like_current_cnmc_inquiry_pdf(pdf_text: str) -> bool:
    text = normalize_match_text(pdf_text)
    has_inquiry_meta = any(key in text for key in [
        "询比编号", "询比名称", "报价截止时间", "采购人", "联系人", "联系方式",
    ])
    has_material_table = (
        any(key in text for key in ["采购数量", "计量单位", "品名", "规格", "型号"])
        and any(key in text for key in ["备注", "材质", "制造商", "技术指标"])
    )
    return has_inquiry_meta and has_material_table


def find_cnmc_pdf_urls(driver) -> list[str]:
    urls = []
    seen = set()

    def add_url(value: str) -> None:
        if not value:
            return
        absolute = urljoin(driver.current_url, value)
        parsed = urlparse(absolute)
        query = parse_qs(parsed.query)
        if "file" in query and query["file"]:
            absolute = unquote(query["file"][0])
        if absolute in seen:
            return
        lower = absolute.lower()
        attachment_exts = [".pdf", ".xls", ".xlsx", ".et", ".wps"]
        if any(ext in lower for ext in attachment_exts) or any(key in lower for key in ["openfilebyid", "downloadfile", "download"]):
            seen.add(absolute)
            urls.append(absolute)

    for frame in driver.find_elements(By.TAG_NAME, "iframe"):
        try:
            add_url(frame.get_attribute("src") or "")
        except Exception:
            continue

    for selector, attr in [("a", "href"), ("embed", "src"), ("object", "data")]:
        for element in driver.find_elements(By.CSS_SELECTOR, selector):
            try:
                text = safe_text(element.text or element.get_attribute("title"))
                href = element.get_attribute(attr) or ""
                if "手册" in text or "使用" in text or "toolsDownload.html" in href:
                    continue
                add_url(href)
            except Exception:
                continue
    return urls


def download_attachment(url: str, cookies: dict[str, str], index: int) -> Path | None:
    try:
        response = requests.get(url, cookies=cookies, timeout=40, verify=False)
        response.raise_for_status()
    except Exception as exc:
        print(f"    [WARN] 附件下载失败: {url} {exc}")
        return None
    if len(response.content) < 200:
        print(f"    [WARN] 附件内容过小，跳过: {url}")
        return None

    suffix = attachment_suffix(url, response)
    if suffix not in {".pdf", ".xlsx", ".xls"}:
        print(f"    [WARN] 暂不支持的附件类型，跳过: {url}")
        return None

    fd, tmp_path = tempfile.mkstemp(prefix=f"cnmc_{index}_", suffix=suffix, dir=PDF_DIR)
    os.close(fd)
    path = Path(tmp_path)
    with open(path, "wb") as file:
        file.write(response.content)
    return path


def attachment_suffix(url: str, response: requests.Response) -> str:
    content = response.content.lstrip()
    if content.startswith(b"%PDF"):
        return ".pdf"
    if content.startswith(b"PK\x03\x04"):
        return ".xlsx"
    if content.startswith(b"\xd0\xcf\x11\xe0"):
        return ".xls"

    header = response.headers.get("Content-Disposition", "")
    match = re.search(r"filename\*?=(?:UTF-8''|\"?)([^\";]+)", header, flags=re.I)
    filename = unquote(match.group(1)) if match else urlparse(url).path
    lower = filename.lower()
    for suffix in [".xlsx", ".xls", ".pdf"]:
        if suffix in lower:
            return suffix
    return ""


def download_pdf(url: str, cookies: dict[str, str], index: int) -> Path | None:
    path = download_attachment(url, cookies, index)
    if path and path.suffix.lower() == ".pdf":
        return path
    if path:
        try:
            path.unlink()
        except OSError:
            pass
    return None


def extract_excel_material_rows(excel_path: Path) -> list[dict]:
    if excel_path.suffix.lower() == ".xlsx":
        return extract_xlsx_material_rows(excel_path)
    if excel_path.suffix.lower() == ".xls":
        return extract_xls_material_rows(excel_path)
    return []


def extract_xlsx_material_rows(excel_path: Path) -> list[dict]:
    try:
        from openpyxl import load_workbook
    except ImportError:
        print("    [WARN] 未安装 openpyxl，跳过 Excel 解析")
        return []

    rows: list[dict] = []
    try:
        wb = load_workbook(excel_path, read_only=True, data_only=True)
        try:
            for ws in wb.worksheets:
                table_rows = [
                    [safe_text(cell) for cell in row]
                    for row in ws.iter_rows(values_only=True)
                    if any(safe_text(cell) for cell in row)
                ]
                rows.extend(parse_cnmc_dynamic_table(table_rows, "", 0, 0))
        finally:
            wb.close()
    except Exception as exc:
        print(f"    [WARN] Excel 解析失败: {excel_path.name} {exc}")
    return rows


def extract_xls_material_rows(excel_path: Path) -> list[dict]:
    try:
        import pandas as pd
    except ImportError:
        print("    [WARN] 未安装 pandas/xlrd，跳过 xls 解析")
        return []

    rows: list[dict] = []
    try:
        sheets = pd.read_excel(excel_path, sheet_name=None, header=None, dtype=str)
        for dataframe in sheets.values():
            table_rows = [
                [safe_text(value) for value in row]
                for row in dataframe.fillna("").values.tolist()
                if any(safe_text(value) for value in row)
            ]
            rows.extend(parse_cnmc_dynamic_table(table_rows, "", 0, 0))
    except Exception as exc:
        print(f"    [WARN] xls 解析失败: {excel_path.name} {exc}")
    return rows


def extract_pdf_material_rows(pdf_path: Path) -> list[dict]:
    try:
        import pdfplumber
    except ImportError:
        print("    [WARN] 未安装 pdfplumber，跳过 PDF 解析")
        return []

    materials = []
    try:
        with pdfplumber.open(pdf_path) as pdf:
            active_headers: list[str] | None = None
            for page_no, page in enumerate(pdf.pages, 1):
                page_text = page.extract_text() or ""
                tables = page.extract_tables() or []
                for table_index, table in enumerate(tables, 1):
                    normalized = normalize_table(table)
                    if is_non_material_cnmc_table(normalized):
                        print(f"    [PDF] 第{page_no}页表格{table_index} 为资格/审查表，跳过")
                        active_headers = None
                        continue
                    header_index = find_material_header_index(normalized)
                    if header_index >= 0:
                        active_headers = [
                            clean_header(cell) for cell in normalized[header_index]
                        ]
                        materials.extend(
                            parse_cnmc_dynamic_table(
                                normalized, page_text, page_no, table_index
                            )
                        )
                    elif active_headers and looks_like_continuation_table(
                        normalized, active_headers
                    ):
                        print(f"    [PDF] 第{page_no}页表格{table_index} 按上一表头续表解析")
                        materials.extend(
                            parse_cnmc_dynamic_table(
                                normalized,
                                page_text,
                                page_no,
                                table_index,
                                fallback_headers=active_headers,
                            )
                        )
    except Exception as exc:
        print(f"    [WARN] PDF 解析失败: {pdf_path.name} {exc}")
    return materials


def parse_pdf_table(table: list[list], page_text: str, page_no: int, table_index: int) -> list[dict]:
    if not table:
        return []
    normalized = normalize_table(table)
    return parse_cnmc_dynamic_table(normalized, page_text, page_no, table_index)


def normalize_table(table: list[list]) -> list[list[str]]:
    return [[safe_text(cell) for cell in row] for row in table if row]


def parse_cnmc_dynamic_table(
    normalized: list[list[str]],
    page_text: str,
    page_no: int,
    table_index: int,
    fallback_headers: list[str] | None = None,
) -> list[dict]:
    if len(normalized) < 1:
        return []
    if is_non_material_cnmc_table(normalized):
        return []
    header_index = find_material_header_index(normalized)
    if header_index >= 0:
        headers = [clean_header(cell) for cell in normalized[header_index]]
        data_rows = normalized[header_index + 1:]
    elif fallback_headers:
        headers = fallback_headers
        data_rows = normalized
    else:
        return []

    rows = []
    for row in data_rows:
        values = [safe_text(cell) for cell in row]
        if not looks_like_cnmc_material_row(values):
            continue
        item = map_cnmc_material_columns(headers, values)
        if not (item.get("material_name") or item.get("quantity")):
            continue
        if is_non_material_detail_name(item.get("material_name", "")):
            print(f"    [SKIP] 明细行命中排除词: {item.get('material_name', '')[:40]}")
            continue
        if page_no:
            item["material_fields"]["来源页码"] = str(page_no)
        if table_index:
            item["material_fields"]["来源表格"] = str(table_index)
        if "供货范围" in page_text or "招标范围" in page_text:
            item["material_fields"]["页面验证"] = "供货范围/招标范围"
        rows.append(item)
    rows.extend(supplement_company_quantity_rows(rows, page_text, page_no, table_index))
    return rows


def map_cnmc_material_columns(headers: list[str], values: list[str]) -> dict:
    """Normalize variable CNMC table headers into stable material fields."""
    item = {
        "material_name": "",
        "spec": "",
        "quantity": "",
        "unit": "",
        "remark": "",
        "material_fields": {},
    }
    for index, header in enumerate(headers):
        value = values[index] if index < len(values) else ""
        h = clean_header(header).replace("*", "").replace("★", "")
        if not value:
            continue
        if h:
            item["material_fields"][h] = value
        bucket = classify_cnmc_header(h)
        if bucket == "material_name" and not item["material_name"]:
            item["material_name"] = value
        elif bucket == "spec":
            append_material_value(item, "spec", h, value)
        elif bucket == "quantity" and not item["quantity"]:
            item["quantity"] = value
        elif bucket == "unit" and not item["unit"]:
            item["unit"] = value
        elif bucket == "remark":
            append_material_value(item, "remark", h, value)

    if not item["material_name"]:
        candidates = [value for value in values if value and not re.fullmatch(r"\d{1,4}", value)]
        item["material_name"] = candidates[0] if candidates else ""
    return item


def classify_cnmc_header(header: str) -> str:
    h = clean_header(header).replace("*", "").replace("★", "")
    if h in {"序号", "序", "编号", "行号"}:
        return "seq"
    if any(key in h for key in [
        "物资名称", "货物名称", "设备名称", "材料名称", "产品名称",
        "物品名称", "品名", "名称", "标的物",
    ]):
        return "material_name"
    if any(key in h for key in [
        "规格", "型号", "材质", "技术", "参数", "指标", "质量",
        "标准", "主要技术要求", "品牌", "厂家",
    ]):
        return "spec"
    if any(key in h for key in ["数量", "采购数量", "需求数量", "拟定量", "预估数量"]):
        return "quantity"
    if h in {"单位", "计量单位"}:
        return "unit"
    if h in {"备注", "备注说明"}:
        return "remark"
    return "extra"


def append_material_value(item: dict, field: str, header: str, value: str) -> None:
    text = str(value).strip()
    if not text or text in item[field]:
        return
    item[field] = f"{item[field]}；{header}: {text}" if item[field] else text


def supplement_company_quantity_rows(
    rows: list[dict], page_text: str, page_no: int, table_index: int
) -> list[dict]:
    """Add rows when the PDF text splits quantities by company outside the table."""
    if not rows:
        return []
    matches = re.findall(
        r"([\u4e00-\u9fa5A-Za-z0-9（）()]{1,24}?公司)\s*(\d+(?:\.\d+)?)\s*([吨台套个件米])",
        page_text,
    )
    if len(matches) <= len(rows):
        return []

    existing_notes = "".join(item.get("material_fields", {}).get("备注", "") for item in rows)
    supplements = []
    template = rows[0]
    for company, quantity, unit in matches:
        if company in existing_notes:
            continue
        item = {
            "material_name": template.get("material_name", ""),
            "spec": template.get("spec", ""),
            "quantity": quantity,
            "unit": template.get("unit") or unit,
            "remark": "",
            "material_fields": dict(template.get("material_fields", {})),
        }
        item["material_fields"]["数量"] = quantity
        item["material_fields"]["单位"] = item["unit"]
        item["material_fields"]["备注"] = company
        item["material_fields"]["来源页码"] = str(page_no)
        item["material_fields"]["来源表格"] = str(table_index)
        item["material_fields"]["页面验证"] = "正文采购数量补充"
        supplements.append(item)
    return supplements


def find_material_header_index(rows: list[list[str]]) -> int:
    for index, row in enumerate(rows[:8]):
        header_text = "".join(clean_header(cell).replace("*", "").replace("★", "") for cell in row)
        if not header_text:
            continue
        has_name = any(key in header_text for key in [
            "产品名称", "设备名称", "物资名称", "材料名称", "标的物名称",
            "货物名称", "物品名称", "品名", "名称",
        ])
        has_spec_or_qty = any(key in header_text for key in ["规格型号", "规格", "型号", "数量", "单位"])
        if has_name and has_spec_or_qty:
            return index
    return -1


def looks_like_continuation_table(rows: list[list[str]], headers: list[str]) -> bool:
    if not rows or not headers:
        return False
    if is_non_material_cnmc_table(rows):
        return False
    if find_material_header_index(rows) >= 0:
        return False
    non_empty_rows = [row for row in rows if any(safe_text(cell) for cell in row)]
    if not non_empty_rows:
        return False
    max_cols = max(len(row) for row in non_empty_rows)
    if max_cols < 3 or max_cols < min(len(headers), 3):
        return False
    material_like_rows = [
        row for row in non_empty_rows[:5] if looks_like_cnmc_material_row(row)
    ]
    return bool(material_like_rows)


def looks_like_cnmc_material_row(values: list[str]) -> bool:
    if not values or not any(values):
        return False
    row_text = "".join(values)
    if any(key in row_text for key in [
        "备注符合", "质量要求", "投标人", "招标人", "联系人",
        "资格性审查", "符合性审查", "审查内容", "审查标准", "一票否决",
        "报价有效性", "采购文件要求", "交货期要求",
    ]):
        return False
    if values[0] and re.fullmatch(r"\d{1,4}", values[0]):
        return True
    return len([value for value in values if value]) >= 3 and bool(re.search(r"\d", row_text))


def is_non_material_cnmc_table(rows: list[list[str]]) -> bool:
    table_text = "".join("".join(safe_text(cell) for cell in row) for row in rows[:8])
    if not table_text:
        return False
    non_material_markers = [
        "资格性审查", "符合性审查", "审查内容", "审查标准", "一票否决",
        "报价有效性", "报价规定范围", "采购文件要求", "交货期要求",
        "供应商资格要求", "投标人资格要求",
    ]
    material_markers = [
        "品名", "物品名称", "设备名称", "物资名称", "材料名称", "货物名称",
        "规格", "型号", "计量单位", "采购数量", "数量",
    ]
    if any(marker in table_text for marker in non_material_markers):
        return True
    has_review_columns = all(marker in table_text for marker in ["指标", "审查内容"])
    has_material_columns = any(marker in table_text for marker in material_markers)
    return has_review_columns and not has_material_columns


def print_material_preview(source: str, materials: list[dict]) -> None:
    if not materials:
        return
    fields = materials[0].get("material_fields", {})
    preview_keys = list(fields.keys())[:8]
    preview = {key: fields.get(key, "") for key in preview_keys}
    print(console_safe(f"    [验证] {source} 表头={preview_keys} 首行={preview}"))


def console_safe(value: str) -> str:
    """Avoid Windows console encode failures from PDF symbols like superscripts."""
    try:
        return value.encode("gbk", errors="replace").decode("gbk")
    except Exception:
        return str(value)


def open_announcement_list(driver) -> None:
    """Open the non-tender announcement list.

    The home page "更多" link is easy to miss with Selenium because the visible
    tab text and the more link are rendered separately. The target list uses
    page=N URL pagination, so enter it directly and keep the list verifiable.
    """
    driver.get(LIST_URL)
    wait_ready(driver)
    validate_announcement_list(driver)
    print(f"[OK] 进入非招公告更多页: {driver.current_url}")


def validate_announcement_list(driver) -> None:
    body_text = safe_text(driver.find_element(By.TAG_NAME, "body").text)
    if "中国有色集团采购招标电子商务平台" not in body_text and "公告" not in body_text:
        raise RuntimeError("未进入中国有色公告列表页，停止平台7采集")
    if not re.search(r"20\d{2}-\d{2}-\d{2}", body_text):
        raise RuntimeError("中国有色公告列表页未检测到公告日期，停止平台7采集")


def collect_projects(driver, raw: bool = False) -> list[dict]:
    projects = []
    seen = set()
    page_no = 0
    while True:
        page_no += 1
        target_url = list_url_for_page(page_no)
        if driver.current_url != target_url:
            driver.get(target_url)
        print(f"\n[{PLATFORM_NAME}] 列表第 {page_no} 页")
        wait_ready(driver)
        validate_announcement_list(driver)
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight)")
        time.sleep(1)
        driver.execute_script("window.scrollTo(0, 0)")
        time.sleep(0.5)

        page_projects = collect_links_with_dates(driver, driver.current_url)
        page_projects.extend(collect_projects_from_body(driver, driver.current_url))
        valid_dates = []
        recent_dates = []
        for project in page_projects:
            title = project["title"]
            publish_time = normalize_date(project.get("publish_time", ""))
            if publish_time:
                valid_dates.append(publish_time)
            if not publish_time or not date_in_range(publish_time, CURRENT_DATE_FILTER):
                continue
            recent_dates.append(publish_time)
            if not raw and not is_material_candidate_title(title):
                print(f"  [SKIP] 非物资: {title[:60]}")
                continue
            key = project["href"] or title
            if key in seen:
                continue
            seen.add(key)
            project["publish_time"] = publish_time
            projects.append(project)
            print(f"  [KEEP] {publish_time} {title[:70]}")

        print(f"  本页候选: {len(page_projects)}，累计保留: {len(projects)}")
        if valid_dates and not recent_dates:
            print(f"  [OK] 本页公告均早于 {DATE_FILTER_TEXT}，停止翻页")
            break
        if not has_next_list_page(driver, page_no, page_projects):
            print("  [OK] 无下一页，停止翻页")
            break
    return projects


def list_url_for_page(page_no: int) -> str:
    return (
        "https://ecp.cnmc.com.cn/zgyscms/category/bulletinList.html"
        f"?categoryId=2&page={page_no}"
    )


def has_next_list_page(driver, page_no: int, page_projects: list[dict]) -> bool:
    if not page_projects:
        return False
    try:
        total_text = driver.find_element(By.ID, "pageTotal").get_attribute("value") or ""
        total = int(re.sub(r"\D", "", total_text) or "0")
        if total and page_no >= total:
            return False
    except Exception:
        pass
    return True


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
                detail = extract_detail(driver, project["title"])
                if not has_confirmed_material_detail(detail):
                    print("  [SKIP] 未提取到物资明细，跳过写入")
                    continue
                rows = build_rows(
                    PLATFORM_NO, PLATFORM_NAME, project, detail, project_seq=index
                )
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
        projects = collect_projects(driver, raw=True)
        print(f"\n[{PLATFORM_NAME}] 原始详情审计，共 {len(projects)} 个日期命中项目")
        for index, project in enumerate(projects, 1):
            print(f"\n[RAW {index}/{len(projects)}] {project['title'][:80]}")
            try:
                driver.get(project["href"])
                detail = extract_detail(driver, project["title"])
                audit_rows.append(build_raw_audit_record(
                    PLATFORM_NO, PLATFORM_NAME, project, detail
                ))
            except Exception as exc:
                audit_rows.append(build_raw_audit_record(
                    PLATFORM_NO, PLATFORM_NAME, project, {"materials": []}
                ))
                audit_rows[-1]["filter_reason"] += f"；详情提取失败: {exc}"
    finally:
        close_driver(driver)
    return audit_rows


if __name__ == "__main__":
    from excel_export import export_summary_excel

    export_summary_excel(scrape())
