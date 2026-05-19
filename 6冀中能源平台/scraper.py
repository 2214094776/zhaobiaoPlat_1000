"""Scraper for 冀中能源集团电子招标投标交易平台."""

import os
import re
import sys
import tempfile
import time
from pathlib import Path
from urllib.parse import parse_qs, unquote, urljoin, urlparse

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
    click_first,
    click_next_page,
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


PLATFORM_NO = 6
PLATFORM_NAME = "冀中能源平台"
HOME_URL = "https://www.jzbidding.com/cms/jzny/webfile/index.html"
ANNOUNCE_URL = "https://www.jzbidding.com/cms/jzny/webfile/zd20%3Djycggg/index.html"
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
    return re.sub(r"\s+", " ", str(value)).strip()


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


def extract_contact(text: str) -> str:
    contact_parts = []
    phone_match = re.search(
        r"(?:采购经理|联系人|采购联系人|招标联系人|联系方式|联系电话)?[：:\s-]*"
        r"((?:1[3-9]\d{9})|(?:0\d{2,3}-?\d{7,8})|(?:\d{3,4}-\d{7,8}))",
        text,
    )
    if phone_match:
        contact_parts.append(phone_match.group(1))
    email_match = re.search(r"[\w.\-+]+@[\w.\-]+\.\w+", text)
    if email_match:
        contact_parts.append(email_match.group(0))
    return " ".join(dict.fromkeys(contact_parts))


def extract_contact_person(text: str) -> str:
    patterns = [
        r"(?:采购经理|联系人|采购联系人|招标联系人)[：:\s]*([\u4e00-\u9fa5A-Za-z·]{2,8})(?=[-\s：:]*\d|[，,；;。]|$)",
        r"(?:采购经理|联系人|采购联系人|招标联系人)[：:\s]*([\u4e00-\u9fa5A-Za-z·]{2,8})",
    ]
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            return safe_text(match.group(1))
    return ""


def extract_project_name(driver, fallback: str = "") -> str:
    selectors = ["h1", "h2", ".article-title", ".detail-title", ".content-title", ".title"]
    for selector in selectors:
        try:
            text = safe_text(driver.find_element(By.CSS_SELECTOR, selector).text)
            if is_valid_project_title(text):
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
            text = safe_text(match.group(1))
            if is_valid_project_title(text):
                return text
    return fallback


def is_valid_project_title(text: str) -> bool:
    text = safe_text(text)
    if len(text) <= 5:
        return False
    if any(key in text for key in ["当前位置", "交易信息", ">正文", "首页"]):
        return False
    return True


def extract_detail(driver, fallback_title: str = "") -> dict:
    """Extract detail fields with platform-local material parsing."""
    wait_ready(driver)
    body_text = safe_text(driver.find_element(By.TAG_NAME, "body").text)
    html_materials = parse_jzny_html_material_tables(driver)
    pdf_materials = parse_jzny_pdf_materials(driver)
    materials = dedupe_materials(html_materials + pdf_materials)
    if materials:
        print_material_preview("详情页/附件", materials)
    return {
        "project_name": extract_project_name(driver, fallback_title),
        "deadline": extract_deadline(body_text),
        "contact_person": extract_contact_person(body_text),
        "contact": extract_contact(body_text),
        "materials": materials,
        "body_text": body_text,
    }


def parse_jzny_html_material_tables(driver) -> list[dict]:
    """Parse dynamic material tables from the detail page itself."""
    materials = []
    for table in driver.find_elements(By.TAG_NAME, "table"):
        try:
            raw_rows = []
            for tr in table.find_elements(By.TAG_NAME, "tr"):
                cells = tr.find_elements(By.XPATH, "./th|./td")
                values = [safe_text(cell.text) for cell in cells]
                if any(values):
                    raw_rows.append(values)
            materials.extend(parse_dynamic_table_rows(raw_rows))
        except Exception:
            continue
    return materials


def parse_dynamic_table_rows(
    raw_rows: list[list[str]],
    page_no: int = 0,
    table_index: int = 0,
    fallback_headers: list[str] | None = None,
) -> list[dict]:
    if len(raw_rows) < 1:
        return []
    header_index = find_material_header_index(raw_rows)
    if header_index >= 0:
        headers = [clean_header(cell) for cell in raw_rows[header_index]]
        data_rows = raw_rows[header_index + 1:]
    elif fallback_headers:
        headers = fallback_headers
        data_rows = raw_rows
    else:
        return []

    rows = []
    for raw_row in data_rows:
        values = [safe_text(cell) for cell in raw_row]
        if not looks_like_material_row(values):
            continue
        item = map_jzny_material_columns(headers, values)
        if item.get("material_name") or item.get("quantity"):
            if is_non_material_detail_name(item.get("material_name", "")):
                print(f"    [SKIP] 明细行命中排除词: {item.get('material_name', '')[:40]}")
                continue
            if page_no:
                item["material_fields"]["来源页码"] = str(page_no)
            if table_index:
                item["material_fields"]["来源表格"] = str(table_index)
            rows.append(item)
    return rows


def find_material_header_index(rows: list[list[str]]) -> int:
    for index, row in enumerate(rows[:8]):
        header_text = "".join(clean_header(cell) for cell in row)
        if not header_text:
            continue
        has_name = any(key in header_text for key in [
            "物资", "货物", "设备", "材料", "产品", "品名", "名称",
        ])
        has_attr = any(key in header_text for key in [
            "规格", "型号", "数量", "单位", "计量", "备注",
        ])
        if has_name and has_attr:
            return index
    return -1


def looks_like_continuation_table(rows: list[list[str]], headers: list[str]) -> bool:
    if not rows or not headers:
        return False
    if find_material_header_index(rows) >= 0:
        return False
    non_empty_rows = [row for row in rows if any(safe_text(cell) for cell in row)]
    if not non_empty_rows:
        return False
    max_cols = max(len(row) for row in non_empty_rows)
    if max_cols < 3 or max_cols < min(len(headers), 3):
        return False
    return any(looks_like_material_row(row) for row in non_empty_rows[:5])


def looks_like_material_row(values: list[str]) -> bool:
    if not values or not any(values):
        return False
    row_text = "".join(values)
    if any(key in row_text for key in ["合计", "说明", "投标人", "招标人", "联系人"]):
        return False
    if values[0] and re.fullmatch(r"\d{1,4}", values[0]):
        return True
    return len([value for value in values if value]) >= 3 and bool(re.search(r"\d", row_text))


def map_jzny_material_columns(headers: list[str], values: list[str]) -> dict:
    """Normalize variable platform-6 material headers into stable output fields."""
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
        bucket = classify_material_header(h)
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


def classify_material_header(header: str) -> str:
    h = clean_header(header).replace("*", "").replace("★", "")
    if h in {"序号", "序", "编号", "行号"}:
        return "seq"
    if any(key in h for key in [
        "物资名称", "货物名称", "设备名称", "材料名称", "产品名称",
        "品名", "名称", "标的物",
    ]):
        return "material_name"
    if any(key in h for key in [
        "规格", "型号", "材质", "制造商", "品牌", "技术", "参数",
        "质量标准", "所属设备",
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
    piece = text if not header else f"{header}: {text}"
    item[field] = f"{item[field]}；{piece}" if item[field] else text


def find_jzny_pdf_urls(driver) -> list[str]:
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
        if ".pdf" in lower or "download" in lower or "downLoadFile".lower() in lower:
            seen.add(absolute)
            urls.append(absolute)

    for frame in driver.find_elements(By.TAG_NAME, "iframe"):
        try:
            src = frame.get_attribute("src") or ""
            add_url(src)
        except Exception:
            continue
    for selector, attr in [("a", "href"), ("embed", "src"), ("object", "data")]:
        for element in driver.find_elements(By.CSS_SELECTOR, selector):
            try:
                value = element.get_attribute(attr) or ""
                text = safe_text(element.text or element.get_attribute("title"))
                if "手册" in text or "使用" in text:
                    continue
                add_url(value)
            except Exception:
                continue
    return urls


def parse_jzny_pdf_materials(driver) -> list[dict]:
    pdf_urls = find_jzny_pdf_urls(driver)
    if not pdf_urls:
        return []
    try:
        import pdfplumber
    except ImportError:
        print("    [WARN] 未安装 pdfplumber，跳过 PDF 解析")
        return []

    cookies = {cookie["name"]: cookie["value"] for cookie in driver.get_cookies()}
    all_materials = []
    for index, pdf_url in enumerate(pdf_urls, 1):
        try:
            response = requests.get(pdf_url, cookies=cookies, timeout=40, verify=False)
            response.raise_for_status()
        except Exception as exc:
            print(f"    [WARN] PDF 下载失败: {exc}")
            continue
        if len(response.content) < 500 or not response.content.lstrip().startswith(b"%PDF"):
            print(f"    [INFO] 附件不是 PDF，跳过: {pdf_url}")
            continue

        fd, tmp_path = tempfile.mkstemp(prefix=f"jzny_{index}_", suffix=".pdf")
        os.close(fd)
        try:
            with open(tmp_path, "wb") as file:
                file.write(response.content)
            materials = extract_pdf_tables(tmp_path, pdfplumber)
            print(f"    [PDF] 附件{index} 提取表格行 {len(materials)}")
            all_materials.extend(materials)
        finally:
            try:
                os.unlink(tmp_path)
            except OSError:
                pass
    return all_materials


def extract_pdf_tables(pdf_path: str, pdfplumber) -> list[dict]:
    materials = []
    last_headers: list[str] | None = None
    with pdfplumber.open(pdf_path) as pdf:
        for page_no, page in enumerate(pdf.pages, 1):
            for table_index, table in enumerate(page.extract_tables() or [], 1):
                normalized = [
                    [safe_text(cell) for cell in row] for row in table if row
                ]
                header_index = find_material_header_index(normalized)
                if header_index >= 0:
                    last_headers = [
                        clean_header(cell) for cell in normalized[header_index]
                    ]
                    materials.extend(
                        parse_dynamic_table_rows(
                            normalized, page_no=page_no, table_index=table_index
                        )
                    )
                elif last_headers and looks_like_continuation_table(
                    normalized, last_headers
                ):
                    print(f"    [PDF] 第{page_no}页表格{table_index} 按上一表头续表解析")
                    materials.extend(
                        parse_dynamic_table_rows(
                            normalized,
                            page_no=page_no,
                            table_index=table_index,
                            fallback_headers=last_headers,
                        )
                    )
    return materials


def print_material_preview(source: str, materials: list[dict]) -> None:
    fields = materials[0].get("material_fields", {}) if materials else {}
    preview_keys = list(fields.keys())[:8]
    preview = {key: fields.get(key, "") for key in preview_keys}
    print(f"    [验证] {source} 表头={preview_keys} 首行={preview}")


def open_announcement_list(driver) -> None:
    """Enter the purchase-announcement more page from the home page."""
    driver.get(HOME_URL)
    wait_ready(driver)
    more_url = find_procurement_more_url(driver)
    if more_url:
        driver.get(more_url)
        wait_ready(driver)
        print("[OK] 进入采购公告更多页")
    else:
        clicked = click_first(
            driver,
            [
                "//*[contains(normalize-space(.), '采购公告')]/ancestor::*[self::div or self::li or self::section][1]//a[contains(normalize-space(.), '更多')]",
                "//a[contains(@href, 'jycggg') and contains(normalize-space(.), '更多')]",
                "//a[contains(@href, 'zd20') and contains(@href, 'jycggg')]",
            ],
            "进入采购公告更多页",
            timeout=8,
        )
        if not clicked:
            print("[WARN] 点击采购公告更多失败，回退到采购公告列表 URL")
            driver.get(ANNOUNCE_URL)
            wait_ready(driver)
    print(f"[INFO] 当前列表页: {driver.current_url}")
    validate_procurement_list(driver)


def find_procurement_more_url(driver) -> str:
    anchors = driver.find_elements(By.TAG_NAME, "a")
    for anchor in anchors:
        try:
            href = anchor.get_attribute("href") or ""
            text = safe_text(anchor.text or anchor.get_attribute("title"))
            if "jycggg" in href and (not text or "更多" in text or "采购公告" in text):
                return urljoin(driver.current_url, href)
        except Exception:
            continue
    return ""


def validate_procurement_list(driver) -> None:
    body_text = safe_text(driver.find_element(By.TAG_NAME, "body").text)
    if "采购公告" not in body_text:
        raise RuntimeError("未进入采购公告列表页，停止平台6采集")
    if not re.search(r"\d{2}-\d{2}|20\d{2}[-/.年]\d{1,2}[-/.月]\d{1,2}", body_text):
        raise RuntimeError("采购公告列表页未检测到公告日期，停止平台6采集")


def collect_projects(driver, raw: bool = False) -> list[dict]:
    projects = collect_projects_from_api(driver, raw=raw)
    if projects:
        return projects
    print("[WARN] API 分页未返回项目，回退到页面 DOM 采集")
    return _collect_projects_on_current_list(driver, raw=raw)


def collect_projects_from_api(driver, raw: bool = False) -> list[dict]:
    api_url = "https://www.jzbidding.com/cms/api/dynamicData/queryContentPage"
    cookies = {cookie["name"]: cookie["value"] for cookie in driver.get_cookies()}
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Referer": driver.current_url,
    }
    projects = []
    seen = set()
    page_no = 1
    page_size = 50
    while True:
        payload = {
            "pageNo": page_no,
            "pageSize": page_size,
            "dto": {
                "siteId": "747",
                "categoryId": "5035",
                "bidType": "",
                "province": "",
                "city": "",
                "county": "",
                "publishDays": "",
            },
        }
        try:
            response = requests.post(
                api_url,
                json=payload,
                cookies=cookies,
                headers=headers,
                timeout=30,
                verify=False,
            )
            response.raise_for_status()
            data = response.json()
        except Exception as exc:
            print(f"  [WARN] 列表 API 第{page_no}页失败: {exc}")
            break

        rows = ((data.get("res") or {}).get("rows") or [])
        total = (data.get("res") or {}).get("total", "?")
        if not rows:
            print(f"  [OK] API 第{page_no}页无数据，停止")
            break

        hit_count = 0
        stop_after_page = False
        print(f"\n[{PLATFORM_NAME}] API列表第 {page_no} 页，总数 {total}")
        for row in rows:
            title = safe_text(row.get("title", ""))
            publish_time = normalize_date(row.get("publishDate", ""))
            if not publish_time:
                continue
            if not date_in_range(publish_time, CURRENT_DATE_FILTER):
                if publish_time < DATE_FILTER_TEXT:
                    stop_after_page = True
                continue
            if not raw and not is_material_candidate_title(title):
                print(f"  [SKIP] 非物资: {title[:60]}")
                continue
            href = urljoin(HOME_URL, str(row.get("url", "")).lstrip("/"))
            key = href or title
            if key in seen:
                continue
            seen.add(key)
            projects.append({
                "title": title,
                "publish_time": publish_time,
                "href": href,
                "deadline": normalize_date(row.get("quoteEndTime", "")),
            })
            hit_count += 1
            print(f"  [KEEP] {publish_time} {title[:70]}")

        print(f"  API本页{len(rows)}条，命中{hit_count}，累计保留{len(projects)}")
        if stop_after_page:
            print(f"  [OK] API 已翻到 {DATE_FILTER_TEXT} 之前，停止翻页")
            break
        if len(rows) < page_size:
            break
        page_no += 1
    return projects


def _collect_projects_on_current_list(driver, raw: bool = False) -> list[dict]:
    projects = []
    seen = set()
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
        if not click_next_page(driver):
            if not open_static_next_page(driver, page_no + 1):
                print("  [OK] 无下一页，停止翻页")
                break
    return projects


def open_static_next_page(driver, next_page_no: int) -> bool:
    """Fallback for static CMS list pages whose pagination links are hidden."""
    before_signature = page_signature(driver)
    current_url = driver.current_url
    candidates = build_static_page_candidates(current_url, next_page_no)
    for candidate in candidates:
        try:
            driver.get(candidate)
            wait_ready(driver)
            if not is_valid_list_page(driver):
                continue
            after_signature = page_signature(driver)
            if after_signature and after_signature != before_signature:
                print(f"  [OK] 通过静态 URL 翻到下一页: {candidate}")
                return True
        except Exception:
            continue
    try:
        driver.get(current_url)
        wait_ready(driver)
    except Exception:
        pass
    return False


def build_static_page_candidates(current_url: str, next_page_no: int) -> list[str]:
    base = re.sub(r"index(?:_\d+)?\.html(?:\?.*)?$", "", current_url)
    if base == current_url:
        base = current_url.rstrip("/") + "/"
    candidates = [
        urljoin(base, f"index_{next_page_no}.html"),
        urljoin(base, f"index_{max(next_page_no - 1, 1)}.html"),
    ]
    return list(dict.fromkeys(candidates))


def is_valid_list_page(driver) -> bool:
    try:
        body_text = safe_text(driver.find_element(By.TAG_NAME, "body").text)
    except Exception:
        return False
    if any(key in body_text for key in ["404", "页面不存在", "Not Found"]):
        return False
    return "采购公告" in body_text and bool(re.search(r"\d{2}-\d{2}|20\d{2}[-/.年]\d{1,2}[-/.月]\d{1,2}", body_text))


def page_signature(driver) -> tuple[str, ...]:
    try:
        body_text = driver.find_element(By.TAG_NAME, "body").text
    except Exception:
        return ()
    lines = [safe_text(line) for line in body_text.splitlines() if safe_text(line)]
    return tuple(lines[:20])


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
