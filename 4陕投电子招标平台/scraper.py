"""Unified scraper adapter for 陕投电子招标平台."""
from __future__ import annotations

import re
import sys
import time
from pathlib import Path

from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from scraper_common import (  # noqa: E402
    build_raw_audit_record,
    date_in_range,
    filter_material_projects,
    normalize_date,
    parse_date_filter,
    safe_text,
)


PLATFORM_NO = 4
PLATFORM_NAME = "陕投电子招标平台"
LIST_URL = "https://stcg.stdzzb.com/tdplatform/queryMsgList.do"

PLATFORM4_HEADERS = [
    "项目名称",
    "发布时间",
    "截至时间",
    "联系电话",
    "URL",
    "物资序号",
    "物资名称",
    "型号规格/其他规格",
    "数量",
    "单位",
    "备注",
]

FIELD_MAPPING = {
    "序号": "物资序号",
    "产品名称": "物资名称",
    "物资名称": "物资名称",
    "规格型号": "型号规格/其他规格",
    "型号规格": "型号规格/其他规格",
    "采购数量": "数量",
    "数量": "数量",
    "计量单位": "单位",
    "单位": "单位",
    "备注": "备注",
}

EXCLUDE_FIELDS = {"到货日期", "到货地点", "物资编码"}


def extract_links_from_page(page) -> list[dict]:
    """Extract announcement links from the current list page."""
    links = []
    selectors = [
        "a[href*='queryMsgDetails.do']",
        ".list a",
        "td a",
        "table a",
    ]
    for selector in selectors:
        elements = page.locator(selector).all()
        if not elements:
            continue
        for elem in elements:
            href = elem.get_attribute("href")
            raw_text = (elem.inner_text() or "").strip()
            full_text = safe_text(raw_text)
            onclick = elem.get_attribute("onclick")
            if not href and onclick:
                match = re.search(r"location\.href='([^']+)'", onclick)
                if match:
                    href = match.group(1)
            if not href or ("queryMsgDetails" not in href and "do?" not in href):
                continue
            if href.startswith("/"):
                full_url = "https://stcg.stdzzb.com" + href
            elif not href.startswith("http"):
                full_url = "https://stcg.stdzzb.com/" + href
            else:
                full_url = href

            fphm_match = re.search(r"fphm=([A-Z0-9]+)", href)
            fphm = fphm_match.group(1) if fphm_match else ""
            title = extract_link_title(elem, raw_text)
            publish_time, end_time = extract_time_range(full_text)
            if full_url and (title or fphm):
                links.append({
                    "title": title or full_text[:100],
                    "publish_time": publish_time,
                    "deadline": end_time,
                    "href": full_url,
                    "fphm": fphm,
                    "full_text": full_text,
                })
        if links:
            break
    return links


def extract_link_title(elem, raw_text: str) -> str:
    """Pick the announcement title without list-row dates or metadata."""
    attr_title = safe_text(elem.get_attribute("title"))
    if is_valid_link_title(attr_title):
        return attr_title

    lines = [safe_text(line) for line in (raw_text or "").splitlines() if safe_text(line)]
    if len(lines) >= 2 and is_valid_link_title(lines[1]):
        return lines[1]
    for line in lines:
        if is_valid_link_title(line):
            return line
    return safe_text(raw_text)[:100]


def is_valid_link_title(value: str) -> bool:
    text = safe_text(value)
    if len(text) < 6:
        return False
    if extract_time_range(text) != ("", ""):
        return False
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", text):
        return False
    if re.fullmatch(r"[A-Z0-9]{8,}", text):
        return False
    if any(key in text for key in [
        "开始时间", "结束时间", "发布时间", "截止时间", "询价单号",
        "公告编号", "上一页", "下一页", "首页", "尾页",
    ]):
        return False
    return True


def extract_time_range(text: str) -> tuple[str, str]:
    match = re.search(
        r"(\d{4}-\d{2}-\d{2})\s*[至到]\s*(\d{4}-\d{2}-\d{2})",
        text or "",
    )
    if not match:
        return "", ""
    return match.group(1), match.group(2)


def open_and_query_list(page, start_date: str) -> None:
    page.goto(LIST_URL, wait_until="networkidle")
    print("页面标题:", page.title())
    page.wait_for_timeout(3000)

    title_input = page.locator("#boutname")
    if title_input.count() == 0:
        raise RuntimeError("未找到公告标题输入框 #boutname")
    title_input.fill("采购")
    print("✓ 已在公告标题栏输入: 采购")

    print(f"\n正在设置开始时间为 {start_date}...")
    result = page.evaluate(f"""
    (function() {{
        var startDateInput = document.querySelector('#rqStart');
        if (startDateInput) {{
            startDateInput.removeAttribute('readonly');
            startDateInput.value = '{start_date}';
            startDateInput.dispatchEvent(new Event('change', {{ bubbles: true }}));
            startDateInput.dispatchEvent(new Event('input', {{ bubbles: true }}));
            return true;
        }}
        return false;
    }})();
    """)
    if not result:
        raise RuntimeError("未找到开始时间输入框 #rqStart")
    print(f"✓ 已通过 JavaScript 设置开始时间为 {start_date}")

    query_button = page.locator("input[value='查询']")
    if query_button.count() == 0:
        query_button = page.locator("button:has-text('查询')")
    if query_button.count() > 0:
        query_button.first.click()
        print("✓ 已点击查询按钮")
    else:
        page.keyboard.press("Enter")
        print("✓ 未找到查询按钮，已尝试回车查询")
    page.wait_for_timeout(5000)


def collect_detail_links(page) -> list[dict]:
    all_links = []
    fphm_seen = set()
    url_seen = set()
    current_page = 1
    max_pages = 100
    consecutive_no_change = 0

    while current_page <= max_pages:
        print(f"\n[{PLATFORM_NAME}] 列表第 {current_page} 页")
        page.wait_for_timeout(3000)
        page.wait_for_load_state("networkidle")

        page_links = extract_links_from_page(page)
        print(f"  原始提取到 {len(page_links)} 个链接")

        new_links = []
        for link in page_links:
            fphm = link.get("fphm", "")
            href = link.get("href", "")
            if fphm:
                if fphm in fphm_seen:
                    continue
                fphm_seen.add(fphm)
            elif href:
                if href in url_seen:
                    continue
                url_seen.add(href)
            link["page"] = current_page
            new_links.append(link)

        if new_links:
            all_links.extend(new_links)
            print(f"  ✓ 新增 {len(new_links)} 个链接，累计 {len(all_links)} 条")
            consecutive_no_change = 0
        else:
            consecutive_no_change += 1
            print(f"  ⚠ 无新链接，连续 {consecutive_no_change} 次")
            if consecutive_no_change >= 3:
                break

        next_button = page.locator("a:has-text('下一页')").first
        if next_button.count() == 0:
            next_button = page.locator("a:has-text('下页')").first
        if next_button.count() == 0:
            next_button = page.locator("button:has-text('下一页')").first
        if next_button.count() == 0 or not next_button.is_visible():
            break
        class_name = next_button.get_attribute("class") or ""
        if "disabled" in class_name.lower():
            break
        next_button.click()
        page.wait_for_timeout(5000)
        page.wait_for_load_state("networkidle")
        current_page += 1

    print(f"\n[{PLATFORM_NAME}] 链接收集完成: {len(all_links)} 条")
    return all_links


def extract_detail_info(page, link: dict) -> dict:
    info = {
        "url": link.get("href", ""),
        "fphm": link.get("fphm", ""),
        "title": link.get("title", ""),
        "start_time": link.get("publish_time", ""),
        "end_time": link.get("deadline", ""),
        "contact_phone": "",
        "products": [],
    }

    page.wait_for_load_state("networkidle", timeout=10000)
    page.wait_for_timeout(2000)
    html_content = page.content()

    phone_selectors = [
        "td:has-text('联系方式') + td",
        "th:has-text('联系方式') + td",
        "td:has-text('联系电话') + td",
        "th:has-text('联系电话') + td",
    ]
    for selector in phone_selectors:
        try:
            elem = page.locator(selector).first
            if elem.count() > 0:
                contact_text = safe_text(elem.inner_text())
                phone_match = re.search(
                    r"(1[3-9]\d{9}|\d{3,4}[-\s]?\d{7,8})",
                    contact_text,
                )
                if phone_match:
                    info["contact_phone"] = phone_match.group(1)
                    break
        except Exception:
            continue

    if not info["contact_phone"]:
        phone_match = re.search(
            r"(?:联系方式|联系电话)[：:]\s*(1[3-9]\d{9}|\d{3,4}[-\s]?\d{7,8})",
            html_content,
        )
        if phone_match:
            info["contact_phone"] = phone_match.group(1)

    info["products"] = extract_products(html_content)
    return info


def extract_products(html_content: str) -> list[dict]:
    soup = BeautifulSoup(html_content, "html.parser")
    product_table = None

    product_title = soup.find(["th", "td"], string=re.compile("询价产品明细"))
    if product_title:
        product_table = product_title.find_parent("table")
        if not product_table:
            parent = product_title.parent
            while parent and parent.name != "table":
                parent = parent.parent
            product_table = parent

    if not product_table:
        for table in soup.find_all("table"):
            table_text = table.get_text()
            if any(key in table_text for key in ["产品名称", "规格型号", "采购数量"]):
                product_table = table
                break
    if not product_table:
        return []

    rows = product_table.find_all("tr")
    if not rows:
        return []

    headers = []
    header_cells = rows[0].find_all(["th", "td"])
    for cell in header_cells:
        header_text = safe_text(cell.get_text())
        if header_text and header_text not in {
            "如需要参与报价，请提前注册为平台会员",
            "采购说明",
        }:
            headers.append(header_text)
    if not headers:
        headers = [f"列{i + 1}" for i in range(len(header_cells))]

    products = []
    for row in rows[1:]:
        cells = row.find_all("td")
        if not cells:
            continue
        product = {}
        for index, cell in enumerate(cells):
            cell_text = safe_text(cell.get_text())
            if not cell_text or cell_text == "采购说明":
                continue
            header = headers[index] if index < len(headers) else f"列{index + 1}"
            product[header] = cell_text
        if product and (product.get("序号", "").isdigit() or product.get("产品名称", "")):
            products.append(product)
    return products


def convert_to_platform4_rows(details: list[dict]) -> list[dict]:
    rows = []
    for info in details:
        products = info.get("products") or []
        if not products:
            continue
        for material_index, product in enumerate(products, 1):
            platform_fields = {
                "项目序号": info.get("project_seq", ""),
                "项目名称": info.get("title", ""),
                "发布时间": normalize_date(info.get("start_time", "")),
                "截至时间": normalize_date(info.get("end_time", "")),
                "联系电话": info.get("contact_phone", ""),
                "URL": info.get("url", ""),
                "物资序号": product.get("序号", "") or str(material_index),
            }
            for key, value in product.items():
                if key in EXCLUDE_FIELDS:
                    continue
                platform_fields[FIELD_MAPPING.get(key, key)] = value

            rows.append({
                "project_seq": info.get("project_seq", ""),
                "material_seq": platform_fields.get("物资序号", ""),
                "platform_no": PLATFORM_NO,
                "platform_name": PLATFORM_NAME,
                "project_name": platform_fields.get("项目名称", ""),
                "publish_time": platform_fields.get("发布时间", ""),
                "deadline": platform_fields.get("截至时间", ""),
                "contact": platform_fields.get("联系电话", ""),
                "material_name": platform_fields.get("物资名称", ""),
                "spec": platform_fields.get("型号规格/其他规格", ""),
                "quantity": platform_fields.get("数量", ""),
                "unit": platform_fields.get("单位", ""),
                "remark": platform_fields.get("备注", ""),
                "detail_url": platform_fields.get("URL", ""),
                "platform4_fields": platform_fields,
            })
    return rows


def platform4_detail_for_audit(detail: dict) -> dict:
    materials = []
    for product in detail.get("products") or []:
        materials.append({
            "material_name": product.get("物资名称") or product.get("产品名称") or product.get("名称") or "",
            "spec": product.get("规格型号") or product.get("型号规格") or product.get("型号规格/其他规格") or "",
            "quantity": product.get("采购数量") or product.get("数量") or "",
            "unit": product.get("计量单位") or product.get("单位") or "",
            "remark": product.get("备注") or "",
            "material_fields": dict(product),
        })
    return {
        "project_name": detail.get("title", ""),
        "deadline": normalize_date(detail.get("end_time", "")),
        "contact": detail.get("contact_phone", ""),
        "materials": materials,
    }


def scrape(start_date: str | None = None) -> list[dict]:
    date_filter = parse_date_filter(start_date)
    date_text = date_filter.isoformat()
    details = []

    with sync_playwright() as p:
        browser = p.chromium.launch(channel="msedge", headless=False)
        page = browser.new_page()
        try:
            print(f"[{PLATFORM_NAME}] 正在访问: {LIST_URL}")
            open_and_query_list(page, date_text)
            links = collect_detail_links(page)
            projects = filter_material_projects(
                links,
                date_filter=date_filter,
                platform_name=PLATFORM_NAME,
            )

            print(f"\n[{PLATFORM_NAME}] 进入详情页提取，共 {len(projects)} 个候选项目")
            for index, project in enumerate(projects, 1):
                print(f"\n[{index}/{len(projects)}] {project.get('title', '')[:80]}")
                try:
                    page.goto(project["href"], wait_until="networkidle", timeout=30000)
                    page.wait_for_timeout(2000)
                    detail = extract_detail_info(page, project)
                    if not detail.get("products"):
                        print("  [SKIP] 未提取到产品明细")
                        continue
                    detail["project_seq"] = str(index)
                    details.append(detail)
                    print(f"  [OK] 产品明细 {len(detail['products'])} 行")
                    time.sleep(1)
                except Exception as exc:
                    print(f"  [ERR] 详情提取失败: {exc}")
        finally:
            browser.close()

    rows = convert_to_platform4_rows(details)
    print(f"[{PLATFORM_NAME}] 返回 {len(rows)} 行明细")
    return rows


def scrape_raw(start_date: str | None = None) -> list[dict]:
    date_filter = parse_date_filter(start_date)
    date_text = date_filter.isoformat()
    audit_rows = []
    with sync_playwright() as p:
        browser = p.chromium.launch(channel="msedge", headless=False)
        page = browser.new_page()
        try:
            print(f"[{PLATFORM_NAME}] 正在访问: {LIST_URL}")
            open_and_query_list(page, date_text)
            links = [
                link for link in collect_detail_links(page)
                if date_in_range(link.get("publish_time", ""), date_filter)
            ]
            print(f"\n[{PLATFORM_NAME}] 原始详情审计，共 {len(links)} 个日期命中项目")
            for index, project in enumerate(links, 1):
                print(f"\n[RAW {index}/{len(links)}] {project.get('title', '')[:80]}")
                try:
                    page.goto(project["href"], wait_until="networkidle", timeout=30000)
                    page.wait_for_timeout(2000)
                    detail = extract_detail_info(page, project)
                    audit_rows.append(build_raw_audit_record(
                        PLATFORM_NO, PLATFORM_NAME, project, platform4_detail_for_audit(detail)
                    ))
                except Exception as exc:
                    audit_rows.append(build_raw_audit_record(
                        PLATFORM_NO, PLATFORM_NAME, project, {"materials": []}
                    ))
                    audit_rows[-1]["filter_reason"] += f"；详情提取失败: {exc}"
        finally:
            browser.close()
    return audit_rows


if __name__ == "__main__":
    from excel_export import export_summary_excel

    export_summary_excel(scrape())
