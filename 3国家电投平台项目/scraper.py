"""Unified scraper adapter for 国家电投平台项目.

This wraps the existing PythonProject flow so run_all.py can export rows to the
shared workbook without changing the original detail/PDF parsing logic.
"""
from __future__ import annotations

import re
import sys
import time
import tkinter as tk
from pathlib import Path
from tkinter import messagebox

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

ROOT = Path(__file__).resolve().parents[1]
PROJECT_DIR = Path(__file__).resolve().parent / "PythonProject"
for path in [str(ROOT), str(PROJECT_DIR)]:
    if path not in sys.path:
        sys.path.insert(0, path)

from captcha_solver import auto_close_popup, solve_slider_captcha  # noqa: E402
from scraper_common import (  # noqa: E402
    DATE_FILTER,
    build_raw_audit_record,
    build_rows,
    date_in_range,
    filter_material_projects,
    has_confirmed_material_detail,
    normalize_material_record,
    normalize_date,
    parse_date_filter,
)
from scraper_utils import extract_detail_info, wait_and_click  # noqa: E402


PLATFORM_NO = 3
PLATFORM_NAME = "国家电投平台项目"
HOME_URL = "https://ebid.espic.com.cn"
CURRENT_DATE_FILTER = DATE_FILTER
DATE_FILTER_TEXT = DATE_FILTER.isoformat()


def configure_date_filter(start_date=None):
    global CURRENT_DATE_FILTER, DATE_FILTER_TEXT
    CURRENT_DATE_FILTER = parse_date_filter(start_date)
    DATE_FILTER_TEXT = CURRENT_DATE_FILTER.isoformat()
    print(f"[{PLATFORM_NAME}] 筛选开始日期: {DATE_FILTER_TEXT}")
    return CURRENT_DATE_FILTER


def popup(title: str, msg: str) -> None:
    """Keep the original manual-captcha confirmation behavior."""
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    messagebox.showinfo(title, msg, parent=root)
    root.destroy()


def scrape(start_date: str | None = None) -> list[dict]:
    configure_date_filter(start_date)
    print("=" * 60)
    print("  国电投采购公告爬取工具")
    print("=" * 60)

    driver = webdriver.Edge()
    driver.maximize_window()
    wait = WebDriverWait(driver, 20)
    all_rows: list[dict] = []

    try:
        open_purchase_announcements(driver, wait)
        projects = collect_projects(driver)
        material_projects = filter_material_projects(
            projects,
            date_filter=CURRENT_DATE_FILTER,
            platform_name=PLATFORM_NAME,
        )

        print("\n" + "=" * 60)
        print("退出 iframe，开始逐个访问详情页...")
        driver.switch_to.default_content()

        for index, project in enumerate(material_projects, 1):
            print(f"\n{'=' * 60}")
            print(f"[{index}/{len(material_projects)}] {project['title'][:50]}")
            if not project.get("href"):
                print("  [!] 无链接，跳过")
                continue
            try:
                project["project_seq"] = str(index)
                print(f"  导航到: {project['href'][:70]}")
                driver.get(project["href"])
                WebDriverWait(driver, 15).until(
                    EC.presence_of_element_located((By.TAG_NAME, "body"))
                )
                detail = extract_detail_info(driver)
                common_detail = normalize_detail_for_common(detail)
                if not has_confirmed_material_detail(common_detail):
                    print("  [SKIP] 未提取到物资明细，跳过写入")
                    continue
                rows = build_rows(
                    PLATFORM_NO, PLATFORM_NAME, project, common_detail, project_seq=index
                )
                all_rows.extend(rows)
                print(f"  [OK] 写入 {len(rows)} 行物资明细")
            except Exception as exc:
                print(f"  [ERR] 失败：{exc}")
                try:
                    driver.switch_to.default_content()
                except Exception:
                    pass
    finally:
        driver.quit()

    print(f"\n[OK] 完成！返回 {len(all_rows)} 行物资明细")
    return all_rows


def scrape_raw(start_date: str | None = None) -> list[dict]:
    configure_date_filter(start_date)
    driver = webdriver.Edge()
    driver.maximize_window()
    wait = WebDriverWait(driver, 20)
    audit_rows: list[dict] = []
    try:
        open_purchase_announcements(driver, wait)
        projects = [
            project for project in collect_projects(driver)
            if date_in_range(project.get("publish_time", ""), CURRENT_DATE_FILTER)
        ]
        driver.switch_to.default_content()
        print(f"\n[{PLATFORM_NAME}] 原始详情审计，共 {len(projects)} 个日期命中项目")
        for index, project in enumerate(projects, 1):
            print(f"\n[RAW {index}/{len(projects)}] {project.get('title', '')[:80]}")
            try:
                driver.get(project["href"])
                WebDriverWait(driver, 15).until(
                    EC.presence_of_element_located((By.TAG_NAME, "body"))
                )
                detail = extract_detail_info(driver)
                common_detail = normalize_detail_for_common(detail)
                audit_rows.append(build_raw_audit_record(
                    PLATFORM_NO, PLATFORM_NAME, project, common_detail
                ))
            except Exception as exc:
                audit_rows.append(build_raw_audit_record(
                    PLATFORM_NO, PLATFORM_NAME, project, {"materials": []}
                ))
                audit_rows[-1]["filter_reason"] += f"；详情提取失败: {exc}"
                try:
                    driver.switch_to.default_content()
                except Exception:
                    pass
    finally:
        driver.quit()
    return audit_rows


def open_purchase_announcements(driver, wait: WebDriverWait) -> None:
    last_error = None
    for attempt in range(1, 4):
        try:
            driver.switch_to.default_content()
        except Exception:
            pass
        print(f"\n[入口] 打开国家电投采购公告列表，第 {attempt}/3 次")
        try:
            driver.get(HOME_URL)
            WebDriverWait(driver, 20).until(
                EC.presence_of_element_located((By.TAG_NAME, "body"))
            )
            time.sleep(0.5)

            print("\n尝试自动关闭弹窗...")
            close_home_popups(driver)

            if not safe_click_text(driver, "采购信息", "点击采购信息"):
                raise RuntimeError("无法点击采购信息入口")
            if not safe_click_text(driver, "采购公告", "点击采购公告"):
                raise RuntimeError("无法点击采购公告入口")

            print("\n切换到 iframe...")
            iframe = WebDriverWait(driver, 15).until(
                EC.presence_of_element_located((By.ID, "iframe"))
            )
            driver.switch_to.frame(iframe)
            print("[OK] 已切换到 iframe")

            if has_captcha(driver):
                print("\n尝试自动解决验证码...")
                if not solve_slider_captcha(driver):
                    print("[!] 自动验证失败，请手动完成")
                    popup("操作提示", "自动验证码失败，\n请手动完成后点击【确定】")

            if not page_has_purchase_list(driver):
                raise RuntimeError("未进入采购公告列表页")
            return
        except Exception as exc:
            last_error = exc
            print(f"[WARN] 平台3入口第 {attempt}/3 次失败: {exc}")
            time.sleep(1.5)

    raise RuntimeError(f"未进入国家电投采购公告列表页，停止平台3采集，避免脏页面解析: {last_error}")


def close_home_popups(driver) -> None:
    auto_close_popup(driver)
    driver.execute_script("""
        for (const selector of [
            '#importantNotice', '.layui-layer', '.el-dialog__wrapper',
            '.modal', '.popup', '.mask'
        ]) {
            document.querySelectorAll(selector).forEach(el => el.remove());
        }
        document.querySelectorAll('[style*="z-index"]').forEach(el => {
            const text = (el.innerText || '').trim();
            if (text.includes('关闭') || text.includes('公告') || text.includes('通知')) {
                const rect = el.getBoundingClientRect();
                if (rect.width > 200 && rect.height > 100) el.remove();
            }
        });
    """)


def safe_click_text(driver, text: str, desc: str) -> bool:
    if wait_and_click(driver, f"//*[contains(text(), '{text}')]", desc, timeout=5):
        return True
    try:
        clicked = driver.execute_script("""
            const text = arguments[0];
            const nodes = [...document.querySelectorAll('a,button,span,div,li')];
            const el = nodes.find(node => (node.innerText || '').includes(text));
            if (!el) return false;
            el.scrollIntoView({block: 'center'});
            el.click();
            return true;
        """, text)
        if not clicked:
            print(f"[ERR] {desc} JS兜底未找到元素")
            return False
        time.sleep(0.2)
        print(f"[OK] {desc} JS兜底")
        return True
    except Exception as exc:
        print(f"[ERR] {desc} JS兜底失败：{exc}")
        return False


def has_captcha(driver) -> bool:
    try:
        return bool(driver.execute_script(
            "return !!document.getElementById('captcha')"
        ))
    except Exception:
        return False


def page_has_purchase_list(driver) -> bool:
    try:
        body_text = driver.find_element(By.TAG_NAME, "body").text
    except Exception:
        return False
    return (
        "采购公告" in body_text
        and bool(re.search(r"20\d{2}-\d{2}-\d{2}", body_text))
        and any(key in body_text for key in ["采购", "询价", "竞争性谈判", "招标"])
    )


def collect_projects(driver) -> list[dict]:
    all_projects: list[dict] = []
    link_map: dict[str, str] = {}
    page_num = 0
    seen_page_signatures = set()

    while True:
        page_num += 1
        print(f"\n{'=' * 40} 第 {page_num} 页 {'=' * 40}")
        scroll_list_page(driver)
        update_link_map(driver, link_map)

        page_projects = parse_current_list_page(driver, link_map)
        signature = tuple(
            (project.get("publish_time", ""), project.get("title", ""))
            for project in page_projects[:8]
        )
        if signature and signature in seen_page_signatures:
            print("  [OK] 页面内容未变化，停止翻页")
            break
        if signature:
            seen_page_signatures.add(signature)

        all_projects.extend(page_projects)
        print(f"  本页: {len(page_projects)} 个, 累计: {len(all_projects)}")

        if page_projects:
            oldest = min(p["publish_time"] for p in page_projects)
            print(f"  本页最早日期: {oldest}")
            if normalize_date(oldest) < DATE_FILTER_TEXT:
                print(f"  [OK] 已超过筛选日期 {DATE_FILTER_TEXT}，停止翻页")
                break
        else:
            print("  [!] 本页无项目，停止")
            break

        if not click_next_page(driver):
            print("  [OK] 已到最后一页")
            break

    print(f"\n[OK] 共收集 {len(all_projects)} 个项目（{page_num}页）")
    return all_projects


def scroll_list_page(driver) -> None:
    driver.execute_script("window.scrollTo(0, document.body.scrollHeight)")
    time.sleep(0.1)
    driver.execute_script("window.scrollTo(0, 0)")
    time.sleep(0.1)


def update_link_map(driver, link_map: dict[str, str]) -> None:
    for anchor in driver.find_elements(By.TAG_NAME, "a"):
        try:
            text = anchor.text.strip()
            href = anchor.get_attribute("href") or ""
            if text and href and len(text) > 5:
                link_map[text] = href
        except Exception:
            continue


def parse_current_list_page(driver, link_map: dict[str, str]) -> list[dict]:
    skip_labels = {
        "采购公告", "变更/二次公告", "成交候选人公示",
        "成交结果公告", "终止公告", "非招信息",
    }
    text_lines = driver.find_element(By.TAG_NAME, "body").text.split("\n")
    page_projects = []
    index = 0
    while index < len(text_lines):
        line = text_lines[index].strip()
        if is_yyyy_mm_dd(line):
            title = ""
            for offset in range(1, 5):
                if index + offset >= len(text_lines):
                    continue
                candidate = text_lines[index + offset].strip()
                if candidate and candidate not in skip_labels:
                    title = candidate
                    break
            if title:
                page_projects.append({
                    "publish_time": normalize_date(line),
                    "title": title,
                    "href": find_project_href(title, link_map),
                })
            index += 2
        else:
            index += 1
    return page_projects


def is_yyyy_mm_dd(value: str) -> bool:
    return bool(re.fullmatch(r"\d{4}-\d{2}-\d{2}", value.strip()))


def find_project_href(title: str, link_map: dict[str, str]) -> str:
    for link_title, href in link_map.items():
        if title[:15] in link_title or link_title in title:
            return href
    return ""


def click_next_page(driver) -> bool:
    before_text = ""
    try:
        before_text = driver.find_element(By.TAG_NAME, "body").text
    except Exception:
        pass
    for selector in [
        "//a[contains(text(),'下一页')]",
        "//a[text()='>']",
        "//a[text()='>>']",
        "//li[contains(@class,'next')]/a",
        "//a[contains(@class,'next')]",
        "//span[contains(text(),'下一页')]",
    ]:
        try:
            button = driver.find_element(By.XPATH, selector)
            if button.is_displayed() and button.is_enabled():
                button.click()
                print("  [OK] 翻页成功")
                wait_for_page_change(driver, before_text)
                return True
        except Exception:
            continue
    return False


def wait_for_page_change(driver, before_text: str, timeout: float = 4.0) -> None:
    if not before_text:
        time.sleep(0.2)
        return
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            current_text = driver.find_element(By.TAG_NAME, "body").text
            if current_text != before_text:
                return
        except Exception:
            return
        time.sleep(0.1)


def normalize_detail_for_common(detail: dict) -> dict:
    deadline = (
        detail.get("purchase_deadline")
        or detail.get("quote_deadline")
        or detail.get("signup_deadline")
        or ""
    )
    return {
        "project_name": detail.get("project_name", ""),
        "deadline": deadline,
        "contact_person": detail.get("contact_person", ""),
        "contact": detail.get("contact", ""),
        "materials": [
            normalize_material_record(material)
            for material in detail.get("materials", [])
        ],
    }


if __name__ == "__main__":
    import importlib.util

    export_spec = importlib.util.spec_from_file_location(
        "root_excel_export", ROOT / "excel_export.py"
    )
    if export_spec is None or export_spec.loader is None:
        raise ImportError("无法加载根目录 excel_export.py")
    export_module = importlib.util.module_from_spec(export_spec)
    export_spec.loader.exec_module(export_module)

    export_module.export_summary_excel(scrape())
