"""Shared Selenium and parsing helpers for procurement platform scrapers."""
from __future__ import annotations

import os
import re
import shutil
import tempfile
import time
from datetime import date
from urllib.parse import parse_qs, unquote, urljoin, urlparse

import requests
import urllib3
from selenium import webdriver
from selenium.common.exceptions import WebDriverException
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

DATE_FILTER = date(2026, 5, 15)

ENGINEERING_EXCLUDE_KEYWORDS = [
    "工程", "安装", "施工", "建设", "改造", "整改", "建筑", "土建",
    "装修", "装饰", "装潢", "拆除", "拆卸", "迁建", "迁改", "搬迁",
    "扩建", "新建", "改建", "修建", "改扩建", "加固", "防腐",
    "保温", "防水", "堵漏", "清淤", "疏浚", "平整", "硬化",
    "道路", "路面", "桥梁", "涵洞", "围墙", "管网", "管线",
    "线路改造", "电气安装", "弱电", "强电", "消防工程", "治理", "整治",
]

REPAIR_EXCLUDE_KEYWORDS = [
    "检修", "大修", "维修", "修理", "修复", "修缮", "维护", "抢修", "技改",
    "维保", "保养", "保修", "巡检", "点检", "消缺", "故障处理", "应急维修",
]

DETAIL_WORK_EXCLUDE_PHRASES = [
    "维修内容", "维修项目", "维修范围", "维修工程", "维修保养", "维修维保",
    "修理内容", "修理项目", "修理范围",
    "修复内容", "修复项目", "修复范围", "专项修复", "故障修复",
    "维护内容", "维护项目", "维护范围", "运行维护", "日常维护",
    "维保内容", "维保项目", "维保范围", "维护保养", "检维修",
    "检修内容", "检修项目", "检修范围", "大修项目", "抢修项目",
    "安装内容", "安装项目", "安装服务", "安装调试", "调试服务",
    "施工内容", "施工项目", "施工范围", "工程量", "工程内容",
    "服务内容", "服务项目", "服务范围", "技术服务", "劳务服务",
    "人工费", "工时费", "施工费", "维修费", "维护费", "检修费", "服务费",
]

SERVICE_EXCLUDE_KEYWORDS = [
    "咨询", "可行性", "研究报告", "报告编制", "设计", "勘察", "监理",
    "服务", "外委", "外包", "承包", "运营", "运维", "代维", "托管",
    "租赁", "租用", "出租", "代理", "招标代理", "造价", "劳务", "运输",
    "物流", "配送", "装卸", "吊装", "仓储", "保管",
    "绿化", "园林", "物业", "保洁", "清洁", "清扫", "餐饮", "食堂",
    "安保", "保安", "门卫", "会务", "会议", "广告", "宣传", "印刷", "出版",
    "法律", "律师", "财务", "税务", "税种", "纳税", "汇算", "财务决算", "评估", "资产评估", "审查", "审图",
    "认证", "检测服务", "检验服务", "校准服务", "校验服务", "计量检定",
    "测绘", "测量", "监测", "评价", "环评", "环保验收", "水土保持",
    "职业卫生", "安全评价", "安全评估", "保险", "培训", "测试服务",
    "试验服务", "审计", "技术服务", "清洗服务",
    "软件开发", "系统开发", "平台开发", "信息化建设", "网络安全服务",
    "数据治理", "系统集成",
]

EXCLUDE_KEYWORDS = [
    *ENGINEERING_EXCLUDE_KEYWORDS,
    *REPAIR_EXCLUDE_KEYWORDS,
    *SERVICE_EXCLUDE_KEYWORDS,
]

INCLUDE_KEYWORDS = [
    "物资", "备品", "配件", "零件", "五金", "耗材", "工具", "设备", "材料",
    "电气", "电缆", "电线", "电器", "管件", "阀门", "仪表", "仪器",
    "液压", "气动", "润滑", "轴承", "密封", "传感", "继电", "开关",
    "变压", "变频", "电机", "泵", "风机", "压缩", "螺栓", "螺母", "紧固件",
    "钢材", "焊材", "绝缘", "橡胶", "化工", "劳保", "安全防护",
    "防护用品", "灯具", "照明", "货物", "电池", "蓄电池", "电源",
    "模块", "控制器", "桥架", "线管", "水带", "执行机构", "围栏",
]

PROCUREMENT_INTENT_KEYWORDS = [
    "采购", "询价", "招标", "竞价", "比价", "谈判", "寻源",
]

NON_PROCUREMENT_NOTICE_KEYWORDS = [
    "变更公告", "中标公告", "中标公示", "成交公告", "成交结果",
    "候选人公示", "结果公告", "终止公告", "废标公告", "流标公告",
]

MATERIAL_STRONG_SIGNAL_KEYWORDS = [
    "物资", "备品", "备件", "配件", "零件", "材料", "耗材", "工器具", "工具",
    "设备", "货物", "电缆", "电线", "电机", "阀门", "泵", "钢材", "试剂",
    "药剂", "油", "滤芯", "轴承", "密封", "车辆", "货车", "仪器", "仪表",
    "管件", "电器", "电气", "灯具", "印章", "密闭门", "防爆门",
]

SUSPECT_MATERIAL_TITLE_PHRASES = [
    "检修备件", "检修材料", "检修物资", "检修配件",
    "维修备件", "维修材料", "维修物资", "维修配件",
    "维护备件", "维护材料", "维护物资", "维护配件",
    "大修备件", "大修材料", "大修物资", "大修配件",
    "保养备件", "保养材料", "保养物资", "保养配件",
    "监测材料", "广告材料", "安装材料", "工程材料", "修缮材料",
    "机加工维修配件",
]

HARD_NON_MATERIAL_TITLE_PHRASES = [
    "维修服务", "修理服务", "维保服务", "维护服务", "运维服务", "检修服务",
    "保养服务", "清洗服务", "检测服务", "检验服务", "校准服务", "校验服务",
    "技术服务", "劳务服务", "咨询服务", "设计服务", "监理服务",
    "租赁服务", "运输服务", "物流服务", "配送服务", "装卸服务", "吊装服务",
    "外委检修", "外委维修", "外委维护", "委托项目", "监测委托", "检测委托",
    "备案服务", "预案备案", "报告编制", "可行性研究", "招标代理",
    "运营维护", "运行维护", "维护保养", "维修保养",
    "EPC", "epc", "制安", "施工服务", "安装服务", "安装调试",
]

STANDARD_FIELDS = [
    "project_seq",
    "material_seq",
    "platform_no",
    "platform_name",
    "project_name",
    "publish_time",
    "deadline",
    "contact",
    "material_name",
    "spec",
    "quantity",
    "unit",
    "remark",
    "detail_url",
]

MATERIAL_FIELD_ALIASES = [
    "序号",
    "产品描述",
    "物资名称",
    "货物名称",
    "设备名称",
    "材料名称",
    "产品名称",
    "采购数量",
    "需求数量",
    "预估数量",
    "税率",
    "交付时间",
    "交货时间",
    "交货地点",
    "采购需求单位",
    "行项目备注",
    "计量单位",
    "单位",
    "备注",
]

WATERMARK_CHARS = "国家电投电子商务平台"

DATE_PATTERNS = [
    re.compile(r"(20\d{2})[-/.年](\d{1,2})[-/.月](\d{1,2})日?"),
    re.compile(r"(\d{1,2})[-/.月](\d{1,2})日?"),
]

FULL_DATE_PATTERN = re.compile(r"(20\d{2})[-/.年](\d{1,2})[-/.月](\d{1,2})日?")


def create_driver():
    """Create an Edge webdriver with stable defaults."""
    last_exc = None
    for attempt in range(2):
        options = webdriver.EdgeOptions()
        options.add_argument("--disable-blink-features=AutomationControlled")
        options.add_argument("--ignore-certificate-errors")
        options.add_argument("--start-maximized")
        options.add_argument("--remote-debugging-port=0")
        profile_dir = tempfile.mkdtemp(prefix="scraper_edge_")
        options.add_argument(f"--user-data-dir={profile_dir}")
        try:
            driver = webdriver.Edge(options=options)
            driver._scraper_profile_dir = profile_dir
            return driver
        except Exception as exc:
            last_exc = exc
            shutil.rmtree(profile_dir, ignore_errors=True)
            if attempt == 0:
                time.sleep(2)
    raise last_exc


def wait_ready(driver, timeout: int = 20) -> None:
    WebDriverWait(driver, timeout).until(
        lambda d: d.execute_script("return document.readyState") == "complete")
    time.sleep(1)


def safe_text(value) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def clean_header(value) -> str:
    """Normalize table headers while preserving their original meaning."""
    return safe_text(value).replace(" ", "")


def canonical_material_header(value) -> str:
    """Collapse PDF watermark-polluted material headers to known names."""
    header = clean_header(value).replace("*", "").replace("★", "")
    for alias in MATERIAL_FIELD_ALIASES:
        if alias in header:
            return alias
    return header


def clean_material_value(value) -> str:
    """Conservatively clean isolated PDF watermark chars from material values."""
    text = safe_text(value).replace("\n", " ")
    if not text:
        return ""
    chars = re.escape(WATERMARK_CHARS)
    text = re.sub(rf"(?<![\u4e00-\u9fa5A-Za-z0-9])[{chars}](?=\s)", "", text)
    text = re.sub(rf"(?<=\s)[{chars}](?![\u4e00-\u9fa5A-Za-z0-9])", "", text)
    text = re.sub(r"\s+", " ", text)
    text = re.sub(r"(?<=[\u4e00-\u9fa5])\s+(?=[\u4e00-\u9fa5])", "", text)
    for old, new in {
        "电投动": "电动",
        "电 投 ": "",
        "家 国 ": "",
    }.items():
        text = text.replace(old, new)
    code_chars = r"A-Za-z0-9|/_.+-"
    chars = re.escape(WATERMARK_CHARS)
    text = re.sub(rf"(?<=[{code_chars}])平台(?=[{code_chars}])", "", text)
    text = re.sub(rf"(?<=[{code_chars}])平台(?=\s*[{code_chars}])", "", text)
    text = re.sub(rf"(?<=[{code_chars}]\s)平台(?=[{code_chars}])", "", text)
    text = re.sub(rf"(?<=[{code_chars}])[{chars}](?=[{code_chars}])", "", text)
    text = re.sub(rf"(?<=[{code_chars}])[{chars}](?=\s*[{code_chars}])", "", text)
    text = re.sub(rf"(?<=[{code_chars}]\s)[{chars}](?=[{code_chars}])", "", text)
    return re.sub(r"\s+", " ", text).strip()


def normalize_date(value: str) -> str:
    text = safe_text(value)
    if not text:
        return ""
    for pattern in DATE_PATTERNS:
        match = pattern.search(text)
        if not match:
            continue
        parts = match.groups()
        if len(parts) == 3:
            year, month, day = parts
        else:
            year, month, day = "2026", parts[0], parts[1]
        try:
            return f"{int(year):04d}-{int(month):02d}-{int(day):02d}"
        except ValueError:
            return ""
    return ""


def extract_full_date(value: str) -> str:
    """Extract only explicit year-month-day dates, used for publish time."""
    text = safe_text(value)
    match = FULL_DATE_PATTERN.search(text)
    if not match:
        return ""
    try:
        year, month, day = match.groups()
        return f"{int(year):04d}-{int(month):02d}-{int(day):02d}"
    except ValueError:
        return ""


def date_in_range(value: str, date_filter: date = DATE_FILTER) -> bool:
    normalized = normalize_date(value)
    if not normalized:
        return False
    try:
        y, m, d = map(int, normalized.split("-"))
        return date(y, m, d) >= date_filter
    except ValueError:
        return False


def parse_date_filter(value: str | date | None = None,
                      default: date = DATE_FILTER) -> date:
    """Parse a CLI or scraper date filter into a date object."""
    if isinstance(value, date):
        return value
    text = safe_text(value)
    if not text:
        return default
    normalized = normalize_date(text)
    if not normalized:
        raise ValueError(f"日期格式不正确: {value}，请使用 YYYY-MM-DD")
    try:
        year, month, day = map(int, normalized.split("-"))
        return date(year, month, day)
    except ValueError as exc:
        raise ValueError(f"日期格式不正确: {value}，请使用 YYYY-MM-DD") from exc


def click_first(driver, xpaths: list[str], desc: str, timeout: int = 8) -> bool:
    for xpath in xpaths:
        try:
            element = WebDriverWait(driver, timeout).until(
                EC.element_to_be_clickable((By.XPATH, xpath)))
            driver.execute_script(
                "arguments[0].scrollIntoView({block: 'center'});", element)
            time.sleep(0.5)
            element.click()
            print(f"[OK] {desc}")
            wait_ready(driver)
            return True
        except Exception:
            continue
    print(f"[WARN] 未能点击: {desc}")
    return False


def collect_links_with_dates(driver, base_url: str) -> list[dict]:
    """Collect visible anchors and infer publish dates from surrounding text."""
    projects = []
    seen = set()
    anchors = driver.find_elements(By.TAG_NAME, "a")
    for anchor in anchors:
        try:
            title = safe_text(anchor.text or anchor.get_attribute("title"))
            href = anchor.get_attribute("href") or ""
            if not title or len(title) < 6 or not href:
                continue
            if title in {"更多", "首页", "上一页", "下一页", "详情"}:
                continue
            context = safe_text(anchor.find_element(By.XPATH, "./..").text)
            publish_time = extract_full_date(context)
            if not publish_time:
                try:
                    context = safe_text(
                        anchor.find_element(By.XPATH, "./../..").text)
                    publish_time = extract_full_date(context)
                except Exception:
                    publish_time = ""
            if not publish_time:
                publish_time = extract_full_date(title)
            key = (title, href)
            if key in seen:
                continue
            seen.add(key)
            projects.append({
                "title": title,
                "publish_time": publish_time,
                "href": urljoin(base_url, href),
            })
        except Exception:
            continue
    return projects


def collect_projects_from_body(driver, base_url: str) -> list[dict]:
    """Fallback parser for list pages where dates are rendered as text rows."""
    link_map = {}
    for anchor in driver.find_elements(By.TAG_NAME, "a"):
        try:
            title = safe_text(anchor.text or anchor.get_attribute("title"))
            href = anchor.get_attribute("href") or ""
            if title and href:
                link_map[title] = urljoin(base_url, href)
        except Exception:
            continue

    skip_labels = {
        "采购公告", "招标公告", "变更公告", "计划公告", "中标公示", "中标公告",
        "成交公告", "其他公告", "全部", "货物", "工程", "服务", "首页",
    }
    lines = [
        safe_text(line)
        for line in driver.find_element(By.TAG_NAME, "body").text.splitlines()
        if safe_text(line)
    ]
    projects = []
    seen = set()
    for index, line in enumerate(lines):
        publish_time = extract_full_date(line)
        if not publish_time:
            continue

        title = ""
        # Common layouts put the title immediately before or after date/region.
        candidate_indexes = list(range(index - 4, index)) + list(range(index + 1, index + 5))
        for candidate_index in candidate_indexes:
            if candidate_index < 0 or candidate_index >= len(lines):
                continue
            candidate = lines[candidate_index]
            if candidate in skip_labels or extract_full_date(candidate):
                continue
            if len(candidate) < 6:
                continue
            if any(nav in candidate for nav in [
                "当前位置", "请输入", "客服电话", "已选条件", "下一页",
                "尾页", "跳转至", "确定", "当前页",
            ]):
                continue
            title = candidate
            break
        if not title:
            continue

        href = ""
        for link_title, link_href in link_map.items():
            if title in link_title or link_title in title or title[:20] in link_title:
                href = link_href
                break
        if not href:
            continue
        key = (title, href)
        if key in seen:
            continue
        seen.add(key)
        projects.append({
            "title": title,
            "publish_time": publish_time,
            "href": href,
        })
    return projects


def click_next_page(driver) -> bool:
    before_text = ""
    try:
        before_text = safe_text(driver.find_element(By.TAG_NAME, "body").text)
    except Exception:
        pass
    xpaths = [
        "//a[contains(normalize-space(.), '下一页') and not(contains(@class, 'disabled'))]",
        "//button[contains(normalize-space(.), '下一页') and not(@disabled)]",
        "//li[contains(@class, 'next') and not(contains(@class, 'disabled'))]//a",
        "//a[contains(@class, 'next') and not(contains(@class, 'disabled'))]",
        "//a[normalize-space(.)='>' and not(contains(@class, 'disabled'))]",
        "//a[normalize-space(.)='>>' and not(contains(@class, 'disabled'))]",
        "//span[contains(normalize-space(.), '下一页') and not(contains(@class, 'disabled'))]",
    ]
    for xpath in xpaths:
        try:
            button = driver.find_element(By.XPATH, xpath)
            if not button.is_displayed() or not button.is_enabled():
                continue
            class_name = (button.get_attribute("class") or "").lower()
            aria_disabled = (button.get_attribute("aria-disabled") or "").lower()
            if "disabled" in class_name or aria_disabled == "true":
                continue
            driver.execute_script(
                "arguments[0].scrollIntoView({block: 'center'});", button)
            time.sleep(0.5)
            button.click()
            wait_ready(driver, timeout=10)
            wait_for_body_change(driver, before_text)
            return True
        except Exception:
            continue
    return False


def wait_for_body_change(driver, before_text: str, timeout: float = 5.0) -> None:
    if not before_text:
        time.sleep(0.5)
        return
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            current_text = safe_text(driver.find_element(By.TAG_NAME, "body").text)
            if current_text and current_text != before_text:
                return
        except Exception:
            return
        time.sleep(0.2)


def is_excluded_project_title(title: str) -> bool:
    """Return True when a project title is clearly engineering/service/result."""
    text = safe_text(title)
    if not text:
        return True
    if any(keyword in text for keyword in NON_PROCUREMENT_NOTICE_KEYWORDS):
        return True
    return is_obvious_non_material(text)


def is_material_candidate_title(title: str) -> bool:
    """Exclude clear engineering/service notices; keep candidates for detail check."""
    return not is_excluded_project_title(title)


def has_procurement_intent(text: str) -> bool:
    return any(keyword in text for keyword in PROCUREMENT_INTENT_KEYWORDS)


def has_strong_material_signal(text: str) -> bool:
    return any(keyword in text for keyword in MATERIAL_STRONG_SIGNAL_KEYWORDS)


def has_suspect_material_signal(text: str) -> bool:
    if any(phrase in text for phrase in SUSPECT_MATERIAL_TITLE_PHRASES):
        return True
    if has_strong_material_signal(text) and any(keyword in text for keyword in REPAIR_EXCLUDE_KEYWORDS):
        return True
    return has_procurement_intent(text) and has_strong_material_signal(text)


def is_obvious_non_material(text: str) -> bool:
    text = safe_text(text)
    if not text:
        return False
    suspect_material = has_suspect_material_signal(text)
    if any(phrase in text for phrase in HARD_NON_MATERIAL_TITLE_PHRASES):
        return True
    if "服务" in text and "服务器" not in text:
        return True
    explicit_service_keywords = [
        "咨询", "可行性", "研究报告", "设计", "勘察", "监理", "外委", "外包",
        "承包", "运营", "运维", "代维", "托管", "租赁", "租用", "出租",
        "代理", "造价", "劳务", "运输", "物流", "配送", "装卸", "吊装",
        "仓储", "保管", "绿化", "园林", "物业", "保洁", "清洁", "清扫",
        "餐饮", "食堂", "安保", "保安", "门卫", "会务", "会议", "法律",
        "律师", "财务", "税务", "税种", "纳税", "汇算", "财务决算", "评估", "审查", "审图", "认证", "测绘",
        "测量", "评价", "环评", "环保验收", "水土保持", "职业卫生",
        "安全评价", "安全评估", "保险", "培训", "审计", "软件开发",
        "系统开发", "平台开发", "信息化建设", "网络安全服务", "数据治理",
        "系统集成",
    ]
    if any(keyword in text for keyword in explicit_service_keywords):
        return True
    if any(keyword in text for keyword in REPAIR_EXCLUDE_KEYWORDS):
        return not suspect_material
    if any(keyword in text for keyword in ENGINEERING_EXCLUDE_KEYWORDS):
        return not suspect_material
    return False


def is_probably_material(text: str) -> bool:
    if is_obvious_non_material(text):
        return False
    return any(keyword in text for keyword in INCLUDE_KEYWORDS)


def is_material_title(title: str) -> bool:
    """Backward-compatible alias for the unified candidate-title rule."""
    return is_material_candidate_title(title)


def is_procurement_material_title(title: str) -> bool:
    """Backward-compatible alias for the unified candidate-title rule."""
    return is_material_candidate_title(title)


def filter_material_projects(
    projects: list[dict],
    date_filter: date = DATE_FILTER,
    platform_name: str = "",
) -> list[dict]:
    """Filter projects by publish date and project title only."""
    date_text = date_filter.isoformat()
    filtered = [
        project for project in projects
        if date_in_range(project.get("publish_time", ""), date_filter)
    ]
    prefix = f"[{platform_name}] " if platform_name else ""
    print(f"{prefix}日期筛选后（>= {date_text}）: {len(filtered)} 个")

    material_projects = []
    seen = set()
    for project in filtered:
        title = project.get("title", "")
        key = project.get("href") or title
        if key in seen:
            continue
        seen.add(key)
        if is_material_candidate_title(title):
            material_projects.append(project)
        else:
            print(f"  [SKIP] 排除: {title[:50]}")

    print(f"\n{prefix}[OK] 物资类项目: {len(material_projects)} 个")
    for index, project in enumerate(material_projects, 1):
        href = project.get("href") or ""
        print(f"  {index}. [{project.get('publish_time', '')}] {title_for_log(project)}")
        print(f"     href: {href[:70] if href else '[ERR] 无'}")
    return material_projects


def title_for_log(project: dict) -> str:
    return str(project.get("title", ""))[:55]


def has_material_keyword(text: str) -> bool:
    return is_probably_material(text)


def is_non_material_detail_name(text: str) -> bool:
    """Conservative row-level filter; avoid title-level false positives."""
    text = str(text or "").strip()
    if not text:
        return False
    compact = re.sub(r"\s+", "", text)
    if len(compact) <= 2 and compact.isdigit():
        return True
    strong_phrases = [
        "维修服务", "修理服务", "维保服务", "运维服务",
        "维护服务", "检修服务", "保养服务", "清洗服务", "技术服务",
        "专项修复", "墙面修缮", "修缮项目", "修复项目",
        "安装服务", "安装调试", "劳务服务", "施工服务",
    ]
    if any(phrase in text for phrase in strong_phrases):
        return True
    if "服务" in text and "服务器" not in text:
        return True
    if has_suspect_material_signal(text):
        return False
    return any(keyword in text for keyword in REPAIR_EXCLUDE_KEYWORDS)


def material_detail_filter_text(material: dict) -> str:
    """Join normalized detail fields so repair/service rows can be excluded."""
    normalized = normalize_material_record(material)
    parts = [
        normalized.get("material_name", ""),
        normalized.get("spec", ""),
        normalized.get("remark", ""),
    ]
    fields = normalized.get("material_fields") or {}
    if isinstance(fields, dict):
        for key, value in fields.items():
            header = clean_header(key)
            text = safe_text(value)
            if not header or not text:
                continue
            parts.append(f"{header}:{text}")
    return safe_text(" ".join(parts))


def is_non_material_detail_record(material: dict) -> bool:
    """Exclude rows whose detail context is repair/maintenance/project work."""
    if not isinstance(material, dict):
        return True
    normalized = normalize_material_record(material)
    name = safe_text(normalized.get("material_name", ""))
    if is_non_material_detail_name(name):
        return True

    text = material_detail_filter_text(material)
    if not text:
        return False
    if any(phrase in text for phrase in DETAIL_WORK_EXCLUDE_PHRASES):
        return not has_suspect_material_signal(text)
    if any(keyword in text for keyword in [
        "检维修", "维修保养", "维护保养", "安装调试", "运行维护",
        "巡检维护", "故障处理", "消缺处理",
    ]):
        return not has_suspect_material_signal(text)
    return False


def is_valid_material_detail(material: dict) -> bool:
    """Return True only for real material rows, not placeholders or services."""
    normalized = normalize_material_record(material)
    name = safe_text(normalized.get("material_name", ""))
    if not name:
        return False
    if any(marker in name for marker in ["无表格", "无明细", "请查看", "PDF无表格"]):
        return False
    if is_non_material_detail_record(material):
        return False
    if not any(safe_text(normalized.get(field, "")) for field in ["spec", "quantity", "unit", "remark"]):
        fields = normalized.get("material_fields") or {}
        meaningful_fields = [
            value for key, value in fields.items()
            if safe_text(value) and clean_header(key) not in {"序号", "编号", "行号", "物资序号"}
        ]
        if not meaningful_fields:
            return False
    return True


def filter_material_detail_rows(materials: list[dict] | None) -> list[dict]:
    """Apply the same engineering/service row filter to material detail rows."""
    if not materials:
        return []
    filtered = []
    for material in materials:
        if not isinstance(material, dict):
            continue
        if is_valid_material_detail(material):
            filtered.append(dict(material))
    return filtered


def has_confirmed_material_detail(detail: dict) -> bool:
    """A project is writable only when detail contains real material rows."""
    if not isinstance(detail, dict):
        return False
    return bool(filter_material_detail_rows(detail.get("materials") or []))


def material_name_for_audit(material: dict) -> str:
    normalized = normalize_material_record(material)
    name = safe_text(normalized.get("material_name", ""))
    if name:
        return name
    fields = normalized.get("material_fields") or {}
    if isinstance(fields, dict):
        for value in fields.values():
            text = safe_text(value)
            if text:
                return text
    return ""


def build_raw_audit_record(platform_no: int, platform_name: str,
                           project: dict, detail: dict | None = None) -> dict:
    """Build a non-dropping audit row for raw-vs-filtered comparison."""
    detail = detail or {}
    raw_materials = detail.get("materials") or []
    valid_materials = filter_material_detail_rows(raw_materials)
    title = project.get("title") or detail.get("project_name", "")
    title_passed = is_material_candidate_title(title)
    reasons = []
    if not title_passed:
        reasons.append("标题命中工程/服务/结果类排除")
    if raw_materials and not valid_materials:
        reasons.append("详情明细均被工程/服务/修复维护规则排除")
    if not raw_materials:
        reasons.append("详情未提取到明细")
    if valid_materials:
        reasons.append("详情存在有效物资明细")
    sample_names = [
        material_name_for_audit(material)
        for material in (valid_materials or raw_materials)[:5]
    ]
    sample_names = [name for name in sample_names if name]
    return {
        "platform_no": platform_no,
        "platform_name": platform_name,
        "title": title,
        "publish_time": normalize_date(project.get("publish_time", "")),
        "detail_url": project.get("href", ""),
        "title_filter_passed": "是" if title_passed else "否",
        "detail_has_material": "是" if valid_materials else "否",
        "filter_reason": "；".join(reasons),
        "raw_material_count": len(raw_materials),
        "valid_material_count": len(valid_materials),
        "sample_material_names": "；".join(sample_names),
    }


def extract_deadline(text: str) -> str:
    patterns = [
        r"(?:截止时间|报价截止时间|报名截止时间|响应文件递交截止时间|投标截止时间|开标时间)"
        r"[：:\s]*(20\d{2}[-/.年]\d{1,2}[-/.月]\d{1,2}日?\s*\d{0,2}:?\d{0,2}:?\d{0,2})",
        r"(20\d{2}[-/.年]\d{1,2}[-/.月]\d{1,2}日?\s*\d{1,2}:\d{1,2}(?::\d{1,2})?)"
    ]
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            return safe_text(match.group(1))
    return ""


def extract_contact(text: str) -> str:
    contact_parts = []
    phone_match = re.search(
        r"((?:1[3-9]\d{9})|(?:0\d{2,3}-?\d{7,8})|(?:\d{3,4}-\d{7,8}))",
        text,
    )
    if phone_match:
        contact_parts.append(phone_match.group(1))
    name_match = re.search(r"(?:联系人|采购联系人|招标联系人)[：:\s]*([\u4e00-\u9fa5A-Za-z]{2,8})", text)
    if name_match:
        contact_parts.insert(0, name_match.group(1))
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
    for pattern in [r"项目名称[：:\s]*(.+?)(?:\s{2,}|$)", r"采购项目名称[：:\s]*(.+?)(?:\s{2,}|$)"]:
        match = re.search(pattern, body_text)
        if match:
            return safe_text(match.group(1))
    return fallback


def parse_html_material_tables(driver) -> list[dict]:
    materials = []
    for table in driver.find_elements(By.TAG_NAME, "table"):
        try:
            rows = table.find_elements(By.TAG_NAME, "tr")
            if len(rows) < 2:
                continue
            header_cells = rows[0].find_elements(By.XPATH, "./th|./td")
            headers = [clean_header(cell.text) for cell in header_cells]
            header_text = "|".join(headers)
            if not any(key in header_text for key in ["物资", "货物", "设备", "材料", "名称", "型号", "规格", "数量"]):
                continue
            for row in rows[1:]:
                cells = row.find_elements(By.XPATH, "./td|./th")
                values = [safe_text(cell.text) for cell in cells]
                if not any(values):
                    continue
                if values[0] in {"说明", "备注"} and len(values) <= 2:
                    continue
                materials.append(map_material_columns(headers, values))
        except Exception:
            continue
    return [item for item in materials if any(item.values())]


def map_material_columns(headers: list[str], values: list[str]) -> dict:
    result = {
        "material_name": "",
        "spec": "",
        "quantity": "",
        "unit": "",
        "remark": "",
        "material_fields": {},
    }
    for index, header in enumerate(headers):
        value = values[index] if index < len(values) else ""
        h = clean_header(header)
        if not value:
            continue
        if h:
            result["material_fields"][h] = value
        if any(k in h for k in ["所属设备", "型号", "规格", "型号规格", "规格型号", "材质"]):
            if result["spec"]:
                result["spec"] += f"；{h}:{value}"
            else:
                result["spec"] = value
        elif any(k in h for k in [
            "物资名称", "货物名称", "设备名称", "材料名称", "标的物名称",
            "产品描述", "品名", "名称",
        ]):
            result["material_name"] = value
        elif any(k in h for k in ["单块", "理论重量", "重量"]):
            extra = f"{h}:{value}"
            result["remark"] = f"{result['remark']}；{extra}" if result["remark"] else extra
        elif any(k in h for k in ["型号", "规格", "型号规格", "规格型号"]):
            result["spec"] = value
        elif any(k in h for k in ["数量", "采购数量", "拟定量", "需求数量"]):
            result["quantity"] = value
        elif any(k in h for k in ["单位", "计量单位"]):
            result["unit"] = value
        elif "备注" in h:
            result["remark"] = value
    if not result["material_name"] and values:
        result["material_name"] = values[0]
    return result


def normalize_material_record(material: dict) -> dict:
    """Normalize a raw material row while preserving original table fields."""
    normalized = {
        "material_name": "",
        "spec": "",
        "quantity": "",
        "unit": "",
        "remark": "",
        "material_fields": {},
    }
    if not isinstance(material, dict):
        return normalized

    if isinstance(material.get("material_fields"), dict):
        for field in ["material_name", "spec", "quantity", "unit", "remark"]:
            value = material.get(field, "")
            normalized[field] = clean_material_value(value)
        normalized["material_fields"] = {
            canonical_material_header(key): clean_material_value(value)
            for key, value in material["material_fields"].items()
            if canonical_material_header(key) and clean_material_value(value)
        }
        return normalized

    for key, value in material.items():
        header = canonical_material_header(key)
        text = clean_material_value(value)
        if not header or not text:
            continue
        normalized["material_fields"][header] = text
        bucket = classify_material_field(header)
        if bucket == "material_name" and not normalized["material_name"]:
            normalized["material_name"] = text
        elif bucket == "spec":
            append_material_field(normalized, "spec", text)
        elif bucket == "quantity" and not normalized["quantity"]:
            normalized["quantity"] = text
        elif bucket == "unit" and not normalized["unit"]:
            normalized["unit"] = text
        elif bucket == "remark":
            append_material_field(normalized, "remark", text)

    if not normalized["material_name"]:
        for value in material.values():
            text = clean_material_value(value)
            if text and not re.fullmatch(r"\d{1,4}", text):
                normalized["material_name"] = text
                break
    return normalized


def classify_material_field(header: str) -> str:
    h = clean_header(header).replace("*", "").replace("★", "")
    if any(key in h for key in [
        "产品描述", "物资名称", "货物名称", "设备名称", "材料名称",
        "产品名称", "品名", "标的物", "名称",
    ]):
        return "material_name"
    if any(key in h for key in [
        "所属设备", "型号", "规格", "型号规格", "规格型号", "材质",
        "品牌", "厂家", "生产厂家", "制造商", "技术", "参数",
    ]):
        return "spec"
    if any(key in h for key in ["采购数量", "数量", "需求数量", "拟定量", "预估数量"]):
        return "quantity"
    if h in {"计量单位", "单位"}:
        return "unit"
    if "备注" in h:
        return "remark"
    return "extra"


def append_material_field(item: dict, field: str, value: str) -> None:
    if not value or value in item[field]:
        return
    item[field] = f"{item[field]}；{value}" if item[field] else value


def find_pdf_urls(driver) -> list[str]:
    urls: list[str] = []
    seen = set()

    def add_url(value: str, label: str = "") -> None:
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
        if (
            ".pdf" in lower
            or any(key.lower() in lower for key in [
                "openFileById", "downLoadFile", "downloadFile",
                "cgUploadController.do", "download",
            ])
        ):
            if "手册" in label or "使用" in label:
                return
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
            value = element.get_attribute(attr) or ""
            text = safe_text(element.text or element.get_attribute("title"))
            add_url(value, text)
    return urls


def find_pdf_url(driver) -> str:
    urls = find_pdf_urls(driver)
    return urls[0] if urls else ""


def parse_pdf_materials(driver) -> list[dict]:
    pdf_urls = find_pdf_urls(driver)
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
            response = requests.get(pdf_url, cookies=cookies, timeout=30, verify=False)
            response.raise_for_status()
        except Exception as exc:
            print(f"    [WARN] PDF 下载失败: {exc}")
            continue
        if len(response.content) < 500 or not response.content.lstrip().startswith(b"%PDF"):
            print(f"    [WARN] 下载内容不是 PDF，跳过: {pdf_url}")
            continue

        fd, tmp_path = tempfile.mkstemp(suffix=".pdf")
        os.close(fd)
        materials = []
        try:
            with open(tmp_path, "wb") as file:
                file.write(response.content)
            last_headers = []
            with pdfplumber.open(tmp_path) as pdf:
                for page in pdf.pages:
                    for table in page.extract_tables() or []:
                        if not table or len(table) < 2:
                            continue
                        headers = [clean_header(cell) for cell in table[0]]
                        header_text = "|".join(headers)
                        has_header = any(k in header_text for k in [
                            "物资", "货物", "设备", "材料", "产品描述", "标的物",
                            "品名", "规格", "型号", "数量", "计量单位",
                        ])
                        if has_header:
                            last_headers = headers
                            data_rows = table[1:]
                        elif last_headers and _looks_like_continued_table_row(table[0]):
                            headers = last_headers
                            data_rows = table
                        else:
                            continue

                        for row in data_rows:
                            values = [safe_text(cell) for cell in row]
                            if not _looks_like_material_values(values):
                                continue
                            item = map_material_columns(headers, values)
                            if item.get("material_name") or item.get("quantity"):
                                materials.append(item)
            print(f"    [PDF] 附件{index} 提取物资表 {len(materials)} 行")
            all_materials.extend(materials)
        finally:
            try:
                os.unlink(tmp_path)
            except OSError:
                pass
    return dedupe_materials(all_materials)


def _looks_like_continued_table_row(row: list) -> bool:
    values = [safe_text(cell) for cell in row]
    return bool(values) and (values[0].isdigit() or values[0] == "")


def _looks_like_material_values(values: list[str]) -> bool:
    if not values:
        return False
    if values[0] and not values[0].isdigit():
        # Summary tables sometimes start directly with one row; keep them if
        # they contain quantity/spec columns, but skip paragraph-like rows.
        return any(value for value in values[1:4])
    return any(value for value in values[1:])


def extract_detail(driver, fallback_title: str = "") -> dict:
    wait_ready(driver)
    body_text = safe_text(driver.find_element(By.TAG_NAME, "body").text)
    html_materials = parse_html_material_tables(driver)
    pdf_materials = parse_pdf_materials(driver)
    materials = dedupe_materials(html_materials + pdf_materials)
    return {
        "project_name": extract_project_name(driver, fallback_title),
        "deadline": extract_deadline(body_text),
        "contact": extract_contact(body_text),
        "materials": materials,
        "body_text": body_text,
    }


def material_identity(material: dict) -> tuple[str, ...]:
    fields = material.get("material_fields") or {}
    if not isinstance(fields, dict):
        fields = {}
    core = [
        material.get("material_name", ""),
        material.get("spec", ""),
        material.get("quantity", ""),
        material.get("unit", ""),
    ]
    if not any(core):
        core = [fields.get(key, "") for key in ["物资名称", "产品描述", "名称", "规格", "数量", "单位"]]
    return tuple(safe_text(value) for value in core if safe_text(value))


def dedupe_materials(materials: list[dict]) -> list[dict]:
    deduped = []
    seen = set()
    for material in materials:
        if not isinstance(material, dict):
            continue
        key = material_identity(material)
        if key and key in seen:
            continue
        if key:
            seen.add(key)
        deduped.append(material)
    return deduped


def first_material_seq(material: dict, fallback: int) -> str:
    project_seq = safe_text(material.get("project_seq", ""))
    if project_seq:
        return project_seq
    for key in ["material_seq", "raw_seq", "序号", "编号", "物资序号"]:
        value = safe_text(material.get(key, ""))
        if value:
            return value
    fields = material.get("material_fields") or {}
    if isinstance(fields, dict):
        for key in ["物资序号", "序号", "编号", "行号"]:
            value = safe_text(fields.get(key, ""))
            if value:
                return value
    return str(fallback)


def build_rows(platform_no: int, platform_name: str, project: dict,
               detail: dict, project_seq: int | str | None = None) -> list[dict]:
    materials = filter_material_detail_rows(detail.get("materials") or [])
    rows = []
    seq = project_seq or project.get("project_seq") or detail.get("project_seq", "")
    for index, material in enumerate(materials, 1):
        normalized_material = normalize_material_record(material)
        material_seq = first_material_seq(material, index)
        material_fields = dict(normalized_material.get("material_fields", {}) or {})
        if material_seq and "物资序号" not in material_fields:
            material_fields["物资序号"] = material_seq
        row = {
            "project_seq": seq,
            "material_seq": material_seq,
            "platform_no": platform_no,
            "platform_name": platform_name,
            "project_name": detail.get("project_name") or project.get("title", ""),
            "publish_time": normalize_date(project.get("publish_time", "")),
            "deadline": detail.get("deadline", ""),
            "contact_person": detail.get("contact_person", ""),
            "contact": detail.get("contact", ""),
            "material_name": normalized_material.get("material_name", ""),
            "spec": normalized_material.get("spec", ""),
            "quantity": normalized_material.get("quantity", ""),
            "unit": normalized_material.get("unit", ""),
            "remark": normalized_material.get("remark", ""),
            "detail_url": project.get("href", ""),
            "material_fields": material_fields,
        }
        rows.append(row)
    return rows


def close_driver(driver) -> None:
    profile_dir = getattr(driver, "_scraper_profile_dir", "")
    try:
        driver.quit()
    except WebDriverException:
        pass
    if profile_dir:
        shutil.rmtree(profile_dir, ignore_errors=True)
