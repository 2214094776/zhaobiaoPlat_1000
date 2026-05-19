"""Unified Excel export for all procurement platforms."""
from __future__ import annotations

import os
import re
from collections import defaultdict
from typing import Iterable

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


SHEET_NAMES = {
    1: "1大唐电子商务平台",
    2: "2黔招云平台",
    3: "3国家电投平台项目",
    4: "4陕投电子招标平台",
    5: "5铁建汇平台",
    6: "6冀中能源平台",
    7: "7中国有色平台项目",
}

PROJECT_HEADERS = [
    ("project_seq", "项目序号"),
    ("platform_no", "平台编号"),
    ("platform_name", "平台名称"),
    ("project_name", "项目名称"),
    ("publish_time", "发布时间"),
    ("deadline", "截止时间"),
    ("contact_person", "联系人"),
    ("contact", "联系方式"),
]

DETAIL_URL_HEADER = ("detail_url", "详情链接")

FALLBACK_MATERIAL_HEADERS = [
    ("material_seq", "物资序号"),
    ("material_name", "物资名称"),
    ("spec", "型号规格"),
    ("quantity", "数量"),
    ("unit", "单位"),
    ("remark", "备注"),
]

PLATFORM1_HEADERS = [
    "项目序号",
    "项目名称",
    "采购单编号",
    "采购单位",
    "报价截止时间",
    "联系方式",
    "物资序号",
    "物资名称",
    "型号规格",
    "数量",
    "单位",
    "需用日期",
    "交货地点",
    "备注",
    "详情链接",
]

PLATFORM2_HEADERS = [
    "项目序号",
    "项目名称",
    "招标编号",
    "招标单位",
    "投标截止时间",
    "联系人",
    "联系电话",
    "物资序号",
    "物资名称",
    "型号规格",
    "数量",
    "单位",
    "备注",
    "来源(公告/附件)",
    "公告PDF链接",
    "附件名称",
]

PLATFORM4_HEADERS = [
    "项目序号",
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

PLATFORM5_HEADERS = [
    "项目序号",
    "项目名称",
    "开始时间",
    "截止时间",
    "联系人",
    "组织机构",
    "物资序号",
    "包件号",
    "材料名称",
    "规格型号",
    "单位",
    "数量",
    "时间要求",
    "收货地址",
    "备注",
    "列表标题",
    "列表日期",
    "详情页链接",
]

FIELD_ORDER = [
    "project_seq",
    "material_seq",
    "platform_no",
    "platform_name",
    "project_name",
    "publish_time",
    "deadline",
    "contact_person",
    "contact",
    "material_name",
    "spec",
    "quantity",
    "unit",
    "remark",
    "detail_url",
]

REQUIRED_FIELDS = set(FIELD_ORDER)

EXPORT_EXCLUDED_MATERIAL_HEADERS = {
    "来源页码",
    "来源页面",
    "来源表格",
    "页面验证",
}


def normalize_row(row: dict) -> dict:
    """Return a row with project fields plus dynamic material fields."""
    normalized = {}
    for field in FIELD_ORDER:
        value = row.get(field, "")
        normalized[field] = "" if value is None else str(value).strip()
    if not normalized["contact_person"]:
        normalized["contact_person"] = infer_contact_person(
            normalized.get("contact", ""))
    material_fields = row.get("material_fields") or {}
    if not isinstance(material_fields, dict):
        material_fields = {}
    normalized["material_fields"] = {
        str(key).strip(): "" if value is None else str(value).strip()
        for key, value in material_fields.items()
        if str(key).strip() and str(key).strip() not in EXPORT_EXCLUDED_MATERIAL_HEADERS
    }
    for platform_field_name in ["platform1_fields", "platform2_fields", "platform5_fields"]:
        platform_fields = row.get(platform_field_name) or {}
        if not isinstance(platform_fields, dict):
            platform_fields = {}
        normalized[platform_field_name] = {
            str(key).strip(): "" if value is None else str(value).strip()
            for key, value in platform_fields.items()
            if str(key).strip()
        }
    platform4_fields = row.get("platform4_fields") or {}
    if not isinstance(platform4_fields, dict):
        platform4_fields = {}
    normalized["platform4_fields"] = {
        str(key).strip(): "" if value is None else str(value).strip()
        for key, value in platform4_fields.items()
        if str(key).strip()
    }
    try:
        normalized["platform_no"] = int(normalized["platform_no"])
    except (TypeError, ValueError):
        normalized["platform_no"] = 0
    return normalized


def assign_missing_sequences(items: list[dict]) -> None:
    """Fill project/material sequence fields without overwriting source values."""
    project_seq_by_key = {}
    next_project_seq = 1
    next_material_seq_by_project = defaultdict(int)
    for item in items:
        key = (
            item.get("project_name", ""),
            item.get("detail_url", ""),
            item.get("publish_time", ""),
        )
        if key not in project_seq_by_key:
            project_seq_by_key[key] = str(next_project_seq)
            next_project_seq += 1
        if not item.get("project_seq"):
            item["project_seq"] = project_seq_by_key[key]

        project_seq = str(item.get("project_seq", ""))
        if not item.get("material_seq"):
            item["material_seq"] = project_seq
        fields = item.get("material_fields") or {}
        if isinstance(fields, dict) and item.get("material_seq") and not fields.get("物资序号"):
            fields["物资序号"] = str(item["material_seq"])


def get_raw_material_seq(item: dict) -> str:
    fields = item.get("material_fields") or {}
    if isinstance(fields, dict):
        for key in ["物资序号", "序号", "编号", "行号"]:
            value = str(fields.get(key, "")).strip()
            if value:
                return value
    return ""


def infer_contact_person(contact: str) -> str:
    """Extract a contact name from combined contact text when available."""
    text = str(contact or "").strip()
    if not text:
        return ""
    labeled = re.search(r"(?:联系人|采购联系人|招标联系人)[：:\s]*([\u4e00-\u9fa5A-Za-z]{2,8})", text)
    if labeled:
        return labeled.group(1)
    first_token = re.split(r"[\s,，;；/]+", text, maxsplit=1)[0]
    if re.fullmatch(r"[\u4e00-\u9fa5]{2,4}", first_token):
        return first_token
    return ""


def collect_material_headers(items: list[dict]) -> list[str]:
    """Collect material headers in first-seen order for one platform sheet."""
    headers = []
    seen = set()
    seen.add("物资序号")
    for item in items:
        for header in item.get("material_fields", {}):
            display_header = normalize_material_export_header(header)
            if display_header not in seen:
                seen.add(display_header)
                headers.append(display_header)
    return headers


def build_material_headers(items: list[dict]) -> list[str]:
    """Use the platform's original material-table headers when available."""
    dynamic_headers = collect_material_headers(items)
    headers = ["物资序号"]
    for header in dynamic_headers or [header for _, header in FALLBACK_MATERIAL_HEADERS]:
        if header not in headers:
            headers.append(header)
    return headers


def build_compact_material_headers() -> list[str]:
    """Use compact material columns for platforms with many synonym headers."""
    return ["物资序号", "物资名称", "型号规格", "数量", "单位", "备注"]


def normalize_material_export_header(header: str) -> str:
    h = str(header).strip().replace(" ", "")
    if h in {"序号", "序", "编号", "物资序号", "行号"}:
        return "物资序号"
    return str(header).strip()


def classify_material_header(header: str) -> str:
    """Map varied raw table headers into compact display buckets."""
    h = str(header).strip().replace(" ", "")
    if h in {"序号", "序", "编号", "物资序号"}:
        return "raw_seq"
    if any(key in h for key in [
        "物资名称", "货物名称", "设备名称", "材料名称", "标的物名称",
        "标的物(货物)", "产品名称", "产品描述", "品名", "★品名",
    ]):
        return "material_name"
    if any(key in h for key in [
        "规格", "型号", "所属设备", "材质", "商标", "主要技术要求",
        "制作材料", "介质条件", "所属部门", "技术要求", "标准等级",
        "推荐品牌", "品牌", "厂家", "推荐制造商", "制造商",
        "原主机厂家", "原设备制造商", "产品净重",
    ]):
        return "spec"
    if any(key in h for key in ["数量", "预估数量", "需求数量", "拟定量"]):
        return "quantity"
    if h in {"单位", "计量单位"}:
        return "unit"
    if h in {"备注", "备注说明", "其他要求"}:
        return "remark"
    return "extra_fields"


def get_material_value(item: dict, header: str) -> str:
    """Read a value for an exported material column."""
    if header == "物资序号":
        return item.get("material_seq", "") or get_raw_material_seq(item)
    material_fields = item.get("material_fields", {})
    if header in material_fields:
        return material_fields[header]
    for raw_header, value in material_fields.items():
        if normalize_material_export_header(raw_header) == header:
            return value
    fallback_map = {
        "物资名称": "material_name",
        "型号规格": "spec",
        "数量": "quantity",
        "单位": "unit",
        "备注": "remark",
    }
    field = fallback_map.get(header)
    return item.get(field, "") if field else ""


def get_compact_material_value(item: dict, header: str) -> str:
    if header == "物资序号":
        return item.get("material_seq", "") or get_raw_material_seq(item)
    fallback_map = {
        "物资名称": "material_name",
        "型号规格": "spec",
        "数量": "quantity",
        "单位": "unit",
        "备注": "remark",
    }
    field = fallback_map.get(header)
    if not field:
        return ""
    value = str(item.get(field, "") or "").strip()
    if value:
        return value

    target_bucket = {
        "物资名称": "material_name",
        "型号规格": "spec",
        "数量": "quantity",
        "单位": "unit",
        "备注": "remark",
    }.get(header)
    values = []
    for raw_header, raw_value in (item.get("material_fields") or {}).items():
        text = str(raw_value or "").strip()
        if text and classify_material_header(raw_header) == target_bucket and text not in values:
            values.append(text)
    return "；".join(values)


def get_platform4_fields(item: dict) -> dict:
    fields = dict(item.get("platform4_fields") or {})
    if fields:
        fields.setdefault("项目序号", item.get("project_seq", ""))
        fields["物资序号"] = item.get("project_seq", "")
        return fields
    return {
        "项目序号": item.get("project_seq", ""),
        "项目名称": item.get("project_name", ""),
        "发布时间": item.get("publish_time", ""),
        "截至时间": item.get("deadline", ""),
        "联系电话": item.get("contact", ""),
        "URL": item.get("detail_url", ""),
        "物资序号": item.get("project_seq", ""),
        "物资名称": item.get("material_name", ""),
        "型号规格/其他规格": item.get("spec", ""),
        "数量": item.get("quantity", ""),
        "单位": item.get("unit", ""),
        "备注": item.get("remark", ""),
    }


def get_platform1_fields(item: dict) -> dict:
    fields = dict(item.get("platform1_fields") or {})
    if fields:
        fields.setdefault("项目序号", item.get("project_seq", ""))
        fields.setdefault("物资序号", item.get("material_seq", ""))
        return fields
    return {
        "项目序号": item.get("project_seq", ""),
        "项目名称": item.get("project_name", ""),
        "报价截止时间": item.get("deadline", ""),
        "联系方式": item.get("contact", ""),
        "物资序号": item.get("project_seq", ""),
        "物资名称": item.get("material_name", ""),
        "型号规格": item.get("spec", ""),
        "数量": item.get("quantity", ""),
        "单位": item.get("unit", ""),
        "备注": item.get("remark", ""),
        "详情链接": item.get("detail_url", ""),
    }


def get_platform2_fields(item: dict) -> dict:
    fields = dict(item.get("platform2_fields") or {})
    if fields:
        fields.setdefault("项目序号", item.get("project_seq", ""))
        fields.setdefault("物资序号", item.get("material_seq", ""))
        return fields
    return {
        "项目序号": item.get("project_seq", ""),
        "项目名称": item.get("project_name", ""),
        "投标截止时间": item.get("deadline", ""),
        "联系人": item.get("contact_person", ""),
        "联系电话": item.get("contact", ""),
        "物资序号": item.get("project_seq", ""),
        "物资名称": item.get("material_name", ""),
        "型号规格": item.get("spec", ""),
        "数量": item.get("quantity", ""),
        "单位": item.get("unit", ""),
        "备注": item.get("remark", ""),
        "公告PDF链接": item.get("detail_url", ""),
    }


def get_platform5_fields(item: dict) -> dict:
    fields = dict(item.get("platform5_fields") or {})
    if fields:
        fields.setdefault("项目序号", item.get("project_seq", ""))
        fields.setdefault("物资序号", item.get("material_seq", ""))
        return fields
    material_fields = item.get("material_fields") or {}

    def first_value(*keys):
        for key in keys:
            value = str(material_fields.get(key, "")).strip()
            if value:
                return value
        return ""

    return {
        "项目序号": item.get("project_seq", ""),
        "项目名称": item.get("project_name", ""),
        "开始时间": item.get("publish_time", ""),
        "截止时间": item.get("deadline", ""),
        "联系人": item.get("contact", ""),
        "组织机构": first_value("组织机构", "采购组织机构", "组织单位"),
        "物资序号": item.get("material_seq", ""),
        "包件号": first_value("包件号", "包件", "包号"),
        "材料名称": first_value("材料名称", "物资名称", "产品名称") or item.get("material_name", ""),
        "规格型号": first_value("规格型号", "型号规格", "规格", "型号") or item.get("spec", ""),
        "单位": first_value("单位", "计量单位") or item.get("unit", ""),
        "数量": first_value("数量", "拟定量", "需求数量") or item.get("quantity", ""),
        "时间要求": first_value("时间要求", "需求时间", "需用日期", "交货时间"),
        "收货地址": first_value("收货地址", "交货地点", "到货地点", "交货地址"),
        "备注": first_value("备注", "备注说明") or item.get("remark", ""),
        "列表标题": item.get("project_name", ""),
        "列表日期": item.get("publish_time", ""),
        "详情页链接": item.get("detail_url", ""),
    }


def export_summary_excel(rows: Iterable[dict],
                         filename: str = "采购项目信息汇总.xlsx") -> str:
    """Export procurement rows into fixed sheets with platform-specific columns."""
    grouped: dict[int, list[dict]] = defaultdict(list)
    for row in rows:
        normalized = normalize_row(row)
        grouped[normalized["platform_no"]].append(normalized)
    for items in grouped.values():
        assign_missing_sequences(items)

    wb = Workbook()
    default_ws = wb.active
    wb.remove(default_ws)

    header_fill = PatternFill(
        start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="微软雅黑", size=10)
    thin = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    default_widths = {
        "平台编号": 10,
        "项目序号": 10,
        "平台名称": 20,
        "项目名称": 48,
        "发布时间": 14,
        "截止时间": 22,
        "联系人": 14,
        "联系方式": 28,
        "详情链接": 60,
        "URL": 60,
        "公告PDF链接": 60,
        "附件名称": 30,
        "联系电话": 18,
        "报价截止时间": 18,
        "投标截止时间": 18,
        "截至时间": 16,
        "物资序号": 12,
        "型号规格/其他规格": 30,
    }

    for platform_no in range(1, 8):
        ws = wb.create_sheet(SHEET_NAMES[platform_no])
        items = grouped.get(platform_no, [])
        if platform_no == 1:
            headers = PLATFORM1_HEADERS
        elif platform_no == 2:
            headers = PLATFORM2_HEADERS
        elif platform_no == 4:
            headers = PLATFORM4_HEADERS
        elif platform_no == 5:
            headers = PLATFORM5_HEADERS
        elif platform_no == 7:
            material_headers = build_compact_material_headers()
            headers = (
                [header for _, header in PROJECT_HEADERS]
                + material_headers
                + [DETAIL_URL_HEADER[1]]
            )
        else:
            material_headers = build_material_headers(items)
            headers = (
                [header for _, header in PROJECT_HEADERS]
                + material_headers
                + [DETAIL_URL_HEADER[1]]
            )

        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin

        for row_index, item in enumerate(items, 2):
            if platform_no == 1:
                platform1_fields = get_platform1_fields(item)
                values = [platform1_fields.get(header, "") for header in headers]
            elif platform_no == 2:
                platform2_fields = get_platform2_fields(item)
                values = [platform2_fields.get(header, "") for header in headers]
            elif platform_no == 4:
                platform4_fields = get_platform4_fields(item)
                values = [platform4_fields.get(header, "") for header in headers]
            elif platform_no == 5:
                platform5_fields = get_platform5_fields(item)
                values = [platform5_fields.get(header, "") for header in headers]
            elif platform_no == 7:
                values = (
                    [item[field] for field, _ in PROJECT_HEADERS]
                    + [get_compact_material_value(item, header) for header in material_headers]
                    + [item[DETAIL_URL_HEADER[0]]]
                )
            else:
                values = (
                    [item[field] for field, _ in PROJECT_HEADERS]
                    + [get_material_value(item, header) for header in material_headers]
                    + [item[DETAIL_URL_HEADER[0]]]
                )
            for col, value in enumerate(values, 1):
                cell = ws.cell(row=row_index, column=col, value=value)
                cell.font = body_font
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                cell.border = thin

        for col, header in enumerate(headers, 1):
            width = default_widths.get(header, 16)
            if any(key in header for key in ["名称", "地点", "备注", "说明"]):
                width = 32
            elif any(key in header for key in ["规格", "型号"]):
                width = 24
            ws.column_dimensions[get_column_letter(col)].width = width
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    wb.save(filename)
    output_path = os.path.abspath(filename)
    print(f"[OK] 已导出: {output_path}")
    return output_path
