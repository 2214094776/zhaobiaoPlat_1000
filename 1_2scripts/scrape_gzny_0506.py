"""
贵州能源云 招标公告爬取 - 2026-05-06 版
筛选：发布时间 5月3日及之后 的货物/物资类招标公告
排除：工程、安装、检修、咨询、服务等非物资类
PDF解析：从公告PDF和附件PDF中提取物资明细表格，结构化输出
输出：Excel，含"项目汇总"和"物资明细"两个Sheet
"""
import asyncio, sys, json, re, io, os, time, zipfile
import xml.etree.ElementTree as ET
import requests
from datetime import datetime, date, timezone
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8', errors='replace')

from playwright.async_api import async_playwright
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import pdfplumber
try:
    from docx import Document
except ImportError:
    Document = None

ROOT_DIR     = Path(__file__).resolve().parents[1]
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from scraper_common import (
    DATE_FILTER as COMMON_DATE_FILTER,
    build_raw_audit_record,
    filter_material_detail_rows,
    is_non_material_detail_name,
    is_material_candidate_title,
    parse_date_filter,
)

OUTPUT_PATH  = str(ROOT_DIR / "gzny_notices_0506.xlsx")
PDF_DIR      = str(ROOT_DIR / "gzny_pdfs_0506")
BASE_URL     = "https://gzny.e-qyzc.com"

# 筛选：5月8日及之后
FILTER_DATE  = COMMON_DATE_FILTER
FILTER_TS_MS = int(datetime(
    FILTER_DATE.year,
    FILTER_DATE.month,
    FILTER_DATE.day,
    23,
    59,
    59,
    tzinfo=timezone.utc,
).timestamp() * 1000)


def configure_date_filter(start_date=None) -> date:
    """Use the shared DATE_FILTER/start-date for this legacy scraper."""
    global FILTER_DATE, FILTER_TS_MS
    FILTER_DATE = parse_date_filter(start_date)
    FILTER_TS_MS = int(datetime(
        FILTER_DATE.year,
        FILTER_DATE.month,
        FILTER_DATE.day,
        23,
        59,
        59,
        tzinfo=timezone.utc,
    ).timestamp() * 1000)
    print(f"[平台2] 筛选开始日期: {FILTER_DATE.isoformat()}")
    return FILTER_DATE

# 货物类purchaseProjectType ID
GOODS_TYPE_ID = "1138486289808052234"

# 物资纳入关键词
INCLUDE_KW = [
    '物资','备品','配件','零件','五金','耗材','工具','设备','材料',
    '电气','电缆','电线','电器','管件','阀门','仪表','仪器',
    '液压','气动','润滑','轴承','密封','传感','继电','开关',
    '变压','变频','电机','泵','风机','压缩','螺栓','螺母',
    '钢材','焊材','绝缘','橡胶','化工','劳保','安全防护',
    '防护用品','灯具','照明','货物','采购',
]
# 排除关键词（命中则不纳入）
EXCLUDE_KW = [
    '工程','安装','施工','建设','改造','建筑',
    '检修','大修','维修','维护','抢修','技改',
    '咨询','可行性','研究报告','设计','勘察','监理',
    '服务','外委','外包','承包','运营','运维',
    '租赁','租用','出租','代理','造价',
    '绿化','园林','保险','培训','技术服务',
]

os.makedirs(PDF_DIR, exist_ok=True)

NON_MATERIAL_NAME_HEADERS = [
    "项目名称", "标段名称", "采购项目", "招标项目", "采购人", "招标人",
    "供应商", "投标人", "文件名称", "公告名称", "附件名称",
]

MATERIAL_TABLE_REQUIRED_HEADERS = [
    "物资", "货物", "产品", "品名", "材料", "设备", "规格", "型号", "数量", "单位",
]

MATERIAL_NAME_HEADERS = [
    "物资名称", "货物名称", "产品名称", "材料名称", "设备名称",
    "品名", "名称及规格", "名称规格",
]

MATERIAL_ROW_BAD_VALUES = [
    "项目名称", "标段名称", "采购项目", "招标项目", "采购人", "招标人",
    "投标人", "供应商", "联系人", "联系电话", "文件名称", "公告名称",
]


# ─────────────────────────────────────────────
# 工具函数
# ─────────────────────────────────────────────
def ts_to_str(ts_ms):
    if not ts_ms:
        return ""
    try:
        return datetime.fromtimestamp(int(ts_ms) / 1000).strftime('%Y-%m-%d %H:%M')
    except:
        return str(ts_ms)


def ts_to_date(ts_ms) -> date:
    if not ts_ms:
        return date.min
    try:
        return datetime.fromtimestamp(int(ts_ms) / 1000).date()
    except:
        return date.min


def is_material(name: str) -> bool:
    return is_material_candidate_title(name)


# ─────────────────────────────────────────────
# PDF 解析
# ─────────────────────────────────────────────
def extract_pdf(pdf_bytes) -> dict:
    """
    从PDF中提取：
    - raw_text: 原始全文
    - material_rows: 结构化物资行 [{序号,物资名称,型号规格,数量,单位,备注}]
    """
    raw_text = ""
    material_rows = []
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            all_tables = []
            table_settings = [
                {},
                {
                    "vertical_strategy": "text",
                    "horizontal_strategy": "text",
                    "snap_tolerance": 3,
                    "join_tolerance": 3,
                    "intersection_tolerance": 5,
                },
            ]
            for pg in pdf.pages:
                pt = pg.extract_text() or ""
                raw_text += pt + "\n"
                for settings in table_settings:
                    try:
                        tbls = pg.extract_tables(table_settings=settings) if settings else pg.extract_tables()
                    except Exception:
                        tbls = []
                    if tbls:
                        all_tables.extend(tbls)

            # 尝试从表格中解析物资行
            for tbl in all_tables:
                if not tbl or len(tbl) < 2:
                    continue
                header_index = find_material_header_index(tbl)
                if header_index < 0:
                    continue

                header_row = [clean_cell(c) for c in tbl[header_index]]
                header_match_row = [compact_cell(c) for c in tbl[header_index]]
                header_str = ''.join(header_match_row)
                if any(bad in header_str for bad in ["项目名称", "标段名称", "招标人", "采购人"]):
                    continue

                # 推断列索引
                def find_col(keywords):
                    for ki, k in enumerate(header_match_row):
                        for kw in keywords:
                            if kw in k:
                                return ki
                    return -1

                ci_seq   = find_col(['序号','行号','No','NO'])
                ci_name  = find_col(MATERIAL_NAME_HEADERS)
                if ci_name < 0:
                    ci_name = find_col(['物资', '货物', '产品', '材料', '设备', '品名'])
                ci_spec  = find_col(['规格','型号','参数','技术','材质'])
                ci_qty   = find_col(['数量','采购量'])
                ci_unit  = find_col(['单位','计量'])
                ci_note  = find_col(['备注','备注说明'])

                if ci_name < 0 or ci_qty < 0:
                    continue  # 找不到名称列则跳过

                for row in tbl[header_index + 1:]:
                    if not row:
                        continue
                    def gc(ci):
                        if ci >= 0 and ci < len(row):
                            return clean_cell(row[ci])
                        return ''
                    name = gc(ci_name)
                    if not is_valid_material_name(name):
                        continue
                    quantity = gc(ci_qty)
                    if not is_valid_material_quantity(quantity):
                        continue
                    material_rows.append({
                        '序号':   gc(ci_seq),
                        '物资名称': name,
                        '型号规格': gc(ci_spec),
                        '数量':   quantity,
                        '单位':   gc(ci_unit),
                        '备注':   gc(ci_note),
                    })

            # 如果表格解析没有结果，尝试从正文文本中按行提取
            if not material_rows:
                material_rows = parse_text_rows(raw_text, require_material_context=True)

    except Exception as e:
        raw_text += f"\n[PDF解析异常: {e}]"

    return {'raw_text': raw_text.strip(), 'material_rows': dedupe_material_rows(material_rows)}


def clean_cell(value) -> str:
    return re.sub(r"\s+", " ", str(value or "").replace("\n", " ")).strip()


def compact_cell(value) -> str:
    return re.sub(r"\s+", "", str(value or "").replace("\n", ""))


def dedupe_material_rows(rows: list[dict]) -> list[dict]:
    deduped = []
    seen = set()
    for row in rows:
        key = (
            row.get("物资名称", ""),
            row.get("型号规格", ""),
            row.get("数量", ""),
            row.get("单位", ""),
            row.get("备注", ""),
        )
        if key in seen:
            continue
        seen.add(key)
        deduped.append(row)
    return deduped


def find_material_header_index(table: list[list]) -> int:
    for index, row in enumerate(table[:15]):
        headers = [compact_cell(cell) for cell in row]
        header_text = "".join(headers)
        if not header_text:
            continue
        if any(bad in header_text for bad in ["项目名称", "标段名称", "招标人", "采购人"]):
            continue
        has_name = any(key in header_text for key in ["物资", "货物", "产品", "材料", "设备", "品名"])
        has_qty = any(key in header_text for key in ["数量", "采购量", "需求量"])
        has_attr = any(key in header_text for key in ["规格", "型号", "单位", "计量"])
        if has_name and has_qty and (has_attr or "报价单" in header_text):
            return index
    return -1


def is_valid_material_name(name: str) -> bool:
    text = clean_cell(name)
    if not text or text in {'', '-', '—', '无'}:
        return False
    if len(text) < 2:
        return False
    if any(bad in text for bad in MATERIAL_ROW_BAD_VALUES):
        return False
    if any(kw in text for kw in ['名称', '物资', '品名', '货物', '产品']) and len(text) <= 12:
        return False
    if is_non_material_detail_name(text):
        return False
    return True


def is_valid_material_quantity(value: str) -> bool:
    text = clean_cell(value).replace(",", "")
    if not text:
        return False
    return bool(re.fullmatch(r"\d+(?:\.\d+)?", text))


def parse_text_rows(text: str, require_material_context: bool = False) -> list:
    """从 PDF 正文兜底提取物资行，兼容数量/单位顺序变化。"""
    rows = []
    in_material_section = not require_material_context
    material_context_left = 0
    for line in text.split('\n'):
        line = line.strip()
        if not line:
            continue
        compact = compact_cell(line)
        if any(key in compact for key in ["物资名称", "物料名称", "材料名称", "设备名称", "产品名称", "规格型号", "单位数量", "数量备注"]):
            in_material_section = True
            material_context_left = 80
            continue
        if require_material_context and not in_material_section:
            continue
        if require_material_context:
            material_context_left -= 1
            if material_context_left <= 0:
                in_material_section = False
            if any(key in compact for key in ["报价人资格要求", "供应商资格要求", "投标人资格要求", "质量要求", "质量保证", "付款方式", "报价人要求"]):
                in_material_section = False
                continue
        m = re.match(r'^(\d{1,3})[.、\s]+(.{2,})', line)
        if not m:
            continue
        seq  = m.group(1)
        rest = m.group(2).strip()
        parsed = parse_material_text_rest(rest)
        if not parsed:
            continue
        name = parsed["name"]
        if not is_valid_material_name(name):
            continue
        rows.append({
            '序号':   seq,
            '物资名称': name,
            '型号规格': parsed["spec"],
            '数量':   parsed["quantity"],
            '单位':   parsed["unit"],
            '备注':   parsed["remark"],
        })
    return rows


def parse_material_text_rest(rest: str) -> dict | None:
    text = clean_cell(rest)
    if not text:
        return None
    unit_pattern = r"(台|套|件|个|根|米|吨|公斤|千克|块|只|瓶|把|条|卷|箱|包|组|批|片|支|辆|架|付|对|m|kg)"
    qty_pattern = r"(\d+(?:\.\d+)?)"

    patterns = [
        # 物料编码 名称 规格 单位 数量 备注
        rf"^(?:[A-Za-z0-9-]{{5,}}\s+)?(.+?)\s+(.+?)\s+{unit_pattern}\s+{qty_pattern}(?:\s+(.+))?$",
        # 名称 规格 数量 单位 备注
        rf"^(.+?)\s+(.+?)\s+{qty_pattern}\s*{unit_pattern}(?:\s+(.+))?$",
        # 名称 规格 单位 数量 备注
        rf"^(.+?)\s+(.+?)\s+{unit_pattern}\s+{qty_pattern}(?:\s+(.+))?$",
    ]
    for index, pattern in enumerate(patterns):
        match = re.match(pattern, text)
        if not match:
            continue
        if index == 0:
            name, spec, unit, quantity, remark = match.groups()
        elif index == 1:
            name, spec, quantity, unit, remark = match.groups()
        else:
            name, spec, unit, quantity, remark = match.groups()
        if not re.search(r"\d", quantity):
            continue
        if unit and len(unit) > 8:
            continue
        return {
            "name": name.strip(),
            "spec": spec.strip(),
            "quantity": quantity.strip(),
            "unit": unit.strip(),
            "remark": (remark or "").strip(),
        }

    parts = [part.strip() for part in re.split(r'\s{2,}|\t|\s+\|\s+', text) if part.strip()]
    if len(parts) >= 4:
        name, spec = parts[0], parts[1]
        third, fourth = parts[2], parts[3]
        remark = " ".join(parts[4:])
        if re.fullmatch(qty_pattern, third) and re.fullmatch(unit_pattern, fourth, re.I):
            return {"name": name, "spec": spec, "quantity": third, "unit": fourth, "remark": remark}
        if re.fullmatch(unit_pattern, third, re.I) and re.fullmatch(qty_pattern, fourth):
            return {"name": name, "spec": spec, "quantity": fourth, "unit": third, "remark": remark}
    return None


def extract_contact_from_text(text: str) -> tuple[str, str]:
    content = clean_cell(text)
    contact_person = ""
    contact_phone = ""
    name_patterns = [
        r"(?:联系人|采购联系人|招标联系人|联\s*系\s*人)[：:\s]*([\u4e00-\u9fa5A-Za-z·]{2,10})",
        r"联系[：:\s]*([\u4e00-\u9fa5A-Za-z·]{2,10})\s+1[3-9]\d{9}",
    ]
    for pattern in name_patterns:
        match = re.search(pattern, content)
        if match:
            contact_person = match.group(1)
            break
    phone_match = re.search(r"(1[3-9]\d{9}|0\d{2,3}-?\d{7,8}|\d{3,4}-\d{7,8})", content)
    if phone_match:
        contact_phone = phone_match.group(1)
    return contact_person, contact_phone


def download_pdf(url: str, session: requests.Session) -> bytes | None:
    try:
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
            'Referer': 'https://gzny.e-qyzc.com/',
        }
        resp = session.get(url, headers=headers, timeout=40, stream=True)
        if resp.status_code == 200 and len(resp.content) > 500:
            return resp.content
        print(f"  [PDF下载] status={resp.status_code} size={len(resp.content)}")
        return None
    except Exception as e:
        print(f"  [PDF下载异常] {e}")
        return None


def download_file(url: str, session: requests.Session) -> bytes | None:
    try:
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
            'Referer': 'https://gzny.e-qyzc.com/',
        }
        resp = session.get(url, headers=headers, timeout=40)
        if resp.status_code == 200 and len(resp.content) > 100:
            return resp.content
        print(f"  [附件下载] status={resp.status_code} size={len(resp.content)}")
        return None
    except Exception as e:
        print(f"  [附件下载异常] {e}")
        return None


def extract_excel_material_rows(file_bytes: bytes) -> list[dict]:
    rows = []
    try:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
    except Exception as exc:
        print(f"Excel解析失败: {exc}", end=' ')
        return []

    def find_col(headers, keywords):
        for index, header in enumerate(headers):
            if any(keyword in header for keyword in keywords):
                return index
        return -1

    for ws in wb.worksheets:
        sheet_rows = [
            [clean_cell(cell) for cell in row]
            for row in ws.iter_rows(values_only=True)
            if any(clean_cell(cell) for cell in row)
        ]
        if not sheet_rows:
            continue
        header_index = -1
        for index, row in enumerate(sheet_rows[:15]):
            header_text = ''.join(row)
            has_name = any(key in header_text for key in ["物资", "货物", "产品", "材料", "设备", "品名", "名称"])
            has_qty = any(key in header_text for key in ["数量", "采购量", "需求量"])
            has_attr = any(key in header_text for key in ["规格", "型号", "单位", "计量"])
            if has_name and has_qty and has_attr:
                header_index = index
                break
        if header_index < 0:
            continue

        headers = sheet_rows[header_index]
        ci_seq = find_col(headers, ["序号", "行号", "No", "NO"])
        ci_name = find_col(headers, MATERIAL_NAME_HEADERS)
        if ci_name < 0:
            ci_name = find_col(headers, ["物资", "货物", "产品", "材料", "设备", "品名", "名称"])
        ci_spec = find_col(headers, ["规格", "型号", "参数", "技术", "材质"])
        ci_qty = find_col(headers, ["数量", "采购量", "需求量"])
        ci_unit = find_col(headers, ["单位", "计量"])
        ci_note = find_col(headers, ["备注", "说明"])
        if ci_name < 0 or ci_qty < 0:
            continue

        for data_row in sheet_rows[header_index + 1:]:
            def gc(index):
                return data_row[index] if 0 <= index < len(data_row) else ''

            name = gc(ci_name)
            if not is_valid_material_name(name):
                continue
            qty = gc(ci_qty)
            if not is_valid_material_quantity(qty):
                continue
            rows.append({
                '序号': gc(ci_seq),
                '物资名称': name,
                '型号规格': gc(ci_spec),
                '数量': qty,
                '单位': gc(ci_unit),
                '备注': gc(ci_note),
            })
    return rows


def extract_word_material_rows(file_bytes: bytes) -> tuple[list[dict], str]:
    rows = []
    raw_parts = []
    if Document is None:
        table_rows_list, raw_text = extract_docx_rows_without_dependency(file_bytes)
        raw_parts.append(raw_text)
        for table_rows in table_rows_list:
            rows.extend(extract_material_rows_from_table_values(table_rows))
        if not rows:
            rows = parse_text_rows(raw_text)
        return dedupe_material_rows(rows), raw_text

    try:
        doc = Document(io.BytesIO(file_bytes))
    except Exception as exc:
        print(f"Word解析失败: {exc}", end=' ')
        return [], ""

    raw_parts.extend(paragraph.text for paragraph in doc.paragraphs if paragraph.text)

    for table in doc.tables:
        table_rows = []
        for row in table.rows:
            values = [clean_cell(cell.text) for cell in row.cells]
            if any(values):
                table_rows.append(values)
                raw_parts.append(" ".join(values))
        rows.extend(extract_material_rows_from_table_values(table_rows))

    if not rows:
        rows = parse_text_rows("\n".join(raw_parts))
    return dedupe_material_rows(rows), "\n".join(raw_parts)


def extract_docx_rows_without_dependency(file_bytes: bytes) -> tuple[list[list[list[str]]], str]:
    tables = []
    raw_lines = []
    try:
        with zipfile.ZipFile(io.BytesIO(file_bytes)) as archive:
            xml_bytes = archive.read("word/document.xml")
    except Exception as exc:
        print(f"docx内置解析失败: {exc}", end=' ')
        return [], ""

    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    root = ET.fromstring(xml_bytes)
    for paragraph in root.findall(".//w:p", ns):
        texts = [node.text or "" for node in paragraph.findall(".//w:t", ns)]
        line = clean_cell("".join(texts))
        if line:
            raw_lines.append(line)

    for table in root.findall(".//w:tbl", ns):
        table_rows = []
        for tr in table.findall("./w:tr", ns):
            row_values = []
            for tc in tr.findall("./w:tc", ns):
                texts = [node.text or "" for node in tc.findall(".//w:t", ns)]
                row_values.append(clean_cell("".join(texts)))
            if any(row_values):
                table_rows.append(row_values)
                raw_lines.append(" ".join(row_values))
        if table_rows:
            tables.append(table_rows)
    return tables, "\n".join(raw_lines)


def extract_material_rows_from_table_values(table_rows: list[list[str]]) -> list[dict]:
    rows = []
    if len(table_rows) < 2:
        return rows

    def find_col(headers, keywords):
        for index, header in enumerate(headers):
            if any(keyword in header for keyword in keywords):
                return index
        return -1

    header_index = -1
    for index, row in enumerate(table_rows[:8]):
        header_text = "".join(row)
        has_name = any(key in header_text for key in ["物资", "货物", "产品", "材料", "设备", "品名", "名称"])
        has_qty = any(key in header_text for key in ["数量", "采购量", "需求量", "需求数量"])
        has_attr = any(key in header_text for key in ["规格", "型号", "单位", "计量"])
        if has_name and has_qty and has_attr:
            header_index = index
            break
    if header_index < 0:
        return rows

    headers = [clean_cell(cell) for cell in table_rows[header_index]]
    ci_seq = find_col(headers, ["序号", "行号", "No", "NO"])
    ci_name = find_col(headers, MATERIAL_NAME_HEADERS)
    if ci_name < 0:
        ci_name = find_col(headers, ["物资", "货物", "产品", "材料", "设备", "品名", "名称"])
    ci_spec = find_col(headers, ["规格", "型号", "参数", "技术", "材质", "参考规格"])
    ci_qty = find_col(headers, ["数量", "采购量", "需求量", "需求数量"])
    ci_unit = find_col(headers, ["单位", "计量"])
    ci_note = find_col(headers, ["备注", "说明", "到货地点", "交货地点"])
    if ci_name < 0 or ci_qty < 0:
        return rows

    for data_row in table_rows[header_index + 1:]:
        def gc(index):
            return data_row[index] if 0 <= index < len(data_row) else ''

        name = gc(ci_name)
        if not is_valid_material_name(name):
            continue
        qty = gc(ci_qty)
        if not is_valid_material_quantity(qty):
            continue
        rows.append({
            '序号': gc(ci_seq),
            '物资名称': name,
            '型号规格': gc(ci_spec),
            '数量': qty,
            '单位': gc(ci_unit),
            '备注': gc(ci_note),
        })
    return rows


# ─────────────────────────────────────────────
# API 调用
# ─────────────────────────────────────────────
async def fetch_all_notices(page, apply_title_filter: bool = True) -> list:
    """分页获取5月3日及之后的货物类招标公告"""
    all_items = []
    page_num  = 1
    stop      = False

    while not stop:
        print(f"  第{page_num}页...", end=' ', flush=True)
        try:
            result = await page.evaluate(f'''async () => {{
                const resp = await fetch('/api/saas-portal/noauth/trans/trade/pageEs', {{
                    method: 'POST',
                    headers: {{'Content-Type': 'application/json'}},
                    body: JSON.stringify({{
                        pageNum: {page_num},
                        pageSize: 50,
                        noticeType: 1,
                        purchaseProjectType: "{GOODS_TYPE_ID}"
                    }})
                }});
                return await resp.json();
            }}''')
        except Exception as e:
            print(f"API失败: {e}")
            break

        data_obj = result.get('data', {})
        items = data_obj.get('list', [])
        if not items:
            print("无数据，停止")
            break

        cnt = 0
        for item in items:
            rel_ts   = item.get('releaseTime', 0)
            rel_date = ts_to_date(rel_ts)
            # 停止条件：发布日期早于5月3日
            if rel_date < FILTER_DATE:
                stop = True
                break
            name = item.get('bidSectionName', '') or item.get('businessName', '')
            # purchaseProjectType==GOODS_TYPE_ID 的直接纳入，再按关键词过滤服务类
            if not apply_title_filter:
                all_items.append(item)
                cnt += 1
            elif item.get('purchaseProjectType') == GOODS_TYPE_ID and is_material(name):
                all_items.append(item)
                cnt += 1
            elif is_material(name):
                all_items.append(item)
                cnt += 1

        total = data_obj.get('total', '?')
        print(f"本页{len(items)}条 命中{cnt} 累计{len(all_items)} (总{total})")

        if len(items) < 50:
            break
        page_num += 1
        await asyncio.sleep(0.4)

    return all_items


async def fetch_detail(page, trade_id) -> dict:
    try:
        result = await page.evaluate(f'''async () => {{
            const resp = await fetch('/api/saas-portal/noauth/trans/trade/getByTradeId?id={trade_id}&noticeType=1');
            return await resp.json();
        }}''')
        return result.get('data', {})
    except Exception as e:
        print(f"  [详情API失败] {e}")
        return {}


# ─────────────────────────────────────────────
# Excel 输出
# ─────────────────────────────────────────────
def save_excel(summary_rows: list, detail_rows: list):
    wb = openpyxl.Workbook()

    H_FILL  = PatternFill('solid', fgColor='1F4E79')
    H2_FILL = PatternFill('solid', fgColor='375623')
    H_FONT  = Font(color='FFFFFF', bold=True, size=10, name='微软雅黑')
    N_FONT  = Font(size=10, name='微软雅黑')
    ALT     = PatternFill('solid', fgColor='DCE6F1')
    ALT2    = PatternFill('solid', fgColor='E2EFDA')
    THIN    = Side(style='thin', color='BFBFBF')
    BORDER  = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

    def set_header(ws, cols, fill):
        for ci, c in enumerate(cols, 1):
            cell = ws.cell(1, ci, c)
            cell.fill = fill; cell.font = H_FONT
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border = BORDER

    def write_row(ws, ri, vals, alt=False, alt_fill=ALT):
        fill = alt_fill if alt else PatternFill(fill_type=None)
        for ci, v in enumerate(vals, 1):
            cell = ws.cell(ri, ci, str(v) if v is not None else '')
            cell.font  = N_FONT
            cell.alignment = Alignment(wrap_text=True, vertical='top')
            cell.border = BORDER
            cell.fill   = fill

    # ── Sheet 1：项目汇总 ──────────────────────────
    ws1 = wb.active
    ws1.title = '项目汇总'
    cols1 = ['序号','项目名称','招标编号','招标单位','发布时间',
             '投标截止时间','联系人','联系电话','联系邮箱',
             '项目概述','公告PDF链接','附件名称']
    set_header(ws1, cols1, H_FILL)
    for ri, r in enumerate(summary_rows, 2):
        vals = [
            ri-1, r.get('项目名称',''), r.get('招标编号',''),
            r.get('招标人',''), r.get('发布时间',''),
            r.get('投标截止时间','') or r.get('报名截止时间',''),
            r.get('联系人',''), r.get('联系电话',''), r.get('联系邮箱',''),
            r.get('项目概述',''), r.get('公告PDF链接',''), r.get('附件PDF名称',''),
        ]
        write_row(ws1, ri, vals, alt=(ri%2==0))
    for i, w in enumerate([5,55,35,30,18,18,10,15,25,35,80,30], 1):
        ws1.column_dimensions[get_column_letter(i)].width = w
    ws1.row_dimensions[1].height = 22
    ws1.freeze_panes = 'A2'

    # ── Sheet 2：物资明细 ──────────────────────────
    ws2 = wb.create_sheet('物资明细')
    cols2 = ['项目序号','项目名称','招标编号','招标单位',
             '投标截止时间','联系人','联系电话',
             '物资序号','物资名称','型号规格','数量','单位','备注',
             '来源(公告/附件)']
    set_header(ws2, cols2, H2_FILL)

    ri = 2
    mat_total = 0
    no_mat_projects = []

    for r in detail_rows:
        mat_list = filter_material_detail_rows(r.get('_material_rows', []))
        source   = r.get('_mat_source', '')
        if mat_list:
            for mr in mat_list:
                vals = [
                    r.get('_seq',''), r.get('项目名称',''), r.get('招标编号',''),
                    r.get('招标人',''),
                    r.get('投标截止时间','') or r.get('报名截止时间',''),
                    r.get('联系人',''), r.get('联系电话',''),
                    mr.get('序号',''), mr.get('物资名称',''), mr.get('型号规格',''),
                    mr.get('数量',''), mr.get('单位',''), mr.get('备注',''),
                    source,
                ]
                write_row(ws2, ri, vals, alt=(ri%2==0), alt_fill=ALT2)
                ri += 1
                mat_total += 1
        else:
            no_mat_projects.append(r.get('项目名称',''))

    for i, w in enumerate([7,50,30,25,18,10,15,6,45,45,8,8,25,12], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.row_dimensions[1].height = 22
    ws2.freeze_panes = 'H2'

    # ── Sheet 3：PDF原文（备用）────────────────────
    ws3 = wb.create_sheet('PDF原文')
    cols3 = ['序号','项目名称','联系人','联系电话','投标截止时间',
             '公告PDF原文(前3000字)','附件PDF原文(前3000字)']
    set_header(ws3, cols3, PatternFill('solid', fgColor='7B2D8B'))
    for ri3, r in enumerate(summary_rows, 2):
        vals = [
            ri3-1, r.get('项目名称',''), r.get('联系人',''), r.get('联系电话',''),
            r.get('投标截止时间','') or r.get('报名截止时间',''),
            r.get('公告PDF文本','')[:3000],
            r.get('附件PDF文本','')[:3000],
        ]
        write_row(ws3, ri3, vals)
        ws3.row_dimensions[ri3].height = min(200, max(30, len(str(r.get('公告PDF文本','')))//20))
    for i, w in enumerate([5,50,10,15,18,90,90], 1):
        ws3.column_dimensions[get_column_letter(i)].width = w
    ws3.row_dimensions[1].height = 22
    ws3.freeze_panes = 'A2'

    wb.save(OUTPUT_PATH)
    print(f"\n✅ Excel已保存：{OUTPUT_PATH}")
    print(f"   项目汇总：{len(summary_rows)} 条")
    print(f"   物资明细：{mat_total} 行")
    if no_mat_projects:
        print(f"   ⚠️ 以下 {len(no_mat_projects)} 个项目PDF中未解析到结构化物资行：")
        for nm in no_mat_projects:
            print(f"      - {nm[:60]}")


# ─────────────────────────────────────────────
# 主流程
# ─────────────────────────────────────────────
async def collect_data(raw_mode: bool = False):
    print("=" * 65)
    print(" 贵州能源云 招标公告爬取 — 5月3日起 · 货物/物资类")
    print("=" * 65)

    http_session = requests.Session()
    summary_rows = []
    detail_rows  = []

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            channel="msedge",
            headless=False,
            args=['--no-sandbox','--disable-dev-shm-usage','--disable-gpu']
        )
        ctx = await browser.new_context(
            viewport={'width': 1400, 'height': 900},
            user_agent='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
        )
        bpage = await ctx.new_page()

        # 1. 加载首页，建立session
        print("\n[1] 建立session，加载首页...")
        for attempt in range(3):
            try:
                await bpage.goto(BASE_URL + '/#/home',
                                 wait_until='networkidle', timeout=30000)
                await asyncio.sleep(2)
                print(f"  首页加载成功")
                break
            except Exception as e:
                print(f"  第{attempt+1}次失败: {e}")
                await asyncio.sleep(3)

        # 2. 分页获取列表
        print("\n[2] 分页获取招标公告列表...")
        items = await fetch_all_notices(bpage, apply_title_filter=not raw_mode)
        print(f"\n共找到 {len(items)} 个符合条件的物资类招标公告")

        if not items:
            print("❌ 无符合条件的公告")
            await browser.close()
            return [], []

        # 3. 逐项获取详情 + 下载PDF
        print(f"\n[3] 获取 {len(items)} 个项目的详情和PDF...")
        for idx, item in enumerate(items, 1):
            name     = item.get('bidSectionName', '') or item.get('businessName', '')
            trade_id = item['id']
            print(f"\n  [{idx:03d}/{len(items)}] {name[:55]}")

            # 获取详情
            detail_data = await fetch_detail(bpage, trade_id)
            notice = detail_data.get('biddingNotice', {}) if detail_data else {}

            info = {
                '_seq':         idx,
                '项目名称':     notice.get('purchaseProjectName','') or notice.get('businessName','') or name,
                '招标编号':     notice.get('purchaseProjectCode','') or item.get('purchaseProjectCode',''),
                '招标人':       notice.get('tendererName','') or item.get('tendererName',''),
                '发布时间':     ts_to_str(notice.get('releaseTime') or item.get('releaseTime')),
                '报名截止时间': ts_to_str(notice.get('registrationEndTime') or item.get('registrationEndTime')),
                '投标截止时间': ts_to_str(notice.get('bidEndTime') or item.get('bidEndTime')),
                '联系人':       notice.get('contactPerson',''),
                '联系电话':     notice.get('contactNumber',''),
                '联系邮箱':     notice.get('contactEmail',''),
                '项目概述':     notice.get('projectOverview',''),
                '公告PDF链接':  '',
                '附件PDF名称':  '',
                '公告PDF文本':  '',
                '附件PDF文本':  '',
                '_material_rows': [],
                '_mat_source':    '',
            }

            print(f"  联系: {info['联系人']} {info['联系电话']} | 截止: {info['投标截止时间'] or info['报名截止时间']}")

            # 公告PDF
            sig_file = notice.get('signatureFileDto')
            if sig_file:
                info['公告PDF链接'] = sig_file.get('downLoadUrl', '')

            # 附件PDF列表
            remarks_list = notice.get('remarksFileDtoList', [])
            if remarks_list:
                info['附件PDF名称'] = '; '.join(f.get('fileName','') for f in remarks_list)

            # 下载并解析附件（优先附件，附件通常含物资明细表）
            all_file_urls = []
            if remarks_list:
                for rf in remarks_list:
                    u = rf.get('downLoadUrl','')
                    if u:
                        all_file_urls.append(('附件:' + rf.get('fileName',''), u))
            if info['公告PDF链接']:
                all_file_urls.append(('公告PDF', info['公告PDF链接']))

            material_rows = []
            mat_source    = ''

            for (file_label, file_url) in all_file_urls:
                if not file_url:
                    continue
                print(f"  下载 [{file_label}]...", end=' ')
                file_bytes = download_file(file_url, http_session)
                if not file_bytes:
                    print("失败")
                    continue

                lower_label = file_label.lower()
                lower_url = file_url.lower()
                is_excel = any(ext in lower_label or ext in lower_url for ext in ['.xlsx', '.xlsm'])
                is_word = any(ext in lower_label or ext in lower_url for ext in ['.docx', '.doc'])
                is_pdf = '.pdf' in lower_label or '.pdf' in lower_url or file_bytes.lstrip().startswith(b'%PDF')

                if is_excel:
                    rows = extract_excel_material_rows(file_bytes)
                    raw = ''
                    print(f"Excel表格行{len(rows)}")
                elif is_word:
                    rows, raw = extract_word_material_rows(file_bytes)
                    print(f"Word表格行{len(rows)}")
                elif is_pdf:
                    # 保存PDF文件
                    safe_label = re.sub(r'[\\/:*?"<>|]', '_', file_label)
                    pdf_path = os.path.join(PDF_DIR, f"{trade_id}_{safe_label[:30]}.pdf")
                    with open(pdf_path, 'wb') as f:
                        f.write(file_bytes)

                    # 解析
                    result = extract_pdf(file_bytes)
                    raw    = result['raw_text']
                    rows   = result['material_rows']
                    print(f"文本{len(raw)}字 表格行{len(rows)}")
                else:
                    print("非PDF/Excel/Word，跳过")
                    continue

                contact_person, contact_phone = extract_contact_from_text(raw)
                if contact_person and not info.get('联系人'):
                    info['联系人'] = contact_person
                if contact_phone and not info.get('联系电话'):
                    info['联系电话'] = contact_phone

                # 存原文
                if '附件' in file_label:
                    info['附件PDF文本'] = raw[:4000]
                else:
                    info['公告PDF文本'] = raw[:4000]

                # 收集物资行（以找到最多行的附件/公告为准）
                if len(rows) > len(material_rows):
                    material_rows = rows
                    mat_source    = file_label

            info['_material_rows'] = material_rows
            info['_mat_source']    = mat_source
            print(f"  → 物资明细行: {len(material_rows)}")

            summary_rows.append(info)
            detail_rows.append(info)
            await asyncio.sleep(0.3)

        await browser.close()

    print("\n" + "=" * 65)
    return summary_rows, detail_rows


def build_platform_rows(summary_rows: list, detail_rows: list) -> list[dict]:
    rows = []
    for r in detail_rows:
        material_rows = filter_material_detail_rows(r.get('_material_rows', []))
        if not material_rows:
            continue
        deadline = r.get('投标截止时间', '') or r.get('报名截止时间', '')
        for material_index, mr in enumerate(material_rows, 1):
            project_seq = r.get('_seq', '')
            fields = {
                '项目序号': project_seq,
                '项目名称': r.get('项目名称', ''),
                '招标编号': r.get('招标编号', ''),
                '招标单位': r.get('招标人', ''),
                '投标截止时间': deadline,
                '联系人': r.get('联系人', ''),
                '联系电话': r.get('联系电话', ''),
                '物资序号': mr.get('序号', '') or str(material_index),
                '物资名称': mr.get('物资名称', ''),
                '型号规格': mr.get('型号规格', ''),
                '数量': mr.get('数量', ''),
                '单位': mr.get('单位', ''),
                '备注': mr.get('备注', ''),
                '来源(公告/附件)': r.get('_mat_source', ''),
                '公告PDF链接': r.get('公告PDF链接', ''),
                '附件名称': r.get('附件PDF名称', ''),
            }
            rows.append({
                'project_seq': fields['项目序号'],
                'material_seq': fields['物资序号'],
                'platform_no': 2,
                'platform_name': '黔招云平台',
                'project_name': fields['项目名称'],
                'publish_time': r.get('发布时间', ''),
                'deadline': fields['投标截止时间'],
                'contact_person': fields['联系人'],
                'contact': fields['联系电话'],
                'material_name': fields['物资名称'],
                'spec': fields['型号规格'],
                'quantity': fields['数量'],
                'unit': fields['单位'],
                'remark': fields['备注'],
                'detail_url': fields['公告PDF链接'],
                'platform2_fields': fields,
            })
    return rows


def scrape(start_date: str | None = None) -> list[dict]:
    configure_date_filter(start_date)
    summary_rows, detail_rows = asyncio.run(collect_data())
    return build_platform_rows(summary_rows, detail_rows)


def platform2_detail_for_audit(row: dict) -> dict:
    materials = []
    for material in row.get('_material_rows', []):
        materials.append({
            "material_name": material.get("物资名称", ""),
            "spec": material.get("型号规格", ""),
            "quantity": material.get("数量", ""),
            "unit": material.get("单位", ""),
            "remark": material.get("备注", ""),
            "material_fields": dict(material),
        })
    return {
        "project_name": row.get("项目名称", ""),
        "deadline": row.get("投标截止时间", "") or row.get("报名截止时间", ""),
        "contact_person": row.get("联系人", ""),
        "contact": row.get("联系电话", ""),
        "materials": materials,
    }


def scrape_raw(start_date: str | None = None) -> list[dict]:
    configure_date_filter(start_date)
    _, detail_rows = asyncio.run(collect_data(raw_mode=True))
    audit_rows = []
    for row in detail_rows:
        project = {
            "title": row.get("项目名称", ""),
            "publish_time": row.get("发布时间", ""),
            "href": row.get("公告PDF链接", ""),
        }
        audit_rows.append(build_raw_audit_record(
            2, "黔招云平台", project, platform2_detail_for_audit(row)
        ))
    return audit_rows


async def main():
    configure_date_filter()
    summary_rows, detail_rows = await collect_data()
    print(f"\n[4] 生成Excel...")
    save_excel(summary_rows, detail_rows)


if __name__ == '__main__':
    asyncio.run(main())
