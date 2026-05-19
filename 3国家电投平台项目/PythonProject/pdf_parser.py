"""PDF解析工具 - 从详情页提取PDF并解析物资表格"""
import os
import re
import tempfile
import requests
import pdfplumber
from selenium.webdriver.common.by import By

# 禁用SSL警告
requests.packages.urllib3.disable_warnings()


MATERIAL_HEADER_ALIASES = [
    '序号',
    '产品描述',
    '物资名称',
    '采购数量',
    '计量单位',
    '税率',
    '交付时间',
    '交货时间',
    '交货地点',
    '采购需求单位',
    '行项目备注',
    '备注',
]

WATERMARK_CHARS = '国家电投电子商务平台'
INLINE_WATERMARK_CHARS = '国家电投电子商务平台'
WATERMARK_TEXT = '国家电投电子商务平台'


def get_pdf_url(driver):
    """从当前上下文获取PDF文件URL"""
    # 方法1: PDF.js全局变量
    for js in ["return PDFViewerApplication.url",
                "return PDFViewerApplication.baseUrl"]:
        try:
            url = driver.execute_script(js)
            if url:
                print(f"    [PDF] PDF.js变量获取到URL")
                return url
        except:
            continue
    # 方法2: embed/object标签
    for tag, attr in [('embed', 'src'), ('object', 'data')]:
        for el in driver.find_elements(By.TAG_NAME, tag):
            val = el.get_attribute(attr) or ""
            if val:
                print(f"    [PDF] <{tag}>标签获取到URL")
                return val
    return None


def find_pdf_url(driver):
    """搜索当前上下文及嵌套iframe中的PDF URL"""
    url = get_pdf_url(driver)
    if url:
        return url
    # 尝试嵌套iframe
    iframes = driver.find_elements(By.TAG_NAME, "iframe")
    for i, ifr in enumerate(iframes):
        try:
            driver.switch_to.frame(ifr)
            url = get_pdf_url(driver)
            if url:
                driver.switch_to.parent_frame()
                return url
            driver.switch_to.parent_frame()
        except:
            try:
                driver.switch_to.parent_frame()
            except:
                pass
    return None


def download_and_parse_pdf(pdf_url, driver):
    """下载PDF并用pdfplumber提取物资表格"""
    cookies = {c['name']: c['value'] for c in driver.get_cookies()}
    if pdf_url.startswith('/'):
        from urllib.parse import urlparse
        p = urlparse(driver.current_url)
        pdf_url = f"{p.scheme}://{p.netloc}{pdf_url}"
    print(f"    下载PDF: {pdf_url[:80]}...")
    try:
        resp = requests.get(
            pdf_url, cookies=cookies, timeout=30, verify=False)
    except Exception as e:
        print(f"    [ERR] 下载异常: {e}")
        return []
    if resp.status_code != 200:
        print(f"    [ERR] HTTP {resp.status_code}")
        return []
    tmp = tempfile.mktemp(suffix='.pdf')
    with open(tmp, 'wb') as f:
        f.write(resp.content)
    print(f"    PDF大小: {len(resp.content)} bytes")
    try:
        return _extract_tables(tmp)
    finally:
        try:
            os.unlink(tmp)
        except:
            pass


def download_and_extract_pdf_detail(pdf_url, driver):
    """Download the detail PDF and extract project-level fields from text."""
    cookies = {c['name']: c['value'] for c in driver.get_cookies()}
    if pdf_url.startswith('/'):
        from urllib.parse import urlparse
        p = urlparse(driver.current_url)
        pdf_url = f"{p.scheme}://{p.netloc}{pdf_url}"
    print(f"    读取PDF项目字段: {pdf_url[:80]}...")
    try:
        resp = requests.get(
            pdf_url, cookies=cookies, timeout=30, verify=False)
    except Exception as e:
        print(f"    [ERR] PDF字段读取下载异常: {e}")
        return {}
    if resp.status_code != 200:
        print(f"    [ERR] PDF字段读取 HTTP {resp.status_code}")
        return {}
    tmp = tempfile.mktemp(suffix='.pdf')
    with open(tmp, 'wb') as f:
        f.write(resp.content)
    try:
        text = _extract_pdf_text(tmp)
        return _parse_pdf_detail_text(text)
    finally:
        try:
            os.unlink(tmp)
        except:
            pass


def _extract_pdf_text(pdf_path):
    parts = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ''
            if text:
                parts.append(text)
    return '\n'.join(parts)


def _parse_pdf_detail_text(text):
    clean_text = _clean_pdf_detail_text(text)
    return {
        'project_name': _extract_pdf_labeled_value(clean_text, '采购单名称'),
        'quote_deadline': _extract_pdf_labeled_value(clean_text, '报价截止时间'),
        'purchase_deadline': _extract_pdf_labeled_value(clean_text, '购标截止时间'),
        'contact_person': _extract_pdf_labeled_value(clean_text, '采购执行人'),
        'contact': _extract_pdf_labeled_value(clean_text, '采购执行人联系方式'),
    }


def _clean_pdf_detail_text(text):
    lines = []
    for line in str(text or '').splitlines():
        line = _clean_pdf_cell(line)
        if not line:
            continue
        if line in {'国', '家', '电', '投', '电 子 商 务 平 台', '电子商务平台'}:
            continue
        if re.fullmatch(r'[国家电投电子商务平台\s]+', line):
            continue
        lines.append(line)
    return '\n'.join(lines)


def _extract_pdf_labeled_value(text, label):
    escaped = re.escape(label)
    patterns = [
        rf'[一二三四五六七八九十]+、{escaped}[：:]\s*([^\n\r]+)',
        rf'{escaped}[：:]\s*([^\n\r]+)',
    ]
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            return _trim_pdf_labeled_value(match.group(1))
    return ''


def _trim_pdf_labeled_value(value):
    text = str(value or '').strip()
    text = re.split(
        r'\s+(?:[一二三四五六七八九十]+、)?(?:采购单名称|报价截止时间|报价有效期|采购执行单位|采购执行人联系方式|采购执行人|购标截止时间|询价类型|采购数量|计量单位)',
        text,
        maxsplit=1,
    )[0].strip()
    return text


def _extract_tables(pdf_path):
    """从PDF提取物资表格数据"""
    kw = ['产品描述', '物资名称', '采购数量']
    materials = []
    last_headers = []
    with pdfplumber.open(pdf_path) as pdf:
        for pn, page in enumerate(pdf.pages):
            for table in _extract_tables_from_page(page, pn + 1):
                rows = [
                    [_clean_pdf_cell(cell) for cell in row]
                    for row in table
                    if row and any(_clean_pdf_cell(cell) for cell in row)
                ]
                if not rows:
                    continue

                first_row = [_clean_pdf_header(cell) for cell in rows[0]]
                if _is_material_header(first_row, kw):
                    headers = first_row
                    data_rows = rows[1:]
                    last_headers = headers
                    print(f"    [TBL] 第{pn+1}页找到物资表格")
                    print(f"    表头: {headers}")
                elif last_headers and _looks_like_continuation_table(rows, last_headers):
                    headers = last_headers
                    data_rows = rows
                    print(f"    [TBL] 第{pn+1}页按上一页表头解析续表")
                else:
                    continue

                for row in data_rows:
                    if not _looks_like_material_row(row):
                        continue
                    item = {}
                    for i, h in enumerate(headers):
                        if i < len(row) and row[i] and h:
                            item[h] = row[i]
                    if item:
                        materials.append(item)
    print(f"    [OK] PDF提取 {len(materials)} 条物资")
    for m in materials[:3]:
        print(f"      {m}")
    return materials


def _extract_tables_from_page(page, page_no):
    """Extract tables after removing probable watermark chars, with fallback."""
    try:
        filtered_page, removed_count = _filter_probable_watermark_chars(page)
        tables = filtered_page.extract_tables() or []
        if tables:
            if removed_count:
                print(f"    [PDF] 第{page_no}页过滤疑似水印字符 {removed_count} 个")
            return tables
        return page.extract_tables() or []
    except Exception as exc:
        print(f"    [WARN] 第{page_no}页水印预过滤失败，回退原页解析: {exc}")
        return page.extract_tables() or []


def _filter_probable_watermark_chars(page):
    """Remove watermark chars by PDF char attributes before table parsing."""
    watermark_keys = {
        _char_key(char)
        for char in getattr(page, 'chars', [])
        if _is_probable_watermark_char(char)
    }
    if not watermark_keys:
        return page, 0
    return page.filter(lambda obj: _char_key(obj) not in watermark_keys), len(watermark_keys)


def _char_key(obj):
    return (
        obj.get('object_type'),
        obj.get('text'),
        round(float(obj.get('x0', 0)), 2),
        round(float(obj.get('top', 0)), 2),
        round(float(obj.get('x1', 0)), 2),
        round(float(obj.get('bottom', 0)), 2),
    )


def _is_probable_watermark_char(char):
    text = char.get('text', '')
    if text not in WATERMARK_TEXT:
        return False
    if char.get('object_type') != 'char':
        return False
    return (
        _is_rotated_char(char)
        or _is_large_watermark_char(char)
        or _is_light_colored_char(char)
    )


def _is_rotated_char(char):
    return char.get('upright') is False


def _is_large_watermark_char(char):
    try:
        return float(char.get('size') or 0) >= 14
    except (TypeError, ValueError):
        return False


def _is_light_colored_char(char):
    color = char.get('non_stroking_color')
    if not isinstance(color, (list, tuple)) or not color:
        return False
    numeric = [value for value in color if isinstance(value, (int, float))]
    if not numeric:
        return False
    if max(numeric) > 1:
        numeric = [value / 255 for value in numeric]
    return len(numeric) >= 3 and min(numeric[:3]) >= 0.55


def _clean_pdf_cell(value):
    if value is None:
        return ''
    text = str(value).strip().replace('\n', ' ')
    text = re.sub(r'\s+', ' ', text)
    text = _remove_isolated_watermark_chars(text)
    text = re.sub(r'(?<=[\u4e00-\u9fa5])\s+(?=[\u4e00-\u9fa5])', '', text)
    return _repair_common_watermark_splits(text).strip()


def _clean_pdf_header(value):
    text = _clean_pdf_cell(value).replace(' ', '')
    if not text:
        return ''
    for alias in MATERIAL_HEADER_ALIASES:
        if alias in text:
            return alias
    return text


def _remove_isolated_watermark_chars(text):
    """Remove watermark chars only when they are isolated by whitespace."""
    if not text:
        return ''
    chars = re.escape(WATERMARK_CHARS)
    text = re.sub(rf'(?<![\u4e00-\u9fa5A-Za-z0-9])[{chars}](?=\s)', '', text)
    text = re.sub(rf'(?<=\s)[{chars}](?![\u4e00-\u9fa5A-Za-z0-9])', '', text)
    return re.sub(r'\s+', ' ', text)


def _repair_common_watermark_splits(text):
    """Fix high-confidence corruptions caused by watermark overlays."""
    replacements = {
        '电投动': '电动',
        '电 投 ': '',
        '家 国 ': '',
    }
    for old, new in replacements.items():
        text = text.replace(old, new)
    text = _remove_inline_watermark_chars_from_codes(text)
    return re.sub(r'\s+', ' ', text)


def _remove_inline_watermark_chars_from_codes(text):
    text = re.sub(r'(?<=[A-Za-z0-9|/_.+-])平台(?=[A-Za-z0-9|/_.+-])', '', text)
    text = re.sub(r'(?<=[A-Za-z0-9|/_.+-])平台(?=\s*[A-Za-z0-9|/_.+-])', '', text)
    text = re.sub(r'(?<=[A-Za-z0-9|/_.+-]\s)平台(?=[A-Za-z0-9|/_.+-])', '', text)
    chars = re.escape(INLINE_WATERMARK_CHARS)
    text = re.sub(rf'(?<=[A-Za-z0-9|/_.+-])[{chars}](?=[A-Za-z0-9|/_.+-])', '', text)
    text = re.sub(rf'(?<=[A-Za-z0-9|/_.+-])[{chars}](?=\s*[A-Za-z0-9|/_.+-])', '', text)
    text = re.sub(rf'(?<=[A-Za-z0-9|/_.+-]\s)[{chars}](?=[A-Za-z0-9|/_.+-])', '', text)
    return text


def _is_material_header(headers, keywords):
    header_text = '|'.join(headers)
    return any(keyword in header_text for keyword in keywords)


def _looks_like_continuation_table(rows, headers):
    if not rows or not headers:
        return False
    first_row_as_headers = [_clean_pdf_header(cell) for cell in rows[0]]
    if _is_material_header(first_row_as_headers, ['产品描述', '物资名称', '采购数量']):
        return False
    max_cols = max(len(row) for row in rows)
    if max_cols < min(len(headers), 3):
        return False
    return any(_looks_like_material_row(row) for row in rows[:5])


def _looks_like_material_row(row):
    values = [_clean_pdf_cell(cell) for cell in row]
    if not any(values):
        return False
    row_text = ''.join(values)
    if any(label in row_text for label in ['合计', '说明', '采购人', '报价人']):
        return False
    if values[0] and values[0].isdigit():
        return True
    return len([value for value in values if value]) >= 3
