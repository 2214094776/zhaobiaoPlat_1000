"""
大唐电商平台（犀维网）非招标公告爬取 - 2026-05-06 版
筛选：发布时间 >= 5月3日 的物资采购类项目
排除：工程、安装、检修、咨询、报告编制、服务等非物资类
输出：详细Excel，含物资明细行
"""
import asyncio, sys, json, re, os, io
from datetime import datetime, date
from pathlib import Path
from urllib.parse import urljoin

sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from playwright.async_api import async_playwright
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT_DIR = Path(__file__).resolve().parents[1]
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

BASE_URL    = "https://www.cweme.cn"
LIST_API    = "/cweme-index/indexController/getList"
DETAIL_BASE = "/cweme-index/webpage/jsp/fzbggDetail.jsp"
OUTPUT_PATH = str(ROOT_DIR / "fzb_notices_0506.xlsx")

# ── 筛选日期：5月8日及之后 ──────────────────────────────
FILTER_DATE = COMMON_DATE_FILTER


def configure_date_filter(start_date=None) -> date:
    """Use the shared DATE_FILTER/start-date for this legacy scraper."""
    global FILTER_DATE
    FILTER_DATE = parse_date_filter(start_date)
    print(f"[平台1] 筛选开始日期: {FILTER_DATE.isoformat()}")
    return FILTER_DATE

# ── 物资类关键词（命中 → 纳入）──────────────────────────
INCLUDE_KW = [
    '五金','耗材','物资','备品','备件','工具','配件','零件','器材',
    '螺栓','螺母','螺丝','螺钉','螺帽','垫片','密封件','密封圈','密封垫',
    '阀门','管件','管道','弯头','三通','法兰','接头',
    '润滑油','润滑脂','黄油','机油','液压油','齿轮油','变压器油',
    '轴承','皮带','链条','联轴器','减速机',
    '电缆','电线','电器','电气','开关','继电器','接触器','断路器',
    '仪表','仪器','传感器','变送器','流量计','压力表','温度计',
    '泵','电机','风机','压缩机','变频器','电动机',
    '过滤','滤芯','滤网','过滤器',
    '清洗剂','溶剂','化学品','试剂',
    '绝缘子','瓷瓶','避雷器',
    '焊条','焊丝','焊剂',
    '砂轮','砂纸','切割片','磨片',
    '劳保','手套','安全帽','工作服','防护服','防护面罩','护目镜',
    '消防','灭火器','消防管',
    '包装材料','包装袋',
    '钢材','钢板','钢管','角钢','槽钢','工字钢',
    '螺旋桨','叶片','叶轮',
    '轮胎','刹车','制动',
    '磨煤机','球磨机','破碎机',
    '隔热材料','保温材料','耐火材料','耐磨材料',
    '浮球','浮阀',
    '材料','物料','工业品','采购',
]
# ── 排除关键词（命中 → 排除）────────────────────────────
EXCLUDE_KW = [
    '工程','安装','施工','改造项目','建设项目','建筑',
    '检修','大修','维修','维护','抢修','技改',
    '咨询','可行性','研究报告','设计','勘察','监理',
    '服务','外委','外包','承包','运营','运维',
    '租赁','租用','出租',
    '招标代理','造价',
    '绿化','园林','清洁',
    '培训','技术服务',
    '保险','合同','框架',
]

def is_material(title: str) -> bool:
    return is_material_candidate_title(title)

def ts(s: str) -> str:
    return s.strip() if s else ''


# ──────────────────────────────────────────────────────────
# 物资清单解析
# ──────────────────────────────────────────────────────────
def parse_material_from_cells(cell_vals: list) -> dict:
    """从表格行（td文本列表）解析物资行"""
    if len(cell_vals) < 3:
        return None
    seq  = cell_vals[0] if len(cell_vals)>0 else ''
    name = cell_vals[1] if len(cell_vals)>1 else ''
    qty  = cell_vals[2] if len(cell_vals)>2 else ''
    unit = cell_vals[3] if len(cell_vals)>3 else ''
    rate = cell_vals[4] if len(cell_vals)>4 else ''
    need = cell_vals[5] if len(cell_vals)>5 else ''
    deli = cell_vals[6] if len(cell_vals)>6 else ''
    note = cell_vals[8] if len(cell_vals)>8 else (cell_vals[7] if len(cell_vals)>7 else '')
    # 拆分产品描述
    if '|' in name:
        parts = name.split('|')
        mat_name = parts[0].strip()
        spec     = '|'.join(p.strip() for p in parts[1:] if p.strip())
    else:
        mat_name = name.strip()
        spec = ''
    if is_non_material_detail_name(mat_name):
        return None
    return {
        '物资序号': seq,
        '物资名称': mat_name,
        '型号规格': spec,
        '数量':   qty,
        '单位':   unit,
        '需用日期': need,
        '交货地点': deli,
        '备注':   note,
    }


def parse_pdf_material_rows(pdf_bytes: bytes) -> list[dict]:
    try:
        import pdfplumber
    except ImportError:
        print("    [WARN] 未安装 pdfplumber，跳过 PDF 解析", end=' ')
        return []

    material_rows = []
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for page in pdf.pages:
                for table in page.extract_tables() or []:
                    if not table or len(table) < 2:
                        continue
                    headers = [ts(cell) for cell in table[0]]
                    header_text = "".join(headers)
                    if not any(key in header_text for key in ["物资", "产品", "名称", "规格", "型号", "数量", "单位"]):
                        continue

                    def find_col(keys):
                        for idx, header in enumerate(headers):
                            if any(key in header for key in keys):
                                return idx
                        return -1

                    ci_seq = find_col(["序号", "编号", "No", "NO"])
                    ci_name = find_col(["物资", "产品", "名称", "品名", "描述"])
                    ci_spec = find_col(["规格", "型号", "参数"])
                    ci_qty = find_col(["数量", "采购量"])
                    ci_unit = find_col(["单位", "计量"])
                    ci_need = find_col(["需用日期", "交付", "交货时间"])
                    ci_place = find_col(["交货地点", "到货地点"])
                    ci_remark = find_col(["备注", "说明"])
                    if ci_name < 0:
                        continue
                    for row in table[1:]:
                        values = [ts(cell) for cell in row]
                        name = values[ci_name] if ci_name < len(values) else ""
                        if not name or any(key in name for key in ["物资名称", "产品名称", "名称"]):
                            continue
                        if is_non_material_detail_name(name):
                            continue

                        def cell(index):
                            return values[index] if 0 <= index < len(values) else ""

                        material_rows.append({
                            "物资序号": cell(ci_seq),
                            "物资名称": name,
                            "型号规格": cell(ci_spec),
                            "数量": cell(ci_qty),
                            "单位": cell(ci_unit),
                            "需用日期": cell(ci_need),
                            "交货地点": cell(ci_place),
                            "备注": cell(ci_remark),
                        })
    except Exception as exc:
        print(f"    [WARN] PDF解析失败: {exc}", end=' ')
    return material_rows


def dedupe_material_rows(rows: list[dict]) -> list[dict]:
    deduped = []
    seen = set()
    for row in rows:
        key = (
            row.get("物资名称", ""),
            row.get("型号规格", ""),
            row.get("数量", ""),
            row.get("单位", ""),
        )
        if key in seen:
            continue
        seen.add(key)
        deduped.append(row)
    return deduped


async def extract_pdf_materials_from_page(page) -> list[dict]:
    try:
        pdf_urls = await page.evaluate("""
        () => Array.from(document.querySelectorAll('a[href], iframe[src], embed[src], object[data]'))
            .map(el => el.href || el.src || el.data || '')
            .filter(Boolean)
        """)
    except Exception:
        return []

    material_rows = []
    seen = set()
    for raw_url in pdf_urls:
        absolute = urljoin(BASE_URL, raw_url)
        lower = absolute.lower()
        if absolute in seen:
            continue
        if ".pdf" not in lower and not any(key in lower for key in ["download", "file"]):
            continue
        seen.add(absolute)
        try:
            response = await page.request.get(absolute, timeout=40000)
            if not response.ok:
                continue
            body = await response.body()
        except Exception as exc:
            print(f"    [WARN] PDF下载失败: {exc}", end=' ')
            continue
        if len(body) < 500 or not body.lstrip().startswith(b"%PDF"):
            continue
        rows = parse_pdf_material_rows(body)
        print(f"    [PDF] 提取{len(rows)}行", end=' ')
        material_rows.extend(rows)
    return dedupe_material_rows(material_rows)

def parse_detail_fields(body_text: str) -> dict:
    """从详情页文本提取结构化字段"""
    r = {
        '项目名称':'', '采购单编号':'', '采购单位':'', '报价截止时间':'',
        '报价有效期':'', '组织形式':'', '采购执行人':'', '联系方式':'',
        '询比采购类型':'', '付款方式':'', '其他说明':'', '发布日期':'',
    }
    for line in body_text.split('\n'):
        line = line.strip()
        for pat, key in [
            (r'采购单名称[：:]\s*(.+)',   '项目名称'),
            (r'采购单编号[：:]\s*(.+)',   '采购单编号'),
            (r'采购单位[：:]\s*(.+)',     '采购单位'),
            (r'报价截止时间[：:]\s*(.+)', '报价截止时间'),
            (r'报价有效期[：:]\s*(.+)',   '报价有效期'),
            (r'组织形式[：:]\s*(.+)',     '组织形式'),
            (r'采购执行人[：:](?!\s*联系)\s*(.+)', '采购执行人'),
            (r'(?:采购执行人)?联系方式[：:]\s*(.+)', '联系方式'),
            (r'询比采购类型[：:]\s*(.+)', '询比采购类型'),
            (r'付款方式[：:]\s*(.+)',     '付款方式'),
            (r'其他内容[：:]\s*(.+)',     '其他说明'),
            (r'发布日期[：:]\s*(.+)',     '发布日期'),
        ]:
            m = re.search(pat, line)
            if m and not r[key]:
                r[key] = m.group(1).strip()
    return r


async def extract_detail(page, item_id: str, title: str, browser) -> dict:
    """访问详情页，提取字段 + 物资表格行"""
    url = f"{BASE_URL}{DETAIL_BASE}?id={item_id}"
    try:
        await page.goto(url, wait_until='domcontentloaded', timeout=25000)
    except:
        try:
            await page.wait_for_load_state('domcontentloaded', timeout=8000)
        except:
            pass
    await asyncio.sleep(1.5)  # 等待JS渲染

    try:
        body_text = await page.inner_text('body')
    except:
        body_text = ''

    fields = parse_detail_fields(body_text)
    if not fields['项目名称']:
        fields['项目名称'] = title

    # 解析物资表格
    material_rows = []
    try:
        tables = await page.query_selector_all('table')
        for tbl in tables:
            tbl_text = (await tbl.inner_text()).strip()
            if len(tbl_text) < 10:
                continue
            tbl_rows = await tbl.query_selector_all('tr')
            for tr in tbl_rows:
                cells = await tr.query_selector_all('td')
                if not cells:
                    continue
                cell_vals = [(await c.inner_text()).strip() for c in cells]
                # 序号列为数字，且至少有3列
                if len(cell_vals) >= 3 and cell_vals[0].isdigit():
                    parsed = parse_material_from_cells(cell_vals)
                    if parsed:
                        material_rows.append(parsed)
    except Exception as e:
        print(f"    [表格解析警告] {e}", end=' ')

    pdf_rows = await extract_pdf_materials_from_page(page)
    if pdf_rows:
        material_rows = dedupe_material_rows(material_rows + pdf_rows)

    fields['material_rows'] = material_rows
    fields['原始表格文本'] = body_text
    return fields


async def fetch_all_items(page, apply_title_filter: bool = True) -> list:
    """
    分页调用 getList，从前往后翻（正序）
    数据按发布时间倒序，最新的在最前面（第1页就是最新的）
    遇到早于5月8日的项目立即停止
    """
    import requests
    print("  获取总数...", end=' ', flush=True)
    api_url = BASE_URL + '/cweme-index/indexController/getList'
    
    try:
        resp = requests.post(api_url, 
            data='limit=50&page=1&messagetype=4&message_title=&purchase_unit=&purchase_type=0&purchase_code=&startDate=&endDate=',
            headers={'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8'},
            timeout=30)
        first_result = resp.json()
    except Exception as e:
        print(f"API请求失败: {e}")
        return []
    
    total = first_result.get('count', 0)
    if total == 0:
        print("无数据")
        return []
    print(f"总共{total}条，5月8日及之后的在最前面")

    all_items = []
    page_num   = 1  # 从第1页开始（最新的在最前面）
    stop_flag  = False

    while not stop_flag:
        print(f"  第{page_num}页...", end=' ', flush=True)
        try:
            resp = requests.post(api_url, 
                data=f'limit=50&page={page_num}&messagetype=4&message_title=&purchase_unit=&purchase_type=0&purchase_code=&startDate=&endDate=',
                headers={'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8'},
                timeout=30)
            result = resp.json()
        except Exception as e:
            print(f"API请求失败: {e}")
            break
        
        rows = result.get('data', [])
        if not rows:
            print("无数据，停止")
            break

        hit_count = 0
        for item in rows:
            pub_str = item.get('publish_time','')
            if not pub_str: continue
            try:
                pub_date = datetime.strptime(pub_str[:10], '%Y-%m-%d').date()
            except:
                continue
            
            # 遇到早于5月8日的项目，停止
            if pub_date < FILTER_DATE:
                print(f"遇到{FILTER_DATE}之前的项目，停止")
                stop_flag = True
                break
            
            # 符合条件且是物资类
            if not apply_title_filter or is_material(item.get('message_title','')):
                all_items.append(item)
                hit_count += 1

        print(f"本页{len(rows)}条 命中{hit_count} 累计{len(all_items)}")
        
        # 停止翻页
        if stop_flag or len(rows) < 50:
            break

        page_num += 1
        await asyncio.sleep(0.3)

    return all_items


# ────────────────────────────────────────────────────────
def save_excel(header_rows: list, detail_rows: list):
    wb = openpyxl.Workbook()

    H_FILL = PatternFill('solid', fgColor='1F4E79')
    H_FONT = Font(color='FFFFFF', bold=True, size=10, name='微软雅黑')
    N_FONT = Font(size=10, name='微软雅黑')
    ALT    = PatternFill('solid', fgColor='DCE6F1')
    THIN   = Side(style='thin', color='BFBFBF')
    BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

    def set_header(ws, cols):
        for ci, c in enumerate(cols, 1):
            cell = ws.cell(1, ci, c)
            cell.fill = H_FILL; cell.font = H_FONT
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border = BORDER

    def write_row(ws, ri, vals, alt=False):
        fill = ALT if alt else PatternFill(fill_type=None)
        for ci, v in enumerate(vals, 1):
            cell = ws.cell(ri, ci, str(v) if v is not None else '')
            cell.font  = N_FONT
            cell.alignment = Alignment(wrap_text=True, vertical='top')
            cell.border = BORDER
            if alt: cell.fill = fill

    # ── Sheet 1：项目汇总 ───────────────────────────────
    ws1 = wb.active
    ws1.title = '项目汇总'
    cols1 = ['序号','项目名称','采购单编号','采购单位','发布时间',
             '报价截止时间','采购执行人','联系方式','询比采购类型',
             '付款方式','其他说明','详情链接']
    set_header(ws1, cols1)
    for ri, r in enumerate(header_rows, 2):
        vals = [
            ri-1,
            r.get('项目名称',''),  r.get('采购单编号',''),
            r.get('采购单位',''),  r.get('发布时间',''),
            r.get('报价截止时间',''), r.get('采购执行人',''),
            r.get('联系方式',''),  r.get('询比采购类型',''),
            r.get('付款方式',''),  r.get('其他说明',''),
            r.get('详情链接',''),
        ]
        write_row(ws1, ri, vals, alt=(ri%2==0))

    for i,w in enumerate([5,55,28,30,18,18,12,18,14,20,35,60],1):
        ws1.column_dimensions[get_column_letter(i)].width = w
    ws1.row_dimensions[1].height = 22
    ws1.freeze_panes = 'A2'

    # ── Sheet 2：物资明细表 ──────────────────────────────
    ws2 = wb.create_sheet('物资明细')
    cols2 = ['项目序号','项目名称','采购单编号','采购单位',
             '报价截止时间','联系方式',
             '物资序号','物资名称','型号规格','数量','单位','需用日期','交货地点','备注']
    set_header(ws2, cols2)

    ri = 2
    for r in detail_rows:
        mrows = filter_material_detail_rows(r.get('_material_rows', []))
        if mrows:
            for mr in mrows:
                vals = [
                    r.get('_seq',''), r.get('项目名称',''), r.get('采购单编号',''),
                    r.get('采购单位',''), r.get('报价截止时间',''), r.get('联系方式',''),
                    mr.get('物资序号',''), mr.get('物资名称',''), mr.get('型号规格',''),
                    mr.get('数量',''), mr.get('单位',''), mr.get('需用日期',''),
                    mr.get('交货地点',''), mr.get('备注',''),
                ]
                write_row(ws2, ri, vals, alt=(ri%2==0))
                ri += 1

    for i,w in enumerate([7,50,28,28,18,18,6,45,45,8,8,18,25,30],1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.row_dimensions[1].height = 22
    ws2.freeze_panes = 'G2'

    wb.save(OUTPUT_PATH)
    print(f"✅ Excel已保存：{OUTPUT_PATH}")


# ═══════════════════════════════════════════════════════
async def collect_data(raw_mode: bool = False):
    print("="*60)
    print(" 犀维网 非招标公告爬取 — 5月3日起 · 物资采购类")
    print("="*60)

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            channel="msedge",
            headless=False,
            args=['--no-sandbox','--disable-dev-shm-usage','--disable-gpu']
        )
        ctx = await browser.new_context(
            viewport={'width':1280,'height':900},
            user_agent='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120'
        )
        list_page   = await ctx.new_page()
        detail_page = await ctx.new_page()

        # ── 1. 初始化 session ────────────────────────────
        print("\n[1] 建立会话...")
        for attempt in range(3):
            try:
                await list_page.goto(
                    BASE_URL + '/cweme-index/webpage/jsp/fzbggList.jsp',
                    wait_until='domcontentloaded', timeout=30000
                )
                await asyncio.sleep(3)
                break
            except Exception as e:
                print(f"  第{attempt+1}次加载失败: {e}，重试...")
                await asyncio.sleep(2)

        # ── 2. 获取列表 ──────────────────────────────────
        print("\n[2] 分页获取列表...")
        items = await fetch_all_items(list_page, apply_title_filter=not raw_mode)
        print(f"\n共找到 {len(items)} 个符合条件的物资项目")

        if not items:
            print("❌ 无符合条件的项目")
            await browser.close()
            return [], []

        # ── 3. 逐项抓取详情 ──────────────────────────────
        print(f"\n[3] 访问 {len(items)} 个详情页...")
        header_rows, detail_rows = [], []

        for idx, item in enumerate(items, 1):
            iid   = item['id']
            title = item.get('message_title','')
            pub   = item.get('publish_time','')
            print(f"  [{idx:03d}/{len(items)}] {title[:50]}...", end=' ', flush=True)

            fields = await extract_detail(detail_page, iid, title, browser)
            mat_count = len(fields.get('material_rows', []))
            print(f"截止={fields.get('报价截止时间','?')[:10]} 联系={fields.get('联系方式','?')[:15]} 物资行={mat_count}")

            hr = {
                '项目名称':     fields.get('项目名称') or title,
                '采购单编号':   fields.get('采购单编号') or item.get('purchase_code',''),
                '采购单位':     fields.get('采购单位') or item.get('purchase_unit',''),
                '发布时间':     pub,
                '报价截止时间': fields.get('报价截止时间') or item.get('deadline',''),
                '采购执行人':   fields.get('采购执行人',''),
                '联系方式':     fields.get('联系方式',''),
                '询比采购类型': fields.get('询比采购类型',''),
                '付款方式':     fields.get('付款方式',''),
                '其他说明':     fields.get('其他说明',''),
                '详情链接':     f"{BASE_URL}{DETAIL_BASE}?id={iid}",
            }
            header_rows.append(hr)

            dr = dict(hr)
            dr['_seq']          = idx
            dr['_material_rows'] = fields.get('material_rows', [])
            detail_rows.append(dr)

        await browser.close()

    total_mat = sum(len(r.get('_material_rows',[])) for r in detail_rows)
    print(f"\n{'='*60}")
    print(f"✅ 完成！共 {len(header_rows)} 个项目，物资明细 {total_mat} 行")
    print('='*60)
    return header_rows, detail_rows


def build_platform_rows(header_rows: list, detail_rows: list) -> list[dict]:
    rows = []
    for r in detail_rows:
        material_rows = filter_material_detail_rows(r.get('_material_rows', []))
        if not material_rows:
            continue
        for material_index, mr in enumerate(material_rows, 1):
            project_seq = r.get('_seq', '')
            fields = {
                '项目序号': project_seq,
                '项目名称': r.get('项目名称', ''),
                '采购单编号': r.get('采购单编号', ''),
                '采购单位': r.get('采购单位', ''),
                '报价截止时间': r.get('报价截止时间', ''),
                '联系方式': r.get('联系方式', ''),
                '物资序号': mr.get('物资序号', '') or str(material_index),
                '物资名称': mr.get('物资名称', ''),
                '型号规格': mr.get('型号规格', ''),
                '数量': mr.get('数量', ''),
                '单位': mr.get('单位', ''),
                '需用日期': mr.get('需用日期', ''),
                '交货地点': mr.get('交货地点', ''),
                '备注': mr.get('备注', ''),
                '详情链接': r.get('详情链接', ''),
            }
            rows.append({
                'project_seq': fields['项目序号'],
                'material_seq': fields['物资序号'],
                'platform_no': 1,
                'platform_name': '大唐电子商务平台',
                'project_name': fields['项目名称'],
                'publish_time': r.get('发布时间', ''),
                'deadline': fields['报价截止时间'],
                'contact': fields['联系方式'],
                'material_name': fields['物资名称'],
                'spec': fields['型号规格'],
                'quantity': fields['数量'],
                'unit': fields['单位'],
                'remark': fields['备注'],
                'detail_url': fields['详情链接'],
                'platform1_fields': fields,
            })
    return rows


def scrape(start_date: str | None = None) -> list[dict]:
    configure_date_filter(start_date)
    header_rows, detail_rows = asyncio.run(collect_data())
    return build_platform_rows(header_rows, detail_rows)


def platform1_detail_for_audit(row: dict) -> dict:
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
        "deadline": row.get("报价截止时间", ""),
        "contact": row.get("联系方式", ""),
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
            "href": row.get("详情链接", ""),
        }
        audit_rows.append(build_raw_audit_record(
            1, "大唐电子商务平台", project, platform1_detail_for_audit(row)
        ))
    return audit_rows


async def main():
    configure_date_filter()
    header_rows, detail_rows = await collect_data()
    print(f"\n[4] 生成Excel...")
    save_excel(header_rows, detail_rows)
    print(f"📁 {OUTPUT_PATH}")


if __name__ == '__main__':
    asyncio.run(main())
