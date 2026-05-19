"""
多平台采购数据合并脚本 v2 - 2026-05-08 版
分表单合并：每个平台独立一个sheet，避免错行
输出：汇总数据_日期.xlsx
"""
import sys, os
from datetime import datetime

sys.stdout.reconfigure(encoding='utf-8', errors='replace')

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# 输出目录（自动使用当天日期）
TODAY = datetime.now().strftime('%m%d')
OUTPUT_DIR = rf"C:\Users\ruby1\WorkBuddy\20260506221341"

# 输入文件（优先使用当天日期，兼容旧文件）
GZNY_FILE_TODAY = os.path.join(OUTPUT_DIR, f"gzny_notices_{TODAY}.xlsx")
GZNY_FILE_OLD   = os.path.join(OUTPUT_DIR, f"gzny_notices_0506.xlsx")
GZNY_FILE = GZNY_FILE_TODAY if os.path.exists(GZNY_FILE_TODAY) else GZNY_FILE_OLD

FZB_FILE_TODAY  = os.path.join(OUTPUT_DIR, f"fzb_notices_{TODAY}.xlsx")
FZB_FILE_OLD    = os.path.join(OUTPUT_DIR, f"fzb_notices_0506.xlsx")
FZB_FILE = FZB_FILE_TODAY if os.path.exists(FZB_FILE_TODAY) else FZB_FILE_OLD

SPIC_FILE_TODAY = os.path.join(OUTPUT_DIR, f"spic_notices_{TODAY}.xlsx")
SPIC_FILE_OLD   = os.path.join(OUTPUT_DIR, f"spic_notices_0506.xlsx")

SPIC_FILE = SPIC_FILE_TODAY if os.path.exists(SPIC_FILE_TODAY) else (SPIC_FILE_OLD if os.path.exists(SPIC_FILE_OLD) else SPIC_FILE_GUODI)

OUTPUT_FILE = os.path.join(OUTPUT_DIR, f"汇总数据_{TODAY}_new.xlsx")


# 统一样式
def get_styles():
    H_FILL = PatternFill('solid', fgColor='1F4E79')
    H_FONT = Font(color='FFFFFF', bold=True, size=10, name='微软雅黑')
    N_FONT = Font(size=10, name='微软雅黑')
    THIN   = Side(style='thin', color='BFBFBF')
    BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    return H_FILL, H_FONT, N_FONT, BORDER


def set_header(ws, cols, H_FILL, H_FONT, BORDER):
    for ci, c in enumerate(cols, 1):
        cell = ws.cell(1, ci, c)
        cell.fill = H_FILL
        cell.font = H_FONT
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = BORDER


def write_row(ws, ri, vals, N_FONT, BORDER, row_fill=None):
    for ci, v in enumerate(vals, 1):
        cell = ws.cell(ri, ci, str(v) if v is not None else '')
        cell.font = N_FONT
        cell.alignment = Alignment(wrap_text=True, vertical='top')
        cell.border = BORDER
        if row_fill:
            cell.fill = row_fill


def save_single_platform_sheet(wb, sheet_name, materials, platform_colors):
    """保存单个平台的数据到独立sheet"""
    H_FILL, H_FONT, N_FONT, BORDER = get_styles()
    
    ws = wb.create_sheet(sheet_name)
    cols = ['序号', '平台', '项目序号', '项目名称', '项目编号', '采购单位',
            '截止时间', '联系人', '联系电话', '物资序号', '物资名称',
            '型号规格', '数量', '单位', '需用日期', '交货地点', '备注', '来源']
    set_header(ws, cols, H_FILL, H_FONT, BORDER)
    
    row_fill = PatternFill('solid', fgColor=platform_colors.get(sheet_name, 'FFFFFF'))
    
    for ri, mat in enumerate(materials, 2):
        vals = [
            ri - 1,
            mat.get('平台', ''),
            mat.get('项目序号', ''),
            mat.get('项目名称', ''),
            mat.get('项目编号', ''),
            mat.get('采购单位', ''),
            mat.get('截止时间', ''),
            mat.get('联系人', ''),
            mat.get('联系电话', ''),
            mat.get('物资序号', ''),
            mat.get('物资名称', ''),
            mat.get('型号规格', ''),
            mat.get('数量', ''),
            mat.get('单位', ''),
            mat.get('需用日期', ''),
            mat.get('交货地点', ''),
            mat.get('备注', ''),
            mat.get('来源', ''),
        ]
        write_row(ws, ri, vals, N_FONT, BORDER, row_fill)
    
    # 列宽设置
    widths = [5, 15, 8, 45, 25, 25, 18, 10, 18, 8, 40, 40, 10, 8, 12, 20, 25, 15]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 22
    ws.freeze_panes = 'A2'
    
    return len(materials)


def load_gzny_materials():
    """加载黔招云物资明细"""
    materials = []
    try:
        wb = openpyxl.load_workbook(GZNY_FILE, data_only=True)
        if '物资明细' in wb.sheetnames:
            ws = wb['物资明细']
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[7]:
                    materials.append({
                        '平台': '黔招云',
                        '项目序号': row[0],
                        '项目名称': row[1],
                        '项目编号': row[2],
                        '采购单位': row[3],
                        '截止时间': row[4],
                        '联系人': row[5],
                        '联系电话': row[6],
                        '物资序号': row[7],
                        '物资名称': row[8],
                        '型号规格': row[9],
                        '数量': row[10],
                        '单位': row[11],
                        '需用日期': '',
                        '交货地点': '',
                        '备注': row[12],
                        '来源': row[13],
                    })
        wb.close()
        print(f"  ✅ 黔招云: {len(materials)} 条物资")
    except FileNotFoundError:
        print(f"  ⚠️ 黔招云文件不存在: {GZNY_FILE}")
    except Exception as e:
        print(f"  ❌ 读取黔招云失败: {e}")
    return materials


def load_fzb_materials():
    """加载大唐电商物资明细"""
    materials = []
    try:
        wb = openpyxl.load_workbook(FZB_FILE, data_only=True)
        if '物资明细' in wb.sheetnames:
            ws = wb['物资明细']
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[7]:
                    materials.append({
                        '平台': '大唐电商(犀维网)',
                        '项目序号': row[0],
                        '项目名称': row[1],
                        '项目编号': row[2],
                        '采购单位': row[3],
                        '截止时间': row[4],
                        '联系人': '',
                        '联系电话': row[5],
                        '物资序号': row[6],
                        '物资名称': row[7],
                        '型号规格': row[8],
                        '数量': row[9],
                        '单位': row[10],
                        '需用日期': row[11],
                        '交货地点': row[12],
                        '备注': row[13],
                        '来源': '大唐电商平台',
                    })
        wb.close()
        print(f"  ✅ 大唐电商: {len(materials)} 条物资")
    except FileNotFoundError:
        print(f"  ⚠️ 大唐电商文件不存在: {FZB_FILE}")
    except Exception as e:
        print(f"  ❌ 读取大唐电商失败: {e}")
    return materials




def save_merged_excel(gzny_mats, fzb_mats, spic_mats):
    """保存分表单合并的Excel"""
    wb = openpyxl.Workbook()
    
    # 各平台颜色
    platform_colors = {
        '黔招云物资': 'E2EFDA',  # 浅绿
        '大唐电商物资': 'FFF2CC',  # 浅黄
    }
    
    total = 0
    
    # 按顺序创建各平台sheet
    if gzny_mats:
        total += save_single_platform_sheet(wb, '黔招云物资', gzny_mats, platform_colors)
    if fzb_mats:
        total += save_single_platform_sheet(wb, '大唐电商物资', fzb_mats, platform_colors)
    
    
    # 如果没有任何数据，至少保留一个空sheet
    if total == 0:
        wb.active.title = '无数据'
    
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    wb.save(OUTPUT_FILE)
    return total


def main():
    print("=" * 60)
    print(" 多平台采购数据合并 v2 - 分表单版本")
    print("=" * 60)
    print(f"\n📁 输出目录: {OUTPUT_DIR}")
    print(f"📅 日期: {TODAY}\n")
    
    # 加载数据
    print("[1/4] 加载黔招云数据...")
    gzny_mats = load_gzny_materials()
    
    print("[2/4] 加载大唐电商数据...")
    fzb_mats = load_fzb_materials()
    

    
    # 统计
    print(f"\n📊 数据统计:")
    print(f"   黔招云: {len(gzny_mats)} 条")
    print(f"   大唐电商: {len(fzb_mats)} 条")
 
    print(f"   ─────────────")
    print(f"   合计: {len(gzny_mats) + len(fzb_mats) + len(spic_mats)} 条")
    
    # 保存
    print("\n[4/4] 保存分表单合并文件...")
    total = save_merged_excel(gzny_mats, fzb_mats, spic_mats)
    
    print(f"\n✅ 完成！共 {total} 条物资明细")
    print(f"📁 {OUTPUT_FILE}")
    print("=" * 60)


if __name__ == '__main__':
    main()
