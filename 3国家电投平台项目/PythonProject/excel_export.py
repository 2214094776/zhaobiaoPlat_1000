"""Excel 导出模块 - 结构化物资表格"""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill


def export_to_excel(results, filename="采购项目信息.xlsx"):
    """导出结果到Excel，每个物资项一行"""
    wb = Workbook()
    ws = wb.active
    ws.title = "采购项目信息"

    headers = [
        '序号', '项目名称', '发布时间',
        '报名截止时间', '报价截止时间', '购标截止时间',
        '联系方式',
        '产品描述', '采购数量', '计量单位', '税率',
        '交付时间', '交货地点', '采购需求单位', '备注'
    ]
    # 表格可能有的列名映射
    col_map = {
        '产品描述': '产品描述', '物资名称': '产品描述',
        
        '采购数量': '采购数量', '数量': '采购数量',
        '计量单位': '计量单位', '单位': '计量单位',
        '税率': '税率',
        '交付时间': '交付时间', '交货时间': '交付时间',
        '交货地点': '交货地点',
        '采购需求单位': '采购需求单位',
        '行项目备注': '备注', '备注': '备注',
    }

    hdr_fill = PatternFill(start_color="4472C4", end_color="4472C4",
                           fill_type="solid")
    hdr_font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
    thin = Border(left=Side(style='thin'), right=Side(style='thin'),
                  top=Side(style='thin'), bottom=Side(style='thin'))

    for col, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=col, value=h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.border = thin

    row_num = 2
    seq = 0
    for r in results:
        mats = r.get('materials', [])
        if not mats:
            mats = [{}]  # 至少写一行项目信息

        for mi, mat in enumerate(mats):
            if mi == 0:
                seq += 1
            # 基础列
            base = [
                seq if mi == 0 else '',
                r['title'] if mi == 0 else '',
                r['publish_time'] if mi == 0 else '',
                r.get('signup_deadline', '') if mi == 0 else '',
                r.get('quote_deadline', '') if mi == 0 else '',
                r.get('purchase_deadline', '') if mi == 0 else '',
                r.get('contact', '') if mi == 0 else '',
            ]
            # 物资列 - 用映射匹配
            mat_cols = []
            for h in headers[7:]:
                val = ''
                for mk, mv in col_map.items():
                    if mv == h and mk in mat:
                        val = mat[mk]
                        break
                mat_cols.append(val)

            row_data = base + mat_cols
            for col, val in enumerate(row_data, 1):
                c = ws.cell(row=row_num, column=col, value=val)
                c.font = Font(name="微软雅黑", size=10)
                c.alignment = Alignment(vertical='center', wrap_text=True)
                c.border = thin
            row_num += 1

    # 列宽
    widths = [6, 40, 12, 16, 16, 16, 18,
              40, 10, 10, 8, 14, 20, 20, 20]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + i) if i <= 26
                             else 'A' + chr(64 + i - 26)].width = w

    wb.save(filename)
    print(f"\n[OK] 已导出: {os.path.abspath(filename)}")
