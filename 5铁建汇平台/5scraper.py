# 1. 导入需要用到的库
import time
import re
import os
import random
import requests
from datetime import datetime
from selenium import webdriver
from selenium.webdriver.edge.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.microsoft import EdgeChromiumDriverManager
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from docx import Document
import pandas as pd

# 2. 设置Edge驱动
service = Service(EdgeChromiumDriverManager().install())

# 3. 创建浏览器驱动对象
driver = webdriver.Edge(service=service)

# 配置参数
base_url = "https://www.crcchc.com/zthcw/zbxx/004003/"
target_date = datetime.strptime("2026-05-11", "%Y-%m-%d")
print(f"目标：采集 {target_date.strftime('%Y-%m-%d')} 及之后的询价公告")

# 创建附件下载目录
attachments_dir = "attachments"
if not os.path.exists(attachments_dir):
    os.makedirs(attachments_dir)

# 存储所有详情页数据
all_materials_data = []


def download_attachment(attachment_url, base_filename):
    """下载附件，根据Content-Type自动确定扩展名"""
    try:
        if attachment_url.startswith('../'):
            attachment_url = "https://www.crcchc.com/zthcw/" + attachment_url[3:]
        elif attachment_url.startswith('/'):
            attachment_url = "https://www.crcchc.com" + attachment_url

        headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'}

        response = requests.get(attachment_url, headers=headers, timeout=30)
        if response.status_code == 200:
            # 根据Content-Type确定扩展名
            content_type = response.headers.get('Content-Type', '').lower()

            if 'spreadsheetml.sheet' in content_type:
                ext = '.xlsx'
            elif 'vnd.openxmlformats-officedocument.wordprocessingml.document' in content_type:
                ext = '.docx'
            elif 'msword' in content_type:
                ext = '.doc'
            elif 'vnd.ms-excel' in content_type:
                ext = '.xls'
            else:
                # 如果无法从Content-Type判断，尝试从URL获取
                if '.xlsx' in attachment_url:
                    ext = '.xlsx'
                elif '.xls' in attachment_url:
                    ext = '.xls'
                elif '.docx' in attachment_url:
                    ext = '.docx'
                elif '.doc' in attachment_url:
                    ext = '.doc'
                else:
                    ext = '.bin'

            # 清理文件名中的非法字符
            safe_filename = re.sub(r'[\\/*?:"<>|]', '', base_filename)
            filename = f"{safe_filename}{ext}"
            filepath = os.path.join(attachments_dir, filename)

            with open(filepath, 'wb') as f:
                f.write(response.content)
            return filepath
        else:
            print(f"    下载失败，状态码: {response.status_code}")
            return None
    except Exception as e:
        print(f"    下载附件时出错: {e}")
        return None


def parse_word_table(filepath):
    """解析Word文档中的表格"""
    materials = []
    try:
        doc = Document(filepath)

        for table in doc.tables:
            if len(table.rows) < 2:
                continue

            headers = []
            for cell in table.rows[0].cells:
                header_text = cell.text.strip()
                header_text = re.sub(r'[\s\u3000]+', '', header_text)
                headers.append(header_text)

            for row in table.rows[1:]:
                row_data = {}
                for idx, cell in enumerate(row.cells):
                    cell_text = cell.text.strip()
                    if idx < len(headers):
                        col_name = headers[idx]
                    else:
                        col_name = f"列{idx + 1}"

                    if "序号" in col_name:
                        row_data["序号"] = cell_text
                    elif "包件" in col_name:
                        row_data["包件号"] = cell_text
                    elif "材料" in col_name or "物资" in col_name or "名称" in col_name or "产品" in col_name:
                        row_data["材料名称"] = cell_text
                    elif "规格" in col_name or "型号" in col_name:
                        row_data["规格型号"] = cell_text
                    elif "单位" in col_name:
                        row_data["单位"] = cell_text
                    elif "数量" in col_name or "拟定量" in col_name:
                        row_data["数量"] = str(cell_text).replace(',', '')
                    elif "时间" in col_name or "需求时间" in col_name:
                        row_data["时间要求"] = cell_text
                    elif "交货" in col_name or "地点" in col_name or "地址" in col_name:
                        row_data["收货地址"] = cell_text
                    elif "备注" in col_name:
                        row_data["备注"] = cell_text

                required_fields = ["序号", "包件号", "材料名称", "规格型号", "单位", "数量", "时间要求", "收货地址",
                                   "备注"]
                for field in required_fields:
                    if field not in row_data:
                        row_data[field] = ""

                if row_data.get("材料名称") or row_data.get("序号"):
                    materials.append(row_data)

        return materials
    except Exception as e:
        print(f"    解析Word文档时出错: {e}")
        return []


def parse_excel_table(filepath):
    """解析Excel文档中的表格"""
    materials = []
    try:
        df = pd.read_excel(filepath, header=0, engine='openpyxl')
        columns = df.columns.tolist()

        for idx, row in df.iterrows():
            row_data = {}
            for col in columns:
                col_name = str(col).strip()
                col_name = re.sub(r'[\s\u3000\n\r\t]+', '', col_name)
                cell_value = str(row[col]) if pd.notna(row[col]) else ""

                if "序号" in col_name:
                    row_data["序号"] = cell_value
                elif "包件" in col_name:
                    row_data["包件号"] = cell_value
                elif "材料" in col_name or "物资" in col_name or "名称" in col_name or "产品" in col_name:
                    row_data["材料名称"] = cell_value
                elif "规格" in col_name or "型号" in col_name:
                    row_data["规格型号"] = cell_value
                elif "单位" in col_name:
                    row_data["单位"] = cell_value
                elif "数量" in col_name or "拟定量" in col_name:
                    row_data["数量"] = str(cell_value).replace(',', '')
                elif "时间" in col_name or "需求时间" in col_name:
                    row_data["时间要求"] = cell_value
                elif "交货" in col_name or "地点" in col_name or "地址" in col_name:
                    row_data["收货地址"] = cell_value
                elif "备注" in col_name:
                    row_data["备注"] = cell_value

            required_fields = ["序号", "包件号", "材料名称", "规格型号", "单位", "数量", "时间要求", "收货地址", "备注"]
            for field in required_fields:
                if field not in row_data:
                    row_data[field] = ""

            if row_data.get("材料名称") or row_data.get("序号"):
                materials.append(row_data)

        return materials
    except Exception as e:
        print(f"    解析Excel文件时出错: {e}")
        return []


def parse_attachment(filepath):
    """统一解析附件，自动识别Excel或Word"""
    if not os.path.exists(filepath):
        return []

    file_ext = os.path.splitext(filepath)[1].lower()

    if file_ext in ['.xlsx', '.xls']:
        return parse_excel_table(filepath)
    elif file_ext in ['.doc', '.docx']:
        return parse_word_table(filepath)
    else:
        return []


def parse_table_to_rows(table_element):
    """解析HTML表格"""
    rows_data = []
    try:
        rows = table_element.find_elements(By.CSS_SELECTOR, "tr")
        if len(rows) < 2:
            return rows_data

        headers = []
        first_row_cells = rows[0].find_elements(By.CSS_SELECTOR, "th, td")
        for cell in first_row_cells:
            header_text = cell.text.strip()
            header_text = re.sub(r'[\s\u3000]+', '', header_text)
            headers.append(header_text)

        if not headers or len(headers) < 2:
            default_headers = ["序号", "包件号", "材料名称", "规格型号", "单位", "数量", "交货地点", "需求时间", "备注"]
            headers = default_headers

        for row in rows[1:]:
            cells = row.find_elements(By.TAG_NAME, "td")
            if not cells:
                continue

            row_dict = {}
            for idx, cell in enumerate(cells):
                cell_text = cell.text.strip()
                if "说明" in cell_text or "附件" in cell_text:
                    continue

                if idx < len(headers):
                    col_name = headers[idx]
                else:
                    col_name = f"列{idx + 1}"

                if "序号" in col_name:
                    row_dict["序号"] = cell_text
                elif "包件" in col_name:
                    row_dict["包件号"] = cell_text
                elif "材料" in col_name or "物资" in col_name or "名称" in col_name:
                    row_dict["材料名称"] = cell_text
                elif "规格" in col_name or "型号" in col_name:
                    row_dict["规格型号"] = cell_text
                elif "单位" in col_name:
                    row_dict["单位"] = cell_text
                elif "数量" in col_name or "拟定量" in col_name:
                    row_dict["数量"] = str(cell_text).replace(',', '')
                elif "时间" in col_name or "需求时间" in col_name:
                    row_dict["时间要求"] = cell_text
                elif "交货" in col_name or "地点" in col_name or "地址" in col_name:
                    row_dict["收货地址"] = cell_text
                elif "备注" in col_name:
                    row_dict["备注"] = cell_text

            required_fields = ["序号", "包件号", "材料名称", "规格型号", "单位", "数量", "时间要求", "收货地址", "备注"]
            for field in required_fields:
                if field not in row_dict:
                    row_dict[field] = ""

            if row_dict.get("材料名称") or row_dict.get("序号"):
                rows_data.append(row_dict)

        return rows_data
    except Exception as e:
        print(f"    解析HTML表格时出错: {e}")
        return rows_data


def extract_detail_info(detail_url, title, list_date, project_idx):
    """提取详情页信息"""
    try:
        driver.get(detail_url)
        time.sleep(random.uniform(2, 4))

        wait = WebDriverWait(driver, 10)
        wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, ".detail-content")))

        base_info = {
            "项目序号": project_idx,
            "列表标题": title,
            "列表日期": list_date,
            "详情页链接": detail_url,
            "项目名称": "",
            "开始时间": "",
            "截止时间": "",
            "联系人": "",
            "组织机构": ""
        }

        # 提取项目名称
        try:
            project_name_elem = driver.find_element(By.CSS_SELECTOR, ".bigtitle, .detail-content h3")
            base_info["项目名称"] = project_name_elem.text.strip()
            print(f"  ✓ 项目名称: {base_info['项目名称'][:50]}...")
        except:
            base_info["项目名称"] = title

        # 提取开始时间
        try:
            time_elem = driver.find_element(By.CSS_SELECTOR, ".sub-cp")
            time_text = time_elem.text
            pattern = r'信息时间[：:]\s*(\d{4}[/-]\d{1,2}[/-]\d{1,2})'
            match = re.search(pattern, time_text)
            if match:
                base_info["开始时间"] = match.group(1)
            else:
                base_info["开始时间"] = list_date
        except:
            base_info["开始时间"] = list_date

        # 提取截止时间
        try:
            page_text = driver.find_element(By.TAG_NAME, "body").text
            patterns = [
                r'报价单递交上传截止时间[：:]\s*(\d{4}[-/年]\d{1,2}[-/月]\d{1,2}[日]?\s*\d{1,2}:\d{2})',
                r'递交上传截止时间[：:]\s*(\d{4}[-/年]\d{1,2}[-/月]\d{1,2}[日]?\s*\d{1,2}:\d{2})',
                r'截止时间[：:]\s*(\d{4}[-/年]\d{1,2}[-/月]\d{1,2}[日]?\s*\d{1,2}:\d{2})'
            ]
            for pattern in patterns:
                match = re.search(pattern, page_text)
                if match:
                    base_info["截止时间"] = match.group(1)
                    break
        except:
            pass

        # 提取联系人
        try:
            substance = driver.find_element(By.CSS_SELECTOR, ".substance")
            substance_text = substance.text

            contact_patterns = [r'采\s*购\s*人[：:]\s*([^\n]+)', r'采购人[：:]\s*([^\n]+)', r'联系人[：:]\s*([^\n]+)']
            for pattern in contact_patterns:
                match = re.search(pattern, substance_text)
                if match:
                    base_info["联系人"] = match.group(1).strip()
                    break

            org_patterns = [r'组织机构[：:]\s*([^\n]+)', r'组织单位[：:]\s*([^\n]+)', r'采购组织机构[：:]\s*([^\n]+)']
            for pattern in org_patterns:
                match = re.search(pattern, substance_text)
                if match:
                    base_info["组织机构"] = match.group(1).strip()
                    break
        except:
            pass

        all_materials = []

        # 1. 解析页面表格
        try:
            tables = driver.find_elements(By.CSS_SELECTOR, ".substance table, .MsoNormalTable")
            if tables:
                for table in tables:
                    table_rows = parse_table_to_rows(table)
                    all_materials.extend(table_rows)
                if all_materials:
                    print(f"  ✓ 页面表格: {len(all_materials)}行物资数据")
        except Exception as e:
            print(f"  ✗ 提取页面表格时出错: {e}")

        # 2. 处理附件
        try:
            # 查找所有可能的附件链接
            attachment_links = driver.find_elements(By.CSS_SELECTOR,
                                                    "a[href*='.doc'], a[href*='.xlsx'], a[href*='.xls'], a[href*='ReadAttachFile'], a[href*='AttachID']")

            for idx, link in enumerate(attachment_links, 1):
                href = link.get_attribute("href")
                link_text = link.text.strip()

                if href and (
                        'doc' in href or 'xlsx' in href or 'xls' in href or 'ReadAttachFile' in href or 'AttachID' in href):
                    # 使用项目名称作为基础文件名
                    safe_title = re.sub(r'[\\/*?:"<>|]', '', base_info["项目名称"][:30])
                    base_filename = f"{project_idx}_{safe_title}_附件{idx}"

                    print(f"    发现附件: {link_text or base_filename}")

                    filepath = download_attachment(href, base_filename)
                    if filepath and os.path.exists(filepath):
                        attachment_materials = parse_attachment(filepath)
                        if attachment_materials:
                            print(f"    ✓ 附件解析: {len(attachment_materials)}行物资数据")
                            all_materials.extend(attachment_materials)
                        else:
                            print(f"    ✗ 附件中未找到表格数据")
                    else:
                        print(f"    ✗ 附件下载失败")
        except Exception as e:
            print(f"  ✗ 处理附件时出错: {e}")

        # 3. 合并数据
        materials_list = []
        if all_materials:
            seen = set()
            unique_materials = []
            for row in all_materials:
                key = (row.get("序号", ""), row.get("材料名称", ""))
                if key not in seen:
                    seen.add(key)
                    unique_materials.append(row)

            for row_data in unique_materials:
                material_entry = base_info.copy()
                material_entry.update(row_data)
                materials_list.append(material_entry)
            print(f"  ✓ 共获取 {len(materials_list)} 条物资数据")
        else:
            material_entry = base_info.copy()
            material_entry.update({
                "序号": "", "包件号": "", "材料名称": "", "规格型号": "",
                "单位": "", "数量": "", "时间要求": "", "收货地址": "", "备注": "未找到物资表格"
            })
            materials_list.append(material_entry)
            print(f"  ⚠ 未找到任何物资表格")

        return materials_list

    except Exception as e:
        print(f"  ✗ 提取详情页信息时出错: {e}")
        return None


try:
    page_num = 1
    reached_early_date = False
    all_project_links = []

    while not reached_early_date:
        if page_num == 1:
            current_url = base_url
        else:
            current_url = f"{base_url}?Paging={page_num}"

        print(f"\n{'=' * 80}")
        print(f"正在处理第 {page_num} 页...")

        driver.get(current_url)
        time.sleep(random.uniform(2, 4))

        news_items = driver.find_elements(By.CSS_SELECTOR, ".news-list li")

        if not news_items:
            break

        page_links = []
        stop_this_page = False

        for item in news_items:
            try:
                link_elem = item.find_element(By.TAG_NAME, "a")
                href = link_elem.get_attribute("href")
                title = link_elem.text.strip()
                date_elem = item.find_element(By.CSS_SELECTOR, ".date")
                date_str = date_elem.text.strip()
                item_date = datetime.strptime(date_str, "%Y-%m-%d")

                if item_date >= target_date:
                    page_links.append({
                        "title": title,
                        "url": href,
                        "date": date_str
                    })
                    print(f"  ✓ 收录: {title[:50]}... ({date_str})")
                else:
                    print(f"  ✗ 跳过: {title[:50]}... ({date_str}) - 早于目标日期")
                    stop_this_page = True
                    reached_early_date = True
                    break
            except:
                continue

        all_project_links.extend(page_links)
        print(f"第 {page_num} 页符合条件 {len(page_links)} 条，累计 {len(all_project_links)} 条")

        if stop_this_page:
            break

        page_num += 1
        if page_num > 50:
            break
        time.sleep(random.uniform(1, 2))

    print(f"\n{'=' * 80}")
    print(f"第一阶段完成！共采集 {len(all_project_links)} 个项目")
    print(f"{'=' * 80}")

    print(f"\n开始获取详情页详细信息（包括附件解析）...\n")

    global_project_idx = 1
    for idx, item in enumerate(all_project_links, 1):
        print(f"\n[{idx}/{len(all_project_links)}] 正在处理: {item['title'][:60]}...")

        if idx > 1 and idx % 5 == 0:
            print(f"  ⏸ 已处理{idx - 1}个项目，休息15秒...")
            time.sleep(15)

        materials_data = extract_detail_info(item['url'], item['title'], item['date'], global_project_idx)
        if materials_data:
            all_materials_data.extend(materials_data)
            global_project_idx += 1

        time.sleep(random.uniform(2, 4))

    # 保存到Excel
    if all_materials_data:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "询价公告物资明细"

        headers = [
            "项目序号", "项目名称", "开始时间", "截止时间", "联系人", "组织机构",
            "物资序号", "包件号", "材料名称", "规格型号", "单位", "数量",
            "时间要求", "收货地址", "备注", "列表标题", "列表日期", "详情页链接"
        ]

        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment

        thin_border = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin')
        )

        for row_idx, data in enumerate(all_materials_data, 2):
            remark = data.get("备注", "")
            if "说明" in remark or "附件" in remark:
                remark = ""

            col_values = [
                data.get("项目序号", ""), data.get("项目名称", ""),
                data.get("开始时间", ""), data.get("截止时间", ""),
                data.get("联系人", ""), data.get("组织机构", ""),
                data.get("序号", ""), data.get("包件号", ""),
                data.get("材料名称", ""), data.get("规格型号", ""),
                data.get("单位", ""), data.get("数量", ""),
                data.get("时间要求", ""), data.get("收货地址", ""),
                remark, data.get("列表标题", ""),
                data.get("列表日期", ""), data.get("详情页链接", "")
            ]

            for col, value in enumerate(col_values, 1):
                cell = ws.cell(row=row_idx, column=col, value=value)
                cell.border = thin_border
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

        column_widths = {1: 8, 2: 45, 3: 12, 4: 18, 5: 20, 6: 20, 7: 8, 8: 10, 9: 25, 10: 15, 11: 8, 12: 12, 13: 12,
                         14: 30, 15: 15, 16: 50, 17: 12, 18: 60}
        for col, width in column_widths.items():
            ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = width

        ws.row_dimensions[1].height = 30

        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        excel_filename = f"询价公告物资明细_{target_date.strftime('%Y%m%d')}_起_{timestamp}.xlsx"
        wb.save(excel_filename)

        print(f"\n{'=' * 80}")
        print(f"采集完成！")
        print(f"项目数量: {len(all_project_links)} 个")
        print(f"物资条目: {len(all_materials_data)} 行")
        print(f"附件已保存到: {attachments_dir}/")
        print(f"Excel文件: {excel_filename}")
        print(f"{'=' * 80}")

        print("\n数据预览（前10条）:")
        print("-" * 100)
        for i, data in enumerate(all_materials_data[:10], 1):
            print(
                f"{i}. 项目: {data.get('项目名称', '')[:40]}... | 物资: {data.get('材料名称', '')} | 数量: {data.get('数量', '')}")
    else:
        print("\n未采集到任何数据")

except Exception as e:
    print(f"发生错误：{e}")

finally:
    print("\n程序执行完毕，3秒后关闭浏览器...")
    time.sleep(3)
    driver.quit()