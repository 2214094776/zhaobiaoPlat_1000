from playwright.sync_api import sync_playwright
import re
import time
import datetime
import json
import pandas as pd
from bs4 import BeautifulSoup
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter


def extract_links_from_page(page):
    """从当前页面提取所有询价公告链接"""
    links = []
    selectors = [
        "a[href*='queryMsgDetails.do']",
        ".list a",
        "td a",
        "table a"
    ]
    for selector in selectors:
        elements = page.locator(selector).all()
        if elements:
            for elem in elements:
                href = elem.get_attribute('href')
                full_text = elem.inner_text().strip()
                onclick = elem.get_attribute('onclick')
                if not href and onclick:
                    match = re.search(r"location\.href='([^']+)'", onclick)
                    if match:
                        href = match.group(1)
                if href and ('queryMsgDetails' in href or 'do?' in href):
                    if href.startswith('/'):
                        full_url = "https://stcg.stdzzb.com" + href
                    elif not href.startswith('http'):
                        full_url = "https://stcg.stdzzb.com/" + href
                    else:
                        full_url = href
                    fphm_match = re.search(r'fphm=([A-Z0-9]+)', href)
                    fphm = fphm_match.group(1) if fphm_match else None

                    # 从full_text中提取标题（第二个换行符之间的内容）
                    lines = full_text.split('\n')
                    title = ''
                    if len(lines) >= 2:
                        title = lines[1].strip()

                    if full_url and (title or fphm):
                        links.append({
                            'url': full_url,
                            'text': title if title else full_text[:100],
                            'full_text': full_text,
                            'fphm': fphm,
                        })
            if links:
                break
    return links


def extract_detail_info(page, url, fphm, link_title, link_full_text):
    """从详细页提取信息"""
    info = {
        'url': url,
        'fphm': fphm,
        'title': link_title,
        'start_time': '',
        'end_time': '',
        'contact_phone': '',
        'products': []
    }

    try:
        print(f"  正在解析: {fphm if fphm else '未知编号'}")
        print(f"    标题: {link_title[:50]}...")

        # 从链接的full_text中提取开始时间和结束时间
        lines = link_full_text.split('\n')
        if len(lines) >= 3:
            time_range = lines[2].strip()
            time_match = re.search(r'(\d{4}-\d{2}-\d{2})\s*[至到]\s*(\d{4}-\d{2}-\d{2})', time_range)
            if time_match:
                info['start_time'] = time_match.group(1)
                info['end_time'] = time_match.group(2)
                print(f"    开始时间: {info['start_time']}")
                print(f"    结束时间: {info['end_time']}")

        # 获取页面HTML
        page.wait_for_load_state("networkidle", timeout=10000)
        page.wait_for_timeout(2000)
        html_content = page.content()

        # ========== 获取联系电话 ==========
        phone_selectors = [
            "td:has-text('联系方式') + td",
            "th:has-text('联系方式') + td",
            "td:has-text('联系电话') + td",
            "th:has-text('联系电话') + td"
        ]
        for selector in phone_selectors:
            try:
                elem = page.locator(selector).first
                if elem.count() > 0:
                    contact_text = elem.inner_text().strip()
                    phone_match = re.search(r'(1[3-9]\d{9}|\d{3,4}[-\s]?\d{7,8})', contact_text)
                    if phone_match:
                        info['contact_phone'] = phone_match.group(1)
                        print(f"    电话: {info['contact_phone']}")
                        break
            except:
                continue

        if not info['contact_phone']:
            phone_match = re.search(r'(?:联系方式|联系电话)[：:]\s*(1[3-9]\d{9}|\d{3,4}[-\s]?\d{7,8})', html_content)
            if phone_match:
                info['contact_phone'] = phone_match.group(1)
                print(f"    电话(正则): {info['contact_phone']}")

        # ========== 获取询价产品明细 ==========
        soup = BeautifulSoup(html_content, 'html.parser')

        product_table = None

        product_title = soup.find(['th', 'td'], string=re.compile('询价产品明细'))
        if product_title:
            product_table = product_title.find_parent('table')
            if not product_table:
                parent = product_title.parent
                while parent and parent.name != 'table':
                    parent = parent.parent
                product_table = parent

        if not product_table:
            all_tables = soup.find_all('table')
            for table in all_tables:
                table_text = table.get_text()
                if '产品名称' in table_text or '规格型号' in table_text or '采购数量' in table_text:
                    product_table = table
                    print(f"    通过关键词找到产品表格")
                    break

        if product_table:
            print(f"    找到询价产品明细表，开始提取...")

            rows = product_table.find_all('tr')

            if len(rows) > 0:
                headers = []
                header_cells = rows[0].find_all(['th', 'td'])
                for cell in header_cells:
                    header_text = cell.get_text().strip()
                    if header_text and header_text not in ['', '如需要参与报价，请提前注册为平台会员', '采购说明']:
                        headers.append(header_text)

                if not headers:
                    headers = [f'列{i + 1}' for i in range(len(header_cells))]

                for row in rows[1:]:
                    cells = row.find_all('td')
                    if len(cells) > 0:
                        product = {}
                        for i, cell in enumerate(cells):
                            cell_text = cell.get_text().strip()
                            if cell_text and cell_text not in ['采购说明', '']:
                                if i < len(headers):
                                    product[headers[i]] = cell_text
                                else:
                                    product[f'列{i + 1}'] = cell_text

                        if product and (product.get('序号', '').isdigit() or product.get('产品名称', '')):
                            info['products'].append(product)

                if info['products']:
                    print(f"    ✓ 成功提取 {len(info['products'])} 条产品明细")
                    for i, p in enumerate(info['products'][:3]):
                        print(f"      产品{i + 1}: {p.get('产品名称', p.get('物资名称', '未知'))}")
                else:
                    print(f"    ⚠ 表格没有有效数据行")
            else:
                print(f"    ⚠ 表格没有行数据")
        else:
            print(f"    ✗ 未找到询价产品明细表格")

        return info

    except Exception as e:
        print(f"    解析出错: {e}")
        return info


def save_to_excel(all_details_info, start_date):
    """保存数据到Excel文件，使用指定的字段名和格式"""
    excel_filename = f"bid_details_{start_date}_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

    excel_rows = []

    for info in all_details_info:
        products = info.get('products', [])

        # 定义字段映射
        field_mapping = {
            '序号': '物资序号',
            '产品名称': '物资名称',
            '物资名称': '物资名称',
            '规格型号': '型号规格/其他规格',
            '型号规格': '型号规格/其他规格',
            '采购数量': '数量',
            '数量': '数量',
            '计量单位': '单位',
            '单位': '单位',
            '备注': '备注'
        }

        # 需要排除的字段
        exclude_fields = ['到货日期', '到货地点', '物资编码']

        if products:
            for product in products:
                row = {
                    '项目名称': info.get('title', ''),
                    '发布时间': info.get('start_time', ''),
                    '截至时间': info.get('end_time', ''),
                    '联系电话': info.get('contact_phone', ''),
                    'URL': info.get('url', '')
                }
                # 添加产品明细字段（映射后的名称）
                for key, value in product.items():
                    # 跳过需要排除的字段
                    if key in exclude_fields:
                        continue
                    # 映射字段名
                    new_key = field_mapping.get(key, key)
                    row[new_key] = value
                excel_rows.append(row)
        else:
            row = {
                '项目名称': info.get('title', ''),
                '发布时间': info.get('start_time', ''),
                '截至时间': info.get('end_time', ''),
                '联系电话': info.get('contact_phone', ''),
                'URL': info.get('url', ''),
                '产品明细': '未获取到'
            }
            excel_rows.append(row)

    # 创建DataFrame
    df = pd.DataFrame(excel_rows)

    # 保存到Excel并设置格式
    with pd.ExcelWriter(excel_filename, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='询价公告', index=False)

        # 获取工作表
        worksheet = writer.sheets['询价公告']

        # 设置列宽
        column_widths = {
            'A': 35,  # 项目名称
            'B': 15,  # 发布时间
            'C': 15,  # 截至时间
            'D': 15,  # 联系电话
            'E': 50,  # URL
            'F': 12,  # 物资序号
            'G': 25,  # 物资名称
            'H': 30,  # 型号规格/其他规格
            'I': 12,  # 数量
            'J': 10,  # 单位
            'K': 20,  # 备注
        }

        for col, width in column_widths.items():
            if col in worksheet.column_dimensions:
                worksheet.column_dimensions[col].width = width
            else:
                # 对于动态列，根据列字母设置
                col_letter = get_column_letter(worksheet.max_column) if col == 'K' else col
                try:
                    worksheet.column_dimensions[col_letter].width = width
                except:
                    pass

        # 设置所有单元格的自动换行和垂直居中
        for row in worksheet.iter_rows():
            for cell in row:
                cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

        # 设置表头样式（加粗、居中）
        for cell in worksheet[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    print(f"✓ Excel文件已保存: {excel_filename}")

    return excel_filename


def run():
    print("=" * 50)
    print("请输入要查询的开始日期")
    print("格式示例：2026-05-11")
    print("=" * 50)
    start_date = input("请输入开始日期 (格式: YYYY-MM-DD): ").strip()
    if not start_date or len(start_date) != 10:
        print("日期格式不正确，使用默认日期: 2026-05-11")
        start_date = "2026-05-11"

    with sync_playwright() as p:
        browser = p.chromium.launch(channel="msedge", headless=False)
        page = browser.new_page()
        url = "https://stcg.stdzzb.com/tdplatform/queryMsgList.do"
        print(f"正在访问: {url}")
        page.goto(url, wait_until="networkidle")
        print("页面标题:", page.title())
        page.wait_for_timeout(3000)

        # 输入标题
        title_input = page.locator("#boutname")
        if title_input.count() > 0:
            title_input.fill("采购")
            print("✓ 已在公告标题栏输入: 采购")
        else:
            print("✗ 未找到公告标题输入框")
            return

        # 设置开始时间
        print(f"\n正在设置开始时间为 {start_date}...")
        js_code = f"""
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
        """
        try:
            result = page.evaluate(js_code)
            if result:
                print(f"✓ 已通过JavaScript设置开始时间为 {start_date}")
            else:
                print("✗ 未找到开始时间输入框")
        except Exception as e:
            print(f"JavaScript执行出错: {e}")

        page.wait_for_timeout(1000)

        # 点击查询
        print("\n正在查找并点击查询按钮...")
        query_button = page.locator("input[value='查询']")
        if query_button.count() == 0:
            query_button = page.locator("button:has-text('查询')")
        if query_button.count() > 0:
            query_button.first.click()
            print("✓ 已点击查询按钮")
        else:
            print("✗ 未找到查询按钮，尝试按回车键...")
            page.keyboard.press("Enter")

        print("\n正在等待查询结果加载...")
        page.wait_for_timeout(5000)

        # 开始翻页获取所有链接
        print("\n" + "=" * 60)
        print("第一步：获取所有询价公告的详细页链接...")
        print("=" * 60)

        all_details_links = []
        fphm_seen = set()
        current_page = 1
        max_pages = 100
        consecutive_no_change = 0

        while current_page <= max_pages:
            print(f"\n--- 正在处理第 {current_page} 页 ---")

            page.wait_for_timeout(3000)
            page.wait_for_load_state("networkidle")

            page_links = extract_links_from_page(page)
            print(f"原始提取到 {len(page_links)} 个链接")

            new_links = []
            for link in page_links:
                if link['fphm']:
                    if link['fphm'] not in fphm_seen:
                        fphm_seen.add(link['fphm'])
                        new_links.append(link)
                else:
                    if link['url'] not in [l['url'] for l in all_details_links]:
                        new_links.append(link)

            if new_links:
                for link in new_links:
                    link['page'] = current_page
                all_details_links.extend(new_links)
                print(f"✓ 新增 {len(new_links)} 个链接 (累计 {len(all_details_links)} 条)")
                consecutive_no_change = 0
            else:
                consecutive_no_change += 1
                print(f"⚠ 无新链接 (连续 {consecutive_no_change} 次)")
                if consecutive_no_change >= 3:
                    print("连续三页无新链接，停止翻页")
                    break

            # 查找下一页按钮
            print(f"\n正在查找第 {current_page} 页的下一页按钮...")
            next_button = page.locator("a:has-text('下一页')").first
            if next_button.count() == 0:
                next_button = page.locator("a:has-text('下页')").first
            if next_button.count() == 0:
                next_button = page.locator("button:has-text('下一页')").first

            if next_button.count() == 0 or not next_button.is_visible():
                print("✓ 未找到下一页按钮，已是最后一页")
                break

            class_name = next_button.get_attribute('class') or ''
            if 'disabled' in class_name.lower():
                print("✓ 下一页按钮已禁用，已是最后一页")
                break

            print(f"正在点击第 {current_page} 页的下一页按钮...")
            try:
                next_button.click()
                print("✓ 已点击下一页按钮")
            except Exception as e:
                print(f"点击失败: {e}")
                break

            print("等待页面跳转和加载...")
            page.wait_for_timeout(5000)
            page.wait_for_load_state("networkidle")

            current_page += 1
            print(f"成功进入第 {current_page} 页")

        print("\n" + "=" * 60)
        print(f"第一步完成！获取到 {len(all_details_links)} 个详细页链接")

        # ========== 第二步：爬取详细页内容 ==========
        print("\n" + "=" * 60)
        print("第二步：开始爬取所有详细页的内容...")
        print("=" * 60)

        all_details_info = []
        success_count = 0
        fail_count = 0

        for idx, link in enumerate(all_details_links, 1):
            print(f"\n[{idx}/{len(all_details_links)}] 正在处理: {link['text']}")

            try:
                page.goto(link['url'], wait_until="networkidle", timeout=30000)
                page.wait_for_timeout(2000)

                detail_info = extract_detail_info(
                    page, link['url'], link['fphm'],
                    link['text'], link.get('full_text', '')
                )
                detail_info['source_page'] = link['page']

                all_details_info.append(detail_info)
                success_count += 1
                print(f"  ✓ 成功获取详细信息")

                time.sleep(1)

            except Exception as e:
                fail_count += 1
                print(f"  ✗ 爬取失败: {e}")
                all_details_info.append({
                    'url': link['url'],
                    'fphm': link['fphm'],
                    'source_page': link['page'],
                    'title': link['text'],
                    'error': str(e)
                })

        print("\n" + "=" * 60)
        print("第二步完成！爬取统计：")
        print(f"  成功: {success_count} 条")
        print(f"  失败: {fail_count} 条")
        print(f"  总计: {len(all_details_info)} 条")

        # ========== 第三步：保存结果到Excel ==========
        print("\n" + "=" * 60)
        print("第三步：保存爬取结果到Excel...")
        print("=" * 60)

        # 保存Excel文件
        excel_filename = save_to_excel(all_details_info, start_date)

        # 同时保存JSON文件作为备份
        json_filename = f"bid_details_{start_date}_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
        with open(json_filename, 'w', encoding='utf-8') as f:
            json.dump(all_details_info, f, ensure_ascii=False, indent=2)
        print(f"✓ JSON文件已保存: {json_filename}")

        print("\n" + "=" * 60)
        print("所有任务完成！")
        print(f"  获取链接数: {len(all_details_links)}")
        print(f"  成功爬取数: {success_count}")
        print(f"  失败数: {fail_count}")
        print(f"  Excel文件: {excel_filename}")
        print(f"  JSON文件: {json_filename}")
        print("=" * 60)

        print(f"\n浏览器将保持打开60秒供查看...")
        page.wait_for_timeout(60000)
        browser.close()


if __name__ == "__main__":
    run()