"""采购公告爬取 - 工具函数"""
import re
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from pdf_parser import find_pdf_url, download_and_parse_pdf, download_and_extract_pdf_detail


def wait_and_click(driver, xpath, desc, timeout=10):
    """等待元素可点击并点击"""
    try:
        el = WebDriverWait(driver, timeout).until(
            EC.element_to_be_clickable((By.XPATH, xpath))
        )
        el.click()
        print(f"[OK] {desc}")
        import time; time.sleep(0.2)
        return True
    except Exception as e:
        print(f"[ERR] {desc} 失败：{e}")
        return False


def _switch_to_content_iframe(driver):
    """检测并切入包含正文的iframe，返回是否切入了iframe"""
    import time
    body_text = driver.find_element(By.TAG_NAME, "body").text
    if '采购' in body_text and len(body_text) > 300:
        return False  # 主页面已有正文
    iframes = driver.find_elements(By.TAG_NAME, "iframe")
    for i, ifr in enumerate(iframes):
        try:
            driver.switch_to.frame(ifr)
            body_text = driver.find_element(By.TAG_NAME, "body").text
            if len(body_text) > 200:
                print(f"    [OK] 切入iframe[{i}]({len(body_text)}字)")
                return True
            driver.switch_to.default_content()
        except:
            driver.switch_to.default_content()
    return False


def _parse_material_table(driver):
    """解析物资表格 - 优先PDF，回退HTML/span"""
    import re as _re
    # === 优先方案: PDF提取(最准确) ===
    try:
        pdf_url = find_pdf_url(driver)
        if pdf_url:
            mats = download_and_parse_pdf(pdf_url, driver)
            if mats:
                return mats
            print("    [!] PDF提取为空，回退HTML/span")
        else:
            print("    [!] 未找到PDF链接，回退HTML/span")
    except Exception as e:
        print(f"    [!] PDF方案异常: {e}，回退HTML/span")
    # === 方法1: 标准HTML table ===
    tables = driver.find_elements(By.TAG_NAME, "table")
    for table in tables:
        ths = table.find_elements(By.TAG_NAME, "th")
        headers = [th.text.strip() for th in ths]
        if not headers:
            tds = table.find_elements(By.CSS_SELECTOR, "tr:first-child td")
            headers = [td.text.strip() for td in tds]
        if any(k in '|'.join(headers) for k in ['产品描述', '物资名称']):
            materials = []
            for row in table.find_elements(By.TAG_NAME, "tr")[1:]:
                cells = row.find_elements(By.TAG_NAME, "td")
                if len(cells) >= 2:
                    item = {}
                    for i in range(min(len(headers), len(cells))):
                        v = cells[i].text.strip()
                        if v: item[headers[i]] = v
                    if item: materials.append(item)
            if materials:
                print(f"    [OK] HTML表格提取 {len(materials)} 条")
                return materials

    # === 方法2: CSS定位span表格 (该网站使用此格式) ===
    print("    HTML表格未找到，尝试span定位解析...")
    js = """var spans = document.querySelectorAll('span[style*="top"]');
    var d = []; for(var i=0;i<spans.length;i++){
      var s=spans[i], t=parseFloat(s.style.top)||0,
          l=parseFloat(s.style.left)||0, x=s.textContent.trim();
      if(t>0 && x) d.push({text:x, top:t, left:l});
    } return d;"""
    try:
        span_data = driver.execute_script(js)
        if not span_data:
            print("    [ERR] 未找到定位span")
            return []
        # 找"产品描述"表头行
        header_top = None
        for sd in span_data:
            if sd['text'] == '产品描述':
                header_top = sd['top']; break
        if header_top is None:
            print("    [ERR] 未找到'产品描述'表头")
            return []
        # 收集表头（同一top行）
        h_spans = sorted(
            [s for s in span_data if abs(s['top'] - header_top) < 3],
            key=lambda x: x['left'])
        headers = [h['text'] for h in h_spans]
        col_lefts = [h['left'] for h in h_spans]
        print(f"    表头: {headers}")
        # 收集数据span（在表头下方）
        d_spans = sorted(
            [s for s in span_data if s['top'] > header_top + 5],
            key=lambda x: (x['top'], x['left']))
        # 按序号列分组成行
        materials = []
        cur = None
        for ds in d_spans:
            # 找最近的列
            best_ci = min(range(len(col_lefts)),
                          key=lambda ci: abs(ds['left'] - col_lefts[ci]))
            col = headers[best_ci] if best_ci < len(headers) else f'列{best_ci}'
            # 新序号 → 新行
            if best_ci == 0 and ds['text'].isdigit():
                if cur: materials.append(cur)
                cur = {col: ds['text']}
            elif cur is not None:
                if col in cur:
                    cur[col] += ds['text']
                else:
                    cur[col] = ds['text']
        if cur: materials.append(cur)
        print(f"    [OK] span解析提取 {len(materials)} 条")
        for m in materials[:3]:
            print(f"      {m}")
        return materials
    except Exception as e:
        print(f"    [ERR] span解析异常: {e}")
        return []


def extract_detail_info(driver):
    """提取详情页：项目名称、3个截止时间、联系方式、物资表格"""
    import time
    info = {
        'project_name': '', 'contact_person': '', 'contact': '',
        'signup_deadline': '',
        'quote_deadline': '',
        'purchase_deadline': '',
        'materials': []
    }
    try:
        time.sleep(0.3)
        _switch_to_content_iframe(driver)
        body_text = driver.find_element(By.TAG_NAME, "body").text
        body_lines = [line.strip() for line in body_text.splitlines() if line.strip()]
        pdf_detail = {}
        try:
            pdf_url = find_pdf_url(driver)
            if pdf_url:
                pdf_detail = download_and_extract_pdf_detail(pdf_url, driver)
        except Exception as e:
            print(f"    [WARN] PDF项目字段提取失败: {e}")

        # 项目名称
        for pat in [r'采购单名称[：:]\s*(.+)', r'项目名称[：:]\s*(.+)']:
            m = re.search(pat, body_text)
            if m:
                info['project_name'] = m.group(1).strip()
                break
        if pdf_detail.get('project_name'):
            info['project_name'] = pdf_detail['project_name']

        # 报名截止时间
        m = re.search(
            r'报名截止[时日]?[间期]?[：:]\s*(\d{4}[-/]\d{1,2}[-/]\d{1,2}\s*[\d:]*)',
            body_text)
        if m: info['signup_deadline'] = m.group(1).strip()

        # 报价有效期/报价截止
        m = re.search(
            r'报价[有截][效止][期时]?[间]?[：:]\s*(\d{4}[-/]\d{1,2}[-/]\d{1,2}\s*[\d:]*)',
            body_text)
        if m: info['quote_deadline'] = m.group(1).strip()
        if pdf_detail.get('quote_deadline'):
            info['quote_deadline'] = pdf_detail['quote_deadline']

        # 购标截止时间
        info['purchase_deadline'] = (
            _extract_labeled_value(body_text, body_lines, '购标截止时间')
            or _extract_labeled_value(body_text, body_lines, '购标截止日期')
        )
        if pdf_detail.get('purchase_deadline'):
            info['purchase_deadline'] = pdf_detail['purchase_deadline']

        # 联系方式
        info['contact'] = (
            _extract_labeled_value(body_text, body_lines, '采购执行人联系方式')
            or _extract_labeled_value(body_text, body_lines, '联系方式')
        )
        info['contact_person'] = _extract_labeled_value(body_text, body_lines, '采购执行人')
        if pdf_detail.get('contact'):
            info['contact'] = pdf_detail['contact']
        if pdf_detail.get('contact_person'):
            info['contact_person'] = pdf_detail['contact_person']

        # 物资表格
        info['materials'] = _parse_material_table(driver)

        print(f"    项目: {info['project_name'] or '-'}")
        print(f"    报名截止: {info['signup_deadline'] or '-'}")
        print(f"    报价截止: {info['quote_deadline'] or '-'}")
        print(f"    购标截止: {info['purchase_deadline'] or '-'}")
        print(f"    采购执行人: {info['contact_person'] or '-'}")
        print(f"    联系: {info['contact'] or '-'}")
        print(f"    物资: {len(info['materials'])} 条")

        driver.switch_to.default_content()
    except Exception as e:
        print(f"    [ERR] 提取失败：{e}")
        try: driver.switch_to.default_content()
        except: pass
    return info


def _extract_labeled_value(body_text, body_lines, label):
    """Extract values from both inline `标签：值` and two-column/next-line layouts."""
    escaped = re.escape(label)
    inline = re.search(rf'{escaped}\s*[：:]\s*([^\n\r]+)', body_text)
    if inline:
        return _clean_labeled_value(inline.group(1))

    for index, line in enumerate(body_lines):
        if line == label and index + 1 < len(body_lines):
            return _clean_labeled_value(body_lines[index + 1])
        if line.startswith(label):
            suffix = line[len(label):]
            if suffix and not suffix.startswith((' ', '\t', '：', ':')):
                continue
            value = suffix.strip(' ：:\t')
            if value:
                return _clean_labeled_value(value)
    return ''


def _clean_labeled_value(value):
    text = str(value or '').strip()
    text = re.split(
        r'\s+(?:采购执行人联系方式|采购执行人|购标截止时间|购标截止日期|联系方式|报名截止|报价截止)',
        text,
        maxsplit=1,
    )[0].strip()
    return text
