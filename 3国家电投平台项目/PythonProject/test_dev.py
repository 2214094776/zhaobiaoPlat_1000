"""国电投采购公告爬取工具 - 主脚本"""
from selenium import webdriver
from selenium.webdriver.edge.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time
import tkinter as tk
from tkinter import messagebox
from scraper_utils import (wait_and_click, is_material_project,
                           extract_detail_info, DATE_FILTER)
from excel_export import export_to_excel
from captcha_solver import auto_close_popup, solve_slider_captcha


def popup(title, msg):
    """弹窗提示，用户点确定后继续"""
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    messagebox.showinfo(title, msg, parent=root)
    root.destroy()

print("=" * 60)
print("  国电投采购公告爬取工具")
print("=" * 60)

# 1. 启动Edge浏览器（Selenium自动管理驱动）
driver = webdriver.Edge()
driver.maximize_window()
wait = WebDriverWait(driver, 20)

driver.get("https://ebid.espic.com.cn")
time.sleep(3)

# 2. 自动关闭弹窗
print("\n尝试自动关闭弹窗...")
auto_close_popup(driver)

# 3. 导航
wait_and_click(driver, "//*[contains(text(), '采购信息')]", "点击采购信息")
wait_and_click(driver, "//*[contains(text(), '采购公告')]", "点击采购公告")

# 4. 先切换 iframe（验证码在iframe内部）
print("\n切换到 iframe...")
time.sleep(5)  # 等页面跳转完成
try:
    iframe = wait.until(EC.presence_of_element_located((By.ID, "iframe")))
    driver.switch_to.frame(iframe)
    print("[OK] 已切换到 iframe")
    time.sleep(2)
except Exception as e:
    print(f"[ERR] iframe 切换失败：{e}")

# 5. 验证码（先尝试超级鹰自动，失败则手动）
print("\n尝试自动解决验证码...")
if not solve_slider_captcha(driver):
    print("[!] 自动验证失败，请手动完成")
    popup("操作提示", "自动验证码失败，\n请手动完成后点击【确定】")

# 6. 分页循环收集所有项目
all_projects = []
link_map = {}
skip_labels = ['采购公告', '变更/二次公告', '成交候选人公示',
               '成交结果公告', '终止公告', '非招信息']
page_num = 0

while True:
    page_num += 1
    print(f"\n{'='*40} 第 {page_num} 页 {'='*40}")

    # 滚动加载当前页
    for sc in range(3):
        driver.execute_script(f"window.scrollTo(0, {(sc+1)*500})")
        time.sleep(1)
    driver.execute_script(
        "window.scrollTo(0, document.body.scrollHeight)")
    time.sleep(1.5)
    driver.execute_script("window.scrollTo(0, 0)")
    time.sleep(1)

    # 收集当前页链接（累加到link_map）
    for a in driver.find_elements(By.TAG_NAME, "a"):
        try:
            t = a.text.strip()
            h = a.get_attribute("href") or ""
            if t and h and len(t) > 5:
                link_map[t] = h
        except:
            continue

    # 解析当前页项目列表
    body_text = driver.find_element(By.TAG_NAME, "body").text
    text_lines = body_text.split('\n')
    page_projects = []
    idx = 0
    while idx < len(text_lines):
        line = text_lines[idx].strip()
        if (len(line) == 10 and line.count('-') == 2
                and line[:4].isdigit()):
            date = line
            title = ""
            for off in range(1, 5):
                if idx + off < len(text_lines):
                    c = text_lines[idx + off].strip()
                    if c and c not in skip_labels:
                        title = c
                        break
            if title:
                href = ""
                for lt, lh in link_map.items():
                    if title[:15] in lt or lt in title:
                        href = lh
                        break
                page_projects.append({
                    'publish_time': date,
                    'title': title,
                    'href': href
                })
            idx += 2
        else:
            idx += 1

    all_projects.extend(page_projects)
    print(f"  本页: {len(page_projects)} 个, 累计: {len(all_projects)}")

    # 日期检查：本页最早日期 < 筛选日期 → 停止翻页
    if page_projects:
        oldest = min(p['publish_time'] for p in page_projects)
        print(f"  本页最早日期: {oldest}")
        if oldest < DATE_FILTER:
            print(f"  [OK] 已超过筛选日期 {DATE_FILTER}，停止翻页")
            break
    else:
        print("  [!] 本页无项目，停止")
        break

    # 尝试点击"下一页"
    next_ok = False
    for sel in ["//a[contains(text(),'下一页')]",
                "//a[text()='>']", "//a[text()='>>']",
                "//li[contains(@class,'next')]/a",
                "//a[contains(@class,'next')]",
                "//span[contains(text(),'下一页')]"]:
        try:
            btn = driver.find_element(By.XPATH, sel)
            if btn.is_displayed() and btn.is_enabled():
                btn.click()
                next_ok = True
                print(f"  [OK] 翻页成功")
                time.sleep(3)
                break
        except:
            continue
    if not next_ok:
        print("  [PDF] 已到最后一页")
        break

print(f"\n[OK] 共收集 {len(all_projects)} 个项目（{page_num}页）")

# 7. 筛选：日期 + 物资类关键词
filtered = [p for p in all_projects if p['publish_time'] >= DATE_FILTER]
print(f"日期筛选后（>= {DATE_FILTER}）: {len(filtered)} 个")

material_projects = []
for p in filtered:
    if is_material_project(p['title']):
        material_projects.append(p)
    else:
        print(f"  [SKIP] 排除: {p['title'][:50]}")

print(f"\n[OK] 物资类项目: {len(material_projects)} 个")
for idx, p in enumerate(material_projects):
    print(f"  {idx+1}. [{p['publish_time']}] {p['title'][:55]}")
    print(f"     href: {p['href'][:70] if p['href'] else '[ERR] 无'}")

# ===== 10. 退出 iframe，用 driver.get() 逐个访问详情页 =====
print("\n" + "=" * 60)
print("退出 iframe，开始逐个访问详情页...")
driver.switch_to.default_content()

results = []
for idx, mp in enumerate(material_projects):
    print(f"\n{'=' * 60}")
    print(f"[{idx+1}/{len(material_projects)}] {mp['title'][:50]}")

    if not mp['href']:
        print("  [!] 无链接，跳过")
        continue

    try:
        print(f"  导航到: {mp['href'][:70]}")
        driver.get(mp['href'])
        # 等待页面加载完成
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )
        time.sleep(3)

        # 提取详情
        detail = extract_detail_info(driver)
        title = detail['project_name'] or mp['title']
        results.append({
            'title': title,
            'publish_time': mp['publish_time'],
            'signup_deadline': detail['signup_deadline'],
            'quote_deadline': detail['quote_deadline'],
            'purchase_deadline': detail['purchase_deadline'],
            'contact': detail['contact'],
            'materials': detail['materials']
        })
        print(f"  [OK] 提取完成")

    except Exception as e:
        print(f"  [ERR] 失败：{e}")

# ===== 11. 导出 Excel =====
if results:
    export_to_excel(results)
else:
    print("\n[!] 没有提取到数据")

print(f"\n[OK] 完成！共处理 {len(results)} 个物资类采购项目")
popup("完成", f"采集完成！共处理 {len(results)} 个项目\n点击确定关闭浏览器")
driver.quit()