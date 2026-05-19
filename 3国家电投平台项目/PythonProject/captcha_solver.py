"""验证码自动处理 - 弹窗关闭 + 超级鹰滑块验证"""
import time
import random
import io
import requests
from hashlib import md5
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from config import (CJY_USERNAME, CJY_PASSWORD,
                    CJY_SOFT_ID, CJY_CAPTCHA_TYPE)


def auto_close_popup(driver):
    """自动关闭首页弹窗/广告 - 直接调用JS函数"""
    time.sleep(3)
    # 最可靠方式：直接执行页面自带的关闭函数
    try:
        driver.execute_script("closeImportantNotice()")
        print("  [OK] JS关闭通知弹窗")
        time.sleep(1)
        return True
    except:
        pass
    # 备选：点击关闭按钮
    try:
        el = driver.find_element(By.CSS_SELECTOR,
            "#importantNotice a")
        if el.is_displayed():
            el.click()
            print("  [OK] 点击关闭通知弹窗")
            time.sleep(1)
            return True
    except:
        pass
    print("  [!] 未检测到弹窗")
    return False


class ChaojiyingClient:
    """超级鹰API封装"""
    URL = 'http://upload.chaojiying.net/Upload/Processing.php'

    def __init__(self):
        self.params = {
            'user': CJY_USERNAME,
            'pass2': md5(CJY_PASSWORD.encode()).hexdigest(),
            'softid': CJY_SOFT_ID,
        }

    def post_pic(self, img_bytes, codetype):
        """提交验证码图片，返回识别结果"""
        self.params['codetype'] = codetype
        files = {'userfile': ('captcha.png', img_bytes)}
        r = requests.post(self.URL, data=self.params, files=files)
        return r.json()

    def report_error(self, im_id):
        """报告识别错误（退还题分）"""
        params = dict(self.params)
        params['id'] = im_id
        r = requests.post(
            'http://upload.chaojiying.net/Upload/ReportError.php',
            data=params)
        return r.json()


# 验证码容器选择器（实际DOM: <div id="captcha">）
CAPTCHA_SEL = "#captcha"
# 背景图canvas选择器（第一个canvas是背景，第二个.block是拼图块）
BG_CANVAS_SEL = "#captcha canvas:first-of-type"
# 滑块按钮选择器
SLIDER_SEL = "#captcha .slider"
# 拼图块canvas选择器
BLOCK_SEL = "#captcha canvas.block"


def _find_gap_opencv(driver):
    """OpenCV本地识别缺口位置 → CSS拖拽距离"""
    import cv2
    import numpy as np
    import base64

    # 用toDataURL获取canvas原始内容(保留alpha)
    data = driver.execute_script("""
        var bg = document.querySelector(
            '#captcha canvas:first-of-type');
        var bk = document.querySelector(
            '#captcha canvas.block') ||
            document.querySelectorAll(
            '#captcha canvas')[1];
        return {
            bg: bg.toDataURL('image/png'),
            bk: bk.toDataURL('image/png'),
            cssW: bg.getBoundingClientRect().width,
            canvasW: bg.width
        };
    """)

    def decode(b64_str):
        b = base64.b64decode(b64_str.split(',')[1])
        return np.frombuffer(b, np.uint8)

    # 背景(灰度)
    bg = cv2.imdecode(decode(data['bg']),
                      cv2.IMREAD_GRAYSCALE)

    # 拼图块(含alpha) → 裁剪到实际区域
    bk_rgba = cv2.imdecode(decode(data['bk']),
                           cv2.IMREAD_UNCHANGED)
    alpha = bk_rgba[:, :, 3]
    rows = np.any(alpha > 10, axis=1)
    cols = np.any(alpha > 10, axis=0)
    r0, r1 = np.where(rows)[0][[0, -1]]
    c0, c1 = np.where(cols)[0][[0, -1]]
    bk_crop = cv2.cvtColor(
        bk_rgba[r0:r1+1, c0:c1+1],
        cv2.COLOR_BGRA2GRAY)

    print(f"  [CV] bg:{bg.shape} "
          f"block裁剪:{bk_crop.shape} "
          f"from ({c0},{r0})")

    # Canny + 模板匹配
    bg_e = cv2.Canny(bg, 100, 200)
    bk_e = cv2.Canny(bk_crop, 100, 200)
    res = cv2.matchTemplate(
        bg_e, bk_e, cv2.TM_CCOEFF_NORMED)
    _, val, _, loc = cv2.minMaxLoc(res)
    gap_x = loc[0]

    # canvas内部像素 → CSS像素 + 微调补偿
    css_w = data['cssW']
    canvas_w = data['canvasW']
    drag = int(gap_x * css_w / canvas_w) + 11

    # 调试图
    from PIL import Image, ImageDraw
    bg_bytes = base64.b64decode(
        data['bg'].split(',')[1])
    dbg = Image.open(io.BytesIO(bg_bytes))
    d = ImageDraw.Draw(dbg)
    bh, bw = bk_crop.shape[:2]
    d.rectangle([gap_x, loc[1],
                 gap_x+bw, loc[1]+bh],
                outline='lime', width=3)
    dbg.save("debug_captcha.png")

    print(f"  [CV] 缺口:{gap_x} "
          f"置信:{val:.3f} → {drag}px")
    return drag


def solve_slider_captcha(driver, max_retry=8):
    """纯OpenCV滑块验证码识别"""
    for attempt in range(max_retry):
        print(f"  验证码尝试 {attempt+1}/{max_retry}...")
        try:
            WebDriverWait(driver, 15).until(
                lambda d: d.execute_script(
                    "return document.readyState"
                ) == "complete")
            time.sleep(2)

            if not driver.execute_script(
                "return !!document.getElementById"
                "('captcha')"):
                print("  #captcha不存在")
                time.sleep(3)
                continue

            WebDriverWait(driver, 10).until(
                EC.presence_of_element_located(
                    (By.ID, "captcha")))
            time.sleep(1)

            # OpenCV识别
            try:
                drag = _find_gap_opencv(driver)
            except Exception as e:
                print(f"  [CV] 失败:{e}")
                continue

            if not drag or drag < 10:
                print("  距离无效，跳过")
                continue

            slider = driver.find_element(
                By.CSS_SELECTOR, SLIDER_SEL)
            print(f"  拖拽:{drag}px")
            _drag_slider(driver, slider, drag)
            time.sleep(2)

            # 检查
            try:
                vis = driver.execute_script(
                    "var e=document.querySelector("
                    "'#captcha');"
                    "return e&&e.offsetParent!==null")
                if not vis:
                    print("  [OK] 通过!")
                    return True
                print("  [!] 失败，重试")
            except:
                print("  [OK] 通过!")
                return True
            time.sleep(1)
        except Exception as e:
            print(f"  [ERR] {e}")
    return False


def _drag_slider(driver, slider, distance):
    """模拟人工拖拽（一次性构建完整动作链）"""
    print(f"  拖拽距离: {distance}px")

    # 生成人工轨迹（先快后慢）
    tracks = []
    current = 0
    mid = distance * 0.7  # 70%的路程加速
    while current < distance:
        if current < mid:
            step = random.randint(5, 15)
        else:
            step = random.randint(1, 4)
        if current + step > distance:
            step = distance - current
        tracks.append(step)
        current += step

    # 一次性构建动作链
    action = ActionChains(driver)
    action.click_and_hold(slider)
    action.pause(0.3)
    for step in tracks:
        y = random.randint(-1, 1)
        action.move_by_offset(step, y)
        action.pause(random.uniform(0.01, 0.03))
    # 末尾微调（模拟人类回弹）
    action.move_by_offset(-1, 0)
    action.pause(0.1)
    action.move_by_offset(1, 0)
    action.pause(0.2)
    action.release()
    action.perform()
