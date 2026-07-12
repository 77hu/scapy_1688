"""
1688 商品数据采集脚本（Edge 浏览器版）

功能：
    每次运行：打开 Edge 浏览器 → 用户手动登录 1688 → 登录成功后直接爬取商品详情 → 导出为 Excel（每个商品一个Sheet）→ 下载商品图片

依赖：
    pip install pandas playwright requests -i https://pypi.tuna.tsinghua.edu.cn/simple
    playwright install chromium
    # 加速下载浏览器驱动：
    # set PLAYWRIGHT_DOWNLOAD_HOST=https://npmmirror.com/mirrors/playwright
    # playwright install chromium

运行：
    python 1688_scraper_edge.py
"""

import time
import os
import re
import random
import requests
from playwright.sync_api import sync_playwright
from time import sleep
import pandas as pd
import numpy as np
from process_1688_data import process_excel
from calc_1688_pricing import price_main
# ============================================================
# 配置区 —— 修改路径时只需改这里
# ============================================================

# 输入的 Excel 文件路径（包含待爬取的商品 URL 列表）
# EXCEL_PATH = r"C:\Users\123\Downloads\淘宝数据采集\商品采集表（)+.xls"
EXCEL_PATH = r"./商品采集表（)+.xls"
# 输出目录（Excel 和图片文件夹都放在这里）
# OUTPUT_DIR = r"C:\Users\123\Downloads\淘宝数据采集\1688商品信息_采集结果"
OUTPUT_DIR = r"./1688商品信息_采集结果"
# Edge 浏览器用户数据目录（保存 cookies、缓存等）
USER_DATA_DIR = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "edge_browser_profile"
)

# Edge 浏览器可执行文件路径（按优先级排列，自动检测第一个存在的路径）
EDGE_PATHS = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",  # 32位版本（最常见）
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",        # 64位版本
]


def find_edge():
    """查找 Edge 浏览器的安装路径，返回第一个存在的路径，找不到返回 None"""
    for path in EDGE_PATHS:
        if os.path.exists(path):
            return path
    return None


# ============================================================
# 反检测脚本 —— 注入到每个页面，隐藏 Playwright 自动化特征
# ============================================================
STEALTH_SCRIPT = """
// 隐藏 navigator.webdriver 标志（1688 检测自动化的首要指标）
Object.defineProperty(navigator, 'webdriver', { get: () => undefined });

// 伪造浏览器 plugins 列表（真实 Chrome/Edge 会有这些插件）
Object.defineProperty(navigator, 'plugins', {
    get: () => [
        {name: 'Chrome PDF Plugin'},
        {name: 'Chrome PDF Viewer'},
        {name: 'Native Client'},
        {name: 'Widevine Content Decryption Module'},
        {name: 'Microsoft Edge PDF Plugin'},
    ]
});

// 伪造浏览器语言设置（模拟中文用户）
Object.defineProperty(navigator, 'languages', {
    get: () => ['zh-CN', 'zh', 'en-US', 'en']
});

// 伪造 window.chrome 对象（Headless Chrome 没有这个对象）
window.chrome = { runtime: { lastError: undefined } };

// 伪造 CPU 核心数（真实机器通常 4-16 核）
Object.defineProperty(navigator, 'hardwareConcurrency', { get: () => 8 });

// 覆盖 permissions.query 方法，防止通过权限检测识别自动化浏览器
const originalQuery = window.navigator.permissions.query;
window.navigator.permissions.query = (parameters) =>
    parameters.name === 'notifications' ?
        Promise.resolve({ state: Notification.permission }) :
        originalQuery(parameters);

// 补充 plugins 对象的 refresh 方法
window.navigator.plugins.refresh = () => {};

// 伪造窗口尺寸（与 viewport 配置一致）
Object.defineProperty(window, 'outerWidth', { get: () => 1366 });
Object.defineProperty(window, 'outerHeight', { get: () => 768 });

// 伪造 WebGL 显卡信息（模拟 Intel 集成显卡）
const getParameter = WebGLRenderingContext.prototype.getParameter;
WebGLRenderingContext.prototype.getParameter = function(parameter) {
    if (parameter === 37445) return 'Intel Inc.';              // UNMASKED_VENDOR_WEBGL
    if (parameter === 37446) return 'Intel Iris OpenGL Engine'; // UNMASKED_RENDERER_WEBGL
    return getParameter.call(this, parameter);
};
"""


def add_stealth(page):
    """
    注入反检测脚本到页面
    add_init_script 会在页面任何 JS 执行前注入，确保检测脚本最先生效
    """
    page.add_init_script(STEALTH_SCRIPT)


# ============================================================
# 拟人化工具函数
# ============================================================


def human_delay(min_s=1, max_s=3):
    """随机延迟，模拟人工操作节奏，避免固定间隔被识别为机器人"""
    time.sleep(random.uniform(min_s, max_s))


def human_move_mouse(page):
    """模拟鼠标随机移动到页面上某位置，增加真人行为特征"""
    x = random.randint(100, 800)
    y = random.randint(100, 1000)
    page.mouse.move(x, y)


# ============================================================
# 辅助函数
# ============================================================

def sanitize_sheet_name(name):
    """清理 Sheet 名称（Excel Sheet 名最多31字符，不能包含 \\ / ? * [ ] :）"""
    # 替换非法字符
    name = re.sub(r'[\\/?*\[\]:]', '_', name)
    # 截断到31字符
    return name[:31]


def sanitize_folder_name(name):
    """清理文件夹名，移除 Windows 非法字符"""
    name = re.sub(r'[<>:"/\\|?*]', '_', name)
    name = name.strip()[:50]  # Windows 路径长度限制
    return name


def download_images(img_urls, folder_path):
    """下载图片到指定文件夹"""
    if not os.path.exists(folder_path):
        os.makedirs(folder_path)

    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
        'Referer': 'https://detail.1688.com/',
    }

    downloaded = 0
    for i, url in enumerate(img_urls, 1):
        try:
            ext = '.jpg'
            # 尝试从 URL 中提取文件扩展名
            url_ext_match = re.search(r'\.(jpg|jpeg|png|gif|webp)(?:\?|$)', url, re.IGNORECASE)
            if url_ext_match:
                ext = '.' + url_ext_match.group(1).lower()
                if ext == '.jpeg':
                    ext = '.jpg'

            filename = f"{i}{ext}"
            filepath = os.path.join(folder_path, filename)

            resp = requests.get(url, headers=headers, timeout=15)
            if resp.status_code == 200 and len(resp.content) > 100:
                with open(filepath, 'wb') as f:
                    f.write(resp.content)
                downloaded += 1
                print(f"    已下载: {filename}")
            else:
                print(f"    跳过无效图片: {url[:60]}...")
        except Exception as e:
            print(f"    下载失败: {url[:60]}... ({e})")

        # 图片间轻量间隔
        if i < len(img_urls):
            time.sleep(0.5)

    return downloaded


def format_pack_info(text):
    """
    处理包装信息文本，将表格数据按行整理，列之间用空格分隔
    原始格式示例：
        商品件重尺
        规格长(cm)宽(cm)高(cm)体积(cm³)重量(g)
        16cm煎炒锅（无盖）－－－－－320
    处理后：
        商品件重尺
        规格 长(cm) 宽(cm) 高(cm) 体积(cm³) 重量(g)
        16cm煎炒锅（无盖） － － － － 320
    """
    if not text or text == "未获取到":
        return text

    lines = text.strip().split('\n')
    formatted_lines = []

    for line in lines:
        line = line.strip()
        if not line:
            continue

        # 用正则匹配表格行的模式：多个字段值连续排列
        # 常见的列分隔模式：数字/中文/符号连续出现但属于不同单元格
        # 策略：在字段值之间插入空格

        # 如果包含 td 标签残留，先清理
        line = re.sub(r'</?t[drh]>', ' ', line)

        # 检测是否是表头或数据行：如果有连续多个 field-value 模式的值
        # 在 "－"（破折号）前后加空格
        line = re.sub(r'([^\s])－', r'\1 －', line)
        line = re.sub(r'－([^\s])', r'－ \1', line)

        # 在数字+中文 和 数字/括号 之间插入空格（不同单元格边界）
        # 匹配：中文)数字 或 数字中文(数字 等模式
        line = re.sub(r'([一-鿿]\)）)(\d)', r'\1 \2', line)
        line = re.sub(r'(\d)([一-鿿]+\()', r'\1 \2', line)

        # 多个连续空格合并为一个
        line = re.sub(r'\s+', ' ', line)

        formatted_lines.append(line)

    return '\n'.join(formatted_lines) if formatted_lines else "未获取到"


def download_images_via_browser(page, img_urls, folder_path):
    """通过 Playwright 浏览器下载图片（利用已登录的浏览器上下文）"""
    if not os.path.exists(folder_path):
        os.makedirs(folder_path)

    downloaded = 0
    for i, url in enumerate(img_urls, 1):
        try:
            ext = '.jpg'
            url_ext_match = re.search(r'\.(jpg|jpeg|png|gif|webp)(?:\?|$)', url, re.IGNORECASE)
            if url_ext_match:
                ext = '.' + url_ext_match.group(1).lower()
                if ext == '.jpeg':
                    ext = '.jpg'

            filename = f"{i}{ext}"
            filepath = os.path.join(folder_path, filename)

            # 通过浏览器上下文下载，利用 1688 的认证状态
            response = page.evaluate("""async (url) => {
                try {
                    const resp = await fetch(url, { credentials: 'include' });
                    const blob = await resp.blob();
                    return await new Promise((resolve) => {
                        const reader = new FileReader();
                        reader.onloadend = () => resolve(reader.result);
                        reader.readAsDataURL(blob);
                    });
                } catch(e) {
                    return null;
                }
            }""", url)

            if response:
                # data:image/jpeg;base64,...
                match = re.match(r'data:image/\w+;base64,(.+)', response)
                if match:
                    import base64
                    img_data = base64.b64decode(match.group(1))
                    with open(filepath, 'wb') as f:
                        f.write(img_data)
                    downloaded += 1
                    print(f"    已下载: {filename}")

            # 图片间轻量间隔，避免浏览器TCP连接堆积导致超时
            if i < len(img_urls):
                time.sleep(0.5)
        except Exception as e:
            print(f"    下载失败: {url[:60]}...")

    return downloaded


# ============================================================
# 第一步：登录 1688
# ============================================================
def login():
    """
    每次运行流程：
    1. 打开 Edge 浏览器并导航到 1688 登录页
    2. 用户手动完成登录（扫码或密码）
    3. 登录成功后自动进入爬取流程
    """
    print("步骤1：正在打开 Edge 浏览器...")
    print("请在浏览器中手动完成 1688 登录（扫码或密码）")
    print("登录成功后，回到终端输入 1 并回车。\n")

    edge_path = find_edge()
    if not edge_path:
        print("未找到 Microsoft Edge 浏览器")
        return

    with sync_playwright() as pw:
        context = pw.chromium.launch_persistent_context(
            user_data_dir=USER_DATA_DIR,
            headless=False,
            executable_path=edge_path,
            locale="zh-CN",
            viewport={"width": 1366, "height": 768},
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
            args=[
                "--disable-blink-features=AutomationControlled",
            ],
        )
        page = context.pages[0] if context.pages else context.new_page()
        add_stealth(page)

        human_move_mouse(page)
        human_delay(1, 3)

        print("正在打开 1688 登录页...")
        page.goto("https://login.1688.com/", wait_until="domcontentloaded", timeout=30000)
        human_delay(2)
        print(f"当前页面: {page.title()}")

        if "登录" not in page.title() and "login" not in page.url.lower():
            print("登录页未正常加载，尝试备用链接...")
            page.goto("https://login.1688.com/member/jump.htm", wait_until="domcontentloaded", timeout=30000)
            human_delay(2)

        print("\n请在浏览器中完成登录（扫码或密码）...")
        print("如果页面被拦截，可以在地址栏手动输入 pass.1688.com 回车")

        try:
            user_input = input("\n>>> 登录成功并看到首页后，请输入 1 并回车: ")
        except EOFError:
            print("\n检测到非交互模式，请手动登录后重新运行。")
            return

        if user_input.strip() == "1":
            print("\n确认登录成功，开始爬取...")
        else:
            print("已取消。")
            return

        context.close()

    scrape_products()


# ============================================================
# 第二步：爬取商品数据
# ============================================================
def scrape_products():
    """
    爬取流程：
    1. 读取 Excel 中的商品 URL 列表
    2. 使用持久化上下文启动浏览器
    3. 逐个访问商品详情页，提取信息
    4. 每个商品写入独立的 Excel Sheet
    5. 下载商品图片到对应文件夹
    """
    print("\n步骤2：读取 Excel 并开始爬取...")

    df = pd.read_excel(EXCEL_PATH, sheet_name="Sheet2")
    urls = df[["id", "url"]].to_dict("records")
    print(f"共 {len(urls)} 个商品待爬取")

    edge_path = find_edge()

    # 创建输出目录
    if not os.path.exists(OUTPUT_DIR):
        os.makedirs(OUTPUT_DIR)

    with sync_playwright() as pw:
        context = pw.chromium.launch_persistent_context(
            user_data_dir=USER_DATA_DIR,
            headless=False,
            executable_path=edge_path,
            locale="zh-CN",
            viewport={"width": 1366, "height": 768},
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
            args=["--disable-blink-features=AutomationControlled"],
        )

        page = context.pages[0] if context.pages else context.new_page()
        add_stealth(page)

        # 存储所有商品结果，用于后续写入 Excel
        results = []

        for i, item in enumerate(urls, 1):
            url = item["url"]
            item_id = item["id"]
            print(f"\n[{i}/{len(urls)}] 正在爬取: {url[:60]}...")
            sleep(2)
            try:
                human_move_mouse(page)
                human_delay(0.5, 3)

                page.goto(url, wait_until="domcontentloaded", timeout=30000)
                human_delay(2, 5)

                info = extract_product_info(page)
                info["id"] = item_id
                info["url"] = url

                # 提取 SKU 选择器数据（颜色、规格、价格、库存）
                sku_data = extract_sku_data(page)
                info["sku数据"] = sku_data

                # 处理包装信息：表格列之间用空格分隔
                if info.get("包装信息") and info["包装信息"] != "未获取到":
                    info["包装信息"] = format_pack_info(info["包装信息"])

                results.append(info)

                # 下载商品图片，并将 info 中的图片字段改为本地路径
                img_urls_raw = info.get("商品图片", "")
                if img_urls_raw and img_urls_raw != "未获取到":
                    img_urls = [u.strip() for u in img_urls_raw.split(";") if u.strip()]
                    folder_name = f"{i:02d}_{sanitize_folder_name(info.get('商品标题', '商品')[:20])}"
                    img_folder = os.path.join(OUTPUT_DIR, "商品图片", folder_name)

                    # 优先通过浏览器下载（利用认证状态）
                    downloaded = download_images_via_browser(page, img_urls, img_folder)
                    if downloaded == 0:
                        # 降级到 requests 下载
                        downloaded = download_images(img_urls, img_folder)

                    if downloaded > 0:
                        # 将图片字段替换为本地文件路径（用分号分隔）
                        local_paths = []
                        for j in range(1, downloaded + 1):
                            # 遍历可能的扩展名
                            for ext in ['.jpg', '.jpeg', '.png', '.gif', '.webp']:
                                fp = os.path.join(img_folder, f"{j}{ext}")
                                if os.path.exists(fp):
                                    local_paths.append(fp)
                                    break
                        info["商品图片"] = "; ".join(local_paths) if local_paths else img_folder
                        print(f"    共下载 {downloaded} 张图片到: {img_folder}")
                else:
                    print("    无商品图片")

                print(f"  ✓ {info['商品标题'][:40]}...")

            except Exception as e:
                print(f"  ✗ 失败: {e}")
                results.append({
                    "id": item_id,
                    "url": url,
                    "商品标题": "爬取失败",
                    "运费": "未获取到",
                    "发货地": "未获取到",
                    "商品图片": "未获取到",
                    "包装信息": "未获取到",
                    "规格信息": "未获取到",
                    "详情描述": "未获取到",
                    "sku数据": None,
                })

            if i < len(urls):
                human_delay(3, 6)

        context.close()

    # 写入 Excel：每个商品一个 Sheet，统一字段结构
    excel_path = os.path.join(OUTPUT_DIR, "1688商品信息2.xlsx")
    ALL_COLS = ["id", "url", "商品标题", "运费", "发货地", "商品图片", "包装信息", "规格信息", "详情描述", "颜色", "价格", "规格", "库存"]

    with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
        # 汇总 Sheet
        summary_data = []
        for r in results:
            summary_data.append({
                "id": r.get("id"),
                "商品标题": r.get("商品标题"),
                "运费": r.get("运费"),
                "发货地": r.get("发货地"),
            })
        summary_df = pd.DataFrame(summary_data)
        summary_df.to_excel(writer, sheet_name="汇总", index=False)

        # 每个商品一个独立 Sheet（统一字段）
        for idx, r in enumerate(results, 1):
            sheet_name = sanitize_sheet_name(f"{idx}_{r.get('商品标题', '商品')}")
            sku = r.get("sku数据")

            rows_data = []
            if sku and sku.get("skus"):
                # 有 SKU：每个颜色+规格一行，商品信息重复填充
                for s in sku["skus"]:
                    row = {
                        "id": r.get("id", ""),
                        "url": r.get("url", ""),
                        "商品标题": r.get("商品标题", ""),
                        "运费": r.get("运费", ""),
                        "发货地": r.get("发货地", ""),
                        "商品图片": r.get("商品图片", ""),
                        "包装信息": r.get("包装信息", ""),
                        "规格信息": r.get("规格信息", ""),
                        "详情描述": r.get("详情描述", ""),
                        "颜色": s.get("颜色", ""),
                        "价格": s.get("价格", ""),
                        "规格": s.get("规格", ""),
                        "库存": s.get("库存", ""),
                    }
                    rows_data.append(row)
            else:
                # 无 SKU：一行，SKU字段留空
                row = {
                    "id": r.get("id", ""),
                    "url": r.get("url", ""),
                    "商品标题": r.get("商品标题", ""),
                    "运费": r.get("运费", ""),
                    "发货地": r.get("发货地", ""),
                    "商品图片": r.get("商品图片", ""),
                    "包装信息": r.get("包装信息", ""),
                    "规格信息": r.get("规格信息", ""),
                    "详情描述": r.get("详情描述", ""),
                    "颜色": "",
                    "价格": "",
                    "规格": "",
                    "库存": "",
                }
                rows_data.append(row)

            df = pd.DataFrame(rows_data)
            # 确保列顺序
            df = df[ALL_COLS]
            df.to_excel(writer, sheet_name=sheet_name, index=False)

    print(f"\n采集完成！Excel 已保存到: {excel_path}")
    print(f"商品图片已保存到: {os.path.join(OUTPUT_DIR, '商品图片')}")


# ============================================================
# 商品信息提取
# ============================================================
def extract_product_info(page):
    """
    从 1688 商品详情页提取信息

    提取字段：商品标题、运费、发货地、商品图片、包装信息、规格信息、详情描述
    """
    info = {}

    scroll_pos = random.randint(200, 1000)
    page.evaluate(f"window.scrollTo(0, {scroll_pos})")
    human_delay(0.5, 1.5)
    page.evaluate("window.scrollTo(0, 0)")
    human_delay(0.5, 1)

    # 1. 商品标题（优先 .title-content h1）
    try:
        title = page.locator('.title-content h1').first.inner_text(timeout=8000)
        info["商品标题"] = title.strip() if title.strip() else page.title()
    except:
        try:
            title = page.locator('h1.d-title, h1.detail-title, .detail-title, h1').first.inner_text(timeout=5000)
            info["商品标题"] = title.strip() if title.strip() else page.title()
        except:
            info["商品标题"] = page.title()

    # 2. 运费
    try:
        freight_el = page.locator('.service-item.split-border').first
        info["运费"] = freight_el.inner_text(timeout=8000).strip()
    except:
        try:
            freight_el = page.locator('[class*="freight"], [class*="shipping"], [class*="deliveryFee"]').first
            info["运费"] = freight_el.inner_text(timeout=5000).strip()
        except:
            info["运费"] = "未获取到"

    # 3. 发货地
    try:
        location_el = page.locator(
            '[class*="address"], [class*="location"], '
            '.location, .shipAddress, [class*="shipAddress"], '
            '[class*="deliveryAddress"], .place'
        ).first
        info["发货地"] = location_el.inner_text(timeout=8000).strip()
    except:
        info["发货地"] = "未获取到"

    # 4. 商品图片（优先 .v-image-cover background-image，降级 img 标签）
    try:
        img_els = page.locator('.v-image-cover').all()
        img_urls = []
        for el in img_els:
            style = el.get_attribute("style", timeout=5000) or ""
            match = re.search(r'url\(["\']?(.*?)["\']?\)', style)
            if match:
                url = match.group(1)
                if url.startswith("http"):
                    img_urls.append(url)
        if not img_urls:
            img_els = page.locator(
                '.swiper-slide img, .offer-img img, .main-img img, .img img, '
                '[class*="mainImage"] img, .image-viewer img'
            ).all()
            for el in img_els[:5]:
                src = el.get_attribute("src", timeout=5000) or el.get_attribute("data-src", timeout=5000)
                if src and src.startswith("http"):
                    img_urls.append(src)
        info["商品图片"] = "; ".join(img_urls) if img_urls else "未获取到"
    except:
        info["商品图片"] = "未获取到"

    # 5. 包装信息（.module-od-product-pack-info 表格内容）
    try:
        pack_el = page.locator('.module-od-product-pack-info').first
        # 尝试提取表格数据，行列结构化处理
        table_rows = page.evaluate("""() => {
            const container = document.querySelector('.module-od-product-pack-info');
            if (!container) return null;
            const table = container.querySelector('table');
            if (!table) return null;

            const result = { headers: [], rows: [] };

            // 提取表头
            const thead = table.querySelector('thead');
            if (thead) {
                const ths = thead.querySelectorAll('th');
                result.headers = Array.from(ths).map(th => th.textContent.trim());
            }

            // 提取数据行
            const tbody = table.querySelector('tbody');
            if (tbody) {
                const trs = tbody.querySelectorAll('tr');
                result.rows = Array.from(trs).map(tr => {
                    const tds = tr.querySelectorAll('td');
                    return Array.from(tds).map(td => td.textContent.trim());
                });
            }

            return result;
        }""")

        if table_rows and table_rows.get('headers'):
            # 表头用空格连接
            header_line = " ".join(table_rows['headers'])
            lines = [header_line]
            # 每行数据用空格连接
            for row in table_rows['rows']:
                lines.append(" ".join(row))
            info["包装信息"] = "\n".join(lines)
        else:
            info["包装信息"] = pack_el.inner_text(timeout=8000).strip()[:1000]
    except:
        try:
            pack_el = page.locator('[class*="pack-info"], [class*="PackInfo"], [class*="packageInfo"]').first
            info["包装信息"] = pack_el.inner_text(timeout=5000).strip()[:1000]
        except:
            info["包装信息"] = "未获取到"

    # 6. 规格/SKU 信息
    try:
        sku_els = page.locator(
            '.sku-name, .prop-name, .sku-item, [class*="sku"], '
            '[class*="spec"], .property-item, .offer-attribute'
        ).all()
        sku_texts = [el.inner_text(timeout=5000).strip() for el in sku_els[:10]]
        info["规格信息"] = " | ".join(sku_texts) if sku_texts else "未获取到"
    except:
        info["规格信息"] = "未获取到"

    # 7. 详情描述
    try:
        detail_el = page.locator(
            '.detail-desc, .desc, .detail-content, [class*="detailContent"], '
            '.offer-desc, [class*="description"], [class*="detailDesc"]'
        ).first
        detail_text = detail_el.inner_text(timeout=8000).strip()[:500]
        info["详情描述"] = detail_text if detail_text else "未获取到"
    except:
        info["详情描述"] = "未获取到"

    return info


# ============================================================
# SKU 数据提取（#skuSelection）
# ============================================================
def extract_sku_data(page):
    """
    从 #skuSelection 提取 SKU 选择器数据（颜色 + 规格价格库存）
    逐个点击颜色按钮，采集每个颜色对应的规格、价格、库存
    不是所有商品都有此模块，不存在时返回 None
    """
    has_sku = page.query_selector('#skuSelection')
    if not has_sku:
        return None

    try:
        # 先获取所有颜色名称
        colors = page.evaluate(r"""() => {
            const colors = [];
            const colorBtns = document.querySelectorAll('#skuSelection .sku-filter-button');
            colorBtns.forEach(btn => {
                const nameEl = btn.querySelector('.label-name');
                if (nameEl) {
                    const name = nameEl.textContent.trim();
                    if (name) colors.push(name);
                }
            });
            return colors;
        }""")

        if not colors:
            return None

        # 先记录初始激活颜色
        active_color = page.evaluate(r"""() => {
            const btn = document.querySelector('#skuSelection .sku-filter-button.active .label-name');
            return btn ? btn.textContent.trim() : '';
        }""")

        # 逐个点击颜色，采集对应的规格数据
        all_skus = []  # [{颜色, 规格, 价格, 库存}, ...]

        for idx, color in enumerate(colors):
            # 点击颜色按钮
            page.evaluate(r"""(colorName) => {
                const btns = document.querySelectorAll('#skuSelection .sku-filter-button');
                btns.forEach(btn => {
                    const nameEl = btn.querySelector('.label-name');
                    if (nameEl && nameEl.textContent.trim() === colorName) {
                        btn.click();
                    }
                });
            }""", color)

            human_delay(1, 2.5)  # 随机等待，模拟人工

            # 提取当前颜色下的规格列表
            skus = page.evaluate(r"""() => {
                const items = [];
                const specItems = document.querySelectorAll('#skuSelection .expand-view-item');
                specItems.forEach(item => {
                    const labelEl = item.querySelector('.item-label');
                    const label = labelEl ? (labelEl.textContent.trim() || labelEl.getAttribute('title') || '') : '';

                    // 价格
                    let price = '';
                    const priceEl = item.querySelector('.item-price-stock');
                    if (priceEl) {
                        const priceText = priceEl.textContent.trim();
                        const m = priceText.match(/¥\s*([\d.]+)/);
                        if (m) price = m[1];
                    }

                    // 库存
                    let stock = '';
                    const stockEl = item.querySelector('od-text[i18n="sku-stock"]');
                    if (stockEl) {
                        try {
                            const data = JSON.parse(stockEl.getAttribute('data') || '[]');
                            stock = data[0] || '';
                        } catch(e) {
                            stock = stockEl.textContent.trim();
                        }
                    }

                    if (label) {
                        items.push({ 规格: label, 价格: price, 库存: stock });
                    }
                });
                return items;
            }""")

            if skus:
                for sku in skus:
                    all_skus.append({
                        "颜色": color,
                        "规格": sku["规格"],
                        "价格": sku["价格"],
                        "库存": sku["库存"],
                    })
                print(f"    [{color}] {len(skus)} 个规格")

        # 如果点击无效，尝试用初始状态提取一次
        if not all_skus:
            skus = page.evaluate(r"""() => {
                const items = [];
                const specItems = document.querySelectorAll('#skuSelection .expand-view-item');
                specItems.forEach(item => {
                    const labelEl = item.querySelector('.item-label');
                    const label = labelEl ? (labelEl.textContent.trim() || labelEl.getAttribute('title') || '') : '';
                    let price = '';
                    const priceEl = item.querySelector('.item-price-stock');
                    if (priceEl) {
                        const priceText = priceEl.textContent.trim();
                        const m = priceText.match(/¥\s*([\d.]+)/);
                        if (m) price = m[1];
                    }
                    let stock = '';
                    const stockEl = item.querySelector('od-text[i18n="sku-stock"]');
                    if (stockEl) {
                        try {
                            const data = JSON.parse(stockEl.getAttribute('data') || '[]');
                            stock = data[0] || '';
                        } catch(e) {
                            stock = stockEl.textContent.trim();
                        }
                    }
                    if (label) {
                        items.push({ 规格: label, 价格: price, 库存: stock });
                    }
                });
                return items;
            }""")
            if skus:
                for sku in skus:
                    all_skus.append({
                        "颜色": active_color or "默认",
                        "规格": sku["规格"],
                        "价格": sku["价格"],
                        "库存": sku["库存"],
                    })

        return {
            "colors": colors,
            "activeColor": active_color,
            "skus": all_skus,
        }
    except Exception as e:
        print(f"  SKU数据提取异常: {e}")
        return None


# ============================================================
# 程序入口
# ============================================================
if __name__ == "__main__":
    t1=time.time()

    login()
    print("#"*20,'抓取完成','#'*20)
    process_excel()
    print("#"*20,'文件处理完成','#'*20)
    price_main()
    print("#"*20,'价格计算完成','#'*20)
    print("#"*20,'项目完成','#'*20)
    print(f'总耗时：{np.round(time.time()-t1,3)}s')
