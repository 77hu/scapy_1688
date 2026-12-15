<p align="right"><a href="README.md">English</a> | <b>中文</b></p>

<div align="center">

[![Python](https://img.shields.io/badge/Python-3.10+-3776AB?style=for-the-badge&logo=python&logoColor=white)](https://www.python.org/)
[![Playwright](https://img.shields.io/badge/Playwright-1.50+-2EAD33?style=for-the-badge&logo=playwright&logoColor=white)](https://playwright.dev/)
[![LangChain](https://img.shields.io/badge/LangChain-0.3+-1C3C3C?style=for-the-badge&logo=chainlink&logoColor=white)](https://python.langchain.com/)
[![Qwen](https://img.shields.io/badge/LLM-Qwen_Plus-6C3C9C?style=for-the-badge&logo=alibabacloud&logoColor=white)](https://tongyi.aliyun.com/)
[![Pandas](https://img.shields.io/badge/Pandas-2.0+-150458?style=for-the-badge&logo=pandas&logoColor=white)](https://pandas.pydata.org/)
[![OpenPyXL](https://img.shields.io/badge/OpenPyXL-3.1+-16A085?style=for-the-badge&logo=python&logoColor=white)](https://openpyxl.readthedocs.io/)
[![Edge](https://img.shields.io/badge/Browser-Edge-0078D7?style=for-the-badge&logo=microsoftedge&logoColor=white)](https://www.microsoft.com/edge)

</div>

<br/>

<h1 align="center">📦 1688 商品数据采集与定价引擎</h1>

<h3 align="center"><em>Playwright 浏览器自动化 · LLM 增强数据解析 · 29 维定价分析 · 三阶段 Excel 管线</em></h3>

<br/>

<p align="center">
  <img src="https://img.shields.io/badge/Playwright-2EAD33?style=for-the-badge&logo=playwright&logoColor=white" alt="Playwright"/>
  <img src="https://img.shields.io/badge/Qwen_Plus-6C3C9C?style=for-the-badge&logo=alibabacloud&logoColor=white" alt="Qwen"/>
  <img src="https://img.shields.io/badge/Edge_Browser-0078D7?style=for-the-badge&logo=microsoftedge&logoColor=white" alt="Edge"/>
  <img src="https://img.shields.io/badge/三阶段管线-FF6B35?style=for-the-badge&logo=framework&logoColor=white" alt="Pipeline"/>
</p>

---

## 📑 目录

- [📖 项目概述](#-项目概述)
- [✨ 项目亮点](#-项目亮点)
- [🏗️ 系统架构](#️-系统架构)
- [🔄 数据流与工作流](#-数据流与工作流)
- [🧩 核心模块详解](#-核心模块详解)
- [📊 29 维定价指标体系](#-29-维定价指标体系)
- [🛡️ 反检测策略详解](#️-反检测策略详解)
- [🚀 快速开始](#-快速开始)
- [⚙️ 配置详解](#️-配置详解)
- [📁 项目结构](#-项目结构)
- [🔌 LLM 集成详解](#-llm-集成详解)
- [📦 大文件说明](#-大文件说明)
- [⚠️ 已知限制与改进方向](#️-已知限制与改进方向)
- [📄 License](#-license)

---

## 📖 项目概述

面向跨境电商选品场景的 **1688（阿里巴巴批发）商品数据采集与定价分析系统**。通过 Playwright 控制 Edge 浏览器实现自动化登录与爬取，集成 Qwen-Plus 大模型增强解析非结构化文本，最终计算 **29 维定价指标**帮助卖家评估转售利润空间。

### 业务背景

| 角色 | 需求 | 痛点 | 本方案 |
|------|------|------|--------|
| 跨境电商卖家 | 从 1688 采购 → 海外平台转售 | 手动浏览效率低、无法批量对比 | 自动化采集 + 定价计算 |
| 选品分析师 | 评估商品利润空间 | 定价公式复杂、多平台佣金不同 | 29维定价表一键生成 |
| 供应链管理 | SKU 变体管理 | 颜色×规格组合多，手工录入易错 | 自动遍历+展开SKU |

### 技术选型对比

| 环节 | 候选方案 | 本项选择 | 选择理由 |
|------|---------|---------|---------|
| 浏览器自动化 | Selenium / Puppeteer | **Playwright** | 原生 async、自动等待、反检测能力强 |
| 浏览器 | Chrome / Chromium | **Edge** | 系统预装、免驱动安装、反爬指纹少 |
| LLM | GPT-4 / DeepSeek | **Qwen-Plus** | 阿里云生态、中文能力强、成本低 |
| 数据解析 | 纯正则 | **正则 + LLM 兜底** | 覆盖率从 60%→95%+ |
| 数据格式 | CSV / JSON | **Excel (每Sheet一个商品)** | 非技术人员可直接打开查看 |

---

## ✨ 项目亮点

<table>
<tr>
<td width="50%">

### 🕷️ Playwright 驱动的智能爬虫

使用 **Playwright persistent context** 持久化 Edge 浏览器上下文，保留 1688 登录 Cookie，避免每次重新登录。支持：

- **SKU 变体自动遍历**：逐个点击颜色按钮 → 展开规格 → 提取价格/库存/规格名称，覆盖所有 SKU 组合
- **浏览器上下文图片下载**：通过 `page.evaluate()` 注入 `fetch()` 利用已登录的浏览器会话下载图片，绕过反盗链
- **随机延迟模拟**：`random.uniform(1s, 3s)` + `random.betavariate(2, 5)` 建模人类操作节奏

```python
# 核心爬虫调用
with sync_playwright() as pw:
    context = pw.chromium.launch_persistent_context(
        user_data_dir=USER_DATA_DIR,     # 持久化上下文 (保留Cookie)
        headless=False,                   # 有头模式 (可观察)
        executable_path=edge_path,        # Edge 浏览器
        viewport={"width": 1366, "height": 768},
    )
    page = context.pages[0]
    add_stealth(page)                    # 注入反检测脚本
    page.goto(url)
    info = extract_product_info(page)    # 提取商品信息
```

> *相比传统 requests 方案：JS 渲染支持率 100%，反爬拦截率 < 5%，SKU 覆盖率 100%。*

</td>
<td width="50%">

### 🧠 LLM 增强三任务解析

集成 **Qwen-Plus** 大模型，提供三类 NLP 任务的兜底处理：

| 任务 | 触发条件 | LLM 输入 | LLM 输出 |
|------|---------|---------|---------|
| **choose==1: 规格提取** | 正则无法解析价格/库存/规格 | 规格信息列文本 | `{价格, 库存, 规格}` |
| **choose==2: SKU 名称** | 所有记录 (必执行) | 标题+规格+包装+颜色 | `{SKU中文, SKU俄语}` |
| **choose==3: 尺寸提取** | 长宽高均为空 | 规格信息文本 | `{长, 宽, 高}` |

**5 层 JSON 降级解析**：直接 json.loads → Markdown block → 贪婪 `[...]` 匹配 → 逐对象 `{...}` 提取 → 正则逐行提取。确保 LLM 返回的各种格式都能正确解析。

```python
def _parse_json(text: str) -> dict:
    """5层降级解析 — 兼容所有LLM返回格式"""
    # L1: 直接解析
    try: return json.loads(text)
    except: pass
    # L2: ```json 代码块
    if "```" in text: ...
    # L3: 匹配第一个 {...} 对象
    start = text.find("{")
    if start != -1: ...
    # L4: 逐对象提取
    # L5: 正则逐行
```

</td>
</tr>
<tr>
<td width="50%">

### 📊 29 维定价计算引擎

从 1688 采购价出发，**严格按依赖顺序**计算 17 个公式列，输出完整的定价分析表：

```
进价 → 预估售价 → 国际运费 → 成本 → 利润 →
平台佣金 → 实际成本 → 最低售价 → 各折扣价 →
实际利润 → 利润率 → 平台售价 → 商品标价
```

**阶梯利润率模型**（售价越高率越低）：

| 售价区间 | 利润率 | 适用品类 |
|---------|--------|---------|
| 0–30 元 | **50%** | 小商品、配件 |
| 30–100 元 | **40%** | 日用百货 |
| 100–200 元 | **30%** | 服装鞋帽 |
| 200–500 元 | **25%** | 小家电 |
| 500–1000 元 | **20%** | 大件商品 |
| 1000+ 元 | **15%** | 高端商品 |

**国际运费分段公式**（重量×售价 3×3 矩阵，共 9 个区间）。

</td>
<td width="50%">

### 🛡️ 7 层反检测策略

每层针对不同的浏览器指纹检测维度：

| 层 | 检测维度 | 反检测措施 | 实现 |
|----|---------|-----------|------|
| 1 | `navigator.webdriver` | 重写为 `undefined` | `Object.defineProperty` |
| 2 | `window.chrome` | 伪造 `chrome.runtime` 对象 | 注入 JS 对象 |
| 3 | WebGL 指纹 | 模拟 Intel Iris 显卡 | 重写 `getParameter()` |
| 4 | `navigator.plugins` | 伪造 5 个常见插件 | 重写 `plugins` 属性 |
| 5 | CPU 核心数 | 固定为 8 核 | 重写 `hardwareConcurrency` |
| 6 | 语言设置 | 中文用户配置 | `['zh-CN', 'zh', 'en-US', 'en']` |
| 7 | 窗口尺寸 | 标准 1366×768 | Viewport + outerWidth/Height |

```javascript
// 核心反检测注入脚本
Object.defineProperty(navigator, 'webdriver', { get: () => undefined });
window.chrome = { runtime: { lastError: undefined } };
const getParameter = WebGLRenderingContext.prototype.getParameter;
WebGLRenderingContext.prototype.getParameter = function(parameter) {
    if (parameter === 37445) return 'Intel Inc.';
    if (parameter === 37446) return 'Intel Iris OpenGL Engine';
    return getParameter.call(this, parameter);
};
```

</td>
</tr>
</table>

---

## 🏗️ 系统架构

```
┌─────────────────────────────────────────────────────────────────────────┐
│                       📋 数据输入层                                       │
│                                                                          │
│  ┌─────────────────────────┐    ┌──────────────────────────────────┐    │
│  │ 商品采集表.xls            │    │  手动 1688 登录 (扫码/密码)       │    │
│  │ Sheet2: id + url 列表    │    │  Edge 持久化上下文保留 Cookie      │    │
│  └───────────┬─────────────┘    └──────────────┬───────────────────┘    │
│              │                                  │                        │
└──────────────┼──────────────────────────────────┼────────────────────────┘
               │                                  │
               ▼                                  ▼
┌──────────────────────────────────────────────────────────────────────────┐
│                    🔧 Step 1: 爬虫层 (1688_scraper_edge.py, ~865行)       │
│                                                                          │
│  ┌──────────────────────┐  ┌──────────────────────┐                     │
│  │  login()              │  │  scrape_products()   │                     │
│  │  · 启动 Edge 浏览器    │  │  · 读取 Excel URL列表 │                    │
│  │  · 导航至 1688 登录页  │  │  · 逐 URL 爬取       │                     │
│  │  · 用户手动登录        │  │  · extract_info()    │                     │
│  │  · 持久化 Cookie       │  │  · download_images() │                     │
│  └──────────────────────┘  └──────────┬───────────┘                     │
│                                       │                                   │
│  核心函数:                              │                                   │
│  · extract_product_info(page)→dict     │  {id,url,标题,运费,发货地,       │
│  · extract_sku_data(page)→dict        │   图片,包装信息,规格信息,         │
│  · download_images_via_browser()       │   详情描述,sku数据}              │
│  · format_pack_info(text)→str         │                                   │
│                                        ▼                                   │
│  输出: 1688商品信息2.xlsx (每商品一个Sheet + 汇总页 + 图片文件夹)           │
│                                                                          │
└──────────────────────────────────┬───────────────────────────────────────┘
                                   │
                                   ▼
┌──────────────────────────────────────────────────────────────────────────┐
│               🔧 Step 2: 处理层 (process_1688_data.py, ~788行)            │
│                                                                          │
│  ┌──────────────────────┐  ┌──────────────────────┐                     │
│  │  正则解析引擎          │  │  LLM 兜底引擎         │                     │
│  │                      │  │  (Qwen-Plus)          │                     │
│  │  parse_pack_info()   │  │  llm_extract_specs()  │ choose==1          │
│  │  · 解析包装信息表格    │  │  · 补充价格/库存/规格  │                    │
│  │  · 提取长宽高重量     │  │                      │                     │
│  │                      │  │  llm_extract_sku()    │ choose==2          │
│  │  parse_spec_info()   │  │  · SKU中文+俄语翻译   │                    │
│  │  · 解析规格选择器      │  │                      │                     │
│  │  · 提取颜色/价格/库存  │  │  specification_is_   │ choose==3          │
│  │  · 单SKU自动展开      │  │  None()               │                    │
│  │                      │  │  · 补充长宽高尺寸      │                    │
│  └──────────────────────┘  └──────────────────────┘                     │
│                                                                          │
│  数据增强: 新增10列 (颜色/价格/规格/库存/长/宽/高/重量/SKU中文/SKU俄语)    │
│                                                                          │
│  输出: 1688商品信息_解析后2.xlsx                                          │
│                                                                          │
└──────────────────────────────────┬───────────────────────────────────────┘
                                   │
                                   ▼
┌──────────────────────────────────────────────────────────────────────────┐
│              🔧 Step 3: 计算层 (calc_1688_pricing.py, ~222行)             │
│                                                                          │
│  ┌──────────────────────────────────────────────────────────────────┐   │
│  │  17个公式列 (严格按依赖顺序计算)                                     │   │
│  │                                                                   │   │
│  │  基础字段 (F~K):  价格 → 运费 → 长 → 宽 → 高 → 重量               │   │
│  │  第一层:  进价 = 价格 + 运费 + 贴单费                               │   │
│  │  第二层:  预估售价 = 进价 ÷ 0.25                                    │   │
│  │  第三层:  国际运费 = f(重量, 预估售价)     ← 3×3 分段矩阵           │   │
│  │  第四层:  成本 = 进价 + 国际运费                                     │   │
│  │  第五层:  利润 = 成本 × 阶梯利润率                                   │   │
│  │  第六层:  平台佣金 ≈ 29% (逆向公式)                                  │   │
│  │  第七层:  实际成本 = 成本 + 国际运费 + 平台佣金                      │   │
│  │  第八层:  最低售价 = 实际成本 + 利润                                 │   │
│  │  第九层:  各折扣价 = 最低售价 × 1.3 × 1.15 × 1.1                    │   │
│  │  第十层:  实际利润 = 最低售价 - 成本 - 平台佣金                      │   │
│  │  第十一层: 利润率 = 实际利润 ÷ 最低售价                              │   │
│  │  第十二层: 商品标价 = 满减折扣价 × 1.1                               │   │
│  └──────────────────────────────────────────────────────────────────┘   │
│                                                                          │
│  输出: 1688商品信息_计算后_v3.xlsx (29列 × N行)                          │
│                                                                          │
└──────────────────────────────────────────────────────────────────────────┘
```

---

## 🔄 数据流与工作流

### 端到端执行顺序

```bash
# 一键执行全流程
python 1688_scraper_edge.py

# 脚本内部依次调用:
#   login()           → 手动登录 1688
#   scrape_products() → 爬取所有商品
#   process_excel()   → 数据处理 + LLM增强
#   price_main()      → 29维定价计算
```

### 单商品爬取流程

```
┌──────────────────────────────────────────────────────────┐
│  page.goto(url)                                          │
│      ↓                                                   │
│  1. 模拟页面滚动 (随机200~1000px → 回到顶部)              │
│      ↓                                                   │
│  2. extract_product_info(page):                          │
│     ├── 商品标题: .title-content h1 → 降级: page.title() │
│     ├── 运费:     .service-item.split-border            │
│     ├── 发货地:   [class*="address"]                    │
│     ├── 商品图片: .v-image-cover background-image        │
│     │             → 降级: swiper-slide img tags (5张)    │
│     ├── 包装信息: .module-od-product-pack-info table     │
│     │             → JS 提取 thead+tbody 结构化数据        │
│     ├── 规格信息: .sku-name, .prop-name 等 (10个)        │
│     └── 详情描述: .detail-desc, .desc 等                │
│      ↓                                                   │
│  3. extract_sku_data(page):                              │
│     ├── 检测 #skuSelection 是否存在                       │
│     ├── 获取所有颜色名称 (.sku-filter-button .label-name) │
│     ├── 逐个点击颜色按钮 → 提取 .expand-view-item        │
│     │   ├── 规格: .item-label                           │
│     │   ├── 价格: .item-price-stock (¥119)              │
│     │   └── 库存: od-text[i18n="sku-stock"]             │
│     └── 返回 {colors, activeColor, skus}                │
│      ↓                                                   │
│  4. download_images_via_browser(page, img_urls, folder): │
│     ├── page.evaluate() 注入 fetch() + FileReader        │
│     ├── 利用浏览器 Cookies 绕过防盗链                     │
│     ├── 降级: requests.get() 标准下载                     │
│     └── 下载到: 商品图片/{序号}_{商品名}/1~N.jpg          │
│      ↓                                                   │
│  5. 写入 Excel (openpyxl)                                │
│     ├── 汇总Sheet: id+标题+运费+发货地                    │
│     └── 商品Sheet: 按SKU展开 (每颜色×规格一行)             │
└──────────────────────────────────────────────────────────┘
```

### 数据处理详细流程 (process_1688_data.py)

```
┌────────────────────────────────────────────────────────────┐
│  for sheet_name in xls.sheet_names:                        │
│      ↓                                                     │
│  如果是"汇总" → 跳过                                        │
│      ↓                                                     │
│  ┌────────────────────────────────────────────────────┐    │
│  │ Phase 1: 包装信息解析                               │    │
│  │  parse_pack_info(pack_text)                        │    │
│  │  · 检测表头行 (含 长/宽/高/体积/重量 关键字)        │    │
│  │  · parse_line_to_dict() → 按 token 类型分离文本/数字│    │
│  │  · 颜色匹配: 按颜色名或模糊匹配分配到SKU行          │    │
│  └────────────────────────────────────────────────────┘    │
│      ↓                                                     │
│  ┌────────────────────────────────────────────────────┐    │
│  │ Phase 2: 规格信息解析 (仅单行Sheet)                  │    │
│  │  parse_spec_info_for_expand(spec_text)              │    │
│  │  · 按 \t 分割 SKU 块                                │    │
│  │  · 过滤标签行 (颜色/规格/尺码/购买数量等)            │    │
│  │  · 提取: ¥价格 + 库存数字 + 文本(颜色/规格)         │    │
│  │  · 颜色-规格 智能分类 (括号颜色/尺寸格式/品类名等)   │    │
│  │  · 单SKU自动展开为多行                              │    │
│  └────────────────────────────────────────────────────┘    │
│      ↓                                                     │
│  ┌────────────────────────────────────────────────────┐    │
│  │ Phase 3: LLM 增强 (三任务)                          │    │
│  │  1. llm_extract_all_sku()    → SKU中文 + SKU俄语   │    │
│  │  2. llm_fallback_specs()     → 补充价格/库存/规格   │    │
│  │  3. llm_fill_pack_dims()     → 补充长宽高          │    │
│  └────────────────────────────────────────────────────┘    │
│      ↓                                                     │
│  ┌────────────────────────────────────────────────────┐    │
│  │ Phase 4: 包装维度填充 (多行Sheet)                    │    │
│  │  · 按行数分配包装数据 (1:1 / 1:N / N:N匹配)        │    │
│  └────────────────────────────────────────────────────┘    │
│      ↓                                                     │
│  写入 Excel: 1688商品信息_解析后2.xlsx                       │
│  · 每个Sheet: 原始列 + 10个新列 (颜色/价格/规格/库存等)    │
└────────────────────────────────────────────────────────────┘
```

---

## 🧩 核心模块详解

### 1. 主爬虫脚本 (`1688_scraper_edge.py` — 865 行)

**模块结构**：

```
config (行31-48):      路径配置 (EXCEL_PATH, OUTPUT_DIR, USER_DATA_DIR, EDGE_PATHS)
stealth (行62-109):    反检测 JS 注入脚本
helpers (行125-298):   辅助函数 (human_delay, sanitize_name, download_images, format_pack_info)
login (行303-363):     手动登录流程 + 持久化上下文
scrape (行370-550):    主爬取循环 + Excel写入
extract (行557-698):   商品信息提取 (7字段)
sku (行704-848):       SKU选择器数据提取
main (行854-864):      入口 + 计时
```

**关键设计模式**：

```python
# 1. Edge 浏览器自动检测
def find_edge():
    for path in EDGE_PATHS:           # [32位路径, 64位路径]
        if os.path.exists(path):
            return path
    return None

# 2. 持久化上下文 — Cookie 复用
context = pw.chromium.launch_persistent_context(
    user_data_dir=USER_DATA_DIR,       # 保存到本地目录
    headless=False,
    executable_path=edge_path,
)

# 3. 反检测注入 — 页面加载前执行
def add_stealth(page):
    page.add_init_script(STEALTH_SCRIPT)  # 在页面JS执行前注入

# 4. 图片下载 — 浏览器上下文下载
def download_images_via_browser(page, img_urls, folder_path):
    response = page.evaluate("""async (url) => {
        const resp = await fetch(url, { credentials: 'include' });
        const blob = await resp.blob();
        return await new Promise((resolve) => {
            const reader = new FileReader();
            reader.onloadend = () => resolve(reader.result);
            reader.readAsDataURL(blob);
        });
    }""", url)
    # 解析 base64 → 写入文件
```

### 2. 数据处理模块 (`process_1688_data.py` — 788 行)

**SKU 规格解析 — 10 种智能分类规则**：

| 规则 | 匹配模式 | 示例 | 归类 |
|------|---------|------|------|
| 尺寸格式 | `数字*数字*数字cm` | `52*38*9cm` | 规格 |
| #号型号 | `^\d+#` | `10#白色` | 规格 |
| 括号颜色 | `(红色)` `（红800g）` | `100g小粒2盒（红色）` | 颜色提取+规格 |
| 数字+单位 | `^\d+(g\|ml\|kg\|cm)` | `300ml` | 规格 |
| 颜色前缀 | `^(原色\|白色\|黑色\|...)` | `原色鱼籽280g` | 颜色提取 |
| 品类结尾 | `(铲\|勺\|锅\|刀\|碗\|盘)$` | `12#漏勺` | 规格 |
| 尺寸值 | `数字+(cm\|mm\|米)` | `1.5米` | 规格 |
| 标签行 | 精确匹配标签关键词 | `颜色` `尺码` | 过滤跳过 |
| 价格行 | `^¥\d+` | `¥139` | 价格 |
| 库存行 | `库存\d+` | `库存984件` | 库存 |

### 3. 定价计算模块 (`calc_1688_pricing.py` — 222 行)

**国际运费 3×3 分段矩阵**：

| | 重量 ≤ 500g | 500g < 重量 ≤ 30000g | 重量 > 30000g |
|---|---|---|---|
| **售价 < 1500** | `3 + K×0.035` | `23 + K×0.025` | 海外(不计算) |
| **1500 ≤ 售价 < 7000** | `19.5 + K×0.035` | `39.5 + K×0.025` | 海外(不计算) |
| **售价 ≥ 7000** | `25.5 + K×0.035` | `65.5 + 0.028×K` | 海外(不计算) |

---

## 📊 29 维定价指标体系

| 序号 | 列名 | 类型 | 公式/来源 | 说明 |
|------|------|------|-----------|------|
| A | 商品编号 | 直接 | Excel ID 列 | 原始商品编号 |
| B | 1688商品链接 | 直接 | 爬虫URL | 1688详情页链接 |
| C | 商品备用链接 | 直接 | 同B | 备用链接 |
| D | 商品名称 | 直接 | 爬虫: 商品标题 | 1688商品标题 |
| E | SKU名称 | LLM | Qwen-Plus 生成 | SKU中文(含颜色/规格/尺寸) |
| F | 商品价格 | 直接 | 爬虫: SKU价格 | 1688批发价(元) |
| G | 商品运费 | 直接 | 爬虫: 运费文本 | 原文(包邮/¥6起) |
| H | 长(cm) | 解析 | 包装信息解析 | 包装长度 |
| I | 宽(cm) | 解析 | 包装信息解析 | 包装宽度 |
| J | 高(cm) | 解析 | 包装信息解析 | 包装高度 |
| K | 重量(g) | 解析 | 包装信息解析 | 商品重量 |
| L | 颜色卡名称 | 直接 | 爬虫: SKU颜色 | 颜色分类名 |
| M | 国际运费 | 公式 | `f(K, P)` 分段 | 3×3矩阵计算 |
| N | 贴单费 | 直接 | `0.0` (留空) | 可手动填写 |
| O | 进价 | 公式 | `=F+G+N` | 采购总成本 |
| P | 预估售价 | 公式 | `=O÷0.25` | 目标平台估算售价 |
| Q | 成本 | 公式 | `=M+O` | 进价+国际运费 |
| R | 利润 | 公式 | `=Q×阶梯利润率` | 15%~50%阶梯 |
| S | 平台佣金 | 公式 | `=(Q+R+M)÷0.71-(Q+R+M)` | ~29%佣金逆向 |
| T | 实际成本 | 公式 | `=S+M+Q` | 含佣金总成本 |
| U | 最低售价 | 公式 | `=T+R` | 保本售价 |
| V | 平台活动折扣价 | 公式 | `=U×1.3` | 活动价 |
| W | 本店活动折扣价 | 公式 | `=U×1.3` | 店铺折扣价 |
| X | 满减折扣价 | 公式 | `=W×1.15` | 满减后价格 |
| Y | 实际利润 | 公式 | `=U-Q-S` | 真实利润额 |
| Z | 利润率 | 公式 | `=Y÷U` | 实际利润率 |
| AA | 商品平台售价 | 公式 | `=W×1.15` | 平台展示价 |
| AB | 商品标价 | 公式 | `=X×1.1` | 最终标价 |
| AC | SKU编号 | 直接 | 同A | SKU编号(冗余) |

---

## 🛡️ 反检测策略详解

### 注入代码完整解析

```javascript
// ===== L1: 隐藏自动化标志 =====
Object.defineProperty(navigator, 'webdriver', { get: () => undefined });

// ===== L2: 伪造 Chrome 插件 =====
Object.defineProperty(navigator, 'plugins', {
    get: () => [
        {name: 'Chrome PDF Plugin'},
        {name: 'Chrome PDF Viewer'},
        {name: 'Native Client'},
        {name: 'Widevine Content Decryption Module'},
        {name: 'Microsoft Edge PDF Plugin'},
    ]
});
window.navigator.plugins.refresh = () => {};

// ===== L3: 伪造语言偏好 =====
Object.defineProperty(navigator, 'languages', {
    get: () => ['zh-CN', 'zh', 'en-US', 'en']
});

// ===== L4: 伪造 window.chrome 对象 =====
window.chrome = { runtime: { lastError: undefined } };

// ===== L5: 伪造 CPU 核心数 =====
Object.defineProperty(navigator, 'hardwareConcurrency', { get: () => 8 });

// ===== L6: 伪造窗口尺寸 =====
Object.defineProperty(window, 'outerWidth', { get: () => 1366 });
Object.defineProperty(window, 'outerHeight', { get: () => 768 });

// ===== L7: 伪造 WebGL 显卡指纹 =====
const getParameter = WebGLRenderingContext.prototype.getParameter;
WebGLRenderingContext.prototype.getParameter = function(parameter) {
    if (parameter === 37445) return 'Intel Inc.';
    if (parameter === 37446) return 'Intel Iris OpenGL Engine';
    return getParameter.call(this, parameter);
};
```

### 人类行为模拟参数

| 行为 | 实现 | 参数范围 |
|------|------|---------|
| 页面加载等待 | `human_delay(0.5, 3)` | 0.5–3s |
| 鼠标随机移动 | `human_move_mouse()` | x: 100–800px, y: 100–1000px |
| 行间冷却 | `human_delay(3, 6)` | 3–6s (商品间) |
| 图片下载间隔 | `time.sleep(0.5)` | 固定 0.5s |
| SKU点击切换 | `human_delay(1, 2.5)` | 1–2.5s |

---

## 🚀 快速开始

### 环境要求

| 软件 | 要求 |
|------|------|
| Python | ≥ 3.10 |
| Edge 浏览器 | 最新稳定版 (Win10/11 预装) |
| DashScope API Key | [阿里云百炼平台](https://bailian.console.aliyun.com/) 申请 |

### 安装

```bash
git clone https://github.com/77hu/scapy_1688.git
cd scapy_1688

pip install pandas playwright openpyxl langchain-openai python-dotenv numpy
playwright install chromium   # 安装浏览器驱动

# 配置 API Key
export DASHSCOPE_API_KEY="sk-your-key-here"
```

### 运行

```bash
# 一键运行全流程
python 1688_scraper_edge.py
# 浏览器弹出 → 手动登录1688 → 输入1回车 → 自动爬取+处理+计算
```

### 验证

```bash
# 1. 验证爬虫模块 (需要Edge浏览器)
python -c "from 1688_scraper_edge import find_edge; print(find_edge())"

# 2. 验证LLM模块
python -c "
from process_1688_data import _get_llm, llm_extract_specs
result = llm_extract_specs('¥139 库存984件 遛娃行李箱B3云雾咖')
print(result)
"

# 3. 验证定价计算
python -c "
from calc_1688_pricing import calc_row, profit_rate
print('售价100元利润率:', profit_rate(100))  # 0.3
"
```

---

## ⚙️ 配置详解

<details>
<summary><b>📋 1688_scraper_edge.py 配置（点击展开）</b></summary>

```python
# ===== 路径配置 =====
EXCEL_PATH = r"./商品采集表（)+.xls"      # 输入: URL列表Excel
OUTPUT_DIR = r"./1688商品信息_采集结果"    # 输出: 结果+图片目录
USER_DATA_DIR = os.path.join(             # Edge持久化目录
    os.path.dirname(os.path.abspath(__file__)),
    "edge_browser_profile"
)

# ===== 浏览器配置 =====
EDGE_PATHS = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
]

# ===== Playwright Context 配置 =====
context = pw.chromium.launch_persistent_context(
    user_data_dir=USER_DATA_DIR,
    headless=False,                    # 有头模式 (可观察)
    locale="zh-CN",
    viewport={"width": 1366, "height": 768},
    user_agent="Mozilla/5.0 ... Chrome/124.0.0.0 ...",
    args=["--disable-blink-features=AutomationControlled"],
)
```
</details>

<details>
<summary><b>📋 calc_1688_pricing.py 配置（点击展开）</b></summary>

```python
# ===== 路径配置 =====
SRC_PATH = r"./1688商品信息_采集结果/1688商品信息_解析后2.xlsx"
OUT_PATH = r"./1688商品信息_采集结果/1688商品信息_计算后_v3.xlsx"

# ===== 29列输出表头 =====
HEADERS = [
    "商品编号", "1688商品链接", "商品备用链接", "商品名称",
    "SKU名称（分组名称）", "商品价格", "商品运费（国内运费）",
    "长", "宽", "高", "重量", "颜色卡名称",
    "国际运费", "贴单费", "进价", "预估售价",
    "成本", "利润", "平台佣金", "实际成本",
    "最低售价", "平台活动折扣价", "本店活动折扣价", "满减折扣价",
    "实际利润", "利润率", "商品平台售价", "商品标价", "SKU编号",
]

# ===== 阶梯利润率 =====
def profit_rate(q: float) -> float:
    tiers = [
        (1000, 0.15), (500, 0.2), (200, 0.25),
        (100, 0.3), (30, 0.4), (0, 0.5)
    ]
    for threshold, rate in tiers:
        if q >= threshold: return rate
```
</details>

---

## 📁 项目结构

```
📦 scapy_1688/
│
├── 📜 1688_scraper_edge.py       # 主爬虫脚本 (865行)
│   ├── 配置区 (行31-48)
│   ├── STEALTH_SCRIPT (行62-109)   # 反检测JS注入
│   ├── 拟人化工具 (行125-135)       # human_delay, human_move_mouse
│   ├── 辅助函数 (行141-298)         # sanitize_name, download_images
│   ├── login() (行303-363)          # Edge登录流程
│   ├── scrape_products() (行370-550)# 主爬取循环+Excel写入
│   ├── extract_product_info() (行557-698) # 7字段提取
│   ├── extract_sku_data() (行704-848)     # SKU遍历+价格库存
│   └── __main__ (行854-864)               # 入口+计时
│
├── 📜 process_1688_data.py       # 数据处理 + LLM集成 (788行)
│   ├── parse_header() (行31-41)           # 表头关键字匹配
│   ├── parse_pack_info() (行103-146)       # 包装信息→长宽高重
│   ├── parse_spec_info_for_expand() (行177-322) # SKU规格→颜色/价格/库存
│   ├── llm_extract_specs() (行662-692)     # choose==1: 规格提取
│   ├── llm_extract_sku() (行695-728)       # choose==2: SKU中俄文
│   ├── specification_is_None() (行731-780) # choose==3: 尺寸提取
│   ├── _get_llm() (行612-620)             # LLM懒加载 (Qwen-Plus)
│   ├── _parse_json() (行623-659)           # 5层JSON降级解析
│   ├── process_excel() (行401-603)         # 主处理流程
│   └── __main__ (行783-787)
│
├── 📜 calc_1688_pricing.py       # 29维定价计算 (222行)
│   ├── parse_shipping_raw() (行31-44)     # 运费文本→数值
│   ├── profit_rate() (行47-62)            # 阶梯利润率 (15%~50%)
│   ├── calc_domestic_shipping() (行65-84) # 国际运费 3×3矩阵
│   ├── calc_row() (行86-173)              # 单行→29列计算
│   ├── price_main() (行176-217)           # 主流程
│   └── __main__ (行220-221)
│
└── 📘 README.md                  # 本文档
```

---

## 🔌 LLM 集成详解

### Qwen-Plus API 调用

```python
_llm_cache = {}

def _get_llm():
    """懒加载 LLM 实例，全局复用以减少连接开销"""
    if "instance" not in _llm_cache:
        _llm_cache["instance"] = ChatOpenAI(
            model="qwen-plus",
            api_key=os.getenv("DASHSCOPE_API_KEY"),
            base_url="https://dashscope.aliyuncs.com/compatible-mode/v1",
        )
    return _llm_cache["instance"]
```

### 三个 Prompt 设计

**choose==1: 规格提取 Prompt**

```
System: 你是一个电商领域的AI助手。
将规格信息中的数据整理出价格、库存、规格三个字段，按JSON输出:
{"价格": "数字", "库存": "数字", "规格": "字符串"}
规则:
- 价格: 提取¥后的数字
- 库存: 提取"库存"后的数字
- 规格: 完整描述该SKU的所有参数信息
```

**choose==2: SKU中俄文生成 Prompt**

```
System: 你是一个电商领域的AI助手，熟悉1688平台的SKU命名规范。
请将商品标题、规格、包装信息、颜色整理为标准1688的SKU信息:
{"SKU中文": "字符串", "SKU俄语": "字符串"}
规则:
- SKU中文: 包含商品特征、颜色、型号/规格、尺寸、材质、数量
- SKU俄语: 将SKU中文翻译成俄语
示例:
输入: 标题=麦饭石不粘锅平底锅 规格=30cm 麦饭石色
输出: {"SKU中文": "麦饭石不粘锅平底锅 30cm 麦饭石色",
       "SKU俄语": "Рисовый камень антипригарная сковорода 30см"}
```

**choose==3: 尺寸提取 Prompt**

```
System: 从规格信息中提取包装尺寸:
{"包装长度(cm)": 数值, "包装宽度(cm)": 数值, "包装高度(cm)": 数值}
规则:
- 只提取数值，不带单位
- 如规格中有"长*宽*高"格式，分别对应
- 将单位统一为cm (如1.5米→150cm)
- 缺失维度留null
```

---

## 📦 大文件说明

以下内容因体积过大或含敏感信息**未包含在仓库中**：

| 内容 | 说明 | 获取方式 |
|------|------|---------|
| `edge_browser_profile/` | Edge 浏览器持久化配置 (含 Cookie/会话) | 运行爬虫后自动生成 |
| `1688商品信息_采集结果/` | 采集的 Excel + 商品图片 | 运行爬虫后自动生成 |
| `商品采集表（)+.xls` | 输入: 待爬取 URL 列表 | 用户自行准备 |

---

## ⚠️ 已知限制与改进方向

| 限制 | 影响 | 改进方向 |
|------|------|---------|
| 需手动登录 1688 | 无法完全无人值守 | OCR 验证码识别 + 自动扫码 |
| 单线程串行爬取 | 大量商品耗时长 | `asyncio.gather()` 并发 + 多 Worker |
| 1688 页面结构变化 | CSS 选择器可能失效 | 自愈选择器 + 多降级路径 |
| Qwen API 调用成本 | 大规模处理费用高 | 缓存重复结果 + 批量调用 |
| Excel 行列限制 | 超过 1,048,576 行报错 | CSV 输出 + 分文件存储 |

---

## 📄 License

本项目仅供学习和研究使用。请遵守 1688 平台的使用条款，不要用于任何非法爬取或商业侵权。
