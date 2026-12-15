<h1 align="center">📦 scapy_1688 — 1688 Product Scraper & Cross-Border Pricing Engine</h1>

<p align="center">
  <b>An end-to-end pipeline that scrapes 1688 (Alibaba wholesale) product pages with Playwright, enriches them with an LLM, and computes a 29-column cross-border resale pricing sheet</b><br>
  <em>Playwright (Edge) automation · Qwen-Plus LLM parsing · SKU variant traversal · tiered-margin pricing model · Excel output</em>
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Python-3.10+-3776AB?logo=python&logoColor=white" alt="Python">
  <img src="https://img.shields.io/badge/Playwright-1.50+-2EAD33?logo=playwright&logoColor=white" alt="Playwright">
  <img src="https://img.shields.io/badge/LLM-Qwen_Plus-6C3C9C?logoColor=white" alt="Qwen">
  <img src="https://img.shields.io/badge/Pandas-2.0+-150458?logo=pandas&logoColor=white" alt="Pandas">
  <img src="https://img.shields.io/badge/Excel-openpyxl-16A085?logoColor=white" alt="openpyxl">
</p>

<p align="center">
  <b>English</b> | <a href="README_zh.md">中文文档</a>
</p>

---

## What is scapy_1688?

**scapy_1688** is a **cross-border e-commerce product research pipeline** for sourcing from **1688 (Alibaba's wholesale marketplace)**. A **Playwright**-driven Edge browser logs in and scrapes product detail pages — traversing every SKU variant (color × spec) to capture price, stock, and dimensions — then a **Qwen-Plus LLM** parses messy unstructured spec text (with a 5-layer JSON-fallback parser) and generates bilingual (Chinese/Russian) SKU names. Finally a deterministic **pricing engine** computes **29 columns** of landed-cost and resale metrics (purchase price, international shipping via a 3×3 weight/price matrix, tiered margin, platform commission, minimum and list prices, profit rate) and writes a per-product Excel workbook. It is built for sellers evaluating resale margin when buying from 1688 and selling abroad.

## ✨ Key Features

- 🕷️ **Playwright + persistent Edge context** — keeps the 1688 login session (cookies) across runs; drives a real browser so JS-rendered SKU selectors and images load fully.
- 🎯 **Full SKU-variant traversal** — clicks through every color, expands each spec, and extracts price / stock / spec name for all combinations, then downloads images through the logged-in browser context (bypassing hotlink protection).
- 🧠 **LLM-enhanced parsing (Qwen-Plus)** — three tasks: (1) regex-fallback spec extraction (price/stock/spec), (2) bilingual SKU name generation (Chinese + Russian), (3) package-dimension extraction; all guarded by a 5-layer JSON degradation parser that tolerates any LLM output format.
- 📊 **29-column pricing engine** — computes landed cost and resale economics in strict dependency order, including a **3×3 international-shipping matrix** (weight × price bands) and a **tiered margin model** (50% for items under ¥30 down to 15% above ¥1000).
- 📑 **Excel-first output** — one sheet per product plus a summary sheet, so non-technical users can open results directly; API key is read from the `DASHSCOPE_API_KEY` environment variable.

## 🚀 Quick Start

```bash
git clone https://github.com/77hu/scapy_1688.git
cd scapy_1688

pip install pandas playwright openpyxl langchain-openai python-dotenv numpy
playwright install chromium

export DASHSCOPE_API_KEY="sk-your-key-here"   # Aliyun Bailian / DashScope

# One command runs the whole pipeline: login → scrape → LLM-parse → price
python 1688_scraper_edge.py
```

The three stages can also run independently: `1688_scraper_edge.py` (scrape), `process_1688_data.py` (parse + LLM enrich), `calc_1688_pricing.py` (pricing).

## 🏗️ Pipeline

```
商品采集表.xls (URL list)  +  manual 1688 login (persistent cookie)
        ▼
[1] 1688_scraper_edge.py  (~865 lines)
    login() → scrape_products() → extract_product_info() → extract_sku_data()
    → download_images_via_browser() → 1688商品信息2.xlsx (per-product sheets)
        ▼
[2] process_1688_data.py  (~788 lines)
    regex parse (pack/spec) + Qwen-Plus LLM fallback (3 tasks)
    → +10 columns (color/price/spec/stock/L/W/H/weight/SKU-zh/SKU-ru)
        ▼
[3] calc_1688_pricing.py  (~222 lines)
    17 formula columns in dependency order (shipping matrix + tiered margin)
    → 1688商品信息_计算后_v3.xlsx (29 columns × N rows)
```

## 🛠️ Tech Stack

`Python 3.10+` · `Playwright` (Edge, persistent context) · `LangChain` / `langchain-openai` · Qwen-Plus (DashScope) · `pandas` · `openpyxl` · `python-dotenv` — web scraping, browser automation, e-commerce product research, cross-border pricing, LLM data extraction, 1688 / Alibaba wholesale.

## ❓ FAQ

### What does the 29-column pricing sheet actually compute?

Starting from the 1688 purchase price it derives, in order: domestic purchase cost (price + freight + label fee), estimated retail price, international shipping (from a weight × price 3×3 matrix), total cost, tiered profit, platform commission (~29% reverse-computed), real cost, minimum viable price, several discount price points, actual profit, and profit margin — giving a seller the full landed-cost-to-list-price picture per SKU.

### Why use an LLM instead of pure regex parsing?

1688 spec/packaging text is highly irregular. Regex covers the common patterns; the Qwen-Plus LLM handles the remainder (and generates bilingual SKU names). A 5-layer JSON-fallback parser makes the LLM output robust regardless of formatting, lifting overall field coverage well above regex alone.

### Does it require a logged-in 1688 account?

Yes — login is manual (scan/password) once; Playwright's persistent context stores the session so subsequent runs reuse the cookies. Image downloads use the logged-in browser context to satisfy hotlink protection.

## ⚠️ Known Limitations

- Requires manual 1688 login (no unattended CAPTCHA solving).
- Scraping is single-threaded/serial; large catalogs take time.
- 1688 page-structure changes can break CSS selectors.
- LLM calls incur API cost at scale.

## 📄 License

For learning and research purposes. Please comply with 1688's terms of service; do not use for illegal scraping or commercial infringement. © [77hu](https://github.com/77hu)

---

<p align="center">
  If this saved you time, a ⭐ star helps other sellers find it.<br>
  <sub><a href="README_zh.md">中文文档：完整架构图、反检测策略、29 维定价公式与 LLM Prompt 设计</a></sub>
</p>
