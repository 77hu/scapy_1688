import pandas as pd
import re
import sys
import io

from langchain_openai import ChatOpenAI
import os
from dotenv import load_dotenv
from langchain_core.prompts import ChatPromptTemplate
from langchain_core.output_parsers import StrOutputParser
import json

load_dotenv()


sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

INPUT_PATH = r"./1688商品信息_采集结果/1688商品信息2.xlsx"
OUTPUT_PATH = r"./1688商品信息_采集结果/1688商品信息_解析后2.xlsx"

# 新增的4个包装维度列
PACK_DIM_COLS = ["包装长度(cm)", "包装宽度(cm)", "包装高度(cm)", "重量(g)"]

# 解析表头时按顺序匹配的关键字
HEADER_KWS = ["颜色", "长(cm)", "宽(cm)", "高(cm)", "体积(cm³)", "体积(cm)", "重量(g)"]

# 输出列顺序（在所有原始列之后追加这些新列）
NEW_COLS_ORDER = ["颜色", "价格", "规格", "库存", "包装长度(cm)", "包装宽度(cm)", "包装高度(cm)", "重量(g)", "SKU中文", "SKU俄语"]


def parse_header(line):
    """从表头行按顺序提取列名"""
    cols = []
    for kw in HEADER_KWS:
        if kw in line:
            cols.append(kw)
    # 去重：如果同时匹配到体积(cm³)和体积(cm)，只保留更精确的
    if "体积(cm³)" in cols and "体积(cm)" in cols:
        cols.remove("体积(cm)")
    return cols


def parse_line_to_dict(line, header_cols):
    """根据表头将一行数据解析为 dict"""
    tokens = line.split()
    if not tokens:
        return {}

    token_info = []
    for t in tokens:
        if t in ("－", "—"):
            token_info.append((t, False, True))
        elif re.match(r'^[\d.]+$', t):
            token_info.append((t, True, False))
        else:
            token_info.append((t, False, False))

    num_count = 0
    split_idx = len(token_info)
    for ti in range(len(token_info) - 1, -1, -1):
        if token_info[ti][1] or token_info[ti][2]:
            num_count += 1
            split_idx = ti
        else:
            if num_count > 0:
                break
            split_idx = ti

    text_tokens = [t[0] for t in token_info[:split_idx]]
    num_tokens = token_info[split_idx:]

    row = {}

    txt_idx = 0
    for col in header_cols:
        if col == "颜色":
            if txt_idx < len(text_tokens):
                row["商品颜色"] = text_tokens[txt_idx]
                txt_idx += 1

    num_col_names = [c for c in header_cols if c not in ("颜色",)]
    for ni, col_name in enumerate(num_col_names):
        if ni < len(num_tokens):
            raw, is_num, is_ph = num_tokens[ni]
            if is_ph:
                continue
            try:
                val = float(raw)
                if col_name == "长(cm)":
                    row["包装长度(cm)"] = val
                elif col_name == "宽(cm)":
                    row["包装宽度(cm)"] = val
                elif col_name == "高(cm)":
                    row["包装高度(cm)"] = val
                elif col_name == "重量(g)":
                    row["重量(g)"] = val
            except ValueError:
                pass

    return row


def parse_pack_info(pack_text):
    """
    解析包装信息，返回 [{商品颜色?, 包装长度(cm)?, 包装宽度(cm)?, 包装高度(cm)?, 重量(g)?}, ...]
    """
    if pd.isna(pack_text) or not str(pack_text).strip():
        return []

    text = str(pack_text).strip()
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    if not lines:
        return []

    has_header = any(kw in lines[0] for kw in HEADER_KWS)
    if has_header:
        header_cols = parse_header(lines[0])
        data_lines = lines[1:]
    else:
        header_cols = []
        data_lines = lines

    results = []
    for line in data_lines:
        if not line.strip():
            continue

        if header_cols:
            row = parse_line_to_dict(line, header_cols)
        else:
            numbers = re.findall(r'[\d.]+', line)
            numbers = [float(n) for n in numbers if n.replace(".", "", 1).isdigit()]
            if len(numbers) == 1:
                row = {"重量(g)": numbers[0]}
            elif len(numbers) >= 2:
                row = {"重量(g)": numbers[-1]}
                text_part = re.sub(r'[\d.]+', '', line).strip()
                if text_part:
                    row["商品颜色"] = text_part
            else:
                row = {}

        if row:
            results.append(row)

    return results


# ============================================================
# 规格信息解析（从 规格信息 字段提取 颜色、价格、规格、库存）
# ============================================================

# 标签行关键词（不是SKU名称，需要跳过）
LABEL_KWS = [
    "颜色", "规格", "规格（", "尺码", "尺寸", "包装规格", "购买数量",
    "产品规格", "光源功率", "内存容量", "内存",
]


def is_label(line):
    """判断一行是否是标签行（如"颜色"、"尺码"等标题）"""
    line = line.strip()
    if not line:
        return False
    # 精确匹配
    for kw in LABEL_KWS:
        if line == kw:
            return True
    # 前缀匹配：如 "规格(长*宽*高)"、"规格（"、"尺寸:" 等
    prefix_labels = ["规格", "尺寸", "尺码", "颜色", "包装规格", "产品规格", "购买数量", "光源功率", "内存容量", "内存", "产品件重尺"]
    for kw in prefix_labels:
        if line.startswith(kw) and len(line) > len(kw):
            return True
    return False


def parse_spec_info_for_expand(spec_text):
    """
    解析 规格信息，返回 [{颜色, 价格, 规格, 库存}, ...]
    支持两种格式：

    格式1（多SKU用tab分隔）：
        颜色
        10#（...）
        ¥4.2
        库存9992支
        ↹
        1#（...）
        ¥4.2
        库存9989支

    格式2（单SKU）：
        购买数量
        ¥8.6
        库存9762瓶

    格式3（橡胶件特殊格式）：
        规格:橡胶异形件
        品名:橡胶异形件
        材质:乙丙橡胶
        ¥10库存 9991
    """
    if pd.isna(spec_text) or not str(spec_text).strip():
        return []

    text = str(spec_text).strip()

    # ---- 特殊格式：¥10库存 9991 内嵌模式 ----
    # 仅当价格+库存写在同一行（单行无换行结构）时才走此分支
    if "\t" not in text and "\n" not in text and "¥" in text and "库存" in text:
        m = re.search(r'¥\s*([\d.]+)\s*库存\s*([\d,]+)', text)
        if m:
            # 提取规格名
            spec_name = ""
            spec_m = re.search(r'规格[::：]\s*(.+)', text)
            if spec_m:
                spec_name = spec_m.group(1).strip()
            return [{
                "颜色": "",
                "价格": float(m.group(1)),
                "规格": spec_name,
                "库存": int(m.group(2).replace(",", "")),
            }]

    # ---- 按 tab 分割 SKU 块 ----
    blocks = text.split("\t")
    results = []

    for block in blocks:
        block = block.strip()
        if not block:
            continue

        lines = [l.strip() for l in block.splitlines() if l.strip()]
        if not lines:
            continue

        sku = {"颜色": "", "价格": "", "规格": "", "库存": ""}

        # 过滤标签行
        content_lines = [l for l in lines if not is_label(l)]

        # 提取价格（以 ¥ 开头的行）
        price_vals = []
        for line in content_lines:
            m = re.match(r'^¥\s*([\d.]+)', line)
            if m:
                price_vals.append(float(m.group(1)))

        if price_vals:
            sku["价格"] = price_vals[0]
        else:
            continue  # 没有价格，跳过此块

        # 提取库存
        for line in content_lines:
            m = re.search(r'库存\s*([\d,]+)', line)
            if m:
                sku["库存"] = int(m.group(1).replace(",", ""))
                break

        # 提取颜色/规格：排除价格行和库存行后剩下的文本行
        text_lines = []
        for line in content_lines:
            if re.match(r'^¥', line):
                continue
            if "库存" in line:
                continue
            if line.strip():
                text_lines.append(line.strip())

        if len(text_lines) >= 2:
            # 有颜色标签和规格标签
            # 第一个是颜色，剩余合并为规格
            sku["颜色"] = text_lines[0]
            sku["规格"] = " ".join(text_lines[1:])
        elif len(text_lines) == 1:
            line1 = text_lines[0]
            # 判断是颜色还是规格
            if re.match(r'规格[::：（(]', line1):
                sku["规格"] = re.sub(r'规格[::：（(].*', '', line1).strip()
                if not sku["规格"]:
                    sku["规格"] = line1
            elif re.match(r'^品名[::：]', line1):
                sku["规格"] = re.sub(r'品名[::：]\s*', '', line1).strip()
            # 尺寸格式：数字*数字*数字(cm)，如 52*38*9cm
            elif re.search(r'[\d.]+[*×][\d.]+[*×]', line1):
                sku["规格"] = line1
            # #号开头的型号：如 "12#漏勺"、"10#白色" → 直接当规格
            elif re.match(r'^\d+#', line1):
                sku["规格"] = line1
            # 括号内含颜色：如 "100g小粒2盒（红色）"、"希鲮鱼籽（红800g）"
            elif re.search(r'[（(].*?(?:红|绿|黄|蓝|白|黑|粉|紫|橙|灰|棕|金|银|彩|透明|原色).*?[）)]', line1):
                m = re.search(r'[（(](.*?)[）)]', line1)
                if m:
                    color_part = m.group(1).strip()
                    spec_part = re.sub(r'[（(].*?[）)]', '', line1).strip()
                    # 清理颜色中的数字/单位：如 "红800g" → "红色"
                    color_clean = re.sub(r'\d+\s*(g|ml|kg|cm|mm|L)', '', color_part, flags=re.IGNORECASE).strip()
                    sku["规格"] = spec_part
                    sku["颜色"] = color_clean if color_clean else color_part
            # 纯数字+单位开头格式，如 "300ml"、"100g"、"280g原色鱼籽"
            elif re.match(r'^[\d.]+\s*(g|ml|kg|cm|mm|L)', line1, re.IGNORECASE):
                sku["规格"] = line1
            # 颜色+品类+规格混写：如 "原色鱼籽280g" → 提取颜色"原色"
            elif re.match(r'^(原色|白色|黑色|红色|绿色|黄色|蓝色|粉色|紫色|橙色|灰色|棕色|金色|银色|彩色|透明)', line1):
                m2 = re.match(r'^(原色|白色|黑色|红色|绿色|黄色|蓝色|粉色|紫色|橙色|灰色|棕色|金色|银色|彩色|透明|酒红色)', line1)
                sku["颜色"] = m2.group(1)
                rest = line1[len(m2.group(1)):].strip()
                if rest:
                    sku["规格"] = rest
            # 以品类名结尾的（厨具类：铲、勺、锅、刀、碗、盘、杯等）→ 当规格
            elif re.search(r'(?:铲|勺|锅|刀|碗|盘|杯|筷|碟|盆|壶|桶|叉|夹|铲子|勺子)$', line1):
                sku["规格"] = line1
            else:
                # 默认当颜色
                sku["颜色"] = line1

        results.append(sku)

    return results


def ensure_llm_cols(df):
    """确保 LLM 结果列存在于 DataFrame 中"""
    for col in ["SKU中文", "SKU俄语"]:
        if col not in df.columns:
            df[col] = ""
            df[col] = df[col].astype(object)


def llm_fallback_specs(df, spec_col="规格信息"):
    """对正则未解析出价格/库存/规格的行，调用 LLM 补充 (choose==1)"""
    for col in ["价格", "库存", "规格"]:
        if col not in df.columns:
            df[col] = ""
        df[col] = df[col].astype(object)

    for i in range(len(df)):
        price = df.at[i, "价格"] if "价格" in df.columns else ""
        stock = df.at[i, "库存"] if "库存" in df.columns else ""
        spec = df.at[i, "规格"] if "规格" in df.columns else ""
        # 三者都为空才调用 LLM
        if not price and not stock and not spec:
            spec_text = str(df.iloc[i].get(spec_col, "") or "")
            if not spec_text.strip():
                continue
            print(f"    [choose==1] Row {i}: calling LLM for specs...")
            result = llm_extract_specs(spec_text)
            if result:
                if "价格" in result:
                    df.at[i, "价格"] = result["价格"]
                if "库存" in result:
                    df.at[i, "库存"] = result["库存"]
                if "规格" in result:
                    df.at[i, "规格"] = result["规格"]


def llm_fill_pack_dims(df, spec_col="规格信息"):
    """对包装长宽高为空的行，调用 LLM 从规格信息中提取尺寸 (choose==3)"""
    for i in range(len(df)):
        length = df.at[i, "包装长度(cm)"] if "包装长度(cm)" in df.columns else ""
        width = df.at[i, "包装宽度(cm)"] if "包装宽度(cm)" in df.columns else ""
        height = df.at[i, "包装高度(cm)"] if "包装高度(cm)" in df.columns else ""
        # 长宽高都为空才调用 LLM
        if not length and not width and not height:
            spec_text = str(df.iloc[i].get(spec_col, "") or "")
            if not spec_text.strip():
                continue
            print(f"    [choose==3] Row {i}: calling LLM for pack dimensions...")
            result = specification_is_None(spec_text)
            if result:
                if "包装长度(cm)" in result:
                    df.at[i, "包装长度(cm)"] = result["包装长度(cm)"]
                if "包装宽度(cm)" in result:
                    df.at[i, "包装宽度(cm)"] = result["包装宽度(cm)"]
                if "包装高度(cm)" in result:
                    df.at[i, "包装高度(cm)"] = result["包装高度(cm)"]


def llm_extract_all_sku(df, title_col="商品标题", spec_col="规格", pack_col="包装信息", color_col="颜色"):
    """对每条记录调用 LLM 提取 SKU中文 和 SKU俄语 (choose==2)"""
    ensure_llm_cols(df)
    for i in range(len(df)):
        title = str(df.iloc[i].get(title_col, "") or "")
        spec_text = str(df.iloc[i].get(spec_col, "") or "")
        pack_text = str(df.iloc[i].get(pack_col, "") or "")
        color_text = str(df.iloc[i].get(color_col, "") or "")
        if not title.strip() and not spec_text.strip() and not color_text.strip():
            continue
        print(f"    [choose==2] Row {i}: calling LLM for SKU...")
        result = llm_extract_sku(title, spec_text, pack_text, color_text)
        if result:
            # 兼容 LLM 返回的不同 key 写法
            cn = result.get("SKU中文") or result.get("sku中文") or result.get("SKU_中文") or ""
            ru = result.get("SKU俄语") or result.get("sku俄语") or result.get("SKU_俄语") or ""
            df.at[i, "SKU中文"] = cn
            df.at[i, "SKU俄语"] = ru


def process_excel():
    xls = pd.ExcelFile(INPUT_PATH, engine="openpyxl")
    output_frames = {}

    for sheet_name in xls.sheet_names:
        df = pd.read_excel(INPUT_PATH, sheet_name=sheet_name, engine="openpyxl")
        print(f"Processing: {sheet_name} ({len(df)} rows)")

        if sheet_name == "汇总":
            output_frames[sheet_name] = df
            continue
        if len(df) == 0:
            output_frames[sheet_name] = df
            continue

        # ---- 解析包装信息 ----
        pack_text = df.iloc[0].get("包装信息", "")
        pack_rows = parse_pack_info(pack_text)
        print(f"  Pack: {len(pack_rows)} entries")

        n_sku = len(df)

        # 构造每行的包装维度数据
        pack_col_data = []

        if len(pack_rows) == 0:
            pack_col_data = [{}] * n_sku
        elif len(pack_rows) == 1:
            pack_col_data = [pack_rows[0]] * n_sku
        elif n_sku == 1:
            # 包装有多行但只有1个SKU行 -> 用第一行
            pack_col_data = [pack_rows[0]]
        elif len(pack_rows) == n_sku:
            pack_col_data = pack_rows[:]
        else:
            pack_by_name = {}
            for pr in pack_rows:
                name = pr.get("商品颜色", "")
                if name:
                    pack_by_name[name] = pr

            for i in range(n_sku):
                sku_color = str(df.iloc[i].get("颜色", "") or "").strip()
                sku_spec = str(df.iloc[i].get("规格", "") or "").strip()
                matched = pack_by_name.get(sku_color)
                if not matched:
                    for pname, pdata in pack_by_name.items():
                        if sku_color and (sku_color in pname or pname in sku_color):
                            matched = pdata
                            break
                if not matched and sku_spec:
                    for pname, pdata in pack_by_name.items():
                        if sku_spec in pname or pname in sku_spec:
                            matched = pdata
                            break
                pack_col_data.append(matched if matched else {})

        # ---- 处理单行 Sheet：从 规格信息 展开为多行 ----
        if n_sku == 1:
            spec_text = df.iloc[0].get("规格信息", "")
            sku_list = parse_spec_info_for_expand(spec_text)
            print(f"  Spec: {len(sku_list)} SKUs from spec_info")

            if len(sku_list) == 1:
                # 只有1个SKU -> 直接写入颜色/价格/规格/库存到唯一行
                sku = sku_list[0]
                # 确保新列存在并转为 object 类型
                for col in NEW_COLS_ORDER:
                    if col not in df.columns:
                        df[col] = ""
                    df[col] = df[col].astype(object)

                df.at[0, "颜色"] = sku.get("颜色", "")
                df.at[0, "价格"] = sku.get("价格", "")
                df.at[0, "规格"] = sku.get("规格", "")
                df.at[0, "库存"] = sku.get("库存", "")

                # 包装信息：单行包装 -> 写入尺寸
                if len(pack_rows) == 1:
                    pk = pack_rows[0]
                    for col in PACK_DIM_COLS:
                        val = pk.get(col, "")
                        if isinstance(val, float) and val == int(val):
                            val = int(val)
                        df.at[0, col] = val

                # LLM 处理（单SKU单行）
                print(f"  LLM: extracting SKU CN/RU...")
                llm_extract_all_sku(df)
                print(f"  LLM: fallback spec extraction...")
                llm_fallback_specs(df)
                print(f"  LLM: extracting pack dimensions...")
                llm_fill_pack_dims(df)

            elif len(sku_list) > 1:
                # 展开为多行
                base_row = df.iloc[0].to_dict()

                # 包装信息也按顺序分配
                pack_expanded = []
                if len(pack_rows) == 0:
                    pack_expanded = [{}] * len(sku_list)
                elif len(pack_rows) == 1:
                    pack_expanded = [pack_rows[0]] * len(sku_list)
                elif len(pack_rows) == len(sku_list):
                    pack_expanded = pack_rows[:]
                elif len(pack_rows) > 0:
                    # 包装行数少于SKU数 -> 按颜色匹配
                    pack_by_name = {}
                    for pr in pack_rows:
                        n = pr.get("商品颜色", "")
                        if n:
                            pack_by_name[n] = pr
                    for s in sku_list:
                        matched = pack_by_name.get(s.get("颜色", ""))
                        if not matched:
                            for pn, pdata in pack_by_name.items():
                                if s["颜色"] and (s["颜色"] in pn or pn in s["颜色"]):
                                    matched = pdata
                                    break
                        pack_expanded.append(matched if matched else {})
                else:
                    pack_expanded = [{}] * len(sku_list)

                expanded_rows = []
                for i, sku in enumerate(sku_list):
                    row = dict(base_row)
                    # 写入 SKU 信息
                    row["颜色"] = sku.get("颜色", "")
                    row["价格"] = sku.get("价格", "")
                    row["规格"] = sku.get("规格", "")
                    row["库存"] = sku.get("库存", "")

                    # 写入包装维度
                    pk = pack_expanded[i] if i < len(pack_expanded) else {}
                    for col in PACK_DIM_COLS:
                        if col not in df.columns:
                            df[col] = ""
                        val = pk.get(col, "")
                        if isinstance(val, float) and val == int(val):
                            val = int(val)
                        row[col] = val

                    expanded_rows.append(row)

                df = pd.DataFrame(expanded_rows)

                # 确保新列存在
                for col in NEW_COLS_ORDER:
                    if col not in df.columns:
                        df[col] = ""
                        df[col] = df[col].astype(object)

                # LLM 处理
                print(f"  LLM: extracting SKU CN/RU for {len(df)} expanded rows...")
                llm_extract_all_sku(df)
                print(f"  LLM: fallback spec extraction...")
                llm_fallback_specs(df)
                print(f"  LLM: extracting pack dimensions from spec info...")
                llm_fill_pack_dims(df)

                output_frames[sheet_name] = df
                continue  # 跳过后续处理

        # ---- 多行 Sheet：已有 SKU 行，只填充包装维度 ----
        for col in PACK_DIM_COLS:
            if col not in df.columns:
                df[col] = ""
                df[col] = df[col].astype(object)

            for i in range(n_sku):
                val = pack_col_data[i].get(col, "")
                if isinstance(val, float) and val == int(val):
                    val = int(val)
                df.at[i, col] = val

        # 确保所有新列存在
        for col in NEW_COLS_ORDER:
            if col not in df.columns:
                df[col] = ""
                df[col] = df[col].astype(object)

        # ---- LLM 处理：对每条记录提取 SKU中文/SKU俄语 (choose==2) ----
        print(f"  LLM: extracting SKU CN/RU for {len(df)} rows...")
        llm_extract_all_sku(df)

        # ---- LLM 处理：对正则未解析的行补充价格/库存/规格 (choose==1) ----
        print(f"  LLM: fallback spec extraction for rows with missing data...")
        llm_fallback_specs(df)

        # ---- LLM 处理：对包装长宽高为空的行，从规格信息提取尺寸 ----
        print(f"  LLM: extracting pack dimensions from spec info for missing rows...")
        llm_fill_pack_dims(df)

        output_frames[sheet_name] = df

    # 写输出
    with pd.ExcelWriter(OUTPUT_PATH, engine="openpyxl") as writer:
        for sheet_name, df in output_frames.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)
            print(f"  Written: {sheet_name} ({len(df)} rows, {len(df.columns)} cols)")

    print(f"Output: {OUTPUT_PATH}")


# ============================================================
# 大模型处理
# ============================================================

_llm_cache = {}

def _get_llm():
    """懒加载 LLM 实例，避免重复创建"""
    if "instance" not in _llm_cache:
        _llm_cache["instance"] = ChatOpenAI(
            model="qwen-plus",
            api_key=os.getenv("DASHSCOPE_API_KEY", "YOUR_DASHSCOPE_API_KEY_HERE"),
            base_url="https://dashscope.aliyuncs.com/compatible-mode/v1",
        )
    return _llm_cache["instance"]


def _parse_json(text: str) -> dict:
    """解析 LLM 返回的 JSON 字符串，支持多种格式"""
    text = text.strip()

    # 1) 尝试直接解析纯 JSON
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        pass

    # 2) 处理 ```json 代码块
    if "```" in text:
        parts = text.split("```")
        for part in parts:
            p = part.strip()
            if p.startswith("json"):
                p = p[4:].strip()
            try:
                return json.loads(p)
            except json.JSONDecodeError:
                continue

    # 3) 从文本中提取第一个 { ... } 对象
    #    找最外层匹配的 JSON 对象
    start = text.find("{")
    if start != -1:
        # 从后往前找匹配的 }
        for end in range(len(text) - 1, start, -1):
            if text[end] == "}":
                candidate = text[start:end + 1]
                try:
                    return json.loads(candidate)
                except json.JSONDecodeError:
                    continue

    print(f"    LLM JSON 解析失败: {text[:300]}")
    return {}


def llm_extract_specs(spec_text):
    """
    choose==1: 从规格信息中提取价格、库存、规格
    输入: 规格信息列数据
    返回: {"价格": ..., "库存": ..., "规格": ...} 或 {}
    """
    llm = _get_llm()
    prompt = ChatPromptTemplate.from_messages([
        ("system", """你是一个电商领域的AI助手。

将规格信息中的数据整理出价格、库存、规格三个字段，严格按照如下 JSON 格式输出，不要输出其他内容：
{{"价格": "数字", "库存": "数字", "规格": "字符串"}}

规则：
- 价格：提取 ¥ 后的数字，纯数字不带单位
- 库存：提取"库存"后的数字，纯数字不带单位
- 规格：完整描述该SKU的所有参数信息，包括颜色、型号、尺寸、材质、数量等，用空格或"/"分隔。不能留空。

示例：
输入: 颜色 遛娃行李箱C-box B3-云雾咖 ¥400 库存160个
输出: {{"价格": "400", "库存": "160", "规格": "遛娃行李箱C-box B3-云雾咖"}}
"""),
        ("user", "{user_input}")
    ])
    chain = prompt | llm | StrOutputParser()
    try:
        response = chain.invoke({"user_input": spec_text})
        return _parse_json(response)
    except Exception as e:
        print(f"    LLM 调用失败: {e}")
        return {}


def llm_extract_sku(title, spec_text, pack_text,color_text):
    """
    choose==2: 从商品标题+规格+包装信息+颜色提取 SKU中文 和 SKU俄语
    输入: 商品标题、规格、包装信息、颜色
    返回: {"SKU中文": ..., "SKU俄语": ...} 或 {}
    """
    llm = _get_llm()
    prompt = ChatPromptTemplate.from_messages([
        ("system", """你是一个电商领域的AI助手，熟悉1688平台的SKU命名规范。

请将商品标题、规格、包装信息、颜色整理为标准1688的SKU信息，严格按照如下 JSON 格式输出，不要输出其他内容：
{{"SKU中文": "字符串", "SKU俄语": "字符串"}}

规则：
- SKU中文：需要包含商品特征、颜色、型号/规格、尺寸、材质、数量等关键属性（如有），用空格或"/"分隔，内容概括全面但不遗漏信息。例如："不锈钢  白色 30cm 1个装 "、"冬装加厚款黑色 XL码 "
- SKU俄语：将SKU中文翻译成俄语，保持相同的格式和内容，使用西里尔字母
- 如果输入信息中没有明确的规格/颜色，用商品标题中的核心属性作为补充

示例1：
输入: 标题=麦饭石不粘锅平底锅 规格=30cm 麦饭石色 包装=30x30x5cm
输出: {{"SKU中文": "麦饭石不粘锅平底锅 30cm 麦饭石色", "SKU俄语": "Рисовый камень не приклеивается к кастрюле, сковорода 30 см, рис каменный."}}

示例2：
输入: 标题=遛娃行李箱 规格=白色 B3款 包装=白色 B3-云雾咖
输出: {{"SKU中文": "遛娃行李箱 B3款 云雾咖/白色", "SKU俄语": "Чемоданы B3, белый"}}
"""),
        ("user", "商品标题: {title}\n规格: {spec}\n包装信息: {pack}\n颜色：{color}")
    ])
    chain = prompt | llm | StrOutputParser()
    try:
        response = chain.invoke({"title": title, "spec": spec_text, "pack": pack_text,"color":color_text})
        return _parse_json(response)
    except Exception as e:
        print(f"    LLM 调用失败: {e}")
        return {}

def specification_is_None(spec_text):
    """
    从规格信息中提取包装长宽高等数据
    输入: 规格信息
    返回: {"包装长度(cm)": ..., "包装宽度(cm)": ..., "包装高度(cm)": ...} 或 {}
    """
    llm = _get_llm()
    prompt = ChatPromptTemplate.from_messages([
        ("system", """你是一个电商领域的AI助手，检查规格信息中是否存在描述长、宽、高等数据，如有请整理出来；没有就跳过。

请从规格信息中提取包装尺寸，严格按照如下 JSON 格式输出，不要输出其他内容：
{{"包装长度(cm)": 数值, "包装宽度(cm)": 数值, "包装高度(cm)": 数值}}

规则：
- 只提取数值，不带单位（cm、mm等）
- 如果规格中有"长*宽*高"或类似格式（如52*38*9cm），分别对应包装长度、宽度、高度；
    如果规格中有描述"长*宽"或类似格式（如1.5m/米/公分*0.8m/米/公分),分别对应包装长度、宽度；
- 如果某个维度缺失，该字段留 null
- 如果没有长宽高相关信息，输出空对象 {{}}
- 将提取的规格单位统一用cm进行度量,比如长*宽*高为1.5米*0.8分米*20厘米对应为150*80*20cm

示例1：
输入: 规格信息=规格(长*宽*高)
                52*38*9cm
                ¥139
                库存984件
输出: {{"包装长度(cm)": 52, "包装宽度(cm)": 38, "包装高度(cm)": 9}}

示例2：
输入: 规格信息=购买数量
                ¥8.6
                库存9762瓶
输出: {{}}
         
示例3：
输入: 规格=1.5米*0.8公分粗
                ¥139
                库存984件
输出: {{"包装长度(cm)":150 , "包装宽度(cm)": 0.8, "包装高度(cm)":}}

"""),
        ("user", "规格信息: {spec}")
    ])
    chain = prompt | llm | StrOutputParser()
    try:
        response = chain.invoke({"spec": spec_text,})
        return _parse_json(response)
    except Exception as e:
        print(f"    LLM 调用失败: {e}")
        return {}
    

if __name__ == "__main__":
    import time
    t1=time.time()
    process_excel()
    print(f'总耗时：{time.time()-t1}s')
