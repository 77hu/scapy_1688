"""
将 1688商品信息_解析后2.xlsx 中各商品sheet的数据，
按指定29列输出，保留原始运费文本。

功能说明：
    1. 读取源文件中每个商品sheet的SKU数据（跳过"汇总"表）
    2. 提取基础字段（编号/链接/标题/价格/尺寸/重量/颜色等）
    3. 按依赖顺序计算17个定价相关公式列（进价→预估售价→国际运费→成本→利润→...）
    4. 输出为新的xlsx文件，每个商品保持独立的sheet
"""
import openpyxl
import re

# ========== 路径配置 ==========
# 源文件：1688采集数据（每个sheet是一个商品的SKU列表）
SRC_PATH = r"./1688商品信息_采集结果/1688商品信息_解析后2.xlsx"
# 输出文件：计算后的定价表
OUT_PATH = r"./1688商品信息_采集结果/1688商品信息_计算后_v3.xlsx"

# ========== 输出表头（29列） ==========
HEADERS = [
    "商品编号", "1688商品链接", "商品备用链接", "商品名称", "SKU名称（分组名称）",
    "商品价格", "商品运费（国内运费）", "长", "宽", "高",
    "重量", "颜色卡名称", "国际运费", "贴单费", "进价",
    "预估售价", "成本", "利润", "平台佣金", "实际成本",
    "最低售价", "平台活动折扣价", "本店活动折扣价", "满减折扣价",
    "实际利润", "利润率", "商品平台售价", "商品标价", "SKU编号",
]


def parse_shipping_raw(val) -> float:
    """
    解析运费文本为数值。
    - '包邮' → 0.0
    - '运费 ¥6 起' → 6.0
    - 其他无法识别 → 0.0
    """
    if val is None:
        return 0.0
    s = str(val).strip()
    if s == "包邮":
        return 0.0
    m = re.search(r'[￥¥]\s*([\d.]+)', s)
    return float(m.group(1)) if m else 0.0


def profit_rate(q: float) -> float:
    """
    阶梯利润率（对应Excel的LOOKUP函数）。
    售价越高，利润率越低：
        0~30元   → 50%
        30~100元 → 40%
        100~200元→ 30%
        200~500元→ 25%
        500~1000元→ 20%
        1000元以上→ 15%
    """
    tiers = [(1000, 0.15), (500, 0.2), (200, 0.25), (100, 0.3), (30, 0.4), (0, 0.5)]
    for threshold, rate in tiers:
        if q >= threshold:
            return rate
    return 0.5


def calc_domestic_shipping(k: float, p: float) -> float:
    """
    国际运费分段计算（对应模板M列IF嵌套公式）。
    按 预估售价(P) 和 重量(K) 两个维度划分 3×3=9 个区间：

    | 预估售价\重量 | ≤500g       | 500~30000g    | ≥30000g |
    |-------------|------------|--------------|---------|
    | <1500       | 3+K*0.035  | 23+K*0.025   | 海外    |
    | 1500~7000   | 19.5+K*0.035| 39.5+K*0.025 | 海外    |
    | ≥7000       | 25.5+K*0.035| 65.5+0.028*K | 海外    |
    """
    if p >= 250000 or k >= 30000:
        return 0  # 超出范围，标记为海外
    if p < 1500:
        return 3 + k * 0.035 if k <= 500 else 23 + k * 0.025
    elif p < 7000:
        return 19.5 + k * 0.035 if k <= 2000 else 39.5 + k * 0.025
    else:
        return 25.5 + k * 0.035 if k <= 5000 else 65.5 + 0.028 * k


def calc_row(src: dict) -> list:
    """
    将源文件中的一行数据，转换为29列结果。

    参数:
        src: 源行数据字典，键为源列名（如"价格"、"运费"、"重量(g)"等）

    返回:
        包含29个值的列表，对应HEADERS中的列名

    计算依赖链（必须严格按顺序）：
        进价 → 预估售价 → 国际运费 → 成本 → 利润 → 平台佣金
        → 实际成本 → 最低售价 → 各折扣价 → 实际利润 → 利润率
        → 商品平台售价 → 商品标价
    """
    # ========== 1. 提取基础字段 ==========
    sku_id = src.get("id", "")
    url = src.get("url", "")
    title = src.get("商品标题", "")
    sku_cn = src.get("SKU中文", "")

    shipping_text = src.get("运费") or ""          # 保留原文（"包邮" / "运费 ¥6 起"）
    price = float(src.get("价格") or 0)            # 商品价格
    shipping_val = parse_shipping_raw(shipping_text)  # 运费解析为数值（包邮=0）
    length_cm = float(src.get("包装长度(cm)") or 0)
    width_cm = float(src.get("包装宽度(cm)") or 0)
    height_cm = float(src.get("包装高度(cm)") or 0)
    weight_g = float(src.get("重量(g)") or 0)
    color = src.get("颜色", "")
    pack_fee = 0.0  # 贴单费，留空

    # ========== 2. 按依赖顺序计算公式列 ==========

    # 进价 = 商品价格 + 商品运费 + 贴单费
    purchase_price = round(price + shipping_val + pack_fee, 2)

    # 预估售价 = 进价 / 0.25
    est_price = round(purchase_price / 0.25, 2)

    # 国际运费 = 分段函数（基于重量K + 预估售价P）
    intl_ship = round(calc_domestic_shipping(weight_g, est_price), 2)

    # 成本 = 国际运费 + 进价（对应模板 Q列 = M2+O2）
    cost = round(intl_ship + purchase_price, 2)

    # 利润 = 成本 × 阶梯利润率
    profit = round(cost * profit_rate(cost), 2)

    # 平台佣金 = ((成本 + 利润 + 国际运费) / 0.71) - (成本 + 利润 + 国际运费)
    #          隐含平台抽成约29%
    platform_fee = round(((cost + profit + intl_ship) / 0.71) - (cost + profit + intl_ship), 2)

    # 实际成本 = 平台佣金 + 国际运费 + 成本
    actual_cost = round(platform_fee + intl_ship + cost, 2)

    # 最低售价 = 实际成本 + 利润
    min_price = round(actual_cost + profit, 2)

    # 平台活动折扣价 = 最低售价 × 1.3
    platform_discount = round(min_price * 1.3, 2)

    # 本店活动折扣价 = 最低售价 × 1.3
    shop_discount = round(min_price * 1.3, 2)

    # 满减折扣价 = 本店活动折扣价 × 1.15
    full_reduce = round(shop_discount * 1.15, 2)

    # 实际利润 = 最低售价 - 成本 - 平台佣金
    actual_profit = round(min_price - cost - platform_fee, 2)

    # 利润率 = 实际利润 / 最低售价
    profit_margin = round(actual_profit / min_price, 2) if min_price else 0

    # 商品平台售价 = 本店活动折扣价 × 1.15
    platform_sell = round(shop_discount * 1.15, 2)

    # 商品标价 = 满减折扣价 × 1.1
    product_price = round(full_reduce * 1.1, 2)

    # ========== 3. 组装29列结果 ==========
    return [
        sku_id, url, url, title, sku_cn,                              # A~E
        round(price, 2), shipping_text, round(length_cm, 2), round(width_cm, 2), round(height_cm, 2),  # F~J
        round(weight_g, 2), color, intl_ship, round(pack_fee, 2), purchase_price,  # K~O
        est_price, cost, profit, platform_fee, actual_cost,            # P~T
        min_price, platform_discount, shop_discount, full_reduce,      # U~X
        actual_profit, profit_margin, platform_sell, product_price, sku_id,  # Y~AC
    ]


def price_main():
    """
    主流程：读取源文件 → 逐行计算 → 写入新文件。
    保持每个商品独立的sheet结构，不合并。
    """
    # 读取源文件
    src_wb = openpyxl.load_workbook(SRC_PATH)
    out_wb = openpyxl.Workbook()
    if "Sheet" in out_wb.sheetnames:
        del out_wb["Sheet"]

    # 遍历源文件的所有sheet，跳过"汇总"表
    for sheet_name in src_wb.sheetnames:
        if sheet_name == "汇总":
            continue
        src_ws = src_wb[sheet_name]
        # 创建同名sheet
        out_ws = out_wb.create_sheet(title=sheet_name)
        # 写入表头
        out_ws.append(HEADERS)

        # 读取源表头，建立列名→值映射
        header_row = [cell.value for cell in next(src_ws.iter_rows(min_row=1, max_row=1))]

        # 逐行处理数据（跳过表头行）
        for row in src_ws.iter_rows(min_row=2, max_row=src_ws.max_row, values_only=True):
            src_dict = dict(zip(header_row, row))
            result = calc_row(src_dict)
            out_ws.append(result)

        # 自动调整列宽（最大50，避免URL过长撑开）
        for col_cells in out_ws.columns:
            max_len = 0
            for cell in col_cells:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
            out_ws.column_dimensions[col_cells[0].column_letter].width = min(max_len + 2, 50)

    # 保存输出
    out_wb.save(OUT_PATH)
    print(f"[OK] 完成，共处理 {len(src_wb.sheetnames) - 1} 个sheet（已跳过汇总）")
    print(f"[FILE] 保存至: {OUT_PATH}")


if __name__ == "__main__":
    price_main()
