"""
宏观经济数据更新脚本
功能：
  1. 读取 Excel 底稿（月度数据追踪表格V1.xlsx）
  2. 为新行补全缺失的公式（百分位 / 因子 / 因子6m / 实体·通胀·信心因子）
  3. 在 Python 中重新计算所有派生字段（openpyxl 无法重算公式）
  4. 导出为 Data.json，供宏观分析 HTML 工具使用
  5. 保存补全公式后的 Excel

用法：
  python update_data.py                    # 默认路径
  python update_data.py --excel <路径>     # 指定 Excel 路径
  python update_data.py --output <路径>    # 指定 Data.json 输出路径
"""
import os
import re
import sys
import json
import argparse
import datetime
from copy import copy

import openpyxl


# ============ 路径配置 ============
DEFAULT_EXCEL = r"c:\Users\tiger\Desktop\股票投资\股票投资\01-原始资料池\08 宏观数据\月度数据追踪表格V1.xlsx"
DEFAULT_OUTPUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Data.json")

# Excel 列号 (1-based) → Data.json 字段名
# 顺序与 Excel 第一行表头一致；保持原始列名（第44列=50城租金回报率）
COLUMN_MAP = {
    1:  "日期",
    2:  "PMI就业",
    3:  "PMIPMI就业百分位",
    4:  "PMIPMI就业因子",
    5:  "PMIPMI就业因子6m",
    6:  "全社会用电量",
    7:  "全社会用电量同比增长",
    8:  "全社会用电量同比增长百分位",
    9:  "全社会用电量同比增长因子",
    10: "全社会用电量同比增长因子6m",
    11: "当月进口额",
    12: "当月进口额同比增长",
    13: "当月进口额同比增长百分位",
    14: "当月进口额同比增长因子",
    15: "当月进口额同比增长因子6m",
    16: "国房景气指数",
    17: "国房景气指数指数当月值百分位",
    18: "国房景气指数指数当月值因子",
    19: "国房景气指数当月值因子6m",
    20: "核心CPI:当月同比",
    21: "核心CPI:当月同比百分位",
    22: "核心CPI:当月同比因子",
    23: "核心CPI:当月同比因子6m",
    24: "实体因子",
    25: "「城市综合物价指数UCPI」",
    26: "「城市综合物价指数UCPI」百分位",
    27: "「城市综合物价指数UCPI」因子",
    28: "通胀因子",
    29: "货币流向（m1-m2）",
    30: "货币流向（m1-m2）百分位",
    31: "货币流向（m1-m2）因子",
    32: "信心因子",
    33: "实体因子原始",
    34: "通胀因子原始",
    35: "信心因子原始",
    36: "PMI供需关系（新订单-产成品库存）",
    37: "PMI供需关系）百分位",
    38: "PMI供需关系）因子",
    39: "上证指数收盘价（月）",
    40: "上证指数百分位",
    41: "上证指数因子",
    42: "沪深300收盘价",
    43: "50城租金回报率(%)",
    44: "一线城市平均(%)",
    45: "5年期定存",
    46: "10年国债",
    47: "房价",
    48: "5年LPR",
    49: "首套利率",
    50: "上海租金回报率(%)",
}

# 指标分组：(原始值列, 百分位列, 因子列, 因子6m列)
INDICATOR_GROUPS = [
    (2,  3,  4,  5),    # PMI就业
    (7,  8,  9,  10),   # 全社会用电量同比增长
    (12, 13, 14, 15),   # 当月进口额同比增长
    (16, 17, 18, 19),   # 国房景气指数
    (20, 21, 22, 23),   # 核心CPI
    (25, 26, 27, None), # UCPI（无6m列，6m由通胀因子直接取AA列6月平均）
    (29, 30, 31, None), # 货币流向（信心因子直接取AE列6月平均）
    (36, 37, 38, None), # PMI供需关系
    (39, 40, 41, None), # 上证指数
]


# ============ 工具函数 ============

def percentrank_inc(values, x):
    """模拟 Excel PERCENTRANK.INC（B:B 全列引用）。
    对并列值取首次出现位置的排名：less / (n - 1)
    values: 数值列表（含 None，自动过滤）
    x: 目标值
    返回 0~1 的百分位；若 x 为 None 或数据不足返回 None
    """
    if x is None:
        return None
    data = [v for v in values if v is not None and not (isinstance(v, float) and v != v)]
    n = len(data)
    if n == 0:
        return None
    if n == 1:
        return 0.5
    less = sum(1 for v in data if v < x)
    return less / (n - 1)


def avg_6m(values, idx):
    """取 idx 往前 6 个月（含）的平均值，不足 6 个则取已有。"""
    window = [v for v in values[max(0, idx - 5): idx + 1] if v is not None]
    if not window:
        return None
    return sum(window) / len(window)


def to_number(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        if isinstance(v, float) and v != v:  # NaN
            return None
        return v
    try:
        return float(str(v).strip().replace(",", ""))
    except (ValueError, TypeError):
        return None


def format_date(v):
    if v is None:
        return None
    if isinstance(v, datetime.datetime):
        return f"{v.year}/{v.month}/{v.day}"
    if isinstance(v, datetime.date):
        return f"{v.year}/{v.month}/{v.day}"
    s = str(v).strip()
    m = re.match(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", s)
    if m:
        return f"{int(m.group(1))}/{int(m.group(2))}/{int(m.group(3))}"
    return s


def shift_formula(formula, row_delta):
    """将公式中的行号整体偏移 row_delta。
    例如 '=AVERAGE(E204:E209)' 偏移 +1 → '=AVERAGE(E205:E210)'
    整列引用如 B:B 不含数字，不受影响。
    """
    def repl(m):
        col = m.group(1)
        row = int(m.group(2))
        return f"{col}{row + row_delta}"
    return re.sub(r"([A-Z]+)(\d+)", repl, formula)


# ============ 主流程 ============

def load_excel(excel_path):
    wb = openpyxl.load_workbook(excel_path)
    ws = wb["月度数据追踪表格"]
    return wb, ws


def fill_missing_formulas(ws):
    """为缺失公式的行，从上方最近的有公式行复制公式并调整行号。"""
    max_row = ws.max_row
    formula_cols = set()
    # 收集所有曾出现过公式的列
    for r in range(2, max_row + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str) and v.startswith("="):
                formula_cols.add(c)

    filled = 0
    for r in range(2, max_row + 1):
        for c in formula_cols:
            cell = ws.cell(r, c)
            if cell.value is not None:
                continue
            # 向上找最近的公式
            src = None
            for sr in range(r - 1, 1, -1):
                sv = ws.cell(sr, c).value
                if isinstance(sv, str) and sv.startswith("="):
                    src = sv
                    src_row = sr
                    break
            if src:
                delta = r - src_row
                cell.value = shift_formula(src, delta)
                filled += 1
    return filled


def read_raw_values(ws):
    """读取所有行的原始值（非公式），返回 list[dict{col: value}]，按行号顺序。"""
    rows = []
    for r in range(2, ws.max_row + 1):
        row = {}
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            row[c] = v
        rows.append(row)
    return rows


DATA_START_IDX = 0  # Excel 公式为 PERCENTRANK.INC(B:B, ...) 全列引用，使用全部历史数据


def compute_derived(rows):
    """根据原始值计算所有派生字段（百分位、因子、因子6m、实体/通胀/信心因子）。
    rows: list[dict{col: value}]，按时间升序
    返回计算后的 list[dict{col: value}]（在原 dict 上更新派生列）
    关键：Excel 公式 PERCENTRANK.INC(B:B, B{i}) 使用全列（全历史）
    """
    n = len(rows)

    for raw_col, pct_col, factor_col, factor6m_col in INDICATOR_GROUPS:
        raw_values = [to_number(rows[i].get(raw_col)) for i in range(n)]
        for i in range(n):
            x = raw_values[i]
            pct = percentrank_inc(raw_values, x)
            rows[i][pct_col] = pct
            factor = (pct - 0.5) if pct is not None else None
            rows[i][factor_col] = factor
            if factor6m_col is not None:
                factors = [rows[j].get(factor_col) for j in range(n)]
                rows[i][factor6m_col] = avg_6m(factors, i)

    # 实体因子 = 5 个子因子6m 的平均
    sub_6m_cols = [5, 10, 15, 19, 23]  # PMI就业/用电量/进口/国房/核心CPI 的因子6m
    for i in range(n):
        subs = [rows[i].get(c) for c in sub_6m_cols]
        subs = [s for s in subs if s is not None]
        rows[i][24] = sum(subs) / len(subs) if subs else None

    # 通胀因子 = UCPI因子(col27) 的 6 月平均
    ucpi_factors = [rows[i].get(27) for i in range(n)]
    for i in range(n):
        rows[i][28] = avg_6m(ucpi_factors, i)

    # 信心因子 = 货币流向因子(col31) 的 6 月平均
    money_factors = [rows[i].get(31) for i in range(n)]
    for i in range(n):
        rows[i][32] = avg_6m(money_factors, i)

    return rows


def build_data_json(rows):
    """将计算后的行转为 Data.json 格式。"""
    data = []
    for row in rows:
        item = {}
        date_val = format_date(row.get(1))
        if not date_val:
            continue
        item["日期"] = date_val
        for c, field in COLUMN_MAP.items():
            if c == 1:
                continue
            v = row.get(c)
            v = to_number(v)
            if field == "房价" and v is not None and v > 10000:
                v = v / 10.0
            if field == "5年LPR" and v is not None and v > 100:
                v = v / 1000.0
            item[field] = v
        data.append(item)
    return data


def write_values_to_excel(ws, rows):
    """将计算后的值写回 Excel（覆盖公式单元格的 cached value 不可行，
    这里仅把派生列以数值形式写入，便于 data_only 读取；公式行保留公式）。
    实际上 openpyxl 不能写 cached value，所以这里把值直接写入（替换公式）。
    为保留公式，我们只对原本没有公式的单元格写值。
    """
    for i, row in enumerate(rows):
        r = i + 2
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            if cell.value is None:
                cell.value = row.get(c)


def run_update(excel_path=None, output_path=None, save_excel=True):
    excel_path = excel_path or DEFAULT_EXCEL
    output_path = output_path or DEFAULT_OUTPUT

    wb, ws = load_excel(excel_path)
    filled = fill_missing_formulas(ws)
    rows = read_raw_values(ws)
    rows = compute_derived(rows)
    data = build_data_json(rows)

    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    if save_excel:
        write_values_to_excel(ws, rows)
        wb.save(excel_path)

    n = len(data)
    latest = data[-1] if data else {}
    return {
        "excel": os.path.basename(excel_path),
        "output": os.path.basename(output_path),
        "records": n,
        "date_range": (data[0]["日期"], data[-1]["日期"]) if data else None,
        "formulas_filled": filled,
        "latest_date": latest.get("日期"),
        "latest_entity": latest.get("实体因子"),
        "latest_inflation": latest.get("通胀因子"),
        "latest_confidence": latest.get("信心因子"),
    }


def main():
    parser = argparse.ArgumentParser(description="宏观经济数据更新：Excel → Data.json")
    parser.add_argument("--excel", default=DEFAULT_EXCEL, help="Excel 底稿路径")
    parser.add_argument("--output", default=DEFAULT_OUTPUT, help="Data.json 输出路径")
    parser.add_argument("--no-excel-save", action="store_true", help="不保存补全公式后的 Excel")
    args = parser.parse_args()

    print(f"[1/5] 读取 Excel: {args.excel}")
    print("[2/5] 补全缺失公式...")
    print("[3/5] 读取原始值并重新计算派生字段...")
    print("[4/5] 导出 Data.json...")
    if not args.no_excel_save:
        print("[5/5] 保存补全公式后的 Excel...")

    result = run_update(args.excel, args.output, not args.no_excel_save)

    print(f"  共 {result['records']} 条记录，范围 {result['date_range']}")
    print(f"  最新: {result['latest_date']} 实体={result['latest_entity']} 通胀={result['latest_inflation']} 信心={result['latest_confidence']}")
    print(f"[OK] 完成！可刷新浏览器查看。")


if __name__ == "__main__":
    main()
