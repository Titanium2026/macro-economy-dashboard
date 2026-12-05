"""
宏观经济看板本地服务器
- 静态文件服务（同 python -m http.server，根目录 = 本文件所在目录）
- POST /api/monthly-update：自动从宏观报告目录最新"月度数据追踪表格_*.xlsx"
  读取上一个月数据，更新 Data.json 并重算派生字段

启动：python server.py   （端口 8899）
"""
import http.server
import socketserver
import json
import os
import glob
import subprocess
import datetime
import time
import urllib.parse

import openpyxl

from update_data import run_update

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_PATH = os.path.join(BASE_DIR, "Data.json")
PORT = int(os.environ.get("PORT", "8899"))
REMOTE = "origin"
BRANCH = "main"

# ============ 指标组：原始字段 → 百分位字段 → 因子字段 → 因子6m字段 ============
GROUPS = [
    ("PMI就业", "PMIPMI就业百分位", "PMIPMI就业因子", "PMIPMI就业因子6m"),
    ("全社会用电量同比增长", "全社会用电量同比增长百分位", "全社会用电量同比增长因子", "全社会用电量同比增长因子6m"),
    ("当月进口额同比增长", "当月进口额同比增长百分位", "当月进口额同比增长因子", "当月进口额同比增长因子6m"),
    ("国房景气指数", "国房景气指数指数当月值百分位", "国房景气指数指数当月值因子", "国房景气指数当月值因子6m"),
    ("核心CPI:当月同比", "核心CPI:当月同比百分位", "核心CPI:当月同比因子", "核心CPI:当月同比因子6m"),
    ("「城市综合物价指数UCPI」", "「城市综合物价指数UCPI」百分位", "「城市综合物价指数UCPI」因子", None),
    ("货币流向（m1-m2）", "货币流向（m1-m2）百分位", "货币流向（m1-m2）因子", None),
    ("PMI供需关系（新订单-产成品库存）", "PMI供需关系）百分位", "PMI供需关系）因子", None),
    ("上证指数收盘价（月）", "上证指数百分位", "上证指数因子", None),
]
SUB_6M = ["PMIPMI就业因子6m", "全社会用电量同比增长因子6m", "当月进口额同比增长因子6m",
          "国房景气指数当月值因子6m", "核心CPI:当月同比因子6m"]


def find_latest_report():
    """宏观报告目录下最新的 月度数据追踪表格_*.xlsx（排除 ~$ 锁文件）"""
    files = [f for f in glob.glob(os.path.join(REPORT_DIR, EXCEL_PATTERN))
             if not os.path.basename(f).startswith("~$")]
    files.sort(key=os.path.getmtime)
    return files[-1] if files else None


def last_month():
    today = datetime.date.today()
    y, m = today.year, today.month
    if m == 1:
        return y - 1, 12
    return y, m - 1


def _to_num(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return None if (isinstance(v, float) and v != v) else v
    if isinstance(v, (datetime.datetime, datetime.date)):
        return None
    s = str(v).strip().replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def read_excel_row(excel_path, target_date):
    """读取表格"月度数据追踪表格"sheet 中指定日期行，返回 {字段: 数值}"""
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb["月度数据追踪表格"]
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    for r in range(2, ws.max_row + 1):
        dv = ws.cell(r, 1).value
        if isinstance(dv, (datetime.datetime, datetime.date)):
            ds = f"{dv.year}/{dv.month}/{dv.day}"
        else:
            ds = str(dv).strip()
        if ds != target_date:
            continue
        row = {}
        for c in range(1, ws.max_column + 1):
            h = headers[c - 1] if c - 1 < len(headers) else None
            if h is None or str(h).strip() in ("", "日期"):
                continue
            v = _to_num(ws.cell(r, c).value)
            if v is not None:
                row[str(h).strip()] = v
        return row
    return None


def recompute(data):
    """重算全部行的派生字段（百分位/因子/6m/三因子），口径对齐 update_data.py"""
    n = len(data)
    for raw_f, pct_f, factor_f, factor6m_f in GROUPS:
        raw_values = [row.get(raw_f) for row in data]
        for i, row in enumerate(data):
            x = raw_values[i]
            pct = percentrank_inc(raw_values, x)
            row[pct_f] = pct
            row[factor_f] = (pct - 0.5) if pct is not None else None
        if factor6m_f:
            factors = [row.get(factor_f) for row in data]
            for i, row in enumerate(data):
                row[factor6m_f] = avg_6m(factors, i)

    for row in data:
        subs = [row.get(f) for f in SUB_6M if row.get(f) is not None]
        row["实体因子"] = sum(subs) / len(subs) if subs else None

    ucpi_factors = [row.get("「城市综合物价指数UCPI」因子") for row in data]
    for i, row in enumerate(data):
        row["通胀因子"] = avg_6m(ucpi_factors, i)

    money_factors = [row.get("货币流向（m1-m2）因子") for row in data]
    for i, row in enumerate(data):
        row["信心因子"] = avg_6m(money_factors, i)


def push_data_if_changed():
    """若 Data.json 有变更则提交并推送到 GitHub，让线上看板同步。"""
    try:
        r = subprocess.run(["git", "status", "--porcelain", "Data.json"],
                           cwd=BASE_DIR, capture_output=True, text=True)
        if not r.stdout.strip():
            return False
        msg = f"chore(data): online update {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}"
        subprocess.run(["git", "add", "Data.json"], cwd=BASE_DIR, check=True,
                       capture_output=True, text=True)
        subprocess.run(["git", "commit", "-m", msg], cwd=BASE_DIR, check=True,
                       capture_output=True, text=True)
        for attempt in range(1, 4):
            pr = subprocess.run(["git", "push", REMOTE, BRANCH],
                                cwd=BASE_DIR, capture_output=True, text=True)
            if pr.returncode == 0:
                return True
            time.sleep(3)
        return False
    except Exception as e:
        print(f"[server] push warning: {e}")
        return False


def do_monthly_update():
    result = run_update(save_excel=False)
    pushed = push_data_if_changed()
    return {
        "ok": True,
        "msg": "数据已从 Excel 底稿重新读取并计算完成",
        "pushed": pushed,
        **result,
    }


class Handler(http.server.SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=BASE_DIR, **kwargs)

    def end_headers(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type, ngrok-skip-browser-warning")
        self.send_header("Access-Control-Max-Age", "86400")
        super().end_headers()

    def do_OPTIONS(self):
        self.send_response(204)
        self.end_headers()

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path == "/api/monthly-update":
            try:
                result = do_monthly_update()
            except Exception as e:
                result = {"ok": False, "msg": f"更新异常：{e}"}
            body = json.dumps(result, ensure_ascii=False).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        else:
            self.send_response(404)
            self.end_headers()
            self.wfile.write(b'{"ok":false,"msg":"not found"}')

    def log_message(self, fmt, *args):
        print("[server]", fmt % args)


if __name__ == "__main__":
    print(f"宏观经济看板服务器启动: http://127.0.0.1:{PORT}")
    with socketserver.ThreadingTCPServer(("127.0.0.1", PORT), Handler) as httpd:
        httpd.serve_forever()
