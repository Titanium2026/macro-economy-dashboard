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
import secrets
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
AUTH_FILE = os.path.join(BASE_DIR, "tunnel_auth.json")
KEY_HEADER = "X-Tunnel-Key"

# 允许跨域的来源（线上 Pages + 本地回环）；file:// 打开时 Origin 为 null
ALLOWED_ORIGINS = {
    "https://titanium2026.github.io",
    "http://127.0.0.1:8899",
    "http://localhost:8899",
    "null",
}

# 频率限制：窗口内最多调用次数
RATE_WINDOW_SEC = 60
RATE_MAX_CALLS = 5
_call_times = []

# 数据查看接口的频率限制（比更新接口宽松，避免正常浏览被拦）
DATA_RATE_WINDOW_SEC = 60
DATA_RATE_MAX_CALLS = 60
_data_call_times = []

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


def load_auth_key():
    """读取本地口令；不存在则生成一个随机口令并写入配置文件（不入库）。"""
    if os.path.isfile(AUTH_FILE):
        try:
            with open(AUTH_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            key = str(data.get("key", "")).strip()
            if key:
                return key
        except Exception:
            pass
    key = secrets.token_urlsafe(16)
    try:
        with open(AUTH_FILE, "w", encoding="utf-8") as f:
            json.dump({"key": key}, f, ensure_ascii=False, indent=2)
        print(f"[auth] 已生成新口令，写入 {AUTH_FILE}")
    except Exception as e:
        print(f"[auth] 写入口令文件失败：{e}")
    return key


AUTH_KEY = load_auth_key()


def is_tunnel_side(handler):
    """判断请求是否来自公网隧道（非本地回环）。"""
    host = (handler.headers.get("Host") or "").lower()
    if host.startswith("127.0.0.1") or host.startswith("localhost"):
        return False
    return True


def rate_limited():
    """简单频率限制：返回 True 表示超限应拒绝。"""
    now = time.time()
    _call_times[:] = [t for t in _call_times if now - t < RATE_WINDOW_SEC]
    if len(_call_times) >= RATE_MAX_CALLS:
        return True
    _call_times.append(now)
    return False


def data_rate_limited():
    """数据查看接口的频率限制：返回 True 表示超限应拒绝。"""
    now = time.time()
    _data_call_times[:] = [t for t in _data_call_times if now - t < DATA_RATE_WINDOW_SEC]
    if len(_data_call_times) >= DATA_RATE_MAX_CALLS:
        return True
    _data_call_times.append(now)
    return False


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

    def _allowed_origin(self):
        origin = self.headers.get("Origin")
        if origin in ALLOWED_ORIGINS:
            return origin
        return None

    def end_headers(self):
        origin = self._allowed_origin()
        if origin:
            self.send_header("Access-Control-Allow-Origin", origin)
            self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
            self.send_header(
                "Access-Control-Allow-Headers",
                "Content-Type, ngrok-skip-browser-warning, X-Tunnel-Key",
            )
            self.send_header("Access-Control-Max-Age", "86400")
            self.send_header("Vary", "Origin")
        super().end_headers()

    def _send_json(self, status, obj):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_OPTIONS(self):
        print(f"[server] OPTIONS preflight origin={self.headers.get('Origin')} allowed={self._allowed_origin()} host={self.headers.get('Host')}")
        self.send_response(204)
        self.end_headers()

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        # /api/data：带鉴权的数据读取接口（隧道侧放行，但必须口令正确）
        if parsed.path == "/api/data":
            self._handle_get_data()
            return
        # 公网隧道侧只允许 /api/*，禁止下载源码/数据/列目录
        if is_tunnel_side(self):
            self._send_json(403, {"ok": False, "msg": "forbidden"})
            return
        super().do_GET()

    def _handle_get_data(self):
        # 鉴权：校验口令头
        provided = (self.headers.get(KEY_HEADER) or "").strip()
        if not AUTH_KEY or provided != AUTH_KEY:
            print(f"[server] /api/data 鉴权失败，来源={self._allowed_origin()} host={self.headers.get('Host')}")
            self._send_json(401, {"ok": False, "msg": "未授权：口令错误"})
            return
        # 频率限制（查看数据更宽松）
        if data_rate_limited():
            self._send_json(429, {"ok": False, "msg": "调用过于频繁，请稍后再试"})
            return
        try:
            with open(DATA_PATH, "r", encoding="utf-8") as f:
                body = f.read()
            raw = body.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)
            print(f"[server] /api/data 200 来源={self._allowed_origin()} host={self.headers.get('Host')}")
        except FileNotFoundError:
            self._send_json(404, {"ok": False, "msg": "数据文件不存在"})
        except Exception as e:
            self._send_json(500, {"ok": False, "msg": f"读取失败：{e}"})

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path != "/api/monthly-update":
            self._send_json(404, {"ok": False, "msg": "not found"})
            return

        # 鉴权：校验口令头
        provided = (self.headers.get(KEY_HEADER) or "").strip()
        if not AUTH_KEY or provided != AUTH_KEY:
            print(f"[server] 鉴权失败，来源={self._allowed_origin()} host={self.headers.get('Host')}")
            self._send_json(401, {"ok": False, "msg": "未授权：口令错误"})
            return

        # 频率限制
        if rate_limited():
            self._send_json(429, {"ok": False, "msg": "调用过于频繁，请稍后再试"})
            return

        try:
            result = do_monthly_update()
        except Exception as e:
            result = {"ok": False, "msg": f"更新异常：{e}"}
        self._send_json(200, result)

    def log_message(self, fmt, *args):
        print("[server]", fmt % args)


if __name__ == "__main__":
    print(f"宏观经济看板服务器启动: http://127.0.0.1:{PORT}")
    with socketserver.ThreadingTCPServer(("127.0.0.1", PORT), Handler) as httpd:
        httpd.serve_forever()
