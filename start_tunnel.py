"""
一键启动本地后端 + ngrok 公网隧道，并把当前隧道地址发布到 GitHub。

线上看板（GitHub Pages）会读取仓库里的 tunnel-url.json 自动发现隧道地址，
从而调用本地 /api/monthly-update 接口实现「线上点按钮 -> 本地跑流水线」。

用法：
  python start_tunnel.py                # 启动 server.py + ngrok 隧道并发布地址
  python start_tunnel.py --port 8899    # 指定本地端口（默认 8899）
  python start_tunnel.py --no-push      # 仅启动隧道，不把地址推送到 GitHub（调试用）

退出：在控制台按 Ctrl+C，会自动关闭 server 和隧道。
"""
import os
import sys
import time
import json
import shutil
import signal
import argparse
import datetime
import subprocess
import urllib.request

PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
PYTHON = sys.executable
REMOTE = "origin"
BRANCH = "main"
TUNNEL_URL_FILE = os.path.join(PROJECT_DIR, "tunnel-url.json")
NGROK_API = "http://127.0.0.1:4040/api/tunnels"
LOG_FILE = os.path.join(PROJECT_DIR, "tunnel.log")

PROCS = []
_LOG_FDS = []

CREATE_NO_WINDOW = 0x08000000 if os.name == "nt" else 0
POPEN_KW = {"creationflags": CREATE_NO_WINDOW} if os.name == "nt" else {}


def _setup_console():
    """pythonw 后台运行时 stdout 为 None，重定向到日志文件便于排查。"""
    if sys.stdout is None:
        try:
            f = open(LOG_FILE, "a", encoding="utf-8")
            sys.stdout = f
            sys.stderr = f
            print(f"\n===== start_tunnel launched {datetime.datetime.now()} =====")
        except Exception:
            pass


_setup_console()


def find_ngrok():
    p = shutil.which("ngrok")
    if p:
        return p
    base = os.path.join(os.environ.get("LOCALAPPDATA", ""),
                        "Microsoft", "WinGet", "Packages")
    if os.path.isdir(base):
        for d in os.listdir(base):
            if d.lower().startswith("ngrok.ngrok"):
                cand = os.path.join(base, d, "ngrok.exe")
                if os.path.isfile(cand):
                    return cand
    return None


def start_server(port):
    print(f">>> 启动本地服务器 server.py (端口 {port}) ...")
    lf = open(LOG_FILE, "a", encoding="utf-8")
    _LOG_FDS.append(lf)
    proc = subprocess.Popen(
        [PYTHON, "server.py"],
        cwd=PROJECT_DIR,
        env={**os.environ, "PORT": str(port), "PYTHONUNBUFFERED": "1"},
        stdout=lf,
        stderr=subprocess.STDOUT,
        **POPEN_KW,
    )
    PROCS.append(proc)
    time.sleep(2)
    print(f"    本地: http://127.0.0.1:{port}")


def start_ngrok(port):
    ngrok = find_ngrok()
    if not ngrok:
        raise RuntimeError("未找到 ngrok，请先安装：winget install ngrok.ngrok")
    print(">>> 启动 ngrok 隧道 ...")
    proc = subprocess.Popen(
        [ngrok, "http", str(port), "--log", "stdout"],
        cwd=PROJECT_DIR,
        **POPEN_KW,
    )
    PROCS.append(proc)
    return proc


def get_public_url(timeout=40):
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            with urllib.request.urlopen(NGROK_API, timeout=3) as r:
                data = json.load(r)
            for t in data.get("tunnels", []):
                if t.get("public_url", "").startswith("https://"):
                    return t["public_url"]
        except Exception:
            pass
        time.sleep(1.5)
    return None


def publish_tunnel_url(url, do_push=True):
    payload = {
        "url": url,
        "port": 8899,
        "updated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    with open(TUNNEL_URL_FILE, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    print(f"[OK] 已写入 tunnel-url.json: {url}")

    if not do_push:
        return
    try:
        r = subprocess.run(["git", "status", "--porcelain", "tunnel-url.json"],
                           cwd=PROJECT_DIR, capture_output=True, text=True)
        if not r.stdout.strip():
            print("[跳过] 隧道地址未变化，无需推送")
            return
        msg = f"chore(tunnel): update public url -> {url}"
        subprocess.run(["git", "add", "tunnel-url.json"], cwd=PROJECT_DIR,
                       check=True, capture_output=True, text=True)
        subprocess.run(["git", "commit", "-m", msg], cwd=PROJECT_DIR,
                       check=True, capture_output=True, text=True)
        for attempt in range(1, 4):
            pr = subprocess.run(["git", "push", REMOTE, BRANCH],
                                cwd=PROJECT_DIR, capture_output=True, text=True)
            if pr.returncode == 0:
                print("[OK] 隧道地址已推送到 GitHub，线上看板可自动发现")
                return
            print(f"[重试 {attempt}/3] push 失败：{(pr.stderr or pr.stdout).strip()}")
            time.sleep(3)
        print("[WARN] 推送失败（GitHub 连接不稳），可稍后手动 git push")
    except Exception as e:
        print(f"[WARN] 发布隧道地址失败：{e}")


def cleanup(*_):
    print("\n>>> 正在关闭服务与隧道 ...")
    for p in PROCS:
        try:
            p.terminate()
        except Exception:
            pass
    for p in PROCS:
        try:
            p.wait(timeout=5)
        except Exception:
            try:
                p.kill()
            except Exception:
                pass
    print("    已退出。")
    sys.exit(0)


def tunnel_already_up():
    """检测是否已有隧道实例在运行（重复登录时避免端口冲突/重复推送）。"""
    try:
        with urllib.request.urlopen(NGROK_API, timeout=3) as r:
            data = json.load(r)
        for t in data.get("tunnels", []):
            if t.get("public_url", "").startswith("https://"):
                return t["public_url"]
    except Exception:
        pass
    return None


def main():
    parser = argparse.ArgumentParser(description="启动本地服务 + 公网隧道")
    parser.add_argument("--port", type=int, default=8899, help="本地端口（默认 8899）")
    parser.add_argument("--no-push", action="store_true", help="不推送隧道地址到 GitHub")
    args = parser.parse_args()

    existing = tunnel_already_up()
    if existing:
        print(f"[跳过] 隧道已在运行: {existing}，仅刷新 tunnel-url.json")
        publish_tunnel_url(existing, do_push=not args.no_push)
        return

    signal.signal(signal.SIGINT, cleanup)
    signal.signal(signal.SIGTERM, cleanup)

    print("=" * 70)
    print("宏观看板 - 本地服务 + 公网隧道启动器")
    print("=" * 70)

    start_server(args.port)
    start_ngrok(args.port)

    url = get_public_url()
    if not url:
        print("[ERROR] 未能获取 ngrok 公网地址，请检查 ngrok 是否登录/网络是否通畅")
        cleanup()
        return

    print(f"\n[OK] 公网隧道已建立: {url}")
    publish_tunnel_url(url, do_push=not args.no_push)

    print("\n" + "=" * 70)
    print("全部就绪！保持此窗口打开，线上即可调用本地更新接口。")
    print(f"  本地看板: http://127.0.0.1:{args.port}")
    print(f"  公网地址: {url}")
    print(f"  线上看板: https://titanium2026.github.io/macro-economy-dashboard/")
    print("按 Ctrl+C 退出。")
    print("=" * 70)

    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        cleanup()


if __name__ == "__main__":
    main()
