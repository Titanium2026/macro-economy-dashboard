"""
注册登录自启：把隧道启动器放进用户「启动」文件夹（shell:startup），
登录时自动在后台启动本地服务 + ngrok 隧道，全程无窗口，无需管理员权限。

之后无需手动双击 start_tunnel.bat，开机/登录后直接打开浏览器用线上看板即可。

用法：
  python setup_autostart.py install    # 注册开机自启
  python setup_autostart.py remove     # 删除自启
  python setup_autostart.py show       # 查看是否已注册
  python setup_autostart.py run        # 立即启动一次（用于测试，后台无窗口）
"""
import os
import sys
import subprocess

TASK_NAME = "MacroTunnelAutostart"
PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
START_TUNNEL = os.path.join(PROJECT_DIR, "start_tunnel.py")
PYTHONW = r"C:\Users\tiger\.workbuddy\binaries\python\envs\macro_env\Scripts\pythonw.exe"
STARTUP_DIR = os.path.join(
    os.environ.get("APPDATA", ""),
    "Microsoft", "Windows", "Start Menu", "Programs", "Startup",
)
LAUNCHER_VBS = os.path.join(STARTUP_DIR, f"{TASK_NAME}.vbs")


def run_cmd(args):
    result = subprocess.run(args, capture_output=True, text=True)
    print(result.stdout)
    if result.stderr:
        print(result.stderr)
    return result.returncode == 0


def vbs_content():
    return (
        'Set WshShell = CreateObject("WScript.Shell")\r\n'
        f'WshShell.Run """{PYTHONW}"" ""{START_TUNNEL}""", 0, False\r\n'
    )


def install():
    if not os.path.isfile(PYTHONW):
        print(f"[ERROR] 未找到 pythonw.exe: {PYTHONW}")
        return
    os.makedirs(STARTUP_DIR, exist_ok=True)
    with open(LAUNCHER_VBS, "w", encoding="utf-8") as f:
        f.write(vbs_content())
    print(f"[OK] 已注册登录自启：{LAUNCHER_VBS}")
    print(f"     每次登录将后台运行: {PYTHONW} {START_TUNNEL}")
    print("     日志: tunnel.log")


def remove():
    if os.path.isfile(LAUNCHER_VBS):
        os.remove(LAUNCHER_VBS)
        print(f"[OK] 已删除自启项: {LAUNCHER_VBS}")
    else:
        print(f"[跳过] 未找到自启项: {LAUNCHER_VBS}")


def show():
    print(f"启动文件夹: {STARTUP_DIR}")
    print(f"自启项: {LAUNCHER_VBS}")
    print("状态:", "已注册 ✓" if os.path.isfile(LAUNCHER_VBS) else "未注册")


def run_now():
    if not os.path.isfile(PYTHONW):
        print(f"[ERROR] 未找到 pythonw.exe: {PYTHONW}")
        return
    print("立即后台启动隧道（无窗口）...")
    subprocess.Popen([PYTHONW, START_TUNNEL], cwd=PROJECT_DIR)
    print("[OK] 已启动，约 15 秒后隧道可用（无窗口弹出）")
    print("     查看日志: tunnel.log")


if __name__ == "__main__":
    action = sys.argv[1] if len(sys.argv) > 1 else "show"
    if action == "install":
        install()
    elif action == "remove":
        remove()
    elif action == "run":
        run_now()
    else:
        show()
