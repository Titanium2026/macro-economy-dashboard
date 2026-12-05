"""
注册 Windows 计划任务：每月 26 日 09:00 自动运行月度宏观数据更新流水线。
（确保国家统计局/能源局等上月数据均已发布，26日采集最稳妥）

用法：
  python setup_schedule.py install    # 注册计划任务
  python setup_schedule.py remove     # 删除计划任务
  python setup_schedule.py show       # 查看计划任务状态
"""
import subprocess
import sys
import os

TASK_NAME = "MacroDataMonthlyUpdate"
PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
PIPELINE = os.path.join(PROJECT_DIR, "run_pipeline.py")
PYTHON = r"C:\Users\tiger\.workbuddy\binaries\python\envs\macro_env\Scripts\python.exe"


def run_cmd(args):
    result = subprocess.run(args, capture_output=True, text=True)
    print(result.stdout)
    if result.stderr:
        print(result.stderr)
    return result.returncode == 0


def install():
    cmd = [
        "schtasks", "/Create",
        "/TN", TASK_NAME,
        "/TR", f'"{PYTHON}" "{PIPELINE}"',
        "/SC", "MONTHLY",
        "/D", "26",
        "/ST", "09:00",
        "/F",
    ]
    print("注册计划任务...")
    ok = run_cmd(cmd)
    if ok:
        print(f"[OK] 计划任务 '{TASK_NAME}' 已创建：每月 26 日 09:00 运行")
        print(f"     命令: {PYTHON} {PIPELINE}")
    else:
        print("[ERROR] 创建失败，可能需要管理员权限。")
        print("请以管理员身份运行此脚本，或手动在任务计划程序中创建。")


def remove():
    print("删除计划任务...")
    ok = run_cmd(["schtasks", "/Delete", "/TN", TASK_NAME, "/F"])
    if ok:
        print(f"[OK] 计划任务 '{TASK_NAME}' 已删除")


def show():
    run_cmd(["schtasks", "/Query", "/TN", TASK_NAME, "/V", "/FO", "LIST"])


if __name__ == "__main__":
    action = sys.argv[1] if len(sys.argv) > 1 else "show"
    if action == "install":
        install()
    elif action == "remove":
        remove()
    else:
        show()
