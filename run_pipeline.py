"""
月度宏观数据一键更新流水线
步骤：
  1. 运行 macro_data_collector.py 采集最新2个月的原始数据并写入 Excel 底稿
  2. 运行 update_data.py 补全公式、重新计算因子、导出 Data.json
  3. 把更新后的 Data.json 提交并推送到 GitHub，保持线上看板（GitHub Pages）同步

用法：
  python run_pipeline.py                  # 采集最近2个月 + 更新 + 推送 GitHub
  python run_pipeline.py --months 3       # 采集最近3个月
  python run_pipeline.py --no-collect     # 跳过采集，仅重新计算并导出 Data.json
  python run_pipeline.py --no-push        # 本地更新但不推送到 GitHub
"""
import os
import sys
import subprocess
import argparse
import datetime

PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
COLLECTOR = r"C:\Users\tiger\Desktop\股票投资\股票投资\03-方法与Skill库\01-宏观分析\macro_data_collector.py"
UPDATER = os.path.join(PROJECT_DIR, "update_data.py")
PYTHON = sys.executable
REMOTE = "origin"
BRANCH = "main"


def run(cmd, desc):
    print(f"\n{'='*70}")
    print(f">>> {desc}")
    print(f">>> {' '.join(cmd)}")
    print(f"{'='*70}")
    result = subprocess.run(cmd, cwd=os.path.dirname(UPDATER))
    if result.returncode != 0:
        print(f"[ERROR] {desc} 失败，退出码 {result.returncode}")
        sys.exit(result.returncode)
    print(f"[OK] {desc} 完成")


def push_to_github():
    """把更新后的 Data.json 提交并推送到 GitHub，线上看板（GitHub Pages）会自动同步。"""
    print(f"\n{'='*70}")
    print(">>> 同步到 GitHub")
    print(f"{'='*70}")
    try:
        r = subprocess.run(["git", "status", "--porcelain", "Data.json"],
                           cwd=PROJECT_DIR, capture_output=True, text=True)
        if not r.stdout.strip():
            print("[跳过] Data.json 无变更，无需推送")
            return
        msg = f"chore(data): monthly update {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}"
        subprocess.run(["git", "add", "Data.json"], cwd=PROJECT_DIR, check=True,
                       capture_output=True, text=True)
        subprocess.run(["git", "commit", "-m", msg], cwd=PROJECT_DIR, check=True,
                       capture_output=True, text=True)
        subprocess.run(["git", "push", REMOTE, BRANCH], cwd=PROJECT_DIR, check=True,
                       capture_output=True, text=True)
        print("[OK] 已推送到 GitHub，线上看板将自动同步最新数据")
        print(f"     线上地址: https://titanium2026.github.io/macro-economy-dashboard/")
    except subprocess.CalledProcessError as e:
        print(f"[WARN] 推送到 GitHub 失败：{e.stderr.strip() or e}")
        print("       （不影响本地数据更新，可稍后手动 git push）")
    except Exception as e:
        print(f"[WARN] 推送到 GitHub 异常：{e}")
        print("       （不影响本地数据更新，可稍后手动 git push）")


def main():
    parser = argparse.ArgumentParser(description="月度宏观数据一键更新")
    parser.add_argument("--months", type=int, default=2, help="采集最近 N 个月（默认2）")
    parser.add_argument("--no-collect", action="store_true", help="跳过采集，仅重新计算并导出 Data.json")
    parser.add_argument("--no-push", action="store_true", help="本地更新但不推送到 GitHub")
    args = parser.parse_args()

    print(f"月度宏观数据更新流水线  运行时间: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")

    if not args.no_collect:
        run([PYTHON, COLLECTOR, "--months", str(args.months)],
            "步骤1/2: 采集最新宏观数据并写入 Excel 底稿")
    else:
        print("\n[跳过] 步骤1/2: 数据采集")

    run([PYTHON, UPDATER],
        "步骤2/2: 补全公式、计算因子、导出 Data.json")

    print(f"\n{'='*70}")
    print("[全部完成] 月度数据更新已结束，刷新浏览器即可查看最新图表。")
    print(f"{'='*70}")

    if not args.no_push:
        push_to_github()


if __name__ == "__main__":
    main()
