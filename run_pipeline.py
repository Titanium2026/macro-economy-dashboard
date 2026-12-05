"""
月度宏观数据一键更新流水线
步骤：
  1. 运行 macro_data_collector.py 采集最新2个月的原始数据并写入 Excel 底稿
  2. 运行 update_data.py 补全公式、重新计算因子、导出 Data.json
  3. 输出完成摘要

用法：
  python run_pipeline.py                  # 采集最近2个月 + 更新
  python run_pipeline.py --months 3       # 采集最近3个月
  python run_pipeline.py --no-collect     # 跳过采集，仅重新计算并导出 Data.json
"""
import os
import sys
import subprocess
import argparse
import datetime

COLLECTOR = r"C:\Users\tiger\Desktop\股票投资\股票投资\03-方法与Skill库\01-宏观分析\macro_data_collector.py"
UPDATER = os.path.join(os.path.dirname(os.path.abspath(__file__)), "update_data.py")
PYTHON = sys.executable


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


def main():
    parser = argparse.ArgumentParser(description="月度宏观数据一键更新")
    parser.add_argument("--months", type=int, default=2, help="采集最近 N 个月（默认2）")
    parser.add_argument("--no-collect", action="store_true", help="跳过采集，仅重新计算并导出 Data.json")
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


if __name__ == "__main__":
    main()
