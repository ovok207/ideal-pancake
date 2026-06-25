import subprocess
import sys
from pathlib import Path

BASE_DIR = Path(__file__).parent

print("开始分析论文...")
result = subprocess.run(
    [sys.executable, str(BASE_DIR / "generate_briefing.py")],
    cwd=str(BASE_DIR),
    capture_output=False
)
if result.returncode != 0:
    print(f"\n错误: generate_briefing.py 退出码 {result.returncode}")
    sys.exit(result.returncode)

print("\n开始生成PPT...")
result = subprocess.run(
    [sys.executable, str(BASE_DIR / "make_ppt.py")],
    cwd=str(BASE_DIR),
    capture_output=False
)
if result.returncode != 0:
    print(f"\n错误: make_ppt.py 退出码 {result.returncode}")
    sys.exit(result.returncode)

print("\n全部完成！")
