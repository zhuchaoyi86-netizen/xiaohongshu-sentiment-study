"""Compare regenerated tables with the archived CSV rows."""
import csv
from pathlib import Path

ROOT = Path(__file__).resolve().parent
ARCHIVE = ROOT / "output" / "food_seed_notes"


def rows(path):
    with path.open(encoding="utf-8-sig", newline="") as source:
        return list(csv.reader(source))


if __name__ == "__main__":
    for label in ("基础回归结果", "情感模型结果", "情感分组结果"):
        name = f"小红书食品种草笔记_{label}.csv"
        expected = rows(ARCHIVE / name)
        if not expected or expected != rows(ROOT / "reproduced" / name):
            raise SystemExit(f"结果不一致：{name}")
        print(f"通过 {name}")
