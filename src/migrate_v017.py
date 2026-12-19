"""Add missing v0.17 policy keys to an existing CSV, without changing old values.
Run with Office closed. The original file is retained beside the updated CSV.
"""
import argparse
import csv
import os
from pathlib import Path
import tempfile
from datetime import datetime

ADDITIONS = (
    ("booking_horizon_days", "90", "本日から予約できる日数（空欄は上限なし・0は本日のみ）"),
    ("booking_end_date", "", "予約可能最終日 YYYY-MM-DD（空欄は上限なし）"),
)
HEADER = ("key", "value", "description")

def migrate(path):
    path = Path(path)
    original = path.read_bytes()
    with path.open(encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))
    if not rows or tuple(rows[0]) != HEADER or any(len(row) != 3 for row in rows):
        raise ValueError("制約CSVの形式が不正です。変更しません。")
    keys = [row[0] for row in rows[1:]]
    required = {"min_gap_days", "gap_mode", "max_future_bookings"}
    allowed = required | {row[0] for row in ADDITIONS}
    if len(keys) != len(set(keys)) or not required <= set(keys) <= allowed:
        raise ValueError("設定キーを確認してください。変更しません。")
    additions = [row for row in ADDITIONS if row[0] not in keys]
    if not additions:
        return None
    backup = path.with_name(path.name + "." + datetime.now().strftime("%Y%m%d_%H%M%S_%f") + ".bak")
    with backup.open("xb") as f:
        f.write(original)
    fd, tmp = tempfile.mkstemp(prefix=path.name + ".", suffix=".tmp", dir=path.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8-sig", newline="") as f:
            csv.writer(f).writerows(rows + additions)
            f.flush()
            os.fsync(f.fileno())
        if path.read_bytes() != original:
            raise RuntimeError("CSVが別の操作で変更されました。再実行してください。")
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)
    return backup

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("csv", type=Path)
    args = parser.parse_args()
    result = migrate(args.csv)
    print("既存設定のバックアップ:", result) if result else print("移行済みです。")
