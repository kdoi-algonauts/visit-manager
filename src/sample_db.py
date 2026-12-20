"""Create a trial DB folder from sample_data, with dates moved up to the current week.

Usage: python3 src/sample_db.py db   (the folder must not exist yet)

The sample dates are written around SAMPLE_ANCHOR. They move forward by whole weeks,
so weekday rules in visit_schedule.csv still match. Keep in step with $sampleAnchor
in src/install-windows.ps1.
"""
import argparse
import csv
from datetime import date, timedelta
from pathlib import Path
import shutil

ROOT = Path(__file__).resolve().parents[1]
SAMPLE_ANCHOR = date(2026, 12, 19)
DATE_COLUMN = {"visit_reservations.csv": 3, "visit_schedule.csv": 1}

def shift_days(today):
    return max(0, (today - SAMPLE_ANCHOR).days // 7 * 7)

def shifted_rows(path, column, days):
    with path.open(encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))
    def shift_id(ident):
        if not ident: return ident
        return (date.fromisoformat(f"{ident[:4]}-{ident[4:6]}-{ident[6:8]}")+timedelta(days=days)).strftime("%Y%m%d")+ident[8:]
    for row in rows[1:]:
        if row[column]:
            row[column] = (date.fromisoformat(row[column]) + timedelta(days=days)).isoformat()
        if path.name=="visit_reservations.csv":
            row[0]=shift_id(row[0])
            row[10]=shift_id(row[10])
    return rows

def create(destination, today=None):
    destination = Path(destination)
    if destination.exists():
        raise FileExistsError(f"{destination} は既にあります。運用中のDBには使わないでください。")
    days = shift_days(today or date.today())
    destination.mkdir(parents=True)
    for source in sorted((ROOT / "sample_data").glob("*.csv")):
        target = destination / source.name
        if days == 0 or source.name not in DATE_COLUMN:
            shutil.copy2(source, target)
            continue
        rows = shifted_rows(source, DATE_COLUMN[source.name], days)
        with target.open("w", encoding="utf-8-sig", newline="") as f:
            # Header unquoted, data as in sample_data (no field needs quoting there).
            f.write(",".join(rows[0]) + "\n")
            for row in rows[1:]:
                f.write(",".join(row) + "\n")
    return days

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("destination", type=Path)
    args = parser.parse_args()
    print("試用DBを作成しました（日付を", create(args.destination), "日後ろへ移動）")
