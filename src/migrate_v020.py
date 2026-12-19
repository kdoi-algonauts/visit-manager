"""Copy v0.2 CSV data into a new directory, adding description fields.
Never overwrites either the source or an existing destination.
Usage: python3 src/migrate_v020.py /path/to/old/db db_migrated
"""
import csv,sys
from pathlib import Path
NAMES=("resident_master","visit_schedule","visit_policy","visit_reservations")
DESCRIPTIONS={
"min_gap_days":"前回面会後に必要な間隔日数",
"gap_mode":"clear_days=丸日数を空ける / date_difference=日付差",
"max_future_bookings":"同一入居者が保持できる未来予約の上限"}
def main():
    if len(sys.argv)!=3:raise SystemExit(__doc__)
    src,dst=map(Path,sys.argv[1:])
    if dst.exists():raise SystemExit("Destination exists; will not overwrite.")
    data={}
    for n in NAMES:
        with (src/(n+".csv")).open(encoding="utf-8-sig",newline="") as f:
            rows=list(csv.reader(f))
        if not rows or any(len(r)!=len(rows[0]) for r in rows[1:]):raise ValueError(n+" invalid CSV")
        if n in ("visit_schedule","visit_policy") and "description" not in rows[0]:
            expected={"visit_schedule":["id","date","day_of_week","start_time","end_time","affiliation","rule_type","capacity"],"visit_policy":["key","value"]}[n]
            if rows[0]!=expected:raise ValueError(n+" unknown header")
            rows[0].append("description")
            for r in rows[1:]:r.append(DESCRIPTIONS.get(r[0],"") if n=="visit_policy" else "")
        data[n]=rows
    dst.mkdir()
    for n,rows in data.items():
        with (dst/(n+".csv")).open("w",encoding="utf-8-sig",newline="") as f:
            csv.writer(f).writerows(rows)
    print("Migrated:",dst)
if __name__=="__main__":main()
