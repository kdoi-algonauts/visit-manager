"""Archive confirmed visits by year into a new DB directory. Close Office first."""
import argparse
from contextlib import contextmanager
import csv
from datetime import date, datetime
import json
from pathlib import Path
import socket
from tempfile import TemporaryDirectory

SCHEMA = json.loads((Path(__file__).resolve().parents[1]/"schema/schema.json").read_text())
VISITS = "visit_reservations"

def partition(rows, before):
    """Keep outstanding visits, last completed per resident and highest allocated ID."""
    by_id = {}
    latest = {}
    keep = set()
    for row in rows:
        rid, person, day, state = int(row[0]), row[1], date.fromisoformat(row[3]), row[9]
        if rid <= 0 or rid in by_id or state not in ("booked","completed","cancelled","no_show"):
            raise ValueError("予約ID重複または予約状態不正")
        by_id[rid] = row
        if state == "booked" or day >= before:
            keep.add(rid)
        if state == "completed" and day <= date.today():
            latest[person] = max(latest.get(person,(date.min,0)),(day,rid))
    if by_id:
        keep.add(max(by_id))
    keep.update(rid for _,rid in latest.values())
    # Keep the whole chain for any live reservation.
    todo = list(keep)
    while todo:
        row = by_id[todo.pop()]
        if row[10]:
            parent = int(row[10])
            if parent not in by_id or by_id[parent][1] != row[1] or parent >= int(row[0]):
                raise ValueError("変更元ID不正")
            if parent not in keep:
                keep.add(parent)
                todo.append(parent)
    active, archive = [], {}
    for rid,row in by_id.items():
        if rid in keep:
            active.append(row)
        else:
            archive.setdefault(row[3][:4],[]).append(row)
    return active,archive

def write(path,header,rows):
    with path.open("x",encoding="utf-8-sig",newline="") as f:
        writer=csv.writer(f)
        writer.writerow(header)
        writer.writerows(rows)

def read_csv(path, header):
    with path.open(encoding="utf-8-sig", newline="") as f:
        reader = csv.reader(f)
        if next(reader, None) != header:
            raise ValueError(f"{path.name} ヘッダー不一致")
        rows = list(reader)
    if any(len(row) != len(header) for row in rows):
        raise ValueError(f"{path.name} 列数不一致")
    return rows


@contextmanager
def db_lock(src):
    """Same lock directory as the Excel/Calc UIs, so no UI can save while the DB is copied."""
    lock = src / ".visit-write-lock"
    try:
        lock.mkdir()
    except FileExistsError:
        raise RuntimeError("DB使用中です。全員が面会管理を閉じてから実行してください。") from None
    try:
        (lock / "owner.txt").write_text(f"{socket.gethostname()} / archive_visits.py / {datetime.now():%Y-%m-%d %H:%M:%S}", encoding="utf-8")
        yield
    finally:
        (lock / "owner.txt").unlink(missing_ok=True)
        lock.rmdir()


def archive_visits(src, dst, before):
    if dst.exists():
        raise FileExistsError(dst)
    if before > date.today():
        raise ValueError("未来の基準日は指定できません")
    with db_lock(src):
        return _archive_locked(src, dst, before)


def _archive_locked(src, dst, before):

    header = SCHEMA[VISITS]
    filename = VISITS + ".csv"
    rows = read_csv(src / filename, header)
    active, batches = partition(rows, before)
    ids = {int(row[0]) for row in rows}
    for path in src.glob("archive_[0-9][0-9][0-9][0-9].csv"):
        records = read_csv(path, header)
        for record in records:
            rid = int(record[0])
            if rid in ids:
                raise ValueError("退避済み予約ID重複")
            ids.add(rid)
        year = path.stem[-4:]
        batches[year] = records + batches.get(year, [])

    with TemporaryDirectory(dir=dst.parent) as tmp:
        out = Path(tmp) / "db"
        out.mkdir()
        for name, columns in SCHEMA.items():
            if name != VISITS:
                path = src / (name + ".csv")
                read_csv(path, columns)
                (out / path.name).write_bytes(path.read_bytes())
        write(out / filename, header, active)
        for year, batch in batches.items():
            write(out / f"archive_{year}.csv", header, batch)
        if dst.exists():
            raise FileExistsError(dst)
        out.rename(dst)
    return len(active), len(rows) - len(active)


if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source",type=Path)
    parser.add_argument("destination",type=Path)
    parser.add_argument("--before",required=True, type=date.fromisoformat)
    args=parser.parse_args()
    print("現行・退避件数",archive_visits(args.source,args.destination,args.before))
