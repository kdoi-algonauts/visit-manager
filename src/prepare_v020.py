"""Create a new DB from a closed v0.17–0.21 installation. Never edit the original."""
import argparse
import csv
from datetime import date
import json
from pathlib import Path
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
        if state == "booked" or before is None or day >= before:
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

def prepare(src,dst,before=None):
    if (src/".visit-write-lock").exists():
        raise RuntimeError("DB使用中")
    if dst.exists():
        raise FileExistsError(dst)
    if before and before > date.today():
        raise ValueError("未来の基準日は指定できません")
    with TemporaryDirectory(dir=dst.parent) as tmp:
        out=Path(tmp)/"db"
        out.mkdir()
        for name,header in SCHEMA.items():
            path=src/(name+".csv")
            with path.open(encoding="utf-8-sig",newline="") as f:
                old,*rows=csv.reader(f)
            legacy=name==VISITS and old==header[:-2]
            add_kana=name=="resident_master" and old==header[:-1]
            if (old!=header and not legacy and not add_kana) or any(len(r)!=len(old) for r in rows):
                raise ValueError(f"{path.name} 列不一致")
            if add_kana:
                write(out/path.name,header,[r+[""] for r in rows])
                continue
            if name!=VISITS:
                (out/path.name).write_bytes(path.read_bytes())
                continue
            if legacy:
                rows=[r+["",""] for r in rows]
            active,archive=partition(rows,before)
            write(out/path.name,header,active)
            for path in src.glob("archive_[0-9][0-9][0-9][0-9].csv"):
                with path.open(encoding="utf-8-sig",newline="") as f:
                    previous,*records=csv.reader(f)
                if previous!=header or any(len(r)!=len(header) for r in records):
                    raise ValueError(f"{path.name} 列不一致")
                year=path.stem[-4:]
                archive[year]=records+archive.get(year,[])
            ids={int(r[0]) for r in active}
            for year,batch in archive.items():
                for row in batch:
                    if int(row[0]) in ids:
                        raise ValueError("退避済み予約ID重複")
                    ids.add(int(row[0]))
                write(out/f"archive_{year}.csv",header,batch)
        if dst.exists():
            raise FileExistsError(dst)
        out.rename(dst)
    return len(active),len(rows)-len(active)

if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source",type=Path)
    parser.add_argument("destination",type=Path)
    parser.add_argument("--before",type=date.fromisoformat)
    args=parser.parse_args()
    print("現行・退避件数",prepare(args.source,args.destination,args.before))
