"""Developer-only: synchronize CSV header constants from schema/schema.json.
Usage: python3 src/schema_sync.py [--check]. No user runtime dependency.
"""
import argparse,json,re
from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]
schema=json.loads((ROOT/"schema/schema.json").read_text())
names=tuple(schema)
headers=tuple(tuple(v) for v in schema.values())

def update(path,pattern,replacement,check,encoding="utf-8"):
    p=ROOT/path;old=p.read_text(encoding=encoding)
    new,n=re.subn(pattern,lambda _:replacement,old,flags=re.S|re.M)
    if n!=1:raise RuntimeError(f"schema sync marker missing: {path}")
    if new!=old:
        if check:raise RuntimeError(f"schema definition out of sync: {path}")
        p.write_text(new,encoding=encoding)

def sync_workflow(check):
    cfg=json.loads((ROOT/"schema/workflow.json").read_text())
    cells=cfg["reception"]
    status={**cfg["resident"],**cfg["visit"]}
    for name in ("resident","visit","reception"):
        update("src/lo_adapter.py","^"+name.upper()+r" = [^\n]+",name.upper()+" = "+repr(cfg[name]),check)
    vb="src/vba/Database.bas"
    def array(values):
        return "Array("+", ".join(json.dumps(v,ensure_ascii=False) for v in values)+")"
    for key,values in [("codes",status.keys()),("labels",status.values())]:
        update(vb,"^    "+key+r" = Array\(.*?\)", "    "+key+" = "+array(values),check,"utf-8-sig")
    constants="\n".join(f'Private Const {name} As String = "{addr}"' for name,addr in cells.items())
    update(vb,r"^' BEGIN RECEPTION.*?^' END RECEPTION","' BEGIN RECEPTION\n"+constants+"\n' END RECEPTION",check,"utf-8-sig")

def main(check=False):
    sync_workflow(check)
    update("src/lo_adapter.py",r"^NAMES = .*?\nHEADERS = \(.*?\n\)",f"NAMES = {names!r}\nHEADERS = (\n"+"".join("    "+repr(h)+",\n" for h in headers)+")",check)
    update("src/vba/Database.bas",r"    DbName = Choose\(n - 1, .*?\)",'    DbName = Choose(n - 1, '+', '.join('"'+n+'.csv"' for n in names)+')',check,"utf-8-sig")
    update("src/vba/Database.bas",r"    Header = Choose\(n - 1, .*?\)",'    Header = Choose(n - 1, '+', '.join('"'+','.join(h)+'"' for h in headers)+')',check,"utf-8-sig")
    update("src/vba/Database.bas",r"    NCols = Choose\(n - 1, .*?\)",'    NCols = Choose(n - 1, '+', '.join(str(len(h)) for h in headers)+')',check,"utf-8-sig")
if __name__=="__main__":
    parser=argparse.ArgumentParser();parser.add_argument("--check",action="store_true");main(parser.parse_args().check)
