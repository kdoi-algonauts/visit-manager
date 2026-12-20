"""Native LibreOffice Calc adapter. Business decisions remain spreadsheet formulas.

Run as an embedded document Python macro when the LibreOffice Python scripting
provider is available. Also importable by the developer's UNO acceptance test.
"""
import csv
from contextlib import contextmanager
from functools import wraps
import io
import os
import re
import shutil
from datetime import date, timedelta, datetime
from pathlib import Path
import tempfile
import uno

SHEET_NAMES = ("氏名検索","入居者管理","日時管理","制約設定","予約管理","月間カレンダー","月間予約一覧","受付","本日の予定")
NAMES = ('resident_master', 'visit_schedule', 'visit_policy', 'visit_reservations')
HEADERS = (
    ('id', 'name', 'name_katakana', 'name_romaji', 'affiliation', 'status', 'room'),
    ('id', 'date', 'day_of_week', 'start_time', 'end_time', 'affiliation', 'rule_type', 'capacity', 'description'),
    ('key', 'value', 'description'),
    ('id', 'resident_id', 'name', 'date', 'start_time', 'end_time', 'affiliation_at_booking', 'relationship', 'visitors_count', 'status', 'changed_from_id', 'confirmed_at'),
)
AFFILIATION_COL = HEADERS[0].index("affiliation")
STATUS_COL = HEADERS[0].index("status")
LIMITS = (500, 200, 13, 3000)
RESIDENT = {'alive': '通常', 'end_of_life': '看取り', 'hospitalized': '入院中', 'discharged': '退所済み', 'deceased': '死亡'}
VISIT = {'booked': '予約済み', 'completed': '実施済み', 'cancelled': '取消', 'no_show': '来訪なし'}
RECEPTION = {'VisitDateCell': 'B15', 'SlotCell': 'B16', 'StartCell': 'B17', 'EndCell': 'B18', 'RelationCell': 'B20', 'VisitorsCell': 'B21', 'BookingCell': 'B9', 'ChangeIdCell': 'X4'}
EPOCH = date(1899,12,30)
AFF = ("従来","ユニット")  # default when visit_policy.csv has no affiliations key
OPTIONAL_POLICY_KEYS = ("affiliations","affiliation_codes","end_of_life_ignore_capacity","max_choice_buttons","max_time_slot_buttons")
REQUIRED_POLICY_COUNT = 7

def doc():
    return XSCRIPTCONTEXT.getDocument()

def sheet(n):
    return doc().Sheets.getByName(SHEET_NAMES[n])

def cell(n, a):
    return sheet(n).getCellRangeByName(a)

def input_cell(a):
    return cell(7, {"B10":RECEPTION["VisitDateCell"], "SLOT":RECEPTION["SlotCell"], "D10":RECEPTION["StartCell"], "F10":RECEPTION["EndCell"], "H10":RECEPTION["RelationCell"], "J10":RECEPTION["VisitorsCell"], "B13":RECEPTION["BookingCell"]}.get(a,a))

def db_path(i):
    url = doc().URL
    if not url.startswith("file:"):
        raise ValueError("ローカルまたは共有フォルダに配置してください。")
    return Path(uno.fileUrlToSystemPath(url)).parent / "db" / (NAMES[i]+".csv")

def guard():
    if doc().isReadonly():
        raise ValueError("読み取り専用のためDB保存できません。")
    if cell(0,"B3").String != "READY":
        raise ValueError("DBを読み込んでください。")

def positive(v):
    n=float(v)
    if n != int(n) or not 1 <= n <= 2147483646:
        raise ValueError("正整数を入力してください。")
    return int(n)

def text(v):
    s=str(v)
    if len(s)>250 or any(c in s for c in "\r\n\t") or s.lstrip().startswith(("=","+","-","@")):
        raise ValueError("不正な文字列です。")
    return s

def visit_id(value):
    if not isinstance(value,str) or not re.fullmatch(r"[0-9]{12}[a-z]{2}[A-Z]",value):
        raise ValueError("予約ID形式不正（YYYYMMDDHHMM＋小文字2字＋所属大文字1字）")
    return value

def visit_minute(day,start):
    return encode(3,3,day).replace("-","")+encode(3,4,start).replace(":","")

def next_visit_id(rows,day,start,code):
    prefix=visit_minute(day,start)
    if not re.fullmatch("[A-Z]",code): raise ValueError("所属コード不正")
    last=max((visit_id(r[0])[12:14] for r in rows if str(r[0])[:12]==prefix),default="")
    index=26*(ord(last[0])-97)+ord(last[1])-97+1 if last else 0
    if index>=676: raise ValueError("同時刻の予約識別子が上限（zz）に達しました。")
    return prefix+chr(97+index//26)+chr(97+index%26)+code

def decode(i,j,s):
    if s=="": return ""
    if (i,j) in ((1,1),(3,3)):
        d=date.fromisoformat(s)
        if d.isoformat()!=s: raise ValueError("日付形式")
        return (d-EPOCH).days
    if (i==1 and j in (3,4)) or (i==3 and j in (4,5)):
        h,m=map(int,s.split(":"))
        if not 0<=h<=24 or not 0<=m<60 or (h==24 and m!=0): raise ValueError("時刻形式")
        return (h*60+m)/1440
    if (i,j) in ((3,0),(3,10)): return visit_id(s)
    if (i in (0,1) and j==0) or (i,j) in ((1,7),(3,1),(3,8)): return positive(s)
    if (i,j)==(0,STATUS_COL): return RESIDENT[s]
    if (i,j)==(3,9): return VISIT[s]
    if i==2 and j==1 and s.isdigit(): return int(s)
    return text(s)

def encode(i,j,v):
    if v=="": return ""
    if (i,j) in ((1,1),(3,3)):
        x=float(v)
        if x!=int(x) or x<61: raise ValueError("日付入力")
        return (EPOCH+timedelta(days=int(x))).isoformat()
    if (i==1 and j in (3,4)) or (i==3 and j in (4,5)):
        x=float(v)*1440; m=round(x)
        if abs(x-m)>0.000001 or not 0<=m<=1440: raise ValueError("時刻入力")
        return f"{m//60:02d}:{m%60:02d}"
    if (i,j) in ((3,0),(3,10)): return visit_id(v)
    if (i in (0,1) and j==0) or (i,j) in ((1,7),(3,1),(3,8)): return str(positive(v))
    if (i,j)==(0,STATUS_COL): return {v:k for k,v in RESIDENT.items()}[v]
    if (i,j)==(3,9): return {v:k for k,v in VISIT.items()}[v]
    if i==2 and j==1 and isinstance(v,(int,float)): return str(int(v)) if v==int(v) else str(v)
    return text(v)

def range_db(i):
    return sheet(i+1).getCellRangeByPosition(0,7,len(HEADERS[i])-1,6+LIMITS[i])

def raw_rows(i):
    return [tuple(r) for r in range_db(i).getDataArray() if any(v!="" for v in r)]

def read_rows(i):
    try:
        with db_path(i).open(encoding="utf-8-sig",newline="") as f:
            rows=list(csv.reader(f))
    except UnicodeDecodeError as exc:
        raise ValueError(NAMES[i]+".csv がUTF-8で保存されていないため読み込めません。Excelで直接開いて保存した可能性があります。db/backup の世代から戻すか、「CSV UTF-8」形式で保存し直してください。") from exc
    if not rows or tuple(rows[0])!=HEADERS[i]: raise ValueError("CSVヘッダー不一致: "+NAMES[i])
    if len(rows)-1>LIMITS[i]: raise ValueError("行数上限超過")
    if any(len(r)!=len(HEADERS[i]) for r in rows[1:]): raise ValueError("CSV列数不一致")
    return [tuple(decode(3,3,v) if i==2 and r[0]=="booking_end_date" and j==1 and v else decode(i,j,v)
                  for j,v in enumerate(r)) for r in rows[1:]]

def choice_list(value, label):
    options = text(value).split("|")
    if any(not option or text(option) != option.strip(" 　") for option in options):
        raise ValueError(f"{label}は前後の空白や空の項目を除き、半角 | で区切ってください。")
    if len(set(options)) != len(options):
        raise ValueError(f"{label}の選択肢が重複しています。")
    return options

def relationship_options(value):
    return choice_list(value, "続柄")

def affiliation_options(value):
    options = choice_list(value, "所属")
    if "ALL" in options:
        raise ValueError("所属に ALL は使えません（日時管理で全所属を表す予約語です）。")
    return tuple(options)

def policy_affiliations(rows):
    """Affiliation choices from policy rows (CSV text or sheet values); default if absent."""
    for key, value, *_ in rows:
        if key == "affiliations":
            return affiliation_options(value)
    return AFF

def affiliation_codes(value):
    result={}
    for item in choice_list(value,"所属コード"):
        name,sep,code=item.rpartition(":")
        if not sep or not name or name!=name.strip(" 　") or not re.fullmatch("[A-Z]",code) or name in result or code in result.values():
            raise ValueError("所属コードは 所属名:大文字1字 を | で区切り、重複しない値にしてください。")
        result[name]=code
    return result

def policy_affiliation_codes(rows):
    values={key:value for key,value,*_ in rows}
    codes=affiliation_codes(values.get("affiliation_codes","従来:M|ユニット:U"))
    if set(policy_affiliations(rows))-codes.keys():
        raise ValueError("すべての所属に予約ID用の affiliation_codes を設定してください。")
    return codes

def visitor_limit(value):
    limit = positive(value)
    if limit > 32767:
        raise ValueError("人数上限がリストの表示可能件数を超えています。")
    return limit

def visitor_policy(rows):
    values = {key:value for key,value,_ in rows}
    return relationship_options(values["relationship_options"]), visitor_limit(values["max_visitors"])

def check_visitors(rows, relation, count):
    options, limit = visitor_policy(rows)
    if relation not in options:
        raise ValueError("現在の選択肢から続柄を選んでください。")
    count = positive(count)
    if count > limit:
        raise ValueError(f"人数は1～{limit}名までです。")
    return count

def validate(i,rows,resident_ids=None,affiliations=AFF):
    ids=set(); sequences=set(); result=[]
    for r in rows:
        a=tuple(encode(3,3,v) if i==2 and r[0]=="booking_end_date" and j==1 and v!="" else encode(i,j,v) for j,v in enumerate(r))
        if not a[0] or a[0] in ids: raise ValueError("ID/キー重複または未入力")
        ids.add(a[0])
        if i==0:
            if not a[1].strip() or a[AFFILIATION_COL] not in affiliations or a[STATUS_COL] not in RESIDENT: raise ValueError("入居者の属性不正")
        elif i==1:
            if a[1] and a[2]: raise ValueError("日付・曜日は排他")
            if a[2] not in ("","MON","TUE","WED","THU","FRI","SAT","SUN"): raise ValueError("曜日不正")
            if not a[3] or not a[4] or a[3]>=a[4]: raise ValueError("時間帯不正")
            if a[5] not in ("ALL",*affiliations) or a[6] not in ("open","slot","closed","capacity"): raise ValueError("所属・ルール不正")
            if (a[6]=="slot" and (a[5]=="ALL" or not a[7])) or (a[6]=="capacity" and (a[5]!="ALL" or not a[7])) or (a[6] not in ("slot","capacity") and a[7]): raise ValueError("定員設定不正")
        elif i==2:
            if a[0]=="min_gap_days":
                if not a[1].isdigit(): raise ValueError("面会間隔不正")
            elif a[0]=="max_future_bookings": positive(a[1])
            elif a[0]=="relationship_options": relationship_options(a[1])
            elif a[0]=="max_visitors": visitor_limit(a[1])
            elif a[0]=="affiliations": affiliation_options(a[1])
            elif a[0]=="affiliation_codes": affiliation_codes(a[1])
            elif a[0]=="end_of_life_ignore_capacity":
                a=(a[0],a[1].lower(),a[2])
                if a[1] not in ("true","false"):raise ValueError("定員免除は true / false")
            elif a[0] in ("max_choice_buttons","max_time_slot_buttons"):
                if not 1<=positive(a[1])<=(12 if a[0]=="max_choice_buttons" else 24):raise ValueError("ボタン数上限")
            elif a[0]=="gap_mode":
                if a[1] not in ("clear_days","date_difference"): raise ValueError("間隔モード不正")
            elif a[0]=="booking_horizon_days":
                if a[1] and (not a[1].isdigit() or int(a[1])>2958465): raise ValueError("予約可能日数不正")
            elif a[0]=="booking_end_date":
                if a[1] and date.fromisoformat(a[1]).isoformat()!=a[1]:raise ValueError("予約可能最終日不正")
            else: raise ValueError("設定キー不正")
        else:
            if not all(a[j] for j in (1,2,3,4,5,6,7,8,9)) or a[4]>=a[5] or a[9] not in VISIT: raise ValueError("予約データ不正")
            if a[0][:12]!=visit_minute(r[3],r[4]): raise ValueError("予約IDの日時不一致")
            if a[0][:14] in sequences: raise ValueError("同時刻の予約識別子重複")
            sequences.add(a[0][:14])
            if a[10]==a[0]: raise ValueError("変更元IDが自身を参照しています")
            if resident_ids is not None and a[1] not in resident_ids: raise ValueError("入居者ID不明")
        result.append(a)
    if i==2 and len(ids-set(OPTIONAL_POLICY_KEYS))!=REQUIRED_POLICY_COUNT: raise ValueError("visit_policy.csv の設定は7件必要です。sample_data の設定キーと照合してください。")
    if i==1:
        limits=[r for r in result if r[6]=="capacity"]
        for idx,left in enumerate(limits):
            for right in limits[idx+1:]:
                if left[1:3]==right[1:3] and left[3]<right[4] and right[3]<left[4]:
                    raise ValueError("共通定員の同一優先順位で時間帯が重複しています")
    if i==2: policy_affiliation_codes(rows)
    return result

def validated(i,rows):
    return validate(i,rows,{str(positive(r[0])) for r in raw_rows(0)} if i==3 else None,
                    policy_affiliations(raw_rows(2)) if i in (0,1) else AFF)

def put(i,rows):
    width=len(HEADERS[i])
    range_db(i).setDataArray(tuple(rows)+tuple(("",)*width for _ in range(LIMITS[i]-len(rows))))

def calc(): doc().calculate()

@contextmanager
def batch_search():
    document=doc()
    auto=document.isAutomaticCalculationEnabled()
    document.lockControllers()
    try:
        if auto:document.enableAutomaticCalculation(False)
        yield
    finally:
        try:
            if auto:document.enableAutomaticCalculation(True)
        finally:document.unlockControllers()


_lock_depth=0
_baseline=None
LOCK_OWNER="owner.txt"

def lock_owner_text():
    import getpass,socket
    try:user=getpass.getuser()
    except Exception:user="不明"
    return f"{socket.gethostname()} / {user} / {datetime.now():%Y-%m-%d %H:%M:%S}"

def lock_busy_message(lock):
    try:owner=(lock/LOCK_OWNER).read_text(encoding="utf-8-sig").strip()
    except OSError:owner=""
    detail=f"（使用中: {owner}）" if owner else ""
    return "DBが使用中です"+detail+"。しばらく待って再度操作してください。続く場合は、その端末が操作中でないことを確認してから管理者がロックを確認してください。"

@contextmanager
def db_lock():
    global _lock_depth
    lock=db_path(0).parent/".visit-write-lock"
    outer=_lock_depth==0
    if outer:
        try:lock.mkdir()
        except FileExistsError:raise ValueError(lock_busy_message(lock))
        try:(lock/LOCK_OWNER).write_text(lock_owner_text(),encoding="utf-8")
        except OSError as exc:print("Lock owner note warning:",exc)
    _lock_depth+=1
    try:yield
    finally:
        _lock_depth-=1
        if outer:
            try:
                (lock/LOCK_OWNER).unlink(missing_ok=True)
                lock.rmdir()
            except OSError as exc:print("DBロック解除失敗:",exc)

class DbConflict(ValueError):
    """Another UI saved the CSVs after this one loaded them."""

def fingerprint():
    return tuple(db_path(i).read_bytes() for i in range(4))

def write(i):
    global _baseline
    with db_lock():
        if _baseline is None or fingerprint()!=_baseline:
            raise DbConflict("DBが他で変更されました。再読込してから操作してください。")
        committed=_write_locked(i)
        _baseline=tuple(committed if j==i else data for j,data in enumerate(_baseline))
        backup_if_stale()
        refresh_calendar_notes()

def _write_locked(i):
    guard()
    rng=range_db(i)
    # Data sheets are protected in the distributed file; prevent formulas being saved as data.
    formulas=rng.queryContentCells(16) # com.sun.star.sheet.CellFlags.FORMULA
    if formulas.getRangeAddresses(): raise ValueError("DBに数式を記録できません。")
    rows=validated(i,raw_rows(i)); p=db_path(i)
    backup=p.parent/"backup"; backup.mkdir(exist_ok=True)
    shutil.copy2(p,backup/(p.name+"."+datetime.now().strftime("%Y%m%d_%H%M%S_%f")+".bak"))
    try:prune_generations(backup,p.name,date.today())
    except OSError as exc:print("Backup generation retention warning:",exc)
    fd,tmp=tempfile.mkstemp(prefix=p.name+".",suffix=".tmp",dir=p.parent)
    try:
        with os.fdopen(fd,"w",encoding="utf-8-sig",newline="") as f:
            w=csv.writer(f);w.writerow(HEADERS[i]);w.writerows(rows)
            f.flush();os.fsync(f.fileno())
        committed=Path(tmp).read_bytes()
        os.replace(tmp,p)
        return committed
    finally:
        if os.path.exists(tmp): os.remove(tmp)


# Emergency export: only persisted, validated CSVs; never copy the live UI.
def persisted_rows():
    rows=[read_rows(i) for i in range(4)]
    ids={str(positive(r[0])) for r in rows[0]}
    affiliations=policy_affiliations(rows[2])
    for i,r in enumerate(rows):validate(i,r,ids if i==3 else None,affiliations)
    return rows

def month_end(day):
    import calendar
    y,m=day.year+(day.month==12),day.month%12+1
    return date(y,m,min(day.day,calendar.monthrange(y,m)[1]))

def emergency_tables(rows, now):
    today=now.date(); start=date_serial(today); end=date_serial(month_end(today))
    people={r[0]:r for r in rows[0]}
    visits=sorted(rows[3],key=lambda r:r[0])
    last={}
    for r in visits:
        if r[9]=="実施済み" and r[3]<=start:last[r[1]]=max(last.get(r[1],0),r[3])
    stamp="出力日時: "+now.strftime("%Y-%m-%d %H:%M:%S")
    days={}
    future=[]
    for r in visits:
        if r[9] not in ("予約済み","実施済み") or (r[3]<start and r[9]!="予約済み"):continue
        name=people[r[1]][1]
        if r[9]=="予約済み" or r[3]<end:
            future.append((r[0],r[3],r[4],r[5],name,r[6],r[7],r[8],display_status(r,now)))
        if start<=r[3]<end:
            days.setdefault(int(r[3]),[]).append(f"{fmt_time(r[4])}–{fmt_time(r[5])} {name} / {r[6]}"+("（済）" if r[9]=="実施済み" else "（未確定）" if display_status(r,now)=="実績未確定" else ""))
    cal=[("面会予約カレンダー",), (stamp,), ("期間: "+today.isoformat()+" ～ "+(month_end(today)-timedelta(days=1)).isoformat(),), ("月","火","水","木","金","土","日")]
    monday=start-today.weekday()
    for week in range(6):
        dates=[monday+week*7+j for j in range(7)]
        if dates[0]>=end:break
        cal.append(tuple((EPOCH+timedelta(days=d)).isoformat() if start<=d<end else "" for d in dates))
        count=max(1,max((len(days.get(d,())) for d in dates),default=0))
        for i in range(count):cal.append(tuple(days[d][i] if i<len(days.get(d,())) else "" for d in dates))
        cal.append(("",)*7)
    return [
        ("月間カレンダー",cal,[4300]*7),
        ("全予約一覧",[("全未来予約・期間内実施済み・過去未確定",),(stamp,),("予約ID","日付","開始","終了","氏名","所属","続柄","人数","状態")]+future,[3500,3300,2000,2000,4300,2600,2600,1600,2600]),
        ("入居者一覧",[("入居者一覧",),(stamp,),("ID","氏名","所属","状態","最終面会日")]+[(r[0],r[1],r[AFFILIATION_COL],r[STATUS_COL],last.get(r[0],"")) for r in rows[0]],[1800,4300,2600,2600,3300]),
        ("緊急時の操作手順",[("緊急時の操作手順",),(stamp,),("これは閲覧用の記録です。正本は db 内のCSVです。",),("出力日時を確認。古い場合は最新のCSVと照合してください。",),("新規・変更は仮受付とし、受付日時・氏名・希望日時・連絡先を別紙に記録。",),("実績・取消も別紙に記録し、復旧後に正式DBへ照合・反映。",),("このファイルの編集内容はDBに反映されません。",)],[21000])
    ]

def property_value(name,value):
    p=uno.createUnoStruct("com.sun.star.beans.PropertyValue");p.Name=name;p.Value=value;return p

def export_emergency(rows, target, now):
    desktop=XSCRIPTCONTEXT.getDesktop()
    out=desktop.loadComponentFromURL("private:factory/scalc","_blank",0,(property_value("Hidden",True),))
    if out is None:raise RuntimeError("バックアップ用ワークブックを開けません")
    try:
        tables=emergency_tables(rows,now)
        for n,(name,values,widths) in enumerate(tables):
            if n==0:s=out.Sheets.getByIndex(0);s.Name=name
            else:
                out.Sheets.insertNewByName(name,n);s=out.Sheets.getByName(name)
            width=len(widths)
            data=tuple(tuple(r)+("",)*(width-len(r)) for r in values)
            area=s.getCellRangeByPosition(0,0,width-1,len(data)-1)
            area.setDataArray(data);area.CharHeight=11
            for j,w in enumerate(widths):s.Columns.getByIndex(j).Width=w
            s.getCellRangeByPosition(0,0,width-1,0).CharWeight=150
            header=3 if n==0 else 2
            if n<3:
                h=s.getCellRangeByPosition(0,header,width-1,header)
                h.CellBackColor=0x254A59;h.CharColor=0xFFFFFF;h.CharWeight=150
            if n==0:
                area.IsTextWrapped=True
                s.Rows.getByIndex(0).Height=700
                for i in range(4,len(data)):s.Rows.getByIndex(i).Height=950
            formats=out.NumberFormats
            for col,formatstr in ([(1,"YYYY-MM-DD"),(2,"HH:MM"),(3,"HH:MM")] if n==1 else [(4,"YYYY-MM-DD")] if n==2 else []):
                locale=uno.createUnoStruct("com.sun.star.lang.Locale")
                key=formats.queryKey(formatstr,locale,True)
                if key<0:key=formats.addNew(formatstr,locale)
                if len(data)>3:s.getCellRangeByPosition(col,3,col,len(data)-1).NumberFormat=key
            s.setPrintAreas((area.getRangeAddress(),))
        out.storeAsURL(uno.systemPathToFileUrl(str(target)),(property_value("FilterName","Calc MS Excel 2007 XML"),property_value("Overwrite",True)))
    finally:out.close(True)

# CSV generations in db/backup: keep everything from the last 90 days, then the newest per month.
GENERATION_DAYS=90
# The value-only XLSX is rebuilt on save at most this often; close, load and the button always rebuild.
BACKUP_INTERVAL=timedelta(minutes=15)
_last_backup=None
_backup_pending=False

def prune_generations(folder, csv_name, today):
    """Delete old .bak copies of one CSV. Never touches other files."""
    keep_after=(today-timedelta(days=GENERATION_DAYS)).strftime("%Y%m%d")
    monthly={}
    for path in folder.iterdir():
        stamp=path.name[len(csv_name)+1:len(csv_name)+9]
        if not path.is_file() or not path.name.startswith(csv_name+".") or ".bak" not in path.name or not stamp.isdigit() or len(stamp)!=8:
            continue
        if stamp>=keep_after:continue
        monthly.setdefault(stamp[:6],[]).append(path)
    for paths in monthly.values():
        paths.sort(key=lambda p:p.name)
        for old in paths[:-1]:old.unlink()

def show_backup_status(status):
    try:
        form=sheet(7).DrawPage.Forms.getByName("VisitControls")
        form.getByName("manual_backup").Label="バックアップ（"+status+"）"
    except Exception as exc:
        print("Backup status warning:",exc)

def backup_if_stale():
    global _backup_pending
    if _last_backup is not None and datetime.now()-_last_backup<BACKUP_INTERVAL:
        _backup_pending=True
        show_backup_status(f"{_last_backup:%m/%d %H:%M} 未反映")
        return
    backup_now()

def backup_now():
    try:
        if doc().isReadonly() or cell(0,"B3").String!="READY":return
        with db_lock():_backup_locked()
    except Exception as exc:
        try:
            show_backup_status("更新失敗")
            notify("バックアップ更新失敗。直前のCSV保存結果とは別です: "+str(exc),True)
        except Exception as warning:print("Backup warning:",exc,warning)

def _backup_locked():
        rows=persisted_rows();now=datetime.now()
        root=db_path(0).parent.parent/"backup";root.mkdir(exist_ok=True)
        daily=root/"daily"/now.strftime("%Y%m%d_%H%M%S_%f")
        daily.mkdir(parents=True)
        for i in range(4):shutil.copy2(db_path(i),daily/db_path(i).name)
        fd,tmp=tempfile.mkstemp(prefix=".calendar-",suffix=".xlsx",dir=root);os.close(fd)
        try:
            export_emergency(rows,Path(tmp),now)
            import zipfile
            with zipfile.ZipFile(tmp) as z:
                if z.testzip() or "xl/workbook.xml" not in z.namelist():raise ValueError("XLSX検証失敗")
            shutil.copy2(tmp,daily/"面会予定.xlsx")
            os.replace(tmp,root/"面会予定_最新.xlsx")
        finally:
            if os.path.exists(tmp):os.remove(tmp)
        # Retain the latest successful snapshot for each of the last 30 days.
        # Incomplete folders (no XLSX) are kept for inspection for 30 days, then removed.
        seen=set();oldest=(now.date()-timedelta(days=29)).strftime("%Y%m%d")
        for p in sorted((root/"daily").iterdir(),reverse=True):
            if not p.is_dir() or p.is_symlink() or len(p.name.split("_"))!=3 or not all(t.isdigit() for t in p.name.split("_")) or len(p.name[:8])!=8:continue
            day=p.name[:8]
            if not (p/"面会予定.xlsx").is_file():
                if day<oldest:shutil.rmtree(p)
                continue
            if day in seen or day<oldest:shutil.rmtree(p)
            else:seen.add(day)
        global _last_backup,_backup_pending
        _last_backup=now;_backup_pending=False
        show_backup_status("最終 "+now.strftime("%m/%d %H:%M"))


def set_window_layout(visible):
    # XLayoutManager belongs to this document frame, not the Calc profile.
    try:
        doc().CurrentController.Frame.LayoutManager.setVisible(visible)
    except Exception as exc:
        print("Window layout warning:",exc)

def toggle_compact_view(*args):
    layout=doc().CurrentController.Frame.LayoutManager
    set_window_layout(not layout.isVisible())

def close_app(*args):
    backup_now()

def ensure_saved():
    for i in range(4):
        if validated(i,raw_rows(i))!=validated(i,read_rows(i)):
            raise ValueError("未保存のDB編集があります: "+NAMES[i])

def unprotect_all():
    for i in range(len(SHEET_NAMES)):
        if sheet(i).isProtected(): sheet(i).unprotect("")

def protect_all():
    for i in range(len(SHEET_NAMES)):
        if not sheet(i).isProtected(): sheet(i).protect("")

def notify(message,error=False):
    try:
        win=doc().CurrentController.Frame.ContainerWindow
        toolkit=win.getToolkit()
        box=toolkit.createMessageBox(win,uno.Enum("com.sun.star.awt.MessageBoxType","ERRORBOX" if error else "INFOBOX"),1,"面会管理",str(message))
        box.execute()
    except Exception:
        print(message)

def confirm(message):
    win=doc().CurrentController.Frame.ContainerWindow
    toolkit=win.getToolkit()
    buttons=uno.getConstantByName("com.sun.star.awt.MessageBoxButtons.BUTTONS_YES_NO") | uno.getConstantByName("com.sun.star.awt.MessageBoxButtons.DEFAULT_BUTTON_NO")
    box=toolkit.createMessageBox(win,uno.Enum("com.sun.star.awt.MessageBoxType","QUERYBOX"),buttons,"面会管理",str(message))
    return box.execute()==uno.getConstantByName("com.sun.star.awt.MessageBoxResults.YES")

# The spreadsheet owns all decision flags; this mapping only controls layout.
UI_GROUPS=(("V5",6,7),("V6",8,11),("V7",13,15),("V11",16,16),("V8",17,18),("V7",19,19),("V9",20,22),("V10",23,23))
UI_BUTTONS={"calendar_view":("V5","E6:F6"),"cancel_visit":("V6","D11:F11"),"start_change":("V6","B11:C11"),"register_visit":("V10","A110:D110")}

QUICK_CHOICES={"choose_first":"A24:C24","choose_second":"D24:F24",
               "choose_third":"A25:C25","choose_fourth":"D25:F25"}

CHOICE_LAYOUT={"slot":(29,24,"W","SLOT"),"relation":(99,12,"T","H10"),"visitors":(105,12,"U","J10")}

def choice_address(kind,index):
    first=CHOICE_LAYOUT[kind][0]
    row=first+index//3
    col=index%3*2
    return f"{chr(65+col)}{row}:{chr(66+col)}{row}"

def choice_config():
    policy={k:v for k,v,*_ in raw_rows(2)}
    slots=[r[0] for r in cell(7,"W40:W239").getDataArray() if r[0]]
    relations,visitors=visitor_policy(raw_rows(2))
    return {"slot":(len(slots),int(policy.get("max_time_slot_buttons",24))),
            "relation":(len(relations),int(policy.get("max_choice_buttons",8))),
            "visitors":(visitors,int(policy.get("max_choice_buttons",8)))}

def update_choice_rows(s,flags,config):
    rows=s.Rows
    for kind,(first,physical,_,_) in CHOICE_LAYOUT.items():
        count,limit=config[kind]
        active=flags["V11"] if kind=="slot" else flags["V7"] and count<=limit
        height=67 if kind=="slot" else 4
        for i in range(height):
            line=rows.getByIndex(first+i-1)
            shown=active and i*3<count
            if line.IsVisible!=shown:line.IsVisible=shown
        if kind!="slot":rows.getByIndex(first-2).IsVisible=bool(active)
    for r in (96,97,103):rows.getByIndex(r-1).IsVisible=False

def name_choices():
    if not input_cell("B4").String or cell(0,"L6").Value or cell(0,"D4").Value<2:
        return {}
    return {key:cell(7,f"M{17+i}").String for i,key in enumerate(QUICK_CHOICES)
            if i<cell(0,"D4").Value}

def place_reception_button(shape, rng, shown=True):
    # UNO dimensions are hundredths of a millimetre. Leave ~2 pt on each edge.
    pos, size = rng.Position, rng.Size
    if shown:
        pos.X += 70
        pos.Y += 70
        size.Width = max(1, size.Width - 140)
        size.Height = max(1, size.Height - 140)
    else:
        size.Width = size.Height = 1
    shape.Size = size
    shape.Position = pos

def refresh_ui():
    calc()
    s=sheet(7)
    flags={flag:cell(7,flag).Value==1 for flag,_,_ in UI_GROUPS}
    if flags["V6"] and cell(0,"B7").Value+cell(0,"F7").Value==1 and not input_cell("B13").String:
        input_cell("B13").String=cell(7,"N40").String
    changing=bool(cell(7,RECEPTION["ChangeIdCell"]).String)
    candidates={} if flags["V5"] else name_choices()
    s.Rows.getByIndex(4).IsVisible=not flags["V5"] and (not candidates or cell(0,"D4").Value>4)
    for idx,shown in ((23,len(candidates)>0),(24,len(candidates)>2)):
        line=s.Rows.getByIndex(idx)
        if line.IsVisible!=shown:line.IsVisible=shown
    s.Rows.getByIndex(26).IsVisible=flags["V11"]
    config=choice_config() if cell(0,"B3").String=="READY" else {kind:(0,0) for kind in CHOICE_LAYOUT}
    update_choice_rows(s,flags,config)
    s.Rows.getByIndex(108).IsVisible=False
    s.Rows.getByIndex(109).IsVisible=flags["V7"] or changing
    s.getCellRangeByName("A111:F228").Rows.IsVisible=False
    for flag,first,last in UI_GROUPS:
        for row in range(first-1,last):
            obj=s.Rows.getByIndex(row)
            visible=flags[flag]
            if row==6:visible=visible and not (flags["V6"] or flags["V7"])
            if row in (8,10):visible=visible and not changing
            if row==9:visible=changing
            if row in (18,21,22):visible=False
            if row in (15,19,20):
                kind={15:"slot",19:"relation",20:"visitors"}[row]
                count,limit=config[kind]
                visible=(flags["V11"] if kind=="slot" else flags["V7"]) and count>limit
            if obj.IsVisible!=visible:obj.IsVisible=visible
    # Calc form controls may not automatically follow hidden rows. Position
    # visible controls using their current cell bounds; collapse and disable
    # controls on hidden rows instead of leaving floating clickable buttons.
    page=s.DrawPage
    for i in range(page.Count):
        shape=page.getByIndex(i)
        model=getattr(shape,"Control",None)
        if model is None:continue
        if model.Name in QUICK_CHOICES:
            addr=QUICK_CHOICES[model.Name]
            model.Label=candidates.get(model.Name,"")
            shown=bool(model.Label)
        elif model.Name.startswith("choice_"):
            _,kind,i=model.Name.split("_")
            index=int(i);addr=choice_address(kind,index)
            count,limit=config[kind]
            shown=(flags["V11"] if kind=="slot" else flags["V7"]) and index<count<=limit
            if kind=="slot":shown=shown and cell(0,f"E{40+index}").String=="可能"
            model.Label=cell(7,addr.split(":")[0]).String if shown else ""
            selected=model.Label.startswith("✓ ")
            for prop,value in (("FontWeight",150.0 if selected else 100.0),("TextColor",0x1557A0 if selected else 0x222222),("BackgroundColor",0xC6E4FF if selected else (0xD9F0DC if kind=="slot" else 0xEEEEEE))):
                try:model.setPropertyValue(prop,value)
                except Exception:pass
        elif model.Name in UI_BUTTONS:
            flag,addr=UI_BUTTONS[model.Name];shown=flags[flag]
        else:continue
        if model.Name=="register_visit":
            model.Label="変更を確定" if changing else "予約を確定"
            addr="A110:D110"
        if model.Name=="cancel_visit":shown=shown and not changing
        if model.Name=="start_change":
            model.Label="変更をやめる" if changing else "予約を変更"
            if changing:addr="E110:F110";shown=True
            else:shown=shown and cell(0,"B7").Value>0
        rng=s.getCellRangeByName(addr)
        model.Enabled=shown and (model.Name!="register_visit" or flags["V10"])
        try:
            props=shape.getPropertySetInfo()
            if props.hasPropertyByName("Visible"):shape.setPropertyValue("Visible",shown)
            model_props=model.getPropertySetInfo()
            if model_props.hasPropertyByName("EnableVisible"):model.setPropertyValue("EnableVisible",shown)
            place_reception_button(shape, rng, shown)
        except Exception as exc:print("Button layout warning:",model.Name,exc)
    snapshot=cell(7,"V12");date_value=input_cell("B10").Value
    if snapshot.Value!=date_value:snapshot.Value=date_value

_busy=False
def action(fn):
    @wraps(fn)
    def wrapped(*args):
        global _busy
        if _busy:return
        _busy=True
        try:
            unprotect_all()
            fn(*args)
        except DbConflict as exc:
            try:offer_reload_after_conflict(exc)
            except Exception as again:notify(str(again),True)
        except Exception as exc:
            notify(str(exc),True)
        finally:
            try:
                try:refresh_ui()
                except Exception as exc:print("UI refresh warning:",exc)
                protect_all()
            finally:_busy=False
    return wrapped

DRAFT_CELLS=("VisitDateCell","SlotCell","StartCell","EndCell","RelationCell","VisitorsCell")

def offer_reload_after_conflict(exc):
    """Another UI saved first: reload the CSVs and keep the reception input."""
    editing=doc().CurrentController.ActiveSheet.Name in SHEET_NAMES[1:4]
    if editing:
        notify(str(exc)+"\n編集中のシートは保存されていません。内容を控えてから「DB再読込」を押してください。",True)
        return
    if not confirm("他の端末でDBが更新されました。最新の内容を読み込み直しますか？\n受付で入力中の氏名・希望日時・続柄・人数は残します。予約変更中だった場合は、もう一度「予約を変更」から操作してください。"):
        return
    name=input_cell("B4").String
    draft={key:(cell(7,RECEPTION[key]).String,cell(7,RECEPTION[key]).Value,cell(7,RECEPTION[key]).getType().value) for key in DRAFT_CELLS}
    load_core()
    if not name:return
    input_cell("B4").String=name
    reset_name_input()
    for key,(text_value,number,kind) in draft.items():
        target=cell(7,RECEPTION[key])
        if kind=="VALUE":target.Value=number
        elif kind=="TEXT":target.String=text_value
    calc()
    refresh_next()
    notify("最新の内容を読み込みました。判定を確認してから、もう一度確定してください。")

def configure_visitor_lists(rows):
    options, limit = visitor_policy(rows)
    for key, column, choices in (("H10","T",options), ("J10","U",range(1,limit+1))):
        cell(7, f"{column}40:{column}{max(239,39+len(choices))}").clearContents(23)
        end = 39 + len(choices)
        cell(7, f"{column}40:{column}{end}").setDataArray(tuple((v,) for v in choices))
        target = input_cell(key)
        rule = target.Validation
        rule.Type = uno.Enum("com.sun.star.sheet.ValidationType","LIST")
        rule.setFormula1(f"${column}$40:${column}${end}")
        rule.ShowList = 1
        rule.ShowErrorMessage = True
        rule.ErrorAlertStyle = uno.Enum("com.sun.star.sheet.ValidationAlertStyle","STOP")
        rule.ErrorMessage = "現在のリストから選んでください。"
        target.Validation = rule

def configure_affiliation_lists(affiliations):
    """Drop-downs on the resident and time sheets follow the policy's affiliations."""
    for n,span,choices in ((1,"E8:E507",affiliations),(2,"F8:F207",("ALL",*affiliations))):
        target=cell(n,span)
        rule=target.Validation
        rule.Type=uno.Enum("com.sun.star.sheet.ValidationType","LIST")
        rule.setFormula1(";".join('"'+c.replace('"','""')+'"' for c in choices))
        rule.ShowList=1
        rule.ShowErrorMessage=True
        rule.ErrorAlertStyle=uno.Enum("com.sun.star.sheet.ValidationAlertStyle","STOP")
        rule.ErrorMessage="制約設定の所属（affiliations）から選んでください。"
        target.Validation=rule

def policy_lists():
    ranges={"min_gap_days":"$E$8:$E$38","gap_mode":"$F$8:$F$9","max_future_bookings":"$G$8:$G$17"}
    for row in range(8,21):
        key=cell(3,f"A{row}").String
        r=cell(3,f"B{row}");v=r.Validation
        v.Type=uno.Enum("com.sun.star.sheet.ValidationType","LIST" if key in ranges else "ANY")
        if key in ranges:
            v.setFormula1(ranges[key])
            v.ShowList=1
            v.ShowErrorMessage=key=="gap_mode"
            v.ErrorAlertStyle=uno.Enum("com.sun.star.sheet.ValidationAlertStyle","STOP")
            v.ErrorMessage="リストから選択してください。"
        r.Validation=v
        locale=uno.createUnoStruct("com.sun.star.lang.Locale")
        formats=doc().NumberFormats
        # "General" is localized in Calc. Do not parse it as a custom format.
        # Obtain the built-in standard format directly; only the ISO date
        # needs a custom code, parsed explicitly with an English locale.
        if key=="booking_end_date":
            locale.Language="en";locale.Country="US"
            fmt="YYYY-MM-DD"
            code=formats.queryKey(fmt,locale,True)
            if code<0:code=formats.addNew(fmt,locale)
        else:
            code=formats.getStandardIndex(locale)
        r.NumberFormat=code

def load_core():
    global _baseline
    _baseline=None
    _today_touched.clear()
    cell(5,"B3").Formula="=TODAY()"
    clear_change()
    cell(0,"B3").String="LOADING"
    cell(0,"L4").String="";cell(0,"M4").String="";cell(0,"N4").String="";input_cell("B13").String="";input_cell("B4").String="";cell(0,"O4").String="";clear_draft();input_cell("B10").String="";clear_next()
    try:
        with db_lock():
            allrows=[read_rows(i) for i in range(4)]
            _baseline=fingerprint()
        affiliations=policy_affiliations(allrows[2])
        for i,rows in enumerate(allrows):
            validate(i,rows,{str(positive(r[0])) for r in allrows[0]} if i==3 else None,affiliations)
        for i,rows in enumerate(allrows): put(i,rows)
        configure_visitor_lists(allrows[2])
        configure_affiliation_lists(affiliations)
        try:policy_lists()
        except Exception as exc: print("Policy list warning:",exc)
        cell(0,"B3").String="READY"
        calc()
        refresh_name_list()
        refresh_next()
        backup_now()
        refresh_calendar_notes()
    except Exception:
        _baseline=None
        cell(0,"B3").String="ERROR"
        raise

def use_transient_document(document):
    # Calc asks about unsaved changes before the OnPrepareUnload backup.
    # Keep the view editable, but do not mark this ODS dirty during the session.
    document.setModified(False)
    document.disableSetModified()

@action
def open_app(*args):
    use_transient_document(doc())
    set_window_layout(False)
    guide()
    load_core()
    guide()

@action
def load_all(*args):
    load_core()

@action
def save_current(*args):
    i=SHEET_NAMES.index(doc().CurrentController.ActiveSheet.Name)-1
    if i not in (0,1,2): raise ValueError("編集用DBシートを選択してください。")
    if i in (0,1,2):
        if i==0:
            ids={r[0] for r in raw_rows(0)}
            if any(r[1] not in ids for r in raw_rows(3)):raise ValueError("予約履歴のある入居者IDを削除できません。")
        if i==2:
            # Existing residents and time rules must still use a listed affiliation.
            affiliations=policy_affiliations(raw_rows(2))
            for j,label in ((0,"入居者管理"),(1,"日時管理")):
                try:validate(j,raw_rows(j),affiliations=affiliations)
                except ValueError as exc:raise ValueError(f"{label}に新しい所属一覧にない値があります: {exc}") from exc
        warnings=change_warnings(i,raw_rows(i),raw_rows(0),raw_rows(3))
        if warnings and not confirm("既存予約への影響を確認してください:\n"+"\n".join(warnings[:10])+"\n保存しますか？"):return
    write(i)
    if i==2:
        configure_visitor_lists(raw_rows(2))
        configure_affiliation_lists(policy_affiliations(raw_rows(2)))
    if i==0:
        input_cell("B4").String="";reset_name_input()
    else:refresh_next()
    notify("DB保存完了")

@action
def add_current(*args):
    guard()
    i=SHEET_NAMES.index(doc().CurrentController.ActiveSheet.Name)-1
    if i not in (0,1): raise ValueError("入居者または日時DBを選択してください。")
    rows=raw_rows(i)
    if len(rows)>=LIMITS[i]: raise ValueError("行数上限")
    next_id=max((positive(r[0]) for r in rows),default=0)+1
    new=[next_id]+[""]*(len(HEADERS[i])-1)
    if i==0: new[STATUS_COL]="通常"
    put(i,rows+[tuple(new)])
    doc().CurrentController.select(sheet(i+1).getCellByPosition(1,7+len(rows)))

@action
def register_visit(*args):
    guard();ensure_saved();calc();guard_selection()
    if cell(0,"B11").String not in ("可能","可能（看取り）"): raise ValueError("予約不可: "+cell(0,"B11").String)
    rows=raw_rows(3)
    change_id=cell(7,RECEPTION["ChangeIdCell"]).String
    if change_id:
        old=next((r for r in rows if r[0]==change_id and r[1]==cell(0,"L6").Value and r[9]=="予約済み"),None)
        if old is None or old[3]<date_serial(date.today()):raise ValueError("変更元予約が無効です。")
    if len(rows)>=LIMITS[3]: raise ValueError("予約行数上限。管理者へ連絡してください。")
    relation=text(cell(0,"H10").String)
    visitors=check_visitors(raw_rows(2),relation,cell(0,"J10").Value)
    code=policy_affiliation_codes(raw_rows(2))[cell(0,"F6").String]
    row=(next_visit_id(rows,cell(0,"B10").Value,cell(0,"D10").Value,code),positive(cell(0,"L6").Value),text(cell(0,"D6").String),
         cell(0,"B10").Value,cell(0,"D10").Value,cell(0,"F10").Value,cell(0,"F6").String,
         relation,visitors,"予約済み",change_id or "","")
    before=cell(7,"X6").String if change_id else "新規予約"
    if not confirm(f"{before}\n{row[2]} {(EPOCH+timedelta(days=row[3])):%Y/%m/%d} {fmt_time(row[4])}～{fmt_time(row[5])} {relation} {row[8]}名\n確定しますか？"):return
    updated=[r[:9]+("取消",)+r[10:] if change_id and r[0]==change_id else r for r in rows]+[row]
    commit_visit_rows(rows,updated)
    clear_change();input_cell("B13").String="";clear_draft();refresh_next();notify("予約変更完了" if change_id else "予約登録完了")

def commit_visit_rows(previous, updated):
    """One transaction boundary for every reservation command."""
    try:
        put(3,updated);write(3)
    except Exception:
        put(3,previous);raise

def status_transition(record, target, now, correction=False):
    """Persistent status policy: elapsed time never changes the CSV by itself."""
    previous=record[9]
    if previous==target:return False
    if previous=="予約済み":
        allowed=("取消","実施済み","来訪なし") if not correction else ("実施済み","来訪なし")
        if target not in allowed:raise ValueError("変更できない予約状態です。")
    elif not (correction and previous in ("実施済み","来訪なし") and target=="予約済み"):
        raise ValueError("変更できない予約状態です。")
    if target!="取消" and record[3]>date_serial(now.date()):
        raise ValueError("未来の面会は実績確定できません。")
    if target=="来訪なし" and record[3]+record[5]>date_serial(now.date())+(now-datetime.combine(now.date(),datetime.min.time())).total_seconds()/86400:
        raise ValueError("予定終了時刻までは来訪なしにできません。")
    return True

def change_visit_status(rid,target,resident=None,correction=False):
    rows=raw_rows(3)
    for pos,r in enumerate(rows):
        if r[0]!=rid:continue
        if resident is not None and positive(r[1])!=resident:
            raise ValueError("対象者・予約状態を確認してください。")
        if not status_transition(r,target,datetime.now(),correction):return False
        if not (correction and r[9]=="予約済み" and target=="実施済み"):
            question="の予約をキャンセルしますか？" if target=="取消" else f"を {target} に変更しますか？"
            if not confirm(f"{r[2]} / {(EPOCH+timedelta(days=r[3])).isoformat()} {fmt_time(r[4])}～{fmt_time(r[5])} {question}"):return False
        stamp=datetime.now().isoformat(timespec="seconds") if target in ("実施済み","来訪なし") else ""
        updated=list(rows)
        updated[pos]=r[:9]+(target,r[10],stamp)
        commit_visit_rows(rows,updated)
        return True
    raise ValueError("予約ID不明")

@action
def cancel_visit(*args):
    guard();ensure_saved();calc();guard_selection()
    if cell(7,RECEPTION["ChangeIdCell"]).String:raise ValueError("先に「変更をやめる」を押してください。")
    rid=visit_id(cell(0,"B13").String);resident=positive(cell(0,"L6").Value)
    if not change_visit_status(rid,"取消",resident):return
    clear_change();input_cell("B13").String="";clear_draft();refresh_next();notify("予約をキャンセルしました。")

def clear_next():
    for a in ("L5","M5","N5","P5","Q5","R5"): cell(0,a).String=""

def set_next(message):
    if cell(0,"L6").Value>0:
        cell(0,"L5").Value=cell(0,"L6").Value
        cell(0,"M5").String=cell(0,"B4").String
        cell(0,"N5").String=message
    calc()

def guard_selection():
    if input_cell("B4").String!=cell(0,"O4").String:
        raise ValueError("氏名欄を再入力してください。")
    if cell(0,"L6").Value<=0:
        raise ValueError("氏名欄のリストから対象者を選択してください。")

def refresh_name_list():
    # The formula list is already filtered by the committed name. Restrict the
    # native drop-down to those rows (and avoid a tail of hundreds of blanks).
    calc()
    n=int(cell(0,"D4").Value) if input_cell("B4").String else len(raw_rows(0))
    try:
        r=input_cell("B4");v=r.Validation
        v.setFormula1(f"$M$17:$M${16+max(1,min(500,n))}")
        v.ShowErrorMessage=False
        r.Validation=v
    except Exception as exc:print("Name list sizing warning:",exc)

def clear_draft():
    for a in ("SLOT","D10","F10","H10","J10"):input_cell(a).String=""

def reset_name_input():
    clear_change()
    # Discard the previous person's draft.
    input_cell("B13").String=""
    clear_draft()
    input_cell("B10").String=""
    cell(0,"O4").String=input_cell("B4").String
    clear_next()
    refresh_name_list()
    if cell(0,"L6").Value>0 and cell(7,"V4").Value==0:
        label=cell(7,"M17").String
        if label:
            input_cell("B4").String=label
            cell(0,"O4").String=label
            refresh_name_list()
    if cell(0,"L6").Value>0 and not cell(0,"L7").String:
        refresh_next()
    elif cell(7,"V8").Value==1:
        input_cell("B10").Value=cell(0,"O40").Value

def choose_name(key):
    with batch_search():
        calc()
        label=name_choices().get(key)
        button=sheet(7).DrawPage.Forms.getByName("VisitControls").getByName(key)
        if not label or label!=button.Label or input_cell("B4").String!=cell(0,"O4").String:
            raise ValueError("候補が変わりました。氏名を再検索してください。")
        input_cell("B4").String=label
        reset_name_input()

@action
def choose_first(*args):choose_name("choose_first")
@action
def choose_second(*args):choose_name("choose_second")
@action
def choose_third(*args):choose_name("choose_third")
@action
def choose_fourth(*args):choose_name("choose_fourth")

def date_serial(d): return (d-EPOCH).days

def fmt_time(t):
    m=round(t*1440)
    return f"{m//60:02d}:{m%60:02d}"

def refresh_next():
    clear_next();calc()
    if cell(0,"L6").Value>0:search_next(False)
    enforce_minimum_date(False)
    if cell(7,"V7").Value==1 and not input_cell("B10").String:
        if cell(0,"P5").Value>0:
            input_cell("B10").Value=cell(0,"P5").Value
        elif cell(0,"H6").String=="看取り" and cell(0,"O40").Value<=cell(0,"U6").Value:
            input_cell("B10").Value=cell(0,"O40").Value
        calc()

def home_changed(*args):
    if _busy or cell(0,"B3").String!="READY":return
    if input_cell("B4").String!=cell(0,"O4").String:
        _name_changed()
    else:
        _input_changed()

@action
def _name_changed(*args):
    with batch_search():reset_name_input()

@action
def _input_changed(*args):
    if enforce_minimum_date(True):return
    if input_cell("B10").Value!=cell(7,"V12").Value:
        if cell(7,RECEPTION["ChangeIdCell"]).String:
            for key in ("SLOT","D10","F10"):input_cell(key).String=""
        else:clear_draft()

def enforce_minimum_date(show_error):
    """Reject early dates (including pasted dates), keep the date list optional.
    O40 is the same calculated lower bound used by the date drop-down.
    """
    calc()
    if cell(7,"V7").Value!=1:return False
    field=input_cell("B10")
    if not field.String:return False
    minimum=cell(0,"O40").Value
    maximum=cell(0,"U6").Value
    value=field.Value
    if minimum<=value<=maximum and value==int(value):return False
    field.String=""
    clear_draft()
    if show_error:
        notify(f"希望日は {(EPOCH+timedelta(days=int(minimum))).isoformat()} ～ {(EPOCH+timedelta(days=int(maximum))).isoformat()} の範囲で入力してください。",True)
    return True

def search_next(apply):
    clear_next();calc()
    if cell(0,"L6").Value<=0:
        raise ValueError("対象者を選択してください。")
    global_reason=cell(0,"L7").String
    if global_reason:
        set_next(global_reason);return
    original=[input_cell(a).Formula for a in ("B10","SLOT")]
    found=False
    try:
        today=date_serial(date.today())
        earliest=max(today,int(cell(0,"H7").Value))
        for day in range(earliest,min(earliest+30,int(cell(0,"U6").Value)+1)):
            input_cell("B10").Value=day
            calc()
            rows=cell(0,"A40:F239").getDataArray()
            candidates=[(r[1],r[2],i) for i,r in enumerate(rows) if r[0]!="" and r[4]=="可能"]
            if not candidates: continue
            start,end,i=min(candidates)
            input_cell("SLOT").String=cell(7,"W"+str(40+i)).String;calc()
            if cell(0,"B11").String!="可能": continue
            found=True
            for a,v in zip(("P5","Q5","R5"),(day,start,end)):cell(0,a).Value=v
            set_next((EPOCH+timedelta(days=day)).isoformat())
            if apply:input_cell("SLOT").String=""
            return
        set_next("探索範囲（最大30日）に空きなし")
    finally:
        if not found or not apply:
            for a,v in zip(("B10","SLOT"),original):input_cell(a).Formula=v
            calc()

def guide(*args):
    controller = doc().CurrentController
    controller.setActiveSheet(sheet(7))
    # Calc can use the cursor as its split point while the frame is opening.
    # A5 also works when the search guidance row is currently folded.
    if not controller.hasFrozenPanes() or controller.getCount()!=2 or controller.getSplitColumn()!=0:
        controller.freezeAtPosition(0,0)
        controller.select(cell(7,"A5"))
        controller.setFirstVisibleRow(0)
        controller.setFirstVisibleColumn(0)
        controller.freezeAtPosition(0,4)
    controller.select(cell(7,"B4"))
    for index in range(controller.getCount()):
        pane=controller.getByIndex(index)
        pane.setFirstVisibleColumn(0)
        if pane.getFirstVisibleRow()>=4:
            pane.setFirstVisibleRow(4)

@action
def calendar_all(*args):
    clear_change()
    for a in ("L4","M4","N4","O4"):cell(0,a).String=""
    for a in ("B4","B13","SLOT","D10","F10","H10","J10"):input_cell(a).String=""
    clear_next();calc()
    if cell(0,"B3").String=="READY":refresh_name_list()
    calendar_view()

def home(*args): guide()
def people(*args): doc().CurrentController.setActiveSheet(sheet(1))
def schedule(*args): doc().CurrentController.setActiveSheet(sheet(2))
def policy(*args): doc().CurrentController.setActiveSheet(sheet(3))
def reservations(*args): doc().CurrentController.setActiveSheet(sheet(4))

def calendar_note_plan(calendar, reservations):
    """Use exactly the same day/rank key as the calendar formula (not a name).
    Calendar is A7:G54; reservation rows are A:U including pending-only key U.
    """
    by_key={int(r[20]):r for r in reservations if isinstance(r[20],(float,int)) and r[20]>0}
    result={}
    for week in range(6):
        base=week*8
        for col,day in enumerate(calendar[base]):
            if not isinstance(day,(int,float)) or not day:continue
            for rank in range(1,6):
                row=base+1+rank
                record=by_key.get(int(day)*10000+rank)
                if record and calendar[row][col]:
                    result[(col,row+6)]=f"続柄：{record[7]}\n人数：{int(record[8])} 人"
    return result

_calendar_notes_busy=False
def refresh_calendar_notes(*args):
    global _calendar_notes_busy
    if _calendar_notes_busy:return
    _calendar_notes_busy=True
    try:
        s=sheet(5)
        protected=s.isProtected()
        if protected:s.unprotect("")
        try:
            # Replace only notes in booking-cell positions, not unrelated annotations.
            annotations=s.getAnnotations()
            plan={}
            if cell(0,"B3").String=="READY":
                calc()
                plan=calendar_note_plan(s.getCellRangeByName("A7:G54").getDataArray(),
                    sheet(4).getCellRangeByPosition(0,7,20,6+LIMITS[3]).getDataArray())
            for i in range(annotations.getCount()-1,-1,-1):
                note=annotations.getByIndex(i);pos=note.getPosition()
                if 0<=pos.Column<7 and 8<=pos.Row<=52 and 2<=(pos.Row-6)%8<=6:
                    key=(pos.Column,pos.Row)
                    if key in plan and note.getString()==plan[key]:
                        del plan[key]
                    else:annotations.removeByIndex(i)
            for (col,row),message in plan.items():
                address=s.getCellByPosition(col,row).getCellAddress()
                annotations.insertNew(address,message)
        finally:
            if protected:s.protect("")
    except Exception as exc:
        print("Calendar note refresh warning:",exc)
    finally:
        _calendar_notes_busy=False

def calendar_shift(day, delta):
    import calendar
    month=day.year*12+day.month-1+delta
    year,month0=divmod(month,12)
    return date(year,month0+1,min(day.day,calendar.monthrange(year,month0+1)[1]))

def valid_calendar_start(value):
    return value==int(value) and date_serial(date(1900,3,1))<=value<=date_serial(date(9999,11,30))

def set_calendar_start(day):
    value=date_serial(day)
    if not valid_calendar_start(value):raise ValueError("表示開始日が範囲外です。")
    cell(5,"B3").Value=value
    calc();refresh_calendar_notes()

@action
def calendar_previous(*args):
    set_calendar_start(calendar_shift(EPOCH+timedelta(days=int(cell(5,"B3").Value)),-1))

@action
def calendar_next(*args):
    set_calendar_start(calendar_shift(EPOCH+timedelta(days=int(cell(5,"B3").Value)),1))

@action
def calendar_month(*args):
    set_calendar_start(date.today().replace(day=1))

@action
def calendar_today(*args):
    set_calendar_start(date.today())

@action
def calendar_changed(*args):
    if not valid_calendar_start(cell(5,"B3").Value):
        cell(5,"B3").Formula="=TODAY()"
        notify("表示開始日は1900-03-01から9999-11-30の範囲で指定してください。",True)
    calc();refresh_calendar_notes()

def calendar_view(*args):
    refresh_calendar_notes()
    doc().CurrentController.setActiveSheet(sheet(5))

def month_view(*args):
    s=sheet(6)
    count=int(cell(5,"F3").Value)
    doc().CurrentController.setActiveSheet(s)
    try:
        s.setPrintAreas((s.getCellRangeByName(f"A1:H{7+max(0,min(3000,count))}").getRangeAddress(),))
    except Exception as exc:
        notify("印刷範囲の更新に失敗しました。印刷範囲を確認してください: "+str(exc),True)


def display_status(record, now):
    """Same projection as the shared reservation sheet R formula."""
    if record[9]!="予約済み":return record[9]
    current=date_serial(now.date())+(now-datetime.combine(now.date(),datetime.min.time())).total_seconds()/86400
    return "実績未確定" if record[3]+record[5]<=current else "予約済み"

_today_touched=set()

def daily_rows(rows, now, touched=()):
    """Today's live visits plus all past unresolved records, sorted by time."""
    today=date_serial(now.date())
    names={r[0]:r[1] for r in rows[0]}
    return sorted([(r[0],r[3],r[4],r[5],names[r[1]],r[6],r[7],r[8],display_status(r,now),
                    "● 未" if r[9]=="予約済み" else "○ 未",
                    "● 済" if r[9]=="実施済み" else "○ 済" if r[9]=="予約済み" else "—")
                   for r in rows[3] if (r[3]==today and r[9] in ("予約済み","実施済み","来訪なし"))
                   or (r[3]<today and (r[9]=="予約済み" or (r[0] in touched and r[9] in ("実施済み","来訪なし"))))],key=lambda r:r[0])

def daily_summary(data,current):
    today=[r for r in data if r[1]==current]
    previous=sum(r[1]<current and r[8]=="実績未確定" for r in data)
    states=[r[8] for r in today]
    summary=f"本日 {len(today)}組 / 予定 {sum(int(r[7]) for r in today)}名"
    for state,label in [("実施済み","来訪済"),("予約済み","未到着"),("実績未確定","要確認"),("来訪なし","来訪なし")]:
        summary+=f"　{label} {states.count(state)}組"
    return summary,f"前日以前の未確定 {previous}組（一覧の先頭）"

def render_today():
    if cell(0,"B3").String!="READY":raise ValueError("DBを読み込んでください。")
    s=sheet(8)
    data=daily_rows([raw_rows(0),[],[],raw_rows(3)],datetime.now(),_today_touched)
    rng=s.getCellRangeByPosition(0,7,10,6+LIMITS[3]);rng.clearContents(23)
    rng.CharColor=0x202020
    if data:
        s.getCellRangeByPosition(0,7,10,6+len(data)).setDataArray(tuple(data))
        for i,r in enumerate(data,7):
            if r[8] in ("実施済み","実績未確定","来訪なし"):
                s.getCellRangeByPosition(1,i,8,i).CharColor=0xB05A13 if r[8]=="実績未確定" else 0x808080
    current=date_serial(date.today())
    summary, pending = daily_summary(data,current)
    s.getCellRangeByName("A4").String=summary
    s.getCellRangeByName("A6").String=pending
    if doc().CurrentController.ActiveSheet.Name!=s.Name:
        doc().CurrentController.setActiveSheet(s)

@action
def today_view(*args):render_today()

def today_focus(*args):
    if not _busy and cell(0,"B3").String=="READY":
        today_view()


def direct_status(target, row=None):
    guard();ensure_saved()
    controller=doc().CurrentController
    if controller.ActiveSheet.Name!=SHEET_NAMES[8]:raise ValueError("本日の予定を開いてください。")
    if row is None:
        address=controller.getSelection().getRangeAddress()
        if address.StartRow!=address.EndRow:raise ValueError("予約行を1行選択してください。")
        row=address.StartRow
    if row<7 or row>=7+LIMITS[3]:raise ValueError("対象の予約行を選択してください。")
    rid=visit_id(sheet(8).getCellByPosition(0,row).String)
    if change_visit_status(rid,target,correction=True):
        _today_touched.add(rid)
        refresh_next();render_today()

@action
def today_completed(*args):direct_status("実施済み")

@action
def today_pending(*args):direct_status("予約済み")

@action
def today_no_show(*args):direct_status("来訪なし")

@action
def choose_reception(*args):
    guard()
    if not args:return
    model=getattr(args[0],"Source",None)
    model=getattr(model,"Model",model)
    name=getattr(model,"Name","")
    if not name.startswith("choice_"):return
    _,kind,i=name.split("_");i=int(i)
    first,physical,column,key=CHOICE_LAYOUT[kind]
    count,limit=choice_config()[kind]
    if not 0<=i<count<=limit:return
    calc()
    if kind=="slot":
        if cell(7,"V11").Value!=1 or cell(0,f"E{40+i}").String!="可能":return
    elif cell(7,"V7").Value!=1:return
    chosen=cell(7,f"{column}{40+i}")
    if kind=="visitors":input_cell(key).Value=chosen.Value
    else:input_cell(key).String=chosen.String

@action
def today_double_click(*args):
    # Calc supplies the clicked cell/range; never infer a row from a stale selection.
    if not args:return
    target=getattr(args[0],"Source",args[0])
    if hasattr(target,"getCellAddress"):
        address=target.getCellAddress();row,col=address.Row,address.Column
    elif hasattr(target,"getRangeAddress"):
        address=target.getRangeAddress()
        if address.StartRow!=address.EndRow or address.StartColumn!=address.EndColumn:return
        row,col=address.StartRow,address.StartColumn
    else:return
    if row>=7 and col in (9,10):
        direct_status("予約済み" if col==9 else "実施済み",row)


def change_warnings(index, proposed, people, visits):
    future=[r for r in visits if r[9]=="予約済み" and r[3]>=date_serial(date.today())]
    if index==0:
        lookup={r[0]:r for r in proposed}
        return [f"{r[2]}: 状態または所属の変更（予約 {r[0]}）" for r in future
                if r[1] not in lookup or lookup[r[1]][STATUS_COL] not in ("通常","看取り") or lookup[r[1]][AFFILIATION_COL]!=r[6]]
    if index==1:
        # Warn when an existing booking no longer fits one basic slot/open
        # or overlaps a closed rule; preserve records even if settings change.
        result=[]
        for r in future:
            day=EPOCH+timedelta(days=r[3])
            weekday=("MON","TUE","WED","THU","FRI","SAT","SUN")[day.weekday()]
            applicable=[x for x in proposed if (x[1]=="" or x[1]==r[3]) and (x[2]=="" or x[2]==weekday) and x[5] in ("ALL",r[6])]
            person=next((p for p in people if p[0]==r[1]),None)
            if person and person[STATUS_COL]=="看取り":continue
            if not any(x[6]=="open" and x[3]<=r[4] and x[4]>=r[5] for x in applicable) or not any(x[6]=="slot" and x[5]==r[6] and x[3]==r[4] and x[4]==r[5] for x in applicable) or any(x[6]=="closed" and x[3]<r[5] and x[4]>r[4] for x in applicable):
                result.append(f"{r[2]}: 日時制約と競合（予約 {r[0]}）")
        return result
    return ["制約変更は既存予約を自動取消しません。"] if future else []

def clear_change():
    cell(7,RECEPTION["ChangeIdCell"]).String=""
    cell(7,"X6").String=""

@action
def start_change(*args):
    guard();ensure_saved();guard_selection()
    if cell(7,RECEPTION["ChangeIdCell"]).String:
        clear_change();clear_draft();refresh_next();return
    if cell(0,"F7").Value>0 and cell(0,"H6").String!="看取り":
        raise ValueError("過去の面会の実績が未確定です。「本日の予定」で済または来訪なしを記録してから変更してください。")
    rid=visit_id(cell(0,"B13").String)
    old=next((r for r in raw_rows(3) if r[0]==rid and r[1]==cell(0,"L6").Value and r[9]=="予約済み" and r[3]>=date_serial(date.today())),None)
    if old is None:raise ValueError("変更する未来予約を選択してください。")
    cell(7,RECEPTION["ChangeIdCell"]).String=rid
    cell(7,"X6").String=f"変更前 {(EPOCH+timedelta(days=old[3])):%m/%d} {fmt_time(old[4])}～{fmt_time(old[5])} {old[7]} {int(old[8])}名"
    clear_draft()
    input_cell("B10").Value=old[3]
    refresh_next()
    if input_cell("B10").Value==old[3]:
        if cell(0,"H6").String=="看取り":
            input_cell("D10").Value=old[4]
            input_cell("F10").Value=old[5]
        else:
            for i,slot in enumerate(cell(0,"A40:C239").getDataArray(),40):
                if slot[0]!="" and slot[1:3]==old[4:6]:
                    input_cell("SLOT").String=cell(7,"W"+str(i)).String
                    break
    input_cell("H10").String=old[7]
    input_cell("J10").Value=old[8]

@action
def manual_backup(*args):backup_now()

g_exportedScripts=(toggle_compact_view,today_focus,choose_reception,choose_first,choose_second,choose_third,choose_fourth,refresh_calendar_notes,manual_backup,start_change,today_view,today_completed,today_pending,today_no_show,today_double_click,close_app,open_app,guide,calendar_all,home_changed,calendar_previous,calendar_next,calendar_month,calendar_today,calendar_changed,load_all,save_current,add_current,register_visit,cancel_visit,home,people,schedule,policy,reservations,calendar_view,month_view)
