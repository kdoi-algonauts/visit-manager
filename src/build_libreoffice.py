#!/usr/bin/env python3
"""Build the Calc application on a developer PC with LibreOffice + UNO."""
import json, os, re, shutil, subprocess, tempfile, time, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
import uno
from lo_adapter import SHEET_NAMES, QUICK_CHOICES, CHOICE_LAYOUT, choice_address, place_reception_button
ROOT=Path(__file__).resolve().parent.parent
OUT=ROOT/"面会管理.ods"
def prop(k,v):
    p=uno.createUnoStruct("com.sun.star.beans.PropertyValue");p.Name=k;p.Value=v;return p
def uri(fn):
    return "vnd.sun.star.script:lo_adapter.py$"+fn+"?language=Python&location=document"
def report(label, started):
    print(f"{label}: {time.monotonic()-started:.2f}s", flush=True)

def calc_formula(f):
    return re.sub(r"'([^']+)'!",r"'\1'.",f).replace(",",";")

def formula_runs(formulas):
    """Yield contiguous vertical runs; never overwrite gaps or non-formula cells."""
    columns={}
    for addr,f in formulas.items():
        m=re.fullmatch(r"([A-Z]+)([1-9][0-9]*)",addr)
        if not m:raise ValueError("Invalid formula address: "+addr)
        col,row=m.group(1),int(m.group(2))
        converted=calc_formula(f)
        columns.setdefault(col,[]).append((row,converted))
    for col,entries in columns.items():
        start=last=None;values=[]
        for row,f in sorted(entries):
            if last is not None and row!=last+1:
                yield f"{col}{start}:{col}{last}",tuple(values)
                start=None;values=[]
            if start is None:start=row
            values.append((f,));last=row
        if values:yield f"{col}{start}:{col}{last}",tuple(values)

def build(d):
    started=time.monotonic()
    d.lockControllers()
    try:
        d.enableAutomaticCalculation(False)
        configure(d)
        t=time.monotonic()
        d.calculateAll()
        report("Full calculation",t)
    finally:
        try:d.enableAutomaticCalculation(True)
        finally:d.unlockControllers()
    t=time.monotonic()
    d.storeAsURL(uno.systemPathToFileUrl(str(OUT)),(prop("FilterName","calc8"),prop("Overwrite",True)))
    report("Save ODS",t)
    report("Configure + calculate + save",started)

def configure(d):
    if not d.Sheets.hasByName(SHEET_NAMES[8]):d.Sheets.insertNewByName(SHEET_NAMES[8],d.Sheets.Count)
    sh=[d.Sheets.getByName(name) for name in SHEET_NAMES]
    t=time.monotonic();count=runs=0
    for name,fs in json.loads((ROOT/"src/formulas.json").read_text()).items():
        s=d.Sheets.getByName(name)
        for span,data in formula_runs(fs):
            s.getCellRangeByName(span).setFormulaArray(data)
            count+=len(data);runs+=1
    report(f"Set {count} formulas in {runs} batches",t)
    t=time.monotonic()
    for i,span in [(1,"H8:I507"),(2,"J8:K207"),(2,"O8:Q207"),(0,"AA8:AF1447"),(4,"M8:V3007"),(0,"AK8:AK1447"),(0,"AT8:AT1447"),(6,"A8:J3007")]:
        sh[i].getCellRangeByName(span).fillAuto(uno.Enum("com.sun.star.sheet.FillDirection","TO_BOTTOM"),1)
    arrays=json.loads((ROOT/"src/capacity_arrays.json").read_text())
    for span,formula in arrays.items():
        sh[0].getCellRangeByName(span).setArrayFormula(calc_formula(formula))
    for i,span in [(1,"A8:G507"),(2,"A8:I207"),(3,"A8:C20"),(4,"A8:L3007")]:
        sh[i].getCellRangeByName(span).clearContents(23)
    report("Expand formula ranges and clear DB cells",t)
    t=time.monotonic()
    sh[0].getCellRangeByName("B3").String="NOT LOADED"
    for a in "L4 M4 N4 L5 M5 N5 O4 P5 Q5 R5".split(): sh[0].getCellRangeByName(a).String=""
    for a in "B4 B9 B16 B17 B18 B20 B21".split(): sh[7].getCellRangeByName(a).String=""
    sh[7].getCellRangeByName("B15").String=""
    # 32 pt at 1/100 mm resolution; establish all row positions before anchoring.
    grid=sh[7].getCellRangeByName("A1:F228")
    grid.Rows.Height=1129
    grid.VertJustify=uno.Enum("com.sun.star.table.CellVertJustify","CENTER")
    for span in ("A3:F3","E6:F6"):sh[7].getCellRangeByName(span).clearContents(23)
    def button(i,a,label,fn,name=None):
        s=sh[i];page=s.DrawPage;forms=page.Forms
        if not forms.hasByName("VisitControls"):
            forms.insertByName("VisitControls",d.createInstance("com.sun.star.form.component.Form"))
        form=forms.getByName("VisitControls")
        model=d.createInstance("com.sun.star.form.component.CommandButton")
        model.Name=name or fn;model.Label=label
        n=form.Count;form.insertByIndex(n,model)
        shape=d.createInstance("com.sun.star.drawing.ControlShape");shape.Control=model
        rng=s.getCellRangeByName(a)
        if i==7:
            model.FontHeight=10
            model.MultiLine=True
            place_reception_button(shape,rng)
        else:
            shape.Position=rng.Position;shape.Size=rng.Size
        page.add(shape)
        ev=uno.createUnoStruct("com.sun.star.script.ScriptEventDescriptor")
        ev.ListenerType="com.sun.star.awt.XActionListener";ev.EventMethod="actionPerformed"
        ev.ScriptType="Script";ev.ScriptCode=uri(fn)
        form.registerScriptEvent(n,ev)
    today=sh[8]
    today.getCellRangeByName("A2").String="本日の予定・過去未確定"
    today.getCellRangeByName("A2").CharHeight=16
    today.getCellRangeByName("A2").CharWeight=150
    today.getCellRangeByName("A5").String="未・済をダブルクリック。反応しない場合は行を選んで上のボタン。来訪なしは別操作。"
    today.getCellRangeByName("A7:K7").setDataArray((("予約ID","日付","開始","終了","氏名","所属","続柄","人数","状態","未","済"),))
    today.getCellRangeByName("A7:K7").CellBackColor=0x254A59
    today.getCellRangeByName("A7:K7").CharColor=0xFFFFFF
    for j,w in enumerate((3500,3300,2200,2200,4000,2600,2600,1800,2800,1450,1450)):today.Columns.getByIndex(j).Width=w
    for addr,fmt in (("B8:B3007","YYYY-MM-DD"),("C8:D3007","HH:MM")):
        locale=uno.createUnoStruct("com.sun.star.lang.Locale")
        key=d.NumberFormats.queryKey(fmt,locale,True)
        if key<0:key=d.NumberFormats.addNew(fmt,locale)
        today.getCellRangeByName(addr).NumberFormat=key
    button(8,"A3:B3","受付へ","guide")
    button(8,"C3:D3","未に戻す","today_pending")
    button(8,"E3:F3","来訪を確認","today_completed")
    button(8,"G3:I3","来訪なし","today_no_show")
    button(7,"A1:B1","本日の予定","today_view")
    sh[7].getCellRangeByName("C1:D1").merge(True)
    sh[7].getCellRangeByName("C1").Formula="""=IF('氏名検索'.$B$3<>"READY";"DB未読込・登録不可";IF(COUNTIFS('予約管理'.$D$8:$D$3007;"<"&TODAY();'予約管理'.$J$8:$J$3007;"予約済み")>0;"過去未確定あり";""))"""
    for i in (1,2):
        button(i,"B4","新規追加","add_current");button(i,"C4","DB保存","save_current");button(i,"D4","戻る","home")
    sh[3].getCellRangeByName("B4").String=""
    button(3,"C4","DB保存","save_current");button(3,"D4","戻る","home")
    sh[4].getCellRangeByName("B4:C4").clearContents(23)
    button(4,"D4","戻る","home")
    button(5,"F1","今月","calendar_month");button(5,"C1","前月","calendar_previous");button(5,"D1","今日に戻る","calendar_today");button(5,"E1","翌月","calendar_next");button(5,"G3","氏名検索へ","home");button(5,"G4","全件一覧","month_view");button(6,"H3","カレンダーへ","calendar_view")
    for i in range(1,7):button(i,"A1:B1","受付へ","guide")
    for a,l,f in [("A3","全員の月間予定","calendar_all"),("B3","入居者管理","people"),("C3","日時管理","schedule"),("D3","制約設定","policy"),("E3","予約一覧","reservations"),("F3","DB再読込","load_all"),("E6:F6","対象者の予定","calendar_view"),("A110:D110","予約を確定","register_visit"),("D11:F11","予約をキャンセル","cancel_visit")]:button(7,a,l,f)
    for col in (7,8):sh[1].Columns.getByIndex(col).IsVisible=False
    for col in range(6,23):sh[7].Columns.getByIndex(col).IsVisible=False
    for col in range(12,22):sh[4].Columns.getByIndex(col).IsVisible=False
    for col in range(7,21):sh[5].Columns.getByIndex(col).IsVisible=False
    for col in (8,9):sh[6].Columns.getByIndex(col).IsVisible=False
    for i,spans in [(7,"B4:F4 B9:F9 B15:F15 B16:F16 B17:F17 B18:F18 B20:F20 B21:F21"),(1,"B8:G507"),(2,"B8:I207"),(3,"B8:C20"),(5,"B3")]:
        for span in spans.split():
            r=sh[i].getCellRangeByName(span);p=r.CellProtection;p.IsLocked=False;r.CellProtection=p
    for col in range(11,21): sh[0].Columns.getByIndex(col).IsVisible=False
    for col in (11,12,13): sh[2].Columns.getByIndex(col).IsVisible=False
    for col in (4,5,6): sh[3].Columns.getByIndex(col).IsVisible=False
    locale=uno.createUnoStruct("com.sun.star.lang.Locale")
    locale.Language="ja";locale.Country="JP"
    date_format='YYYY/MM/DD"（"NN"）"'
    code=d.NumberFormats.queryKey(date_format,locale,True)
    if code<0:code=d.NumberFormats.addNew(date_format,locale)
    sh[7].getCellRangeByName("B15").NumberFormat=code
    for i,spans in [(7,"B4 B15 B17 B18"),(2,"B8:B207 D8:E207 H8:H207"),(3,"B8 B10")]:
        for span in spans.split():
            rng=sh[i].getCellRangeByName(span);v=rng.Validation;v.ShowErrorMessage=False;rng.Validation=v
    for i,spans in [(7,"B9 B16 B20 B21"),(1,"E8:E507 F8:F507"),(2,"C8:C207 F8:F207 G8:G207")]:
        for span in spans.split():
            rng=sh[i].getCellRangeByName(span);v=rng.Validation
            v.ShowErrorMessage=True;v.ErrorAlertStyle=uno.Enum("com.sun.star.sheet.ValidationAlertStyle","STOP")
            v.ErrorTitle="入力確認";v.ErrorMessage="リストから選択してください。";rng.Validation=v
    for i,name,area,width,height in [(5,"VisitCalendar","A1:G54",42000,29700),(6,"VisitMonthList","A1:H7",29700,21000)]:
        sh[i].setPrintAreas((sh[i].getCellRangeByName(area).getRangeAddress(),))
        try:
            styles=d.StyleFamilies.getByName("PageStyles")
            style=d.createInstance("com.sun.star.style.PageStyle");styles.insertByName(name,style)
            style.IsLandscape=True;style.Width=width;style.Height=height
            style.ScaleToPagesX=1;style.ScaleToPagesY=1 if i==5 else 0
            sh[i].PageStyle=name
        except Exception as exc:print("Warning: print style:",exc)
    sh[6].setTitleRows(sh[6].getCellRangeByName("A7:H7").getRangeAddress())
    sh[6].setPrintTitleRows(True)
    for s in sh:s.protect("")
    uno.invoke(d.Events,"replaceByName",("OnLoad",uno.Any("[]com.sun.star.beans.PropertyValue",(prop("EventType","Script"),prop("Script",uri("open_app"))))))
    try:
        uno.invoke(d.Events,"replaceByName",("OnPrepareUnload",uno.Any("[]com.sun.star.beans.PropertyValue",(prop("EventType","Script"),prop("Script",uri("close_app"))))))
    except Exception as exc:print("Warning: close backup event unavailable; save-time export remains enabled:",exc)
    button(7,"E1:F1","バックアップ出力","manual_backup")
    button(7,"B11:C11","予約を変更","start_change")
    for fn,addr in QUICK_CHOICES.items():button(7,addr,"",fn)
    for kind,(_,count,_,_) in CHOICE_LAYOUT.items():
        for i in range(count):button(7,choice_address(kind,i),"","choose_reception",f"choice_{kind}_{i}")
    for index in (23,24):sh[7].Rows.getByIndex(index).IsVisible=False
    sh[7].getCellRangeByName("X4").String=""
    sh[7].Columns.getByIndex(23).IsVisible=False

    for c in range(24,27):sh[7].Columns.getByIndex(c).IsVisible=False
    sh[2].Columns.getByIndex(14).IsVisible=False
    sh[2].Columns.getByIndex(15).IsVisible=False
    sh[2].Columns.getByIndex(16).IsVisible=False
    sh[7].getCellRangeByName("A26:F26").merge(True)
    sh[7].getCellRangeByName("A26").Formula="""=IF(COUNTA('予約管理'.A8:A3007)>=2400;"予約DBが80%以上です。管理者へ連絡してください。";"")"""
    try:
        sheet_events=sh[7].getEvents()
        if not sheet_events.hasByName("OnChange"): raise RuntimeError(str(sheet_events.getElementNames()))
        uno.invoke(sheet_events,"replaceByName",("OnChange",uno.Any("[]com.sun.star.beans.PropertyValue",(prop("EventType","Script"),prop("Script",uri("home_changed"))))))
        print("Automatic name-search event configured.")
    except Exception as exc:
        raise RuntimeError("受付画面の変更イベントを設定できません。動的表示に必須です。") from exc
    try:
        events=sh[5].getEvents()
        if events.hasByName("OnChange"):
            uno.invoke(events,"replaceByName",("OnChange",uno.Any("[]com.sun.star.beans.PropertyValue",(prop("EventType","Script"),prop("Script",uri("calendar_changed"))))))
        if events.hasByName("OnFocus"):
            uno.invoke(events,"replaceByName",("OnFocus",uno.Any("[]com.sun.star.beans.PropertyValue",(prop("EventType","Script"),prop("Script",uri("refresh_calendar_notes"))))))
    except Exception as exc:print("Warning: calendar focus refresh unavailable:",exc)
    events=today.getEvents()
    if not events.hasByName("OnFocus"):raise RuntimeError("本日の予定のシート切替イベントが設定できません。")
    uno.invoke(events,"replaceByName",("OnFocus",uno.Any("[]com.sun.star.beans.PropertyValue",(prop("EventType","Script"),prop("Script",uri("today_focus"))))))
    try:
        if not events.hasByName("OnDoubleClick"):raise RuntimeError("OnDoubleClick unavailable")
        uno.invoke(events,"replaceByName",("OnDoubleClick",uno.Any("[]com.sun.star.beans.PropertyValue",(prop("EventType","Script"),prop("Script",uri("today_double_click"))))))
    except Exception as exc:print("Warning: daily double-click unavailable; use buttons:",exc)
    d.CurrentController.setActiveSheet(sh[7]);sh[0].IsVisible=False
    try:d.CurrentController.ZoomValue=100
    except Exception:pass
    report("Configure UI, events and protection",t)
def embed():
    ns="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"
    ET.register_namespace("manifest",ns)
    tmp=OUT.with_suffix(".tmp")
    with zipfile.ZipFile(OUT) as source,zipfile.ZipFile(tmp,"w") as z:
        for entry in source.infolist():
            data=source.read(entry.filename)
            if entry.filename=="META-INF/manifest.xml":
                tree=ET.fromstring(data)
                for path in ["Scripts/","Scripts/python/","Scripts/python/lo_adapter.py"]:
                    ET.SubElement(tree,f"{{{ns}}}file-entry",{f"{{{ns}}}full-path":path,f"{{{ns}}}media-type":""})
                data=ET.tostring(tree,encoding="utf-8",xml_declaration=True)
            z.writestr(entry,data)
        z.write(ROOT/"src/lo_adapter.py","Scripts/python/lo_adapter.py",compress_type=zipfile.ZIP_DEFLATED)
    os.replace(tmp,OUT)
def main(out=None):
    """Build the Calc workbook at out (default: 面会管理.ods next to src/)."""
    global OUT
    final_out=Path(out) if out else OUT
    OUT=final_out
    started=time.monotonic()
    with tempfile.TemporaryDirectory() as t:
        name="visit"+str(os.getpid())
        template=Path(t)/"template.xlsx"
        shutil.copy2(ROOT/"dist/面会管理_template.xlsx",template)
        d=None;desktop=None
        p=subprocess.Popen(["libreoffice","--headless","--norestore","--nodefault","--nofirststartwizard",f"-env:UserInstallation={(Path(t)/"profile").as_uri()}",f"--accept=pipe,name={name};urp;StarOffice.ComponentContext"],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
        try:
            resolver=uno.getComponentContext().ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver",uno.getComponentContext())
            for i in range(30):
                try:ctx=resolver.resolve(f"uno:pipe,name={name};urp;StarOffice.ComponentContext");break
                except Exception:time.sleep(.25)
            else: raise RuntimeError("LibreOffice UNO connection failed")
            desktop=ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop",ctx)
            report("Start LibreOffice / connect UNO",started)
            phase=time.monotonic()
            d=desktop.loadComponentFromURL(uno.systemPathToFileUrl(str(template)),"_blank",0,(prop("Hidden",True),prop("MacroExecutionMode",0)))
            if d is None:raise RuntimeError("Could not open template")
            report("Load template",phase)
            OUT=final_out.with_name(".面会管理-build.ods")
            build(d)
            phase=time.monotonic()
            d.close(True);d=None;embed()
            os.replace(OUT,final_out);OUT=final_out
            report("Close and embed macro",phase)
            print("Built",OUT,flush=True)
        finally:
            if OUT!=final_out:
                try:OUT.unlink(missing_ok=True)
                finally:OUT=final_out
            if d is not None:
                try:d.close(True)
                except Exception:
                    try:d.dispose()
                    except Exception:pass
            if desktop is not None:
                try:desktop.terminate()
                except Exception:pass
            p.terminate()
            try:p.wait(5)
            except subprocess.TimeoutExpired:p.kill();p.wait()
    report("Total build",started)
if __name__=="__main__":main()
