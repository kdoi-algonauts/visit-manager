import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
// --formulas-only regenerates src/formulas.json without @oai/artifact-tool (no template, no images);
// --check compares it with the committed file. The full build needs the artifact-tool environment.
const formulasOnly=process.argv.includes('--formulas-only')||process.argv.includes('--check');
const {Workbook,SpreadsheetFile}=formulasOnly?await import('./formula_stub.mjs'):await import('@oai/artifact-tool');
const root=path.resolve(path.dirname(fileURLToPath(import.meta.url)),'..');
const version=(await fs.readFile(path.join(root,'VERSION'),'utf8')).trim();
const w=Workbook.create();
const [guide,ui,people,schedule,policy,visits,cal,month]=['受付','氏名検索','入居者管理','日時管理','制約設定','予約管理','月間カレンダー','月間予約一覧'].map(n=>w.worksheets.add(n));
const limits={people:507,schedule:207,policy:20,visits:3007};
const dark='#254A59', amber='#FFF4D8', light='#E7EFF2';
const col=(i)=>String.fromCharCode(65+i);
const cell=(s,a,v)=>s.getRange(a).values=[[v]];
const allFormulas={};
let demoPeople=0;
let demoVisits=0;
const demoFormulas=new Map();
const f=(s,a,v)=>{
  (allFormulas[s.name]??={})[a]=v;
  // The standalone dummy template uses the actual sample counts and 30 schedule rows.
  if(s===guide && /^[M-W]\d+$/.test(a)){
    const max=a[0]==='M'?16+demoPeople:['P','V'].includes(a[0])?39+demoPeople:69;
    if(Number(a.slice(1))>max)return;
  }
  if(s!==ui || !/^(?:[A-F]|[P-R])(\d+)$/.test(a) || Number(a.slice(1))<=59){
    // Single pass: a 200-person demo ends at row 207, which must not
    // be mistaken for the schedule limit and shortened by a later replace.
    const demo=v.replace(/('入居者管理'!\$[A-Z]+\$8:\$[A-Z]+)\$507|('予約管理'!\$[A-Z]+\$8:\$[A-Z]+)\$3007|\$507|\$207|\$3007/g,
      (match,personRange,visitRange)=>personRange?personRange+'$'+(7+demoPeople):visitRange?visitRange+'$'+(7+demoVisits):match==='$3007'&&s===visits?'$'+(7+demoVisits):'$37');
    if(!demoFormulas.has(s))demoFormulas.set(s,new Map());
    demoFormulas.get(s).set(a,demo);
  }
};
function setup(s,widths,end){
  s.showGridLines=false;
  s.getRange('A1:'+col(widths.length-1)+end).format.font={name:'Arial',size:11};
  s.getRange('A1:'+col(widths.length-1)+end).format.verticalAlignment='center';
  widths.forEach((x,i)=>s.getRange(col(i)+':'+col(i)).format.columnWidth=x);
}
function header(s,r){s.getRange(r).format={fill:dark,font:{name:'Arial',bold:true,color:'#FFFFFF',size:11},horizontalAlignment:'center',verticalAlignment:'center'};s.getRange(r).format.rowHeight=25;}
function heading(s,t){cell(s,'A2',t);s.getRange('A2').format.font={name:'Arial',size:16,bold:true,color:dark};s.getRange('A2').format.rowHeight=30;}
function input(s,r){s.getRange(r).format.fill=amber;}
const serial=d=>d?Math.round((Date.parse(d+'T00:00:00Z')-Date.UTC(1899,11,30))/86400000):null;
const time=t=>t?Number(t.split(':')[0])/24+Number(t.split(':')[1])/1440:null;
const workflow=JSON.parse(await fs.readFile(path.join(root,'schema','workflow.json'),'utf8'));
const jp={...workflow.resident,...workflow.visit};
async function read(name){const raw=await fs.readFile(path.join(root,'sample_data',name+'.csv'),'utf8');return raw.replace(/^\uFEFF/,'').trim().split(/\r?\n/).slice(1).map(l=>l.split(','));}
function db(s,title,widths,headers,rows,last,editable){
  setup(s,widths,24);heading(s,title);cell(s,'A4','DB操作');cell(s,'B4','新規追加');cell(s,'C4','DB保存');cell(s,'D4','戻る');
  header(s,'A7:'+col(headers.length-1)+'7');s.getRange('A7:'+col(headers.length-1)+'7').values=[headers];
  if(rows.length)s.getRange('A8:'+col(headers.length-1)+(7+rows.length)).values=rows;
  if(editable)input(s,'B8:'+col(headers.length-1)+'24');
  s.freezePanes.freezeRows(7);
}
console.log('start data');
const pp=(await read('resident_master')).map(r=>[+r[0],r[1],r[2]||null,r[3]||null,r[4],jp[r[5]],r[6]||null]);
demoPeople=pp.length;
const ss=(await read('visit_schedule')).map(r=>[+r[0],serial(r[1]),r[2]||null,time(r[3]),time(r[4]),r[5],r[6],r[7]?+r[7]:null,r[8]||null]);
const pol=(await read('visit_policy')).map(r=>[r[0],r[1]===''?null:r[0]==='booking_end_date'?serial(r[1]):isNaN(Number(r[1]))?r[1]:+r[1],r[2]]);
const demoPolicy=Object.fromEntries(pol.map(([k,v])=>[k,v]));
const rel=demoPolicy.relationship_options.split('|');
const visitorLimit=demoPolicy.max_visitors;
const vv=(await read('visit_reservations')).map(r=>[r[0],+r[1],r[2],serial(r[3]),time(r[4]),time(r[5]),r[6],r[7],+r[8],jp[r[9]],r[10]||null,r[11]||null]);
demoVisits=vv.length;
db(people,'入居者管理',[12,25,30,30,18,20,18,12],['ID','氏名','氏名カタカナ','氏名ローマ字','所属','状態','居室'],pp,limits.people,true);
db(schedule,'日時管理',[10,16,14,14,14,18,15,12,34,13,13],['ID','日付','曜日','開始','終了','所属','ルール','定員','説明'],ss,limits.schedule,true);
db(policy,'制約設定',[28,48,55,15],['設定キー','設定値','説明'],pol,limits.policy,true);
db(visits,'予約管理（閲覧）',[23,12,25,16,12,12,20,20,12,18,23,25],['予約ID','入居者ID','氏名（予約時）','面会日','開始','終了','予約時所属','続柄','人数','状態','変更元ID','実績確認日時'],vv,limits.visits,false);
cell(people,'A5','カタカナは全角で入力（例：ヤマダ タロウ）。読みが未確認の場合は空欄。');people.getRange('B8:G'+(7+demoPeople)).format.fill=amber;people.getRange('G8:G507').setNumberFormat('@');cell(schedule,'A5','open=営業時間 / slot=所属別枠 / capacity=ALL共通定員 / closed=除外。日付・曜日とも空欄なら毎日。');
cell(policy,'A5','上限は日数・最終日の早い方。空欄は制約なし、日数0は本日のみ。');
for(let i=0;i<pol.length;i++)if(pol[i][0]==='booking_end_date')policy.getRange('B'+(8+i)).setNumberFormat('yyyy-mm-dd');
cell(visits,'A5','予約の登録・変更・キャンセルは「受付」、来訪実績の記録は「本日の予定」で行います。');
const affiliations=String(demoPolicy.affiliations??'従来|ユニット').split('|');
people.getRange('E8:E507').dataValidation={rule:{type:'list',values:affiliations}};
people.getRange('F8:F507').dataValidation={rule:{type:'list',values:['通常','看取り','入院中','退所済み','死亡']}};
schedule.getRange('C8:C207').dataValidation={rule:{type:'list',values:['MON','TUE','WED','THU','FRI','SAT','SUN']}};
schedule.getRange('F8:F207').dataValidation={rule:{type:'list',values:['ALL',...affiliations]}};
schedule.getRange('G8:G207').dataValidation={rule:{type:'list',values:['open','slot','closed','capacity']}};
schedule.getRange('B8:B207').setNumberFormat('yyyy-mm-dd');schedule.getRange('D8:E207').setNumberFormat('[h]:mm');
visits.getRange('A8:A3007').setNumberFormat('@');visits.getRange('K8:K3007').setNumberFormat('@');
visits.getRange('D8:D3007').setNumberFormat('yyyy-mm-dd');visits.getRange('E8:F3007').setNumberFormat('[h]:mm');
setup(ui,[15,19,16,17,15,22,15,17,16,15,15],59);heading(ui,'面会管理 v'+version);
cell(ui,'A3','DB状態');cell(ui,'I3','月間カレンダー');ui.getRange('I3:K3').format.fill=light;cell(ui,'B3','DEMO');cell(ui,'D3','DEMO=架空データ、READY=CSV読込済');
cell(ui,'A4','対象者氏名');cell(ui,'B4','山田');input(ui,'B4');cell(ui,'C4','該当件数');
cell(ui,'A6','選択中');cell(ui,'L4',1);cell(ui,'M4','山田');cell(ui,'F4','候補を選択');cell(ui,'H4','最短日は自動検索');cell(ui,'A5','最短予約可能日');cell(ui,'A6','選択中');cell(ui,'C6','氏名');cell(ui,'E6','所属');cell(ui,'G6','状態');
cell(ui,'A7','未来予約数');cell(ui,'C7','最終面会日');cell(ui,'E7','未確定の過去');cell(ui,'G7','最短面会日');
cell(ui,'A8','氏名は部分入力またはリスト。複数候補は氏名行から選択。予約欄はリストまたは枠選択。');
cell(ui,'A9','予約登録・日時判定');header(ui,'A9:K9');
ui.getRange('A10:K10').values=[['面会日',serial('2026-12-20'),'開始',time('10:30'),'終了',time('11:00'),'続柄',rel[0],'人数',2,null]];
['B10','D10','F10','H10','J10'].forEach(x=>input(ui,x));ui.getRange('B10').setNumberFormat('yyyy-mm-dd');ui.getRange('D10').setNumberFormat('[h]:mm');ui.getRange('F10').setNumberFormat('[h]:mm');
cell(ui,'A11','判定');cell(ui,'A12','予約登録');cell(ui,'C12','DB再読込');cell(ui,'E12','入居者管理');cell(ui,'G12','日時管理');cell(ui,'I12','制約設定');
cell(ui,'A13','予約ID');input(ui,'B13');
cell(ui,'G13','予約一覧');cell(ui,'I13','枠を選択');
cell(ui,'A15','氏名検索候補（先頭20件）');cell(ui,'F15','今後の面会予約（先頭20件）');
ui.getRange('A16:D16').values=[['候補','氏名','所属','状態']];header(ui,'A16:D16');
ui.getRange('F16:K16').values=[['予約ID','面会日','開始','終了','続柄','人数']];header(ui,'F16:K16');
cell(ui,'A38','選択日の基本時間枠');cell(ui,'F38','時間枠の行を選択して「枠を選択」');
ui.getRange('A39:F39').values=[['枠ID','開始','終了','定員','判定','予約済組数']];header(ui,'A39:F39');
// Native drop-down lists. Typed partial names remain supported; other values
// are validated again at reservation registration and CSV save.
const dv=(sh,addr,formula1)=>sh.getRange(addr).dataValidation={rule:{type:'list',formula1}};
// Selection-dependent lower bound shared by the date list and native input guard.
// P5 is only trusted for the currently selected resident/query; H7 is the gap bound.
// The end-of-life exception ignores the normal gap and searched candidate.
f(ui,'O40','=MAX(TODAY(),IF(AND($H$6="通常",$L$6<>""),MAX($H$7,IF(AND($L$5=$L$6,$M$5=$B$4,ISNUMBER($P$5)),$P$5,0)),0))');
for(let i=1;i<90;i++)f(ui,'O'+(40+i),'=IF($O$40+'+i+'<=$U$6,$O$40+'+i+',"")');
ui.getRange('O40:O129').setNumberFormat('yyyy-mm-dd');
ui.getRange('P40:Q239').setNumberFormat('[h]:mm');
for(const [addr,range] of [['B4','$S$40:$S$539'],['B10','$O$40:$O$129'],['D10','$P$40:$P$239'],['F10','$Q$40:$Q$239'],['B13','$R$40:$R$239']])dv(ui,addr,range);
// Date/time entry support for the schedule DB, without restricting arbitrary management dates.
for(let i=0;i<90;i++)f(schedule,'L'+(8+i),'=TODAY()+'+i);
schedule.getRange('L8:L97').setNumberFormat('yyyy-mm-dd');
schedule.getRange('M8:M296').values=Array.from({length:289},(_,i)=>[i/288]);
schedule.getRange('M8:M296').setNumberFormat('[h]:mm');
dv(schedule,'B8:B207','$L$8:$L$97');dv(schedule,'D8:E207','$M$8:$M$296');
schedule.getRange('N8:N27').values=Array.from({length:20},(_,i)=>[i+1]);dv(schedule,'H8:H207','$N$8:$N$27');
policy.getRange('E8:E38').values=Array.from({length:31},(_,i)=>[i]);
policy.getRange('F8:F9').values=[['clear_days'],['date_difference']];
policy.getRange('G8:G17').values=Array.from({length:10},(_,i)=>[i+1]);
dv(policy,'B8','$E$8:$E$38');dv(policy,'B9','$F$8:$F$9');dv(policy,'B10','$G$8:$G$17');
console.log('start formulas');
const P=c=>"'入居者管理'!$"+c+'$8:$'+c+'$507',S=c=>"'日時管理'!$"+c+'$8:$'+c+'$207',V=c=>"'予約管理'!$"+c+'$8:$'+c+'$3007',Q="'制約設定'!$A$8:$B$20";
const ready='OR($B$3="READY",$B$3="DEMO")';
const valid='AND('+ready+',ISNUMBER($L$6),COUNTIF('+P('A')+',$L$6)=1)';
f(ui,'L6','=IFERROR(IF('+ready+',IF(\'受付\'!$V$4>0,INDEX('+P('A')+',\'受付\'!$V$4),IF($D$4=1,INDEX('+P('A')+',MATCH(1,'+P('H')+',0)),"")),""),"")');
f(ui,'B6','=IF($L$6="","未選択","選択済")');
f(ui,'U5',"=EDATE('月間カレンダー'!$B$3,1)");
const policyKeys="'制約設定'!$A$8:$A$20",policyValues="'制約設定'!$B$8:$B$20";
const hasPolicy=k=>'COUNTIFS('+policyKeys+',"'+k+'",'+policyValues+',"<>"&"")>0';
const policyValue=k=>'VLOOKUP("'+k+'",'+Q+',2,FALSE)';
const maxDate='DATE(9999,12,31)';
f(ui,'U6','=MIN('+maxDate+',IF('+hasPolicy('booking_horizon_days')+',TODAY()+'+policyValue('booking_horizon_days')+','+maxDate+'),IF('+hasPolicy('booking_end_date')+','+policyValue('booking_end_date')+','+maxDate+'))');
const dateWithDay=d=>'TEXT('+d+',"yyyy/mm/dd")&"（"&CHOOSE(WEEKDAY('+d+'),"日","月","火","水","木","金","土")&"）"';
f(ui,'U7','=IF($U$6='+maxDate+',"上限なし",'+dateWithDay('$U$6')+')');
f(ui,'U8','=IF(AND(COUNTIF('+policyKeys+',"booking_horizon_days")=1,COUNTIF('+policyKeys+',"booking_end_date")=1),1,0)');
f(ui,'B5','=IF($L$6="","対象者を選択",IF($L$7<>"",$L$7,IF(AND($L$5=$L$6,$M$5=$B$4),$N$5,"対象選択時に自動検索")))');
const find=c=>'INDEX('+P(c)+',MATCH($L$6,'+P('A')+',0))';
f(ui,'D6','=IF('+valid+','+find('B')+',"")');f(ui,'F6','=IF('+valid+','+find('E')+',"")');f(ui,'H6','=IF('+valid+','+find('F')+',"")');
f(ui,'M6','=IF('+valid+',IF('+find('G')+'="","",'+find('G')+'),"")');
f(ui,'B7','=IF('+valid+',COUNTIFS('+V('B')+',$L$6,'+V('D')+',">="&TODAY(),'+V('J')+',"予約済み"),"")');
// helper completed date avoids modern MAXIFS dependency
const last='MAX('+V('T')+')';
f(ui,'D7','=IF('+valid+',IF('+last+'=0,"",'+last+'),"")');ui.getRange('D7').setNumberFormat('yyyy-mm-dd');
f(ui,'F7','=IF('+valid+',COUNTIFS('+V('B')+',$L$6,'+V('D')+',"<"&TODAY(),'+V('J')+',"予約済み"),"")');
const gap='VLOOKUP("min_gap_days",'+Q+',2,FALSE)',mode='VLOOKUP("gap_mode",'+Q+',2,FALSE)',max='VLOOKUP("max_future_bookings",'+Q+',2,FALSE)';
f(ui,'H7','=IF('+valid+',IF($D$7="","",IFERROR($D$7+'+gap+'+IF('+mode+'="clear_days",1,0),"設定エラー")),"")');ui.getRange('H7').setNumberFormat('yyyy-mm-dd');
// Ranks are worksheet row numbers, so SMALL/INDEX works without dynamic arrays.
// Normalize once, then split the committed query into up to eight literal tokens.
// The eighth remainder is checked so longer queries cannot silently select a person.
f(guide,'G4',`=TRIM(SUBSTITUTE(LOWER('氏名検索'!$B$4),"　"," "))`);
for(let r=4;r<=11;r++){
  f(guide,'H'+r,`=LEFT(G${r},FIND(" ",G${r}&" ")-1)`);
  f(guide,'G'+(r+1),`=TRIM(MID(G${r},LEN(H${r})+2,250))`);
}
// Columns that the Excel/Calc builders fill down from row 8. Row 8 is recorded in formulas.json
// as well, so that file lists every formula the applications use.
function fillColumns(sheet,cols,count,rowFormulas){
  const rows=Array.from({length:count},(_,i)=>rowFormulas(i+8));
  sheet.getRange(cols[0]+'8:'+cols[cols.length-1]+(7+count)).formulas=rows;
  cols.forEach((c,j)=>{(allFormulas[sheet.name]??={})[c+'8']=rows[0][j];});
}
cell(people,'H7','検索行');
fillColumns(people,['H','I'],demoPeople,r=>{
  const tokens=Array.from({length:8},(_,j)=>{
    const t=`'受付'!$H$${j+4}`;
    return `IF(${t}="",TRUE,ISNUMBER(FIND(${t},I${r})))`;
  });
  const normalized=`=IF(A${r}="","",LOWER(B${r}&" "&D${r}&" "&SUBSTITUTE(SUBSTITUTE(C${r}," ",""),"　","")))`;
  return [`=IF(OR(A${r}="",'受付'!$G$4="",'受付'!$G$12<>""),0,IF(AND(${tokens.join(',')}),COUNTIF($H$7:H${r-1},">0")+1,0))`,normalized];
});
f(ui,'D4','=IF('+ready+',COUNTIF('+P('H')+',">0"),"")');
cell(visits,'S7','未来予約行');cell(visits,'T7','最終実績用');cell(visits,'M7','更新対象行');
fillColumns(visits,['S','T'],demoVisits,r=>{
 return [`=IF(AND(A${r}<>"",B${r}='氏名検索'!$L$6,D${r}>=TODAY(),J${r}="予約済み"),COUNTIF($S$7:S${r-1},">0")+1,0)`,
 `=IF(AND(A${r}<>"",B${r}='氏名検索'!$L$6,D${r}<=TODAY(),J${r}="実施済み"),D${r},0)`];
});
fillColumns(visits,['M'],demoVisits,r=>{
 return [
 `=IF(AND(A${r}<>"",B${r}='氏名検索'!$L$6,J${r}="予約済み"),COUNTIF($M$7:M${r-1},">0")+1,0)`];
});
cell(schedule,'J7','適用行');cell(schedule,'K7','枠行');cell(schedule,'O7','日付適用');
fillColumns(schedule,['O'],30,r=>[`=IF(AND(A${r}<>"",OR(B${r}="",B${r}='氏名検索'!$B$10),OR(C${r}="",C${r}=CHOOSE(WEEKDAY('氏名検索'!$B$10,2),"MON","TUE","WED","THU","FRI","SAT","SUN"))),1,0)`]);
cell(schedule,'P7','固有時間枠');cell(schedule,'Q7','定員優先度');
fillColumns(schedule,['Q'],30,r=>['=IF(O'+r+'=1,IF(B'+r+'<>"",3,IF(C'+r+'<>"",2,1)),0)']);
fillColumns(schedule,['P'],30,r=>['=IF(AND(O'+r+'=1,G'+r+'="slot",COUNTIFS($O$7:O'+(r-1)+',1,$G$7:G'+(r-1)+',"slot",$D$7:D'+(r-1)+',D'+r+',$E$7:E'+(r-1)+',E'+r+')=0),1,0)']);
fillColumns(schedule,['J','K'],30,r=>{return ['=IF(AND(A'+r+'<>"",OR(B'+r+'="",B'+r+'=\'氏名検索\'!$B$10),OR(C'+r+'="",C'+r+'=CHOOSE(WEEKDAY(\'氏名検索\'!$B$10,2),"MON","TUE","WED","THU","FRI","SAT","SUN")),OR(F'+r+'="ALL",F'+r+'=\'氏名検索\'!$F$6)),1,0)','=IF(P'+r+'=1,COUNTIFS($P$8:$P$207,1,$D$8:$D$207,"<"&D'+r+')+COUNTIFS($P$8:$P$207,1,$D$8:$D$207,D'+r+',$E$8:$E$207,"<"&E'+r+')+1,0)']});
for(let i=0;i<20;i++){
 let r=17+i, idx=i+1;
 f(ui,'A'+r,'=IF(L'+r+'="","",'+idx+')');
 for(const [target,c] of [['L','A'],['B','B'],['C','E'],['D','F']])f(ui,target+r,'=IF(AND('+ready+',COUNTIF('+P('H')+',">0")>='+idx+'),INDEX('+P(c)+',MATCH('+idx+','+P('H')+',0)),"")');
 for(const [target,c] of [['F','A'],['G','D'],['H','E'],['I','F'],['J','H'],['K','I']])f(ui,target+r,'=IF(AND('+valid+',COUNTIF('+V('S')+',">0")>='+idx+'),INDEX('+V(c)+',MATCH('+idx+','+V('S')+',0)),"")');
 let t=40+i;
 for(const [target,c] of [['A','A'],['B','D'],['C','E'],['D','H']])f(ui,target+t,'=IF(AND('+valid+',COUNTIF('+S('K')+',">0")>='+idx+'),INDEX('+S(c)+',MATCH('+idx+','+S('K')+',0)),"")');
}
for(let i=20;i<200;i++){
 let t=40+i, idx=i+1;
 for(const [target,c] of [['A','A'],['B','D'],['C','E'],['D','H']])f(ui,target+t,'=IF(AND('+valid+',COUNTIF('+S('K')+',">0")>='+idx+'),INDEX('+S(c)+',MATCH('+idx+','+S('K')+',0)),"")');
}
for(let i=0;i<500;i++){
 const a='S'+(40+i),r=8+i,formula="=IF('入居者管理'!A"+r+'="","",\'入居者管理\'!B'+r+')';
 if(i<demoPeople)f(ui,a,formula);else (allFormulas[ui.name]??={})[a]=formula;
}
for(let i=0;i<200;i++){
 const r=40+i;
 f(ui,'P'+r,'=IF($H$6="看取り",IF('+i+'<96,'+i+'/96,""),IF(A'+r+'="","",B'+r+'))');
 f(ui,'Q'+r,'=IF($H$6="看取り",IF('+i+'<96,'+(i+1)+'/96,""),IF(A'+r+'="","",C'+r+'))');
 f(ui,'R'+r,'=IFERROR(IF(AND('+valid+',COUNTIF('+V('M')+',">0")>='+ (i+1) +'),INDEX('+V('A')+',MATCH('+(i+1)+','+V('M')+',0)),""),"")');
}
ui.getRange('G17:G36').setNumberFormat('yyyy-mm-dd');ui.getRange('H17:I36').setNumberFormat('[h]:mm');ui.getRange('B40:C239').setNumberFormat('[h]:mm');
const open=(a,b)=>'COUNTIFS('+S('J')+',1,'+S('G')+',"open",'+S('D')+',"<="&'+a+','+S('E')+',">="&'+b+')';
const close=(a,b)=>'COUNTIFS('+S('J')+',1,'+S('G')+',"closed",'+S('D')+',"<"&'+b+','+S('E')+',">"&'+a+')';
const slot=(a,b)=>'COUNTIFS('+S('J')+',1,'+S('G')+',"slot",'+S('F')+',$F$6,'+S('D')+','+a+','+S('E')+','+b+')';
const capacity=(a,b)=>'SUMIFS('+S('H')+','+S('J')+',1,'+S('G')+',"slot",'+S('F')+',$F$6,'+S('D')+','+a+','+S('E')+','+b+')';
const changeID="'受付'!$X$4";
const futureEffective='($B$7-IF('+changeID+'<>"",1,0))';
const occupancy=(a,b)=>['予約済み','実施済み'].map(status=>'COUNTIFS('+V('D')+',$B$10,'+V('G')+',$F$6,'+V('E')+',"<"&'+b+','+V('F')+',">"&'+a+','+V('J')+',"'+status+'")').join('+')+'-IF('+changeID+'<>"",COUNTIFS('+V('A')+','+changeID+','+V('D')+',$B$10,'+V('G')+',$F$6,'+V('E')+',"<"&'+b+','+V('F')+',">"&'+a+','+V('J')+',"予約済み"),0)';
// Minute-resolution capacity: half-open intervals [start,end), including completed
// visits and excluding only the reservation being replaced. The same grid feeds
// the slot labels, minimum-date search and commit-time decision.
const unlimited=999999;
const minutes=(a,b,c,fn='MIN')=>fn+'(INDEX($'+c+'$8:$'+c+'$1447,ROUND('+a+'*1440,0)+1):INDEX($'+c+'$8:$'+c+'$1447,ROUND('+b+'*1440,0)))';
const peak=(a,b,c)=>minutes(a,b,c,'MAX');
const totalRemaining=(a,b)=>minutes(a,b,'AE');
const selectedRemaining=(a,b)=>MINexpr(totalRemaining(a,b),minutes(a,b,'AF'));
function MINexpr(...args){return 'MIN('+args.join(',')+')';}
const ignoreCapacity='IFERROR(LOWER('+policyValue('end_of_life_ignore_capacity')+'&"")="true",FALSE)';
const minuteRule=(m,type,aff,extra='')=>','+S('O')+',1,'+S('G')+',"'+type+'",'+S('F')+','+aff+','+S('D')+',"<="&'+m+','+S('E')+',">"&'+m+extra;
const cnt=(args)=>'COUNTIFS('+args.slice(1)+')';
const sum=(args)=>'SUMIFS('+S('H')+args+')';
const totalAt=m=>{
 const base=minuteRule(m,'capacity','"ALL"');
 return [3,2,1].map(priority=>base+','+S('Q')+','+priority).reduceRight((next,args)=>'IF('+cnt(args)+'>0,IF('+cnt(args)+'=1,'+sum(args)+',0),'+next+')',String(unlimited));
};
const capAt=(m,aff)=>{const args=minuteRule(m,'slot',aff);return 'IF('+cnt(args)+'=0,'+unlimited+',IF('+cnt(args)+'=1,'+sum(args)+',0))';};
const active='AND(ISNUMBER($L$6),ISNUMBER($B$10))';
// Imos: one eligibility flag per booking and two histograms per group.
// Each bin m is a whole minute. End events at 24:00 and masked rows go to
// FREQUENCY's overflow bin, outside the 1,440 minute grid.
const histograms={};
const streams=[
 ['AB','AL','AM','"ユニット"'], ['AC','AN','AO','"従来"'],
 ['AD','AP','AQ',null], ['AT','AR','AS','$F$6']
];
const eligible=r=>`=IF(AND(ISNUMBER('氏名検索'!$B$10),D${r}='氏名検索'!$B$10,OR(J${r}="実施済み",AND(J${r}="予約済み",A${r}<>${changeID}))),1,0)`;
fillColumns(visits,['V'],demoVisits,r=>[eligible(r)]);
f(ui,'AG8','=IF(ISNUMBER($B$10),COUNTIF('+V('D')+',$B$10),0)');
f(ui,'AG12','=COUNTIFS('+S('O')+',1,'+S('G')+',"capacity")');
f(ui,'AG13','=COUNTIFS('+S('O')+',1,'+S('G')+',"slot",'+S('F')+',$F$6)');
for(const [,plus,minus,aff] of streams){
 const mask='('+V('V')+'=1)'+(aff?'*('+V('G')+'='+aff+')':'');
 for(const [out,edge] of [[plus,'E'],[minus,'F']]){
  const formula='=FREQUENCY(IF('+mask+',ROUND('+V(edge)+'*1440,0),1440),$AK$8:$AK$1447)';
  if(formula.length>255)throw Error('FormulaArray too long: '+out);
  histograms[out+'8:'+out+'1448']=formula;
 }
}
const prefix=(r,[c,plus,minus])=>'N('+c+(r-1)+')+'+plus+r+'-'+minus+r;
const minuteFormula=r=>{
 const m='AA'+r;
 const remaining=(row,rule,used)=>'MAX(0,IF($AG$'+row+'>0,'+rule+','+unlimited+')-'+used+')';
 return ['=(ROW()-7.5)/1440', ...[...streams.slice(0,3).map(s=>prefix(r,s)),
   remaining(12,totalAt(m),'AD'+r),remaining(13,capAt(m,'$F$6'),'AT'+r)].map(expr=>'=IF('+active+','+expr+',0)')];
};
ui.getRange('AA7:AF7').values=[['分','ユニット在室組数','従来在室組数','合計在室組数','共通残枠','選択所属残枠']];
const capCols=['AA','AB','AC','AD','AE','AF'];
capCols.forEach((c,j)=>{(allFormulas[ui.name]??={})[c+'8']=minuteFormula(8)[j];});
allFormulas[ui.name].AK8='=ROW()-8';
allFormulas[ui.name].AT8='='+prefix(8,streams[3]);
if(!formulasOnly){
 // The small standalone demo does not have a native array-formula builder.
 // Produce equivalent start/end bins from its sample rows.
 const short=f=>f.replaceAll('$3007','$'+(7+demoVisits)).replaceAll('$207','$'+(7+ss.length)).replaceAll('$507','$'+(7+demoPeople));
 ui.getRange('AK8:AT1447').formulas=Array.from({length:1440},(_,i)=>{
  const r=i+8;
  return ['=ROW()-8',...streams.flatMap(([,,,aff])=>['E','F'].map(edge=>
   short('=COUNTIFS('+V('V')+',1,'+V(edge)+',AK'+r+'/1440'+(aff?','+V('G')+','+aff:'')+')'))),'='+prefix(r,streams[3])];
 });
 ui.getRange('AA8:AF1447').formulas=Array.from({length:1440},(_,i)=>minuteFormula(i+8).map(short));
}
const groupCap=(a,b,aff)=>{const args=','+S('O')+',1,'+S('G')+',"slot",'+S('F')+','+aff+','+S('D')+','+a+','+S('E')+','+b;return 'IF('+cnt(args)+'=1,'+sum(args)+',0)';};
const groupOpen=(a,b,aff)=>{const args=(type)=>','+S('O')+',1,'+S('G')+',"'+type+'"';const covered=(type,scope)=>cnt(args(type)+','+S('F')+','+scope+','+S('D')+',"<="&'+a+','+S('E')+',">="&'+b);const blocked=scope=>cnt(args('closed')+','+S('F')+','+scope+','+S('D')+',"<"&'+b+','+S('E')+',">"&'+a);return 'AND(('+covered('open',aff)+'+'+covered('open','"ALL"')+')>0,('+blocked(aff)+'+'+blocked('"ALL"')+')=0,'+groupCap(a,b,aff)+'>0)';};
const sharedLabel=(own,other,total)=>{const possible='MIN('+own+','+total+')',shared='MAX(0,'+possible+'-MAX(0,'+total+'-'+other+'))',dedicated='('+possible+'-'+shared+')';return 'IF('+shared+'=0,'+possible+'&"",IF('+dedicated+'>0,'+dedicated+'&"+","")&"("&'+shared+'&")")';};
function decision(a,b){
 return '=IFERROR(IF(NOT('+valid+'),"対象者未選択",IF(OR($H$6="入院中",$H$6="退所済み",$H$6="死亡"),"対象者状態で不可",IF(NOT(AND(ISNUMBER($B$10),ISNUMBER('+a+'),ISNUMBER('+b+'),'+a+'>=0,'+b+'<=1,'+b+'>'+a+',$B$10+'+a+'>=NOW())),"日時入力確認",IF(OR($U$8<>1,$B$10>$U$6,$B$10<>INT($B$10)),"予約可能期間外",IF($H$6="看取り",IF(OR('+ignoreCapacity+','+selectedRemaining(a,b)+'>0),"可能（看取り）","満枠"),IF($H$6<>"通常","状態不明",IF('+slot(a,b)+'<>1,"基本枠不一致",IF('+open(a,b)+'=0,"営業時間外",IF('+close(a,b)+'>0,"日時除外",IF($F$7>0,"過去未確定あり",IF('+futureEffective+'>='+max+',"未来予約あり",IF(AND($D$7<>"",$B$10<$H$7),"面会間隔不足",IF('+selectedRemaining(a,b)+'<=0,"満枠","可能"))))))))))))),"設定・データ確認")';
}
f(ui,'L7','=IFERROR(IF(NOT('+valid+'),"対象者未選択",IF(OR($U$8<>1,$U$6<TODAY()),"予約可能期間なし",IF($H$6="看取り","随時可（看取り）",IF($H$6<>"通常","対象者状態で不可",IF($F$7>0,"過去未確定あり",IF('+futureEffective+'>='+max+',"未来予約あり","")))))),"設定・データ確認")');
f(ui,'B11',decision('$D$10','$F$10'));
for(let r=40;r<=239;r++){f(ui,'E'+r,'=IF(A'+r+'="","",'+decision('B'+r,'C'+r).slice(1)+')');f(ui,'F'+r,'=IF(A'+r+'="","",'+occupancy('B'+r,'C'+r)+')')}
// Rolling calendar: TODAY through the day before the same calendar date next month.
const U=a=>"'氏名検索'!$"+a;
const validCalendar='OR('+U('B$3')+'="READY",'+U('B$3')+'="DEMO")';
setup(cal,[29,29,29,29,29,29,29],54);
heading(cal,'面会予定（1か月）');
for(const [a,t] of [['C1','前月'],['D1','今日に戻る'],['E1','翌月'],['F1','今月']]){cell(cal,a,t);input(cal,a);}
cell(cal,'A3','開始日（入力）');f(cal,'B3','=TODAY()');input(cal,'B3');cell(cal,'C3','～');f(cal,'D3','='+U('U$5')+'-1');
cal.getRange('D4').setNumberFormat('yyyy-mm-dd');cal.getRange('B3').setNumberFormat('yyyy-mm-dd');cal.getRange('D3').setNumberFormat('yyyy-mm-dd');
cell(cal,'E3','予定・実施件数');f(cal,'F3','=IF('+validCalendar+',COUNTIF('+V('N')+',">0"),"")');cell(cal,'G3','氏名検索へ');
cell(cal,'A4','強調対象者');f(cal,'H4','=IF(ISNUMBER('+U('L$6')+'),'+U('L$6')+',"")');f(cal,'B4','=IF(ISNUMBER($H$4),'+U('D$6')+',"指定なし（全員）")');cell(cal,'C4','最短予約可能日');f(cal,'D4','=IF(ISNUMBER($H$4),'+U('B$5')+',"")');cell(cal,'G4','全件一覧');
cell(cal,'A5','未の予約を時刻順に表示。橙色＝要確認、太字＝対象者。続柄・人数はメモまたは全件一覧。済は日別集計。');
cal.getRange('G3:G4').format.fill=light;cal.getRange('A3:G4').format.rowHeight=24;
header(cal,'A6:G6');cal.getRange('A6:G6').values=[['月','火','水','木','金','土','日']];
cell(visits,'U7','未の表示順');cell(visits,'N7','月間日別キー');cell(visits,'O7','入居者名');cell(visits,'P7','カレンダー表示');cell(visits,'Q7','月間並び順');cell(visits,'R7','表示状態');
for(let r=8;r<=7+demoVisits;r++){
  const cnt=(st,rangeEnd,earlier)=> 'COUNTIFS($D$8:$D'+(earlier?'$':'')+rangeEnd+',D'+r+',$E$8:$E'+(earlier?'$':'')+rangeEnd+','+(earlier?'"<"&E'+r:'E'+r)+',$J$8:$J'+(earlier?'$':'')+rangeEnd+',"'+st+'")';
  const rank=['予約済み','実施済み'].map(st=>cnt(st,3007,true)+'+'+cnt(st,r,false)).join('+');
  f(visits,'N'+r,'=IF(AND(A'+r+'<>"",OR(J'+r+'="予約済み",J'+r+'="実施済み"),D'+r+'>='+"'月間カレンダー'!$B$3"+',D'+r+'<'+U('U$5')+'),D'+r+'*10000+'+rank+',0)');
  f(visits,'U'+r,'=IF(AND(N'+r+'>0,J'+r+'="予約済み"),D'+r+'*10000+'+cnt('予約済み',3007,true)+'+'+cnt('予約済み',r,false)+',0)');
  f(visits,'O'+r,'=IF(N'+r+'=0,"",IFERROR(INDEX('+P('B')+',MATCH(B'+r+','+P('A')+',0)),"入居者不明"))');
  f(visits,'P'+r,'=IF(N'+r+'=0,"",TEXT(E'+r+',"hh:mm")&"–"&TEXT(F'+r+',"hh:mm")&" "&O'+r+')');
  f(visits,'Q'+r,'=IF(N'+r+'=0,0,COUNTIFS($N$8:$N$3007,">0",$N$8:$N$3007,"<"&N'+r+')+1)');
  f(visits,'R'+r,'=IF(A'+r+'="","",IF(AND(J'+r+'="予約済み",D'+r+'+F'+r+'<=NOW()),"実績未確定",J'+r+'))');
}
const marker='AND('+validCalendar+','+U('L$6')+'<>"",'+U('L$5')+'='+U('L$6')+','+U('M$5')+'='+U('B$4')+','+U('P$5')+'>0,'+U('P$5')+'+'+U('Q$5')+'>=NOW())';
for(let week=0;week<6;week++){
 const row=7+8*week;
 cal.getRange('A'+row+':G'+row).format={fill:'#DBE5E8',font:{name:'Arial',bold:true,size:11,color:dark},horizontalAlignment:'left'};
 cal.getRange('A'+row+':G'+row).format.rowHeight=22;
 cal.getRange('A'+(row+1)+':G'+(row+7)).format.rowHeight=17;
 cal.getRange('A'+row+':G'+(row+7)).format.borders={insideVertical:{style:'thin',color:'#C9D2D5'},bottom:{style:'thin',color:'#C9D2D5'}};
 for(let day=0;day<7;day++){
   const c=col(day),a=c+row,raw='$B$3-WEEKDAY($B$3,2)+1+'+(7*week+day);
   f(cal,a,'=IF(AND('+raw+'>=$B$3,'+raw+'<=$D$3),'+raw+',"")');cal.getRange(a).setNumberFormat('m/d');
   f(cal,c+(row+1),'=IF(AND('+marker+','+a+'='+U('P$5')+'),"最短予約可能日","")');
   for(let j=1;j<=5;j++){
     const display=c+(row+1+j), id=col(day+7)+(row+1+j);
     const lookup='MATCH('+a+'*10000+'+j+','+V('U')+',0)';
     f(cal,display,'=IF(OR('+a+'="",NOT('+validCalendar+')),"",IFERROR(INDEX('+V('P')+','+lookup+'),""))');
     f(cal,id,'=IF('+display+'="","",IFERROR(INDEX('+V('B')+','+lookup+'),""))');
     f(cal,col(day+14)+(row+1+j),'=IF('+display+'="","",IFERROR(INDEX('+V('R')+','+lookup+'),""))');
   }
   const daily='COUNTIFS('+V('U')+',">"&'+a+'*10000,'+V('U')+',"<"&('+a+'+1)*10000)';
   const done='COUNTIFS('+V('D')+','+a+','+V('J')+',"実施済み")';
   f(cal,c+(row+7),'=IF(OR('+a+'="",NOT('+validCalendar+')),"",IF('+daily+'>5,"未 他"&('+daily+'-5)&"件（全件一覧） ","")&IF('+done+'>0,"済："&'+done+'&"件",""))');
 }
 cal.getRange('A'+(row+1)+':G'+(row+1)).conditionalFormats.addCustom('=A'+(row+1)+'<>""',{fill:'#D9F0DC',font:{bold:true,color:'#17602B'}});
 const entries=cal.getRange('A'+(row+2)+':G'+(row+6)).conditionalFormats;
 const selected='AND(ISNUMBER($H$4),H'+(row+2)+'=$H$4,A'+(row+2)+'<>"")';
 for(const [state,color] of [['実施済み','#808080'],['実績未確定','#B05A13']]){
   const condition='O'+(row+2)+'="'+state+'"';
   entries.addCustom('=AND('+selected+','+condition+')',{font:{bold:true,color}});
   entries.addCustom('=AND(NOT('+selected+'),'+condition+')',{font:{color}});
 }
 entries.addCustom('=AND('+selected+',O'+(row+2)+'<>"実施済み",O'+(row+2)+'<>"実績未確定")',{font:{bold:true}});
 const summary=cal.getRange('A'+(row+7)+':G'+(row+7));
 summary.format.font={name:'Arial',size:10,color:'#687678'};
 summary.conditionalFormats.addCustom('=LEFT(A'+(row+7)+',1)="未"',{font:{bold:true,color:'#A12820'}});
}
setup(month,[16,14,14,27,17,16,12,19,12],40);
heading(month,'月間予約一覧（全件・日時順）');
cell(month,'A3','期間');f(month,'B3',"='月間カレンダー'!B3");cell(month,'C3','～');f(month,'D3',"='月間カレンダー'!D3");cell(month,'E3','件数');f(month,'F3',"='月間カレンダー'!F3");cell(month,'H3','カレンダーへ');
month.getRange('B3').setNumberFormat('yyyy-mm-dd');month.getRange('D3').setNumberFormat('yyyy-mm-dd');
cell(month,'A4','強調対象者');f(month,'B4',"='月間カレンダー'!B4");f(month,'J4',"=IF(ISNUMBER('月間カレンダー'!H4),'月間カレンダー'!H4,\"\")");
cell(month,'A5','全員の予約済み・期間内の実施済みを日時順で掲載。太字は強調対象者。全件一覧ボタンから印刷範囲を更新。');
header(month,'A7:H7');month.getRange('A7:H7').values=[['日付','開始','終了','氏名','予約時所属','続柄','人数','状態']];
for(let r=8;r<=7+demoVisits;r++){
 f(month,'I'+r,'=IF(AND(ISNUMBER($F$3),ROW()-7<=$F$3),IFERROR(MATCH(ROW()-7,'+V('Q')+',0),""),"")');
 f(month,'J'+r,'=IF($I'+r+'="","",INDEX('+V('B')+',$I'+r+'))');
 for(const [a,c] of [['A','D'],['B','E'],['C','F'],['D','O'],['E','G'],['F','H'],['G','I'],['H','R']])f(month,a+r,'=IF($I'+r+'="","",INDEX('+V(c)+',$I'+r+'))');
}
const monthCF=month.getRange('A8:H3007').conditionalFormats;
const monthSelected='AND(ISNUMBER($J$4),$J8=$J$4,$I8<>"")';
for(const [state,color] of [['実施済み','#808080'],['実績未確定','#B05A13']]){
 monthCF.addCustom('=AND('+monthSelected+',$H8="'+state+'")',{font:{bold:true,color}});
 monthCF.addCustom('=AND(NOT('+monthSelected+'),$H8="'+state+'")',{font:{color}});
}
monthCF.addCustom('=AND('+monthSelected+',$H8<>"実施済み",$H8<>"実績未確定")',{font:{bold:true}});
month.getRange('A8:A3007').setNumberFormat('yyyy-mm-dd');month.getRange('B8:C3007').setNumberFormat('[h]:mm');month.freezePanes.freezeRows(7);
for(const r of ['B11:B11','E40:E239']){ui.getRange(r).conditionalFormats.addCustom('=OR('+r.split(':')[0]+'="可能",'+r.split(':')[0]+'="可能（看取り）")',{fill:'#D9F0DC',font:{bold:true,color:'#17602B'}});}
ui.getRange('A12:K13').format.rowHeight=27;ui.getRange('A4:K4').format.rowHeight=27;ui.getRange('F4:K4').format.fill=light;ui.getRange('A5:K5').format.rowHeight=25;ui.getRange('A5:K5').format.fill='#E7EFF2';ui.getRange('A17:D36').conditionalFormats.addCustom('=AND($L17<>"",$L17=$L$6)',{fill:'#D9F0DC'});
for(const r of ['A12:B12','C12:D12','E12:F12','G12:H12','I12:K12','E13:F13','G13:H13','I13:K13']){ui.getRange(r).format.fill=light;}
ui.getRange('A38:K38').format.fill=light;

// The visible reception sheet owns all user input; the former search sheet is
// a hidden calculation engine. No duplicated business decision formulas.
setup(guide,[26,19,19,19,19,19],228);
function panel(addr,label,{fill='#F2F5F6',ink=dark,bold=false,size=11,border=false,align='left'}={}){
 const rr=guide.getRange(addr);if(addr.includes(':'))rr.merge();rr.values=[[label]];
 rr.format={fill,font:{name:'Arial',size,bold,color:ink},horizontalAlignment:align,verticalAlignment:'center',wrapText:true};
 if(border)rr.format.borders={preset:'outside',style:'thin',color:'#C4D2D7'};
}
const field=(addr,v='')=>panel(addr,v,{fill:amber,size:12,border:true});
const link=(addr,t)=>panel(addr,t,{fill:light,bold:true,align:'center',border:true});
const label=(a,t)=>panel(a,t,{fill:'#FFFFFF',bold:true});
const out=(addr,formula)=>{panel(addr,'');f(guide,addr.split(':')[0],formula);};
const band=(addr,t)=>panel(addr,t,{fill:dark,ink:'#FFFFFF',bold:true});
const e=a=>"'氏名検索'!"+a;
const show=a=>'=IF('+e(a)+'="","",'+e(a)+')';
// One status area for both platforms. Keep simultaneous warnings visible.
panel('C1:D1','',{fill:light,align:'center',size:10,bold:true});
f(guide,'X12',`=COUNTA('予約管理'!$A$8:$A$3007)>=2400`);
f(guide,'X13',`=COUNTIFS('予約管理'!$D$8:$D$3007,"<"&TODAY(),'予約管理'!$J$8:$J$3007,"予約済み")>0`);
f(guide,'C1',`=IF(${e('B3')}="DEMO","デモ v${version}",IF(${e('B3')}<>"READY","DB未読込・登録不可",IF(OR(X12,X13),IF(X12,"DB80%以上・管理者へ","")&IF(AND(X12,X13)," / ","")&IF(X13,"過去未確定あり",""),"DB正常  v${version}")))`);
const warning={fill:amber,font:{bold:true,color:'#754B0B'}};
const blocked={fill:'#FCE9E7',font:{bold:true,color:'#A12820'}};
const allowed={fill:'#D9F0DC',font:{bold:true,color:'#17602B'}};
const editingStyle={fill:'#C6E4FF',font:{bold:true,color:'#1557A0'}};
guide.getRange('C1:D1').conditionalFormats.addCustom('=C1="DB未読込・登録不可"',blocked);
guide.getRange('C1:D1').conditionalFormats.addCustom('=OR($X$12,$X$13)',warning);
cell(guide,'X4',null);
for(const [a,t] of [['A3','全員の月間予定'],['B3','入居者管理'],['C3','日時管理'],['D3','制約設定'],['E3','予約一覧'],['F3','DB再読込']])link(a,t);
label('A4','氏名検索');
field('B4:F4','山田');
label('A5','検索案内');
out('B5:F5','=IF(B4="","漢字・カタカナ・ローマ字を入力（空白でAND）→ Enter",IF('+e('L6')+'="",IF($G$12<>"","検索語は8語まで",IF('+e('D4')+'=0,"該当者なし",'+e('D4')+'&"名該当。下の候補から選択（全候補は氏名欄の▼）")),'+e('D6')+'&"　/　"&'+e('F6')+'&"　/　"&' +e('H6')+'&IF('+e('M6')+'="","","　/　居室："&'+e('M6')+')))'.replace(/\n/g,''));
out('A6:B6',`=IF(${e('L6')}="","",IF(${e('B7')}=0,"今後の予約なし","予約 "&TEXT(${e('G17')},"m/d")&" "&TEXT(${e('H17')},"hh:mm")&"～"&TEXT(${e('I17')},"hh:mm")&IF(${e('B7')}>1," 他"&(${e('B7')}-1)&"件","")))`);
out('C6:D6',`=IF(${e('L6')}="","",IF(${e('D7')}="","最終面会なし","最終面会 "&TEXT(${e('D7')},"yyyy/mm/dd"))&IF(${e('F7')}>0,"　未確定 "&${e('F7')}&"件",""))`);
guide.getRange('A6:D6').format.font.size=10;
guide.getRange('C6:D6').conditionalFormats.addCustom('=$X$14>0',warning);
f(guide,'X14','='+e('F7'));
link('E6:F6','対象者の予定');
label('A7','受付判定');
out('B7:F7',`=IF(V5=0,"",IF(${e('L7')}="過去未確定あり","実績が未確定です。「本日の予定」で記録してください",IF(X4<>"","変更中・確定まで元の予約を維持",IF(V7=1,IF(V8=1,"受付可能（看取り）","受付可能"),IF(${e('L7')}="未来予約あり","予約上限・変更またはキャンセル可",IF(${e('L7')}="対象者状態で不可","新規予約不可："&${e('H6')},${e('L7')}))))))`);
guide.getRange('B7:F7').conditionalFormats.addCustom('=$V$5=1',blocked);
band('A8:B8','既存予約の変更・キャンセル');
out('C8:F8','=IF(AND(V6=1,V7=0),B7,"")');
guide.getRange('C8:F8').conditionalFormats.addCustom('=AND($V$7=0,$X$14>0)',blocked);
guide.getRange('C8:F8').conditionalFormats.addCustom('=AND($V$7=0,$X$14=0)',warning);
label('A9','予約日時');field('B9:F9');
out('B10:F10','=IF(X4<>"",X6,"")');
panel('B11:C11','');
panel('D11:F11','');

label('A13','予約可能期間');
// An unsuccessful 30-day search is not proof that the entire horizon is full.
const earliest=e('O40'),deadline=e('U6');
f(guide,'X5','=AND(V7=1,'+earliest+'<='+deadline+',OR(V8=1,AND('+e('L5')+'='+e('L6')+','+e('M5')+'='+e('B4')+','+e('P5')+'>0)))');
out('B13:C13','=IF(X5,'+dateWithDay(earliest)+'&IF('+earliest+'='+deadline+'," のみ",""),IF('+earliest+'>'+deadline+',"予約可能期間なし",'+e('B5')+'))');
out('D13','=IF(AND(X5,'+earliest+'<>'+deadline+'),"～","")');
guide.getRange('D13').format.horizontalAlignment='center';
out('E13:F13','=IF(D13="","",'+e('U7')+')');
band('A14:B14','予約');f(guide,'A14','=IF(X4<>"","変更後の内容","新規予約")');
out('C14:F14','=IF(V7=1,B7,"")');
guide.getRange('C14:F14').conditionalFormats.addCustom('=$X$4<>""',editingStyle);
guide.getRange('C14:F14').conditionalFormats.addCustom('=AND($V$7=1,$X$4="")',allowed);
for(const [r,t,v] of [[15,'希望日',serial('2026-12-20')],[16,'希望時間枠','10:30～11:00'],[17,'開始時刻（看取り）',time('10:30')],[18,'終了時刻（看取り）',time('11:00')],[20,'続柄',rel[0]],[21,'人数',2]]){
 label('A'+r,t);field('B'+r+':F'+r,v);
}
guide.getRange('B13').setNumberFormat('yyyy-mm-dd');guide.getRange('B15').setNumberFormat('[$-411]yyyy/mm/dd"（"ddd"）"');guide.getRange('B17:B18').setNumberFormat('[h]:mm');
label('A19','日時判定');
out('B19:F19','=IF(V7=0,"",IF(AND(V8=0,B16=""),IF(COUNTIF($W$40:$W$239,"?*")=0,"選択日に基本枠なし","下の受付状況から時間枠を選択"),'+e('B11')+'))');
guide.getRange('B19:F19').conditionalFormats.addCustom('=$V$9=1',{fill:'#D9F0DC',font:{bold:true,color:'#17602B'}});
guide.getRange('B19:F19').conditionalFormats.addCustom('=AND($V$7=1,$V$9=0)',{fill:'#FFF4D8',font:{bold:true,color:'#754B0B'}});
const limitFormula=policyValue('max_visitors');
const relationFormula=policyValue('relationship_options');
f(guide,'A21','=IFERROR("人数（最大"&'+limitFormula+'&"名）","人数")');
label('A22','予約判定');
out('B22:F22','=IF(V9=0,"",IF(V10=1,IF(X4<>"","変更可能","登録可能"),IF(X7,"人数を1～"&'+limitFormula+'&"名で入力してください","続柄をリストから選んでください")))');
guide.getRange('B22:F22').conditionalFormats.addCustom('=$V$10=1',{fill:'#D9F0DC',font:{bold:true,color:'#17602B'}});
panel('B23:C23','');panel('D23:F23','');
band('A27:B27','希望日の時間枠・受付状況');
panel('C27:F27','（ ）は共通残枠・合算不可　｜　満枠・受付不可は選択不可',{fill:dark,ink:'#FFFFFF',size:10,align:'center'});
// Both native builders inherit the same row geometry from the template.
guide.getRange('A1:F228').format.rowHeight=32;
for(const [height,spans] of [[28,['1','3','99:102','105:108']],[24,['6','13']],[20,['8','14','27','98','104']],[30,['15']],[46,['29:95']]]){
 for(const span of spans){
  const [first,last=first]=span.split(':');
  guide.getRange('A'+first+':F'+last).format.rowHeight=height;
 }
}
for(let i=0;i<200;i++){
 const t=40+i;
 // Build cross-sheet indexed ranges inside the calculation sheet instead.
 const rem=(aff,c)=>'MAX(0,'+groupCap('B'+t,'C'+t,aff)+'-'+peak('B'+t,'C'+t,c)+')';
 for(const [c,aff,occ] of [['AG','"ユニット"','AB'],['AH','"従来"','AC']]){
  f(ui,c+t,'=IF(A'+t+'="","",IF('+groupOpen('B'+t,'C'+t,aff)+','+rem(aff,occ)+',-1))');
 }
 f(ui,'AI'+t,'=IF(A'+t+'="","",'+totalRemaining('B'+t,'C'+t)+')');
 const U='$AG'+t,M='$AH'+t,T='$AI'+t;
 const standardLabels='"ユニット:"&IF('+U+'<0,"—",'+sharedLabel(U,'MAX(0,'+M+')',T)+')&"  従来:"&IF('+M+'<0,"—",'+sharedLabel(M,'MAX(0,'+U+')',T)+')';
 // For configured affiliations, show the same remaining capacity used by booking.
 const selectedLabel='$F$6&":"&IF(OR(E'+t+'="可能",E'+t+'="満枠"),'+selectedRemaining('B'+t,'C'+t)+',"—")';
 f(ui,'AJ'+t,'=IF(A'+t+'="","",IF(OR($F$6="ユニット",$F$6="従来"),'+standardLabels+','+selectedLabel+'))');
 const r=29+Math.floor(i/3),c=col((i%3)*2),d=col((i%3)*2+1);
 panel(c+r+':'+d+r,'',{fill:light,border:true,align:'center',size:10});
 f(guide,'Y'+t,show('E'+t));
 f(guide,'AA'+t,'=IF(Y'+t+'="可能",COUNTIF($Y$40:Y'+t+',"可能"),0)');
 f(guide,'Z'+t,'=IFERROR(INDEX($W$40:$W$239,MATCH('+(i+1)+',$AA$40:$AA$239,0)),"")');
 f(guide,c+r,'=IF(OR(V11<>1,W'+t+'=""),"",IF(B16=W'+t+',"✓ ","")&W'+t+'&CHAR(10)&'+e('AJ'+t)+')');
 guide.getRange(c+r+':'+d+r).conditionalFormats.addCustom('=AND($W'+t+'<>"",$B$16=$W'+t+',$Y'+t+'="可能")',{fill:'#C6E4FF',font:{bold:true,color:'#1557A0'}});
 guide.getRange(c+r+':'+d+r).conditionalFormats.addCustom('=AND($W'+t+'<>"",$B$16<>$W'+t+',$Y'+t+'="可能")',{fill:'#D9F0DC',font:{color:'#17602B'}});
 guide.getRange(c+r+':'+d+r).conditionalFormats.addCustom('=AND($W'+t+'<>"",$Y'+t+'<>"可能")',{fill:'#F0F0F0',font:{color:'#666666'}});
}
// Choices use the same two-column button widths; all native input lists remain fallback.
for(const [first,source,limit,title] of [[98,'T','max_choice_buttons','続柄'],[104,'U','max_choice_buttons','人数']]){
 band('A'+first+':F'+first,title);
 for(let i=0;i<12;i++){
  const r=first+1+Math.floor(i/3),c=col(i%3*2),d=col(i%3*2+1);
  panel(c+r+':'+d+r,'',{fill:light,border:true,align:'center'});
  const v=source+(40+i),input=source==='T'?'B20':'B21';
  f(guide,c+r,'=IF(OR(V7<>1,'+v+'=""),"",IF('+input+'='+v+',"✓ ","")&'+v+(source==='U'?'&"人"':'')+')');
  guide.getRange(c+r+':'+d+r).conditionalFormats.addCustom('=AND($'+v+'<>"",$'+input+'=$'+v+')',{fill:'#C6E4FF',font:{bold:true,color:'#1557A0'}});
 }
}
// One fixed action area; overlay confirmation only when V10 permits saving.
panel('A109:F109','');
panel('A110:D110','',{fill:light,bold:true,align:'center',border:true});
panel('E110:F110','');
f(guide,'A110','=IF(V7<>1,"",IF(B15="","希望日を選択してください",IF(V9<>1,IF(V8=1,IF(OR(B17="",B18=""),"開始・終了時刻を選択してください",'+e('B11')+'&"：時刻を選び直してください"),IF(B16="",IF(COUNTIF($Y$40:$Y$239,"可能")=0,"受付可能枠なし：希望日を変更してください","時間枠を選択してください"),'+e('B11')+'&"：時間枠を選び直してください")),IF(NOT(X7),"続柄を選択してください",IF(V10<>1,"人数を選択してください",IF(X4<>"","変更を確定","予約を確定"))))))');
// Visibility flags are calculated in one place, not in event macros.
f(guide,'V5','=IF('+e('L6')+'="",0,1)');
f(guide,'V6','=IF(V5=1,IF('+e('B7')+'+'+e('F7')+'>0,1,0),0)');
f(guide,'V7','=IF(AND(V5=1,OR('+e('L7')+'="",'+e('L7')+'="随時可（看取り）")),1,0)');
f(guide,'V8','=IF(AND(V7=1,'+e('H6')+'="看取り"),1,0)');
f(guide,'V9','=IF(AND(V7=1,OR('+e('B11')+'="可能",'+e('B11')+'="可能（看取り）")),1,0)');
f(guide,'X7','=IFERROR(AND(B20<>"",ISERROR(FIND("|",B20)),ISNUMBER(FIND("|"&B20&"|","|"&'+relationFormula+'&"|"))),FALSE)');
f(guide,'V10','=IFERROR(IF(AND(V9=1,X7,ISNUMBER(B21),B21>=1,B21=INT(B21),B21<='+limitFormula+'),1,0),0)');
f(guide,'V11','=IF(AND(V7=1,V8=0),1,0)');
// Canonical labels from the resident master; only indistinguishable labels need an ID suffix.
// Exact comparison is separate from the partial search, so a wildcard never implicitly selects a person.
for(let i=0;i<500;i++){
 const r=40+i, m=17+i, p=8+i;
 const ref=c=>"'入居者管理'!"+c+p;
 const exact=c=>'"="&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE('+ref(c)+'&"","~","~~"),"*","~*"),"?","~?")';
 f(guide,'P'+r,'=IF('+ref('A')+'="","",'+ref('B')+'&" / "&'+ref('E')+'&" / "&'+ref('F')+'&IF('+ref('G')+'="",""," / 居室："&'+ref('G')+')&IF(COUNTIFS('+P('B')+','+exact('B')+','+P('E')+','+exact('E')+','+P('F')+','+exact('F')+','+P('G')+','+exact('G')+')>1," （識別 "&'+ref('A')+'&"）",""))');
 f(guide,'V'+r,'=IF(AND(P'+r+'<>"",P'+r+'=$B$4),'+(i+1)+',0)');
 f(guide,'M'+m,'=IF($B$4="",P'+r+',IF('+(i+1)+'>'+e('D4')+',"",IFERROR(INDEX($P$40:$P$539,MATCH('+(i+1)+','+P('H')+',0)),"")))');
}
f(guide,'V4','=MAX($V$40:$V$539)');
for(let i=0;i<200;i++){
 const r=40+i,h='MATCH('+e('R'+r)+','+V('A')+',0)';
 f(guide,'N'+r,'=IFERROR(IF('+e('R'+r)+'="","",TEXT(INDEX('+V('D')+','+h+'),"yyyy-mm-dd")&" "&TEXT(INDEX('+V('E')+','+h+'),"hh:mm")&"～"&TEXT(INDEX('+V('F')+','+h+'),"hh:mm")&" "&INDEX('+V('H')+','+h+')&" "&INDEX('+V('I')+','+h+')&"名 （予約"&'+e('R'+r)+'&"）"),"")');
 for(const [a,b] of [['R','P'],['S','Q']])f(guide,a+r,show(b+r));
 f(guide,'W'+r,'=IF('+e('A'+r)+'="","",TEXT('+e('B'+r)+',"[h]:mm")&"～"&TEXT('+e('C'+r)+',"[h]:mm"))');

}
for(let i=0;i<90;i++)f(guide,'Q'+(40+i),'=IF(OR('+e('O'+(40+i))+'="",'+e('O'+(40+i))+'>'+e('U6')+'),"",'+e('O'+(40+i))+')');
guide.getRange('T40:T'+(39+rel.length)).values=rel.map(x=>[x]);
guide.getRange('U40:U'+(39+visitorLimit)).values=Array.from({length:visitorLimit},(_,i)=>[i+1]);
guide.getRange('Q40:Q129').setNumberFormat('yyyy-mm-dd');guide.getRange('R40:S239').setNumberFormat('[h]:mm');
for(const [a,r] of [['B4','$M$17:$M$516'],['B9','$N$40:$N$239'],['B15','$Q$40:$Q$129'],['B16','$Z$40:$Z$239'],['B17','$R$40:$R$239'],['B18','$S$40:$S$239'],['B20','$T$40:$T$'+(39+rel.length)],['B21','$U$40:$U$'+(39+visitorLimit)]])dv(guide,a,r);
f(ui,'B4','=IF(\'受付\'!B4="","",IF(\'受付\'!$V$4>0,INDEX('+P('B')+',\'受付\'!$V$4),\'受付\'!B4))');
for(const [a,b] of [['B10','B15'],['H10','B20'],['J10','B21']])f(ui,a,'=IF(\'受付\'!'+b+'="","",\'受付\'!'+b+')');
for(const [a,b,c] of [['D10','B17','B'],['F10','B18','C']])f(ui,a,'=IF($H$6="看取り",IF(\'受付\'!'+b+'="","",\'受付\'!'+b+'),IFERROR(IF(\'受付\'!B16="","",INDEX($'+c+'$40:$'+c+'$239,MATCH(\'受付\'!B16,\'受付\'!$W$40:$W$239,0))),""))');
f(ui,'B13','=IFERROR(IF(\'受付\'!B9="","",INDEX($R$40:$R$239,MATCH(\'受付\'!B9,\'受付\'!$N$40:$N$239,0))),"")');
for(const s of [people,schedule,policy,visits,cal,month]){
 cell(s,'A1','受付へ');s.getRange('A1:B1').format.fill=light;s.getRange('A1:B1').format.rowHeight=23;
}

// Stable sheet order in formulas.json, whatever order the sheets were first touched in.
function formulasJson(){
  const order=['氏名検索','日時管理','受付','月間カレンダー','予約管理','月間予約一覧','入居者管理'];
  const names=[...order.filter(n=>n in allFormulas),...Object.keys(allFormulas).filter(n=>!order.includes(n))];
  return JSON.stringify(Object.fromEntries(names.map(n=>[n,allFormulas[n]])),null,2);
}
if(formulasOnly){
  for(const [file,generated] of [['formulas.json',formulasJson()],['capacity_arrays.json',JSON.stringify(histograms,null,2)]]){
    const target=path.join(root,'src',file);
    if(process.argv.includes('--check')){
      const committed=await fs.readFile(target,'utf8');
      if(committed!==generated){console.error(file+' is out of date. Run: node src/build.mjs --formulas-only');process.exit(1);}
      console.log(file+' is up to date');
    }else{
      await fs.writeFile(target,generated);
      console.log('wrote '+file);
    }
  }
  process.exit(0);
}
console.log('write formula batches');
for(const [sheet,formulas] of demoFormulas){
 const byCol=new Map();
 for(const [addr,formula] of formulas){
   const [,c,r]=addr.match(/^([A-Z]+)([0-9]+)$/);
   if(!byCol.has(c))byCol.set(c,[]);
   byCol.get(c).push([Number(r),formula]);
 }
 for(const [c,rows] of byCol){
   let first=0,last=0,values=[];
   const flush=()=>{if(values.length)sheet.getRange(c+first+':'+c+last).formulas=values;};
   for(const [r,f] of rows.sort((a,b)=>a[0]-b[0])){
     if(values.length && r!==last+1){flush();values=[];}
     if(!values.length)first=r;
     last=r;values.push([f]);
   }
   flush();
 }
}
console.log('recalculate');
w.recalculate();
console.log((await w.inspect({kind:'table',range:'氏名検索!A3:K11',include:'values,formulas',tableMaxRows:9,tableMaxCols:11,maxChars:6000})).ndjson);
console.log((await w.inspect({kind:'table',range:'月間カレンダー!A3:G15',include:'values',tableMaxRows:13,tableMaxCols:7})).ndjson);
console.log((await w.inspect({kind:'table',range:'月間予約一覧!A7:H12',include:'values',tableMaxRows:6,tableMaxCols:8})).ndjson);
console.log((await w.inspect({kind:'table',range:'氏名検索!A40:F46',include:'values',tableMaxRows:7,tableMaxCols:6})).ndjson);
console.log("error scan",(await w.inspect({kind:"match",searchTerm:"#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!",options:{useRegex:true,maxResults:10}})).ndjson);
if(process.env.VISIT_TEST_CAPACITY!=='1')for(const [s,r,n] of [[guide,'A1:F38','guide'],[ui,'A1:K22','main'],[cal,'A1:G30','calendar'],[month,'A1:H13','month-list'],[ui,'A38:K47','slots'],[people,'A1:F15','resident'],[schedule,'A1:I17','schedule'],[policy,'A1:D12','policy'],[visits,'A1:J15','reservations']]){
 const image=await w.render({sheetName:s.name,range:r,scale:1,format:'png'});await fs.writeFile(path.join(root,'dist/v020-'+n+'.png'),new Uint8Array(await image.arrayBuffer()));
}
if(process.env.VISIT_TEST_RESIDENTS==='1'){
  const check=(label,actual,expected)=>{if(actual!==expected)throw Error(label+": "+actual+" != "+expected);};
  const checkSearch=(query,count,id)=>{
    cell(guide,'B4',query);w.recalculate();
    check(query+" count",ui.getRange('D4').values[0][0],count);
    check(query+" id",ui.getRange('L6').values[0][0],id);
  };
  checkSearch("北村",5,"");
  checkSearch("kitamura shoichi",3,"");
  const choices=guide.getRange('M17:M19').values.map(r=>r[0]);
  check("separate candidate labels",new Set(choices).size,3);
  check("room flower",choices[0].includes("居室：花"),true);
  check("room sea",choices[1].includes("居室：海"),true);
  check("room omitted",choices[2].includes("居室"),false);
  for(let i=0;i<choices.length;i++){
    cell(guide,'B4',choices[i]);w.recalculate();
    check("selected duplicate "+i,ui.getRange('L6').values[0][0],101+i);
    check("selected room "+i,ui.getRange('M6').values[0][0],["花","海",""][i]);
    check("selected summary room "+i,guide.getRange('B5').values[0][0].includes("居室"),i<2);
  }
  checkSearch(pp[105][1],2,"");
  const pair=guide.getRange('M17:M18').values.map(r=>r[0]);
  check("affiliation only pair",new Set(pair).size,2);
  check("no room on affiliation pair",pair.some(v=>v.includes("居室")||v.includes("識別")),false);
  cell(people,'G108',null);cell(people,'G109',null);
  checkSearch("北村正一",3,"");
  const fallback=guide.getRange('M17:M18').values.map(r=>r[0]);
  check("fallback ID 101",fallback[0].includes("識別 101"),true);
  check("fallback ID 102",fallback[1].includes("識別 102"),true);
  cell(people,'G108',"花");cell(people,'G109',"海");
  checkSearch("菊地 "+pp.at(-1)[3].split(" ")[1],1,200);
  cell(guide,'B4','山田');w.recalculate();
  console.log("200 residents, five matches, three homonyms and last row verified");
}
if(process.env.VISIT_TEST_SAMPLE==='1'){
cell(guide,'B4','佐藤');w.recalculate();console.log("single-name",ui.getRange('L6').values,ui.getRange('D6').values);
function assertion(label,actual,expected){console.log(label,actual);if(actual!==expected)throw Error(label+": expected "+expected+" got "+actual);}
cell(guide,'B4','山田');w.recalculate();
assertion("partial count",ui.getRange('D4').values[0][0],2);
assertion("ambiguous not selected",ui.getRange('L6').values[0][0],"");
for(const [query,count,id] of [
  ["ヤマダ",2,""],["ヤマダタロウ",1,1],["ハナコ　山田",1,2],["taro ヤマ",1,1],
  ["yamada",2,""],["yama taro",1,1],["taro yama",1,1],
  ["山田　太郎",1,1],["山田 HANAKO",1,2],["  YAMADA   TARO  ",1,1],
  ["tamura sanae",1,100],["若干存在しない",0,""],["*",0,""],
  ["yama taro a a a a a a a",0,""],["　 ",0,""]
]){
  cell(guide,"B4",query);w.recalculate();
  assertion("query "+query+" count",ui.getRange("D4").values[0][0],count);
  assertion("query "+query+" id",ui.getRange("L6").values[0][0],id);
}
cell(guide,"B4","山田");w.recalculate();

assertion("unselected visibility",guide.getRange("V7").values[0][0],0);
const candidate=guide.getRange('M18').values[0][0];
console.log("filtered names",guide.getRange('M17:M19').values);
cell(guide,'B4',candidate);w.recalculate();
assertion("same field selection",ui.getRange('L6').values[0][0],2);
assertion("look exception",guide.getRange("V7").values[0][0],1);
assertion("look time fields",guide.getRange("V8").values[0][0],1);
cell(guide,"B4","山田太郎");w.recalculate();
assertion("future blocks new section",guide.getRange("V7").values[0][0],0);
assertion("future shows cancellation",guide.getRange("V6").values[0][0],1);
cell(guide,'B4','佐藤');w.recalculate();
assertion("single ID",ui.getRange('L6').values[0][0],6);
const minimumGap=ui.getRange('H7').values[0][0];
assertion("date list first without search",ui.getRange('O40').values[0][0],minimumGap);
cell(ui,'L5',6);cell(ui,'M5',ui.getRange('B4').values[0][0]);cell(ui,'P5',serial('2026-12-24'));w.recalculate();
assertion("date list starts at searched day",guide.getRange('Q40').values[0][0],serial('2026-12-24'));
assertion("date list clips at upper bound",ui.getRange('O129').values[0][0],"");
cell(ui,'L5',0);w.recalculate();assertion("stale searched date ignored",ui.getRange('O40').values[0][0],minimumGap);
cell(ui,'P5',null);
cell(guide,'B15',serial('2026-12-20'));w.recalculate();assertion("gap",ui.getRange('B11').values[0][0],"面会間隔不足");
cell(guide,'B15',serial('2026-12-22'));w.recalculate();assertion("available",ui.getRange('B11').values[0][0],"可能");
assertion("show visitor fields",guide.getRange("V9").values[0][0],1);
assertion("ready registration",guide.getRange("V10").values[0][0],1);
cell(guide,"B20","");w.recalculate();assertion("missing relation blocks register",guide.getRange("V10").values[0][0],0);cell(guide,"B20",rel[0]);
cell(guide,'B16','11:00～11:30');w.recalculate();assertion("full",ui.getRange('B11').values[0][0],"満枠");
cell(guide,'B15',serial('2026-12-25'));w.recalculate();assertion("closed",ui.getRange('B11').values[0][0],"日時除外");
cell(guide,'B4','山田花子');w.recalculate();
assertion("selected calendar id",cal.getRange('H4').values[0][0],2);
assertion("calendar all count selected",cal.getRange('F3').values[0][0],48);
assertion("calendar first booking id",cal.getRange('N9').values[0][0],2);
assertion("calendar other booking id",cal.getRange('I17').values[0][0],1);
assertion("monthly selected id",month.getRange('J4').values[0][0],2);
assertion("monthly other booking id",month.getRange('J15').values[0][0],1);
cell(guide,'B4','');w.recalculate();
assertion("calendar all count no selection",cal.getRange('F3').values[0][0],48);
assertion("no selected id",cal.getRange('H4').values[0][0],"");
assertion("no selected next slot",cal.getRange('D4').values[0][0],"");
assertion("monthly all count no selection",month.getRange('F3').values[0][0],48);
cell(guide,'B4','山田花子');w.recalculate();assertion("end-of-life",ui.getRange('L7').values[0][0],"随時可（看取り）");assertion("end-of-life date list starts today",ui.getRange("O40").values[0][0],serial("2026-12-19"));
// Test the shared upper bound for both status branches, blank vs zero, and navigation.
const todaySerial=serial("2026-12-19");
function upper(expected,label){w.recalculate();assertion(label,ui.getRange("U6").values[0][0],expected);}
upper(todaySerial+90,"relative horizon");
cell(policy,"B12",todaySerial+10);upper(todaySerial+10,"earlier absolute date");
cell(policy,"B11",0);upper(todaySerial,"zero means today");
cell(policy,"B11",null);upper(todaySerial+10,"absolute only");
cell(policy,"B12",null);upper(serial("9999-12-31"),"both blank");
cell(policy,"B11",90);cell(policy,"B12",todaySerial+1);w.recalculate();
cell(guide,"B15",todaySerial+2);cell(guide,"B17",time("10:30"));cell(guide,"B18",time("11:00"));w.recalculate();
assertion("look exception obeys horizon",ui.getRange("B11").values[0][0],"予約可能期間外");
cell(guide,"B15",todaySerial+1);w.recalculate();assertion("inclusive horizon",ui.getRange("B11").values[0][0],"可能（看取り）");
cell(policy,"B12",null);
cell(cal,"B3",serial("2026-11-19"));w.recalculate();
assertion("historical calendar start",month.getRange("B3").values[0][0],serial("2026-11-19"));
assertion("historical calendar end",cal.getRange("D3").values[0][0],todaySerial-1);
assertion("historical rolling count",cal.getRange("F3").values[0][0],20);
cell(cal,"B3",serial("2026-11-01"));w.recalculate();
assertion("November completed sample count",cal.getRange("F3").values[0][0],24);
assertion("November first sample completed",month.getRange("H8").values[0][0],"実施済み");
const prevImage=await w.render({sheetName:cal.name,range:"A1:G54",scale:1,format:"png"});
await fs.writeFile(path.join(root,"dist/v0171-november.png"),new Uint8Array(await prevImage.arrayBuffer()));
cell(cal,"B3",serial("2027-02-19"));w.recalculate();
assertion("future calendar start",month.getRange("B3").values[0][0],serial("2027-02-19"));
cal.getRange("B3").formulas=[["=TODAY()"]];w.recalculate();
cell(guide,'B4','鈴木');w.recalculate();assertion("hospitalized",ui.getRange('L7').values[0][0],"対象者状態で不可");
cell(guide,'B15',serial('2026-12-20'));cell(guide,'B16','10:30～11:00');
cell(guide,'B4','山');w.recalculate();console.log("stale-search",ui.getRange('L6').values);
cell(guide,'B4','山田');w.recalculate();
}
if(process.env.VISIT_TEST_CAPACITY==='1'){
 const check=(label,actual,expected)=>{console.log(label,actual);if(actual!==expected)throw Error(label+": expected "+expected+" got "+actual);};
 const day=serial(new Date(Date.now()+60*86400000).toISOString().slice(0,10));
 const date=new Date((day-25569)*86400000); const when=date.getUTCDay()===1?day+1:day;
 const slotRows=ss.map((r,i)=>({r,i:i+8})).filter(({r})=>r[6]==='slot'&&r[3]===time('10:30'));
 const general=ss.findIndex(r=>r[6]==='capacity'&&!r[1]&&!r[2])+8;
 for(const {i} of slotRows)cell(schedule,'H'+i,2);
 cell(schedule,'H'+general,3);
 visits.getRange('A8:L9').values=[
   ['TEST-A',2,'架空',when,time('10:30'),time('10:45'),'ユニット','子',1,'予約済み','',''],
   ['TEST-B',3,'架空',when,time('10:45'),time('11:00'),'ユニット','子',1,'予約済み','','']
 ];
 cell(guide,'B4','北村正一 / 従来 / 通常 / 居室：花');
 cell(guide,'B15',when);cell(guide,'B16','10:30～11:00');w.recalculate();
 check("capacity fixture resident",ui.getRange('L6').values[0][0],101);
 const slotIndex=guide.getRange('W40:W59').values.findIndex(r=>r[0]==='10:30～11:00');
 if(slotIndex<0)throw Error("fixture slot missing");
 const r=40+slotIndex;
 console.log("capacity diagnostic",schedule.getRange("A16:Q18").values,ui.getRange("AA638:AF638").values);
 check("actual simultaneous total",ui.getRange('AI'+r).values[0][0],2);
 check("shared remaining label",ui.getRange('AJ'+r).values[0][0],"ユニット:(1)  従来:1+(1)");
 check("capacity booking allowed",ui.getRange('B11').values[0][0],"可能");
 const guideText=()=>guide.getRange('A110').values[0][0];
 cell(guide,'B16','');cell(guide,'B20','');cell(guide,'B21','');w.recalculate();
 check("guide time",guideText(),"時間枠を選択してください");
 cell(guide,'B16','10:30～11:00');w.recalculate();
 check("guide relation",guideText(),"続柄を選択してください");
 cell(guide,'B20',rel[0]);w.recalculate();
 check("guide visitors",guideText(),"人数を選択してください");
 cell(guide,'B21',2);w.recalculate();
 check("guide confirm",guideText(),"予約を確定");
 check("ready gate",guide.getRange('V10').values[0][0],1);
 const footer=await w.render({sheetName:guide.name,range:"A98:F110",scale:1,format:"png"});
 await fs.writeFile(path.join(root,'dist/v0261-footer.png'),new Uint8Array(await footer.arrayBuffer()));

 const image=await w.render({sheetName:guide.name,range:"A27:F32",scale:1,format:"png"});
 await fs.writeFile(path.join(root,'dist/v026-capacity.png'),new Uint8Array(await image.arrayBuffer()));
 cell(schedule,'H'+general,1);w.recalculate();
 check("total limit applies",ui.getRange('B11').values[0][0],"満枠");
 check("total limit remaining",ui.getRange('AI'+r).values[0][0],0);
 for(const {r,i} of slotRows)cell(schedule,'H'+i,r[7]);
 cell(schedule,'H'+general,ss[general-8][7]);visits.getRange('A8:L9').values=vv.slice(0,2);
 cell(guide,'B4','山田');cell(guide,'B15',serial('2026-12-20'));cell(guide,'B16','10:30～11:00');w.recalculate();
}
await fs.writeFile(path.join(root,'src','formulas.json'),formulasJson());
await fs.writeFile(path.join(root,'src','capacity_arrays.json'),JSON.stringify(histograms,null,2));
const output=await SpreadsheetFile.exportXlsx(w);await output.save(path.join(root,'dist','面会管理_template.xlsx'));
