import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {Workbook,SpreadsheetFile} from '@oai/artifact-tool';
const root=path.resolve(path.dirname(fileURLToPath(import.meta.url)),'..');
const version=(await fs.readFile(path.join(root,'VERSION'),'utf8')).trim();
const w=Workbook.create();
const [guide,ui,people,schedule,policy,visits,cal,month]=['受付ガイド','氏名検索','入居者管理','日時管理','制約設定','予約管理','月間カレンダー','月間予約一覧'].map(n=>w.worksheets.add(n));
const limits={people:507,schedule:207,policy:20,visits:3007};
const dark='#254A59', amber='#FFF4D8', light='#E7EFF2';
const col=(i)=>String.fromCharCode(65+i);
const cell=(s,a,v)=>s.getRange(a).values=[[v]];
const allFormulas={}; const f=(s,a,v)=>{(allFormulas[s.name]??={})[a]=v;if(s!==ui || !/^(?:[A-F]|[P-R])(\d+)$/.test(a) || Number(a.slice(1))<=59)s.getRange(a).formulas=[[v.replace(/\$507|\$207|\$3007/g,()=>'$37')]];};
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
const jp={alive:'通常',end_of_life:'看取り',hospitalized:'入院中',discharged:'退所済み',deceased:'死亡',booked:'予約済み',completed:'実施済み',cancelled:'取消',no_show:'来訪なし'};
async function read(name){const raw=await fs.readFile(path.join(root,'sample_data',name+'.csv'),'utf8');return raw.replace(/^\uFEFF/,'').trim().split(/\r?\n/).slice(1).map(l=>l.split(','));}
function db(s,title,widths,headers,rows,last,editable){
  setup(s,widths,24);heading(s,title);cell(s,'A4','DB操作');cell(s,'B4','新規追加');cell(s,'C4','DB保存');cell(s,'D4','戻る');
  header(s,'A7:'+col(headers.length-1)+'7');s.getRange('A7:'+col(headers.length-1)+'7').values=[headers];
  if(rows.length)s.getRange('A8:'+col(headers.length-1)+(7+rows.length)).values=rows;
  if(editable)input(s,'B8:'+col(headers.length-1)+'24');
  s.freezePanes.freezeRows(7);
}
console.log('start data');
const pp=(await read('resident_master')).map(r=>[+r[0],r[1],r[2],jp[r[3]]]);
const ss=(await read('visit_schedule')).map(r=>[+r[0],serial(r[1]),r[2]||null,time(r[3]),time(r[4]),r[5],r[6],r[7]?+r[7]:null,r[8]||null]);
const pol=(await read('visit_policy')).map(r=>[r[0],isNaN(Number(r[1]))?r[1]:+r[1],r[2]]);
const vv=(await read('visit_reservations')).map(r=>[+r[0],+r[1],serial(r[2]),time(r[3]),time(r[4]),r[5],r[6],+r[7],jp[r[8]]]);
db(people,'入居者管理',[12,25,18,20,12],['ID','氏名','所属','状態'],pp,limits.people,true);
db(schedule,'日時管理',[10,16,14,14,14,18,15,12,34,13,13],['ID','日付','曜日','開始','終了','所属','ルール','定員','説明'],ss,limits.schedule,true);
db(policy,'制約設定',[27,20,66,15],['設定キー','設定値','説明'],pol,limits.policy,true);
db(visits,'予約管理（閲覧）',[12,12,16,12,12,20,20,12,18,13],['予約ID','入居者ID','面会日','開始','終了','予約時所属','続柄','人数','状態'],vv,limits.visits,false);
cell(people,'A5','行を追加して氏名・所属・状態を編集する。');cell(schedule,'A5','open=営業時間 / slot=予約枠 / closed=除外。日付・曜日とも空欄なら毎日。');
cell(policy,'A5','clear_days=丸日数を空ける / date_difference=日付差');
cell(visits,'A5','予約登録・取消・実績確定は氏名検索画面で行う。');
people.getRange('C8:C507').dataValidation={rule:{type:'list',values:['従来','ユニット']}};
people.getRange('D8:D507').dataValidation={rule:{type:'list',values:['通常','看取り','入院中','退所済み','死亡']}};
schedule.getRange('C8:C207').dataValidation={rule:{type:'list',values:['MON','TUE','WED','THU','FRI','SAT','SUN']}};
schedule.getRange('F8:F207').dataValidation={rule:{type:'list',values:['ALL','従来','ユニット']}};
schedule.getRange('G8:G207').dataValidation={rule:{type:'list',values:['open','slot','closed']}};
schedule.getRange('B8:B207').setNumberFormat('yyyy-mm-dd');schedule.getRange('D8:E207').setNumberFormat('[h]:mm');
visits.getRange('C8:C3007').setNumberFormat('yyyy-mm-dd');visits.getRange('D8:E3007').setNumberFormat('[h]:mm');
setup(ui,[15,19,16,17,15,22,15,17,16,15,15],59);heading(ui,'面会管理 v'+version);
cell(ui,'A3','DB状態');cell(ui,'I3','月間カレンダー');ui.getRange('I3:K3').format.fill=light;cell(ui,'B3','DEMO');cell(ui,'D3','DEMO=架空データ、READY=CSV読込済');
cell(ui,'A4','対象者氏名');cell(ui,'B4','山田');input(ui,'B4');cell(ui,'C4','該当件数');
cell(ui,'A6','選択中');cell(ui,'L4',1);cell(ui,'M4','山田');cell(ui,'F4','候補を選択');cell(ui,'H4','次回枠を検索・入力');cell(ui,'A5','次回可能枠');cell(ui,'A6','選択中');cell(ui,'C6','氏名');cell(ui,'E6','所属');cell(ui,'G6','状態');
cell(ui,'A7','未来予約数');cell(ui,'C7','最終面会日');cell(ui,'E7','未確定の過去');cell(ui,'G7','最短面会日');
cell(ui,'A8','氏名は部分入力またはリスト。複数候補は氏名行から選択。予約欄はリストまたは枠選択。');
cell(ui,'A9','予約登録・日時判定');header(ui,'A9:K9');
ui.getRange('A10:K10').values=[['面会日',serial('2026-12-20'),'開始',time('10:30'),'終了',time('11:00'),'続柄','長男','人数',2,null]];
['B10','D10','F10','H10','J10'].forEach(x=>input(ui,x));ui.getRange('B10').setNumberFormat('yyyy-mm-dd');ui.getRange('D10').setNumberFormat('[h]:mm');ui.getRange('F10').setNumberFormat('[h]:mm');
cell(ui,'A11','判定');cell(ui,'A12','予約登録');cell(ui,'C12','DB再読込');cell(ui,'E12','入居者管理');cell(ui,'G12','日時管理');cell(ui,'I12','制約設定');
cell(ui,'A13','予約ID');input(ui,'B13');cell(ui,'C13','変更状態');cell(ui,'D13','取消');input(ui,'D13');
ui.getRange('D13').dataValidation={rule:{type:'list',values:['取消','実施済み','来訪なし']}};
cell(ui,'E13','状態更新');cell(ui,'G13','予約一覧');cell(ui,'I13','枠を選択');
cell(ui,'A15','氏名検索候補（先頭20件）');cell(ui,'F15','今後の面会予約（先頭20件）');
ui.getRange('A16:D16').values=[['候補','氏名','所属','状態']];header(ui,'A16:D16');
ui.getRange('F16:K16').values=[['予約ID','面会日','開始','終了','続柄','人数']];header(ui,'F16:K16');
cell(ui,'A38','選択日の基本時間枠');cell(ui,'F38','時間枠の行を選択して「枠を選択」');
ui.getRange('A39:F39').values=[['枠ID','開始','終了','定員','判定','予約済組数']];header(ui,'A39:F39');
// Native drop-down lists. Typed partial names remain supported; other values
// are validated again at reservation registration and CSV save.
const dv=(sh,addr,formula1)=>sh.getRange(addr).dataValidation={rule:{type:'list',formula1}};
const rel=['配偶者','長男','次男','長女','次女','子','孫','兄弟姉妹','親族','家族','友人','その他'];
ui.getRange('T40:T51').values=rel.map(x=>[x]);
ui.getRange('U40:U59').values=Array.from({length:20},(_,i)=>[i+1]);
for(let i=0;i<90;i++)f(ui,'O'+(40+i),'=TODAY()+'+i);
ui.getRange('O40:O129').setNumberFormat('yyyy-mm-dd');
ui.getRange('P40:Q239').setNumberFormat('[h]:mm');
for(const [addr,range] of [['B4','$S$40:$S$539'],['B10','$O$40:$O$129'],['D10','$P$40:$P$239'],['F10','$Q$40:$Q$239'],['H10','$T$40:$T$51'],['J10','$U$40:$U$59'],['B13','$R$40:$R$239']])dv(ui,addr,range);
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
f(ui,'L6','=IFERROR(IF(AND('+ready+',$D$4=1),INDEX('+P('A')+',MATCH(1,'+P('E')+',0)),IF(AND('+ready+',$D$4>1,$B$4=$M$4,ISNUMBER($L$4),COUNTIFS('+P('A')+',$L$4,'+P('E')+',">0")=1),$L$4,"")),"")');
f(ui,'B6','=IF($L$6="","未選択","選択済")');
f(ui,'U5','=EDATE(TODAY(),1)');
f(ui,'B5','=IF($L$6="","対象者を選択",IF($L$7<>"",$L$7,IF(AND($L$5=$L$6,$M$5=$B$4),$N$5,"対象選択時に検索・再検索可")))');
const find=c=>'INDEX('+P(c)+',MATCH($L$6,'+P('A')+',0))';
f(ui,'D6','=IF('+valid+','+find('B')+',"")');f(ui,'F6','=IF('+valid+','+find('C')+',"")');f(ui,'H6','=IF('+valid+','+find('D')+',"")');
f(ui,'B7','=IF('+valid+',COUNTIFS('+V('B')+',$L$6,'+V('C')+',">="&TODAY(),'+V('I')+',"予約済み"),"")');
// helper completed date avoids modern MAXIFS dependency
const last='MAX('+V('K')+')';
f(ui,'D7','=IF('+valid+',IF('+last+'=0,"",'+last+'),"")');ui.getRange('D7').setNumberFormat('yyyy-mm-dd');
f(ui,'F7','=IF('+valid+',COUNTIFS('+V('B')+',$L$6,'+V('C')+',"<"&TODAY(),'+V('I')+',"予約済み"),"")');
const gap='VLOOKUP("min_gap_days",'+Q+',2,FALSE)',mode='VLOOKUP("gap_mode",'+Q+',2,FALSE)',max='VLOOKUP("max_future_bookings",'+Q+',2,FALSE)';
f(ui,'H7','=IF('+valid+',IF($D$7="","",IFERROR($D$7+'+gap+'+IF('+mode+'="clear_days",1,0),"設定エラー")),"")');ui.getRange('H7').setNumberFormat('yyyy-mm-dd');
// Ranks are worksheet row numbers, so SMALL/INDEX works without dynamic arrays.
cell(people,'E7','検索行');people.getRange('E8:E37').formulas=Array.from({length:30},(_,i)=>{let r=i+8;return ['=IF(AND(A'+r+'<>"",\'氏名検索\'!$B$4<>"",ISNUMBER(FIND(\'氏名検索\'!$B$4,B'+r+'))),COUNTIF($E$7:E'+(r-1)+',">0")+1,0)']});
f(ui,'D4','=IF('+ready+',COUNTIF('+P('E')+',">0"),"")');
cell(visits,'J7','未来予約行');cell(visits,'K7','最終実績用');cell(visits,'L7','更新対象行');
visits.getRange('J8:L37').formulas=Array.from({length:30},(_,i)=>{let r=i+8;return ['=IF(AND(A'+r+'<>"",B'+r+'=\'氏名検索\'!$L$6,C'+r+'>=TODAY(),I'+r+'="予約済み"),COUNTIF($J$7:J'+(r-1)+',">0")+1,0)','=IF(AND(A'+r+'<>"",B'+r+'=\'氏名検索\'!$L$6,C'+r+'<=TODAY(),I'+r+'="実施済み"),C'+r+',0)','=IF(AND(A'+r+'<>"",B'+r+'=\'氏名検索\'!$L$6,I'+r+'="予約済み"),COUNTIF($L$7:L'+(r-1)+',">0")+1,0)']});
cell(schedule,'J7','適用行');cell(schedule,'K7','枠行');
schedule.getRange('J8:K37').formulas=Array.from({length:30},(_,i)=>{let r=i+8;return ['=IF(AND(A'+r+'<>"",OR(B'+r+'="",B'+r+'=\'氏名検索\'!$B$10),OR(C'+r+'="",C'+r+'=CHOOSE(WEEKDAY(\'氏名検索\'!$B$10,2),"MON","TUE","WED","THU","FRI","SAT","SUN")),OR(F'+r+'="ALL",F'+r+'=\'氏名検索\'!$F$6)),1,0)','=IF(AND(J'+r+'=1,G'+r+'="slot",F'+r+'=\'氏名検索\'!$F$6),COUNTIF($K$7:K'+(r-1)+',">0")+1,0)']});
for(let i=0;i<20;i++){
 let r=17+i, idx=i+1;
 f(ui,'A'+r,'=IF(L'+r+'="","",'+idx+')');
 for(const [target,c] of [['L','A'],['B','B'],['C','C'],['D','D']])f(ui,target+r,'=IF(AND('+ready+',COUNTIF('+P('E')+',">0")>='+idx+'),INDEX('+P(c)+',MATCH('+idx+','+P('E')+',0)),"")');
 for(const [target,c] of [['F','A'],['G','C'],['H','D'],['I','E'],['J','G'],['K','H']])f(ui,target+r,'=IF(AND('+valid+',COUNTIF('+V('J')+',">0")>='+idx+'),INDEX('+V(c)+',MATCH('+idx+','+V('J')+',0)),"")');
 let t=40+i;
 for(const [target,c] of [['A','A'],['B','D'],['C','E'],['D','H']])f(ui,target+t,'=IF(AND('+valid+',COUNTIF('+S('K')+',">0")>='+idx+'),INDEX('+S(c)+',MATCH('+idx+','+S('K')+',0)),"")');
}
for(let i=20;i<200;i++){
 let t=40+i, idx=i+1;
 for(const [target,c] of [['A','A'],['B','D'],['C','E'],['D','H']])f(ui,target+t,'=IF(AND('+valid+',COUNTIF('+S('K')+',">0")>='+idx+'),INDEX('+S(c)+',MATCH('+idx+','+S('K')+',0)),"")');
}
for(let i=0;i<500;i++){
 const a='S'+(40+i),r=8+i,formula="=IF('入居者管理'!A"+r+'="","",\'入居者管理\'!B'+r+')';
 if(i<30)f(ui,a,formula);else (allFormulas[ui.name]??={})[a]=formula;
}
for(let i=0;i<200;i++){
 const r=40+i;
 f(ui,'P'+r,'=IF($H$6="看取り",IF('+i+'<96,'+i+'/96,""),IF(A'+r+'="","",B'+r+'))');
 f(ui,'Q'+r,'=IF($H$6="看取り",IF('+i+'<96,'+(i+1)+'/96,""),IF(A'+r+'="","",C'+r+'))');
 f(ui,'R'+r,'=IFERROR(IF(AND('+valid+',COUNTIF('+V('L')+',">0")>='+ (i+1) +'),INDEX('+V('A')+',MATCH('+(i+1)+','+V('L')+',0)),""),"")');
}
ui.getRange('G17:G36').setNumberFormat('yyyy-mm-dd');ui.getRange('H17:I36').setNumberFormat('[h]:mm');ui.getRange('B40:C239').setNumberFormat('[h]:mm');
const open=(a,b)=>'COUNTIFS('+S('J')+',1,'+S('G')+',"open",'+S('D')+',"<="&'+a+','+S('E')+',">="&'+b+')';
const close=(a,b)=>'COUNTIFS('+S('J')+',1,'+S('G')+',"closed",'+S('D')+',"<"&'+b+','+S('E')+',">"&'+a+')';
const slot=(a,b)=>'COUNTIFS('+S('J')+',1,'+S('G')+',"slot",'+S('F')+',$F$6,'+S('D')+','+a+','+S('E')+','+b+')';
const capacity=(a,b)=>'SUMIFS('+S('H')+','+S('J')+',1,'+S('G')+',"slot",'+S('F')+',$F$6,'+S('D')+','+a+','+S('E')+','+b+')';
const occupancy=(a,b)=>['予約済み','実施済み'].map(status=>'COUNTIFS('+V('C')+',$B$10,'+V('F')+',$F$6,'+V('D')+',"<"&'+b+','+V('E')+',">"&'+a+','+V('I')+',"'+status+'")').join('+');
function decision(a,b){
 return '=IFERROR(IF(NOT('+valid+'),"対象者未選択",IF(OR($H$6="入院中",$H$6="退所済み",$H$6="死亡"),"対象者状態で不可",IF(NOT(AND(ISNUMBER($B$10),ISNUMBER('+a+'),ISNUMBER('+b+'),'+a+'>=0,'+b+'<=1,'+b+'>'+a+',$B$10+'+a+'>=NOW())),"日時入力確認",IF($H$6="看取り","可能（看取り）",IF($H$6<>"通常","状態不明",IF('+slot(a,b)+'<>1,"基本枠不一致",IF('+open(a,b)+'=0,"営業時間外",IF('+close(a,b)+'>0,"日時除外",IF($B$7>='+max+',"未来予約あり",IF(AND($D$7<>"",$B$10<$H$7),"面会間隔不足",IF(('+occupancy(a,b)+')>='+capacity(a,b)+',"満枠","可能"))))))))))),"設定・データ確認")';
}
f(ui,'L7','=IFERROR(IF(NOT('+valid+'),"対象者未選択",IF($H$6="看取り","随時可（看取り）",IF($H$6<>"通常","対象者状態で不可",IF($B$7>='+max+',"未来予約あり","")))),"設定・データ確認")');
f(ui,'B11',decision('$D$10','$F$10'));
for(let r=40;r<=239;r++){f(ui,'E'+r,'=IF(A'+r+'="","",'+decision('B'+r,'C'+r).slice(1)+')');f(ui,'F'+r,'=IF(A'+r+'="","",'+occupancy('B'+r,'C'+r)+')')}
// Rolling calendar: TODAY through the day before the same calendar date next month.
const U=a=>"'氏名検索'!$"+a;
const validCalendar='OR('+U('B$3')+'="READY",'+U('B$3')+'="DEMO")';
setup(cal,[29,29,29,29,29,29,29],54);
heading(cal,'向こう1か月の面会予定');
cell(cal,'A3','期間');f(cal,'B3','=TODAY()');cell(cal,'C3','～');f(cal,'D3','='+U('U$5')+'-1');
cal.getRange('B3').setNumberFormat('yyyy-mm-dd');cal.getRange('D3').setNumberFormat('yyyy-mm-dd');
cell(cal,'E3','予定・実施件数');f(cal,'F3','=IF('+validCalendar+',COUNTIF('+V('M')+',">0"),"")');cell(cal,'G3','氏名検索へ');
cell(cal,'A4','強調対象者');f(cal,'H4','=IF(ISNUMBER('+U('L$6')+'),'+U('L$6')+',"")');f(cal,'B4','=IF(ISNUMBER($H$4),'+U('D$6')+',"指定なし（全員）")');cell(cal,'C4','次回可能枠');f(cal,'D4','=IF(ISNUMBER($H$4),'+U('B$5')+',"")');cell(cal,'G4','全件一覧');
cell(cal,'A5','全員の予約済み・実施済み（済）を表示。太字は強調対象者、緑は未登録の次回候補。1日5件を超える場合は全件一覧へ。');
cal.getRange('G3:G4').format.fill=light;cal.getRange('A3:G4').format.rowHeight=24;
header(cal,'A6:G6');cal.getRange('A6:G6').values=[['月','火','水','木','金','土','日']];
cell(visits,'M7','月間日別キー');cell(visits,'N7','入居者名');cell(visits,'O7','カレンダー表示');cell(visits,'P7','月間並び順');
for(let r=8;r<=37;r++){
  
  const cnt=(st,rangeEnd,earlier)=> 'COUNTIFS($C$8:$C'+(earlier?'$':'')+rangeEnd+',C'+r+',$D$8:$D'+(earlier?'$':'')+rangeEnd+','+(earlier?'"<"&D'+r:'D'+r)+',$I$8:$I'+(earlier?'$':'')+rangeEnd+',"'+st+'")';
  const rank=['予約済み','実施済み'].map(st=>cnt(st,3007,true)+'+'+cnt(st,r,false)).join('+');
  f(visits,'M'+r,'=IF(AND(A'+r+'<>"",OR(I'+r+'="予約済み",I'+r+'="実施済み"),C'+r+'>=TODAY(),C'+r+'<'+U('U$5')+'),C'+r+'*10000+'+rank+',0)');
  f(visits,'N'+r,'=IF(M'+r+'=0,"",IFERROR(INDEX('+P('B')+',MATCH(B'+r+','+P('A')+',0)),"入居者不明"))');
  f(visits,'O'+r,'=IF(M'+r+'=0,"",TEXT(D'+r+',"hh:mm")&"–"&TEXT(E'+r+',"hh:mm")&" "&N'+r+'&IF(I'+r+'="実施済み","（済）",""))');
  f(visits,'P'+r,'=IF(M'+r+'=0,0,COUNTIFS($M$8:$M$3007,">0",$M$8:$M$3007,"<"&M'+r+')+1)');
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
   f(cal,c+(row+1),'=IF(AND('+marker+','+a+'='+U('P$5')+'),"次回候補 "&TEXT('+U('Q$5')+',"hh:mm")&"～"&TEXT('+U('R$5')+',"hh:mm"),"")');
   for(let j=1;j<=5;j++){
     const display=c+(row+1+j), id=col(day+7)+(row+1+j);
     const lookup='MATCH('+a+'*10000+'+j+','+V('M')+',0)';
     f(cal,display,'=IF(OR('+a+'="",NOT('+validCalendar+')),"",IFERROR(INDEX('+V('O')+','+lookup+'),""))');
     f(cal,id,'=IF('+display+'="","",IFERROR(INDEX('+V('B')+','+lookup+'),""))');
   }
   const daily='COUNTIFS('+V('M')+',">"&'+a+'*10000,'+V('M')+',"<"&('+a+'+1)*10000)';
   f(cal,c+(row+7),'=IF(OR('+a+'="",NOT('+validCalendar+')),"",IF('+daily+'>5,"他"&('+daily+'-5)&"件（全件一覧）",""))');
 }
 cal.getRange('A'+(row+1)+':G'+(row+1)).conditionalFormats.addCustom('=A'+(row+1)+'<>""',{fill:'#D9F0DC',font:{bold:true,color:'#17602B'}});
 cal.getRange('A'+(row+2)+':G'+(row+6)).conditionalFormats.addCustom('=AND(ISNUMBER($H$4),H'+(row+2)+'=$H$4,A'+(row+2)+'<>"")',{font:{bold:true}});
 cal.getRange('A'+(row+7)+':G'+(row+7)).format.font={name:'Arial',size:10,color:'#754B0B'};
}
setup(month,[16,14,14,27,17,16,12,19,12],40);
heading(month,'月間予約一覧（全件・日時順）');
cell(month,'A3','期間');f(month,'B3',"='月間カレンダー'!B3");cell(month,'C3','～');f(month,'D3',"='月間カレンダー'!D3");cell(month,'E3','件数');f(month,'F3',"='月間カレンダー'!F3");cell(month,'H3','カレンダーへ');
month.getRange('B3').setNumberFormat('yyyy-mm-dd');month.getRange('D3').setNumberFormat('yyyy-mm-dd');
cell(month,'A4','強調対象者');f(month,'B4',"='月間カレンダー'!B4");f(month,'J4',"=IF(ISNUMBER('月間カレンダー'!H4),'月間カレンダー'!H4,\"\")");
cell(month,'A5','全員の予約済み・期間内の実施済みを日時順で掲載。太字は強調対象者。全件一覧ボタンから印刷範囲を更新。');
header(month,'A7:H7');month.getRange('A7:H7').values=[['日付','開始','終了','氏名','予約時所属','続柄','人数','状態']];
for(let r=8;r<=37;r++){
 f(month,'I'+r,'=IF(AND(ISNUMBER($F$3),ROW()-7<=$F$3),IFERROR(MATCH(ROW()-7,'+V('P')+',0),""),"")');
 f(month,'J'+r,'=IF($I'+r+'="","",INDEX('+V('B')+',$I'+r+'))');
 for(const [a,c] of [['A','C'],['B','D'],['C','E'],['D','N'],['E','F'],['F','G'],['G','H'],['H','I']])f(month,a+r,'=IF($I'+r+'="","",INDEX('+V(c)+',$I'+r+'))');
}
month.getRange('A8:H3007').conditionalFormats.addCustom('=AND(ISNUMBER($J$4),$J8=$J$4,$I8<>"")',{font:{bold:true}});
month.getRange('A8:A3007').setNumberFormat('yyyy-mm-dd');month.getRange('B8:C3007').setNumberFormat('[h]:mm');month.freezePanes.freezeRows(7);
for(const r of ['B11:B11','E40:E239']){ui.getRange(r).conditionalFormats.addCustom('=OR('+r.split(':')[0]+'="可能",'+r.split(':')[0]+'="可能（看取り）")',{fill:'#D9F0DC',font:{bold:true,color:'#17602B'}});}
ui.getRange('A12:K13').format.rowHeight=27;ui.getRange('A4:K4').format.rowHeight=27;ui.getRange('F4:K4').format.fill=light;ui.getRange('A5:K5').format.rowHeight=25;ui.getRange('A5:K5').format.fill='#E7EFF2';ui.getRange('A17:D36').conditionalFormats.addCustom('=AND($L17<>"",$L17=$L$6)',{fill:'#D9F0DC'});
for(const r of ['A12:B12','C12:D12','E12:F12','G12:H12','I12:K12','E13:F13','G13:H13','I13:K13']){ui.getRange(r).format.fill=light;}
ui.getRange('A38:K38').format.fill=light;

// Entry sheet: only navigation and guidance. Existing business logic stays on 氏名検索.
setup(guide,[12,12,12,12,3,12,12,12,3,12,12,12],24);
guide.getRange('A1:L24').format.rowHeight=21;
function panel(addr,label,{fill='#F2F5F6',ink=dark,bold=false,size=11,border=true}={}){
 const rr=guide.getRange(addr);rr.merge();rr.values=[[label]];
 rr.format={fill,font:{name:'Arial',size,bold,color:ink},horizontalAlignment:'center',verticalAlignment:'center',wrapText:true};
 if(border)rr.format.borders={preset:'outside',style:'thin',color:'#C4D2D7'};
}
function arrow(addr){panel(addr,'↓',{fill:'#FFFFFF',size:14,bold:true,border:false});}
panel('A2:H2','面会管理 v'+version,{fill:'#FFFFFF',bold:true,size:17,border:false});
guide.getRange('A2:L2').format.rowHeight=32;
panel('J2:L2','DB状態',{fill:'#FFFFFF',border:false});
panel('J3:L3','',{fill:'#F2F5F6',bold:true});
f(guide,'J3',"='氏名検索'!B3");
guide.getRange('J3:L3').conditionalFormats.addCustom('=$J$3="READY"',{fill:'#D9F0DC',font:{bold:true,color:'#17602B'}});
guide.getRange('J3:L3').conditionalFormats.addCustom('=AND($J$3<>"READY",$J$3<>"DEMO")',{fill:'#FCE9E7',font:{bold:true,color:'#A12820'}});
panel('A4:L4','何をしたいですか？',{fill:dark,ink:'#FFFFFF',bold:true,size:14});
guide.getRange('A4:L4').format.rowHeight=30;
for(const a of ['A5:D5','F5:H5','J5:L5'])arrow(a);
panel('A6:D7','面会の受付・予約',{fill:'#DCE9EE',bold:true,size:14});
panel('F6:H7','全員の予定確認',{fill:'#DCE9EE',bold:true,size:14});
panel('J6:L7','管理設定',{fill:'#E8EAED',bold:true,size:14});
panel('A8:D9','氏名検索を開く',{fill:'#E7EFF2',bold:true,size:13});
panel('F8:H9','月間カレンダーを開く',{fill:'#E7EFF2',bold:true,size:13});
panel('J8:L9','入居者管理',{fill:'#E7EFF2',bold:true,size:13});
arrow('A10:D10');arrow('F10:H10');
panel('A11:D12','氏名を入力し、対象者を選択');
panel('F11:H12','今日から1か月間の全員の面会予定を確認');
panel('J10:L11','入居者の所属・状態を更新',{fill:'#FFFFFF',border:false});
panel('J12:L13','日時管理',{fill:'#E7EFF2',bold:true,size:13});
arrow('A13:D13');arrow('F13:H13');
panel('A14:D15','状態・既存予約・次回可能枠を確認');
panel('F14:H15','カレンダーで確認・印刷');
panel('J14:L15','営業時間・面会枠・除外日を設定',{fill:'#FFFFFF',border:false});
arrow('A16:D16');arrow('F16:H16');
panel('A17:D18','新規予約：希望日時・続柄・人数を選択');
panel('F17:H18','5件超の日や全件印刷は「全件一覧」');
panel('J16:L17','制約設定',{fill:'#E7EFF2',bold:true,size:13});
panel('J18:L19','面会間隔・未来予約上限を設定',{fill:'#FFFFFF',border:false});
arrow('A19:D19');
panel('A20:D20','判定は可能？',{fill:dark,ink:'#FFFFFF',bold:true});
panel('A21:B21','可能 ↓',{fill:'#D9F0DC',ink:'#17602B',bold:true,border:false});
panel('C21:D21','不可 ↓',{fill:'#FFF4D8',ink:'#754B0B',bold:true,border:false});
panel('A22:B23','予約登録',{fill:'#D9F0DC',ink:'#17602B',bold:true});
panel('C22:D23','理由を確認し日時を再調整',{fill:'#FFF4D8',ink:'#754B0B'});
panel('F20:H23','対象者の予約を強調したいときは氏名検索からカレンダーを開く',{fill:'#F2F5F6'});
panel('J20:L23','編集後は各管理シートで「DB保存」',{fill:'#F2F5F6'});
panel('A24:L24','取消・実績確定は氏名検索から対象者の予約IDを選び「状態更新」。DBがREADYでない場合は再読込。',{fill:'#FFFFFF',border:false});
guide.getRange('A24:L24').format.rowHeight=28;
for(const s of [ui,people,schedule,policy,visits,cal,month]){
 cell(s,'A1','受付ガイドへ');s.getRange('A1:B1').format.fill=light;s.getRange('A1:B1').format.rowHeight=23;
}

console.log('recalculate');
w.recalculate();
console.log((await w.inspect({kind:'table',range:'氏名検索!A3:K11',include:'values,formulas',tableMaxRows:9,tableMaxCols:11,maxChars:6000})).ndjson);
console.log((await w.inspect({kind:'table',range:'月間カレンダー!A3:G15',include:'values',tableMaxRows:13,tableMaxCols:7})).ndjson);
console.log((await w.inspect({kind:'table',range:'月間予約一覧!A7:H12',include:'values',tableMaxRows:6,tableMaxCols:8})).ndjson);
console.log((await w.inspect({kind:'table',range:'氏名検索!A40:F46',include:'values',tableMaxRows:7,tableMaxCols:6})).ndjson);
console.log("error scan",(await w.inspect({kind:"match",searchTerm:"#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!",options:{useRegex:true,maxResults:10}})).ndjson);
for(const [s,r,n] of [[guide,'A1:L24','guide'],[ui,'A1:K22','main'],[cal,'A1:G30','calendar'],[month,'A1:H13','month-list'],[ui,'A38:K47','slots'],[people,'A1:D15','resident'],[schedule,'A1:I17','schedule'],[policy,'A1:D12','policy'],[visits,'A1:I15','reservations']]){
 const image=await w.render({sheetName:s.name,range:r,scale:1,format:'png'});await fs.writeFile(path.join(root,'../v060-'+n+'.png'),new Uint8Array(await image.arrayBuffer()));
}
if(process.env.VISIT_TEST_SAMPLE==='1'){
cell(ui,'B4','佐藤');w.recalculate();console.log("single-name",ui.getRange('L6').values,ui.getRange('D6').values);
function assertion(label,actual,expected){console.log(label,actual);if(actual!==expected)throw Error(label+": expected "+expected+" got "+actual);}
assertion("single ID",ui.getRange('L6').values[0][0],6);
cell(ui,'B10',serial('2026-12-20'));w.recalculate();assertion("gap",ui.getRange('B11').values[0][0],"面会間隔不足");
cell(ui,'B10',serial('2026-12-22'));w.recalculate();assertion("available",ui.getRange('B11').values[0][0],"可能");
cell(ui,'D10',time('11:00'));cell(ui,'F10',time('11:30'));w.recalculate();assertion("full",ui.getRange('B11').values[0][0],"満枠");
cell(ui,'B10',serial('2026-12-25'));w.recalculate();assertion("closed",ui.getRange('B11').values[0][0],"日時除外");
cell(ui,'B4','山田花子');w.recalculate();
assertion("selected calendar id",cal.getRange('H4').values[0][0],2);
assertion("calendar all count selected",cal.getRange('F3').values[0][0],2);
assertion("calendar first booking id",cal.getRange('N9').values[0][0],2);
assertion("calendar other booking id",cal.getRange('I17').values[0][0],1);
assertion("monthly selected id",month.getRange('J4').values[0][0],2);
assertion("monthly other booking id",month.getRange('J9').values[0][0],1);
cell(ui,'B4','');w.recalculate();
assertion("calendar all count no selection",cal.getRange('F3').values[0][0],2);
assertion("no selected id",cal.getRange('H4').values[0][0],"");
assertion("no selected next slot",cal.getRange('D4').values[0][0],"");
assertion("monthly all count no selection",month.getRange('F3').values[0][0],2);
cell(ui,'B4','山田花子');w.recalculate();assertion("end-of-life",ui.getRange('L7').values[0][0],"随時可（看取り）");
cell(ui,'B4','鈴木');w.recalculate();assertion("hospitalized",ui.getRange('L7').values[0][0],"対象者状態で不可");
cell(ui,'B10',serial('2026-12-20'));cell(ui,'D10',time('10:30'));cell(ui,'F10',time('11:00'));
cell(ui,'B4','山');w.recalculate();console.log("stale-search",ui.getRange('L6').values);
cell(ui,'B4','山田');w.recalculate();
}
await fs.writeFile(path.join(root,'src','formulas.json'),JSON.stringify(allFormulas,null,2));
const output=await SpreadsheetFile.exportXlsx(w);await output.save(path.join(root,'dist','面会管理_template.xlsx'));
