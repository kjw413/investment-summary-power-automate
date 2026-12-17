// 네트워크 없이 PAD에 공급하는 JS 본문을 모의 DOM에서 실행
const fs=require('node:fs'), assert=require('node:assert/strict'), path=require('node:path');
const base=__dirname, source=fs.readFileSync(path.join(base,"수집기.js"),'utf8');
const host=JSON.parse(fs.readFileSync(path.join(base,"portal.local.json"),"utf8").replace(/^\uFEFF/,"")).host;
const portal="/myoffice/ezportal/index_portal.aspx";
const popup="/myoffice/ezApproval/ReceivUI/Recev_Conn_Cross.aspx";
const afterReceipt="/myoffice/ezApproval/ReceivUI/Recev_End_Cross.aspx";
let tests=0,opens=[];
function check(a,b){assert.deepEqual(a,b);tests++}
function page(lines,body=""){
  const attrs={};
  const d={body:{innerText:body},documentElement:{getAttribute:k=>attrs[k],setAttribute:(k,v)=>attrs[k]=v,removeAttribute:k=>delete attrs[k]},
    defaultView:{getComputedStyle:()=>({visibility:"visible"}),MouseEvent:class{constructor(t,opt){this.type=t;this.detail=opt.detail}}},
    querySelectorAll(sel){return sel==="tr"?this.lines:sel.includes("button")?this.links||[]:sel==="frame,iframe"?this.frames||[]:[]}};
  d.el=(s)=>({ownerDocument:d,innerText:s,getClientRects:()=>[1],getAttribute:()=>null,querySelector:()=>null,querySelectorAll:()=>[],closest:()=>null,matches:()=>false,dispatchEvent(e){if(e.type==='dblclick')opens.push([s,e.type])}});
  d.lines=lines.map(row=>({...d.el(""),cells:row.map(d.el),closest:k=>k==="table"?d:null}));
  return d;
}
function call(doc,mode,where=portal,hostname=host){
  return new Function("document","mode","location",source)(doc,mode,{hostname,pathname:where,search:"?DocID=0000123",protocol:"https:"});
}
function detailDoc(which="완료보고",stamp="12-09 08:53 승인"){
  return page([["발신부서","담당자","팀장"],["12-07 16:32 상신","12-08 10:00 협조",stamp],
   ["기 안 자","테스트"],["기 안 일","2026-12-07"],["제 목","<"+which+">_모의 건"],
   ["총금액",which==="원안품의"?"999(천원)":"2,715.510(천원)","계정","524403","투자코드","AC043"],
   ["내용","예제 세부 공사"],["투자코드","AC043","예산금액(천원)","35,000"],
   ["품의금액(천원)","2,800"],["집행금액(천원)","2,715.510"],["품의승인(실적)","2026-11-28","완료(실적)","2026-12-05"],
   ["문서연결","<원안품의>_모의 건"]],"발신부서 기안일 문서번호");
}
const read=d=>JSON.parse(call(d,"detail",popup));
check(call(page([]),"probe",popup),"READY");
check(call(page([]),"probe","/myoffice/ezApproval/ezAPROPINION/apropinion.aspx"),"OPINION");
check(call(page([]),"probe",portal),"OTHER");
check(call(page([]),"probe",popup,"wrong.example"),"OTHER");
let one=read(detailDoc());
check(one.docid,"0000123");check(one.kind,"완료보고");check(one.original_date,"2026-11-28");
check(one.stamp,"12-09 08:53");check(one.executed,"2,715.510");check(one.issue,"");
const delayed=detailDoc();
delayed.lines.splice(8,2);
delayed.readyState="complete";
delayed.lines[5].cells[1].innerText="";
check(call(delayed,"detail",popup),"WAIT");
delayed.lines[5].cells[1].innerText="3,200(천원)";
delayed.body.innerText+="\n품의금액 (천원)\n3,208\n집행\u200d금액 （천원）\n3,200\n";
const lateAmount=read(delayed);
check(lateAmount.approval,"3,208");check(lateAmount.executed,"3,200");check(lateAmount.issue,"");
delayed.body.innerText+="\n집행금액 (천원)\n5,900\n";
check(read(delayed).executed,"3,200");
check(read(delayed).issue,"");
let origin=read(detailDoc("원안품의"));
check(origin.approval,"999");check(origin.header_total,"999");check(origin.account,"524403");check(origin.kind,"원안품의");
check(origin.issue,"");check(origin.executed,undefined);
function originalWithTotal(value,withoutBody=true){
  const d=detailDoc("원안품의");
  if(withoutBody)d.lines.splice(6);
  d.lines[5].cells[1].innerText=value;
  return d;
}
const picture=originalWithTotal("2,044(천원)");
picture.lines[5].cells.unshift(picture.el("투자구분"),picture.el("제조"),picture.el("투자유형"),picture.el("유지보수"));
check(read(picture).approval,"2,044");check(read(picture).issue,"");
check(read(originalWithTotal(" 3,456.700 （ 천 원 ） ")).approval,"3,456.700");
const unitCell=originalWithTotal("1,234");
unitCell.lines[5].cells.splice(2,0,unitCell.el("(천원)"));
check(read(unitCell).approval,"1,234");
const unitLabel=originalWithTotal("23,456");
unitLabel.lines[5].cells[0].innerText="총 금 액 (천원)";
check(read(unitLabel).approval,"23,456");
for(const invalid of ["","-","미정","1,00(천원)","999(원)","900","3 450(천원)","-5(천원)"]){
  const held=read(originalWithTotal(invalid,false));
  check(held.approval,"");check(held.issue.includes("상단 총금액"),true);
}
const onlyBody=originalWithTotal("",false);
onlyBody.lines[5].cells.splice(0,2);
onlyBody.lines.push(page([["총금액","2,800(천원)"]]).lines[0]);
onlyBody.lines.push(page([["투자코드","AC043","총금액","2,800(천원)"]]).lines[0]);
check(read(onlyBody).approval,"");
const ambiguousTotal=originalWithTotal("123(천원)");
ambiguousTotal.lines[5].cells.push(ambiguousTotal.el("총금액"),ambiguousTotal.el("456(천원)"));
check(read(ambiguousTotal).approval,"");check(read(ambiguousTotal).issue.includes("불일치"),true);
const noisyBody=originalWithTotal("123(천원)",false);
noisyBody.lines.push(page([["품의금액(천원)","456","집행금액(천원)","미정"]]).lines[0]);
check(read(noisyBody).approval,"123");check(read(noisyBody).issue,"");
check(read(detailDoc("부분완료보고")).kind,"부분완료보고");
check(read(detailDoc("원안품의","12-09 08:53 협조")).issue.includes("승인"),true);
let dupe=detailDoc();dupe.lines.push(page([["투자코드","AS123"]]).lines[0]);check(read(dupe).issue.includes("투자코드"),true);
let split=detailDoc();split.lines.splice(1,1,...page([["12-07 16:32","12-08 09:37","12-09 08:53"],["상신","협조","승인"]]).lines);check(read(split).stamp,"12-09 08:53");
check(call(detailDoc(),"detail",popup,"bad.example").startsWith("STOP|"),true);
check(call(detailDoc(),"detail",portal).startsWith("STOP|"),true);
let child=detailDoc();let parent=page([]);parent.frames=[{...parent.el("x"),contentDocument:child}];check(read(parent).code,"AC043");
let form=detailDoc("완료보고");
form.lines[8].cells=[form.el("품 의 금 액（천원）"),form.el(""),form.el("")];
form.lines[8].cells[2].querySelectorAll=q=>q.includes("input")?[{...form.el(""),value:"3,456.700",type:"text"}]:[];
check(read(form).approval,"3,456.700");
form.lines[8].cells=[form.el("품의금액"),form.el("3,456"),form.el("(천원)")];
check(read(form).approval,"3,456");
form.lines[8].cells.pop();check(read(form).approval,"");
form.lines[8].cells=[form.el("품의금액(천원)"),form.el("3,456 450")];
check(read(form).approval,"");
form.lines[8].cells=[form.el("품의금액(천원)"),form.el("3,456")];
form.lines.push(page([["품의금액(천원)","4,500"]]).lines[0]);check(read(form).approval,"");
// 완료보고의 참고 품의금액과 집행금액 표제가 하단 비교표에도 있는 경우
function withComparison(other,which="참고"){
  const d=detailDoc(which==="참고"?"완료보고":which);
  const amount=which==="참고"?"품의금액(천원)":"집행금액(천원)";
  const summary={},comparison={};
  d.lines[which==="참고"?8:9].cells[1].innerText="123,456";
  for(const r of d.lines.slice(6,11))for(const el of r.cells) el.closest=s=>s==="table"?summary:null;
  const extra=page([["구분",amount,other]]).lines[0];
  for(const el of extra.cells)el.closest=s=>s==="table"?comparison:null;
  d.lines.push(extra);
  return d;
}
let twin=withComparison("비고");
check(read(twin).approval,"123,456");
check(read(twin).issue,"");
check(read(withComparison("비고","완료보고")).executed,"2,715.510");
check(read(withComparison("목록")).approval,"123,456");
check(read(withComparison("","완료보고")).executed,"2,715.510");
for(const extra of ["123,457","1,","1원","-1","미정","없음","천만"]){
  const bad=read(withComparison(extra));
  check(bad.approval,"");check(bad.issue.includes("품의금액"),true);
}
let missing=withComparison("비고");missing.lines[8].cells[1].innerText="";
check(read(missing).approval,"");
let reverse=withComparison("321,000");reverse.lines[8].cells[1].innerText="비고";
check(read(reverse).approval,"");
let reversed=withComparison("비고");reversed.lines.splice(6,0,reversed.lines.pop());
check(read(reversed).approval,"123,456");
function sameSummary(other,which="참고"){
  const d=withComparison(other,which);
  const table=d.lines[8].cells[0].closest("table");
  for(const el of d.lines.at(-1).cells) el.closest=s=>s==="table"?table:null;
  return d;
}
const repeated=sameSummary("비고");
check(read(repeated).approval,"123,456");
check(read(repeated).issue,"");
check(read(repeated).readerVersion,7);
check(read(sameSummary("구분","완료보고")).executed,"2,715.510");
const completionHeaders=sameSummary("비고","완료품의");
const rpt=completionHeaders.lines.at(-1);
const duplicateHeader=completionHeaders.el("품의금액(천원)");
duplicateHeader.closest=rpt.cells[1].closest;
rpt.cells.splice(1,0,duplicateHeader);
check(read(completionHeaders).approval,"2,800");
check(read(completionHeaders).executed,"2,715.510");
check(read(completionHeaders).issue,"");
rpt.cells[2].innerText="2,801";
check(read(completionHeaders).issue.includes("여러 금액 불일치"),true);
const priorHeader=sameSummary("차이");
priorHeader.lines.splice(6,0,priorHeader.lines.pop());
check(read(priorHeader).approval,"123,456");
check(read(sameSummary("","완료보고")).executed,"2,715.510");
for(const other of ["미정","-1","22원","123,457","1,2","미입력","목록"]){
  const held=read(sameSummary(other));
  check(held.approval,"");check(held.issue.includes("품의금액"),true);
}
const noNumber=sameSummary("비고");
noNumber.lines[8].cells[1].innerText="구분";
check(read(noNumber).approval,"");
const traceCheck=sameSummary("비고");
traceCheck.lines[1].cells[2].innerText="대기";
check(read(traceCheck).trace.money.filter(m=>m[0]==="approval"),[
  ["approval",true,1,7,true,true,false,false],
  ["approval",true,1,2,false,true,true,true]
]);
let signs=detailDoc("원안품의","승인 (12-11 16:06)");
check(read(signs).stamp,"12-11 16:06");
signs.lines[1].cells[2].innerText="12-11 16:06";
signs.lines[1].cells[2].querySelectorAll=s=>s==="img"?[{alt:"승인"}]:[];
check(read(signs).stamp,"12-11 16:06");
signs.lines[1].cells.push(signs.el("12-11 16:07"));check(read(signs).stamp,undefined);
check(read(signs).trace.sign.length>0,true);
check(call(signs,"detail","/myoffice/ezApproval/ezAPROPINION/apropinion.aspx").startsWith("STOP|"),true);
let separate=detailDoc("원안품의");
separate.lines.splice(1,1,...page([["발신부서","12-07 16:32","12-11 16:06","수신부서","12-12 10:00 승인"],["상신","승인","승인"]]).lines);
for(let j=0;j<2;j++) separate.lines[1+j].cells.forEach((e,i)=>{
  const left=(i+(j && i<2?1:j?2:0))*60;
  e.getBoundingClientRect=()=>({left,right:left+60});
});
check(read(separate).stamp,"12-11 16:06");
const header=["문서상태","제목","도착일자"];
let d=page([header,["도착","<부분완료보고>_테스트","2026-12-09"],["도착","<완료보고>_모의 건","2026-12-09 09:00"],["도착","일반문서","2026-12-09"],["진행","<원안품의>_제외","2026-12-09"]],"전자결재 - 수신문서 [총 4개]");
const next={...d.el("다음"),closest:()=>next,getAttribute:k=>k=="onclick"?"goPage(2)":null,click(){d.lines=page([header,["도착","<원안품의>_예시","2026-12-10"]]).lines;d.lines[0].closest=()=>d;d.links=[]}};
d.links=[next];
check(call(d,"reset"),"READY");check(call(d,"scan"),"SKIP");
check(call(d,"scan"),call(child,"title",popup));check(call(d,"arrival"),"2026-12-09");
check(call(d,"scan"),"WAIT");check(call(d,"scan"),"원안품의예시");check(call(d,"scan"),"DONE");
check(opens,[["<완료보고>_모의 건","dblclick"],["<원안품의>_예시","dblclick"]]);
check(call(page([header],"수신문서 [총 0개]"),"scan"),"DONE");
// 실제 목록처럼 상단 건수, 열 제목, 도착 행이 서로 다른 프레임에 있는 경우
const inboxReader=fs.readFileSync(path.join(base,"목록수집.js"),"utf8");
check(inboxReader.includes("\n"),false);
const inbox=(d,mode)=>new Function("document","mode","location",inboxReader)(d,mode,{hostname:host,pathname:portal,protocol:"https:",search:""});
const inboxHeader=["문서상태","제목","기안자","발신부서","도착일자","첨부"];
const items=["<완료품의>_설비_사업장_필터 구입","<원안품의>_ 설비 _ 사업장 _ 운영 합리화","<원안품의>_설비_사업장_설비 유지보수","<원안품의>_설비_사업장_CIP 배관공사"];
const itemRow=(title,i)=>["도착",title,"담당자","부서","2026-12-1"+(4-i)+" 13:42",""];
{
  const history={};
  const run=(d,mode)=>new Function("document","mode","location","inboxHistory",inboxReader)(
    d,mode,{hostname:host,pathname:portal,protocol:"http:"},mode==="prepare"?Buffer.from(JSON.stringify(history)).toString("base64"):undefined);
  const inboxPage=lines=>page([inboxHeader,...lines],"수신문서 [총 "+lines.length+"개]");
  const original=itemRow(items[1],0);
  const capture=inboxPage([original]);
  opens=[];
  check(run(capture,"reset"),"READY");
  check(run(capture,"prepare"),"원안품의설비사업장운영합리화");
  const [arrival,key]=run(capture,"arrival").split("|");
  check(arrival,"2026-12-14");
  check(!!key,true);
  check(run(capture,"open"),"OPENED");
  check(run(capture,"prepare"),"DONE");
  history[key]="00043";
  const onlyKnown=inboxPage([original]);
  run(onlyKnown,"reset");
  check(run(onlyKnown,"prepare"),"SEEN|00043");
  check(run(onlyKnown,"prepare"),"DONE");
  const incoming=inboxPage([original,itemRow(items[2],1)]);
  run(incoming,"reset");
  check(run(incoming,"prepare"),"SEEN|00043");
  check(run(incoming,"prepare"),"원안품의설비사업장설비유지보수");
  check(run(incoming,"open"),"OPENED");
  check(run(incoming,"prepare"),"DONE");
  check(opens.map(e=>e[0]),[items[1],items[2]]);
  const later=[...original];
  later[4]="2026-12-14 14:22";
  for(const lines of [[later],[original,original]]){
    const other=inboxPage(lines);
    run(other,"reset");
    check(run(other,"prepare"),"원안품의설비사업장운영합리화");
  }
  const otherId=inboxPage([original]);
  otherId.lines[1].getAttribute=k=>k==="data-docid"?"00044":null;
  run(otherId,"reset");
  check(run(otherId,"prepare"),"원안품의설비사업장운영합리화");
}
{
  const probe=fs.readFileSync(path.join(base,"연결확인.js"),"utf8");
  const action=new Function("document","window","location","mode","runId","expectedId",probe);
  const doc=detailDoc();
  doc.title="접수";
  doc.getElementById=()=>null;
  doc.documentElement.hasAttribute=k=>doc.documentElement.getAttribute(k)!==undefined;
  const w={};
  w.top=w;
  const url={hostname:host,pathname:popup,protocol:"http:",search:"?DocID=00043"};
  const session="run_"+"a".repeat(24);
  const attempt=(mode,id="00043",run=session)=>action(doc,w,url,mode,run,id);
  check(attempt("retain"),"KEPT");
  check(doc.title,"InvestDoc-"+session+"-00043");
  check(attempt("reuse","00044"),"OTHER");
  check(attempt("release","00043","run_"+"b".repeat(24)),"OTHER");
  check(attempt("release"),"CLOSE");
  check(attempt("reuse"),"READY");
  check(doc.title,"접수");
  check(attempt("release"),"OTHER");
  check(attempt("retain"),"KEPT");
  doc.documentElement.setAttribute("data-pad-invest-submitted","1");
  check(attempt("release"),"OTHER");
  check(attempt("reuse"),"OTHER");
}
const topPage=page([],"전자결재 - 수신문서 [총 4 개]");
const head=page([inboxHeader]);
const bodyList=page(items.map(itemRow));
topPage.frames=[head,bodyList].map(doc=>({...topPage.el("frame"),contentDocument:doc}));
check(inbox(topPage,"reset"),"READY");
opens=[];
for(let i=0;i<items.length;i++){
  const state=inbox(topPage,"prepare");
  check(state,call(page([["제목",items[i]]]),"title",popup));
  check(inbox(topPage,"prepare"),state);
  check(inbox(topPage,"arrival"),"2026-12-1"+(4-i));
  check(opens.length,i);
  check(inbox(topPage,"open"),"OPENED");check(opens.length,i+1);
  check(inbox(topPage,"open").startsWith("STOP|"),true);
}
check(inbox(topPage,"prepare"),"DONE");
check(read(detailDoc("완료품의")).kind,"완료보고");
check(read(detailDoc("완료품의")).executed,"2,715.510");
check(read(detailDoc("부분완료품의")).kind,"부분완료보고");
topPage.visibilityState="hidden";
check(inbox(topPage,"reset").startsWith("STOP|다른 그룹웨어"),true);
topPage.visibilityState="visible";
inbox(topPage,"reset");inbox(topPage,"prepare");
bodyList.lines.reverse();
check(inbox(topPage,"open").startsWith("STOP|목록이 바뀌어"),true);
check(opens.length,4);
// 첫 행이 선택되어 있고 dblclick만 보내면 그 행을 다시 여는 수신문서함.
const five=["[원안품의]설비_사업장_예시#1호기 제어기 교체",...items];
const box=page([inboxHeader,...five.map(itemRow)],"수신문서 [총 5개]");
let selectedRow=0,visits=[],events=[];
for(let i=0;i<five.length;i++){
  const cell=box.lines[i+1].cells[1];
  cell.dispatchEvent=e=>{
    events.push([e.type,e.detail]);
    if(e.type==="click") selectedRow=i;
    if(e.type==="dblclick") visits.push(selectedRow);
  };
}
check(inbox(box,"reset"),"READY");
for(let i=0;i<five.length;i++){
  const title=inbox(box,"prepare");
  check(inbox(box,"prepare"),title);
  check(inbox(box,"arrival"),"2026-12-1"+(4-i));
  check(events.length,0);
  check(inbox(box,"open"),"OPENED");
  check(events,[["mousedown",1],["mouseup",1],["click",1],["mousedown",2],["mouseup",2],["click",2],["dblclick",2]]);
  check(title,call(page([["제목",five[visits.at(-1)]]]),"title",popup));
  events=[];
}
check(visits,[0,1,2,3,4]);check(inbox(box,"prepare"),"DONE");
const changed=page([inboxHeader,itemRow(items[0],0)],"수신문서 [총 1개]");
const unsafe=changed.lines[1].cells[1];
unsafe.dispatchEvent=e=>{if(e.type==="click")unsafe.innerText=items[1];if(e.type==="dblclick")throw Error("wrong popup")};
inbox(changed,"reset");inbox(changed,"prepare");
check(inbox(changed,"open").startsWith("STOP|선택한 문서가 변경"),true);
const anchorPage=page([inboxHeader,itemRow(items[2],0)],"수신문서 [총 1개]");
const anchor=anchorPage.lines[1].cells[1];let singles=0;
anchor.matches=s=>s==="a[href]";anchor.click=()=>singles++;
inbox(anchorPage,"reset");inbox(anchorPage,"prepare");check(inbox(anchorPage,"open"),"OPENED");check(singles,1);
const unavailable=page([],"전자결재 - 수신문서 [총 4개]");
unavailable.frames=[{...unavailable.el("frame"),contentDocument:null}];
inbox(unavailable,"reset");
for(let i=0;i<7;i++)check(inbox(unavailable,"prepare"),"WAIT");
check(inbox(unavailable,"prepare").includes("접근제한 1"),true);
const broken=page([]);inbox(broken,"reset");broken.querySelectorAll=()=>{throw new TypeError("private details")};
check(inbox(broken,"prepare"),"STOP|화면 탐색 단계 · TypeError");
const paged=page([header,["도착","일반 문서","2026-12-10"]],"수신문서 [총 2개]");
let moves=0;
const nav={...paged.el("다음"),closest:()=>nav,getAttribute:()=>"goPage(2)",click(){moves++;paged.lines=page([header,itemRow(items[0],0).filter((_,i)=>[0,1,4].includes(i))]).lines}};
paged.links=[nav];inbox(paged,"reset");
check(inbox(paged,"prepare"),"NEXT");check(moves,0);
check(inbox(paged,"advance"),"WAIT");check(moves,1);
check(inbox(paged,"prepare").startsWith("완료품의"),true);
check(inbox(paged,"open"),"OPENED");
check(inbox(paged,"prepare"),"DONE");
// 접수 대상 제목 한 건만 선택하며 일치하지 않거나 모호한 경우 전혀 열지 않는다.
const incoming=["[원안품의]설비_공장_장비 보수","<완료품의>_설비_공장_필터","<원안품의>_ 설비 _ 예시공장 _ 시험 설비 교체","<원안품의>_설비_공장_기기 유지보수","<부분완료보고>_설비_공장_배관"];
const toReceive={mode:"test",document:{title:incoming[2].replaceAll(" ",""),kind:"원안품의",id:"0000123",until:Date.now()+90000}};
const pack=t=>Buffer.from(JSON.stringify(t)).toString("base64");
const pick=(doc,envelope=toReceive,auto=false)=>new Function("document","mode","location","permit","autoSearch",inboxReader)(doc,"locate",{hostname:host,pathname:portal,protocol:"https:"},typeof envelope==="string"?envelope:pack(envelope),auto);
const received=titles=>page([inboxHeader,...titles.map(itemRow)],"수신문서 [총 "+titles.length+"개]");
const wanted=received(incoming);
opens=[];
check(inbox(wanted,"reset"),"READY");
check(pick(wanted),"MATCH");check(pick(wanted),"MATCH");check(opens.length,0);
check(inbox(wanted,"open"),"OPENED");
check(opens,[[incoming[2],"dblclick"]]);
check(inbox(wanted,"open").startsWith("STOP|"),true);
check(pick(wanted).startsWith("STOP|"),true);
for(const [titles,envelope] of [
 [incoming,"USED"],[incoming,"NONE"],[incoming,{...toReceive,mode:"invalid"}],
 [incoming,{...toReceive,document:{...toReceive.document,until:Date.now()-10}}],
 [incoming,{...toReceive,document:{...toReceive.document,kind:"완료보고"}}],
 [incoming,{...toReceive,document:{...toReceive.document,title:incoming[4]}}],
 [incoming.filter((_,i)=>i!==2),toReceive],[[...incoming,incoming[2]],toReceive]
]){
 const target=received(titles);inbox(target,"reset");
 check(pick(target,envelope).startsWith("STOP|"),true);
 check(inbox(target,"open").startsWith("STOP|"),true);
}
const moved=received(incoming);inbox(moved,"reset");check(pick(moved),"MATCH");
moved.lines.reverse();check(inbox(moved,"open").startsWith("STOP|"),true);
check(opens.length,1);

for (const filename of ["PAD_수신문서함.txt","PAD_상세한건.txt","PAD_개별접수.txt"]){
 const pad=fs.readFileSync(path.join(base,filename),"utf8").replaceAll("\r","");
 check(pad.includes("AttachToChromeByTitle")&&pad.includes("AttachTimeout: 15")&&pad.includes('mode = "probe"'),true);
 check(pad.indexOf('mode = "probe"')<pad.indexOf("IF PopupState = $'''MISSING'''"),true);
 check(pad.indexOf('AttachToForegroundChrome')>0 && pad.indexOf('AttachToForegroundChrome')<pad.indexOf('AttachToChromeByTitle'),true);
 check(pad.includes('%FrontStatus%') && pad.includes('%TitleStatus%') && pad.includes('%UrlStatus%'),true);
 let depth=0;
 for(const line of pad.split("\n")){
   if(/^\s*(IF |LOOP |ON ERROR$)/.test(line))depth++;
   if(/^\s*END$/.test(line))depth--;
   if(depth<0)throw Error("unbalanced flow");
 }
 check(depth,0);
 const pieces=pad.split("\n").filter(l=>l.includes("WebAutomation.ExecuteJavascript"));
 if(filename==="PAD_개별접수.txt"){
   check(pieces.filter(l=>l.includes('mode = "open"')).length,1);
   check(pieces.filter(l=>l.includes('mode = "locate"')).length,3);
   check(pieces.filter(l=>l.includes('Result=> PortalReply')).length,3);
   check(pad.includes('R5 목록 전경')&&pad.includes('R5 목록 제목')&&pad.includes('R5 목록 주소'),true);
 }
 for(const p of pieces){
   const s=p.split("'''")[1].replace("%PermitText%",()=>pack(toReceive)).replace("%StepReader%",()=>fs.readFileSync(path.join(base,"후속결재.js"),"utf8")).replace("%InboxReader%",()=>inboxReader).replace("%ProbeReader%",()=>fs.readFileSync(path.join(base,"연결확인.js"),"utf8")).replace("%Reader%",()=>p.includes('mode = "receipt"')?fs.readFileSync(path.join(base,"접수확인.js"),'utf8'):source);
   new Function(s);tests++;
   if(p.includes('Result=> PortalReply')){
     const probe=new Function("document","location",s+";return ExecuteScript()");
     const site={hostname:host,protocol:"https:",pathname:portal};
     const doc=received(incoming);
     check(probe(doc,{...site,hostname:"wrong.example"}),"다른탭");
     check(probe(doc,{...site,pathname:popup}),"다른탭");
     doc.visibilityState="hidden";check(probe(doc,site),"숨은탭");
     doc.visibilityState="visible";doc.readyState="loading";check(probe(doc,site),"로딩중");
     check(doc.documentElement.getAttribute("data-pad-invest-scan"),undefined);
     doc.readyState="complete";check(probe(doc,site),"READY");
     check(pick(doc),"MATCH");
     check(probe(doc,{...site,protocol:"http:"}),"READY");
     check(probe({documentElement:{}},site),"초기화실패");
     check(s.includes('permit')||s.includes("click("),false);
   }
   if(p.includes('mode = "locate"')){
     const testPage=received(incoming);inbox(testPage,"reset");
     check(new Function("document","location",s+";return ExecuteScript()")(testPage,{hostname:host,protocol:"https:",pathname:portal}),"MATCH");
     check(pad.indexOf('mode = "open"')<pad.indexOf('mode = "probe"'),true);
     check(pad.indexOf("IF CurrentPermit = PermitText THEN")>0,true);
     check(pad.indexOf("IF CurrentPermit = PermitText THEN")<pad.indexOf("TextToWrite: $'''USED'''"),true);
     check(pad.includes('flowVersion="R5"'),true);
   }
   if(p.includes('mode = "probe"')){
      const probe=(pathname,search="?DocID=0000123",hostname=host)=>new Function("location",s+";return ExecuteScript()")({hostname,protocol:"https:",pathname,search});
      check(probe(popup),"READY");
      check(probe(popup,"?DocID=000132&DraftFlag=SUSIN"),filename==="PAD_개별접수.txt"?"WRONG":"READY");
      check(probe(popup,""),"NOID");check(probe(popup,"?DocID=1&docid=2"),"NOID");
      check(probe(portal),"OTHER");check(probe("/myoffice/ezApproval/ezAPROPINION/apropinion.aspx"),"OPINION");
      check(probe(popup,"?DocID=1","elsewhere.example"),"OTHER");
   }
 }
}
console.log("JS & PAD structural checks:",tests,"passed");

// 순수 메모리 모의 DOM. HTML 페이지나 네트워크에는 접근하지 않는다.
let receipts=0, lastDialog, buttons,receiptOwner,receiptStorage;
function tabStorage(){
  const data=new Map();
  return {getItem:k=>data.get(k)??null,setItem:(k,v)=>data.set(k,v)};
}
const receipt=fs.readFileSync(path.join(base,"접수확인.js"),"utf8");
const data={id:one.docid,kind:one.kind,title:one.title,code:one.code,stamp:one.stamp,date:"2026-12-09",amount:one.executed,account:one.account,sheet:"논산",row:158,until:Date.now()+60000};
function simulate(packet,qty=1,action="live",secure=true,port="",pathname=popup,requestKind="RECEIVE",fixture=detailDoc){
 const fake=fixture();receiptOwner=fake;
 const gen=s=>{let e=fake.el(s);e.style={};e.isConnected=true;e.events={};e.focus=()=>{};e.addEventListener=(k,fn)=>e.events[k]=fn;
   e.remove=()=>{};e.close=()=>{e.open=false};e.showModal=()=>e.open=true;e.appendChild=child=>{if(child.type!==undefined||child.tag==="button")buttons.push(child)};
   e.click=()=>receipts++;e.closest=()=>e;return e};
 buttons=[];
 let list=[gen("일괄접수"),gen("반송"),...Array.from({length:qty},()=>gen("접수"))];
 fake.getElementById=()=>null;
 fake.documentElement.hasAttribute=k=>!!fake.documentElement.getAttribute(k);
 fake.body.appendChild=e=>{lastDialog=e};
 fake.createElement=tag=>{const e=gen("");e.tag=tag;return e};
 const q=fake.querySelectorAll;
 fake.querySelectorAll=function(sel){return sel.startsWith("button,")?list:q.call(this,sel)};
 const details={hostname:host,pathname,protocol:"https:",search:"?DocID=0000123"};
 const auth=Buffer.from(JSON.stringify(action==="old"?packet:{mode:action,document:packet})).toString('base64');
 receiptStorage=tabStorage();
 const w={isSecureContext:secure,sessionStorage:receiptStorage};w.top=w;
 details.protocol=secure?"https:":"http:";details.origin=details.protocol+"//"+host+port;
 return new Function('document','mode','location','permit','setTimeout','flowVersion','window','requestKind',receipt)(fake,"receipt",details,auth,()=>{},"R5",w,requestKind);
}
const originalTicket={...data,kind:origin.kind,title:origin.title,amount:"2,044"};
const testOriginal=(amount,body=false)=>simulate(originalTicket,1,"test",true,"",popup,"RECEIVE",()=>originalWithTotal(amount,!body));
check(testOriginal("2,044(천원)"),"REVIEW");
check(testOriginal("2044(천원)",true),"REVIEW");
check(testOriginal("2,045(천원)").startsWith("STOP|"),true);
check(testOriginal("",true).startsWith("STOP|"),true);
check(receipts,0);
check(simulate(data,1,"test"),"REVIEW");
check(buttons.length,1);check(buttons[0].textContent,"닫기");buttons[0].events.click({isTrusted:true});check(receipts,0);
check(simulate(data,1,"old").startsWith("STOP|"),true);
check(simulate(data,1,"bogus").startsWith("STOP|"),true);
check(simulate({...data,id:"001"},1,"test").startsWith("STOP|"),true);
check(simulate(data,2,"test").startsWith("STOP|"),true);
check(simulate({...data,amount:"1"},1,"test").startsWith("STOP|"),true);
check(receipts,0);
check(simulate({...data,id:"001"}).startsWith("STOP|"),true);
check(simulate({...data,amount:"1000"}).startsWith("STOP|"),true);
check(simulate({...data,until:Date.now()-1000}).startsWith("STOP|"),true);
check(simulate({...data,kind:"부분완료보고"}).startsWith("STOP|"),true);
check(simulate(data,2).startsWith("STOP|"),true);
check(simulate(data,0).startsWith("STOP|"),true);
check(simulate(data),"LIVE");check(receipts,0);
buttons[0].events.click();check(receipts,0);
check(simulate(data),"LIVE");
buttons[1].events.click({isTrusted:false});check(receipts,0);
buttons[1].events.click({isTrusted:true});buttons[1].events.click({isTrusted:true});check(receipts,1);

// R3. 외부 브라우저 제어 없이 생성된 PAD 대화상자와 후속 창의 상태를 연결해 본다.
const followSrc=fs.readFileSync(path.join(base,"후속결재.js"),"utf8");
const detailLocation={hostname:host,protocol:"https:",origin:"https://"+host,pathname:popup,search:"?DocID=0000123"};
function followCase(opts={}){
  const clicks=[];
  const owner={document:receiptOwner,location:{...detailLocation},sessionStorage:receiptStorage};
  const child=(path,doc)=>({document:doc,opener:{top:owner},location:{...detailLocation,pathname:"/myoffice/ezApproval/"+path,search:"?Gubun=4"},
    addEventListener(k,fn){this[k]=fn},setTimeout(fn){if(opts.delayLine){this.confirm=fn;}else{fn();}}});
  const info=page([["1",opts.name||"테스트자","사원","부서","결재","대기",""]],"결재선 리스트");
  const infoWin=child("ezLine/ezApprovalInfo.aspx",info);
  const op=page([],"결재 의견"),opWin=child("ezSetAprOpinion_Cross.aspx",op);
  for(const w of [owner,infoWin,opWin]){w.top=w;w.isSecureContext=true;}
  const run=(w,phase,action="live",payload=data)=>new Function("window","document","location","mode","phase","permit",followSrc)(
    w,w.document,w.location,"follow",phase,Buffer.from(JSON.stringify({mode:action,document:payload})).toString("base64"));
  const setButtons=(d,labels,which)=>{
    const list=labels.map(l=>{const e=d.el(l);e.closest=()=>e;e.isConnected=true;e.click=()=>clicks.push(which+l);return e});
    const old=d.querySelectorAll;
    d.querySelectorAll=function(s){if(s.startsWith("button,"))return list;
      if(s==="textarea")return [{...d.el(""),value:opts.note||""}];return old.call(this,s)};
    d.readyState="complete";
    return list;
  };
  const extra=page([["수신부서","테스트자"]]).lines[0];
  extra.cells[0].getBoundingClientRect=()=>({right:100,top:0,bottom:120});
  extra.cells[1].getBoundingClientRect=()=>({left:101,top:85,bottom:110});
  owner.document.lines.push(extra);
  setButtons(info,["확인","취소","결재선 즐겨찾기 저장"],"정보");
  setButtons(op,["확인","취소"],"의견");
  setButtons(owner.document,["결재올림","일괄접수"],"원문");
  return {owner,info,infoWin,opWin,clicks,run,setButtons};
}
function approved(){
  check(simulate(data),"LIVE");
  buttons[1].events.click({isTrusted:true});
}
const previous=receipts;
check(simulate(data,1,"test"),"REVIEW");
let f=followCase();
check(f.run(f.owner,"accepted","test").startsWith("STOP|"),true);
check(f.run(f.infoWin,"line").startsWith("STOP|"),true);
check(f.clicks,[]);check(receipts,previous);
approved();f=followCase({name:"다른사람"});
check(f.run(f.infoWin,"line").startsWith("STOP|"),true);check(f.clicks,[]);
approved();f=followCase();
f.infoWin.opener=null;
check(f.run(f.infoWin,"line").startsWith("STOP|"),true);check(f.clicks,[]);
approved();f=followCase();
check(f.run(f.owner,"accepted"),"OK");
check(f.run(f.infoWin,"line","live",{...data,id:"999"}).startsWith("STOP|"),true);
check(f.run(f.infoWin,"line","test").startsWith("STOP|"),true);
check(f.run(f.infoWin,"line"),"OK");
check(f.run(f.infoWin,"line").startsWith("STOP|"),true);
check(f.run(f.owner,"raise"),"WAIT");
f.infoWin.pagehide();
check(f.run(f.owner,"raise"),"OK");
check(f.run(f.owner,"raise").startsWith("STOP|"),true);
const badChild={...f.opWin,location:{...f.opWin.location,pathname:"/myoffice/ezApproval/ezAPROPINION/apropinion.aspx"}};
check(f.run(badChild,"opinion").startsWith("STOP|"),true);
const q=f.opWin.document.querySelectorAll;
f.opWin.document.querySelectorAll=s=>s==="textarea"?[{...f.opWin.document.el(""),value:"작성한 의견"}]:q.call(f.opWin.document,s);
check(f.run(f.opWin,"opinion").startsWith("STOP|"),true);
f.opWin.document.querySelectorAll=q;
check(f.run(f.opWin,"opinion"),"OK");
check(f.run(f.opWin,"opinion").startsWith("STOP|"),true);
const end=f.setButtons(f.owner.document,["확인"],"알림")[0];
end.parentElement={innerText:"암호를 입력해 주십시오. 확인"};
check(f.run(f.owner,"done"),"WAIT");
end.parentElement={innerText:"수신문서를 결재완료 하였습니다. 확인"};
check(f.run(f.owner,"done"),"OK");
check(f.run(f.owner,"done").startsWith("STOP|"),true);
check(f.clicks,["정보확인","원문결재올림","의견확인","알림확인"]);
check(receipts,previous+3);

// 결재정보 화면에서 하단 확인과 취소를 같은 줄에 있는 클릭 대상으로 대조한다.
for(const scene of ["표 셀","이미지 링크","위쪽 중복","하단 중복","취소 없음","숨은 확인","서로 다른 줄"]){
  approved();
  const test=followCase(), d=test.info;
  const fixture=(label,x,y,image=false,hidden=false)=>{
    const item={...d.el(label),tagName:"TD",isConnected:true,contains(other){return this===other;},
      getBoundingClientRect:()=>({left:x,right:x+84,top:y,bottom:y+20,width:84,height:20}),
      click:()=>test.clicks.push(label),closest:s=>s.startsWith("[hidden")&&hidden?item:null};
    if(!image)return [item];
    item.tagName="A";
    item.innerText="";
    const icon={...d.el(""),tagName:"IMG",alt:label,closest:s=>s.startsWith("button,")?item:null};
    return [item,icon];
  };
  const body=[
    ...fixture("확인",418,690,scene==="이미지 링크",scene==="숨은 확인"),
    ...(scene==="취소 없음"?[]:fixture("취소",507,scene==="서로 다른 줄"?725:690,scene==="이미지 링크"))
  ];
  if(scene==="위쪽 중복")body.push(...fixture("확인",418,180));
  if(scene==="하단 중복")body.push(...fixture("확인",185,690),...fixture("취소",274,690));
  d.defaultView.innerHeight=730;
  d.defaultView.getComputedStyle=()=>({visibility:"visible",cursor:"pointer"});
  const query=d.querySelectorAll;
  d.querySelectorAll=function(s){return s.startsWith("button,")?body:query.call(this,s)};
  const outcome=test.run(test.infoWin,"line");
  if(["표 셀","이미지 링크","위쪽 중복"].includes(scene)){
    check(outcome,"OK");check(test.clicks,["확인"]);
    test.infoWin.pagehide();
    check(test.run(test.owner,"raise"),"OK");
    check(test.clicks,["확인","원문결재올림"]);
  }else{
    check(outcome.startsWith("STOP|결재정보 하단 버튼 대조 필요"),true);
    check(test.clicks,[]);
  }
}


// 가상 창에서 자동 입력 대상을 선택하고 해제하는 단계만 검증한다.
// 접수 후 같은 창이 End 주소로 다시 로드되어도 한 문서만 이어서 결재한다.
check(simulate(data,1,"live",true,"",afterReceipt).startsWith("STOP|"),true);
approved();
f=followCase();
f.owner.location.pathname=afterReceipt;
f.owner.document={...f.owner.document,documentElement:page([]).documentElement};
check(f.run(f.owner,"accepted"),"OK");
const separateTab={...f.owner,sessionStorage:tabStorage()};
f.infoWin.opener={top:separateTab};
check(f.run(f.infoWin,"line").startsWith("STOP|"),true);
f.infoWin.opener={top:f.owner};
f.owner.location.search="?DocID=1234";
check(f.run(f.infoWin,"line").startsWith("STOP|"),true);
f.owner.location.search=detailLocation.search;
check(f.run(f.infoWin,"line"),"OK");
f.infoWin.pagehide();
check(f.run(f.owner,"raise"),"OK");
check(f.run(f.owner,"raise").startsWith("STOP|"),true);
check(f.run(f.opWin,"opinion"),"OK");
const alert=f.setButtons(f.owner.document,["확인"],"완료")[0];
alert.parentElement={innerText:"수신문서를 결재완료 하였습니다. 확인"};
check(f.run(f.owner,"done"),"OK");
check(f.clicks,["정보확인","원문결재올림","의견확인","완료확인"]);

// 확인 전에 응답이 끊기거나 클릭이 실패해도 결재올림을 하지 않는다.
approved();
f=followCase();
check(f.run(f.owner,"raise"),"STOP|결재정보 확인 버튼을 실행하지 못했습니다");
check(f.clicks,[]);
const [notClickable]=f.setButtons(f.info,["확인","취소"],"정보");
notClickable.click=()=>{throw Error("cannot click")};
check(f.run(f.infoWin,"line"),"STOP|결재정보 확인 버튼 클릭 실패");
check(f.run(f.owner,"raise"),"STOP|결재정보 확인 버튼 클릭 실패");
check(f.clicks,[]);
approved();
f=followCase();
const [immediate]=f.setButtons(f.info,["확인","취소"],"정보");
immediate.click=()=>{
  f.clicks.push("정보확인");
  f.infoWin.pagehide();
};
check(f.run(f.infoWin,"line"),"OK");
check(f.clicks,["정보확인"]);
check(f.run(f.owner,"raise"),"OK");
check(f.clicks,["정보확인","원문결재올림"]);
// 이미 열려 있는 결재정보에서 이어갈 때도 대장 ID와 같은 원문 창만 승인한다.
check(simulate(data),"LIVE");
f=followCase();
f.owner.location.pathname=afterReceipt;
f.owner.document.lines.push(...page([["제목",data.title],["투자코드",data.code]]).lines);
const resume=(w,phase,t=data)=>f.run(w,phase,"resume",t);
check(resume(f.infoWin,"line").startsWith("STOP|"),true);
check(resume(f.owner,"resume-verify",{...data,id:"001"}).startsWith("STOP|"),true);
check(resume(f.owner,"resume-verify",{...data,code:"ZZ100"}).startsWith("STOP|"),true);
check(resume(f.owner,"resume-verify"),"OK");
check(resume(f.infoWin,"line"),"OK");
f.infoWin.pagehide();
check(resume(f.owner,"raise"),"OK");
check(resume(f.owner,"resume-verify",{...data,until:data.until+1}).startsWith("STOP|"),true);
check(resume(f.opWin,"opinion"),"OK");
check(f.clicks,["정보확인","원문결재올림","의견확인"]);

// 이미 열린 빈 결재의견 창에서만 남은 결재를 이어간다.
for(const mode of ["empty","written","wrong window","missing record"]){
  approved();
  const f=followCase({note:mode==="written"?"기존 의견":""});
  f.owner.location.pathname=afterReceipt;
  f.owner.document.lines.push(...page([["제목",data.title],["투자코드",data.code]]).lines);
  const next={...data,until:data.until+3,resumeAt:"opinion"};
  if(mode!=="missing record"){
    check(f.run(f.infoWin,"line"),"OK");
    f.infoWin.pagehide();
    check(f.run(f.owner,"raise"),"OK");
  }
  const calls=[...f.clicks];
  if(mode==="missing record"){
    check(f.run(f.owner,"resume-verify","resume",next).startsWith("STOP|"),true);
    check(f.clicks,calls);
    continue;
  }
  check(f.run(f.owner,"resume-verify","resume",next),"OPINION");
  check(f.run(f.owner,"raise","resume",next).startsWith("STOP|"),true);
  if(mode==="wrong window")f.opWin.opener=null;
  const result=f.run(f.opWin,"opinion","resume",next);
  check(mode==="empty"?result==="OK":result.startsWith("STOP|"),true);
  check(f.clicks,mode==="empty"?[...calls,"의견확인"]:calls);
}
const resumePad=fs.readFileSync(path.join(base,"PAD_결재정보부터.txt"),"utf8");
const resumeStages=[...resumePad.matchAll(/phase="([^"]+)"/g)].map(m=>m[1]);
check(resumeStages,["resume-verify","line","raise","password","password-confirm","opinion","done"]);
check(!/mode = "receipt"|mode = "open"|목록수집\.js|[/\\]접수준비\.txt/.test(resumePad),true);
for(const row of resumePad.split("\n").filter(l=>l.includes("ExecuteJavascript"))){
  new Function(row.split("'''")[1].replace("%PermitText%","sample").replace("%StepReader%",()=>followSrc));
}
const autoData={...data,autoKey:"a".repeat(32)};
check(simulate(autoData,1,"test").startsWith("STOP|"),true);
check(simulate(autoData,1,"live",false).startsWith("STOP|"),true);
check(simulate(data,1,"test",false),"REVIEW");
check(simulate({...data,autoKey:"not valid"}).startsWith("STOP|"),true);
const internal={...autoData,autoScheme:"http"};
check(simulate(internal,1,"test",false).startsWith("STOP|"),true);
check(simulate(internal,1,"live",true).startsWith("STOP|"),true);
check(simulate(internal,1,"live",false,":8081").startsWith("STOP|"),true);
check(simulate({...autoData,autoScheme:"https"},1,"live",false).startsWith("STOP|"),true);
for(const http of [true,false])for(const scenario of ["ok","duplicate","wrong","other","disabled","changed","filled","insecure","form","override","after receipt","resume password"]){
  const resumePassword=scenario==="resume password";
  const baseTicket=http?internal:autoData;
  const ticket=resumePassword?{...baseTicket,until:baseTicket.until+2,resumeAt:"password"}:baseTicket;
  if(http&&scenario==="insecure")continue;
  check(simulate(resumePassword?baseTicket:ticket,1,"live",!http),"LIVE");
  buttons[1].events.click({isTrusted:true});
  const m=followCase(),w=m.owner,d=w.document;
  if(http)for(const view of [w,m.infoWin,m.opWin]){
    view.isSecureContext=false;
    view.location={...view.location,protocol:"http:",origin:"http://"+host};
  }
  if(scenario==="after receipt"||resumePassword){
    w.location.pathname=afterReceipt;
    d.documentElement=page([]).documentElement;
  }
  const run=(win,p)=>m.run(win,p,resumePassword?"resume":"live",ticket);
  let close;
  w.addEventListener=(k,fn)=>{if(k==="pagehide")close=fn};
  d.title="접수";
  if(resumePassword){
    d.lines.push(...page([["제목",data.title],["투자코드",data.code]]).lines);
    check(run(w,"resume-verify"),"STOP|이미 열려 있는 암호 입력 창이 필요합니다");
  }else{
    check(run(m.infoWin,"line"),"OK");
    m.infoWin.pagehide();
    check(run(w,"raise"),"OK");
    check(run(w,"password"),"WAIT");
  }
  const panel={innerText:"암호 입력 암호를 입력해 주십시오. 확인 취소",contains:()=>true,addEventListener(){}};
  if(scenario==="wrong")panel.innerText="계정 암호 변경";
  const field={...d.el(""),isConnected:true,value:scenario==="filled"?"x":"",disabled:scenario==="disabled",parentElement:panel,addEventListener(){}};
  if(scenario==="form")field.form={action:"http://example.invalid"};
  d.defaultView.isSecureContext=!http&&scenario!=="insecure";
  d.defaultView.location={origin:scenario==="other"?"https://example.invalid":w.location.origin};
  const [ok]=m.setButtons(d,["확인","취소"],"암호");
  for(const el of [field,ok]){
    el.hasAttribute=()=>false;
    el.setAttribute=(k,v)=>el[k]=v;
    el.getAttribute=k=>el[k]??null;
    el.removeAttribute=k=>delete el[k];
    el.addEventListener=()=>{};
  }
  ok.addEventListener=(event,fn)=>{if(event==="click")ok.onConfirm=fn;};
  const confirmClick=ok.click;
  ok.click=()=>{if(ok.onConfirm)ok.onConfirm();confirmClick();};
  if(scenario==="override"){
    ok.hasAttribute=k=>k==="formaction";
    ok.formAction="https://other.invalid/";
  }
  const old=d.querySelectorAll;
  d.querySelectorAll=s=>s==='input[type="password"]'?(scenario==="duplicate"?[field,field]:[field]):old.call(d,s);
  if(scenario==="changed")w.location.search="?DocID=001";
  if(resumePassword){
    check(run(w,"resume-verify"),"PASSWORD");
    check(run(w,"raise").startsWith("STOP|"),true);
  }
  const result=run(w,"password");
  if(scenario==="ok"||scenario==="after receipt"||resumePassword){
    check(result,"OK");
    check(run(w,"password"),"OK");
    check(field["aria-label"],"Invest-"+autoData.autoKey+"-input");
    check(ok["aria-label"],"Invest-"+autoData.autoKey+"-ok");
    check(d.title,"Invest-"+autoData.autoKey);
    check(run(m.opWin,"opinion").startsWith("STOP|"),true);
    check(run(w,"password-confirm"),"WAIT");
    const before=[...m.clicks];
    field.value="synthetic value";
    check(run(w,"password-confirm"),"OK");
    check(run(w,"password-confirm").startsWith("STOP|"),true);
    check(m.clicks,[...before,"암호확인"]);
    close();
    check(run(m.opWin,"opinion"),"OK");
  }else{
    check(result.startsWith("STOP|"),true);
    check(m.clicks,resumePassword?[]:["정보확인","원문결재올림"]);
  }
  check(field["aria-label"],undefined);
  check(d.title,"접수");
}
console.log("Total simulated tests:",tests,"passed");

// 보조 수집기를 가상의 Chrome 탭과 실제 생성된 판독 함수로 검증한다.
async function verifyCollector(){
  const ext=f=>fs.readFileSync(path.join(base,"목록읽기",f),"utf8");
  const fn=Function(ext("reader.js")+";return readDocument")();
  const collect=Function(ext("collector.js")+";return collectInbox")();
  check(JSON.parse(ext("manifest.json")).permissions,["scripting"]);
  check(ext("reader.js").includes("function receive"),false);
  for(const f of ["review.js","start.js"])new Function(ext(f));
  for(const fail of ["","wrong title","no popup","changed","other opener","duplicate","error"]){
    const data=page([inboxHeader,...items.map(itemRow)],"수신문서 [총 4 개]");
    const removed=[];
    let created,clicks=0,activeId=0,views=0;
    const entry=new Map(),origin="https://"+host;
    for(let i=0;i<items.length;i++)data.lines[i+1].cells[1].dispatchEvent=e=>{
      if(e.type!=='dblclick')return;
      clicks++;views=0;
      created({openerTabId:12,id:78});
      created({openerTabId:11,id:79});
      if(fail==="no popup")return;
      activeId=fail==="duplicate"?1:clicks;
      const tab={openerTabId:fail==="other opener"?32:11,id:20+clicks,url:origin+popup+"?DocID="+activeId,status:"complete"};
      entry.set(tab.id,tab);created(tab);
    };
    const api={tabs:{
      get:async id=>{
        if(id===79)return {id,openerTabId:11,url:origin+"/myoffice/ezApproval/ezAPROPINION/apropinion.aspx",status:"complete"};
        if(id===78)throw Error("unexpected tab");
        const t=entry.get(id);
        if(fail==="changed"&&++views>1)return {...t,url:origin};
        return t;
      },
      onCreated:{addListener(f){created=f},removeListener(f){check(f,created);created=null}},
      remove:async id=>removed.push(id)},
      scripting:{executeScript:async ({target,func,args})=>{
        if(fail==="error")throw Error("internal");
        check(func,fn);
        let doc=data,url=origin+portal;
        if(target.tabId!==11){
          doc=detailDoc(clicks===1?"완료품의":"원안품의");
          doc.lines[4].cells[1].innerText=fail==="wrong title"?"<원안품의>_오류":items[clicks-1];
          url=entry.get(target.tabId).url;
        }
        const execute=Function("document","location","return ("+func.toString()+")(...arguments[2])");
        return [{result:execute(doc,new URL(url),args)}];
      }}};
    const result=await collect(api,11,fn,async()=>{},()=>{});
    if(fail){
      check(!!result.error,true);check(result.lines,undefined);check(removed,fail==="duplicate"?[21]:[]);
    }else{
      check(result.error,undefined);check(result.n,4);check(removed,[21,22,23,24]);
      check(result.lines.split("\n").filter(l=>l.startsWith("{")).map(l=>JSON.parse(l).kind),["완료보고","원안품의","원안품의","원안품의"]);
      check(result.lines.endsWith("END\n"),true);
    }
    check(created==null,true);
  }
}
verifyCollector().then(()=>console.log("Including extension checks:",tests,"passed")).catch(err=>{console.error(err);process.exitCode=1});

{
  const autoTicket={...data,autoReceive:true,autoScheme:"http",autoKey:"a".repeat(32)};
  const before=receipts;
  for(const [permit,mode,channel] of [
    [autoTicket,"test","AUTO"], [data,"live","AUTO"], [autoTicket,"live","RECEIVE"],
    [{...autoTicket,id:"999"},"live","AUTO"], [{...autoTicket,amount:"1000"},"live","AUTO"],
    [{...autoTicket,autoKey:undefined},"live","AUTO"]
  ]){
    check(/^(STOP|HOLD)\|/.test(simulate(permit,1,mode,false,"",popup,channel)),true);
  }
  check(receipts,before);
  check(simulate(autoTicket,1,"live",false,"",popup,"AUTO"),"LIVE");
  check(receipts,before+1);check(buttons.length,0);
  check(receiptStorage.getItem("invest-rpa-approval-stage").endsWith("|line"),true);

  const two=page([inboxHeader,itemRow(incoming[0],0)],"수신문서 [총 2개]");
  const firstRow=two.lines, lastRow=page([inboxHeader,itemRow(incoming[2],0)]).lines;
  const frame={innerText:"이전 1 2 다음"};
  function control(label, rows){
    const element={...two.el(label),closest(s){return s==="table"?frame:s.startsWith("a,[onclick]")?element:null},
      getAttribute:a=>a==="href"?"javascript:goPage("+label+")":null,
      click(){two.lines=rows;two.links=label==="1"?[next]:[first];}};
    return element;
  }
  const first=control("1",firstRow), next=control("2",lastRow);
  two.lines=lastRow;two.links=[first];
  inbox(two,"reset");
  check(inbox(two,"first"),"WAIT");
  check(inbox(two,"first"),"READY");
  check(pick(two,toReceive,true),"NEXT");
  check(inbox(two,"advance"),"WAIT");
  check(pick(two,toReceive,true),"MATCH");
}
console.log("Automatic browser checks included:",tests,"passed");

const reusedInbox = received(incoming);
reusedInbox.visibilityState="hidden";
check(inbox(reusedInbox,"reset").startsWith("STOP|"),true);
const useCollectedInbox=new Function("document","mode","location","permit","allowHiddenInbox",inboxReader);
const inboxLocation={hostname:host,pathname:portal,protocol:"https:"};
check(useCollectedInbox(reusedInbox,"reset",inboxLocation,pack(toReceive),true),"READY");
check(useCollectedInbox(reusedInbox,"locate",inboxLocation,pack(toReceive),true),"MATCH");
check(useCollectedInbox(reusedInbox,"locate",{...inboxLocation,pathname:popup},pack(toReceive),true).startsWith("STOP|"),true);
check(useCollectedInbox(reusedInbox,"locate",{...inboxLocation,hostname:"wrong.example"},pack(toReceive),true).startsWith("STOP|"),true);

function headerOnly(total){
  const doc=detailDoc();
  doc.lines[5].cells[1].innerText=total+" (천원)";
  doc.lines.splice(8,2);
  return doc;
}
const confirmedAmount={...data,amount:"3200",confirmedExecution:{total:"3,200",approval:"3208",originalDate:one.original_date}};
const readHeader=read(headerOnly("3,200"));
check(readHeader.header_total,"3,200");
check(readHeader.issue,"");
check(readHeader.executed,"3,200");
const blankCompletionTotal=detailDoc();
blankCompletionTotal.lines[5].cells[1].innerText="";
check(read(blankCompletionTotal).executed,"");
check(read(blankCompletionTotal).issue,"상단 총금액(천원) 없음");
blankCompletionTotal.lines[5].cells[1].innerText="4,000(원)";
check(read(blankCompletionTotal).executed,"");
check(read(blankCompletionTotal).issue,"상단 총금액 숫자·천원 단위 확인");
const verifyHeader=(ticket,fixture)=>simulate(ticket,1,"test",true,"",popup,"RECEIVE",fixture);
check(verifyHeader(confirmedAmount,()=>headerOnly("3,200")),"REVIEW");
check(verifyHeader(confirmedAmount,()=>headerOnly("5,800")).startsWith("STOP|"),true);
check(verifyHeader({...confirmedAmount,id:"0000321"},()=>headerOnly("3,200")).startsWith("STOP|"),true);
check(verifyHeader({...confirmedAmount,confirmedExecution:undefined},()=>headerOnly("3,200")),"REVIEW");
check(verifyHeader({...confirmedAmount,confirmedExecution:undefined},()=>headerOnly("5,800")).startsWith("STOP|"),true);
check(verifyHeader({...confirmedAmount,confirmedExecution:undefined},()=>blankCompletionTotal).startsWith("STOP|"),true);
check(verifyHeader({...confirmedAmount,confirmedExecution:undefined},()=>{
  const doc=headerOnly("3,200");
  doc.lines.push(page([["집행금액 (천원)","5,800"]]).lines[0]);
  return doc;
}),"REVIEW");
