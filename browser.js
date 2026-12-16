// 실행 위치는 사내 전자결재 포털 또는 '접수' 상세 팝업이다.
// Power Automate Desktop에서 이 파일을 읽어 ExecuteScript를 호출한다.
function ExecuteScript() {
  const mode="__MODE__";
  const host="__PORTAL_HOST__";
  const portal=/^\/myoffice\/ezportal\/index_portal\.aspx$/i;
  const detail=/^\/myoffice\/ezapproval\/recei?ve?ui\/recei?ve?_conn_cross\.aspx$/i;
  const stop=why=>"STOP|"+why;
  if(location.hostname!==host || !/^https?:$/.test(location.protocol)) return mode==="probe"?"OTHER":stop("대상 사이트 아님");
  if(mode==="probe"){
    if(/\/ezAPROPINION\//i.test(location.pathname)) return "OPINION";
    if(!detail.test(location.pathname)) return "OTHER";
    const ids=[...new URLSearchParams(location.search)].filter(([k])=>k.toLowerCase()==="docid");
    return ids.length===1 && /^[A-Za-z0-9._:-]{1,100}$/.test(ids[0][1]) ?
      "READY" : "NOID";
  }
  // 실행 중 보관한 미접수 원문만 다시 연결하거나 정리한다.
  if(mode==="retain" || mode==="reuse" || mode==="release"){
    if(typeof runId!=="string" || !/^run_[a-f0-9]{24,32}$/.test(runId) ||
       !detail.test(location.pathname) || window.top!==window)return "OTHER";
    const ids=[...new URLSearchParams(location.search)].filter(([k])=>k.toLowerCase()==="docid");
    if(ids.length!==1 || !/^\d{1,40}$/.test(ids[0][1]))return "OTHER";
    const root=document.documentElement, attr="data-pad-invest-retained";
    const label="InvestDoc-"+runId+"-"+ids[0][1];
    if(root.hasAttribute("data-pad-invest-submitted") || root.hasAttribute("data-pad-invest-stage") ||
       document.getElementById("pad-invest-verify"))return "OTHER";
    if(mode==="retain"){
      if(root.hasAttribute(attr))return "OTHER";
      root.setAttribute(attr,label);
      root.setAttribute(attr+"-title",document.title);
      document.title=label;
      return "KEPT";
    }
    if(root.getAttribute(attr)!==label || document.title!==label)return "OTHER";
    if(mode==="release")return "CLOSE";
    if(typeof expectedId!=="string" || ids[0][1]!==expectedId)return "OTHER";
    document.title=root.getAttribute(attr+"-title")||"접수";
    root.removeAttribute(attr);
    root.removeAttribute(attr+"-title");
    return "READY";
  }
  const slim=s=>String(s||"").replace(/[\s\u200b\ufeff]+/g,"");
  const flat=s=>String(s||"").replace(/\s+/g," ").trim();
  function kind(s) {
    if(slim(s).includes("부분완료")) return "부분완료보고";
    let m=slim(s).match(/^[<〈《【\[(]?(부분완료보고|부분완료|원안품의|완료보고품의|완료품의|완료보고)(?:[>〉》】\])_\-]|$)/);
    return !m?"":m[1].startsWith("부분")?"부분완료보고":m[1].startsWith("완료")?"완료보고":"원안품의";
  }
  const text=e=>flat(e && (e.innerText||e.textContent));
  const visible=e=>!!(e && e.getClientRects().length && e.ownerDocument.defaultView.getComputedStyle(e).visibility!=="hidden");
  function frames(d,out=[]) {
    if(!d || out.includes(d) || out.length>45) return out;
    out.push(d);
    for(const f of d.querySelectorAll("frame,iframe")){
      try { if(visible(f)) frames(f.contentDocument,out) } catch (_) {}
    }
    return out;
  }

  const rows=d=>Array.from(d.querySelectorAll("tr")).filter(visible);
  const cells=r=>Array.from(r.cells||[]).filter(visible);
  const plain=e=>!e.querySelector("table") && text(e).length<600;
  function key(s) {return slim(s).replace(/[<>〈〉《》【】[\]()_]/g,"").toLowerCase()}
  const docs=(mode==="title"||mode==="detail"||mode==="receipt")?frames(document):[];
  function readPopup(){
    if(!detail.test(location.pathname)) return stop("팝업 주소가 다릅니다");
    const docid=Array.from(new URLSearchParams(location.search)).find(x=>x[0].toLowerCase()==="docid")?.[1]||"";
    if(!/^[A-Za-z0-9._:-]{1,100}$/.test(docid)) return stop("DocID 확인 필요");
    const grid=docs.flatMap(d=>rows(d).map(r=>cells(r))).filter(r=>r.length);
    const normalizeText=s=>String(s||"").normalize("NFKC").replace(/[\u00ad\u200b-\u200f\u2060\ufeff]/g,"");
    const labels=new Map();
    function labelOf(e){
      if(!labels.has(e))labels.set(e,slim(normalizeText(text(e))).replace(/:$/,""));
      return labels.get(e);
    }
    function valueOf(e){
      const fields=[...e.querySelectorAll("input,textarea,select")].filter(x=>visible(x) &&
        !/^(hidden|radio|checkbox|button|submit|password|file)$/i.test(x.type));
      const vals=[...new Set(fields.map(x=>flat(x.value)).filter(Boolean))];
      return vals.length ? vals.join(" / ") : text(e);
    }
    const all=(names)=>{
      const values=[];
      for(const row of grid){
        for(let j=0;j<row.length-1;j++){
          if(!names.some(s=>s.normalize("NFKC")===labelOf(row[j]))) continue;
          const item=valueOf(row[j+1]);
          if(item && item.length<500) values.push(item);
        }
      }
      return [...new Set(values)];
    };
    const titles=all(["제목"]).filter(kind);
    if(!titles.length) return "WAIT";
    const title=titles[0];
    if(mode==="title") return key(title);
    const doc={docid,title,kind:kind(title)};
    if(grid.some(row=>row.some(e=>plain(e)&&/^(?:투자)?부분완료(?:보고)?(?:요약)?$/.test(slim(text(e)))))) doc.kind="부분완료보고";
    if(doc.kind==="부분완료보고") return JSON.stringify(doc);
    const issues=[];
    if(titles.length!==1) issues.push("제목 여러 개");
    const field=(name,labels,normalize,required=true)=>{
      const values=[...new Set(all(labels).map(normalize).filter(Boolean))];
      if(values.length>1 || (required && values.length!==1)) issues.push(labels[0]+" 확인");
      doc[name]=values.length===1?values[0]:"";
    };
    field("code",["투자코드"],s=>slim(s).toUpperCase());
    field("account",["계정"],slim,doc.kind==="원안품의");
    doc.readerVersion=6;
    const trace={version:doc.readerVersion,money:[],sign:[]};
    const labelsByTable=new Map();
    function summaryCell(e){
      const table=e.closest("table");
      if(!table) return false;
      if(!labelsByTable.has(table)){
        const names=new Set(grid.filter(r=>r[0].closest("table")===table)
          .flatMap(r=>r.map(labelOf)));
        labelsByTable.set(table,names);
      }
      const names=labelsByTable.get(table);
      const hasBudget=[...names].some(s=>/^예산금액(?:\(천원\)|\[천원\]|천원)?$/.test(s));
      return names.has("투자코드") && (hasBudget || (names.has("내용") && names.has("목적")));
    }
    function amount(name,caption,required){
      const values=new Set();
      const rejected=[];
      let hasSummaryValue=false;
      for(const row of grid) for(let i=0;i<row.length;i++){
        const label=labelOf(row[i]);
        const unit=s=>/^(?:\(천원\)|\[천원\]|천원)$/.test(s);
        if(!label.startsWith(caption) || !(label===caption||unit(label.slice(caption.length)))) continue;
        let hasUnit=label!==caption, n=i+1, raw="";
        for(;n<row.length && n<=i+4;n++){
          raw=flat(valueOf(row[n])).normalize("NFKC");
          if(unit(slim(raw))){hasUnit=true;raw="";continue}
          if(raw) break;
        }
        if(n+1<row.length && unit(labelOf(row[n+1]))) hasUnit=true;
        if(/(?:\(천원\)|\[천원\]|천원)$/.test(slim(raw))) hasUnit=true;
        const value=raw.replace(/\s*(?:\(천원\)|\[천원\]|천원)$/,"").replace(/^[₩￦]\s*/,"").replace(/\s*,\s*/g,",").trim();
        const ok=hasUnit && /^(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,3})?$/.test(value);
        const summary=summaryCell(row[i]);
        const word=slim(raw);
        const nextAmountHeader=doc.kind==="완료보고" && name==="approval" &&
          /^집행금액(?:\(천원\)|\[천원\]|천원)$/.test(word) && n+1<row.length;
        const header=nextAmountHeader || /^(?:비고|구분|계정|항목|내역|수량|단가|업체|금액|합계|증감|차이|차액|잔액|단위|사유|규격|내용|일정|집행|실적|예산|계획|일자|세액|적요|품명|비율|순번|계정과목)$/.test(word);
        const textOnly=/^[가-힣]{2,12}$/.test(word) && !/(?:원|만|억|천|미정|없음|취소|보류|제외|미입력|미확정|해당없음)$/.test(word);
        if(trace.money.length<8) trace.money.push([name,hasUnit,n-i,raw.length,ok,summary,header,textOnly]);
        if(ok){
          values.add(value);
          if(summary) hasSummaryValue=true;
        }else if(hasUnit && (required||raw)){
          rejected.push({summary,header,textOnly});
        }
      }
      if(doc.kind==="완료보고" && !values.size && !rejected.length){
        // 일부 완료 양식은 표의 셀 대신 본문 텍스트로 금액을 표시한다.
        const letters=caption.split("").join("\\s*");
        const label=new RegExp("(?:^|\\n)\\s*"+letters+
          "\\s*(?:\\(\\s*천\\s*원\\s*\\)|\\[\\s*천\\s*원\\s*\\]|천\\s*원)\\s*:?\\s*"+
          "((?:\\d{1,3}(?:,\\d{3})+|\\d+)(?:\\.\\d{1,3})?)(?![\\d,.])(?=\\s|$)","g");
        for(const d of docs){
          const body=normalizeText(d.body?.innerText||d.body?.textContent);
          for(const match of body.matchAll(label))values.add(match[1]);
        }
      }
      // 요약표 안에서도 같은 금액 표제가 열 제목으로 반복된다.
      // 요약표의 유효한 금액이 있을 때만 같은 표의 알려진 열 제목을 무시한다.
      const invalid=rejected.some(x=>x.summary
        ? !(hasSummaryValue && x.header)
        : !(x.header || (hasSummaryValue && x.textOnly)));
      doc[name]=values.size===1&&!invalid?[...values][0]:"";
      if(values.size>1) issues.push(caption+"(천원) 여러 금액 불일치");
      else if(invalid || (required&&!doc[name])) issues.push(caption+"(천원) 확인");
    }
    if(doc.kind==="원안품의"){
      // 승인 금액은 문서 상단 투자요약의 총금액이다. 본문 이미지와 내역표는 참조하지 않는다.
      const totals=new Set();
      const unit="(?:\\(\\s*천\\s*원\\s*\\)|\\[\\s*천\\s*원\\s*\\]|천\\s*원)";
      const unitOnly=new RegExp("^"+unit+"$");
      const format=new RegExp("^((?:\\d{1,3}(?:,\\d{3})+|\\d+)(?:\\.\\d{1,3})?)\\s*("+unit+")?$");
      const metadata=row=>row.some(e=>/^(?:투자구분|투자유형|계정코드|계정)$/.test(labelOf(e)));
      let missing=false,invalid=false;
      for(const [idx,row] of grid.entries()){
        for(let i=0;i<row.length;i++){
          const label=labelOf(row[i]);
          if(label!=="총금액" && !(label.startsWith("총금액")&&unitOnly.test(label.slice(3))))continue;
          const table=row[i].closest("table");
          if(!metadata(row) && ![grid[idx-1],grid[idx+1]].some(r=>
              r && table && r[0].closest("table")===table && metadata(r)))continue;
          let n=i+1,hasUnit=label!=="총금액";
          if(row[n] && unitOnly.test(labelOf(row[n]))){hasUnit=true;n++}
          const raw=row[n]?normalizeText(valueOf(row[n])).trim().replace(/\s*,\s*/g,","):"";
          if(!raw){missing=true;continue}
          const hit=raw.match(format);
          if(!hit || !(hasUnit || hit[2] || (row[n+1] && unitOnly.test(labelOf(row[n+1]))))){
            invalid=true;continue;
          }
          totals.add(hit[1]);
        }
      }
      doc.approval=doc.header_total="";
      if(totals.size>1)issues.push("상단 총금액(천원) 여러 값 불일치");
      else if(invalid)issues.push("상단 총금액 숫자·천원 단위 확인");
      else if(missing || !totals.size)issues.push("상단 총금액(천원) 없음");
      else doc.approval=doc.header_total=[...totals][0];
    }else{
      amount("approval","품의금액",false);
      amount("executed","집행금액",true);
      // 화면으로 확인한 완료금액을 대조할 때 쓰는 독립적인 표지 값이다.
      const totals=all(["총금액"]).map(normalizeText);
      const total=totals.length===1 && totals[0].match(
        /^((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,3})?)\s*\(\s*천\s*원\s*\)$/);
      if(total)doc.header_total=total[1];
    }
    if(mode==="detail" && doc.kind==="완료보고" && issues.includes("집행금액(천원) 확인") &&
        !trace.money.some(item=>item[0]==="executed") && document.readyState){
      // 제목과 결재선이 먼저 뜨는 창은 본문이 표시될 때까지 다시 읽는다.
      const key="data-pad-invest-body-wait";
      const started=Number(document.documentElement.getAttribute(key));
      if(!started)document.documentElement.setAttribute(key,String(Date.now()));
      if(!started || Date.now()-started<5500)return "WAIT";
    }
    doc.observed=new Date(Date.now()+9*3600000).toISOString().slice(0,10);
    field("draft",["기안일","기안일자"],s=>flat(s).split(" ")[0],false);
    if(doc.kind==="완료보고")field("original_date",["품의승인(실적)","품의승인（실적）"],s=>/^20\d\d[./-]\d{1,2}[./-]\d{1,2}$/.test(s)?s:"",false);
    doc.content=(all(["내용"])[0]||"").slice(0,180);
    // 발신 결재선의 마지막 일시를 승인 표시와 연결한다. 서명 이미지나 별도 상태 행도 확인한다.
    const stamps=[];
    const stampRE=/((?:20\d{2}[-./])?\d{1,2}[-./]\d{1,2})\s*(\d{1,2}:\d{2})(?::\d\d)?/g;
    function signInfo(e){
      const label=flat(text(e)+" "+[...e.querySelectorAll("img")].map(x=>x.alt||x.title||"").join(" "));
      const times=[...label.matchAll(stampRE)];
      const status=slim(label.replace(stampRE,"")).replace(/[()[\]<>]/g,"");
      const type=status.match(/^(최종승인|승인|상신|협조|반려|대기|전결|합의|미결|보류|결재중)$/)?.[1]||"";
      const time=times.length===1?times[0][1]+" "+times[0][2]:"";
      return {type,time};
    }
    for(const d of docs){
      const rr=rows(d).map(cells);
      const end=rr.findIndex(row=>row.some(x=>["기안자","기안일","기안일자","문서번호","제목"].includes(labelOf(x))));
      const top=rr.slice(0,end<0?28:end);
      const sender=top.findIndex(row=>row.some(e=>labelOf(e)==="발신부서"));
      if(sender<0&&!slim(text(d.body)).includes("발신부서")) continue;
      const receiver=top.flat().find(e=>labelOf(e)==="수신부서");
      const edge=receiver?.getBoundingClientRect?.().left;
      let last=null;
      for(let i=Math.max(0,sender);i<top.length;i++){
        const row=top[i];
        const recv=row.findIndex(e=>labelOf(e)==="수신부서");
        const info=row.slice(0,recv<0?row.length:recv).map(e=>{
          const rect=e.getBoundingClientRect?.();
          if(rect && edge!==undefined && rect.left>=edge-2) return {type:"",time:""};
          return signInfo(e);
        });
        const times=info.filter(x=>x.time);
        const marks=info.filter(x=>x.type);
        if(times.length || marks.length){
          if(trace.sign.length<12) trace.sign.push([i,row.length,times.length,marks.length,marks.at(-1)?.type||""]);
        }
        if(!times.length){
          if(marks.length && !["승인","최종승인"].includes(marks.at(-1).type)) last=null;
          continue;
        }
        for(let j=0;j<info.length;j++){
          const cell=info[j];
          if(!cell.time) continue;
          if(!cell.type){
            for(const k of [i+1,i-1]){
              if(!top[k] || row[j].closest("table")!==top[k][0]?.closest("table")) continue;
              const other=top[k];
              const rect=row[j].getBoundingClientRect?.();
              const aligned=rect?other.filter(e=>{
                const b=e.getBoundingClientRect();
                return Math.abs(b.left+b.right-rect.left-rect.right)<6;
              }):other.length===row.length?[other[j]]:[];
              if(aligned.length!==1) continue;
              const peer=signInfo(aligned[0]);
              if(peer.type&&!peer.time){cell.type=peer.type;break}
            }
          }
          last=cell;
        }
        if(marks.length && info.slice(info.findLastIndex(x=>x.time)+1).some(x=>x.type)) last=null;
      }
      if(last && ["최종승인","승인"].includes(last.type)) stamps.push(last.time);
    }
    const uniq=[...new Set(stamps)];
    if(uniq.length===1) doc.stamp=uniq[0]; else issues.push("좌측 상단 최종 승인 날짜 확인");
    if(issues.length) doc.trace=trace;
    doc.issue=issues.join(", ");
    return JSON.stringify(doc);
  }
  if(mode==="title" || mode==="detail") return readPopup();
  // 목록에서 한 건을 선택하는 단계와 실제 열기 단계를 분리한다.
  let phase="포털 확인";
  try {
    if(!portal.test(location.pathname)) return stop("수신문서함 탭의 주소를 확인하세요");
    // 같은 실행에서 수집을 마친 브라우저 인스턴스는 다른 탭 뒤에 있어도 사용할 수 있다.
    const knownInbox=typeof allowHiddenInbox!=="undefined" && allowHiddenInbox;
    if(document.visibilityState==="hidden" && !knownInbox) return stop("다른 그룹웨어 탭에 연결됨 · 수신문서함 탭만 남겨 주세요");
    const root=document.documentElement;
    const attr="data-pad-invest-scan";
    const initial=()=>({seen:[],pages:[],scanned:0});
    if(mode==="refresh-inbox"){
      const menus=new Set();
      for(const d of frames(document)){
        for(const el of d.querySelectorAll("a,button,[onclick],[role=button]")){
          if(!visible(el) || el.disabled || el.getAttribute("aria-disabled")==="true")continue;
          if(!/^수신문서(?:함)?(?:\([\d,]+\))?$/.test(slim(text(el))))continue;
          const href=el.getAttribute("href")||"", onClick=el.getAttribute("onclick")||"";
          if(/일괄|접수|반송|폐기|삭제|배포|이송|submit\s*\(/i.test(href+" "+onClick))continue;
          if(href&&!/^(?:javascript:|#)/i.test(href)&&new URL(href,location.href).origin!==location.origin)continue;
          menus.add(el);
        }
      }
      if(menus.size!==1)return "READY";
      [...menus][0].click();
      return "NAVIGATED";
    }
    if(mode==="reset"){
      root.setAttribute(attr,JSON.stringify(initial()));
      return "READY";
    }
    phase="목록 상태";
    const raw=root.getAttribute(attr);
    if(!raw && mode!=="scan") return stop("수신문서함 탭이 새로고침됨 · 첫 페이지에서 다시 실행하세요");
    let state=raw?JSON.parse(raw):initial();
    if(mode==="arrival") return state.arrival ? state.arrival+(state.inboxKey?"|"+state.inboxKey:"") : "";
    if(!["scan","prepare","open","advance","locate","first"].includes(mode)) return stop("잘못된 목록 단계");
    const save=()=>root.setAttribute(attr,JSON.stringify(state));
    function waitFor(reason){
      if(mode==="open"||mode==="advance") return stop(reason);
      state.loops=(state.loops||0)+1; save();
      return state.loops>7?stop(reason):"WAIT";
    }
    phase="화면 탐색";
    const scopes=frames(document);
    const headers=[],totals=new Set();
    let inbox=false,blocked=0;
    for(const d of scopes){
      const body=slim(text(d.body));
      if(body.includes("수신문서")) inbox=true;
      for(const m of body.matchAll(/수신문서(?:함)?[\[(]?총([\d,]+)(?:개|건)/g)) totals.add(Number(m[1].replaceAll(",","")));
      for(const f of d.querySelectorAll("frame,iframe")){
        try {if(visible(f)&&!f.contentDocument) blocked++}catch(_){blocked++}
      }
      for(const row of rows(d)){
        const a=cells(row);
        if(a.length<3)continue;
        const labels=a.map(el=>slim(text(el)).replace(/[▲▼△▽↕]/g,""));
        const cols=[labels.indexOf("문서상태"),labels.indexOf("제목"),labels.findIndex(s=>s==="도착일자"||s==="도착일시")];
        if(Math.min(...cols)>=0) headers.push({d,cols});
      }
    }
    const diag=" · 화면 "+scopes.length+" / 접근제한 "+blocked+" / 표 "+headers.length;
    if(!inbox) return waitFor("수신문서함을 찾지 못함 · 그룹웨어 탭 확인"+diag);
    if(headers.length>1||totals.size>1) return stop("수신문서 표 또는 건수 중복"+diag);
    const total=totals.size?[...totals][0]:null;
    if(!headers.length && total===0 && !state.scanned){
      if(mode==="first")return "READY";
      root.removeAttribute(attr);return "DONE";
    }
    if(!headers.length) return waitFor("문서상태·제목·도착일자 열을 찾지 못함"+diag);
    phase="도착 행 판독";
    const {d:scope,cols}=headers[0];
    const collect=d=>{
      const found=[];
      for(const r of rows(d)){
        const a=cells(r);
        if(a.length<=Math.max(...cols) || !plain(a[cols[0]]))continue;
        if(slim(text(a[cols[0]]))!=="도착")continue;
        const el=a[cols[1]],name=text(el);
        const dateText=flat(text(a[cols[2]]));
        const arrival=dateText.match(/20\d\d[-./]\d{1,2}[-./]\d{1,2}/)?.[0];
        found.push({r,el,name,arrival,dateText,d});
      }
      return found;
    };
    let list=collect(scope);
    if(!list.length && total!==null && total>0){
      const other=scopes.filter(d=>d!==scope).map(collect).filter(a=>a.length);
      if(other.length===1) list=other[0];
      if(other.length>1)return stop("여러 화면에 도착 행이 있음"+diag);
    }
    if(!list.length && total!==0)return waitFor("도착 행 없음 · 표시 건수 "+(total??"미확인")+diag);
    if(list.some(it=>!it.name||!it.arrival))return stop("도착 행 제목 또는 날짜 확인 필요");
    if(total!==null && list.length>total)return stop("도착 행 수와 표시 건수가 다름");
    if(state.total!==undefined && total!==state.total)return stop("수신 건수가 바뀌었습니다. 1쪽부터 다시 조회하세요");
    state.total=total;
    if(mode==="prepare")state.incremental=typeof inboxHistory==="string" && !!inboxHistory;
    if(state.incremental){
      for(const item of list){
        const {r,el,name,dateText}=item;
        const nodes=[r,el,el.querySelector("a,[ondblclick],[onclick]")].filter(Boolean);
        const ids=nodes.flatMap(node=>["docid","data-docid","data-doc-id","href","onclick","ondblclick"]
          .flatMap(k=>(node.getAttribute(k)||"").match(/\d{4,40}/g)||[]));
        const fingerprint=JSON.stringify([cells(r).map(text),ids]);
        const bytes=new TextEncoder().encode(fingerprint);
        if(bytes.length<=3072 && (/\d{1,2}:\d{2}/.test(dateText) || ids.length))
          item.inboxKey=btoa(String.fromCharCode(...bytes));
      }
    }
    const page=JSON.stringify(list.map(it=>[it.name,it.dateText,it.inboxKey]));
    const pagerLinks=()=>[...scope.querySelectorAll("a,button,span,b,strong,td,img,[onclick]")].filter(visible);
    const inPager=e=>!/^(?:도착|접수)$/.test(slim(text(e.closest("tr")?.cells?.[0]))) &&
      /다음|이전/.test(text(e.closest("table")||e.parentElement?.parentElement));
    const pagerNumbers=links=>links.filter(x=>/^\d{1,3}$/.test(slim(text(x))) &&
      !x.closest("tr")?.querySelector("input[type=checkbox]"));
    const pageActions=nodes=>[...new Set(nodes.map(x=>x.closest("a,[onclick]")).filter(x=>x && !x.disabled &&
      x.getAttribute("aria-disabled")!=="true" &&
      /pag|list|next|prev|goTo|move|first/i.test([x.getAttribute("href"),x.getAttribute("onclick")].join(" ")) &&
      !/접수|반송|폐기|삭제|배포|이송|submit\s*\(/i.test([x.getAttribute("href"),x.getAttribute("onclick")].join(" "))))];
    if(mode==="first"){
      phase="첫 페이지";
      if(total!==null && list.length===total){
        root.setAttribute(attr,JSON.stringify(initial()));
        return "READY";
      }
      if(state.beforeFirst && state.beforeFirst!==page){
        root.setAttribute(attr,JSON.stringify(initial()));
        return "READY";
      }
      const links=pagerLinks(), numbers=pagerNumbers(links).filter(inPager);
      const selected=numbers.some(x=>slim(text(x))==="1" &&
        (x.closest('[aria-current="page"],[aria-selected="true"]') || (x.matches("b,strong,span")&&!x.closest("a,[onclick]"))));
      if(selected){
        root.setAttribute(attr,JSON.stringify(initial()));
        return "READY";
      }
      if(state.beforeFirst)return waitFor("첫 페이지로 이동하지 않았습니다");
      const first=pageActions(numbers.filter(x=>slim(text(x))==="1"));
      const controls=pageActions(links.filter(x=>inPager(x) && /^(?:첫페이지|처음|맨처음|첫쪽)$/.test(slim(text(x)||x.alt||x.title))));
      const choices=first.length?first:controls;
      if(choices.length!==1)return stop("수신문서함 첫 페이지 버튼 확인 필요");
      state.beforeFirst=page;save();
      choices[0].click();
      return "WAIT";
    }
    if((mode==="open"||mode==="advance") && state.page!==page) return stop("목록이 바뀌어 열기 중단");
    if(state.pending===page)return waitFor("다음 페이지로 이동하지 않았습니다");
    if(state.page!==page){
      if(state.pages.includes(page))return stop("같은 페이지 반복");
      state.pages.push(page);state.page=page;state.pending=null;
      state.scanned+=list.length;state.seen=[];state.selected=null;
    }
    state.loops=0;
    phase="문서 선택";
    if(mode==="locate"){
      // 개별 접수용이다. 이 단계에서는 행을 열지 않고 현재 쪽에서 제목 한 건만 고른다.
      let envelope;
      try{envelope=JSON.parse(new TextDecoder().decode(Uint8Array.from(atob(permit.trim()),x=>x.charCodeAt(0))))}
      catch(_){return stop("검토 앱에서 한 건을 다시 준비하세요")}
      const t=envelope?.document;
      if(!["test","live"].includes(envelope?.mode)||!t||!t.id||!t.title||
        !["원안품의","완료보고"].includes(t.kind)||kind(t.title)!==t.kind)return stop("준비한 문서 구분 확인 필요");
      if(!Number.isFinite(t.until)||t.until<=Date.now()||t.until>Date.now()+181000)return stop("접수 준비 시간 만료 · 다시 준비하세요");
      if(state.selected===null && state.seen.length)return stop("이미 열기를 시도한 문서입니다");
      const matches=list.map((item,i)=>slim(item.name)===slim(t.title)?i:-1).filter(i=>i>=0);
      if(!matches.length){
        if(typeof autoSearch!=="undefined" && autoSearch && total!==null && state.scanned<total){
          state.seen=list.map((_,i)=>i);
          state.selected="PAGE";save();return "NEXT";
        }
        return stop("현재 쪽에 해당 제목 없음 · 수신함과 처리 상태 확인");
      }
      if(matches.length!==1)return stop("같은 제목이 여러 건입니다. 자동 열기 보류");
      const index=matches[0];
      if(kind(list[index].name)!==t.kind)return stop("목록 문서 종류 불일치");
      state.selected=index;state.arrival=list[index].arrival;
      state.seen=list.map((_,i)=>i).filter(i=>i!==index);
      save();
      return "MATCH";
    }
    if(mode==="open" && !Number.isInteger(state.selected))return stop("열기 대상 없음 · 중복 열기 차단");
    if(mode==="advance" && state.selected!=="PAGE")return stop("이동할 페이지 없음");
    const known=state.incremental && mode==="prepare" ? JSON.parse(atob(inboxHistory)) : {};
    for(let i=0;i<list.length;i++){
      if(state.seen.includes(i))continue;
      const {r,el,name,arrival,d}=list[i];
      const t=kind(name);
      if(!t||t==="부분완료보고"){
        state.seen.push(i);save();
        if(t)return "SKIP";
        continue;
      }
      if(mode==="prepare" && list[i].inboxKey){
        const signature=list[i].inboxKey;
        const previous=known[signature];
        if(typeof previous==="string" && /^\d{1,40}$/.test(previous) &&
           list.filter(item=>item.inboxKey===signature).length===1){
          state.seen.push(i);save();
          return "SEEN|"+previous;
        }
      }
      if(mode==="advance" || (mode==="open" && (state.selected!==i||state.arrival!==arrival))) return stop("선택한 도착 행이 변경됨");
      if(el.querySelector("input,button")||!key(name))return stop("제목 링크 확인 필요");
      const act=el.querySelector("a,[ondblclick],[onclick]")||el;
      const handler=[act,el,r].map(x=>[x.getAttribute("onclick"),x.getAttribute("ondblclick"),x.getAttribute("href")].join(" ")).join(" ");
      if(/일괄접수|반송|삭제|폐기|submit\s*\(|\.remove\s*\(/i.test(handler)||/^(접수|일괄접수|반송|삭제|폐기)$/.test(slim(text(act))))return stop("열기 동작 확인 필요");
      state.arrival=arrival;
      if(mode==="prepare"){
        state.inboxKey=list[i].inboxKey||"";
        state.selected=i;save();return key(name);
      }
      phase="제목 열기";
      state.selected=null;state.seen.push(i);save();
      const dbl=!!act.closest("[ondblclick]")||[act,el,r].some(x=>typeof x.ondblclick==="function");
      const singleLink=!dbl && (act.matches("a[href]") || /(?:window\.open|open(?:Doc|View|Window|Popup)|showDoc|readDoc)\s*\(/i.test(handler));
      if(singleLink){
        act.click();
      }else{
        // 일부 수신함은 클릭 때 선택한 행의 문서를 더블클릭 때 연다.
        // 각 이벤트 뒤에도 같은 제목·도착일·행인지 확인하고, 열기는 한 번만 한다.
        const target=act.matches("a[href]") && act!==el && !act.matches("[ondblclick]") ? el : act;
        if(target.matches("a[href]") && !/^(?:#|javascript:\s*(?:void\(0\);?)?)$/i.test(target.getAttribute("href")||""))return stop("제목 링크와 더블클릭 동작이 겹칩니다");
        const valid=()=>target.isConnected!==false && r.isConnected!==false &&
          text(el)===name && text(cells(r)[cols[2]])===list[i].dateText &&
          root.getAttribute(attr)===JSON.stringify(state);
        const bounds=target.getBoundingClientRect?.();
        const view=d.defaultView;
        const fire=(type,detail)=>target.dispatchEvent(new view.MouseEvent(type,{
          bubbles:true,cancelable:true,view,detail,button:0,buttons:type==="mousedown"?1:0,
          clientX:bounds?Math.floor(bounds.left+bounds.width/2):0,
          clientY:bounds?Math.floor(bounds.top+bounds.height/2):0
        }));
        for(const count of [1,2]){
          for(const type of ["mousedown","mouseup","click"]){
            if(!valid())return stop("선택 중 도착 행 변경 · 다시 조회하세요");
            fire(type,count);
          }
          if(!valid())return stop("선택한 문서가 변경되어 열기 중단");
          if(r.getAttribute("aria-selected")==="false")return stop("제목을 눌렀으나 해당 행이 선택되지 않았습니다");
        }
        fire("dblclick",2);
      }
      return mode==="open"?"OPENED":key(name);
    }
    if(mode==="open")return stop("선택된 문서를 찾지 못함");
    phase="페이지 이동";
    if(total!==null && state.scanned===total){root.removeAttribute(attr);return "DONE"}
    if(total!==null && state.scanned>total)return stop("수신 건수가 바뀌었습니다. 1쪽부터 다시 조회하세요");
    const links=[...scope.querySelectorAll("a,button,span,b,strong,td,img,[onclick]")].filter(visible);
    const pages=links.filter(x=>/^\d{1,3}$/.test(slim(text(x))) && !x.closest("tr")?.querySelector("input[type=checkbox]") &&
      (x.closest('a,[onclick],[aria-current=page]') || x.matches("b,strong,span")));
    const nextNo=state.pages.length+1;
    const nav=pages.filter(x=>Number(text(x))===nextNo && x.closest("a,[onclick]") &&
      /다음|이전/.test(text(x.closest("table")||x.parentElement?.parentElement)));
    const controls=links.filter(x=>slim(text(x)||x.alt||x.title)==="다음" && x.closest("a,[onclick]"));
    const next=(nav[0]||controls[0])?.closest("a,[onclick]");
    if(!next)return stop(total===null?"전체 건수 미확인 · 페이지 확인 필요":"목록 건수 불일치 · 첫 페이지 및 검색 조건 확인");
    const navText=[next.getAttribute("href"),next.getAttribute("onclick")].join(" ");
    if(!/pag|list|next|goTo|move/i.test(navText) || /접수|반송|폐기|submit\s*\(/i.test(navText)) return stop("페이지 링크 확인 필요");
    if(mode==="prepare"){state.selected="PAGE";save();return "NEXT"}
    state.pending=page;state.selected=null;save();next.click();return "WAIT";
  }catch(err){
    const reason=["TypeError","SyntaxError","SecurityError","InvalidStateError"].includes(err?.name)?err.name:"오류";
    return stop(phase+" 단계 · "+reason);
  }
}
