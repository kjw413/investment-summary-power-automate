  // PAD가 저장한 대장과 원문을 대조한 뒤 접수한다.
  // 실제 버튼만 찾고, 다른 작업명이 붙은 요소와 숨겨진 입력은 제외한다.
  const approvalStageKey="invest-rpa-approval-stage";
  const receivedDetail=/^\/myoffice\/ezapproval\/receivui\/recev_end_cross\.aspx$/i;
  function isApprovalDocument(path){
    return detail.test(path)||receivedDetail.test(path);
  }
  function actionButtons(doc,label){
    const result=new Set();
    const selector="button,input[type=button],input[type=submit],input[type=image],a,[role=button],[onclick]";
    for(const d of frames(doc)){
      for(const e of d.querySelectorAll(selector+",img[alt],[title],[aria-label],span,td,div")){
        if(!visible(e)||e.disabled||e.getAttribute("aria-disabled")==="true")continue;
        const input=e.tagName==="INPUT";
        if(input && !/^(button|submit|image)$/i.test(e.type))continue;
        const caption=slim((input?e.value:text(e))||e.getAttribute("aria-label")||e.alt||e.title);
        if(caption!==label)continue;
        let b=e.closest(selector)||(typeof e.onclick==="function"?e:null);
        if(!b && (label==="접수"||label==="결재올림") && d.defaultView.getComputedStyle(e).cursor==="pointer"){
          const panel=e.closest('tr,[role="toolbar"]')||e.parentElement?.parentElement;
          const group=slim(text(panel));
          const receivedToolbar=label==="결재올림"&&receivedDetail.test(d.defaultView.location?.pathname||location.pathname)&&group.includes("결재정보");
          if(!group.includes("원문서의견")||!group.includes("폐기")||(!group.includes("반송")&&!receivedToolbar))continue;
          b=e;
          while(b.parentElement && slim(text(b.parentElement))===label && b.parentElement!==panel)b=b.parentElement;
        }
        if(!b||!visible(b)||b.disabled||b.getAttribute("aria-disabled")==="true"||b.closest?.("#pad-invest-verify")?.id==="pad-invest-verify")continue;
        const body=slim(text(b));
        if(body && body!==label)continue;
        const meta=[b.title,b.getAttribute("href"),b.getAttribute("onclick"),b.getAttribute("aria-label")].join(" ");
        if(/일괄|반송|폐기|삭제|배포|이송/.test(meta) || (label!=="취소"&&/취소/.test(meta)))continue;
        result.add(b);
      }
    }
    return [...result];
  }
  function receiptScheme(){
    if(window.top!==window)return "";
    if(location.origin==="https://"+host && location.protocol==="https:" && window.isSecureContext===true)return "https";
    if(location.origin==="http://"+host && location.protocol==="http:")return "http";
    return "";
  }
  function autoAllowed(t){
    const scheme=receiptScheme();
    return !!scheme && scheme===(t.autoScheme===undefined?"https":t.autoScheme) && typeof t.autoKey==="string" && /^[a-f0-9]{32}$/.test(t.autoKey);
  }
  function receive(){
    if(!detail.test(location.pathname)) return stop("수신 상세 팝업이 아닙니다");
    let ticket,trial;
    try {
      const envelope=JSON.parse(new TextDecoder().decode(Uint8Array.from(atob(permit.trim()),x=>x.charCodeAt(0))));
      if(!["test","live"].includes(envelope.mode)||!envelope.document)return stop("개별 접수 준비를 다시 진행하세요");
      trial=envelope.mode==="test";
      ticket=envelope.document;
    } catch (_) {return stop("실적 검토 창에서 먼저 한 건을 선택해 주세요")}
    const automatic=ticket.autoKey!==undefined;
    const unattended=ticket.autoReceive===true;
    const autoCommand=typeof requestKind!=="undefined" && requestKind==="AUTO";
    if(unattended!==autoCommand || (unattended && (trial || !automatic)))
      return stop("자동 처리 요청과 결재암호 준비 상태를 확인하세요");
    const check=()=>{
      if(automatic && (trial || !autoAllowed(ticket)))throw Error("암호 자동 입력 보류 · 선택한 HTTP 또는 HTTPS 방식과 접수 창 주소를 확인하세요. 접수 요청 전입니다.");
      if(!Number.isFinite(ticket.until)||ticket.until<Date.now()||ticket.until>Date.now()+181000) throw Error("접수 준비 시간 만료");
      const doc=JSON.parse(readPopup());
      const optionalIssue=doc.kind==="완료보고" && doc.issue==="품의금액(천원) 확인" &&
        !doc.approval && !!ticket.originalDate && doc.original_date===ticket.originalDate;
      const confirmed=ticket.confirmedExecution;
      const money=value=>slim(value).replace(/,/g,"").replace(/(\.\d*?)0+$/,"$1").replace(/\.$/,"");
      const confirmedTotal=doc.kind==="완료보고" && confirmed && doc.header_total &&
        money(doc.header_total)===money(confirmed.total) && money(confirmed.total)===money(ticket.amount) &&
        (!confirmed.approval || !doc.approval || money(doc.approval)===money(confirmed.approval)) &&
        (!confirmed.originalDate || !doc.original_date || doc.original_date===confirmed.originalDate);
      const confirmedMissing=confirmedTotal && doc.issue==="집행금액(천원) 확인" && !doc.executed;
      const amountMatches=doc.kind==="원안품의"
        ? !!doc.header_total && money(doc.header_total)===money(ticket.amount)
        : confirmedMissing || doc.executed===ticket.amount ||
          (confirmedTotal && !!doc.executed && money(doc.executed)===money(ticket.amount));
      if(!doc.docid||doc.docid!==ticket.id||doc.title!==ticket.title||doc.code!==ticket.code||
        doc.stamp!==ticket.stamp||doc.kind!==ticket.kind||!["원안품의","완료보고"].includes(doc.kind)||
        doc.account!==ticket.account||(confirmed&&!confirmedTotal)||(doc.issue&&!optionalIssue&&!confirmedMissing)||!amountMatches)
        throw Error("저장한 문서의 ID·제목·코드·결재·금액과 일치하지 않습니다");
      const candidates=actionButtons(document,"접수");
      if(actionButtons(document,"결재올림").length)throw Error("이미 결재올림 단계입니다. 접수를 반복하지 마세요");
      if(!candidates.length)throw Error("상세 연결 성공 · 접수 버튼을 찾지 못했습니다");
      if(candidates.length!==1)throw Error("개별 접수 버튼이 여러 개입니다");
      return candidates[0];
    };
    let started=false;
    try{
      const button=check();
      if(!trial && (typeof flowVersion==="undefined" || !["R3","R4","R5"].includes(flowVersion)))return stop("시작하기에서 개별 접수 R5 흐름을 다시 복사하세요");
      const root=document.documentElement;
      const attr="data-pad-invest-stage";
      const session=ticket.id+"@"+ticket.until+"|";
      if(document.getElementById("pad-invest-verify")) return stop("기존 확인 창을 닫고 다시 시도하세요");
      if(document.documentElement.hasAttribute("data-pad-invest-submitted"))return stop("이미 접수를 요청한 문서입니다");
      function sendReceipt(beforeClick=()=>{}){
        window.sessionStorage.setItem(approvalStageKey,session+"line");
        root.setAttribute("data-pad-invest-submitted","1");
        root.setAttribute(attr,session+"line");
        beforeClick();
        button.click();
      }
      if(unattended){
        started=true;
        sendReceipt();
        return "LIVE";
      }
      const box=document.createElement("dialog");
      box.id="pad-invest-verify";
      box.style.cssText="max-width:510px;border:1px solid #9cbbd3;padding:24px;border-radius:12px;font:15px/1.65 Malgun Gothic,sans-serif;color:#142f4a;background:white;";
      function node(tag,str){
        const e=document.createElement(tag);e.textContent=str;box.appendChild(e);return e;
      }
      node("h3",trial?"모의 접수 검증 완료":"개별 접수 확인");
      node("p",ticket.title);
      node("p",ticket.code+"   ·   "+ticket.year+"년 "+ticket.sheet+" "+ticket.row+"행   ·   "+ticket.date+" 승인");
      node("p",ticket.amount+" 천원   ·   문서 ID "+ticket.id);
      if(trial){
        node("p","사본과 문서 정보가 일치하고 개별 접수 버튼이 확인됐습니다. 실제 접수 요청은 보내지 않았습니다.");
        const scheme=receiptScheme();
        node("p",scheme?"상세 창 "+scheme.toUpperCase()+" · 실제 접수 준비에서 ‘"+(scheme==="http"?"사내 HTTP":"HTTPS")+" 자동 입력’ 선택 가능 · 암호 입력 미시험":"상세 창 주소 또는 보안 상태 확인 필요");
        const close=node("button","닫기");
        close.type="button";
        close.style.cssText="padding:8px 20px;background:#106151;color:white;border:0;border-radius:5px;cursor:pointer";
        close.addEventListener("click",()=>box.close());
        box.addEventListener("close",()=>box.remove());
        document.body.appendChild(box);box.showModal();close.focus();
        setTimeout(()=>{if(box.open)box.close()},Math.max(ticket.until-Date.now(),1));
        return "REVIEW";
      }
      if(automatic&&receiptScheme()==="http")node("p","사내 HTTP 자동 입력 · __PORTAL_HOST__ · HTTP 전송 구간은 암호화되지 않습니다.");
      node("p","이 한 건을 실제 접수하고 결재선 한 명을 확인한 뒤 결재올림을 진행합니다. "+(automatic?"등록된 암호를 한 번 자동 입력하고 확인합니다. 암호 창을 앞에 두고 직접 입력하지 마세요.":"암호는 그룹웨어에 직접 입력하세요.")+" 빈 결재의견과 완료 알림은 자동 확인합니다.");
      root.setAttribute(attr,session+"review");
      const no=node("button","취소"), yes=node("button","접수 및 결재 진행");
      for(const e of [no,yes]){e.type="button";e.style.cssText="padding:9px 17px;margin-right:10px;cursor:pointer;border:0;border-radius:5px"}
      yes.style.background="#045d53";yes.style.color="white";
      no.addEventListener("click",()=>box.close());
      box.addEventListener("close",()=>{
        if(root.getAttribute(attr)===session+"review")root.setAttribute(attr,session+"cancel");
        box.remove();
      });
      yes.addEventListener("click",evt=>{
        if(!evt.isTrusted || yes.disabled) return;
        yes.disabled=true;
        try{
          if(root.getAttribute(attr)!==session+"review"||check()!==button||!button.isConnected||document.documentElement.hasAttribute("data-pad-invest-submitted")) throw Error("문서 상태가 변경되었습니다");
          sendReceipt(()=>box.close());
        }catch(e){node("p","접수 상태 확인 필요 · "+e.message)}
      });
      document.body.appendChild(box);box.showModal();no.focus();
      setTimeout(()=>{if(box.open)box.close()},Math.max(ticket.until-Date.now(),1));
      return "LIVE";
    }catch(e){
      return unattended&&!started ? "HOLD|"+e.message : stop(e.message);
    }
  }
  if(mode==="receipt") return receive();
