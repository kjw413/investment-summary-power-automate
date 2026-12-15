  // 승인은 사용자의 실제 진행 클릭에 연결된 원문과 그 원문이 연 자식 창에서만 진행한다.
  try{
    const input=JSON.parse(new TextDecoder().decode(Uint8Array.from(atob(permit.trim()),x=>x.charCodeAt(0))));
    const resume=input.mode==="resume";
    if(!["live","resume"].includes(input.mode)||!input.document)return stop("실제 접수 준비 없음");
    if(phase==="resume-verify"&&!resume)return stop("결재정보부터 준비한 문서가 필요합니다");
    const t=input.document;
    if(t.autoKey!==undefined&&!autoAllowed(t))return stop("암호 자동 입력 보류 · 선택한 연결 방식과 주소 확인 필요");
    if(!Number.isFinite(t.until)||Date.now()>t.until+240000 || t.until>Date.now()+181000)return stop("진행 시간 만료");
    const child=phase==="line"||phase==="opinion";
    if(phase==="line" && (!/^\/myoffice\/ezapproval\/ezline\/ezapprovalinfo\.aspx$/i.test(location.pathname) ||
      new URLSearchParams(location.search).get("Gubun")!=="4"))return stop("결재정보 창 주소 확인 필요");
    if(phase==="opinion"&&!/^\/myoffice\/ezapproval\/ezSetAprOpinion_Cross\.aspx$/i.test(location.pathname))return stop("결재의견 입력 창 확인 필요");
    const parent=child?window.opener?.top:window;
    if(!parent||parent.closed||parent.location.origin!==location.origin||!isApprovalDocument(parent.location.pathname))return stop("원문과 연결되지 않은 창");
    if(resume&&!receivedDetail.test(parent.location.pathname))return stop("이미 접수된 원문 창 확인 필요");
    const ids=[...new URLSearchParams(parent.location.search)].filter(([k])=>k.toLowerCase()==="docid");
    if(ids.length!==1||ids[0][1]!==t.id)return stop("원문 문서 ID 불일치");
    const source=parent.document, root=source.documentElement;
    // 접수 후 같은 원문 창이 새 주소로 로드되면 이전 DOM은 사라진다.
    const key=t.id+"@"+t.until+"|";
    const current=()=>parent.sessionStorage.getItem(approvalStageKey);
    const has=stage=>current()===key+stage;
    const set=stage=>parent.sessionStorage.setItem(approvalStageKey,key+stage);
    if(phase==="resume-verify"){
      if(Date.now()>t.until)return stop("결재 재개 준비 시간이 만료됐습니다");
      if(document.readyState!=="complete")return "WAIT";
      if(t.resumeAt!=="password"&&t.resumeAt!=="opinion"&&(actionButtons(document,"접수").length||actionButtons(document,"결재올림").length!==1))return stop("현재 원문에서 결재올림 버튼을 확인하세요");
      const grid=frames(document).flatMap(d=>rows(d).map(cells));
      const values=label=>grid.flatMap(row=>row.slice(0,-1).flatMap((c,i)=>slim(text(c))===label?[text(row[i+1])]:[]));
      if(!values("투자코드").includes(t.code)||!values("제목").some(v=>kind(v)===t.kind))return stop("저장 기록과 원문의 투자코드 또는 구분이 다릅니다");
      if(current()?.startsWith(key))return stop("같은 결재 재개 요청이 이미 실행됐습니다");
      if(t.resumeAt==="password"){
        if((current()||"").startsWith(t.id+"@")&&current().endsWith("|password-confirmed"))return stop("이 원문에서 암호 확인이 이미 시작됐습니다");
        if(t.autoKey===undefined)return stop("암호 자동 입력 방식을 선택한 뒤 이 단계를 준비하세요");
        const target=passwordTarget();
        if(target.wait)return stop("이미 열려 있는 암호 입력 창이 필요합니다");
        if(target.error)return stop(target.error);
        if(target.field.value.length)return stop("암호 칸에 이미 입력된 값이 있습니다");
        set("opinion");
        return "PASSWORD";
      }
      const previous=(current()||"").match(/^([^@]+)@\d+\|(opinion|password-confirmed|done|finished)$/);
      if(t.resumeAt==="opinion"){
        if(previous?.[1]!==t.id||!["opinion","password-confirmed"].includes(previous[2]))return stop("이 원문 창의 결재의견 대기 기록을 확인할 수 없습니다");
        if(frames(document).some(d=>[...d.querySelectorAll('input[type="password"]')].some(visible)))return stop("암호 확인을 먼저 완료하세요");
        set("opinion");
        return "OPINION";
      }
      if(previous?.[1]===t.id)return stop("이 원문에서 결재올림이 이미 시작됐습니다");
      set("line");
      return "OK";
    }
    if(phase==="accepted"){
      if(has("line"))return "OK";
      if(root.getAttribute("data-pad-invest-stage")===key+"cancel")return "CANCEL";
      if(root.getAttribute("data-pad-invest-stage")===key+"review")return "WAIT";
      return stop("접수 확인 상태가 변경되었습니다");
    }
    if(!current()?.startsWith(key))return stop("이 원문 창에서 시작한 접수 진행 기록 없음");
    const click=(from,to,b)=>{
      if(!has(from)||!b?.isConnected||!visible(b)||b.disabled)return stop("창 상태 변경 · 자동 클릭 중단");
      set(to);
      b.click();
      return "OK";
    };
    const allCells=d=>rows(d).flatMap(cells);
    function approvalFooter(doc, scope=null){
      const ok=actionButtons(doc,"확인").filter(b=>!scope||b.ownerDocument===scope);
      const cancel=actionButtons(doc,"취소").filter(b=>!scope||b.ownerDocument===scope);
      if(ok.length===1&&cancel.length===1&&ok[0]!==cancel[0])return {button:ok[0]};

      // 이 결재정보 창은 버튼 대신 링크, 이미지 또는 클릭 가능한 표 셀을 쓰기도 한다.
      // 보이는 확인·취소가 하단 같은 줄에 있고 한 쌍으로만 대조될 때 선택한다.
      const control='button,input[type="button"],input[type="submit"],input[type="image"],a[href],[role="button"],[onclick]';
      const selector=control+",img,td,span,div,[title],[aria-label]";
      const candidates={"확인":new Set(),"취소":new Set()};
      for(const d of frames(scope||doc)){
        const view=d.defaultView,height=view.innerHeight||d.documentElement.clientHeight;
        if(!height)continue;
        for(const el of d.querySelectorAll(selector)){
          if(!visible(el) || el.closest('[hidden],[aria-hidden="true"],[aria-disabled="true"],[inert]'))continue;
          const caption=slim((el.tagName==="INPUT"&&el.type!=="image" ? el.value : text(el)) ||
            el.getAttribute("aria-label") || el.alt || el.title);
          if(caption!=="확인"&&caption!=="취소")continue;
          let b=el.closest(control);
          if(!b && (/^(TD|SPAN|DIV|IMG)$/.test(el.tagName) && view.getComputedStyle(el).cursor==="pointer"))b=el;
          if(!b||b.disabled||!b.isConnected||!visible(b))continue;
          const own=slim(b.tagName==="INPUT"&&b.type!=="image"?b.value:text(b));
          if(own&&own!==caption)continue;
          const r=b.getBoundingClientRect();
          if(r.width<18||r.width>200||r.height<10||r.height>64||r.top<height*0.65||r.bottom>height+2)continue;
          candidates[caption].add(b);
        }
      }
      const innermost=items=>[...items].filter(b=>![...items].some(other=>other!==b&&b.contains(other)));
      const yes=innermost(candidates["확인"]),no=innermost(candidates["취소"]),pairs=[];
      for(const b of yes)for(const cancelButton of no){
        if(b===cancelButton||b.ownerDocument!==cancelButton.ownerDocument)continue;
        const a=b.getBoundingClientRect(),c=cancelButton.getBoundingClientRect();
        const gap=c.left-a.right;
        if(gap>=0&&gap<=48&&Math.abs(a.top-c.top)<=6&&Math.abs(a.bottom-c.bottom)<=6)pairs.push(b);
      }
      const detail="확인 "+Math.max(ok.length,yes.length)+" / 취소 "+Math.max(cancel.length,no.length)+" / 하단 짝 "+pairs.length;
      return {button:pairs.length===1?pairs[0]:null,detail};
    }
    if(phase==="line"){
      if(!has("line"))return stop("결재정보 중복 실행 차단");
      if(document.readyState!=="complete")return "WAIT";
      if(!slim(text(document.body)).includes("결재선리스트"))return "WAIT";
      const pending=frames(document).flatMap(d=>rows(d).map(cells)).filter(row=>
        row.length>=6 && row.some(e=>slim(text(e))==="대기") && row.every(plain));
      if(pending.length!==1 || slim(text(pending[0][0]))!=="1")return stop("단일 결재 대기 행을 확인할 수 없습니다");
      const entry=pending[0],person=slim(text(entry[1]));
      if(!person||person.length>30)return stop("결재자 확인 필요");
      const chosen=entry[4].querySelector("select");
      if(slim(text(chosen?chosen.selectedOptions?.[0]:entry[4]))!=="결재")return stop("결재유형 확인 필요");
      // 송신 결재자와 혼동하지 않도록 수신부서 칸 오른쪽의 성명만 대조한다.
      const matches=[];
      for(const d of frames(source)){
        const entries=allCells(d).filter(plain);
        for(const label of entries.filter(e=>slim(text(e))==="수신부서")){
          const a=label.getBoundingClientRect();
          for(const item of entries.filter(e=>slim(text(e))===person)){
            const b=item.getBoundingClientRect();
            if(b.left>=a.right-3 && b.left<a.right+80 && b.top>=a.top-4 && b.bottom<=a.bottom+4)matches.push(item);
          }
        }
      }
      if(matches.length!==1)return stop("수신부서 담당자와 결재선 대조 필요");
      const footer=approvalFooter(document);
      if(!footer.button)return stop("결재정보 하단 버튼 대조 필요 · "+footer.detail);
      window.addEventListener("pagehide",()=>{
        try{if(has("closing"))set("raise")}catch(_){}
      },{once:true});
      try{
        return click("line","closing",footer.button);
      }catch(_){
        if(has("closing"))set("line-click-failed");
        return stop("결재정보 확인 버튼 클릭 실패");
      }
    }
    function passwordTarget(){
      const fields=frames(document).flatMap(d=>[...d.querySelectorAll('input[type="password"]')].filter(visible));
      if(fields.length===0)return {wait:true};
      if(fields.length!==1)return {error:"암호 입력 칸이 여러 개입니다"};
      const field=fields[0],d=field.ownerDocument;
      if(!field.isConnected||field.disabled||field.readOnly||(location.protocol==="https:"&&!d.defaultView.isSecureContext)||
         d.defaultView.location.origin!==location.origin||(field.form&&new URL(field.form.action,d.baseURI).origin!==location.origin)){
        return {error:"암호 입력 칸의 주소 또는 상태를 확인하세요"};
      }
      const confirms=actionButtons(d,"확인"),cancels=actionButtons(d,"취소");
      for(let panel=field.parentElement;panel;panel=panel.parentElement){
        if(d===document&&panel===d.body)break;
        const caption=slim(text(panel));
        if(!/암호를입력(?:해|하여)?주십시오/.test(caption))continue;
        const yes=confirms.filter(b=>b.ownerDocument===d&&panel.contains(b));
        const no=cancels.filter(b=>b.ownerDocument===d&&panel.contains(b));
        if(yes.length!==1||no.length!==1)continue;
        const ok=yes[0];
        if(ok.hasAttribute?.("formaction")&&new URL(ok.formAction,d.baseURI).origin!==location.origin){
          return {error:"암호 확인 버튼의 전송 주소가 바뀌었습니다"};
        }
        return {field,ok};
      }
      return {error:"암호 창의 확인·취소 버튼을 찾지 못했습니다"};
    }
    if(phase==="password-confirm"){
      if(!has("opinion"))return stop("결재올림이 확인되지 않았습니다");
      if(t.autoKey===undefined)return "OK";
      const target=passwordTarget();
      if(target.wait)return "WAIT";
      if(target.error)return stop(target.error);
      const {field,ok}=target;
      const label="Invest-"+t.autoKey;
      if(document.title!==label||field.getAttribute("aria-label")!==label+"-input"||
         ok.getAttribute("aria-label")!==label+"-ok")return stop("자동 입력 대상으로 확인한 암호 창이 바뀌었습니다");
      if(!field.value.length)return "WAIT";
      return click("opinion","password-confirmed",ok);
    }
    if(phase==="password"){
      if(!has("opinion"))return stop("결재올림이 확인되지 않았습니다");
      if(t.autoKey===undefined)return "OK";
      const target=passwordTarget();
      if(target.wait)return "WAIT";
      if(target.error)return stop(target.error);
      const {field,ok}=target;
      const label="Invest-"+t.autoKey;
      if(document.title===label&&field.getAttribute("aria-label")===label+"-input"&&ok.getAttribute("aria-label")===label+"-ok")return "OK";
      if(field.value.length)return stop("암호 칸에 이미 입력된 값이 있습니다");
      if(field.hasAttribute("aria-labelledby")||ok.hasAttribute("aria-labelledby"))return stop("암호 창 입력 요소의 이름을 확인할 수 없습니다");
      const oldTitle=document.title;
      const attrs=[[field,field.getAttribute("aria-label")],[ok,ok.getAttribute("aria-label")]];
      function clean(){
        if(document.title===label)document.title=oldTitle;
        for(const [el,original] of attrs){
          if(original===null)el.removeAttribute("aria-label");
          else el.setAttribute("aria-label",original);
        }
      }
      field.setAttribute("aria-label",label+"-input");
      ok.setAttribute("aria-label",label+"-ok");
      document.title=label;
      // 표식은 PAD의 이 호출이 끝난 뒤에도 유지하고 화면 전환 시 원래 이름으로 돌린다.
      ok.addEventListener("click",clean,{once:true,capture:true});
      window.addEventListener("pagehide",clean,{once:true});
      return "OK";
    }
    if(phase==="raise"){
      if(has("closing"))return "WAIT";
      if(has("line"))return stop("결재정보 확인 버튼을 실행하지 못했습니다");
      if(has("line-click-failed"))return stop("결재정보 확인 버튼 클릭 실패");
      if(!has("raise"))return stop("결재정보 닫힘 미확인");
      if(actionButtons(document,"접수").length)return "WAIT";
      const send=actionButtons(document,"결재올림");
      if(send.length===0)return "WAIT";
      if(send.length!==1)return stop("결재올림 버튼 중복");
      if(t.autoKey&&frames(document).some(d=>[...d.querySelectorAll('input[type="password"]')].some(visible)))return stop("기존 암호 창 확인 필요");
      return click("raise","opinion",send[0]);
    }
    if(phase==="opinion"){
      const expected=t.autoKey===undefined?"opinion":"password-confirmed";
      if(!has(expected))return stop("결재의견 중복 실행 차단");
      if(document.readyState!=="complete")return "WAIT";
      const scopes=frames(document);
      if(!scopes.some(d=>slim(text(d.body)).includes("결재의견")))return "WAIT";
      const notes=scopes.flatMap(d=>[...d.querySelectorAll("textarea")].filter(visible));
      if(notes.length!==1 || notes[0].disabled || notes[0].readOnly || notes[0].value!=="")return stop("빈 결재의견 창이 아닙니다. 직접 확인하세요");
      const footer=approvalFooter(document,notes[0].ownerDocument);
      if(!footer.button)return stop("결재의견 하단 확인 버튼 대조 필요 · "+footer.detail);
      return click(expected,"done",footer.button);
    }
    if(phase==="done"){
      if(!has("done"))return stop("결재완료 확인 단계가 아닙니다");
      const ok=actionButtons(document,"확인").filter(b=>{
        for(let e=b.parentElement;e && e!==b.ownerDocument.body;e=e.parentElement){
          if(/^수신문서를결재완료하였습니다[.!。]?확인$/.test(slim(text(e))))return true;
        }
        return false;
      });
      if(!ok.length)return "WAIT";
      if(ok.length!==1)return stop("결재완료 알림 중복");
      return click("done","finished",ok[0]);
    }
    return stop("지원하지 않는 진행 단계");
  }catch(_){return stop("연결된 원문과 결재 화면을 확인하지 못했습니다")}
