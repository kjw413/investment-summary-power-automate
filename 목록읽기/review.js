(async()=>{
  const portal=Number(location.hash.slice(1));
  const state=document.getElementById("state"),hint=document.getElementById("hint"),save=document.getElementById("save");
  const mine=await chrome.tabs.getCurrent();
  function warn(why){
    state.textContent=why;
    hint.textContent="전자결재에서 수신문서 첫 페이지를 선택한 후 확장 아이콘을 누르세요. 별도 ‘접수’ 창은 먼저 닫으세요.";
  }
  if(!Number.isInteger(portal)||portal<1||performance.getEntriesByType("navigation")[0]?.type!=="navigate"){
    warn("수신문서 탭에서 수집을 시작하세요.");return;
  }
  try{
    await navigator.locks.request("inbox-run",{ifAvailable:true},async lock=>{
      if(!lock){warn("다른 수집이 진행 중입니다.");return}
      const original=await chrome.tabs.get(portal);
      if(!original.active||original.windowId!==mine.windowId){warn("선택한 수신문서 탭이 바뀌었습니다.");return}
      history.replaceState(null,"",location.pathname);
      const result=await collectInbox(chrome,portal,readDocument,ms=>new Promise(ok=>setTimeout(ok,ms)),(n,p)=>{
        state.textContent="수집 중 · 문서 "+n+"건 · 부분완료 제외 "+p+"건";
      });
      if(result.error)warn("수집 중단 · "+result.error+" 전체 검증이 끝나지 않아 파일을 만들지 않았습니다.");
      else{
        state.textContent="수집 완료 · 문서 "+result.n+"건 · 부분완료 제외 "+result.partial+"건";
        hint.textContent="검토 파일을 저장한 뒤 실적검토.pyw의 ‘수집 파일 열기’에서 방금 저장한 파일을 선택하세요.";
        save.download="투자품의_수집_"+Date.now()+".jsonl";
        save.href=URL.createObjectURL(new Blob([result.lines],{type:"application/octet-stream"}));
        save.hidden=false;
      }
    });
  }catch{warn("수신문서 탭과 확장 권한을 확인하세요.")}
  await chrome.tabs.update(mine.id,{active:true});
})();
