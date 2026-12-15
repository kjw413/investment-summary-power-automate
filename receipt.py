"""저장 후 문서 하나에만 사용할 수 있는 일시적인 접수 준비 정보."""
import base64, time, json, os, re, tempfile
from pathlib import Path
from ledger import ROOT, digest, DONE, ORIG, SAMPLE, number, short, investment_year
TICKET=ROOT/"접수준비.txt"
RESUME=ROOT/"결재재개준비.txt"

def issue(path,audit,plan,*,trial=False):
    path=Path(path)
    if path.resolve()==SAMPLE.resolve() or "ai업로드용" in path.name.lower():
        raise ValueError("업로드 예제에서는 접수할 수 없습니다.")
    a=json.loads(Path(audit).read_text(encoding="utf-8"))
    if type(trial) is not bool or "백업" not in a or (trial and a["백업"] is not None) or (not trial and not a["백업"]):
        raise ValueError("사본은 모의 접수만, 백업 후 반영한 업무 대장은 실제 접수만 준비할 수 있습니다.")
    if path.name!=a["저장파일"] or digest(path.read_bytes())!=a["결과해시"]:
        raise ValueError("백업과 업무 대장의 저장 결과를 확인하세요. 변경된 대장으로 접수할 수 없습니다.")
    d=plan.doc
    if not plan.ready or d.partial() or d.kind not in (ORIG,DONE) or not d.captured or d.docid!=d.captured.get("docid"):
        raise ValueError("실제 수집하여 저장한 원안 또는 완료보고만 접수할 수 있습니다.")
    rows=[x for x in a["문서"] if x["ID"]==d.docid and x["상태"]=="기록 예정"]
    if len(rows)!=1 or rows[0]["코드"]!=d.code or rows[0]["구분"]!=d.kind or rows[0]["셀"]!={k:str(v) for k,v in plan.changes.items()} or rows[0]["시트"]!=plan.sheet or rows[0]["행"]!=plan.row:
        raise ValueError("저장 이력 불일치")
    source=d.captured
    for key in ("kind","code","account","title"):
        if short(source.get(key))!=short(getattr(d,key)): raise ValueError("수집한 문서와 검토한 내용이 다릅니다. 원문에서 직접 확인하세요.")
    amount="approval" if d.kind==ORIG else "executed"
    if number(source.get(amount))!=number(getattr(d,amount)): raise ValueError("수집한 금액과 불일치")
    from ledger import day,final_day
    approved=final_day(d.stamp,d.draft,d.arrival or d.observed)
    actual=source.get("stamp","").split(" ")[0].replace(".","-").replace("/","-")
    if not actual or day((str(approved.year)+"-" if actual.count("-")==1 else "")+actual)!=approved:
        raise ValueError("승인일이 수집한 원문과 다릅니다.")
    packet={"year":investment_year(d.code),"id":d.docid,"kind":d.kind,"title":d.title,"code":d.code,"stamp":source["stamp"],"date":str(approved),
            "amount":source[amount],"account":d.account,"sheet":plan.sheet,"row":plan.row,"until":int(time.time()*1000)+180000}
    if source.get("execution_source")=="screen":
        from ledger import confirmed_completion
        record=confirmed_completion(d)
        if (not record or d.approval!=source["approval"]
                or d.original_date!=source["original_date"]
                or number(d.header_total)!=number(source["header_total"])):
            raise ValueError("화면 확인 금액과 저장 문서의 대조 정보가 일치하지 않습니다.")
        packet["confirmedExecution"]={"total":source["header_total"],"approval":d.approval,
                                      "originalDate":d.original_date}
    if d.kind==DONE and d.issue=="품의금액(천원) 확인" and not d.approval and d.original_date:
        packet["originalDate"]=d.original_date
    envelope={"mode":"test" if trial else "live","document":packet}
    return base64.b64encode(json.dumps(envelope,ensure_ascii=False).encode("utf8")).decode("ascii")

def arm(path,audit,plan,*,trial=False,automatic=False,scheme="https",target=None,auto_receive=False):
    if trial and automatic:raise ValueError("모의 접수에서는 자동 입력을 사용할 수 없습니다.")
    if auto_receive and (trial or not automatic):
        raise ValueError("자동 접수에는 업무 대장 반영과 등록한 결재암호가 필요합니다.")
    envelope=json.loads(base64.b64decode(issue(path,audit,plan,trial=trial)))
    if auto_receive:
        envelope["document"]["autoReceive"]=True
    return write_ticket(target or TICKET,envelope,automatic,scheme)

def write_ticket(target,envelope,automatic,scheme):
    import approval_file
    if scheme not in ("https","http"):raise ValueError("개별 접수 연결 방식 확인 필요")
    approval_file.stop()
    worker=None
    tmp=None
    try:
        if automatic:
            envelope["document"]["autoScheme"]=scheme
            worker=approval_file.launch(envelope["document"])
        token=base64.b64encode(json.dumps(envelope,ensure_ascii=False).encode("utf8"))
        with tempfile.NamedTemporaryFile(dir=ROOT,delete=False) as f:
            tmp=Path(f.name)
            f.write(token)
        os.replace(tmp,target)
    except Exception:
        approval_file.stop()
        raise
    finally:
        if tmp:tmp.unlink(missing_ok=True)
    return worker

def resume_rows(path,sha):
    path=Path(path)
    if "ai업로드용" in path.name.lower():return None,[]
    for audit in sorted((ROOT/"결과").glob("처리기록_*.json"),reverse=True):
        try:
            data=json.loads(audit.read_text(encoding="utf8"))
            if not isinstance(data,dict) or data.get("저장파일")!=path.name or data.get("결과해시")!=sha or not data.get("백업"):
                continue
            rows=[r for r in data["문서"] if r["상태"]=="기록 예정" and r["구분"] in (ORIG,DONE) and
                  re.fullmatch(r"[0-9]{1,40}",r["ID"]) and investment_year(r["코드"]) and r["셀"]]
            if rows:return audit,rows
        except (OSError,ValueError,KeyError,TypeError):
            continue
    return None,[]

def arm_resume(path,row,*,automatic=False,scheme="https",start_at="line",target=None):
    if start_at not in ("line","password","opinion") or (start_at=="password" and not automatic):
        raise ValueError("암호 창부터 시작하려면 자동 입력 방식을 선택하세요.")
    _,rows=resume_rows(path,digest(Path(path).read_bytes()))
    if rows.count(row)!=1:
        raise ValueError("현재 업무 대장과 문서의 저장 기록이 일치하지 않습니다.")
    packet={"id":row["ID"],"kind":row["구분"],"code":row["코드"],"sheet":row["시트"],"row":row["행"],
            "until":int(time.time()*1000)+180000,"resumeAt":start_at}
    return write_ticket(target or RESUME,{"mode":"resume","document":packet},automatic and start_at!="opinion",scheme)
