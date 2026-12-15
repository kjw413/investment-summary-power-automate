"""선택한 대장에 반영한 수신문서를 차례대로 접수한다."""
import json
from datetime import datetime
from pathlib import Path
import re
import time

import approval_file
from integrated import age, publish, read, saved_inbox
from ledger import DONE, ORIG, Ledger, ROOT, digest, investment_year
from receipt import arm

SETTINGS = ROOT / "자동처리설정.json"


def read_settings():
    try:
        data = json.loads(SETTINGS.read_text(encoding="utf-8"))
        path = data["대장"]
        if isinstance(path, dict):
            # 이전 설정에 등록한 대장이 하나면 선택을 이어 쓴다.
            paths = {p for p in path.values() if isinstance(p, str) and p}
            path = paths.pop() if len(paths) == 1 else ""
        return path if isinstance(path, str) else "", data["암호입력"]
    except (OSError, KeyError, ValueError, TypeError):
        return "", "http"


def workbook_path(filename):
    if not filename:
        raise ValueError("업무용 엑셀 대장 한 개를 선택하세요.")
    path = Path(filename)
    if (not path.is_file() or path.suffix.lower() != ".xlsx" or "ai업로드용" in path.name.lower()
            or path.name.startswith("~$")):
        raise ValueError("선택한 업무용 엑셀 대장 파일을 확인하세요.")
    return path.resolve(strict=True)


def save_settings(filename, scheme):
    if scheme not in ("http", "https"):
        raise ValueError("결재 화면의 연결 방식을 선택하세요.")
    path = workbook_path(filename)
    if read_settings() != (str(path),scheme):
        publish(SETTINGS,json.dumps({"대장":str(path),"암호입력":scheme},ensure_ascii=False,indent=2))
    return path


def check_workbook(filename, scheme):
    path = workbook_path(filename)
    if path.with_name("~$"+path.name).exists():
        raise ValueError("선택한 업무 대장을 Excel에서 닫은 뒤 시작하세요.")
    if scheme not in ("http", "https") or not approval_file.registered():
        raise ValueError("결재암호등록.pyw에서 결재암호를 등록하고 연결 방식을 선택하세요.")
    return path


class AutomaticRun:
    def __init__(self, session, docs, workbook, scheme, *, book=None):
        if not session.supports_auto:
            raise ValueError("시작하기에서 통합 흐름을 다시 복사한 뒤 실행하세요.")
        self.session = session
        self.workbook = check_workbook(workbook,scheme)
        self.book = book if book and book.path == self.workbook and not book.require_matching_year else None
        self.scheme = scheme
        self.started_at = datetime.now().astimezone()
        self.docs = docs
        self.partial_count = sum(d.partial() for d in docs)
        self.held = {}
        self.skipped = {}
        self.already_completed = {}
        self.reused_windows = 0
        self.excluded = session.documents - {d.docid for d in docs}
        self.excluded.update(d.captured["docid"] for d in docs if d.captured and d.captured["docid"] != d.docid)
        self.handled = {}
        self.completed = []
        self.active = None
        self.steps = self.saved_documents(docs)
        self.scan_needed = False
        self.message = "선택한 대장에서 투자코드를 확인하고 있습니다."
        self.stop_requested = False
        self.done = False
        self.failed = False
        self.last_activity = time.monotonic()

    def hold(self, doc, reason):
        self.held[doc.docid] = self.document_note(doc, reason)

    @staticmethod
    def document_note(doc, reason):
        return {"문서 ID": doc.docid, "연도": investment_year(doc.code),
                "투자코드": doc.code, "제목": doc.title, "사유": reason}

    def saved_documents(self, docs):
        candidates = []
        path = self.workbook
        for doc in docs:
            if doc.partial() or doc.docid in self.session.finished or doc.docid in self.excluded:
                continue
            if doc.docid in self.handled:
                if self.handled[doc.docid]!=doc.captured:
                    self.skipped.pop(doc.docid,None)
                    self.hold(doc,"수집 후 원문이 변경되었습니다. 문서 내용을 확인하세요.")
                continue
            self.handled[doc.docid]=doc.captured
            if doc.docid in self.session.previously_finished:
                self.already_completed[doc.docid] = self.document_note(doc, "이전 실행에서 결재완료")
            elif doc.docid in self.session.previously_uncertain:
                self.hold(doc,"이전 실행에서 접수 결과 미확인 · 원문 상태를 확인한 뒤 개별 접수 또는 결재 이어가기를 사용하세요.")
            elif doc.docid in self.session.uncertain:
                self.hold(doc,"이미 접수를 시도했습니다. 그룹웨어 상태를 확인하세요.")
            elif (not re.fullmatch(r"[0-9]{1,40}",doc.docid) or not doc.captured
                  or doc.captured["docid"] != doc.docid or doc.docid not in self.session.documents):
                self.hold(doc,"수신문서의 ID와 수집 자료를 확인하세요.")
            else:
                candidates.append(doc)
        if not candidates:
            return
        try:
            if self.book is None or digest(path.read_bytes()) != self.book.sha:
                self.book = Ledger(path, require_matching_year=False)
            book = self.book
            found = []
            original_codes = {item.code.upper() for item in candidates if item.kind==ORIG}
            for doc in candidates:
                code = doc.code.upper()
                sheet = book.routes.get(code[1:2])
                year = investment_year(code)
                has_range = any(first[:2]==code[:2] and first<=code<=last for _,first,last in book.code_ranges)
                can_add = doc.kind==ORIG and has_range and (not book.year or year==book.year)
                pending_original = doc.kind==DONE and has_range and code in original_codes
                if (year and sheet and sheet not in book.invalid
                        and (sheet, code) not in book.entries and not can_add and not pending_original):
                    self.held.pop(doc.docid, None)
                    self.skipped[doc.docid] = self.document_note(doc, "선택 대장에 코드 없음")
                else:
                    self.skipped.pop(doc.docid, None)
                    found.append(doc)
            candidates = found
            existing = saved_inbox(book, candidates) if candidates else None
            if existing:
                _, audit, saved, _ = existing
                for plan in sorted(saved, key=lambda p: p.doc.kind == DONE):
                    yield path, audit, plan
                recovered = {plan.doc.docid for plan in saved}
                candidates = [doc for doc in candidates if doc.docid not in recovered]
            if not candidates:
                return
            plans = book.preview(candidates)
            for plan in plans:
                if not plan.ready:
                    self.hold(plan.doc, plan.note or plan.status)
            ready = [plan for plan in plans if plan.ready]
            if not ready:
                return
            result, audit, _ = book.save(plans, replace=True)
            self.book = None
        except Exception as exc:
            for doc in candidates:
                self.hold(doc, f"선택 대장 확인 · {exc}")
            return
        for plan in sorted(ready, key=lambda p: p.doc.kind == DONE):
            yield result, audit, plan

    def finish(self, message, *, failed=False):
        self.done = True
        self.failed = failed
        self.message = message
        try:
            approval_file.stop()
        finally:
            self.session.close()
        # 처리 가능한 다른 문서까지 반영이 끝난 상태일 수 있다. 결과에서 남은 건을 보여 준다.
        for doc in self.docs:
            if (not doc.partial() and doc.docid not in self.session.finished and doc.docid not in self.excluded
                    and doc.docid not in self.held and doc.docid not in self.skipped
                    and doc.docid not in self.already_completed):
                self.hold(doc,"자동 처리 종료 시점에 수신문서함에 남아 있었습니다.")
        report = {"상태":message,"업무 대장":str(self.workbook),
                  "시작":self.started_at.isoformat(timespec="seconds"),
                  "종료":datetime.now().astimezone().isoformat(timespec="seconds"),
                  "결재완료":self.completed,"이전 결재완료":list(self.already_completed.values()),
                  "확인 필요":list(self.held.values()),"대장에 코드 없음":list(self.skipped.values()),
                  "부분완료":self.partial_count,"목록에서 제외":sorted(self.excluded),"원문 창 재사용":self.reused_windows,
                  "상세 수집":self.session.opened,"목록 대조로 재열람 생략":self.session.reused_count}
        publish(self.session.folder / "자동처리결과.json",json.dumps(report,ensure_ascii=False,indent=2))

    def tick(self):
        if self.done:
            return
        s = self.session
        if s.pending:
            index = s.index
            result = s.poll()
            if not result:
                elapsed = time.monotonic() - self.last_activity
                batch = s.folder / f"batch_{index}.jsonl"
                if (self.active and elapsed > 480) or (
                        not self.active and elapsed > 250 and age(batch) > 240):
                    self.finish("PAD 진행 신호가 끊겼습니다. 그룹웨어의 마지막 처리 상태를 확인하세요.",failed=True)
                return
            self.last_activity = time.monotonic()
            _, outcome = result
            if outcome == "SCANNED":
                self.docs = [doc for doc in s.collect(index) if doc.docid not in self.excluded]
                self.partial_count = sum(d.partial() for d in self.docs)
                present = {doc.docid for doc in self.docs}
                self.held = {key:value for key,value in self.held.items() if key in present}
                self.skipped = {key:value for key,value in self.skipped.items() if key in present}
                self.steps = self.saved_documents(self.docs)
                self.message = "새로 도착한 투자품의를 확인하고 있습니다."
            elif self.active is not None:
                path,_,plan = self.active
                self.active = None
                if read(s.folder / f"window_{index}.txt")=="REUSED":
                    self.reused_windows += 1
                approval_file.stop()
                doc = plan.doc
                if outcome == "FINISHED":
                    self.held.pop(doc.docid,None)
                    self.completed.append({"문서 ID":doc.docid,"투자코드":doc.code,"대장":path.name,
                                           "시트":plan.sheet,"행":plan.row})
                    self.scan_needed = True
                    self.message = f"{doc.code} 결재완료 · 다음 문서를 준비하고 있습니다."
                else:
                    reason = read(s.folder / f"reason_{index}.txt").removeprefix("STOP|").removeprefix("HOLD|")
                    self.hold(doc,reason or f"접수 진행 결과 확인 필요 ({outcome})")
                    safe_hold = outcome=="HOLD" or (outcome=="RETRY" and any(
                        k in reason for k in ("해당 제목 없음","준비한 문서가 없습니다","같은 제목이 여러 건")))
                    if not safe_hold:
                        self.finish(f"{doc.code} 진행 보류 · {reason or '열린 원문과 그룹웨어 상태를 확인하세요.'}",failed=True)
                        return
            else:
                self.finish("수신문서함을 다시 읽지 못했습니다.",failed=True)
                return
        if self.stop_requested:
            self.finish("자동 처리를 중지했습니다.")
            return
        if not s.ready():
            if time.monotonic() - self.last_activity > 25:
                self.finish("PAD 대기 신호가 끊겼습니다.",failed=True)
            return

        job = next(self.steps,None)
        if job:
            path,audit,plan = job
            self.message = f"{plan.doc.code} · {plan.sheet} {plan.row}행 반영 확인 · 개별 접수 진행"
            try:
                s.send(plan.doc.docid,False,False,
                       lambda target:arm(path,audit,plan,automatic=True,scheme=self.scheme,
                                         target=target,auto_receive=True),automatic_receipt=True)
            except Exception as exc:
                self.hold(plan.doc,str(exc))
                self.finish(f"{plan.doc.code} 접수 준비 보류 · {exc}",failed=True)
                return
            self.active = job
            self.last_activity = time.monotonic()
        elif self.scan_needed:
            s.rescan()
            self.scan_needed = False
            self.last_activity = time.monotonic()
            self.message = "수신 목록에서 새로 도착한 투자품의를 찾고 있습니다."
        else:
            if self.held or self.skipped or self.already_completed or self.partial_count:
                previous = f" · 이전 결재완료 {len(self.already_completed)}건" if self.already_completed else ""
                self.finish(f"결재완료 {len(self.completed)}건{previous} · 대장에 코드 없음 {len(self.skipped)}건"
                            f" · 확인 필요 {len(self.held)}건 · 부분완료 제외 {self.partial_count}건")
            else:
                self.finish(f"결재완료 {len(self.completed)}건 · 수신문서함에 남은 처리 대상이 없습니다.")
