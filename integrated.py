"""통합 Main 한 번과 검토 창 한 개를 연결한다. 결재암호는 이 경로로 전달하지 않는다."""
from contextlib import contextmanager
from collections import Counter
import base64
import json
import os
import secrets
import time
from pathlib import Path

from ledger import ROOT, read_exchange


def read(path):
    try:
        return path.read_text(encoding="utf-8-sig").strip()
    except (OSError, UnicodeError):
        return ""


def publish(path, value):
    # PAD에서 읽는 중에는 Windows가 잠깐 파일 교체를 막을 수 있다.
    temp = path.with_name(path.name + "." + secrets.token_hex(6) + ".tmp")
    try:
        temp.write_text(value, encoding="utf-8")
        for attempt in range(10):
            try:
                os.replace(temp, path)
                return
            except PermissionError:
                if attempt == 9:
                    raise
                time.sleep(.05)
    finally:
        temp.unlink(missing_ok=True)


def age(path):
    try:
        return time.time() - path.stat().st_mtime
    except OSError:
        return float("inf")


def previous_receipts(folder, documents):
    """다른 실행에서 같은 문서 ID에 남긴 PAD 응답을 읽는다."""
    finished = set()
    uncertain = set()
    if not documents:
        return finished, uncertain
    for marker in folder.parent.glob("run_*/document_*.txt"):
        if marker.parent == folder:
            continue
        index = marker.stem.removeprefix("document_")
        if not index.isascii() or not index.isdecimal():
            continue
        docid = read(marker)
        if docid not in documents:
            continue
        result = read(marker.with_name(f"result_{index}.txt"))
        if result == "FINISHED":
            finished.add(docid)
        elif result == "ERROR" or (result not in ("HOLD","RETRY","CANCEL","REVIEW") and
                read(marker.with_name(f"request_{index}.txt")) in ("AUTO","RECEIVE","RESUME","STOP")):
            uncertain.add(docid)
    return finished, uncertain - finished


class Session:
    def __init__(self, folder):
        self.folder = Path(folder)
        self.index = 1
        self.pending = None
        self.finished = set()
        self.uncertain = set()
        self.reviewed = set()
        self.previously_finished = set()
        self.previously_uncertain = set()
        self.documents = None
        self.inbox = {}
        self.reused = set()
        self.opened = 0
        self.reused_count = 0
        self.closed = False
        publish(self.request, "WAIT")

    @property
    def request(self):
        return self.folder / f"request_{self.index}.txt"

    @property
    def ticket(self):
        return self.folder / f"ticket_{self.index}.txt"

    @property
    def ended(self):
        return self.closed or self.index > 500 or read(self.folder / "end.txt") == "END"

    @property
    def supports_auto(self):
        return read(self.folder / "capability.txt") in ("AUTO_2", "AUTO_3")

    @property
    def optimized(self):
        return read(self.folder / "capability.txt") == "AUTO_3"

    def start_collection(self, automatic):
        if not self.optimized or self.ended or self.documents is not None:
            raise ValueError("수신함 수집을 시작할 수 없습니다. 통합 Main을 확인하세요.")
        publish(self.folder / "start.txt", "AUTO" if automatic else "REVIEW")

    def collect(self, scan_index=None):
        self.documents = None
        if scan_index is None:
            if read(self.folder / "collected.txt") != "READY":
                raise ValueError("수집이 끝나지 않았습니다.")
            self.inbox = {}
            self.opened = 0
            self.reused_count = 0
            batch = self.folder / "batch.jsonl"
        else:
            batch = self.folder / f"batch_{scan_index}.jsonl"
        try:
            docs = read_exchange(batch,previous=self.inbox if scan_index is not None else None)
        except (ValueError, OSError) as exc:
            if batch.is_file() and batch.stat().st_size <= 8*1024*1024:
                for line in read(batch).splitlines():
                    if line.startswith("STOP|"):
                        raise ValueError("수집 중단 · " + line[5:205]) from exc
            raise ValueError("수집 자료를 확인할 수 없습니다. " + str(exc)) from exc
        self.reused = {d.docid for d in docs if self.inbox.get(d.docid) is d}
        self.reused_count += len(self.reused)
        self.inbox = {d.docid:d for d in docs if d.docid}
        self.opened += len(self.inbox) - len(self.reused)
        self.documents = {d.docid for d in docs if d.docid and not d.partial()}
        finished, uncertain = previous_receipts(self.folder, self.documents - self.reused)
        self.previously_finished = (self.previously_finished & self.reused) | finished
        self.previously_uncertain = (self.previously_uncertain & self.reused) | uncertain
        return docs

    def ready(self):
        if self.ended or self.pending:
            return False
        waiting = self.folder / "waiting.txt"
        # PAD가 파일을 덮어쓰는 순간에는 내용이 비어 있을 수 있다.
        for _ in range(3):
            if read(waiting) == str(self.index) and age(waiting) <= 15:
                return True
            time.sleep(.04)
        return False

    def check(self, docid, resume, trial):
        if self.pending:
            raise ValueError("이전 문서의 결과를 기다리고 있습니다.")
        if self.documents is None or self.ended:
            raise ValueError("통합 연결이 종료됐습니다. 그룹웨어 처리 상태를 확인하세요.")
        if docid in self.finished or docid in self.previously_finished or (not resume and docid in self.uncertain):
            raise ValueError("이미 처리했거나 접수 여부를 확인해야 하는 문서입니다.")
        if (resume and trial) or (not resume and docid not in self.documents):
            raise ValueError("이번 실행에서 수집한 대상 문서가 아닙니다.")
        if (not self.ready() or read(self.request) != "WAIT"
                or (self.folder / f"result_{self.index}.txt").exists()):
            raise ValueError("통합 Main의 대기 신호가 없습니다. PAD의 실행 상태를 확인하세요.")

    def rescan(self):
        if not self.supports_auto or not self.ready() or read(self.request) != "WAIT":
            raise ValueError("수신문서함 다시 읽기 요청을 보낼 수 없습니다.")
        if self.optimized:
            # 같은 실행에서만 사용한다. 목록에서 구별할 수 없는 행은 원문을 확인한다.
            counts = Counter(d.inbox_key for d in self.inbox.values())
            known = {d.inbox_key:d.docid for d in self.inbox.values()
                     if d.inbox_key and counts[d.inbox_key] == 1 and d.docid.isascii() and d.docid.isdecimal()
                     and d.docid not in self.finished}
            content = json.dumps(known, separators=(",",":")).encode("ascii")
            publish(self.folder / "known.txt",base64.b64encode(content).decode("ascii"))
        publish(self.folder / f"request_{self.index+1}.txt", "WAIT")
        publish(self.request, "SCAN")
        self.pending = ("", False, False)

    def send(self, docid, resume, trial, prepare, *, automatic_receipt=False):
        # 검증과 자동 입력 준비가 끝난 뒤에만 명령을 공개한다.
        if automatic_receipt and (not self.supports_auto or trial or resume):
            raise ValueError("자동 접수에는 최신 통합 Main과 업무 대장 반영이 필요합니다.")
        self.check(docid, resume, trial)
        next_request = self.folder / f"request_{self.index+1}.txt"
        publish(next_request, "WAIT")
        try:
            worker = prepare(self.ticket)
            self.check(docid, resume, trial)
            if not self.ticket.is_file() or self.ticket.stat().st_size < 16:
                raise ValueError("문서 준비 정보를 생성하지 못했습니다.")
            command = "AUTO" if automatic_receipt else "RESUME" if resume else "RECEIVE"
            if not trial:
                publish(self.folder / f"document_{self.index}.txt", docid)
            publish(self.request, command)
        except Exception:
            import approval_file
            approval_file.stop()
            self.retire()
            raise
        self.pending = (docid, resume, trial)
        return worker

    def retire(self):
        if self.ticket.exists():
            try:
                publish(self.ticket, "USED")
            except OSError:
                pass  # 사용한 순번은 다시 열지 않으며 준비 정보는 자체 만료된다.

    def poll(self):
        if not self.pending:
            return None
        result = read(self.folder / f"result_{self.index}.txt")
        if not result and not self.ended:
            return None
        docid, resume, trial = self.pending
        if not docid:
            self.index += 1
            self.pending = None
            return "", "SCANNED" if result == "SCANNED" else "ERROR"
        allowed = ({"REVIEW","RETRY"} if trial else {"FINISHED"} if resume
                   else {"FINISHED","RETRY","CANCEL","HOLD"})
        if result not in allowed:
            result = "ERROR"
        if result == "FINISHED":
            self.finished.add(docid)
            self.uncertain.discard(docid)
            self.previously_uncertain.discard(docid)
        elif result == "REVIEW":
            self.reviewed.add(docid)
        elif result == "ERROR" and not trial:
            self.uncertain.add(docid)
        self.retire()
        self.index += 1
        self.pending = None
        return docid, result

    def close(self):
        if self.closed:
            return
        self.closed = True
        try:
            if self.documents is None and self.optimized:
                publish(self.folder / "start.txt","STOP")
            if self.pending:
                self.retire()
                publish(self.folder / f"request_{self.index+1}.txt", "STOP")
            publish(self.request, "STOP")
        except OSError:
            pass


def saved_inbox(book, docs):
    """검토 도중 종료한 경우에도 같은 수신 문서와 실제 백업이 모두 있어야 한다."""
    from dataclasses import replace
    from ledger import digest
    from receipt import resume_rows
    audit, rows = resume_rows(book.path, book.sha)
    if not audit:
        return None
    data = json.loads(audit.read_text(encoding="utf8"))
    name = data.get("백업")
    if not name or Path(name).name != name:
        return None
    backup = book.path.parent/"투자품의_백업"/name
    if not backup.is_file() or digest(backup.read_bytes()) != data.get("원본해시"):
        return None
    candidates = []
    for doc in docs:
        if doc.partial() or doc.manual or not doc.captured:
            continue
        match = [r for r in rows if r["ID"] == doc.docid]
        if len(match) != 1:
            continue
        row = match[0]
        if row["코드"] != doc.code or row["구분"] != doc.kind:
            continue
        current = book.plan(doc)
        if current.status != "동일" or current.row != row["행"]:
            current = book.plan(replace(doc, row=row["행"]))
        if current.status != "동일" or current.sheet != row["시트"] or current.row != row["행"]:
            continue
        # 원래 기록한 셀만 복원한다. 저장 계획 목록에는 넣지 않는다.
        candidates.append(replace(current, status="기록 예정", changes=row["셀"], note="저장 이력 확인"))
    return (book.path,audit,candidates,False) if candidates else None

@contextmanager
def connect(root=ROOT, *, choose_start=None):
    """PID 응답은 새 폴더를 가리킨다. PID가 재사용돼도 이전 요청은 재사용하지 않는다."""
    import msvcrt
    boot = root / f"통합연결_{os.getpid()}.txt"
    limit = time.monotonic() + 25
    while read(boot) != "CONNECT":
        if time.monotonic() > limit:
            yield None
            return
        time.sleep(.15)
    parent = root / "통합실행"
    parent.mkdir(exist_ok=True)
    with (parent / "active.lock").open("a+b") as lock:
        lock.seek(0)
        try:
            msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
        except OSError:
            publish(boot, "BUSY")
            yield None
            return
        folder = parent / ("run_" + secrets.token_hex(12))
        folder.mkdir()
        session = Session(folder)
        try:
            publish(folder / "start.txt","WAIT")
            publish(folder / "known.txt","e30=")
            publish(boot, folder.name)
            batch = folder / "batch.jsonl"
            start = time.monotonic()
            chosen = False
            while read(folder / "collected.txt") != "READY":
                if not chosen and session.optimized:
                    automatic = choose_start(session) if choose_start else False
                    if automatic is None:
                        yield None
                        return
                    session.start_collection(automatic)
                    chosen = True
                    start = time.monotonic()
                if session.ended:
                    raise ValueError("수신문서 수집 전에 통합 Main이 종료됐습니다.")
                if read(boot) == "CONNECT":
                    publish(boot, folder.name)
                if (not batch.exists() and time.monotonic() - start > 60) or (
                        batch.exists() and age(batch) > 240):
                    raise ValueError("PAD 수집 응답이 끊겼습니다. 통합 Main의 실행 상태를 확인하세요.")
                time.sleep(.4)
            docs = session.collect()
            yield session, docs
        finally:
            session.close()
            try:
                boot.unlink(missing_ok=True)
            except OSError:
                pass
