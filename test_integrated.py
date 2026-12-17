"""통합 연결과 검토 앱의 오프라인 검사. 임시 폴더와 합성 문서만 사용한다."""
import base64
import json
import os
from pathlib import Path
import runpy
import threading
import time
import tkinter as tk
from tkinter import ttk, messagebox
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import approval_file
import ledger
import receipt
from integrated import Session, connect, publish, read, saved_inbox


def batch(docid="000001"):
    obj = dict(docid=docid, title="<원안품의>_설비_시험_사본 검증용 모의 품의", code="AS012",
               kind=ledger.ORIG, stamp="10-30 08:53", draft="2026-10-29", approval="1234.567",
               account="955701", header_total="1234.567", readerVersion=6)
    return "BEGIN\nPARTIAL\nDATE|2026-11-03\n"+json.dumps(obj, ensure_ascii=False)+"\nEND\n"


def prepare(path):
    publish(path, "test-only-nontransferable")


class Protocol(unittest.TestCase):
    def test_original_uses_header_total_only(self):
        path = self.root / "original.jsonl"
        for total in ("2,345.670", ""):
            doc = dict(docid="001", kind=ledger.ORIG, code="AH001", title="<원안품의>_생산_시험설비 부품 교체",
                       header_total=total, approval="23,000", account="524403", stamp="2026-12-16")
            publish(path, "BEGIN\nDATE|2026-12-16\n"+json.dumps(doc)+"\nEND\n")
            item, = ledger.read_exchange(path)
            self.assertEqual(ledger.project_name(item.title), "시험설비 부품 교체")
            self.assertEqual(item.approval, total)
            self.assertEqual(item.captured["approval"], total)
            if total:
                self.assertEqual(item.validate(ledger.ROUTES)[1], ledger.number(total))
            else:
                with self.assertRaisesRegex(ValueError, "상단 총금액"):
                    item.validate(ledger.ROUTES)
        self.assertEqual(ledger.project_name("<원안품의>_설비_예시공장"), "")

    def test_completion_with_legacy_amount_mismatch_requires_recollection(self):
        path = self.root / "completion.jsonl"
        document = dict(docid="002", kind=ledger.DONE, code="AH001", title="<완료보고>_설비_예시공장_부품 교체",
                        header_total="2,345.670", account="524403", stamp="2026-12-17")
        for executed in ("2345.67", "2300"):
            payload = dict(document, executed=executed)
            publish(path, "BEGIN\nDATE|2026-12-17\n"+json.dumps(payload)+"\nEND\n")
            item, = ledger.read_exchange(path)
            if executed == "2345.67":
                self.assertEqual(item.validate(ledger.ROUTES)[1], ledger.number(executed))
            else:
                with self.assertRaisesRegex(ValueError, "원문 재수집"):
                    item.validate(ledger.ROUTES)

    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.s = Session(self.root)
        publish(self.root/"batch.jsonl", batch())
        publish(self.root/"collected.txt", "READY")
        self.docs = self.s.collect()
        self.waiting()

    def waiting(self):
        publish(self.root/"waiting.txt", str(self.s.index))

    def result(self, result):
        publish(self.root/f"result_{self.s.index}.txt", result)
        value = self.s.poll()
        self.waiting()
        return value

    def test_bootstrap_and_single_instance(self):
        boot = self.root/f"통합연결_{os.getpid()}.txt"
        publish(boot, "CONNECT")
        def collector():
            for _ in range(80):
                name = read(boot)
                if name.startswith("run_"):
                    folder = self.root/"통합실행"/name
                    publish(folder/"batch.jsonl", batch())
                    publish(folder/"collected.txt", "READY")
                    return
                time.sleep(.04)
        thread = threading.Thread(target=collector)
        thread.start()
        with connect(self.root) as link:
            session, docs = link
            self.assertTrue(docs[0].partial())
            self.assertEqual(docs[1].docid, "000001")
            self.assertEqual(read(session.request), "WAIT")
            publish(boot, "CONNECT")
            with connect(self.root) as duplicate:
                self.assertIsNone(duplicate)
                self.assertEqual(read(boot), "BUSY")
        thread.join()
        self.assertEqual(read(session.request), "STOP")


    def test_pad_bridge_twelve_documents(self):
        """같은 임시 경로에서 생성된 PAD 작업과 실제 세션 모듈이 직접 신호를 교환한다."""
        import subprocess
        with TemporaryDirectory(prefix="invest-test-") as tmp:
            path = Path(tmp)
            proc = subprocess.Popen(["node",str(ledger.ROOT/"test_integrated_pad.cjs"),
                                    "--bridge",tmp,str(os.getpid())])
            try:
                with connect(path) as link:
                    session, docs = link
                    self.assertEqual(len(docs),12)
                    def send(docid, mode, expected):
                        raw = json.dumps({"id":docid,"mode":mode}).encode()
                        def issue(target):
                            publish(target,base64.b64encode(raw).decode())
                        deadline = time.monotonic()+5
                        while not session.ready():
                            self.assertLess(time.monotonic(),deadline)
                        session.send(docid,mode=="resume",mode=="test",issue)
                        while not (result:=session.poll()):
                            self.assertLess(time.monotonic(),deadline)
                            time.sleep(.015)
                        self.assertEqual(result,(docid,expected))
                    send("1","test","REVIEW")
                    for doc in docs:
                        if doc.docid=="2":
                            send("2","live","ERROR")
                            send("2","resume","FINISHED")
                        else:
                            send(doc.docid,"live","FINISHED")
                    self.assertEqual(len(session.finished),12)
                    self.assertEqual(session.reviewed,{"1"})
                    self.assertEqual(session.index,15)
                self.assertEqual(proc.wait(timeout=5),0)
                self.assertEqual(read(session.folder/"end.txt"),"END")
            finally:
                if proc.poll() is None:
                    proc.terminate()
                    proc.wait(timeout=5)

    @unittest.skipUnless(ledger.SAMPLE.is_file(), "26년 예시 대장 필요")
    def test_automatic_selected_workbook_and_new_mail(self):
        from auto_processing import AutomaticRun
        import subprocess
        with TemporaryDirectory(prefix="invest-test-") as tmp:
            root = Path(tmp)
            # 파일 이름이 가리키는 연도와 대장에 실제로 들어 있는 코드는 다를 수 있다.
            book_path = root/"27년 테스트.xlsx"
            book_path.write_bytes(ledger.SAMPLE.read_bytes())
            previous = ledger.digest(book_path.read_bytes())
            proc = subprocess.Popen(["node",str(ledger.ROOT/"test_integrated_pad.cjs"),
                                     "--auto-bridge",tmp,str(os.getpid())])
            try:
                with connect(root,choose_start=lambda session: True) as link:
                    session, docs = link
                    self.assertEqual([d.code for d in docs],["YS999","AS012","BS007","AS000"])
                    self.assertTrue(session.supports_auto)
                    def worker(packet):
                        self.assertEqual(packet["year"],2026)
                        self.assertNotEqual(ledger.digest(book_path.read_bytes()),previous)
                        self.assertTrue(list((root/"투자품의_백업").glob("27년 테스트_*.xlsx")))
                        packet["autoKey"]="a"*32
                    with (patch.object(approval_file,"registered",return_value=True),
                          patch.object(approval_file,"launch",side_effect=worker) as launch,
                          patch.object(ledger,"ROOT",root),patch.object(receipt,"ROOT",root),
                          patch.object(ledger.Ledger,"confirm_dir",root/"확인내역")):
                        # 이전 실행에서 대장에 반영한 건은 같은 파일에서 접수만 이어간다.
                        book=ledger.Ledger(book_path, require_matching_year=False)
                        saved=book.preview([next(d for d in docs if d.code=="AS012")])
                        book.save(saved, replace=True)
                        run = AutomaticRun(session, docs, book_path, "http")
                        deadline = time.monotonic()+35
                        while not run.done:
                            self.assertLess(time.monotonic(),deadline,run.message)
                            run.tick()
                            time.sleep(.02)
                        self.assertEqual(launch.call_count,2)
                    self.assertFalse(run.failed,run.message)
                    self.assertEqual([p["투자코드"] for p in run.completed],["AS012","AC007"])
                    self.assertEqual(session.opened,5)
                    self.assertEqual(session.reused_count,6)
                    self.assertEqual(run.reused_windows,2)
                    self.assertFalse(run.held)
                    self.assertEqual({p["투자코드"] for p in run.skipped.values()},{"YS999","BS007","AS000"})
                    self.assertEqual({d.code for d in run.docs},{"YS999","BS007","AS000"})
                    self.assertEqual(len(list((root/"투자품의_백업").glob("*.xlsx"))),2)
                self.assertEqual(proc.wait(timeout=5),0)
                self.assertEqual(read(session.folder/"end.txt"),"END")
                summary=json.loads((session.folder/"자동처리결과.json").read_text(encoding="utf8"))
                self.assertEqual(summary["대장에 코드 없음"][0]["연도"],2025)
                self.assertEqual(summary["상세 수집"],5)
                self.assertEqual(summary["목록 대조로 재열람 생략"],6)
                self.assertEqual(summary["원문 창 재사용"],2)
            finally:
                if proc.poll() is None:
                    proc.terminate()
                    proc.wait(timeout=5)

    @unittest.skipUnless(ledger.SAMPLE.is_file(), "26년 예시 대장 필요")
    def test_no_jobs_avoids_second_collection_and_reloading(self):
        from auto_processing import AutomaticRun
        publish(self.root/"capability.txt","AUTO_3")
        target = self.root/"26년 테스트.xlsx"
        target.write_bytes(ledger.SAMPLE.read_bytes())
        book=ledger.Ledger(target,require_matching_year=False)
        publish(self.root/"batch.jsonl",batch().replace("AS012","YS999"))
        held_docs=self.s.collect()
        with (patch.object(approval_file,"registered",return_value=True),
              patch("auto_processing.Ledger",side_effect=AssertionError("대장 중복 분석")),
              patch.object(self.s,"rescan",side_effect=AssertionError("불필요한 전체 재수집")),
              patch.object(approval_file,"launch",side_effect=AssertionError("불필요한 결재"))):
            run=AutomaticRun(self.s,held_docs,target,"http",book=book)
            run.tick()
        self.assertTrue(run.done)
        self.assertEqual(list(run.skipped),["000001"])
        self.assertEqual(read(self.s.request),"STOP")
        self.assertFalse((self.root/"투자품의_백업").exists())

    def test_exclusion_survives_refresh_and_unknown_ids_are_rejected(self):
        from auto_processing import AutomaticRun
        target=self.root/"26년 테스트.xlsx"
        target.touch()
        publish(self.root/"capability.txt","AUTO_3")
        with patch.object(approval_file,"registered",return_value=True):
            run=AutomaticRun(self.s,[],target,"http")
        self.assertEqual(run.excluded,{"000001"})
        self.s.rescan()
        publish(self.root/"batch_1.jsonl",batch())
        publish(self.root/"result_1.txt","SCANNED")
        publish(self.root/"waiting.txt","2")
        run.tick()
        self.assertTrue(run.done)
        self.assertEqual(run.docs[0].kind,ledger.PART)
        self.assertFalse(run.held)
        publish(self.root/"batch_2.jsonl","BEGIN\nSEEN|000002\nEND\n")
        with self.assertRaises(ValueError):
            self.s.collect(2)

    def test_quick_start_choices_and_no_work_finish(self):
        App = runpy.run_path(str(ledger.ROOT/"실적검토.pyw"))["App"]
        target=self.root/"26년 테스트.xlsx"
        target.touch()
        settings=self.root/"자동처리설정.json"
        publish(settings,json.dumps({"대장":str(target),"암호입력":"https"}))
        publish(self.root/"capability.txt","AUTO_3")
        publish(self.root/"batch.jsonl","BEGIN\nEND\n")
        window=tk.Tk()
        window.withdraw()
        self.addCleanup(window.destroy)
        errors=[]
        window.report_callback_exception=lambda cls,exc,tb:errors.append(exc)
        class Hidden(tk.Toplevel):
            def __init__(self,*args,**kwargs):
                super().__init__(*args,**kwargs)
                self.withdraw()
        def choose(action):
            pane=next(w for w in window.winfo_children() if isinstance(w,Hidden))
            if action=="닫기":
                pane.destroy()
                return
            buttons=[child for row in pane.winfo_children() for child in row.winfo_children()
                     if isinstance(child,(ttk.Button,tk.Button))]
            next(btn for btn in buttons if btn.cget("text")==action).invoke()
        with (patch("auto_processing.SETTINGS",settings),
              patch.object(approval_file,"registered",return_value=True),
              patch.object(approval_file,"launch",side_effect=AssertionError("빈 수신함에서 결재")),
              patch.object(tk,"Toplevel",Hidden),
              patch.object(window,"deiconify"),
              patch.object(messagebox,"showerror",side_effect=AssertionError("설정 오류")),
              patch.object(messagebox,"showinfo",side_effect=AssertionError("불필요한 결과 확인"))):
            for button,expected in [("닫기",None),("수집 후 검토",False),("실제 자동 처리 시작",(target,"https"))]:
                window.after(5,choose,button)
                self.assertEqual(App.choose_operation(window,first=True),expected)
                self.assertFalse(errors,errors)
            app=App(window,self.s,self.s.collect(),automatic=(target,"https"))
            deadline=time.monotonic()+2
            while not app.auto_runner.done and time.monotonic()<deadline:
                window.update()
                time.sleep(.01)
            self.assertFalse(errors,errors)
            self.assertTrue(app.auto_runner.done)
            self.assertEqual(read(self.s.request),"STOP")
            self.assertIn("남은 처리 대상이 없습니다",app.banner.get())
            self.assertIn("원문 수집 0건",app.progress.get())
            self.assertFalse(app.auto_runner.failed)

    def test_automatic_settings_migrate_to_one_file(self):
        from auto_processing import read_settings, save_settings
        config=self.root/"자동처리설정.json"
        selected=self.root/"투자코드관리.xlsx"
        selected.touch()
        with patch("auto_processing.SETTINGS",config):
            config.write_text(json.dumps({"대장":{"2026":str(selected)},"암호입력":"https"}),encoding="utf8")
            self.assertEqual(read_settings(),(str(selected),"https"))
            config.write_text(json.dumps({"대장":{"2026":str(selected),"2027":"old.xlsx"},
                                          "암호입력":"https"}),encoding="utf8")
            self.assertEqual(read_settings(),("","https"))
            self.assertEqual(save_settings(str(selected),"https"),selected.resolve())
            self.assertEqual(read_settings(),(str(selected.resolve()),"https"))

    def test_incomplete(self):
        for invalid in ["BEGIN\n", "BEGIN\nSTOP|목록 오류\n", batch()+batch(),
                        batch().replace("END", "STOP|test\nEND"), "BEGIN\nDATE|2026-12-11\nEND"]:
            publish(self.root/"batch.jsonl", invalid)
            with self.assertRaises(ValueError):
                self.s.collect()
        publish(self.root/"batch.jsonl", "BEGIN\nEND\n")
        self.assertEqual(self.s.collect(), [])
        with self.assertRaises(ValueError):
            self.s.send("000001", False, False, prepare)

    def test_serial_and_one_use(self):
        self.s.send("000001", False, False, prepare)
        self.assertEqual(read(self.s.request), "RECEIVE")
        self.assertEqual(read(self.root/"request_2.txt"), "WAIT")
        self.assertIsNone(self.s.poll())
        with self.assertRaises(ValueError):
            self.s.send("000001", False, False, prepare)
        self.assertEqual(self.result("CANCEL"), ("000001","CANCEL"))
        self.assertEqual(read(self.root/"ticket_1.txt"), "USED")
        self.s.send("000001", False, False, prepare)
        self.assertIsNone(self.s.poll())
        self.assertEqual(self.result("FINISHED"), ("000001","FINISHED"))
        for resume in [True,False]:
            with self.assertRaises(ValueError):
                self.s.send("000001", resume, False, prepare)
        self.s.close()
        self.assertEqual(read(self.s.request), "STOP")

    def test_uncertain_requires_explicit_resume(self):
        self.s.send("000001", False, False, prepare)
        self.result("ERROR")
        with self.assertRaises(ValueError):
            self.s.send("000001", False, False, prepare)
        self.s.send("000001", True, False, prepare)
        self.assertEqual(read(self.s.request), "RESUME")
        self.result("FINISHED")
        self.assertEqual(self.s.finished, {"000001"})
        self.assertFalse(self.s.uncertain)

    def test_write_failure_and_disconnected(self):
        def fail(path):
            prepare(path)
            raise ValueError("검증 실패")
        with self.assertRaises(ValueError):
            self.s.send("000001", False, False, fail)
        self.assertEqual(read(self.s.request), "WAIT")
        self.assertEqual(read(self.s.ticket), "USED")
        os.utime(self.root/"waiting.txt",(0,0))
        with self.assertRaises(ValueError):
            self.s.send("000001",False,False,prepare)
        self.waiting()
        publish(self.root/"end.txt","END")
        with self.assertRaises(ValueError):
            self.s.send("000001",False,False,prepare)

    def test_no_false_success(self):
        self.s.send("000001", False, True, prepare)
        self.assertEqual(self.result("FINISHED")[1], "ERROR")
        self.s.send("000001", False, True, prepare)
        self.assertEqual(self.result("REVIEW")[1], "REVIEW")
        self.s.send("000001", False, False, prepare)
        self.assertEqual(self.result("UNKNOWN")[1], "ERROR")
        self.assertFalse(self.s.finished)

    def test_close_inflight(self):
        self.s.send("000001",False,False,prepare)
        self.s.close()
        for name in ("request_1.txt","request_2.txt"):
            self.assertEqual(read(self.root/name), "STOP")
        self.assertEqual(read(self.s.ticket), "USED")

    def test_previous_receipt_outcomes(self):
        for name,command,result in [("finished","AUTO","FINISHED"),("held","AUTO","HOLD"),
                                    ("interrupted","STOP",""),("unpublished","WAIT","")]:
            folder=self.root/f"run_{name}"
            folder.mkdir()
            publish(folder/"document_1.txt", "123")
            publish(folder/"request_1.txt",command)
            if result:
                publish(folder/"result_1.txt",result)
        current=self.root/"run_current"
        current.mkdir()
        other=Session(current)
        publish(current/"collected.txt","READY")
        publish(current/"batch.jsonl",batch("123"))
        other.collect()
        self.assertEqual(other.previously_finished,{"123"})
        self.assertFalse(other.previously_uncertain)
        publish(current/"waiting.txt","1")
        with self.assertRaises(ValueError):
            other.send("123",False,False,prepare)
        (self.root/"run_finished"/"document_1.txt").unlink()
        other.collect()
        self.assertEqual(other.previously_uncertain,{"123"})
        other.send("123",False,True,prepare)
        self.assertFalse((current/"document_1.txt").exists())

    @unittest.skipUnless(ledger.SAMPLE.is_file(), "26년 예시 대장 필요")
    def test_ui_and_temporary_ledger(self):
        # 모든 UI는 숨기고 파일 선택, 메시지 창, 암호, 작업 명령의 수신자를 모의한다.
        source = ledger.ROOT/"실적검토.pyw"
        sample = ledger.SAMPLE
        App = runpy.run_path(str(source))["App"]
        data = self.root/"26년 테스트.xlsx"
        data.write_bytes(sample.read_bytes())
        old = ledger.digest(data.read_bytes())
        window = tk.Tk()
        window.withdraw()
        self.addCleanup(window.destroy)
        class Hidden(tk.Toplevel):
            def __init__(self,*args,**kw):
                super().__init__(*args,**kw)
                self.withdraw()
        def controls(widget):
            for child in widget.winfo_children():
                yield child
                yield from controls(child)
        def unexpected(*args,**kwargs):
            raise AssertionError(str(args))
        errors=[]
        window.report_callback_exception=lambda c,e,t:errors.append(e)
        settings=self.root/"자동처리설정.json"
        publish(settings,json.dumps({"대장":str(data),"암호입력":"https"}))
        publish(self.root/"capability.txt","AUTO_2")
        with (patch("auto_processing.SETTINGS",settings),
              patch.object(tk,"Toplevel",Hidden),
              patch.object(messagebox,"askokcancel",return_value=True),
              patch.object(messagebox,"askyesno",return_value=True),
              patch.object(messagebox,"showinfo"),patch.object(messagebox,"showerror",side_effect=unexpected),
              patch.object(approval_file,"registered",return_value=False),
              patch.object(approval_file,"launch",side_effect=unexpected),
              patch.object(ledger,"ROOT",self.root),patch.object(receipt,"ROOT",self.root),
              patch.object(ledger.Ledger,"confirm_dir",self.root/"확인내역"),
              patch.dict(App.__init__.__globals__,ROOT=self.root,SAMPLE=sample,SAMPLE27=self.root/"없음.xlsx",
                         read_batch=unexpected)):
            app=App(window,self.s,self.docs)
            self.assertEqual(app.book.path, data.resolve())
            self.assertFalse(app.book.require_matching_year)
            app.choose_sample(sample)
            self.assertEqual(sum(p.ready for p in app.plans),1)
            self.assertTrue(app.apply.instate(["disabled"]))
            app.path.set(str(data))
            app.reload()
            self.assertTrue(app.apply.instate(["!disabled"]))
            for replace in (False,True):
                self.waiting()
                (app.apply if replace else app.savecopy).invoke()
                window.update_idletasks()
                self.assertFalse(errors,errors)
                picker=next(w for w in window.winfo_children() if isinstance(w,Hidden))
                lb=next(w for w in controls(picker) if isinstance(w,tk.Listbox))
                self.assertEqual(lb.size(),1)
                self.assertEqual(read(self.s.request),"WAIT")
                lb.selection_set(0)
                send_button=next(w for w in controls(picker) if isinstance(w,ttk.Button))
                if replace:
                    with patch.object(messagebox,"askyesno",return_value=False):
                        send_button.invoke()
                    self.assertEqual(read(self.s.request),"WAIT")
                send_button.invoke()
                self.assertFalse(errors,errors)
                self.assertEqual(read(self.s.request),"RECEIVE")
                task=json.loads(base64.b64decode(self.s.ticket.read_bytes()))
                self.assertEqual(task["mode"],"live" if replace else "test")
                self.assertEqual(task["document"]["id"],"000001")
                self.assertEqual(task["document"]["date"],"2026-10-30")
                self.assertNotIn("autoKey",task["document"])
                publish(self.root/f"result_{self.s.index}.txt","FINISHED" if replace else "REVIEW")
                app.check_result()
                self.assertEqual(ledger.digest(data.read_bytes())==old,not replace)
                if not replace:
                    self.assertEqual(app.tree.set("1","a"),"모의 검증 완료")
                    self.assertEqual(app.receive_button.cget("text"),"모의 검증 완료")
                    self.assertEqual(app.apply.cget("style"),"Save.TButton")
                    self.assertIn("백업 후 선택 대장 반영",app.banner.get())
                    self.assertEqual(app.selected(),1)
                    self.assertEqual(read(self.s.request),"WAIT")
            self.assertEqual(self.s.finished,{"000001"})
            self.assertTrue(app.receive_button.instate(["disabled"]))
            backup, = (self.root/"투자품의_백업").glob("*.xlsx")
            self.assertEqual(ledger.digest(backup.read_bytes()),old)
            self.assertEqual(app.tree.set("1","a"),"결재완료")
            path,audit,plans,trial=saved_inbox(app.book,self.docs)
            self.assertFalse(trial)
            self.assertEqual(len(plans),1)
            issued=receipt.issue(path,audit,plans[0])
            self.assertEqual(json.loads(base64.b64decode(issued))["document"]["id"],"000001")
            from dataclasses import replace
            doc=self.docs[1]
            for wrong in [replace(doc,approval="5"),replace(doc,docid="00000"),replace(doc,manual=True)]:
                self.assertIsNone(saved_inbox(app.book,[wrong]))
            backup.write_bytes(b"changed")
            self.assertIsNone(saved_inbox(app.book,self.docs))
            self.assertFalse(errors,errors)


if __name__=="__main__":
    unittest.main()
