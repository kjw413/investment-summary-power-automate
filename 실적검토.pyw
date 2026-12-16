"""Power Automate 수집 결과를 검토하고 선택한 Excel 대장에 반영한다."""
import tkinter as tk
from tkinter import ttk, messagebox as msg, filedialog
import os, sys, copy, json, zipfile
sys.dont_write_bytecode=True
try:
    from ledger import (Ledger,Doc,ROOT,SAMPLE,SAMPLE27,COLLECT,ORIG,PART,DONE,read_batch,read_exchange,project_name,investment_year,workbook_year)
except Exception as e:
    msg.showerror("실적 검토 시작 실패",str(e))
    raise
FONT="맑은 고딕"
DARK="#152f4a"
BG="#f2f5f9"
TEAL="#026958"
def demo_docs():
    common=dict(title="사본 검증용 모의 품의",draft="2026-10-29",arrival="2026-11-03")
    return [Doc("DEMO01",ORIG,code="AS012",account="955701",stamp="10-30 08:53",approval="1234.567",**common),
            Doc("DEMO02",ORIG,code="AC007",account="524403",stamp="2026-10-31",approval="2800",**common),
            Doc("DEMO03",DONE,code="AC007",account="524403",stamp="11-02 09:05",approval="2800",original_date="2026-10-31",executed="2750.125",**common),
            Doc("DEMO06",ORIG,code="AH001",account="524403",stamp="2026-10-30",approval="132.456",title="<원안품의>_설비_경산공장_시험설비 이송 배관 교체"),
            Doc("DEMO04",PART,code="AA001",title="제외 확인"),
            Doc("DEMO05",DONE,code="AS505",title="복수 행 확인",stamp="2026-10-30",executed="1200")]

class App:
    @property
    def saved(self):return self._saved

    @saved.setter
    def saved(self,value):
        self._saved=value
        if hasattr(self,"receive_button"):
            self.receive_button.configure(text="모의 접수 준비" if value and value[3] else "개별 접수 준비")

    def __init__(self,root,session=None,batch=None,*,automatic=None):
        self.session=session
        self.batch=batch
        self.saved_books={}
        self.root=root
        root.title("투자품의 실적 검토")
        root.configure(bg=BG);root.minsize(895,580)
        root.geometry(f"{min(root.winfo_screenwidth()-30,1250)}x{min(root.winfo_screenheight()-90,775)}")
        root.option_add("*Font",(FONT,10))
        st=ttk.Style(); st.theme_use("clam")
        st.configure("Treeview",font=(FONT,10),rowheight=34,background="white",fieldbackground="white",borderwidth=0)
        st.configure("Treeview.Heading",font=(FONT,10,"bold"),background="#dfe8f3",foreground=DARK,padding=(3,9))
        st.map("Treeview",background=[("selected","#cde5fc")],foreground=[("selected",DARK)])
        st.configure("TButton",font=(FONT,10),padding=(11,7),background="#e1e9f3",foreground=DARK,borderwidth=0)
        st.configure("Save.TButton",font=(FONT,10,"bold"),background=TEAL,foreground="white",padding=(15,10))
        st.map("Save.TButton",background=[("disabled","#9eacb6"),("active","#005043")])
        st.configure("TCheckbutton",background=BG,font=(FONT,10))
        bar=tk.Frame(root,bg=DARK);bar.pack(fill="x")
        tk.Label(bar,text="투자품의 통합 운영" if session else "투자품의 실적 검토",
                 bg=DARK,fg="white",font=(FONT,16,"bold")).pack(side="left",padx=20,pady=14)
        self.stat=tk.StringVar()
        tk.Label(bar,textvariable=self.stat,bg=DARK,fg="#d4f5eb",font=(FONT,11)).pack(side="right",padx=20)
        self.body=tk.Frame(root,bg=BG);self.body.pack(fill="both",expand=True,padx=18,pady=14)
        self.path=tk.StringVar(value="")
        self.banner=tk.StringVar();self.detail=tk.StringVar()
        self.saved=None
        self.other_index=None; self.year_notes={}
        self.demo=False;self.book=None;self.plans=[];self.docs=[]
        def strip():
            f=tk.Frame(self.body,bg=BG);f.pack(fill="x",pady=(0,9));return f
        if session:
            root.title("투자품의 통합 운영")
            line=strip()
            self.progress=tk.StringVar()
            tk.Label(line,textvariable=self.progress,fg=TEAL,bg=BG,font=(FONT,10,"bold")).pack(side="left")
            ttk.Button(line,text="통합 종료",command=self.quit_integrated).pack(side="right")
            root.protocol("WM_DELETE_WINDOW",self.quit_integrated)
            root.after(1500,self.watch_pad)
        top=strip()
        ttk.Button(top,text="대장 선택",command=self.pick).pack(side="left",padx=(0,8))
        ttk.Entry(top,textvariable=self.path,state="readonly",font=(FONT,10)).pack(side="left",expand=True,fill="x",ipady=5)
        for year,path in [("26년 예시",SAMPLE),("27년 예시",SAMPLE27)]:
            if path.is_file():
                ttk.Button(top,text=year,command=lambda p=path:self.choose_sample(p)).pack(side="left",padx=(6,0))
        ctrl=strip()
        for label,fn in [("PAD 다시 읽기",self.load),("수집 파일 열기",self.import_file),("한 건 입력",self.add),("선택 문서 확인",self.edit),("목록에서 빼기",self.drop),("예제 보기",self.example)]:
            if session and fn not in (self.edit,self.drop):continue
            ttk.Button(ctrl,text=label,command=fn).pack(side="left",padx=(0,6))
        if session:
            ttk.Button(ctrl,text="저장 건 불러오기",command=self.restore_saved).pack(side="left",padx=(0,6))
            self.auto_button=ttk.Button(ctrl,text="전체 자동 처리",command=self.auto_setup,style="Save.TButton")
            self.auto_button.pack(side="left",padx=(0,6))
            ttk.Button(ctrl,text="실행 내역",command=lambda:os.startfile(self.session.folder)).pack(side="left",padx=(0,6))
        if not session and (ROOT/"사진검토.json").is_file():
            ttk.Button(ctrl,text="사진 검토",command=self.from_photo).pack(side="left",padx=(0,6))
        self.receive_button=ttk.Button(ctrl,text="개별 접수 준비",command=self.receive)
        self.receive_button.pack(side="right")
        tk.Label(self.body,textvariable=self.banner,anchor="w",bg=BG,fg="#76500c",font=(FONT,10,"bold"),justify="left",wraplength=1000).pack(fill="x",pady=(0,8))
        foot=tk.Frame(self.body,bg=BG);foot.pack(side="bottom",fill="x",pady=(10,0))
        bottom=tk.Frame(self.body,bg="white");bottom.pack(side="bottom",fill="x",pady=(8,0))
        tk.Label(bottom,textvariable=self.detail,justify="left",anchor="w",wraplength=860,fg=DARK,bg="white",padx=12,pady=10).pack(fill="x")
        self.apply=ttk.Button(foot,text="백업 후 선택 대장 반영",command=lambda:self.save(True))
        self.apply.pack(side="right",padx=(8,0))
        self.savecopy=ttk.Button(foot,text="결과 사본 저장",style="Save.TButton",command=lambda:self.save(False))
        self.savecopy.pack(side="right")
        from pad_health import show as show_connection
        ttk.Button(foot,text="결재 이어가기" if session else "결재정보부터 테스트",command=lambda:self.receive(resume=True)).pack(side="left",padx=(0,8))
        ttk.Button(foot,text="PAD 연결 확인",command=lambda:show_connection(self.root)).pack(side="left",padx=(0,8))
        ttk.Button(foot,text="결과 폴더",command=self.results).pack(side="left",padx=(0,9))
        tk.Label(foot,text="금액 단위는 천원입니다. 기록 예정 건만 저장합니다.",bg=BG,fg=DARK).pack(side="left")
        grid=tk.Frame(self.body,bg=BG);grid.pack(fill="both",expand=True)
        self.tree=ttk.Treeview(grid,columns=list("abcdefghi"),show="headings",selectmode="browse")
        status_width=110 if session else 83
        for key,title,width in zip("abcdefghi",("판정","구분","투자코드","연도","시트","행","예정 셀과 값","판정 근거","문서 ID"),(status_width,88,78,58,85,50,236,290,157)):
            self.tree.heading(key,text=title)
            self.tree.column(key,width=width,minwidth=45,anchor="w" if key in "ghi" else "center",stretch=key in "fg")
        for label,color in (("기록 예정",TEAL),("확인","#a04417"),("동일","#48577a"),("기입력","#48577a"),("제외","#717681"),("중복","#717681")):
            self.tree.tag_configure(label,foreground=color)
        if session:
            for label,color in (("모의 검증 완료","#48577a"),("접수 대기",TEAL),("결재완료",TEAL),
                                ("진행 중","#76500c"),("상태 확인","#a04417")):
                self.tree.tag_configure(label,foreground=color)
        for orient,side in [("horizontal","bottom"),("vertical","right")]:
            direction="x" if orient=="horizontal" else "y"
            scroll=ttk.Scrollbar(grid,orient=orient,command=getattr(self.tree,direction+"view"))
            scroll.pack(side=side,fill=direction)
            self.tree.configure(**{direction+"scrollcommand":scroll.set})
        self.tree.pack(fill="both",expand=True)
        self.tree.bind("<<TreeviewSelect>>",self.describe);self.tree.bind("<Double-1>",self.edit)
        if automatic:
            from auto_processing import AutomaticRun
            self.docs=list(batch)
            self.path.set(str(automatic[0]))
            self.status="수집 종료"
            self.run_auto(AutomaticRun(session,self.docs,*automatic))
        else:
            self.load(initial=True)

    def auto_setup(self):
        if not self.session.supports_auto:
            msg.showinfo("자동 처리 설치","시작하기에서 최신 통합 흐름을 복사하고 PAD의 Main을 교체한 뒤 실행하세요.")
            return
        if self.session.pending or self.session.ended:
            msg.showinfo("통합 실행 확인","현재 통합 작업이 끝난 뒤 새 통합 흐름에서 자동 처리를 시작하세요.")
            return
        from auto_processing import AutomaticRun
        selected=self.choose_operation(self.root,self.path.get())
        if selected:
            self.run_auto(AutomaticRun(self.session,list(self.docs),*selected,book=self.book))

    @staticmethod
    def choose_operation(root,selected="", *, first=False):
        from auto_processing import check_workbook,read_settings,save_settings,workbook_path
        saved,mode=read_settings()
        try:
            selected=str(workbook_path(selected))
        except (OSError,ValueError):
            selected=saved if first or not selected else ""
        decision=None
        pane=tk.Toplevel(root)
        pane.title("투자품의 통합 운영")
        if not first:
            pane.transient(root)
        pane.configure(bg=BG)
        pane.grab_set()
        tk.Label(pane,text="수신문서 자동 처리",font=(FONT,14,"bold"),bg=DARK,fg="white",
                 anchor="w",padx=18,pady=13).pack(fill="x")
        tk.Label(pane,text="업무 대장",font=(FONT,10,"bold"),bg=BG,fg=DARK).pack(anchor="w",padx=16,pady=(12,4))
        table=ttk.Frame(pane)
        table.pack(fill="x",padx=16,pady=(0,10))
        target=tk.StringVar(pane,value=selected)
        tk.Label(table,textvariable=target,width=60,wraplength=495,justify="left",anchor="w",padx=8,pady=8,
                 bg="white",fg=DARK).pack(side="left",fill="x",expand=True)
        def choose():
            name=filedialog.askopenfilename(parent=pane,title="업무 대장 선택",filetypes=[("Excel","*.xlsx")])
            if name:
                target.set(name)
        ttk.Button(table,text="대장 선택",command=choose).pack(side="left",padx=(8,0))
        scheme=tk.StringVar(pane,value=mode if mode in ("http","https") else "http")
        options=tk.Frame(pane,bg=BG)
        options.pack(anchor="w",padx=16,pady=(0,8))
        tk.Label(options,text="등록 암호 입력",bg=BG,fg=DARK).pack(side="left",padx=(0,12))
        for value,title in (("http","사내 HTTP"),("https","HTTPS")):
            tk.Radiobutton(options,text=title,variable=scheme,value=value,bg=BG,fg=DARK).pack(side="left",padx=(0,14))
        tk.Label(pane,text="Excel에서 대장을 닫아 주세요. 시작하면 백업과 반영을 확인한 뒤 실제 접수와 결재를 진행합니다.",
                 bg=BG,fg=DARK,justify="left",wraplength=570).pack(anchor="w",padx=16,pady=(0,12))
        buttons=tk.Frame(pane,bg=BG)
        buttons.pack(fill="x",padx=16,pady=(0,16))
        def review():
            nonlocal decision
            decision=False
            pane.destroy()
        def begin():
            nonlocal decision
            try:
                path=check_workbook(target.get(),scheme.get())
                save_settings(path,scheme.get())
            except Exception as exc:
                msg.showerror("자동 처리 시작 보류",str(exc),parent=pane)
                return
            decision=(path,scheme.get())
            pane.destroy()
        if first:
            ttk.Button(buttons,text="수집 후 검토",command=review).pack(side="left")
        tk.Button(buttons,text="실제 자동 처리 시작",command=begin,font=(FONT,10,"bold"),
                  bg=TEAL,fg="white",relief="flat",padx=16,pady=8).pack(side="right")
        pane.wait_window()
        return decision

    def run_auto(self,runner):
        self.auto_runner=runner
        self.auto_button.configure(state="disabled")
        window=tk.Toplevel(self.root)
        window.title("수신문서 자동 처리")
        if self.root.state()!="withdrawn":
            window.transient(self.root)
        window.configure(bg=BG)
        window.grab_set()
        info=tk.StringVar(value=runner.message)
        tk.Label(window,textvariable=info,fg=DARK,bg=BG,width=62,wraplength=560,justify="left",
                 font=(FONT,11)).pack(anchor="w",padx=20,pady=(18,10))

        def stop():
            runner.stop_requested=True
            cancel.configure(state="disabled")
            info.set("현재 문서를 마친 뒤 자동 처리를 중지합니다.")
        cancel=ttk.Button(window,text="현재 문서 후 중지",command=stop)
        cancel.pack(pady=(0,16))
        window.protocol("WM_DELETE_WINDOW",stop)

        def tick():
            try:
                runner.tick()
            except Exception as exc:
                try:
                    runner.finish(str(exc),failed=True)
                except OSError:
                    pass
            if not runner.done:
                if not runner.stop_requested:
                    info.set(f"결재완료 {len(runner.completed)}건 · 대장에 코드 없음 {len(runner.skipped)}건"
                             f" · 확인 필요 {len(runner.held)}건\n{runner.message}")
                self.root.after(300,tick)
                return
            window.destroy()
            self.docs=[doc for doc in runner.docs if doc.docid not in self.session.finished]
            self.path.set(str(runner.workbook))
            self.root.deiconify()
            if runner.book is not None or not self.docs:
                self.book=runner.book
                self.refresh()
            else:
                self.reload(require_matching_year=False)
            self.stat.set(f"결재완료 {len(runner.completed)}건     수신함 잔여 {len(self.docs)}건")
            for i,p in enumerate(self.plans):
                row=runner.held.get(p.doc.docid) or runner.skipped.get(p.doc.docid)
                if row:
                    p.note=row["사유"]
                    p.status="확인" if p.doc.docid in runner.held else "제외"
                    self.tree.set(str(i),"a",p.status)
                    self.tree.set(str(i),"h",p.note)
                    self.tree.item(str(i),tags=(p.status,))
            self.progress.set(f"처리 종료    ·    원문 수집 {self.session.opened}건    ·    원문 창 재사용 {runner.reused_windows}건"
                              f"    ·    재조회 시 열람 생략 {self.session.reused_count}건")
            self.banner.set(runner.message)
            self.apply.configure(state="disabled")
            if self.docs:
                self.describe()
            else:
                self.detail.set("실행 내역에서 문서별 처리 결과를 확인할 수 있습니다.")
            if runner.failed:
                msg.showwarning("자동 처리 중단",runner.message+"\n\n실행 내역에서 문서별 상태를 확인하세요.",parent=self.root)
            else:
                self.root.lift()
        self.root.after(100,tick)

    def restore_saved(self):
        from integrated import saved_inbox
        if not self.book or self.session.ended or self.session.pending:
            msg.showinfo("저장 건 불러오기","통합 대기 중에 반영했던 업무 대장을 먼저 여세요.")
            return
        stored=saved_inbox(self.book,self.docs)
        if not stored or not any(self.available(p.doc.docid,False,False) for p in stored[2]):
            msg.showinfo("저장 건 불러오기","이번 수신 목록과 일치하는 미처리 저장 건이 없습니다. 대장, 백업 및 처리기록을 확인하세요.")
            return
        self.saved=stored
        self.saved_books[self.book.path]=stored
        self.paint_progress()
        self.receive()

    def paint_progress(self):
        s=self.session
        live_ids=set()
        label="저장 후 개별 접수"
        remaining=0
        if self.saved:
            plans,trial=self.saved[2:]
            remaining=sum(self.available(p.doc.docid,False,trial) for p in plans)
            if trial:
                if remaining:
                    label=f"모의 검증  {remaining}건"
                elif any(p.doc.docid in s.reviewed for p in plans):
                    label="모의 검증 완료"
            else:
                label=f"개별 접수  {remaining}건"
                live_ids={p.doc.docid for p in plans}
        self.receive_button.configure(text=label,state="normal" if remaining and not s.ended and not s.pending else "disabled")

        reviewed_ready=False
        for i,p in enumerate(self.plans):
            key=p.doc.docid
            status=p.status
            if s.pending and key==s.pending[0]:
                status="진행 중"
            elif key in s.finished or key in s.previously_finished:
                status="결재완료"
            elif key in s.uncertain or key in s.previously_uncertain:
                status="상태 확인"
            elif key in live_ids:
                status="접수 대기"
            elif key in s.reviewed and p.ready:
                status="모의 검증 완료"
                reviewed_ready=True
            self.tree.set(str(i),"a",status)
            self.tree.item(str(i),tags=(status,))
        promote_apply=reviewed_ready and self.apply.instate(["!disabled"]) and not s.ended
        self.apply.configure(style="Save.TButton" if promote_apply else "TButton")
        self.savecopy.configure(style="TButton" if promote_apply else "Save.TButton")
        self.progress.set(f"통합 실행    ·    결재완료 {len(s.finished)}건    ·    모의 검증 {len(s.reviewed)}건    ·    상태 확인 {len(s.uncertain)}건")

    def available(self,docid,resume,trial):
        s=self.session
        return (docid not in s.finished and docid not in s.previously_finished and
                (resume or (docid not in s.uncertain and (not trial or docid not in s.reviewed))))

    def handoff(self,win,docid,code,resume,trial):
        # 다른 요청이나 대장 전환은 결과를 받은 뒤에만 허용한다. Chrome 조작은 막지 않는다.
        win.destroy()
        self.paint_progress()
        self.running=tk.Toplevel(self.root)
        w=self.running
        w.title("통합 실행 중")
        w.transient(self.root)
        w.configure(bg=BG)
        tk.Label(w,text=f"{code}   ·   "+("모의 검증" if trial else "결재 이어가기" if resume else "개별 접수"),
                 font=(FONT,13,"bold"),fg=DARK,bg=BG).pack(padx=22,pady=(18,6),anchor="w")
        hint=("문서와 사본을 대조합니다. 실제 접수 요청은 보내지 않습니다." if trial else
              "열린 단계를 이어서 처리합니다. 새로 접수하지 마세요." if resume else
              "Chrome에서 원문을 대조한 뒤 ‘접수 및 결재 진행’을 선택하세요.")
        tk.Label(w,text=hint+"\nPAD는 결과를 기다리고 있습니다. 같은 흐름을 다시 실행하지 마세요.",
                 justify="left",fg=DARK,bg=BG).pack(padx=22,pady=(0,16))
        w.protocol("WM_DELETE_WINDOW",self.quit_integrated)
        w.grab_set()
        self.root.after(600,self.check_result)

    def check_result(self):
        answer=self.session.poll()
        if not answer:
            self.root.after(600,self.check_result)
            return
        import approval_file
        approval_file.stop()
        self.running.destroy()
        docid,result=answer
        self.paint_progress()
        if result=="REVIEW":
            plan=next(((i,p) for i,p in enumerate(self.plans) if p.doc.docid==docid),None)
            title=f"ID {docid}"
            if plan is not None:
                index,p=plan
                title=p.doc.code
                self.tree.selection_set(str(index))
                self.tree.see(str(index))
                self.describe()
            if self.session.ended:
                next_step="실제 접수는 통합 흐름을 다시 실행해 진행하세요."
            elif self.apply.instate(["!disabled"]):
                next_step="실제 접수를 진행하려면 오른쪽 아래 ‘백업 후 선택 대장 반영’을 누르세요."
            else:
                next_step="실제 접수를 진행하려면 ‘대장 선택’에서 업무용 대장을 여세요."
            self.banner.set(f"{title}  ·  모의 검증 완료. Chrome의 안내와 상세 창을 닫으세요. {next_step}")
            return
        message={
            "FINISHED":"결재완료 알림을 확인했습니다. 원문이 닫힌 뒤 다음 건을 선택하세요.",
            "CANCEL":"접수를 취소했습니다. 상세 창을 닫은 뒤 필요한 건을 선택하세요.",
            "RETRY":"접수 전 연결 보류 · 상세 창을 닫고 해당 제목이 보이는 수신문서 쪽을 확인하세요.",
            "HOLD":"원문 대조 보류 · 수신문서와 대장의 저장 정보를 확인하세요.",
            "ERROR":"진행 보류 · 원문과 결재 상태를 확인하세요. 이미 접수된 문서는 ‘결재 이어가기’를 사용하세요.",
        }[result]
        self.banner.set(f"ID {docid}    {message}")
        if result=="ERROR":
            msg.showwarning("통합 진행 보류",message+"\n같은 문서를 다시 접수하지 마세요.",parent=self.root)

    def watch_pad(self):
        if getattr(self,"auto_runner",None):
            return
        if not self.session.pending and not self.session.ready():
            self.progress.set("PAD 대기 신호 없음    ·    실행 상태를 확인하세요. 대장 반영이나 접수를 새로 시작하지 마세요.")
        elif not self.session.pending and self.progress.get().startswith("PAD 대기 신호"):
            self.paint_progress()
        if self.session.ended:
            if not self.session.pending:
                self.paint_progress()
                self.progress.set("통합 대기 종료    ·    새 접수를 시작할 수 없습니다. 그룹웨어 처리 상태를 확인하세요.")
                return
        self.root.after(1500,self.watch_pad)

    def quit_integrated(self):
        runner=getattr(self,"auto_runner",None)
        if runner and not runner.done:
            runner.stop_requested=True
            return
        if not self.session.pending:
            waiting=sum(self.available(p.doc.docid,False,False) for saved in self.saved_books.values()
                        if saved and not saved[3] for p in saved[2])
            if waiting and not msg.askyesno("미처리 문서",f"업무 대장에 저장한 문서 중 {waiting}건의 접수가 남았습니다.\n다음 통합 실행에서 같은 업무 대장을 선택하고 ‘저장 건 불러오기’로 확인할 수 있습니다. 종료할까요?",default="no"):
                return
        if self.session.pending and not msg.askyesno("처리 중인 문서가 있습니다",
                "닫아도 그룹웨어에서 이미 진행 중인 결재는 취소되지 않습니다.\nPAD를 중지한 뒤 처리 상태를 직접 확인해야 합니다. 창을 닫을까요?",
                default="no",parent=self.running):
            return
        self.root.destroy()


    def choose_sample(self,path):
        if self.book and not self.demo and self.book.path==path.resolve():return
        if not self.session and self.saved and not msg.askokcancel("대장 전환","대장을 바꾸면 저장 후 접수 준비 목록이 초기화됩니다. 전환할까요?",default="cancel"):return
        if not self.demo and any(d.row for d in self.docs):
            if not msg.askokcancel("대장 전환","선택한 세부 행 번호는 대장에 따라 달라집니다. 행 지정을 풀고 다시 찾을까요?",default="cancel"):return
        self.path.set(str(path))
        if self.demo:self.load();return
        self.saved=None
        for d in self.docs:d.row=0
        self.reload()

    def other_year(self):
        if self.demo or not self.book:return None
        path=self.book.path
        other=SAMPLE if path==SAMPLE27.resolve() else SAMPLE27 if path==SAMPLE.resolve() else None
        if not other or not any("선택 대장에 코드 없음" in p.note or "대장 연도 불일치" in p.note for p in self.plans):return None
        try:
            stat=other.stat()
            key=(other,stat.st_mtime_ns,stat.st_size)
            if self.other_index is None or self.other_index[0]!=key:
                alt=Ledger(other)
                self.other_index=(key,{k for k in alt.entries if k[0] not in alt.invalid})
            return ("26년" if other==SAMPLE else "27년",self.other_index[1])
        except (OSError,ValueError,zipfile.BadZipFile):
            return None

    def pick(self):
        p=filedialog.askopenfilename(title="실적 대장 선택",filetypes=[("Excel","*.xlsx")])
        if p:
            self.saved=None
            self.path.set(p)
            if self.demo: self.load()
            else:
                for d in self.docs:d.row=0
                self.reload(require_matching_year=not (self.session and self.session.supports_auto))
    def load(self,initial=False):
        self.demo=False
        self.saved=None
        try:
            if self.session:self.docs,self.status=copy.deepcopy(self.batch),"수집 종료"
            else:self.docs,self.status=read_batch()
        except OSError as exc: self.docs=[];self.status=str(exc)
        if initial and self.session and self.session.supports_auto:
            from auto_processing import read_settings, workbook_path
            saved,_=read_settings()
            try:
                self.path.set(str(workbook_path(saved)))
            except (OSError,ValueError):
                self.path.set("")
            self.reload(require_matching_year=False)
            return
        if initial:
            # 두 예제 파일만 비교한다. 실제 업무 대장은 사용자가 직접 고른다.
            samples=[path for path in (SAMPLE27,SAMPLE) if path.is_file()]
            if samples:
                years={investment_year(d.code) for d in self.docs if not d.partial()}-{None}
                selected=next((f for f in samples if workbook_year(f) in years),samples[0])
                self.path.set(str(selected))
        self.reload()
    def import_file(self):
        path=filedialog.askopenfilename(title="직접 저장한 수집 파일 열기",initialdir=str(SAMPLE.parent),filetypes=[("투자품의 수집","*.jsonl")])
        if not path:return
        try:
            from pathlib import Path
            docs=read_exchange(Path(path))
        except (OSError,ValueError,RecursionError) as exc:
            msg.showerror("수집 파일 확인",str(exc));return
        if self.docs and not msg.askokcancel("목록 바꾸기","저장하지 않은 검토 내용을 지우고 선택한 수집 파일을 표시할까요?",default="cancel"):return
        self.demo=False; self.saved=None; self.docs=docs
        self.status="수집 종료 · "+Path(path).name+" · 선택한 대장의 연도를 확인하세요."
        self.reload()
    def from_photo(self):
        try:
            doc=Doc.read(json.loads((ROOT/"사진검토.json").read_text(encoding="utf-8-sig")))
        except (OSError,ValueError,AttributeError) as exc:
            msg.showerror("사진 검토 자료를 열 수 없습니다",str(exc));return
        if self.docs and not msg.askokcancel("사진 검토","현재 검토 목록 대신 별도 사진 자료를 표시합니다. 저장하지 않은 변경은 사라집니다. 계속할까요?",default="cancel"):return
        doc.manual=True
        doc.issue="사진 자료 · 원문 대조 필요"
        self.demo=True; self.saved=None; self.docs=[doc]
        self.path.set(str(SAMPLE27))
        self.status="사진과 이전 수집 기록을 대조한 수동 자료 · 사본만 가능 · 실제 접수 불가"
        self.reload()

    def example(self):
        self.demo=True;self.path.set(str(SAMPLE));self.docs=demo_docs()
        self.status="모의 자료 · 업로드용 파일에서 사본 저장만 가능합니다."
        self.reload()
    def reload(self,select=0,*,require_matching_year=True):
        self.book=None;self.root.configure(cursor="watch");self.root.update_idletasks()
        try:
            if self.path.get():
                self.book=Ledger(self.path.get(), require_matching_year=require_matching_year)
        except Exception as exc:msg.showerror("대장을 열 수 없습니다",str(exc))
        finally:self.root.configure(cursor="")
        if self.session and self.book:
            self.saved=self.saved_books.get(self.book.path)
        self.refresh(select)
    def refresh(self,select=0):
        self.tree.delete(*self.tree.get_children())
        self.plans=self.book.preview(self.docs) if self.book else []
        self.year_notes={}
        other=self.other_year()
        for i,p in enumerate(self.plans):
            d=p.doc
            year=investment_year(d.code)
            if other and year and ("선택 대장에 코드 없음" in p.note or "대장 연도 불일치" in p.note):
                if year in (2026,2027):
                    other_year=str(year)[-2:]+"년"
                    self.year_notes[i]=(other_year+" 예시에 코드 있음 · 위에서 대장 전환"
                        if other_year==other[0] and (p.sheet,d.code.upper()) in other[1]
                        else other_year+" 예시에 코드 없음 · 해당 연도 대장 확인")
                else:self.year_notes[i]=f"{year}년 투자 · 해당 연도 대장 선택"
            self.tree.insert("","end",iid=str(i),values=(p.status,d.kind,d.code,investment_year(d.code) or "",p.sheet,p.row or "",p.cells,self.year_notes.get(i,p.note),d.docid),tags=(p.status,))
        ready=sum(p.ready for p in self.plans)
        self.stat.set(f"전체 {len(self.plans)}건     기록 예정 {ready}건     기입력 {sum(p.status=='기입력' for p in self.plans)}건     확인 {sum(p.status=='확인' for p in self.plans)}건")
        stopped=self.status.startswith(("수집 중단","수집 미완료"))
        hint="   ·   문서를 두 번 클릭하면 근거와 행을 확인할 수 있습니다." if self.plans else (
            "   ·   목록 전체를 확인하지 못했습니다." if stopped else
            "   ·   수집 대상 투자품의가 없습니다." if self.status=="수집 종료" else "   수집 흐름을 실행하거나 예제 보기를 선택하세요.")
        if self.year_notes and any("대장 전환" in note for note in self.year_notes.values()):
            hint="   ·   연도별 예시 대장을 바꿔 검토할 수 있습니다. 사본에는 선택 대장의 기록 예정 건만 포함됩니다."
        if stopped and self.plans:
            hint=f"   ·   중단 전 읽은 {len(self.docs)}건만 표시합니다. 수신문서 첫 페이지에서 다시 실행하세요."
        self.savecopy.configure(state="normal" if ready else "disabled")
        self.apply.configure(state="normal" if ready and self.book.path!=SAMPLE.resolve() and "ai업로드용" not in self.book.path.name.lower() and not self.demo else "disabled")
        if self.session:
            self.paint_progress()
            if not self.book:hint=" · 위에서 ‘대장 선택’으로 해당 연도의 실적 파일을 여세요."
        self.banner.set(self.status+hint if self.book or self.session else "선택한 엑셀 파일을 확인하세요.")
        if self.plans:
            key=str(min(select,len(self.plans)-1));self.tree.selection_set(key);self.tree.see(key)
        elif stopped:self.detail.set("수집이 끝나지 않았습니다. 수신문서함 탭을 선택하고 첫 페이지에서 다시 실행하세요.")
        else:self.detail.set("대장을 선택하면 코드, 계정, 승인일과 금액을 검사합니다. 대장 저장과 실제 접수는 구분됩니다.")
    def selected(self):
        s=self.tree.selection()
        return int(s[0]) if s else None
    def describe(self,*args):
        i=self.selected()
        if i is None or i>=len(self.plans):return
        p=self.plans[i];d=p.doc
        note=self.year_notes.get(i,p.note)
        if i in self.year_notes and d.issue:note+=" · "+d.issue
        if d.manual and d.issue and len(p.candidates)==1:
            note+=" · 기존 "+p.candidates[0].detail(self.book.layouts[p.sheet])
        name=project_name(d.title)
        label=f"품의 투자명  {name}" if name else (d.title or d.content)
        if len(p.candidates)==1:
            existing=p.candidates[0]
            label+=f"\n기존 {existing.index}행  {existing.actual_name or '투자명 없음'}"
        elif p.insert_after and p.candidates:
            label+=f"\n기존 세부 건 {len(p.candidates)}개 · 마지막 {p.insert_after}행  {p.candidates[-1].actual_name}"
        amount_label="상단 총금액" if d.kind==ORIG else "품의금액"
        self.detail.set(f"{label}\n최종 승인 {d.stamp or '－'}     계정 {d.account or '－'}     {amount_label} {d.approval or '－'}     집행금액 {d.executed or '－'}\n{note}    {p.cells}")
    def drop(self):
        i=self.selected()
        if i is not None:
            self.docs.pop(i)
            if self.session:
                ids={d.docid for d in self.docs}
                for _,_,plans,_ in self.saved_books.values():
                    plans[:]=[p for p in plans if p.doc.docid in ids]
            self.refresh(i)
    def add(self):self.edit(new=True)
    def edit(self,event=None,new=False):
        if not self.book: return
        index=self.selected()
        if index is None and not new:return
        d=Doc(kind=ORIG) if new else copy.copy(self.docs[index])
        if d.partial():msg.showinfo("제외","부분완료보고는 처리하지 않습니다.");return
        pane=tk.Toplevel(self.root);pane.title("문서 및 세부 행 확인");pane.transient(self.root);pane.grab_set()
        pane.configure(bg=BG);pane.columnconfigure(1,weight=1);pane.columnconfigure(3,weight=1)
        tk.Label(pane,text="원문을 대조해 확인하세요. 최종 승인일은 좌측 상단의 승인 표시입니다.",bg=BG,fg=DARK,font=(FONT,11,"bold")).grid(row=0,column=0,columnspan=4,padx=14,pady=12,sticky="w")
        fields=[("kind","문서 종류"),("docid","문서 ID"),("code","투자코드"),("account","계정"),("stamp","최종 승인일"),("arrival","도착일"),("approval","품의금액(천원)"),("executed","집행금액(천원)"),("original_date","원안 승인일"),("draft","기안일"),("title","문서 제목"),("content","세부 내용")]
        inp={}
        for j,(k,name) in enumerate(fields):
            r=1+j//2; col=(j%2)*2
            tk.Label(pane,text=name,bg=BG,fg=DARK).grid(row=r,column=col,padx=9,pady=5,sticky="e")
            inp[k]=v=tk.StringVar(value=getattr(d,k))
            w=ttk.Combobox(pane,textvariable=v,state="readonly",values=[ORIG,DONE]) if k=="kind" else ttk.Entry(pane,textvariable=v,width=28)
            w.grid(row=r,column=col+1,padx=(0,12),pady=4,ipady=3,sticky="ew")
        choices=ttk.Combobox(pane,width=92,state="readonly")
        choices.grid(row=8,column=0,columnspan=4,padx=12,pady=5,sticky="ew")
        hint=tk.StringVar()
        tk.Label(pane,textvariable=hint,wraplength=750,bg=BG,fg="#904826",justify="left").grid(row=9,column=0,columnspan=4,padx=12,pady=8,sticky="w")
        def current():
            x=Doc.read({k:v.get() for k,v in inp.items()})
            x.manual=True; x.observed=d.observed
            return x
        def suggest(*_):
            x=current();p=self.book.plan(x)
            opts=["자동 판별"]+(["새 분할 행 추가"] if x.kind==ORIG else [])+[r.detail(self.book.layouts[p.sheet]) for r in p.candidates]
            choices.configure(values=opts);choices.current(0)
            hint.set((d.issue+"  " if d.issue else "")+p.note+"   "+p.cells)
        suggest()
        if d.row:
            for j,opt in enumerate(choices["values"]):
                if opt.startswith(str(d.row)+"행 ") or (d.row==-1 and opt=="새 분할 행 추가"):choices.current(j)
        for k in inp:inp[k].trace_add("write",suggest)
        def accept():
            x=current()
            x.captured=d.captured.copy()
            if choices.get()=="새 분할 행 추가":x.row=-1
            elif choices.current()>0:x.row=int(choices.get().split("행")[0])
            p=self.book.plan(x)
            if p.status=="확인":hint.set(p.note);return
            if not msg.askokcancel("원문 확인",f"{x.code}  {p.sheet} {p.row}행\n{p.cells or p.note}\n원문과 일치합니까?",parent=pane):return
            if new:self.docs.append(x)
            else:self.docs[index]=x
            pane.destroy();self.refresh(len(self.docs)-1 if new else index)
        def confirm_entered():
            selected=choices.get()
            if not selected.split("행")[0].isdigit():
                hint.set("목록에서 직접 입력해 둔 기존 행을 선택하세요.");return
            row=int(selected.split("행")[0])
            if any(v.get()!=getattr(d,k) for k,v in inp.items()):
                hint.set("수집한 문서 그대로 대조해야 합니다. 수정한 값을 먼저 확인하세요.");return
            if not msg.askyesno("기입력 확인",f"{d.code}  {row}행\n{project_name(d.title)}\n{selected}\n\n기존에 직접 기록한 같은 품의입니까?\n엑셀 값과 날짜는 그대로 두고 이 문서를 저장·접수 대상에서 제외합니다.",parent=pane,default="no"):return
            try:self.book.confirm_existing(d,row)
            except (OSError,ValueError) as exc:hint.set(str(exc));return
            pane.destroy();self.saved=None;self.refresh(index)
        actions=ttk.Frame(pane);actions.grid(row=10,column=0,columnspan=4,pady=(0,12))
        if not new and not self.demo and d.kind==ORIG and d.captured and self.plans[index].status!="기입력":
            ttk.Button(actions,text="선택 행에 기입력",command=confirm_entered).pack(side="left",padx=6)
        from ledger import COMPLETE_AMOUNT_MISSING, register_completion_confirmation
        if not new and d.kind==DONE and d.issue==COMPLETE_AMOUNT_MISSING and d.header_total and d.captured:
            def confirm_completion_amount():
                execution=inp["executed"].get().strip()
                if not execution:
                    hint.set("원문 완료보고 요약에 표시된 집행금액을 천원 단위로 입력하세요.")
                    return
                if any(v.get()!=getattr(d,k) for k,v in inp.items() if k not in ("executed","approval","original_date")):
                    hint.set("화면 확인 기록은 수집된 문서 정보에 연결됩니다. 다른 입력값을 원래대로 돌려 주세요.")
                    return
                if not msg.askyesno("완료보고 원문 확인",
                        f"{d.code} · {project_name(d.title)}\n"
                        f"입력한 집행금액 {execution}천원 · 원문 상단 총금액 {d.header_total}천원\n\n"
                        "원문 완료보고 요약에서 입력한 값을 확인했습니까?",parent=pane,default="no"):
                    return
                try:
                    self.docs[index]=register_completion_confirmation(
                        d,execution,inp["approval"].get(),inp["original_date"].get())
                except (OSError,ValueError) as exc:
                    hint.set(str(exc))
                    return
                self.saved=None
                pane.destroy()
                self.refresh(index)
            ttk.Button(actions,text="완료금액 화면 확인",command=confirm_completion_amount).pack(side="left",padx=6)
        ttk.Button(actions,text="검토 목록에 반영",command=accept,style="Save.TButton").pack(side="left",padx=6)
    def save(self,replace):
        n=sum(p.ready for p in self.plans)
        if not n:return
        if replace and self.session and not self.session.ready():
            msg.showwarning("통합 대기 확인","PAD 대기 신호가 없습니다. 흐름 상태를 확인한 후 반영하세요.")
            return
        target=("선택한 대장을 백업한 후 변경합니다.\n"+str(self.book.path)) if replace else "원본을 유지하고 새 파일에 기록합니다."
        warnings=[p.doc.code+" · "+p.note+"\n새 투자명  "+project_name(p.doc.title) for p in self.plans
                  if p.ready and p.insert_after and "같은 금액" in p.note]
        if warnings:
            target+="\n\n동일한 금액의 기존 건이 있습니다. 별도 분할 건인지 확인하세요.\n"+"\n".join(warnings[:5])
        if not msg.askokcancel(f"기록 예정 {n}건",target+"\n\n기입력·확인·동일·중복·제외 건은 기록하지 않습니다.\n계속하시겠습니까?"):return
        self.root.configure(cursor="watch");self.root.update_idletasks()
        try:
            path,audit,backup=self.book.save(self.plans,replace=replace)
            info=f"검증 완료 {n}건\n{path}\n\n처리기록  {audit.name}"
            eligible=[copy.deepcopy(p) for p in self.plans if p.ready and p.doc.captured and not p.doc.partial() and not self.demo]
            self.saved=(path,audit,eligible,not replace) if eligible else None
            if self.session:
                self.saved_books[self.book.path]=self.saved
                self.paint_progress()
            if backup:info+=f"\n백업  {backup}"
            if self.session and eligible:
                info+="\n\n이어서 한 건을 선택하세요. "+("사본 검증만 진행합니다." if not replace else "실제 접수 전 Chrome에서 최종 확인합니다.")
            elif eligible and backup:
                info+="\n\n개별 접수 준비 버튼에서 저장한 문서를 한 건씩 선택할 수 있습니다."
            elif eligible:
                info+="\n\n‘모의 접수 준비’로 문서와 접수 버튼을 확인할 수 있습니다. 실제 접수는 실행되지 않습니다."
            msg.showinfo("저장 완료",info)
            if replace:self.reload((self.selected() or 0) if self.session else 0)
            elif eligible:self.banner.set("사본 저장 완료 · 모의 접수로 문서를 확인하세요. 실제 접수는 전송되지 않습니다.")
            else:self.banner.set("사본 저장 완료 · "+path.name+"   다음 작업은 최신 사본을 대장으로 선택하세요.")
            if self.session and eligible:self.root.after_idle(self.receive)
        except Exception as e:msg.showerror("저장 결과 확인",str(e))
        finally:self.root.configure(cursor="")
    def receive(self,resume=False):
        if self.session and (self.session.ended or self.session.pending):
            msg.showinfo("통합 대기 확인","통합 연결이 종료됐거나 이전 요청이 진행 중입니다.")
            return
        if resume:
            from receipt import resume_rows
            if not self.book or self.demo:
                msg.showinfo("결재정보부터 테스트","반영했던 업무 대장을 선택하세요.")
                return
            path=self.book.path
            audit,plans=resume_rows(path,self.book.sha)
            if not plans:
                msg.showinfo("결재정보부터 테스트","이 업무 대장의 반영 기록을 찾지 못했습니다. 해당 건을 반영한 업무 대장을 열어 주세요.")
                return
            trial=False
        elif not self.saved:
            msg.showinfo("개별 접수","수집한 문서의 결과 사본을 저장하면 모의 접수를 준비할 수 있습니다. 실제 접수에는 업무 대장 백업 후 반영이 필요합니다.")
            return
        else:
            path,audit,plans,trial=self.saved
        if self.session:
            plans=[p for p in plans if self.available(p["ID"] if resume else p.doc.docid,resume,trial)]
            if not plans:
                msg.showinfo("문서 선택","이번 대장에서 진행할 수 있는 문서가 없습니다.")
                return
        win=tk.Toplevel(self.root);win.title("모의 접수 · 전송 없음" if trial else "결재정보부터 테스트" if resume else "저장한 문서의 개별 접수");win.transient(self.root);win.grab_set()
        win.configure(bg=BG)
        tk.Label(win,text="모의 접수할 한 건을 선택하세요. 실제 접수 요청은 전송되지 않습니다." if trial else "이미 접수한 문서의 남은 결재를 진행합니다." if resume else "실제 접수할 문서 한 건을 선택하세요.",bg=BG,fg=DARK,font=(FONT,12,"bold")).pack(padx=15,pady=(14,5),anchor="w")
        hint="현재 열려 있는 창에서 이어갈 문서를 선택하세요." if resume else "기존 접수·의견 창은 닫고 대상 제목이 보이는 수신문서 목록을 열어 두세요. R5에서 해당 문서를 엽니다."
        if self.session:
            hint=hint.replace("R5에서 해당 문서를 엽니다.","통합 Main이 바로 엽니다.")
            if resume:win.title("접수된 문서의 결재 이어가기")
        tk.Label(win,text=hint,bg=BG,fg=DARK).pack(padx=15,anchor="w")
        lb=tk.Listbox(win,height=10,width=102,selectmode="browse",exportselection=False)
        lb.pack(fill="both",expand=True,padx=15,pady=12)
        if resume:
            for row in plans:lb.insert("end",f"{row['코드']}   {row['구분']}   {row['시트']} {row['행']}행   ID {row['ID']}")
        else:
            for p in plans: lb.insert("end",f"{investment_year(p.doc.code)}년 {p.sheet} {p.row}행    {p.doc.code}   {p.doc.title[:50]}    ID {p.doc.docid}")
        if self.session and not resume:
            index=self.selected()
            docid=self.plans[index].doc.docid if index is not None else ""
            pick=next((i for i,p in enumerate(plans) if p.doc.docid==docid),0 if len(plans)==1 else None)
            if pick is not None:
                lb.selection_set(pick)
                lb.see(pick)
        import approval_file
        if not hasattr(self,"auto_entry"):self.auto_entry=tk.StringVar(value="manual")
        if not trial:
            if approval_file.registered():
                options=tk.Frame(win,bg=BG)
                options.pack(padx=15,pady=(0,5),anchor="w")
                for mode,label in (("manual","직접 입력"),("http","사내 HTTP 자동 입력"),("https","HTTPS 자동 입력")):
                    tk.Radiobutton(options,text=label,bg=BG,fg=DARK,variable=self.auto_entry,value=mode).pack(side="left",padx=(0,14))
                tk.Label(win,text="설정한 그룹웨어 전용 · 현재 검토 창에서 선택 유지 · HTTP는 전송 구간을 암호화하지 않습니다.",bg=BG,fg="#864500").pack(padx=15,pady=(0,10),anchor="w")
            else:
                self.auto_entry.set("manual")
                tk.Label(win,text="암호 자동 입력을 사용하려면 결재암호등록.pyw에서 먼저 등록하세요.",bg=BG,fg=DARK).pack(anchor="w",padx=15,pady=5)
        start_at=tk.StringVar(value="line")
        if resume:
            stages=tk.Frame(win,bg=BG)
            stages.pack(padx=15,pady=(0,8),anchor="w")
            ttk.Label(stages,text="시작 단계").pack(side="left",padx=(0,12))
            ttk.Radiobutton(stages,text="결재정보 확인부터",variable=start_at,value="line").pack(side="left",padx=(0,12))
            ttk.Radiobutton(stages,text="열려 있는 암호 창부터",variable=start_at,value="password").pack(side="left",padx=(0,12))
            ttk.Radiobutton(stages,text="열려 있는 결재의견 창부터",variable=start_at,value="opinion").pack(side="left")
        def select():
            if not lb.curselection():
                msg.showinfo("한 건 선택","위 목록에서 진행할 문서를 선택하세요.",parent=win)
                return
            p=plans[lb.curselection()[0]]
            scheme="manual" if trial else self.auto_entry.get()
            stage=start_at.get()
            automatic=scheme in ("http","https") and not (resume and stage=="opinion")
            method=(scheme.upper()+" 자동 입력" if automatic else "직접 입력")
            if resume and stage=="password" and not automatic:
                msg.showinfo("암호 자동 입력 선택","열려 있는 암호 창부터 테스트하려면 자동 입력 방식을 선택하세요.",parent=win)
                return
            if resume:
                step_name={"line":"결재정보 확인","password":"열려 있는 암호 입력","opinion":"열려 있는 결재의견"}[stage]
                if not msg.askyesno("결재 재개 준비",f"{p['코드']} · {p['시트']} {p['행']}행\n결재암호 · {method if stage!="opinion" else "확인 완료"}\n\n{step_name}부터 실제 결재를 진행할까요?",parent=win,default="no"):return
            elif not trial and not msg.askyesno("접수 준비 확인",f"{p.doc.title}\n{p.sheet} {p.row}행    {p.doc.code}\n{p.cells}\n결재암호 · {method}\n\n이 문서만 접수 준비할까요? 3분 동안 유효하며 마지막으로 준비한 한 건만 사용합니다.",parent=win,default="no"):return
            try:
                from receipt import arm,arm_resume
                selected_scheme=scheme if automatic else "https"
                def prepare(target=None):
                    if resume:
                        return arm_resume(path,p,automatic=automatic,scheme=selected_scheme,start_at=stage,target=target)
                    return arm(path,audit,p,trial=trial,automatic=automatic,scheme=selected_scheme,target=target)
                if self.session:
                    docid,code=(p["ID"],p["코드"]) if resume else (p.doc.docid,p.doc.code)
                    worker=self.session.send(docid,resume,trial,prepare)
                else:
                    worker=prepare()
                if worker is not None:
                    def monitor():
                        if worker is not approval_file._worker:return
                        if worker.poll() is None:self.root.after(900,monitor)
                        else:
                            outcome=approval_file.worker_result(worker.returncode)
                            self.banner.set(outcome)
                            try:
                                with (ROOT/"접수진행.log").open("a",encoding="utf-8") as log:
                                    log.write(outcome+"\n")
                            except OSError:
                                pass
                    self.root.after(900,monitor)
                if self.session:
                    self.handoff(win,docid,code,resume,trial)
                    return
                if resume:
                    msg.showinfo("결재 테스트 준비 완료",f"접수된 원문과 {step_name} 창을 그대로 두고 3분 안에 PAD ‘결재정보부터 테스트’를 실행하세요.\nChrome에서 원문 창을 앞에 두세요.",parent=win)
                    return
                if trial:
                    msg.showinfo("모의 접수 준비 완료",f"{p.doc.code} · {p.doc.title}\n\n접수·의견 창을 닫고 이 제목이 보이는 수신문서 목록에서 3분 안에 PAD ‘개별 접수’ R5를 실행하세요.\n‘모의 접수 검증 완료’에서 닫기만 누르세요. 실제 접수는 전송되지 않습니다.",parent=win)
                    return
                msg.showinfo("개별 접수 준비", "수신문서 목록에서 3분 안에 Power Automate의 ‘개별 접수’ R5를 실행하세요.\n상세 팝업에서 ‘접수 및 결재 진행’을 누르면 결재선 대조 후 결재올림까지 진행합니다.\n"+("등록 암호를 한 번 자동 입력합니다. 암호 창을 앞에 두세요. 멈추면 접수를 반복하지 마세요." if automatic else "그룹웨어에서 암호를 직접 입력하고 확인하세요.")+" 빈 결재의견과 완료 알림을 자동 확인합니다.\n문서가 닫힌 뒤 처리 상태를 확인하세요.",parent=win)
            except Exception as e:msg.showerror("접수 보류",str(e),parent=win)
        label="모의 접수 준비" if trial else "선택한 한 건 준비"
        if self.session:label="선택한 한 건 모의 검증" if trial else "이 문서 결재 이어가기" if resume else "선택한 한 건 원문 열기"
        ttk.Button(win,text=label,command=select,style="Save.TButton").pack(pady=(0,14))
    def results(self):
        folder=ROOT/"결과";folder.mkdir(exist_ok=True);os.startfile(folder)
def show_review(session=None,batch=None,*,root=None,automatic=None):
    if root is None:
        root=tk.Tk()
    root.report_callback_exception=lambda cls,e,tb:msg.showerror("작업 확인",str(e))
    import approval_file
    try:
        app=App(root,session,batch,automatic=automatic)
        if not automatic:
            root.deiconify()
        root.mainloop()
    finally:approval_file.stop()

def show_integrated():
    from integrated import connect
    root=tk.Tk()
    root.withdraw()
    root.option_add("*Font",(FONT,10))
    automatic=None
    def choose_start(session):
        nonlocal automatic
        automatic=App.choose_operation(root,first=True)
        return None if automatic is None else bool(automatic)
    with connect(choose_start=choose_start) as link:
        if link:
            show_review(*link,root=root,automatic=automatic)

if __name__=="__main__":
    if "--integrated" in sys.argv:
        try:
            show_integrated()
        except Exception as exc:
            msg.showerror("통합 실행 중단",str(exc)+"\n\n접수 상태를 먼저 확인하세요. 수집 오류 시 수신문서 첫 쪽에서 시작하세요.")
    else:show_review()
