"""Chrome과 PAD의 연결 수만 검사한다. 페이지와 개인정보, 접수 정보는 읽지 않는다."""
from pathlib import Path
import os
import re

EXTENSION = "ljglajjnnkapghbckkcmodicjhacbfhk"
NATIVE = "pad.browsernativemessagehost.exe"

def installations(base):
    return sorted(d.name for d in base.iterdir()
                  if re.fullmatch(r"Default|Profile \d+",d.name)
                  and (d/"Extensions"/EXTENSION).is_dir())

def count_hosts(processes):
    # Windows의 Chrome 네이티브 메시지 호스트는 cmd.exe를 경유하기도 한다.
    count=0
    for process,(name,parent) in processes.items():
        if name!=NATIVE:continue
        owner,ancestor=processes.get(parent,("",0))
        if owner=="cmd.exe":
            owner=processes.get(ancestor,("",0))[0]
        if owner=="chrome.exe":count+=1
    return count

def detect():
    import win32com.client
    service=win32com.client.GetObject(r"winmgmts:root\cimv2")
    query=("SELECT ProcessId,ParentProcessId,Name FROM Win32_Process WHERE "
           "Name='PAD.BrowserNativeMessageHost.exe' OR Name='chrome.exe' OR Name='cmd.exe'")
    table={int(p.ProcessId):(str(p.Name).lower(),int(p.ParentProcessId)) for p in service.ExecQuery(query)}
    return count_hosts(table)

def describe(n,profiles):
    installed="확장 설치 폴더  "+(", ".join(profiles) or "기본 경로에서 확인되지 않음")
    if n is None:
        advice="Windows에서 연결 수를 조회하지 못했습니다. 작업 관리자에서 PAD.BrowserNativeMessageHost.exe를 확인하세요."
    elif n>1:
        advice=("연결이 겹쳐 문서를 제어하지 못할 수 있습니다.\n\n"
                "그룹웨어를 쓰지 않는 프로필에서 chrome://extensions 를 열고 Microsoft Power Automate만 끄세요. 업무용 프로필은 켜 두세요.\n"
                "각 창의 chrome://version → 프로필 경로 끝에서 번호를 구분할 수 있습니다. 잠시 기다린 뒤 다시 확인하세요.")
    elif n==0:
        advice="그룹웨어를 사용하는 Chrome에서 Microsoft Power Automate 확장을 켜고 수신문서함을 다시 연 후 재확인하세요."
    else:
        advice=("Chrome 연결이 한 개입니다. 탭 제어는 모의 접수로 확인하세요.\n\n"
                "수신문서함 목록이 보이도록 두고, 사본 저장 후 모의 접수 준비에서 한 건을 다시 선택해 3분 안에 기존 개별 접수 R5를 실행하세요. 실제 접수는 누르지 마세요.")
    return f"Chrome의 PAD 연결  {str(n)+'개' if n is not None else '확인 불가'}\n{installed}\n\n{advice}"

def report():
    try:n=detect()
    except Exception:n=None
    try:profiles=installations(Path(os.environ["LOCALAPPDATA"])/"Google/Chrome/User Data")
    except (OSError,KeyError):profiles=[]
    return describe(n,profiles)

def show(parent=None):
    import tkinter as tk
    from tkinter import ttk
    win=tk.Toplevel(parent) if parent else tk.Tk()
    win.title("투자품의 · PAD 연결 확인")
    win.configure(bg="#f2f5f9")
    tk.Label(win,text="Chrome 연결 확인",font=("맑은 고딕",14,"bold"),fg="white",bg="#152f4a",anchor="w",padx=20,pady=14).pack(fill="x")
    body=tk.Label(win,text="",width=60,height=12,wraplength=530,justify="left",anchor="nw",font=("맑은 고딕",11),bg="#f2f5f9",fg="#152f4a")
    body.pack(padx=20,pady=14)
    def refresh():
        body.configure(text="연결 확인 중…")
        win.update_idletasks()
        body.configure(text=report())
    ttk.Button(win,text="닫기",command=win.destroy).pack(side="right",padx=18,pady=(0,18))
    ttk.Button(win,text="다시 확인",command=refresh).pack(side="right",pady=(0,18))
    win.after(80,refresh)
    if not parent:win.mainloop()

if __name__=="__main__":show()
