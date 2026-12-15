"""개인 PC에서만 실행하는 결재암호 등록 화면."""
import tkinter as tk
from tkinter import messagebox as msg, ttk
import approval_file as local

def main():
    root=tk.Tk()
    root.title("투자품의 · 결재암호 등록")
    panel=ttk.Frame(root,padding=22)
    panel.pack(fill="both",expand=True)
    def label(text):
        ttk.Label(panel,text=text,wraplength=495,justify="left").pack(anchor="w",pady=5)
    label("회사에서 결재암호 자동 입력을 허용한 경우에만 등록하세요.\n현재 Windows 계정으로 암호화하여 프로젝트의 결재암호.txt에 저장합니다.")
    label("이 창에서 직접 입력하면 평문 파일을 만들 필요가 없습니다.")
    fields=[]
    for name in ("결재암호","한 번 더 입력"):
        label(name)
        e=ttk.Entry(panel,show="●",width=48,exportselection=False)
        e.pack(fill="x")
        fields.append(e)
    def register(from_file=False):
        if not from_file and fields[0].get()!=fields[1].get():
            msg.showerror("등록 보류","두 입력값이 다릅니다.")
            return
        if local.FILE.exists() and not msg.askokcancel("파일 교체",str(local.FILE)+"\n이 파일을 암호화된 등록 파일로 교체할까요?",default="cancel"):
            return
        try:
            if from_file:local.convert()
            else:local.save(fields[0].get())
        except Exception:
            msg.showerror("등록 보류","빈 값, 여러 줄, 이미 등록된 파일, 파일 위치 및 Windows 암호화 모듈을 확인하세요. 직접 작성한 평문 파일은 남아 있을 수 있습니다.")
            return
        for e in fields:e.delete(0,"end")
        msg.showinfo("등록 완료","암호화된 파일을 저장했습니다. 실제 결재암호가 맞는지는 검사하지 않았습니다.\n모의 접수에서 확인한 연결 방식과 같은 자동 입력 옵션을 선택하세요.")
        root.destroy()
    ttk.Button(panel,text="입력값 암호화 저장",command=register).pack(fill="x",pady=12)
    ttk.Separator(panel).pack(fill="x")
    label("텍스트 파일을 직접 작성한 경우 아래 버튼을 누르세요.\n결재암호.txt에 UTF-8로 암호만 한 줄 입력하고 편집기를 먼저 닫으세요. 변환하면 이 파일의 내용이 암호문으로 교체됩니다.")
    ttk.Button(panel,text="결재암호.txt 한 줄을 암호화하고 원본 교체",command=lambda:register(True)).pack(fill="x",pady=6)
    fields[0].focus_set()
    root.mainloop()

if __name__=="__main__":main()
