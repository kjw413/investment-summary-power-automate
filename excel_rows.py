"""분할 투자 행 삽입. 독립 Excel 인스턴스에서 임시 복사본만 다룬다."""
import datetime as dt
from io import BytesIO
import re, tempfile
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel

def build_with_inserts(ledger,plans):
    from ledger import ROOT, day, number
    import pythoncom
    from win32com.client import DispatchEx
    active=[p for p in plans if p.ready]
    added=sorted([p for p in active if p.insert_after],key=lambda p:(p.sheet,p.row),reverse=True)
    with tempfile.TemporaryDirectory(dir=ROOT) as td:
        path=Path(td)/"ledger.xlsx"
        path.write_bytes(ledger.raw)
        pythoncom.CoInitialize()
        app=book=sheet=cell=None
        try:
            app=DispatchEx("Excel.Application")
            app.Visible=False
            app.DisplayAlerts=False
            app.EnableEvents=False
            app.AskToUpdateLinks=False
            app.AutomationSecurity=3
            book=app.Workbooks.Open(str(path),UpdateLinks=0,ReadOnly=False,IgnoreReadOnlyRecommended=True,AddToMru=False)
            if book.ReadOnly: raise ValueError("Excel 임시 파일이 읽기 전용입니다.")
            if book.Worksheets.Count!=len(ledger.sheetnames): raise ValueError("시트 수 불일치")
            for p in added:
                sheet=book.Worksheets(p.sheet)
                if sheet.ProtectContents: raise ValueError(p.sheet+" 시트 보호됨")
                r=p.insert_after+1
                sheet.Rows(r).Insert(Shift=-4121,CopyOrigin=0)
                sheet.Rows(r).RowHeight=sheet.Rows(r-1).RowHeight
                # Excel이 바로 위 단계에서 끝나는 합계 범위를 자동 연장하지 않은 경우 보정한다.
                c=ledger.layouts[p.sheet]
                for col in filter(None,(c.capital,c.revenue,c.total,c.done)):
                    cell=sheet.Range(col+str(r+1))
                    if cell.HasFormula:
                        f=cell.Formula
                        m=re.fullmatch(r"(=SUM\(\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?)"+str(r-1)+r"\)",f,re.I)
                        if m: cell.Formula=m[1]+str(r)+")"
            for p in sorted(active,key=lambda p:(p.sheet,p.row,not bool(p.insert_after))):
                sheet=book.Worksheets(p.sheet)
                c=ledger.layouts[p.sheet]; r=p.row
                if p.insert_after:
                    cell=sheet.Range(c.title+str(r))
                    if cell.Value2 is not None or cell.HasFormula: raise ValueError("삽입행의 제목 영역 확인 필요")
                    cell.Value2=p.new_name
                    if p.new_code:
                        code=sheet.Range(c.key+str(r))
                        if code.HasFormula or code.MergeCells or code.Value2 is not None:
                            raise ValueError("삽입행의 투자코드 영역 확인 필요")
                        code.Value2=p.doc.code.upper()
                    total=c.total
                    sheet.Range(total+str(r)).Formula=f"=SUM({c.capital}{r}:{c.revenue}{r})"
                    for k in (c.start,c.finish):
                        sheet.Range(k+str(r)).NumberFormat='m"/"d;@'
                for address,value in p.changes.items():
                    cell=sheet.Range(address)
                    if cell.HasFormula or cell.MergeCells or cell.Value2 is not None:
                        raise ValueError(f"{p.sheet} {address}의 기존 자료 보호")
                    cell.Value2=int(to_excel(value,ledger.epoch)) if isinstance(value,dt.date) else float(value)
            app.CalculateFull()
            book.Save()
        finally:
            sheet=cell=None
            try:
                if book is not None:book.Close(SaveChanges=False)
            finally:
                book=None
                if app is not None:app.Quit()
                app=None
                pythoncom.CoUninitialize()
        result=path.read_bytes()
    wb=load_workbook(BytesIO(result),read_only=True,data_only=False,keep_links=False)
    try:
        if wb.sheetnames!=ledger.sheetnames: raise ValueError("시트 목록 변경 감지")
        for name in set(p.sheet for p in active):
            last=max(e.index for (tab,_),entries in ledger.entries.items() if tab==name for e in entries)
            lines=list(wb[name].iter_rows(max_col=21,max_row=last+sum(p.sheet==name for p in added)))
            for p in [p for p in active if p.sheet==name]:
                line=lines[p.row-1];c=ledger.layouts[name]
                for addr,v in p.changes.items():
                    cell=line[ord(addr[0])-65]
                    if (day(cell.value) if isinstance(v,dt.date) else number(cell.value))!=v:
                        raise IOError(f"{name} {addr} 재검증 실패")
                if p.insert_after:
                    if line[ord(c.title)-65].value!=p.new_name: raise IOError("투자명 재검증 실패")
                    if p.new_code and line[ord(c.key)-65].value!=p.doc.code.upper():
                        raise IOError("신규 투자코드 재검증 실패")
                    total=line[ord(c.total)-65]
                    if total.value!=f"=SUM({c.capital}{p.row}:{c.revenue}{p.row})": raise IOError("행 합계식 재검증 실패")
            # 같은 코드의 마지막 세부 건이 새 행을 포함해야 하며 기존 코드 행은 모두 이관된다.
            for (tab,key),entries in ledger.entries.items():
                if tab!=name:continue
                c=ledger.layouts[name]
                for entry in entries:
                    old=entry.values[c.key]
                    if not old: continue
                    now=entry.index+sum(x.sheet==tab and x.insert_after<entry.index for x in added)
                    if lines[now-1][ord(c.key)-65].value!=old:
                        raise ValueError(f"{tab} {entry.index}행 기존 코드 이동 검증 실패")
    finally: wb.close()
    return result
