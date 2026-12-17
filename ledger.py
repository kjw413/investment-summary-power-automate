"""투자품의 문서 검증과 실적 대장 기록. 입력 수치는 천원 단위다."""
from __future__ import annotations
import datetime as dt
import unicodedata
import copy, hashlib, io, json, os, posixpath, re, tempfile, zipfile
from pathlib import Path
from dataclasses import dataclass, field
from decimal import Decimal
from xml.etree import ElementTree as ET
from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
SAMPLE = Path.home() / "Downloads" / "26년_투자코드관리(실적기입)_ai업로드용.xlsx"
SOURCE27 = SAMPLE.with_name("27"+SAMPLE.name[2:])
EXTENDED27 = ROOT.parent / "outputs/20261214_27/27년_투자코드관리(실적기입)_완료보고추가_ai업로드용.xlsx"
# 이후 새로 저장된 업로드용 대장을 오래된 사본으로 가리지 않는다.
SAMPLE27 = (EXTENDED27 if EXTENDED27.is_file() and
            (not SOURCE27.exists() or EXTENDED27.stat().st_mtime_ns>=SOURCE27.stat().st_mtime_ns)
            else SOURCE27)
COLLECT = ROOT / "수집내역.jsonl"
ORIG, PART, DONE = "원안품의", "부분완료보고", "완료보고"
ROUTES = {"S":"본부이관","A":"남양주","B":"김해","C":"논산","D":"광주","K":"연구소","H":"경산"}
ACCOUNTS = {"955701": "자본적", "524403": "수익적"}
CODE = re.compile(r"(?:\d{4}\s*[-－]\s*(\d{6})\s*[-－]\s*)?([A-Z]{2}\d{3})")
def clean(v):
    return "" if v is None else str(v).strip()
def short(v):
    return re.sub(r"\s+", "", clean(v))
def ident(v):
    # 띄어쓰기, 영문 대소문자와 행 들여쓰기만 무시한다. 규격과 호기 구분 기호는 유지한다.
    text=re.sub(r"^(?:[└┗↳ㄴ·•]|\.(?=\s))\s*","",clean(v))
    text=short(unicodedata.normalize("NFC",text)).casefold()
    return text if any(ch.isalnum() for ch in text) else ""
def digest(b):
    return hashlib.sha256(b).hexdigest()
def investment_year(code):
    code=clean(code).upper()
    if not re.fullmatch(r"[A-Z]{2}[0-9]{3}",code):return None
    if code.startswith("YS"):return 2025
    return 2026+ord(code[0])-ord("A")

def workbook_year(path):
    # 저장 시각과 승인 연도는 대상 대장 연도가 아니다.
    m=re.match(r"^(?:20)?(\d{2})\s*년",Path(path).stem)
    return 2000+int(m[1]) if m else None

def project_name(title):
    title=clean(title)
    # [원안품의]설비_공장_투자명처럼 닫는 괄호 다음의 구분자가 없는 양식도 있다.
    title=re.sub(r"^([\[<【(](?:원안품의|완료품의|완료보고(?:품의)?)[\]>】)])\s*(?=[^_\s])",r"\1_",title)
    parts=re.split(r"\s*_\s*",title,maxsplit=3)
    if not re.fullmatch(r"[\[<【(]?(?:원안품의|완료품의|완료보고(?:품의)?)[\]>】)]?",short(parts[0])): return ""
    # 사업장 구간을 생략한 '종류_분류_투자명'도 같은 이름으로 대조한다.
    if len(parts)==3 and parts[1].strip():
        name=short(parts[2])
        if (not ident(name) or name in ROUTES.values()
                or name.endswith(("공장","사업장","사업소","연구소","본부","지점","본사","사업부","센터","사업장명","투자명"))):
            return ""
        return parts[2].strip()
    if len(parts)!=4: return ""
    return parts[3].strip()

def inserted_investment_name(sheet, name):
    spaces = 12 if sheet == "본부이관" else 2
    return " " * spaces + "└ " + name

def number(v):
    s = clean(v)
    if not re.fullmatch(r"(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,3})?", s):
        raise ValueError("천원 금액 확인 필요")
    n = Decimal(s.replace(",", ""))
    if n > Decimal("999999999999.999"):
        raise ValueError("금액 자릿수 확인 필요")
    return n
def day(v):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date): return v
    m = re.fullmatch(r"(20\d\d)[./-](\d{1,2})[./-](\d{1,2})\.?", clean(v))
    if m:
        try: return dt.date(*map(int,m.groups()))
        except ValueError: pass
    raise ValueError("승인일 확인 필요 (YYYY-MM-DD)")
def final_day(stamp, draft, received):
    # 승인란이 월·일만 표시되면 기안일~도착일에 속하는 연도가 하나일 때만 확정.
    s = clean(stamp).split(" ")[0]
    if re.fullmatch(r"\d{1,2}[-./]\d{1,2}", s):
        lo, hi = day(draft), day(received)
        opts = []
        for y in range(lo.year, hi.year+1):
            try: d = day(f"{y}-{s}")
            except ValueError: continue
            if lo<=d<=hi: opts.append(d)
        if len(opts)!=1: raise ValueError("승인일 연도 불명확")
        return opts[0]
    d = day(s)
    if (draft and d < day(draft)) or (received and d>day(received)):
        raise ValueError("승인일이 기안일~도착일 범위 밖")
    return d

@dataclass
class Doc:
    docid:str=""
    kind:str=""
    title:str=""
    code:str=""
    account:str=""
    approval:str=""
    executed:str=""
    header_total:str=""
    stamp:str=""
    draft:str=""
    arrival:str=""
    original_date:str=""
    content:str=""
    issue:str=""
    row:int=0
    manual:bool=False
    observed:str=""
    inbox_key:str=field(default="",repr=False,compare=False)
    captured:dict=field(default_factory=dict,repr=False)
    @classmethod
    def read(cls,data):
        return cls(**{k:clean(data.get(k))[:500] for k in cls.__dataclass_fields__ if k not in ("row","manual","captured","inbox_key")})
    def partial(self):
        return "부분완료" in short(self.kind) or "부분완료" in short(self.title)
    def validate(self, routes):
        if self.partial(): raise ValueError("부분완료는 기록하지 않음")
        if self.issue: raise ValueError(self.issue)
        if self.kind not in (ORIG,DONE): raise ValueError("문서 종류 확인 필요")
        if not re.fullmatch(r"[a-zA-Z0-9_.:-]{1,100}",self.docid):
            raise ValueError("문서 ID 확인 필요")
        key = self.code.upper()
        if not re.fullmatch("[A-Z]{2}[0-9]{3}",key):
            raise ValueError("투자코드 형식 확인 필요")
        if key[1] not in routes: raise ValueError("미지정 코드 문자 "+key[1])
        if self.kind==DONE and self.approval: number(self.approval)
        if self.kind==ORIG and self.account not in ACCOUNTS:
            raise ValueError("미지정 계정 "+self.account)
        amount = number(self.approval if self.kind==ORIG else self.executed)
        stamp = final_day(self.stamp,self.draft,self.arrival or self.observed)
        if self.kind==DONE and self.original_date and day(self.original_date)>stamp:
            raise ValueError("원안 승인일이 완료 승인일보다 늦음")
        return routes[key[1]],amount,stamp

@dataclass(frozen=True)
class Layout:
    key:str; title:str; capital:str; revenue:str; done:str; start:str; finish:str; header:int
    def columns(self): return tuple(filter(None,(self.capital,self.revenue,self.done,self.start,self.finish)))
    @property
    def total(self): return chr(ord(self.revenue)+1)
def layout27(sheet,has_done):
    return Layout("K","E" if sheet=="본부이관" else "C","O","P","R" if has_done else "",
                  "S" if has_done else "R","T" if has_done else "S",16)
def layout(sheet):
    if sheet=="경산": return Layout("G","D","O","P","R","S","T",22)
    if sheet=="본부이관": return Layout("J","B","N","O","Q","R","S",19)
    return Layout("I","E","N","O","Q","R","S",27)

@dataclass
class Entry:
    index:int
    head:int
    title:str
    account:str
    values:dict
    summary:bool=False
    recorded_name:str=""
    @property
    def actual_name(self):
        return self.recorded_name or self.title
    @property
    def is_detail(self):
        return bool(self.recorded_name) or self.title.startswith(("└","┗","↳","ㄴ"))
    def detail(self,c):
        def show(x):
            return str(x.date() if isinstance(x,dt.datetime) else x) if x is not None else "－"
        return f"{self.index}행  {self.actual_name[:42]}   " + "   ".join(k+" "+show(self.values[k]) for k in c.columns())

@dataclass
class Plan:
    doc:Doc
    status:str="확인"
    note:str=""
    sheet:str=""
    row:int=0
    changes:dict=field(default_factory=dict)
    candidates:list=field(default_factory=list)
    insert_after:int=0
    new_name:str=""
    link:str=""
    new_code:bool=False
    @property
    def ready(self): return self.status=="기록 예정" and bool(self.changes)
    @property
    def cells(self): return "   ".join(f"{k} = {v}" for k,v in self.changes.items())

COMPLETE_AMOUNT_MISSING = "집행금액(천원) 확인"

def completion_identity(doc):
    date=final_day(doc.stamp,doc.draft,doc.arrival or doc.observed)
    return digest(json.dumps([doc.docid,doc.kind,doc.title,doc.code,doc.account,doc.stamp,str(date)],
                             ensure_ascii=False).encode("utf8"))

def completion_confirmation_path(docid):
    return ROOT/"확인내역"/("완료금액_"+digest(docid.encode("utf8"))+".json")

def confirmed_completion(doc):
    """화면에서 확인한 한 문서의 금액과 원문 표지 금액을 대조한다."""
    if doc.kind!=DONE or doc.partial() or not doc.header_total or not re.fullmatch(r"[0-9]{1,40}",doc.docid):
        return None
    path=completion_confirmation_path(doc.docid)
    try:
        record=json.loads(path.read_text(encoding="utf8"))
        if record["identity"]!=completion_identity(doc) or number(record["executed"])!=number(doc.header_total):
            return None
        for key in ("executed","approval"):
            if record[key]:
                expected=number(record[key])
                if getattr(doc,key) and number(getattr(doc,key))!=expected:
                    return None
        if record["original_date"]:
            original=day(record["original_date"])
            if doc.original_date and day(doc.original_date)!=original:
                return None
        return record
    except (OSError,ValueError,TypeError,KeyError):
        return None

def register_completion_confirmation(doc, executed, approval="", original_date=""):
    """원문 화면에서 확인한 집행금액을 같은 문서에만 연결한다."""
    if (doc.kind!=DONE or doc.partial() or not doc.captured or not doc.header_total
            or not re.fullmatch(r"[0-9]{1,40}",doc.docid)
            or doc.issue!=COMPLETE_AMOUNT_MISSING or doc.executed):
        raise ValueError("상단 총금액이 수집된 완료보고의 누락 금액만 확인할 수 있습니다.")
    amount=number(executed)
    if amount!=number(doc.header_total):
        raise ValueError("원문에서 확인한 집행금액과 수집한 상단 총금액이 다릅니다.")
    approval_number=number(approval or doc.approval) if approval or doc.approval else None
    original=day(original_date or doc.original_date) if original_date or doc.original_date else None
    final=final_day(doc.stamp,doc.draft,doc.arrival or doc.observed)
    if (doc.approval and number(doc.approval)!=approval_number
            or doc.original_date and day(doc.original_date)!=original or original and original>final):
        raise ValueError("원문에서 수집한 품의금액, 원안 승인일 또는 완료 승인일과 일치하는지 확인하세요.")
    record={"identity":completion_identity(doc),"executed":format(amount,"f"),
            "approval":"" if approval_number is None else format(approval_number,"f"),
            "original_date":original.isoformat() if original else ""}
    path=completion_confirmation_path(doc.docid)
    path.parent.mkdir(exist_ok=True)
    if path.exists():
        if json.loads(path.read_text(encoding="utf8"))!=record:
            raise ValueError("이 문서의 기존 화면 확인 기록이 있습니다. 해당 기록과 원문을 먼저 대조하세요.")
    else:
        from integrated import publish
        publish(path,json.dumps(record,ensure_ascii=False,indent=2))
    checked=copy.copy(doc)
    capture_doc(checked)
    return checked

def capture_doc(doc):
    # 수집 파일을 다시 열 때도 원안은 상단 총금액만 사용한다.
    if doc.kind==ORIG and not doc.partial():
        doc.approval=doc.header_total
        if not doc.approval and "상단 총금액" not in doc.issue:
            doc.issue="상단 총금액(천원) 없음 · 원문 재수집 필요"+(" · "+doc.issue if doc.issue else "")
    if doc.kind==DONE and doc.header_total and doc.executed:
        # 이전 버전에서 본문과 상단 금액을 따로 수집한 건은 다시 읽어야 한다.
        try:
            same_amount=number(doc.executed)==number(doc.header_total)
        except ValueError:
            same_amount=False
        if not same_amount:
            warnings=[doc.issue,"이전 수집 집행금액과 상단 총금액 불일치 · 원문 재수집 필요"]
            doc.issue=", ".join(filter(None,warnings))
    confirmation=confirmed_completion(doc) if doc.issue==COMPLETE_AMOUNT_MISSING and not doc.executed else None
    if confirmation:
        doc.executed=confirmation["executed"]
        doc.approval=confirmation["approval"] or doc.approval
        doc.original_date=confirmation["original_date"] or doc.original_date
        doc.issue=""
    doc.captured={k:getattr(doc,k) for k in ("docid","title","kind","stamp","code","account",
                                            "approval","executed","header_total","original_date")}
    if confirmation:
        doc.captured["execution_source"]="screen"

def read_exchange(file, *, previous=None):
    """한 번의 수집이 끝난 파일만 불러온다. 이전 실행과 섞지 않는다."""
    if file.suffix.lower()!=".jsonl" or file.stat().st_size>8*1024*1024:
        raise ValueError("수집기에서 저장한 8MB 이하의 jsonl 파일을 선택하세요.")
    data=file.read_text(encoding="utf-8-sig").strip().split("\n")
    if len(data)<2 or data[0]!="BEGIN" or data[-1]!="END" or len(data)>802:
        raise ValueError("수집이 끝난 파일 한 개를 선택하세요.")
    docs=[]; arrival=""; ids=set()
    inbox_key=""
    for line in data[1:-1]:
        if not arrival:
            if line=="PARTIAL":
                docs.append(Doc(kind=PART));continue
            if line.startswith("SEEN|") and previous is not None:
                docid=line[5:]
                if docid not in previous or docid in ids:
                    raise ValueError("수신 목록에서 이미 읽은 문서의 ID가 다르거나 중복됩니다.")
                docs.append(previous[docid])
                ids.add(docid)
                continue
            match=re.fullmatch(r"DATE\|(20\d\d[-./]\d{1,2}[-./]\d{1,2})(?:\|([A-Za-z0-9+/=]{1,4096}))?",line)
            if not match:
                raise ValueError("수집 파일에서 도착일을 확인하세요.")
            arrival=match[1]
            inbox_key=match[2] or ""
            continue
        obj=json.loads(line)
        if not isinstance(obj,dict) or any(not isinstance(obj[k],str) for k in obj.keys() & Doc.__dataclass_fields__.keys()):
            raise ValueError("문서 형식을 확인하세요.")
        doc=Doc.read(obj)
        if not re.fullmatch(r"[a-zA-Z0-9_.:-]{1,100}",doc.docid) or doc.docid in ids or not doc.title or doc.kind not in (ORIG,PART,DONE):
            raise ValueError("문서 ID 중복 또는 제목 및 구분 오류")
        doc.arrival=arrival
        doc.inbox_key=inbox_key
        capture_doc(doc)
        docs.append(doc);ids.add(doc.docid);arrival=""
    if arrival:raise ValueError("상세 문서가 누락되었습니다.")
    return docs

def read_batch(file=COLLECT):
    if not file.exists(): return [],"아직 수집 내역이 없습니다."
    lines=[l.strip().lstrip("\ufeff") for l in file.read_text(encoding="utf-8-sig",errors="replace").splitlines() if l.strip()]
    # 새 실행이 중단되면 직전 실행의 자료를 대신 쓰지 않는다.
    starts=[i for i,l in enumerate(lines) if l=="BEGIN"]
    if not starts: return [],"수집 시작 기록 없음"
    docs=[]; status="수집 미완료 · 마지막으로 읽은 문서까지만 표시"
    arrival=""
    for raw in lines[starts[-1]+1:]:
        if raw=="PARTIAL":
            docs.append(Doc(kind=PART)); continue
        if raw.startswith("DATE|"):
            arrival=raw[5:].strip(); continue
        if raw=="END": status="수집 종료"; break
        if raw.startswith("STOP|"): status="수집 중단 · "+raw[5:200]; break
        try:
            item=json.loads(raw)
            if not isinstance(item,dict): raise ValueError
            doc=Doc.read(item)
            if arrival: doc.arrival=arrival
            capture_doc(doc)
            arrival=""
            docs.append(doc)
        except (ValueError,TypeError):
            docs.append(Doc(issue="수집값 확인 필요 · 실제 팝업에서 다시 추출"))
    return docs, status

class Ledger:
    confirm_dir=ROOT/"확인내역"

    def __init__(self,path,*,require_matching_year=True):
        self.path=Path(path).resolve(strict=True)
        if self.path.suffix.lower()!=".xlsx": raise ValueError("xlsx 대장만 지원합니다.")
        self.year=workbook_year(self.path)
        self.require_matching_year=require_matching_year
        self.raw=self.path.read_bytes()
        self.sha=digest(self.raw)
        self.routes=ROUTES.copy()
        self.entries={}; self.invalid={}; self.date_cells=set()
        self.code_ranges=[]
        self.sheetparts={}; self.layouts={}
        with zipfile.ZipFile(io.BytesIO(self.raw)) as z:
            if len(z.namelist())!=len(set(z.namelist())) or any(x.startswith("_xmlsignatures/") for x in z.namelist()):
                raise ValueError("서명 또는 중복된 구성 요소가 있는 파일")
            parts=ET.fromstring(z.read("xl/workbook.xml"))
            rels=ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
            paths={r.attrib['Id']:posixpath.normpath(posixpath.join('xl',r.attrib['Target'])).lstrip('/') for r in rels}
            for s in parts.findall("{*}sheets/{*}sheet"):
                name=s.attrib["name"]
                if name in self.routes.values():
                    rid=next(v for a,v in s.attrib.items() if a.endswith("}id"))
                    part=paths[rid]
                    if not re.fullmatch(r"xl/worksheets/sheet\d+\.xml",part): raise ValueError("지원하지 않는 시트 형식")
                    self.sheetparts[name]=part
            if len(set(self.sheetparts.values()))!=len(self.sheetparts): raise ValueError("시트 연결 중복")
        wb=load_workbook(io.BytesIO(self.raw),read_only=True,data_only=False,keep_links=False)
        self.epoch=wb.epoch
        self.sheetnames=wb.sheetnames
        try:
            for name in set(self.routes.values()):
                if name not in self.sheetparts: self.invalid[name]="시트가 없습니다"; continue
                self._index(wb[name],layout(name))
            for sheet in wb:
                if not re.fullmatch(r"(?:20)?\d{2}\s*년\s*코드기준",sheet.title):
                    continue
                for parent,span in sheet.iter_rows(min_col=4,max_col=5,values_only=True):
                    parent,span=short(parent).upper(),short(span).upper()
                    match=re.fullmatch(r"([A-Z]{2})(\d{3})[~～](?:\1)?(\d{3})",span)
                    if match and re.fullmatch(r"[A-Z]{2}\d{3}",parent):
                        prefix,first,last=match.groups()
                        self.code_ranges.append((parent,prefix+first,prefix+last))
        finally: wb.close()
        self._restore_names()

    def _restore_names(self):
        # 첫 원안은 기존 계획행에 기록한다. 대장과 정확히 대응하는 처리기록에서만 실제 이름을 읽는다.
        if "ai업로드용" in self.path.name.lower(): return
        folders={self.path.parent,ROOT/"결과"}
        for folder in folders:
            for path in sorted(folder.glob("처리기록_*.json"),reverse=True):
                try:
                    log=json.loads(path.read_text(encoding="utf8"))
                    if not isinstance(log,dict) or log.get("결과해시")!=self.sha or log.get("저장파일")!=self.path.name: continue
                    for item in log.get("원안명",[]):
                        sheet,code,row,name=item
                        if not isinstance(name,str) or not ident(name): continue
                        for entry in self.entries.get((sheet,code),[]):
                            if entry.index==row and not entry.summary and not entry.is_detail:
                                entry.recorded_name=name
                    return
                except (OSError,ValueError,TypeError): continue

    def _saved_names(self,plans):
        # 세부행 추가 때문에 이동한 기존 계획행의 주소를 보정한다.
        saved={}
        for (sheet,code),entries in self.entries.items():
            inserts=[p.insert_after for p in plans if p.ready and p.sheet==sheet and p.insert_after]
            for e in entries:
                if e.recorded_name:
                    saved[sheet,code,e.index+sum(r<e.index for r in inserts)]=e.recorded_name
        for p in plans:
            if p.ready and p.doc.kind==ORIG and not p.insert_after:
                name=project_name(p.doc.title)
                if name: saved[p.sheet,p.doc.code.upper(),p.row]=name
        return [[*key,name] for key,name in saved.items()]

    def _index(self,ws,c):
        name=ws.title
        limit=ws.max_row
        if limit and limit>50000:
            # 김해의 높이만 지정된 빈 행을 제외한다. 뒤쪽 실제 셀이 있으면 범위를 잘라 읽지 않는다.
            with zipfile.ZipFile(io.BytesIO(self.raw)) as z:
                data=z.read(self.sheetparts[name])
            ids=re.findall(rb'<c\b[^>]*\br="[A-Z]+(\d+)"',data)
            limit=max(map(int,ids),default=0)
            if not limit or limit>50000 or len(ids)!=len(re.findall(rb'<c\b',data)):
                self.invalid[name]="실제 데이터 범위를 확인하세요";return
            del data
        rows=iter(ws.iter_rows(max_col=21,max_row=limit))
        self.layouts[name]=c
        if not limit or limit<17:
            self.invalid[name]="대장 제목 행 누락";return
        group=None
        for i,line in enumerate(rows,1):
            if i==16 and short(line[10].value)=="투자코드":
                c=self.layouts[name]=layout27(name,short(line[17].value)=="완료보고")
            if i==16 and limit<c.header+1:
                self.invalid[name]="대장 제목 행 누락";return
            if i<c.header: continue
            vals={get_column_letter(j):cell.value for j,cell in enumerate(line,1)}
            if i==c.header and c.header==16:
                expected={"B":"투자명","K":"투자코드","L":"계획","O":"품의",c.start:"투자일정"}
                if c.done: expected[c.done]="완료보고"
            elif i==c.header:
                expected={c.done:"완료보고",c.start:"투자일정",("H" if name=="본부이관" else c.key):"투자코드"}
                if name!="경산": expected[c.capital]="품의금액"
            elif i==c.header+1:
                expected={c.capital:"자본적",c.revenue:"수익적",c.start:("시작" if (name=="본부이관" or c.header==16) and short(vals[c.start])=="시작" else "품의"),c.finish:"완료"}
            else: expected={}
            if expected:
                if any(short(vals[col])!=label for col,label in expected.items()):
                    self.invalid[name]=f"{i}행 열 제목이 서식과 다릅니다"; return
                continue
            match=CODE.fullmatch(clean(vals[c.key]).upper())
            title=clean(vals[c.title])
            if c.header==16 and name=="본부이관" and not title: title=clean(vals["C"])
            if match:
                account,key=match.groups()
                if self.routes.get(key[1])!=name:
                    group=None; continue
                group=self.entries.setdefault((name,key),[])
                head=i
                acct=account or (clean(vals["I"]) if name=="본부이관" and c.header!=16 else "")
            elif group is not None:
                # 조합코드가 비어 있는 자식행만 따라간다. 다음 예산행과 소계는 경계다.
                if (clean(vals[c.key]) or any(vals[j] is not None for j in (("L","M","N") if c.header==16 else ("I","J","K") if name=="경산" else ("K","L","M")))
                    or re.search(r"^(?:소계|합계|총계|계$|[□■])",short(title))
                    or not (re.search(r"^[└ㄴ↳┗]",title) or any(vals[j] is not None for j in c.columns()))):
                    group=None; continue
                if not group[-1].title.startswith("└") and not any(group[-1].values[q] for q in c.columns()):
                    group[-1].summary=True
            else: continue
            for col in (c.start,c.finish):
                if line[ord(col)-65].is_date or re.search(r"(?:m.*d|d.*m)",line[ord(col)-65].number_format or "",re.I):
                    self.date_cells.add((name,col+str(i)))
            if group and title.startswith("└") and not group[-1].title.startswith("└") and not any(group[-1].values[q] for q in c.columns()):
                group[-1].summary=True
            group.append(Entry(i,head,title,acct,vals))

    def _confirmation_file(self,d):
        return self.confirm_dir/("기입력_"+digest(d.docid.encode("utf8"))+".json")

    def _confirmation(self,d,entry):
        if d.kind!=ORIG: raise ValueError("원안품의만 기입력으로 표시할 수 있습니다.")
        sheet,amount,approved=d.validate(self.routes)
        c=self.layouts[sheet]
        col=c.capital if d.account=="955701" else c.revenue
        if entry.summary or number(entry.values[col])!=amount:
            raise ValueError("기존 행의 계정과 금액이 품의와 일치해야 합니다.")
        # 행 번호를 식별값으로 쓰지 않는다. 다른 건 삽입으로 위치가 이동할 수 있다.
        return {"문서":digest(d.docid.encode("utf8")),"시트":sheet,"코드":d.code.upper(),
                "계정":d.account,"금액":format(amount.normalize(),"f"),"승인일":str(approved),
                "품의명":ident(d.title),"계획명":ident(entry.title),
                "기존일":str(day(entry.values[c.start]))}

    def _confirmed_row(self,d,entries,binding):
        matches=[]
        for entry in entries:
            try: now=self._confirmation(d,entry)
            except ValueError: continue
            if now==binding or (isinstance(binding,dict) and now["기존일"]==now["승인일"]
                                 and now==dict(binding,기존일=now["기존일"])):
                matches.append(entry)
        if len(matches)!=1:
            raise ValueError("기입력 확인 기록과 현재 대장·품의 대조 필요")
        return matches[0]

    def confirm_existing(self,d,row):
        if digest(self.path.read_bytes())!=self.sha:
            raise ValueError("대장이 변경되었습니다. 다시 불러오세요.")
        sheet,_,_=d.validate(self.routes)
        entries=self.entries.get((sheet,d.code.upper()),[])
        selected=next((e for e in entries if e.index==row and not e.summary),None)
        if selected is None: raise ValueError("같은 코드의 기존 행을 선택하세요.")
        binding=self._confirmation(d,selected)
        self._confirmed_row(d,entries,binding)
        self.confirm_dir.mkdir(exist_ok=True,parents=True)
        path=self._confirmation_file(d)
        try:
            with path.open("x",encoding="utf8") as f:
                json.dump(binding,f,ensure_ascii=False,indent=2)
        except FileExistsError:
            if json.loads(path.read_text(encoding="utf8"))!=binding:
                raise ValueError("이 문서에 다른 기입력 확인 기록이 있습니다.")

    def _check_completion(self,d):
        # 완료보고의 선택 항목인 원안 금액에만 판독 경고가 있는 경우.
        # 수집값을 수정하지 않고, 동일한 원안이 한 행으로 확정될 때만 집행액을 쓴다.
        if (d.kind!=DONE or d.issue!="품의금액(천원) 확인" or d.approval or not d.executed
                or not d.original_date or d.row or d.account not in ACCOUNTS or d.partial()):
            return d
        code=d.code.upper()
        sheet=self.routes.get(code[1:2])
        c=self.layouts.get(sheet)
        name=ident(project_name(d.title))
        if not name or not c or not c.done or sheet in self.invalid:return d
        matches=[r for r in self.entries.get((sheet,code),[])
                 if not r.summary and ident(r.actual_name)==name]
        if len(matches)!=1:return d
        v=matches[0].values
        col,other=(c.capital,c.revenue) if d.account=="955701" else (c.revenue,c.capital)
        try:
            if day(v[c.start])!=day(d.original_date) or number(v[col])<=0 or v[other] not in (None,0):return d
        except ValueError:return d
        checked=copy.copy(d)
        checked.issue=""
        return checked

    def _new_code_position(self,sheet,key):
        matches={item for item in self.code_ranges if item[1]<=key<=item[2] and item[1][:2]==key[:2]}
        if len(matches)!=1:
            raise ValueError("신규 원안 · 코드부여 기준표에서 배정 구간 확인 필요")
        parent,first,last=matches.pop()
        parents=self.entries.get((sheet,parent),[])
        if len({e.head for e in parents})!=1:
            raise ValueError("신규 원안 · 모코드 행 확인 필요")
        parent_row=parents[0].head
        next_parent=min((e.head for parent_code,_,_ in self.code_ranges
                         for e in self.entries.get((sheet,parent_code),[]) if e.head>parent_row),
                        default=float("inf"))
        peers=sorted((code,entries) for (tab,code),entries in self.entries.items()
                     if tab==sheet and first<=code<=last and code!=key)
        if not peers or any(es[0].head<=parent_row or es[-1].index>=next_parent or
                            len({e.head for e in es})!=1 for _,es in peers):
            raise ValueError("신규 원안 · 배정 구간의 세부 행 확인 필요")
        first_peer=peers[0][1][0]
        preceding=[es for code,es in peers if code<key]
        sibling=preceding[-1][0] if preceding else first_peer
        if [es[0].head for _,es in peers]!=sorted(es[0].head for _,es in peers):
            raise ValueError("신규 원안 · 배정 구간의 코드 순서 확인 필요")
        if not sibling.title.startswith(("└","┗","↳","ㄴ")):
            raise ValueError("신규 원안 · 삽입할 세부 행 서식 확인 필요")
        row=preceding[-1][-1].index if preceding else first_peer.head-1
        return row,parent

    def plan(self,d):
        p=Plan(d)
        if d.partial(): p.status="제외"; p.note="부분완료보고"; return p
        try:
            key=d.code.upper()
            if re.fullmatch("[A-Z]{2}[0-9]{3}",key): p.sheet=self.routes.get(key[1],"")
            year=investment_year(key)
            if self.require_matching_year and year and self.year and year!=self.year:
                raise ValueError(f"대장 연도 불일치 · {year}년 투자 / {self.year}년 대장")
            choices=self.entries.get((p.sheet,key),[])
            p.candidates=[r for r in choices if not r.summary]
            d=self._check_completion(d)
            issues=[d.issue] if d.issue else []
            if p.sheet:
                if p.sheet in self.invalid: issues.append(self.invalid[p.sheet])
                elif not choices and (d.kind!=ORIG or (self.year and year!=self.year) or
                        not any(first<=key<=last and first[:2]==key[:2] for _,first,last in self.code_ranges)):
                    issues.append("선택 대장에 코드 없음")
                elif d.kind==DONE and not self.layouts[p.sheet].done:
                    issues.append("완료보고 금액 열 없음 · 금액과 완료일 보류")
            if issues:
                # 미수집된 분할 원안에 기존 세부 행을 기록 대상으로 표시하지 않는다.
                if len(p.candidates)==1 and not (d.kind==ORIG and not d.approval):
                    p.row=p.candidates[0].index
                raise ValueError(" · ".join(issues))
            p.sheet,amount,date=d.validate(self.routes)
            c=self.layouts[p.sheet]
            if not choices and d.kind==ORIG:
                name=project_name(d.title)
                if not ident(name) or len(name)>255 or any(ord(ch)<32 for ch in name):
                    raise ValueError("신규 원안의 투자명 확인 필요")
                p.insert_after,parent=self._new_code_position(p.sheet,key)
                p.row=p.insert_after+1
                p.new_name=inserted_investment_name(p.sheet,name)
                p.new_code=True
                ac=c.capital if d.account=="955701" else c.revenue
                p.changes={ac+str(p.row):amount,c.start+str(p.row):date}
                p.status="기록 예정"
                p.note=f"신규 투자코드 · {parent} 배정 구간에 행 삽입"
                return p
            if not p.candidates: raise ValueError("기록 가능한 행 없음")
            if d.kind==ORIG:
                path=self._confirmation_file(d)
                try: binding=json.loads(path.read_text(encoding="utf8"))
                except FileNotFoundError: pass
                except (OSError,ValueError): raise ValueError("기입력 확인 기록을 읽을 수 없습니다.")
                else:
                    entry=self._confirmed_row(d,p.candidates,binding)
                    p.row=entry.index;p.status="기입력"
                    existing=day(entry.values[c.start])
                    p.note="사용자 확인 · 기존 행 유지"
                    if existing!=date: p.note=f"기입력 · 대장 {existing} / 승인 {date} · 날짜 유지"
                    return p
            name=project_name(d.title)
            wanted=ident(name)
            named=[e for e in p.candidates if wanted and ident(e.actual_name)==wanted]
            if d.kind==ORIG and d.row<=0:
                if d.row==0 and len(named)>1:
                    raise ValueError("같은 투자명이 여러 행에 있음 · 세부 행 선택 필요")
                already=[]; same_amount=[]
                ac=c.capital if d.account=="955701" else c.revenue
                for e in p.candidates:
                    try:
                        if number(e.values[ac])==amount:
                            existing=day(e.values[c.start])
                            if existing==date: already.append(e)
                            same_amount.append((e.index,existing))
                    except ValueError: pass
                if d.row==0 and named:
                    match=named[0]
                    p.row=match.index
                    if match in already:
                        p.status="동일";p.note="투자명·승인일·금액 일치";return p
                    if any(match.values[j] is not None for j in c.columns()):
                        raise ValueError("같은 투자명 · 기존 실적과 차이 확인")
                if d.row==0 and not wanted and already:
                    if len(already)==1 and len(choices)==1:
                        p.row=already[0].index;p.status="동일";p.note="투자명 미확인 · 승인일과 금액 일치";return p
                    raise ValueError("분할 건의 투자명 확인 필요")
                if d.row==0 and wanted and not named:
                    # 계획명만 있는 수기 입력행은 품의명이 달라도 별도 투자로 확정할 수 없다.
                    manual=[]
                    for e in p.candidates:
                        if e.is_detail and ident(e.actual_name): continue
                        try:
                            if number(e.values[ac])==amount: manual.append(e)
                        except ValueError: continue
                    if manual:
                        if len(manual)==1:p.row=manual[0].index
                        raise ValueError("계획명과 품의명 다름 · 같은 금액의 기입력 여부 확인")
                split=len(choices)>1 or any(choices[0].values[j] is not None for j in c.columns()) or choices[0].title.startswith("└")
                if (split and not named) or d.row==-1:
                    if not wanted: raise ValueError("분할 건의 제목 확인 필요 · <원안품의>_분류_사업장_투자명")
                    if len(name)>255 or any(ord(ch)<32 for ch in name):raise ValueError("투자명 확인 필요")
                    if any(choices[i+1].index!=e.index+1 for i,e in enumerate(choices[:-1])):
                        raise ValueError("코드가 떨어진 여러 구간에 있어 자동 삽입 보류")
                    p.insert_after=choices[-1].index; p.row=p.insert_after+1
                    p.new_name=inserted_investment_name(p.sheet,name)
                    ac=c.capital if d.account=="955701" else c.revenue
                    p.changes={ac+str(p.row):amount,c.start+str(p.row):date}
                    p.status="기록 예정"
                    p.note=("직접 지정 · 분할 행 삽입" if d.row==-1 else "투자명 다름 · 분할 행 삽입")
                    if same_amount:
                        at,prev=same_amount[-1]
                        p.note+=f" · 같은 금액 {at}행({prev})"
                    return p
            if d.row:
                possible=[r for r in p.candidates if r.index==d.row]
                if not possible: raise ValueError("해당 코드의 세부 행을 선택하세요")
            elif d.kind==DONE and len(p.candidates)==1:
                if p.candidates[0].recorded_name and wanted and not named:
                    raise ValueError("저장한 원안과 투자명이 다름 · 별도 투자 건 확인")
                possible=p.candidates
            elif len(choices)>1:
                possible=self._narrow(d,c,p.candidates)
            else:
                possible=p.candidates
            if len(possible)!=1: raise ValueError("동일 코드의 여러 건 · 세부 행 선택 필요")
            entry=possible[0]; p.row=entry.index
            v=entry.values
            if d.kind==ORIG:
                ac=c.capital if d.account=="955701" else c.revenue
                other=c.revenue if ac==c.capital else c.capital
                if v[other] is not None and v[other]!=0: raise ValueError("반대 계정 실적 존재")
                target={ac:amount,c.start:date}
                if v[c.finish] is not None and day(v[c.finish])<date: raise ValueError("기존 완료일보다 늦은 품의일")
            else:
                target={c.done:amount,c.finish:date}
                if v[c.start] is not None and day(v[c.start])>date: raise ValueError("기존 품의일보다 이른 완료일")
            for col,value in target.items():
                ref=col+str(p.row)
                if v[col] is None:
                    if isinstance(value,dt.date) and (p.sheet,ref) not in self.date_cells:
                        raise ValueError(f"{ref}에 날짜 형식 없음")
                    p.changes[ref]=value
                elif clean(v[col]).startswith("="): raise ValueError(f"{ref} 수식 보호")
                elif (day(v[col]) if isinstance(value,dt.date) else number(v[col]))!=value:
                    raise ValueError(f"{ref} 기존 값 {v[col]}과 다름 · 덮어쓰기 금지")
            if not p.changes: p.status="동일"; p.note="이미 같은 값이 있음"; return p
            p.status="기록 예정"
            p.note=("직접 지정" if d.row else "코드·투자명 일치" if named else "코드 일치" if len(p.candidates)==1 else "원안 정보 일치")
            if d.kind==ORIG and entry.account in ACCOUNTS and d.account!=entry.account:
                p.note+=" · 계획 계정과 달라 품의 계정 적용"
            if d is not p.doc: p.note+=" · 원안일·계정 일치, 품의금액 판독 보류"
            if d.manual: p.note+=" · 수동 확인"
            if d.captured.get("execution_source")=="screen": p.note+=" · 화면 확인 금액과 표지 총금액 일치"
            if (p.sheet=="본부이관" or c.header==16) and d.kind==ORIG: p.note+=" · 투자일정 시작"
        except ValueError as exc:
            p.note=str(exc); p.changes.clear()
        return p

    def _narrow(self,d,c,entries):
        # 투자명이 있는 경우 다른 이름의 건으로 넘어가지 않는다.
        wanted=ident(project_name(d.title))
        if wanted:
            matches=[e for e in entries if ident(e.actual_name)==wanted]
            if not matches:
                if d.kind==DONE and (d.original_date or d.approval):
                    matches=[e for e in entries if not e.recorded_name]
                else:
                    raise ValueError("같은 코드에 일치하는 투자명 없음 · 원안 확인")
        else:
            detail=ident(d.content)
            matches=[e for e in entries if detail and ident(e.actual_name)==detail]
            if not detail and d.kind==DONE and d.original_date and d.approval:
                matches=entries
        if d.kind!=DONE:
            if len(matches)>1 and (wanted or ident(d.content)):
                raise ValueError("같은 투자명이 여러 행에 있음 · 세부 행 선택 필요")
            return matches
        def consistent(e):
            v=e.values
            try:
                if d.original_date and day(v[c.start])!=day(d.original_date): return False
                if d.approval:
                    amounts=[number(v[k]) for k in (c.capital,c.revenue) if v[k] is not None]
                    if not amounts or sum(amounts)!=number(d.approval): return False
            except ValueError: return False
            return True
        checked=[e for e in matches if consistent(e)]
        if matches and (wanted or ident(d.content)) and not checked:
            raise ValueError("투자명 일치 · 원안 승인일 또는 품의금액 불일치")
        return checked

    def preview(self,docs):
        plans=[self.plan(d) for d in docs]
        seen={}
        def block(p,msg):
            p.status="확인"; p.note=msg; p.changes.clear(); p.insert_after=0; p.link=""
        for p in plans:
            if p.doc.docid and p.status!="제외": seen.setdefault(p.doc.docid,[]).append(p)
        for same in seen.values():
            if len(same)>1:
                if any(p.doc!=same[0].doc for p in same[1:]):
                    for p in same: block(p,"동일 문서 ID의 내용 충돌")
                else:
                    for p in same[1:]:
                        block(p,"동일 문서 ID 제외");p.status="중복"
        # 같은 배치에 같은 코드의 원안이 여러 개면 첫 건 이후는 별도의 세부 행이다.
        grouped={}
        for p in plans:
            if p.ready and p.doc.kind==ORIG:
                grouped.setdefault((p.sheet,p.doc.code.upper()),[]).append(p)
        for group in grouped.values():
            if len(group)<2: continue
            names=[ident(project_name(p.doc.title)) for p in group]
            if not all(names) or len(set(names))!=len(names):
                for p in group: block(p,"같은 코드의 신규 건 제목 중복 또는 미확인")
                continue
            if all(p.new_code for p in group):
                for p in sorted(group,key=lambda p:p.doc.validate(self.routes)[2])[1:]:
                    p.new_code=False
                    p.note="신규 투자코드의 분할 행 추가"
                continue
            for p in group:
                if not p.insert_after:
                    if any(e.index==p.row and ident(e.actual_name)==ident(project_name(p.doc.title)) for e in p.candidates):
                        continue
                    if p.doc.row:
                        block(p,"신규 분할 건의 행 직접 지정 해제 필요");continue
                    force=copy.copy(p.doc);force.row=-1
                    extra=self.plan(force)
                    p.row,p.changes,p.insert_after,p.new_name=extra.row,extra.changes,extra.insert_after,extra.new_name
                    p.note,p.status=extra.note,extra.status

        # 신규 세부 건과 그 완료보고가 한 번에 들어오면 새로 만들어질 같은 행에 결합한다.
        for p in plans:
            if p.doc.kind!=DONE or p.doc.row or p.status in ("중복","동일","제외") or p.note.startswith("동일 문서"): continue
            try: sheet,amount,stamp=p.doc.validate(self.routes)
            except ValueError: continue
            title=ident(project_name(p.doc.title))
            matches=[a for a in grouped.get((sheet,p.doc.code.upper()),[]) if a.ready and a.insert_after
                     and title and title==ident(project_name(a.doc.title))]
            if len(matches)!=1: continue
            q=matches[0]
            if any(ident(e.actual_name)==title for e in p.candidates):
                block(p,"기존과 신규 세부 건이 모두 일치합니다"); continue
            c=self.layouts[sheet]
            if not c.done: continue
            p.link=q.doc.docid;p.row=q.row
            p.changes={c.done+str(p.row):amount,c.finish+str(p.row):stamp}
            p.status="기록 예정";p.note="같은 배치의 신규 세부 건과 연결"

        writes={}
        for p in plans:
            if p.ready:
                addr=p.doc.docid if p.insert_after else (p.link or p.row)
                writes.setdefault((p.sheet,addr),[]).append(p)
        for active in writes.values():
            if len(active)<=1: continue
            if len(set(p.doc.kind for p in active))<len(active):
                for p in active: block(p,"동일 행에 같은 종류의 문서 여러 건")
            else:
                orig=next(p for p in active if p.doc.kind==ORIG)
                done=next(p for p in active if p.doc.kind==DONE)
                a=orig.doc.validate(self.routes); b=self._check_completion(done.doc).validate(self.routes)
                title_a=ident(project_name(orig.doc.title))
                title_b=ident(project_name(done.doc.title))
                if title_a and title_b and title_a!=title_b:
                    for p in active: block(p,"원안과 완료보고 투자명 불일치")
                elif a[2]>b[2] or (done.doc.original_date and day(done.doc.original_date)!=a[2]) or (done.doc.approval and number(done.doc.approval)!=a[1]):
                    for p in active: block(p,"원안과 완료의 품의일 또는 품의금액 불일치")
        for sheet in set(p.sheet for p in plans if p.ready):
            active=[p for p in plans if p.ready and p.sheet==sheet]
            inserts=sorted([p for p in active if p.insert_after],
                           key=lambda x:(x.insert_after,x.doc.code.upper(),x.doc.validate(self.routes)[2]))
            newrows={p.doc.docid:p.insert_after+i for i,p in enumerate(inserts,1)}
            for p in active:
                if p.insert_after: p.row=newrows[p.doc.docid]
                elif p.link: p.row=newrows[p.link]
                else: p.row+=sum(a.insert_after<p.row for a in inserts)
                p.changes={k[0]+str(p.row):v for k,v in p.changes.items()}
        return plans

    def build(self,plans):
        if any(p.ready and p.insert_after for p in plans):
            from excel_rows import build_with_inserts
            return build_with_inserts(self,plans)
        # 원본의 수식·서식·그림·병합·다른 시트는 재생성하지 않는다.
        changes={}
        for p in plans:
            if not p.ready: continue
            c=self.layouts[p.sheet]
            if self.routes.get(p.doc.code.upper()[1:2])!=p.sheet: raise ValueError("허용되지 않은 시트")
            for ref,value in p.changes.items():
                if ref[0] not in c.columns() or ref[1:]!=str(p.row): raise ValueError("허용되지 않은 열 또는 행")
                group=changes.setdefault(self.sheetparts[p.sheet],{})
                if ref in group: raise ValueError("입력 주소 중복")
                group[ref]=value
        if not changes: raise ValueError("입력 가능한 문서가 없습니다.")
        output=io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(self.raw)) as src,zipfile.ZipFile(output,"w") as dst:
            dst.comment=src.comment
            for item in src.infolist():
                data=src.read(item)
                if item.filename in changes:
                    data=self._patch(data,changes[item.filename])
                elif item.filename=="xl/workbook.xml":
                    # 폼의 SUM 캐시가 지난 값으로 열리지 않도록 Excel에 재계산을 요청한다.
                    def calc(m):
                        attrs=re.sub(rb'\s+(?:calcId|fullCalcOnLoad)="[^"]*"',b'',m[1])
                        return b'<calcPr calcId="0" fullCalcOnLoad="1"'+attrs+b'>'
                    data,n=re.subn(rb'<calcPr\b([^>]*)>',calc,data)
                    if n!=1:raise ValueError("엑셀 계산 설정을 확인하세요.")
                dst.writestr(copy.copy(item),data)
        saved=output.getvalue()
        with zipfile.ZipFile(io.BytesIO(saved)) as target:
            if target.testzip() is not None: raise IOError("저장 파일 검사 실패")
        wb=load_workbook(io.BytesIO(saved),read_only=True,data_only=False,keep_links=False)
        try:
            for sheet,part in self.sheetparts.items():
                if part not in changes: continue
                expected=changes[part].copy()
                for line in wb[sheet].iter_rows(max_col=20,max_row=max(int(k[1:]) for k in expected)):
                    for c in line:
                        address=getattr(c,"coordinate",None)
                        if address not in expected: continue
                        v=expected.pop(address)
                        if (day(c.value) if isinstance(v,dt.date) else number(c.value))!=v: raise IOError("기록값 재검증 실패 "+address)
                if expected: raise IOError("저장 셀이 누락되었습니다.")
        finally: wb.close()
        return saved

    def _patch(self,xml,items):
        # 구조 검사에는 sheetData 밖의 보호 설정과 병합 정보만 필요하다.
        def structure(data):
            if b"<sheetData>" in data and b"</sheetData>" in data:
                data=data[:data.index(b"<sheetData>")]+data[data.index(b"</sheetData>")+12:]
            return ET.fromstring(data)
        tree=structure(xml)
        if tree.find('{*}sheetProtection') is not None: raise ValueError("시트 보호 상태 확인 필요")
        if tree.find('{*}mergeCells') is not None:
            from openpyxl.worksheet.cell_range import CellRange
            for m in tree.find('{*}mergeCells'):
                area=CellRange(m.attrib['ref'])
                if any(k in area for k in items): raise ValueError("입력 셀이 병합되어 있습니다.")
        seen=set()
        def change(m):
            ref=m[1].decode()
            if ref not in items: return m[0]
            if ref in seen or not m[0].endswith(b"/>") or re.search(rb'\bt="(?!n"|inlineStr")',m[0]):
                raise ValueError(ref+"의 기존 데이터 또는 수식 보호")
            v=items[ref]
            s=str(int(to_excel(v,self.epoch))) if isinstance(v,dt.date) else format(v,'f')
            opening=m[0][:-2].replace(b' t="inlineStr"',b'')
            seen.add(ref)
            return opening+b"><v>"+s.encode("ascii")+b"</v></c>"
        patched=re.sub(rb'<c\b(?=[^>]*\br="([A-Z]+[0-9]+)")[^>]*>',change,xml)
        if seen!=set(items): raise ValueError("서식이 없는 입력 셀 "+", ".join(set(items)-seen))
        structure(patched)
        return patched

    def save(self,plans,replace=False,folder=None):
        fresh=self.preview([copy.copy(p.doc) for p in plans])
        if [(p.status,p.row,p.sheet,p.changes,p.insert_after,p.new_name,p.new_code) for p in fresh]!=[(p.status,p.row,p.sheet,p.changes,p.insert_after,p.new_name,p.new_code) for p in plans]:
            raise ValueError("기록 계획이 변경되었습니다. 다시 검토하세요.")
        def unchanged():
            if replace and (self.path==SAMPLE.resolve() or "ai업로드용" in self.path.name.lower()): raise ValueError("업로드용 원본은 사본만 허용됩니다.")
            if replace and self.path.with_name("~$"+self.path.name).exists():
                raise ValueError("선택한 파일을 Excel에서 닫은 후 다시 시도하세요.")
            if digest(self.path.read_bytes())!=self.sha:
                raise ValueError("검토 중 대장이 변경되었습니다. 다시 불러오세요.")
        unchanged()
        payload=self.build(fresh)
        now=dt.datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        store=Path(folder or ROOT/"결과"); store.mkdir(parents=True,exist_ok=True)
        backup=None
        if replace:
            target=self.path
            backups=target.parent/"투자품의_백업"
            backups.mkdir(exist_ok=True)
            backup=backups/(target.stem+"_"+now+".xlsx")
        else: target=store/("실적반영_"+now+".xlsx")
        audit=store/("처리기록_"+now+".json")
        log={"시간":now,"원본해시":self.sha,"결과해시":digest(payload),"저장파일":target.name,
             "백업":backup.name if backup else None,"원안명":self._saved_names(fresh),
             "문서":[{"ID":p.doc.docid,"구분":p.doc.kind,"코드":p.doc.code,"시트":p.sheet,"행":p.row,
                  "상태":p.status,"셀":p.changes,"추가투자명":p.new_name,"판정":p.note} for p in fresh]}
        with tempfile.NamedTemporaryFile(dir=target.parent,suffix=".tmp",delete=False) as f:
            tmp=Path(f.name)
            f.write(payload); f.flush(); os.fsync(f.fileno())
        try:
            if digest(tmp.read_bytes())!=log["결과해시"]: raise IOError("저장 파일 무결성 검사 실패")
            unchanged()
            if backup:
                with backup.open("xb") as f: f.write(self.raw)
                if digest(backup.read_bytes())!=self.sha: raise IOError("백업 확인 실패")
            pending=audit.with_suffix(".pending")
            with pending.open("x",encoding="utf-8") as f: json.dump(log,f,ensure_ascii=False,indent=2,default=str)
            unchanged()
            if not replace and target.exists(): raise FileExistsError(target)
            os.replace(tmp,target)
            if digest(target.read_bytes())!=log["결과해시"]: raise IOError("저장 후 해시 불일치 · 다시 실행하기 전에 결과와 백업을 확인하세요.")
            try: os.replace(pending,audit)
            except OSError: audit=pending
            return target,audit,backup
        finally:
            if tmp.exists(): tmp.unlink()
