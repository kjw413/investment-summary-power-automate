"""설치 폴더를 반영한 PAD 작업 텍스트와 로컬 시작 페이지 생성."""
from pathlib import Path
import html, sys, json
from portal_config import load_portal, render_helpers, set_host
root=Path(__file__).resolve().parent
HOST, PORTAL_TITLE = load_portal(root)
pyw=Path(sys.executable).with_name("pythonw.exe")
def lit(s): return "$'''"+str(s).replace("\\","\\\\").replace("%","%%")+"'''"
def var(t): return "$'''"+t+"'''"
def log(s):
    return f"File.WriteText File: LogFile TextToWrite: {s} AppendNewLine: True IfFileExists: File.IfFileExists.Append Encoding: File.FileEncoding.UTF8"
def action(browser,mode,out):
    js='function ExecuteScript() { const mode = "'+mode+'"; %Reader% }'
    return f"WebAutomation.ExecuteJavascript BrowserInstance: {browser} Javascript: {var(js)} Result=> {out}"
def attach(pattern,varname,sec):
    return f"WebAutomation.LaunchChrome.AttachToChromeByUrl TabUrl: {lit(pattern)} AttachTimeout: {sec} BrowserInstance=> {varname}"
def start(extra=''):
    return f"System.RunApplication.RunApplication ApplicationPath: {lit(pyw)} CommandLineArguments: {lit(chr(34)+str(root/'실적검토.pyw')+chr(34)+extra)} WorkingDirectory: {lit(root)} WindowStyle: System.ProcessWindowStyle.Normal ProcessId=> ReviewPid"
def popup_connection(receipt=False,*,compact=False):
    # 본문 수집 전에는 대상 주소와 문서 ID 형식만 검사한다. 진단에는 주소나 ID를 남기지 않는다.
    probe=var('function ExecuteScript() { const mode = "probe"; %ProbeReader% }')
    if receipt:
        probe=var('function ExecuteScript() { const mode = "probe"; const status=(()=>{ %ProbeReader% })(); if(status!=="READY")return status; try { const t=JSON.parse(new TextDecoder().decode(Uint8Array.from(atob("%PermitText%"),x=>x.charCodeAt(0)))).document; const id=[...new URLSearchParams(location.search)].find(([k])=>k.toLowerCase()==="docid");return id[1]===t.id?"READY":"WRONG"; } catch(_){return "NOID"} }')
    def attempt(stage,command):
        connection=command if compact else f"""{command}
ON ERROR
    SET {stage} TO {lit("연결실패")}
END"""
        block=f"""IF PopupState <> {lit("READY")} THEN
    SET {stage} TO {lit("연결됨")}
{pad_indent(connection)}
    IF {stage} = {lit("연결됨")} THEN
        LOOP ProbeTry FROM 1 TO 3 STEP 1
            SET Probe TO {lit("응답없음")}
            WebAutomation.ExecuteJavascript BrowserInstance: Popup Javascript: {probe} Result=> Probe
            ON ERROR
                SET Probe TO {lit("스크립트실패")}
            END
            IF Probe = {lit("READY")} THEN
                SET PopupState TO {lit("READY")}
                EXIT LOOP
            END
            SET {stage} TO {lit("응답없음")}
            IF Probe = {lit("스크립트실패")} THEN
                SET {stage} TO {lit("스크립트실패")}
            END
            IF Probe = {lit("OTHER")} THEN
                SET {stage} TO {lit("다른창")}
                EXIT LOOP
            END
            IF Probe = {lit("OPINION")} THEN
                SET {stage} TO {lit("의견창")}
                EXIT LOOP
            END
            IF Probe = {lit("NOID")} THEN
                SET {stage} TO {lit("문서ID없음")}
            END
            WAIT 1
        END
    END
END"""
        if receipt:
            # 이미 끊긴 연결에는 스크립트를 반복하지 않는다.
            block=block.replace("            IF Probe = "+lit("OTHER"),f"""            IF Probe = {lit("WRONG")} THEN
                SET {stage} TO {lit("다른 문서")}
                EXIT LOOP
            END
            IF Probe = {lit("OTHER")}""")
            marker=f"SET {stage} TO {lit('스크립트실패')}"
            block=block.replace(marker,marker+"\n                EXIT LOOP")
        return block
    front="WebAutomation.LaunchChrome.AttachToForegroundChrome BrowserInstance=> Popup"
    title=f"WebAutomation.LaunchChrome.AttachToChromeByTitle TabTitle: {lit('접수')} AttachTimeout: 6 BrowserInstance=> Popup"
    url=attach("_Conn_Cross.aspx","Popup",15)
    if compact:
        connections=[]
        for method,command in enumerate((front,title,url),1):
            connections.append(f"""IF PopupMethod = {method} THEN
    {command}
    ON ERROR
        SET PopupStatus TO {lit('연결실패')}
    END
END""")
        check=attempt("PopupStatus","\n".join(connections))
        actions=f"""SET ConnectInfo TO {lit('상세 창 연결')}
LOOP PopupMethod FROM 1 TO 3 STEP 1
{pad_indent(check)}
    SET ConnectInfo TO {var('%ConnectInfo% / %PopupMethod% %PopupStatus%')}
    IF PopupState = {lit('READY')} THEN
        EXIT LOOP
    END
END"""
    else:
        actions=f"""{attempt('FrontStatus',front)}
{attempt('TitleStatus',title)}
{attempt('UrlStatus',url)}
SET ConnectInfo TO {var("전경 %FrontStatus% / 제목 %TitleStatus% / 주소 %UrlStatus%")}"""
    load_probe="" if compact else get(lit(root/'연결확인.js'),"ProbeReader")+"\n"
    return f"""{load_probe}SET PopupState TO {lit('MISSING')}
SET FrontStatus TO {lit('창대기')}
SET TitleStatus TO {lit('대기')}
SET UrlStatus TO {lit('대기')}
WAIT (UIAutomation.WaitForWindow.ToOpenByTitleClass Title: {lit("접수*")} Class: {lit("Chrome_WidgetWin_1")} FocusWindow: True) FOR 4
ON ERROR
    SET FrontStatus TO {lit('초점실패')}
END
WAIT 1
{actions}"""
def inbox_action(mode,out,*,remembered=False):
    reader="%InboxReader%"
    if remembered:
        reader='const allowHiddenInbox = "%ReuseInbox%" === "YES"; '+reader
    return action("Portal",mode,out).replace("%Reader%",reader)

def inbox_attach(command,method,*,reuse=None):
    flag="" if reuse is None else f"\n    SET ReuseInbox TO {lit('YES' if reuse else 'NO')}"
    connection=command
    if not reuse:
        connection+=f"""
ON ERROR
    SET Connected TO {lit('NO')}
    SET InitState TO {lit('STOP|'+method+' 연결 실패 · 수신문서함 탭과 확장 확인')}
END"""
    return f"""IF InitState <> {lit('READY')} THEN{flag}
    SET Connected TO {lit('YES')}
{pad_indent(connection)}
    IF Connected = {lit('YES')} THEN
        LOOP InitTry FROM 1 TO 3 STEP 1
            SET InitState TO {lit('')}
            {inbox_action('reset','InitState',remembered=reuse is not None)}
            ON ERROR
                SET InitState TO {lit('STOP|'+method+' 목록 스크립트 실행 오류')}
            END
            IF InitState = {lit('READY')} THEN
                EXIT LOOP
            END
            IF IsEmpty(InitState) THEN
                SET InitState TO {lit('STOP|'+method+' 연결 후 목록 초기화 응답 없음')}
            END
            WAIT 1
        END
    END
END"""

def inbox_read(mode,out,reason,*,remembered=False):
    # 읽기 단계만 재시도한다. 문서 열기와 페이지 이동은 각 한 번만 호출한다.
    return f"""LOOP ReadTry FROM 1 TO 3 STEP 1
    SET {out} TO {lit('')}
    {inbox_action(mode,out,remembered=remembered)}
    ON ERROR
        SET {out} TO {lit('STOP|'+reason+' 스크립트 실행 오류')}
    END
    IF IsEmpty({out}) THEN
        WAIT 1
    ELSE
        EXIT LOOP
    END
END
IF IsEmpty({out}) THEN
    SET {out} TO {lit('STOP|'+reason+' 응답 없음 · 3회 시도')}
END""".replace("\n","\n    ")

def retained_window(mode, browser="Popup"):
    expected='const expectedId="%DocumentId%"; ' if mode=="reuse" else ""
    script=var('function ExecuteScript() { const mode="'+mode+'"; const runId="%SessionName%"; '+expected+'%ProbeReader% }')
    return f"""WebAutomation.ExecuteJavascript BrowserInstance: {browser} Javascript: {script} Result=> WindowState
ON ERROR
    SET WindowState TO {lit('OTHER')}
END"""

def release_windows():
    # 결재가 시작되거나 사용자가 이동한 창은 남겨 둔다.
    return f"""LOOP FOREACH HeldPopup IN HeldWindows
{pad_indent(retained_window("release","HeldPopup"))}
    IF WindowState = {lit("CLOSE")} THEN
        WebAutomation.CloseWebBrowser BrowserInstance: HeldPopup
        ON ERROR
            SET WindowState TO {lit("OTHER")}
        END
    END
END
Variables.CreateNewList List=> HeldWindows"""

def first_page(result,*,remembered=False):
    return f"""SET {result} TO {lit("WAIT")}
LOOP FirstTry FROM 1 TO 10 STEP 1
    {inbox_action('first',result,remembered=remembered)}
    ON ERROR
        SET {result} TO {lit("STOP|수신문서 첫 페이지 연결 실패")}
    END
    IF {result} <> {lit("WAIT")} THEN
        EXIT LOOP
    END
    WAIT 1
END
IF {result} = {lit("WAIT")} THEN
    SET {result} TO {lit("STOP|수신문서 첫 페이지 응답 없음")}
END"""

def flow(solo=False,*,destination=None,finish=None,from_first=False,remember_inbox=False):
    detail=popup_connection(compact=remember_inbox)
    indented=detail.replace("\n","\n    ")
    load_reader="" if from_first else get(lit(root/'수집기.js'),"Reader")+"\n"
    base=f"""SET LogFile TO {destination or lit(root/'수집내역.jsonl')}
{load_reader}{log(lit("BEGIN"))}
"""
    read=f"""LOOP DetailTry FROM 1 TO 10 STEP 1
    {action('Popup','detail','Record')}
    ON ERROR
        SET Record TO {lit("WAIT")}
    END
    IF IsEmpty(Record) THEN
        SET Record TO {lit("WAIT")}
    END
    IF Record <> {lit('WAIT')} THEN
        EXIT LOOP
    END
    WAIT 1
END
IF Record = {lit('WAIT')} THEN
    SET Record TO {var("STOP|상세 연결 성공 · 본문 읽기 시간 초과 · %ConnectInfo%")}
END
{log('Record')}"""
    if solo:
        body=read.replace("\n","\n    ")
        return base+f"""{detail}
IF PopupState = {lit("MISSING")} THEN
    SET Hint TO {var("상세 문서 연결 보류 · %ConnectInfo% · 접수 창의 본문이 보이는 상태에서 한 번만 실행하세요.")}
    {log(var("STOP|%Hint%"))}
    Display.ShowMessageDialog.ShowMessage Title: {lit("상세 문서 연결 진단")} Message: Hint Icon: Display.Icon.Information Buttons: Display.Buttons.OK DefaultButton: Display.DefaultButton.Button1 IsTopMost: True
ELSE
    {body}
    {log(lit("END"))}
    {start()}
END"""
    read_indent=read.replace("\n","\n        ")
    def listing(mode,out):
        return inbox_action(mode,out,remembered=from_first)
    def read_list(mode,out,reason):
        return inbox_read(mode,out,reason,remembered=from_first)
    fallback=False if from_first else None
    front=inbox_attach("WebAutomation.LaunchChrome.AttachToForegroundChrome BrowserInstance=> Portal","전경 탭",reuse=fallback)
    address=inbox_attach(attach(HOST+"/myoffice/ezportal/index_portal.aspx","Portal",10),"포털 주소",reuse=fallback)
    home=""
    reuse=""
    skip_known=""
    close="WebAutomation.CloseWebBrowser BrowserInstance: Popup"
    keep="\n        SET SavedInbox TO Portal" if remember_inbox else ""
    if from_first:
        skip_known=f"""
    IF StartsWith(State, {lit("SEEN|")}, True) THEN
        {log("State")}
        NEXT LOOP
    END"""
        # 검토 전용 수집에서는 기존처럼 즉시 닫는다. 빠른 실행의 동시 보관 수는 제한한다.
        close=pad_indent(f"""SET WindowState TO {lit("OTHER")}
IF StartMode = {lit("AUTO")} THEN
    IF HeldWindows.Count < 20 THEN
{pad_indent(retained_window("retain"),8)}
    END
END
IF WindowState = {lit("KEPT")} THEN
    Variables.AddItemToList Item: Popup List: HeldWindows
ELSE
    WebAutomation.CloseWebBrowser BrowserInstance: Popup
END""",12).lstrip()
        saved=inbox_attach("SET Portal TO SavedInbox","수집 탭",reuse=True)
        reuse=f"""IF RequestIndex <> 0 THEN
{pad_indent(saved)}
END
"""
        home=f"""
IF RequestIndex <> 0 THEN
    IF InitState = {lit('READY')} THEN
        {listing('refresh-inbox','RefreshState')}
        ON ERROR
            SET RefreshState TO {lit('WAIT')}
        END
        IF RefreshState <> {lit('READY')} THEN
            WAIT 2
{pad_indent(read_list('reset','InitState','갱신된 수신문서함 연결').lstrip(),12)}
        END
        IF InitState = {lit('READY')} THEN
{pad_indent(first_page('InitState',remembered=True),12)}
        END
    END
END"""
    load_inbox="" if from_first else get(lit(root/'목록수집.js'),"InboxReader")+"\n"
    steps=base+f"""{load_inbox}SET InitState TO {lit('START')}
WAIT (UIAutomation.WaitForWindow.ToOpenByTitleClass Title: {lit(PORTAL_TITLE+"*")} Class: {lit("Chrome_WidgetWin_1")} FocusWindow: True) FOR 3
ON ERROR
    SET InitState TO {lit('START')}
END
WAIT 1
{reuse}{front}
{address}{home}
LOOP Counter FROM 1 TO 400 STEP 1
    IF InitState <> {lit('READY')} THEN
        IF StartsWith(InitState, {lit("STOP|")}, True) THEN
            {log("InitState")}
        ELSE
            {log(lit('STOP|목록 초기화 응답 형식 확인 필요'))}
        END
        EXIT LOOP
    END
    {read_list('prepare','State','도착 목록 읽기')}
    IF State = {lit('DONE')} THEN
        {log(lit("END"))}{keep}
        EXIT LOOP
    END
    IF StartsWith(State, {lit('STOP|')}, True) THEN
        {log("State")}
        EXIT LOOP
    END
    IF State = {lit('NEXT')} THEN
        {listing('advance','PageState')}
        ON ERROR
            SET PageState TO {lit('STOP|다음 페이지 이동 응답 없음')}
        END
        IF StartsWith(PageState, {lit('STOP|')}, True) THEN
            {log('PageState')}
            EXIT LOOP
        END
        WAIT 1
        NEXT LOOP
    END
    IF State = {lit('WAIT')} THEN
        WAIT 1
        NEXT LOOP
    END
    IF State = {lit('SKIP')} THEN
        {log(lit('PARTIAL'))}
        NEXT LOOP
    END{skip_known}
    {read_list('arrival','ArrivalDate','도착일 읽기')}
    IF StartsWith(ArrivalDate, {lit('STOP|')}, True) THEN
        {log('ArrivalDate')}
        EXIT LOOP
    END
    {listing('open','OpenState')}
    ON ERROR
        SET OpenState TO {lit('응답없음')}
    END
    IF StartsWith(OpenState, {lit('STOP|')}, True) THEN
        {log("OpenState")}
        EXIT LOOP
    END
    {indented}
    IF PopupState = {lit("MISSING")} THEN
        {log(var("STOP|목록 판독 성공 · 상세 연결 보류 · %ConnectInfo%"))}
        EXIT LOOP
    END
    LOOP TitleTry FROM 1 TO 10 STEP 1
        {action('Popup','title','ActualTitle')}
        ON ERROR
            SET ActualTitle TO {lit("WAIT")}
        END
        IF ActualTitle = State THEN
            EXIT LOOP
        END
        WAIT 1
    END
    IF ActualTitle = State THEN
        {log(var("DATE|%ArrivalDate%"))}
        {read_indent}
        IF StartsWith(Record, {lit('{')}, True) THEN
            {close}
        ELSE
            {log(lit('STOP|상세 문서 수집 실패'))}
            EXIT LOOP
        END
    ELSE
        {log(lit("STOP|목록과 상세 제목 불일치 또는 팝업 확인 필요"))}
        EXIT LOOP
    END
END
{start() if finish is None else finish}"""
    if from_first:
        return steps.replace('const mode = "prepare";','const mode = "prepare"; const inboxHistory="%InboxHistory%";')
    return steps.replace("    "+indented,"    WAIT 1\n    "+indented)
def attach_to_inbox_by_title():
    return (f"WebAutomation.LaunchChrome.AttachToChromeByTitle "
            f"TabTitle: {lit(PORTAL_TITLE)} AttachTimeout: 5 BrowserInstance=> Portal")

def attach_to_inbox_by_url():
    return attach(HOST+"/myoffice/ezportal/index_portal.aspx","Portal",8)

INBOX_FRONT="WebAutomation.LaunchChrome.AttachToForegroundChrome BrowserInstance=> Portal"

def portal_connection(result):
    """수집에서 저장한 탭 또는 기존 Chrome 연결 방식으로 인스턴스를 선택한다."""
    choices=[f"""SET ReuseInbox TO {lit('NO')}
IF PortalMethod = 1 THEN
    IF RunKind <> {lit('AUTO')} THEN
        NEXT LOOP
    END
    SET ReuseInbox TO {lit('YES')}
    SET Portal TO SavedInbox
END"""]
    for index,command in enumerate((INBOX_FRONT,attach_to_inbox_by_title(),attach_to_inbox_by_url()),2):
        choices.append(f"""IF PortalMethod = {index} THEN
    {command}
    ON ERROR
        SET {result} TO {lit('연결실패')}
    END
END""")
    return "\n".join(choices)

def receipt_attach(command, label, result):
    # 숨은 탭에서 목록을 읽으려면 이 실행에서 수집을 마친 인스턴스가 필요하다.
    integrated=command is None
    match=inbox_action('locate','TargetState',remembered=integrated).replace('%InboxReader%', 'const permit = "%PermitText%"; %InboxReader%')
    if integrated:
        match=match.replace('const mode = "locate";','const mode = "locate"; const autoSearch = "%RunKind%" === "AUTO";')
    locate=f"""LOOP FindTry FROM 1 TO 9 STEP 1
    {match}
    ON ERROR
        SET TargetState TO {lit("READFAIL")}
    END
    IF TargetState <> {lit("WAIT")} THEN
        EXIT LOOP
    END
    WAIT 1
END"""
    if integrated:
        locate=f"""IF RunKind = {lit("AUTO")} THEN
{pad_indent(first_page("TargetState",remembered=True))}
    IF TargetState = {lit("READY")} THEN
        LOOP FindPage FROM 1 TO 400 STEP 1
{pad_indent(locate,12)}
            IF TargetState <> {lit("NEXT")} THEN
                EXIT LOOP
            END
            {inbox_action('advance','TargetState',remembered=True)}
            ON ERROR
                SET TargetState TO {lit("STOP|다음 페이지 이동 실패")}
            END
            IF TargetState <> {lit("WAIT")} THEN
                EXIT LOOP
            END
            WAIT 1
        END
    END
ELSE
{pad_indent(locate)}
END"""
    visible_check='document.visibilityState==="hidden"'
    if integrated:
        visible_check+=' && "%ReuseInbox%"!=="YES"'
    js=var('function ExecuteScript() { try { '
           f'if(location.hostname!=="{HOST}" || !["https:","http:"].includes(location.protocol) || '
           'location.pathname.toLowerCase()!=="/myoffice/ezportal/index_portal.aspx")return "다른탭"; '
           f'if({visible_check})return "숨은탭"; '
           'if(document.readyState==="loading"||!document.documentElement)return "로딩중"; '
           'document.documentElement.setAttribute("data-pad-invest-scan",JSON.stringify({seen:[],pages:[],scanned:0})); '
           'return "READY"; } catch(e){return "초기화실패";} }')
    connection=portal_connection(result) if integrated else f"""{command}
ON ERROR
    SET {result} TO {lit('연결실패')}
END"""
    pause="" if integrated else "        WAIT 1\n"
    return f"""IF InitState <> {lit('READY')} THEN
    SET {result} TO {lit('연결됨')}
{pad_indent(connection)}
    IF {result} = {lit('연결됨')} THEN
{pause}        LOOP PortalTry FROM 1 TO 3 STEP 1
            SET PortalReply TO {lit('')}
            WebAutomation.ExecuteJavascript BrowserInstance: Portal Javascript: {js} Result=> PortalReply
            ON ERROR
                SET PortalReply TO {lit('실행오류')}
            END
            SET {result} TO {lit('응답없음')}
            IF PortalReply = {lit('READY')} THEN
                SET InitState TO {lit('READY')}
                SET {result} TO {lit('성공')}
                EXIT LOOP
            END
            IF PortalReply = {lit('로딩중')} THEN
                SET {result} TO {lit('로딩중')}
                WAIT 1
            ELSE
                IF PortalReply = {lit('실행오류')} THEN
                    SET {result} TO {lit('실행오류')}
                END
                IF PortalReply = {lit('다른탭')} THEN
                    SET {result} TO {lit('다른탭')}
                END
                IF PortalReply = {lit('숨은탭')} THEN
                    SET {result} TO {lit('숨은탭')}
                END
                IF PortalReply = {lit('초기화실패')} THEN
                    SET {result} TO {lit('초기화실패')}
                END
                EXIT LOOP
            END
        END
    END
    IF InitState = {lit('READY')} THEN
{pad_indent(locate,8)}
        IF IsEmpty(TargetState) THEN
            SET TargetState TO {lit('READFAIL')}
        END
        IF TargetState = {lit('READFAIL')} THEN
            SET InitState TO {lit('START')}
            SET {result} TO {lit('목록판독오류')}
        END
    END
    {log(var('R5 목록 '+label+' %'+result+'%'))}
END"""

def reconnect_detail():
    # 목록에서도 한 건으로 대조한 문서만 다시 연결한다. 다른 창이거나 닫혔으면 기존 열기 경로를 쓴다.
    doc_file=var("%SessionPath%\\\\document_%RequestIndex%.txt")
    reuse_file=var("%SessionPath%\\\\window_%RequestIndex%.txt")
    title=var("InvestDoc-%SessionName%-%DocumentId%")
    chrome=var("InvestDoc-%SessionName%-%DocumentId% - *")
    return f"""IF RunKind = {lit('AUTO')} THEN
    IF StartMode = {lit('AUTO')} THEN
        {get(doc_file,"DocumentId")}
        ON ERROR
            SET DocumentId TO {lit("")}
        END
        SET WindowState TO {lit("ATTACH")}
        WebAutomation.LaunchChrome.AttachToChromeByTitle TabTitle: {title} AttachTimeout: 2 BrowserInstance=> Popup
        ON ERROR
            SET WindowState TO {lit("OTHER")}
        END
        IF WindowState = {lit("ATTACH")} THEN
            WAIT (UIAutomation.WaitForWindow.ToOpenByTitleClass Title: {chrome} Class: {lit("Chrome_WidgetWin_1")} FocusWindow: True) FOR 2
            ON ERROR
                SET WindowState TO {lit("OTHER")}
            END
            IF WindowState = {lit("ATTACH")} THEN
{pad_indent(retained_window("reuse"),16)}
            END
            IF WindowState = {lit('READY')} THEN
                SET TargetState TO {lit('REUSED')}
                {put(reuse_file,lit('REUSED'))}
                {log(lit('원문 창 재사용'))}
            END
        END
    END
END"""

def receipt_open(integrated=False):
    if integrated:
        attempt=receipt_attach(None,"연결 %PortalMethod%","PortalStatus")
        attempts=f"""LOOP PortalMethod FROM 1 TO 4 STEP 1
{pad_indent(attempt)}
    IF InitState = {lit('READY')} THEN
        EXIT LOOP
    END
END"""
        reason=var("STOP|목록 연결 보류 · %PortalStatus% · Chrome에서 수신문서함 탭을 확인하세요")
    else:
        attempts="\n".join((
            receipt_attach(INBOX_FRONT,"전경","PortalFront"),
            receipt_attach(attach_to_inbox_by_title(),"제목","PortalTitle"),
            receipt_attach(attach_to_inbox_by_url(),"주소","PortalUrl"),
        ))
        reason=var("STOP|목록 연결 보류 · 전경 %PortalFront% / 제목 %PortalTitle% / 주소 %PortalUrl%")
    focus=f"""WAIT (UIAutomation.WaitForWindow.ToOpenByTitleClass Title: {lit(PORTAL_TITLE+"*")} Class: {lit("Chrome_WidgetWin_1")} FocusWindow: True) FOR 3
ON ERROR
    SET InitState TO {lit('START')}
END
WAIT 1"""
    keep=""
    reuse_status=""
    if integrated:
        focus=f"""IF RunKind <> {lit("AUTO")} THEN
{pad_indent(focus)}
END"""
        keep=f"""IF TargetState = {lit('MATCH')} THEN
{pad_indent(reconnect_detail(),8)}
    END
    """
        reuse_status=f"""
    IF TargetState = {lit('REUSED')} THEN
        SET PopupState TO {lit('READY')}
    END"""
    load_inbox="" if integrated else get(lit(root/'목록수집.js'),"InboxReader")+"\n"
    return f"""{load_inbox}SET InitState TO {lit('START')}
{focus}
SET TargetState TO {lit('START')}
{attempts}
IF InitState <> {lit("READY")} THEN
    SET TargetState TO {reason}
END
IF InitState = {lit("READY")} THEN
    {log(lit("R5 수신문서함 연결 성공"))}
    IF TargetState = {lit('DONE')} THEN
        SET TargetState TO {lit('STOP|수신함에 준비한 문서가 없습니다')}
    END
    {keep}IF TargetState = {lit('MATCH')} THEN
        {log(lit("R5 대상 제목 한 건 확인"))}
        {inbox_action('open','TargetState',remembered=integrated)}
        ON ERROR
            SET TargetState TO {lit('STOP|상세 창 열기 응답 없음 · 중복 열기 차단')}
        END
    END
END
IF TargetState <> {lit('OPENED')} THEN
    IF IsEmpty(TargetState) THEN
        SET TargetState TO {lit('STOP|목록 판독 응답 없음')}
    END
    IF StartsWith(TargetState, {lit('STOP|')}, True) THEN
        SET ConnectInfo TO TargetState
    ELSE
        SET ConnectInfo TO {lit("수신문서 목록이 아직 준비되지 않았습니다")}
    END
    SET PopupState TO {lit('MISSING')}{reuse_status}
ELSE
    {log(lit("R5 상세 창 열기 요청"))}
    WAIT 1
{pad_indent(popup_connection(receipt=True,compact=integrated))}
END"""

def pad_indent(s,n=4):return '\n'.join(' '*n+line for line in s.splitlines())

def receipt_step(phase,label,tries=12,window='',url='',timeout=15,*,prefix="R5",immediate=False):
    indent=pad_indent
    def status(s):return log(lit(prefix+' '+s))
    target="Child" if window else "Popup"
    js=var('function ExecuteScript() { const mode="follow", phase="'+phase+'", permit="%PermitText%"; %StepReader% }')
    setup=""
    if window:
        by_url=attach(url,'Child',timeout)
        by_title=f"WebAutomation.LaunchChrome.AttachToChromeByTitle TabTitle: {lit(window)} AttachTimeout: 5 BrowserInstance=> Child"
        first,second=(by_title,by_url) if phase=="opinion" else (by_url,by_title)
        setup=f"""SET ChildReady TO {lit('YES')}
{first}
ON ERROR
    SET ChildReady TO {lit('RETRY')}
END
IF ChildReady = {lit('RETRY')} THEN
    SET ChildReady TO {lit('YES')}
    {second}
    ON ERROR
        SET ChildReady TO {lit('NO')}
    END
    IF ChildReady = {lit('NO')} THEN
        SET Outcome TO {lit('STOP|'+label+' 창 연결 실패')}
    END
END
"""
    # 확인으로 자식 창이 닫히면 응답이 끊길 수 있다. 다음 단계가 같은 원문의 진행 상태를 검사한다.
    on_error=lit("OK") if phase in ("line","opinion") else lit("STOP|"+label+" 응답 없음 · 화면을 직접 확인하세요")
    pause="        WAIT 1\n"
    block=f"""{status(label+' 대기')}
{setup}IF Outcome = {lit('OK')} THEN
    SET Outcome TO {lit('WAIT')}
    LOOP StageTry FROM 1 TO {tries} STEP 1
{"" if immediate else pause}        WebAutomation.ExecuteJavascript BrowserInstance: {target} Javascript: {js} Result=> Outcome
        ON ERROR
            SET Outcome TO {on_error}
        END
        IF Outcome <> {lit('WAIT')} THEN
            EXIT LOOP
        END
{pause if immediate else ""}    END
    IF Outcome = {lit('WAIT')} THEN
        SET Outcome TO {lit('STOP|'+label+' 대기 시간 초과')}
    END
    IF IsEmpty(Outcome) THEN
        SET Outcome TO {lit('STOP|'+label+' 응답 없음')}
    END
END"""
    return f"""IF Outcome = {lit('OK')} THEN
{indent(block)}
END"""

def recheck(permit,integrated):
    line=get(permit,"CurrentPermit")
    if integrated:
        line+=f"""
ON ERROR
    SET CurrentPermit TO {lit('')}
END"""
    return pad_indent(line)

def consume(permit,steps,integrated):
    write=put(permit,lit("USED"))
    if not integrated:
        return write+"\n"+steps
    return f"""{write}
ON ERROR
    SET Outcome TO {lit('STOP|준비 파일 사용 처리 실패')}
END
IF Outcome <> {lit('STOP|준비 파일 사용 처리 실패')} THEN
{pad_indent(steps)}
END"""

def receipt_flow():
    permit=lit(root/'접수준비.txt')
    indent=pad_indent
    def status(s):return log(lit('R5 '+s))
    steps='\n'.join([receipt_step('accepted','사용자 진행 확인',185),
        receipt_step('line','결재정보',12,'결재정보','ezApprovalInfo.aspx?Gubun=4'),
        receipt_step('raise','결재정보 창 닫힘과 결재올림',24),
        receipt_step('password','암호 창 확인',25),
        receipt_step('password-confirm','암호 자동 입력 및 확인',50),
        receipt_step('opinion','암호 입력 후 결재의견',12,'결재 의견','ezSetAprOpinion_Cross.aspx',120),
        receipt_step('done','수신문서 결재완료 알림',18)])
    script=var('function ExecuteScript() { const mode = "receipt"; const flowVersion="R5"; const permit = "%PermitText%"; %Reader% }')
    run=f"""{status("상세 창 연결 성공")}
WebAutomation.ExecuteJavascript BrowserInstance: Popup Javascript: {script} Result=> Outcome
ON ERROR
    SET Outcome TO {lit("STOP|상세 창 연결 후 스크립트 실행 실패")}
END
IF IsEmpty(Outcome) THEN
    SET Outcome TO {lit("STOP|상세 창 연결 후 버튼 검사 응답 없음")}
END
IF Outcome = {lit("LIVE")} THEN
    SET Outcome TO {lit("OK")}
{indent(steps)}
    IF Outcome = {lit('OK')} THEN
        {status('완료 문구 확인 및 닫기 요청')}
        SET Outcome TO {lit('FINISHED')}
    END
END
IF Outcome = {lit("REVIEW")} THEN
    {status('모의 검증 완료 · 전송 없음')}
ELSE
    IF Outcome <> {lit('FINISHED')} THEN
        IF Outcome <> {lit('CANCEL')} THEN
            {status('중단 · 화면 확인 필요')}
            Display.ShowMessageDialog.ShowMessage Title: {lit('개별 접수 R5 · 보류')} Message: {var('%Outcome% · 접수 또는 결재가 시작됐다면 재실행하지 말고 원문 상태를 확인하세요.')} Icon: Display.Icon.Warning Buttons: Display.Buttons.OK DefaultButton: Display.DefaultButton.Button1 IsTopMost: True
        END
    END
END"""
    run=f"""{get(lit(root/'접수확인.js'),"Reader")}
{get(lit(root/'후속결재.js'),"StepReader")}
{consume(permit,run,False)}"""
    body=f"""{receipt_open()}
IF PopupState = {lit("MISSING")} THEN
    {log(var('R5 연결 보류 · %ConnectInfo%'))}
    Display.ShowMessageDialog.ShowMessage Title: {lit('개별 접수 R5 · 연결 보류')} Message: {var('%ConnectInfo% · 수신문서 목록에서 준비한 건을 확인하세요.')} Icon: Display.Icon.Warning Buttons: Display.Buttons.OK DefaultButton: Display.DefaultButton.Button1 IsTopMost: True
ELSE
{recheck(permit,False)}
    IF CurrentPermit = PermitText THEN
{indent(run,8)}
    ELSE
        {status("준비 변경으로 중단")}
        Display.ShowMessageDialog.ShowMessage Title: {lit("개별 접수 보류")} Message: {lit("검토 앱에서 준비한 문서가 바뀌어 중단했습니다.")} Icon: Display.Icon.Warning Buttons: Display.Buttons.OK DefaultButton: Display.DefaultButton.Button1 IsTopMost: True
    END
END"""
    return f"""SET LogFile TO {lit(root/'접수진행.log')}
{status('시작')}
{get(permit,"PermitText")}
{body}"""

def resume_flow():
    permit=lit(root/'결재재개준비.txt')
    def status(s):return log(lit('결재정보 테스트 '+s))
    def step(*args):
        return receipt_step(*args,prefix="결재정보 테스트")
    confirm="\n".join([
        step("line","결재정보 확인",12,"결재정보","ezApprovalInfo.aspx?Gubun=4"),
        step("raise","결재정보 창 닫힘과 결재올림",24),
    ])
    stages=f"""IF Outcome = {lit("PASSWORD")} THEN
    SET Outcome TO {lit("OK")}
ELSE
{pad_indent(confirm)}
END"""
    password_steps="\n".join([
        stages,
        step("password","암호 창 확인",25),
        step("password-confirm","암호 자동 입력 및 확인",50),
    ])
    steps="\n".join([
        step("resume-verify","접수된 원문 확인"),
        f"""IF Outcome = {lit("OPINION")} THEN
    SET Outcome TO {lit("OK")}
ELSE
{pad_indent(password_steps)}
END""",
        step("opinion","결재의견 확인",12,"결재 의견","ezSetAprOpinion_Cross.aspx",120),
        step("done","수신문서 결재완료 알림",18),
    ])
    return f"""SET LogFile TO {lit(root/'접수진행.log')}
{status("시작")}
SET Outcome TO {lit("OK")}
File.ReadTextFromFile.ReadText File: {permit} Encoding: File.TextFileEncoding.UTF8 Content=> PermitText
ON ERROR
    SET Outcome TO {lit("STOP|실적 검토에서 결재정보 테스트 대상을 준비하세요")}
END
IF Outcome = {lit("OK")} THEN
    {attach('Recev_End_Cross.aspx','Popup',10)}
    ON ERROR
        SET Outcome TO {lit("STOP|접수된 원문 창 연결 실패")}
    END
END
IF Outcome = {lit("OK")} THEN
{recheck(permit,False)}
    IF CurrentPermit = PermitText THEN
        File.ReadTextFromFile.ReadText File: {lit(root/'후속결재.js')} Encoding: File.TextFileEncoding.UTF8 Content=> StepReader
{pad_indent(consume(permit,steps,False),8)}
    ELSE
        SET Outcome TO {lit("STOP|준비한 문서가 바뀌었습니다")}
    END
END
IF Outcome = {lit("OK")} THEN
    {status("완료 문구 확인 및 닫기 요청")}
ELSE
    {log(var("결재정보 테스트 중단 · %Outcome%"))}
    Display.ShowMessageDialog.ShowMessage Title: {lit("결재정보부터 테스트 · 보류")} Message: {var("%Outcome% · 원문 결재 상태를 확인하세요.")} Icon: Display.Icon.Warning Buttons: Display.Buttons.OK DefaultButton: Display.DefaultButton.Button1 IsTopMost: True
END"""

# 통합 Main은 배포된 단독 흐름을 같은 생성 함수에서 가져온다.
def put(file,value):
    return f"File.WriteText File: {file} TextToWrite: {value} AppendNewLine: False IfFileExists: File.IfFileExists.Overwrite Encoding: File.FileEncoding.UTF8"

def get(file,to):
    return f"File.ReadTextFromFile.ReadText File: {file} Encoding: File.TextFileEncoding.UTF8 Content=> {to}"

def integrated_dispatch(ticket,result,reason):
    # 신규 접수와 중단된 결재에서 공통으로 쓰는 후속 단계는 한 번만 등록한다.
    def step(*args):
        return receipt_step(*args,prefix="통합",immediate=True)
    receipt_js=var('function ExecuteScript() { const mode = "receipt"; const flowVersion="R5"; const requestKind = "%RunKind%"; const permit = "%PermitText%"; %ReceiptReader% }')
    start_receipt=f"""WebAutomation.ExecuteJavascript BrowserInstance: Popup Javascript: {receipt_js} Result=> Outcome
ON ERROR
    SET Outcome TO {lit("STOP|접수 응답 없음 · 원문 상태 확인 필요")}
END
IF Outcome = {lit('LIVE')} THEN
    SET Outcome TO {lit('OK')}
    IF RunKind <> {lit('AUTO')} THEN
{pad_indent(step("accepted","사용자 진행 확인",185),8)}
    END
ELSE
    IF Outcome = {lit('OK')} THEN
        SET Outcome TO {lit('STOP|접수 시작 응답 확인 필요')}
    END
    IF Outcome = {lit('PASSWORD')} THEN
        SET Outcome TO {lit('STOP|접수 단계 확인 필요')}
    END
    IF Outcome = {lit('OPINION')} THEN
        SET Outcome TO {lit('STOP|접수 단계 확인 필요')}
    END
END"""
    stages=f"""IF RunKind = {lit('RESUME')} THEN
    SET Outcome TO {lit('OK')}
{pad_indent(step("resume-verify","접수된 원문 확인"))}
ELSE
{pad_indent(start_receipt)}
END
IF Outcome = {lit('OPINION')} THEN
    SET Outcome TO {lit('OK')}
ELSE
    IF Outcome = {lit('PASSWORD')} THEN
        SET Outcome TO {lit('OK')}
    ELSE
{pad_indent(step('line','결재정보',12,'결재정보','ezApprovalInfo.aspx?Gubun=4'),8)}
{pad_indent(step('raise','결재정보 닫힘과 결재올림',24),8)}
    END
{pad_indent(step('password','암호 창 확인',25))}
{pad_indent(step('password-confirm','등록 암호 확인',50))}
END
{step('opinion','결재의견',12,'결재 의견','ezSetAprOpinion_Cross.aspx',120)}
{step('done','결재완료 알림',18)}
IF Outcome = {lit('OK')} THEN
    SET Reply TO {lit('FINISHED')}
    {log(lit("결재완료 알림 확인"))}
END"""
    return f"""SET RunKind TO Request
SET LogFile TO {lit(root/'접수진행.log')}
SET Outcome TO {lit('STOP|준비 파일 읽기 실패')}
SET Reply TO {lit('ERROR')}
SET PopupState TO {lit('ERROR')}
{get(ticket,'PermitText')}
ON ERROR
    SET PermitText TO {lit('')}
END
IF IsEmpty(PermitText) THEN
    SET Reply TO {lit("ERROR")}
ELSE
    IF RunKind = {lit('RESUME')} THEN
        SET PopupState TO {lit('READY')}
        {attach('Recev_End_Cross.aspx','Popup',10)}
        ON ERROR
            SET PopupState TO {lit("ERROR")}
            SET Outcome TO {lit("STOP|접수된 원문 창 연결 실패")}
        END
    ELSE
{pad_indent(receipt_open(True),8)}
        IF PopupState = {lit('MISSING')} THEN
            SET Reply TO {lit('RETRY')}
            SET Outcome TO ConnectInfo
        END
    END
    IF PopupState = {lit('READY')} THEN
{pad_indent(recheck(ticket,True))}
        IF CurrentPermit = PermitText THEN
{pad_indent(consume(ticket,stages,True),12)}
        ELSE
            SET Outcome TO {lit('STOP|준비한 문서가 바뀌었습니다')}
        END
    END
END
IF StartsWith(Outcome, {lit("HOLD|")}, True) THEN
    SET Reply TO {lit('HOLD')}
    IF RunKind = {lit('AUTO')} THEN
        WebAutomation.CloseWebBrowser BrowserInstance: Popup
        ON ERROR
            SET Reply TO {lit("ERROR")}
            SET Outcome TO {lit("STOP|보류 문서의 상세 창을 닫지 못했습니다")}
        END
    END
END
IF Outcome = {lit('REVIEW')} THEN
    SET Reply TO {lit('REVIEW')}
END
IF Outcome = {lit('CANCEL')} THEN
    SET Reply TO {lit('CANCEL')}
END
IF StartsWith(Outcome, {lit('STOP|')}, True) THEN
    {put(reason,'Outcome')}
END
IF StartsWith(Outcome, {lit('HOLD|')}, True) THEN
    {put(reason,'Outcome')}
END
{put(result,'Reply')}"""

def integrated_flow():
    base=str(root).replace("\\","\\\\").replace("%","%%")
    boot=var(base+"\\\\통합연결_%ReviewPid%.txt")
    folder=var(base+"\\\\통합실행\\\\%SessionName%")
    def channel(name):return var("%SessionPath%\\\\"+name)
    request=channel("request_%RequestIndex%.txt")
    ticket=channel("ticket_%RequestIndex%.txt")
    result=channel("result_%RequestIndex%.txt")
    scan=flow(destination="ScanFile",finish=put("ScanResultFile","ScanReply"),
              from_first=True,remember_inbox=True)
    dispatch=integrated_dispatch(ticket,result,channel("reason_%RequestIndex%.txt"))
    operations=f"""{get(lit(root/'목록수집.js'),"InboxReader")}
{get(lit(root/'수집기.js'),"Reader")}
{get(lit(root/'연결확인.js'),"ProbeReader")}
{get(lit(root/'접수확인.js'),"ReceiptReader")}
{get(lit(root/'후속결재.js'),"StepReader")}
Variables.CreateNewList List=> HeldWindows
LOOP RequestIndex FROM 0 TO 500 STEP 1
    IF RequestIndex = 0 THEN
        SET Request TO {lit("SCAN")}
    ELSE
        LOOP PollTry FROM 1 TO 1800 STEP 1
            {put(channel("waiting.txt"),var("%RequestIndex%"))}
            WAIT 1
            SET Request TO {lit("WAIT")}
            {get(request,"Request")}
            ON ERROR
                SET Request TO {lit("WAIT")}
            END
            IF Request <> {lit("WAIT")} THEN
                EXIT LOOP
            END
        END
    END
    IF Request = {lit("SCAN")} THEN
        {get(channel("known.txt"),"InboxHistory")}
        IF RequestIndex = 0 THEN
            SET ScanFile TO {channel("batch.jsonl")}
            SET ScanResultFile TO {channel("collected.txt")}
            SET ScanReply TO {lit("READY")}
        ELSE
{pad_indent(release_windows(),12)}
            SET ScanFile TO {channel("batch_%RequestIndex%.jsonl")}
            SET ScanResultFile TO {result}
            SET ScanReply TO {lit("SCANNED")}
        END
{pad_indent(scan,8)}
        NEXT LOOP
    END
    IF Request <> {lit("RECEIVE")} THEN
        IF Request <> {lit("RESUME")} THEN
            IF Request <> {lit("AUTO")} THEN
                EXIT LOOP
            END
        END
    END
{pad_indent(dispatch)}
END
{release_windows()}"""
    session=f"""SET SessionPath TO {folder}
{put(channel('capability.txt'),lit('AUTO_3'))}
LOOP StartTry FROM 1 TO 1800 STEP 1
    {get(channel("start.txt"),"StartMode")}
    ON ERROR
        SET StartMode TO {lit("WAIT")}
    END
    IF StartMode <> {lit("WAIT")} THEN
        EXIT LOOP
    END
    WAIT 1
END
SET StartReady TO {lit("NO")}
IF StartMode = {lit("AUTO")} THEN
    SET StartReady TO {lit("YES")}
END
IF StartMode = {lit("REVIEW")} THEN
    SET StartReady TO {lit("YES")}
END
IF StartReady = {lit("YES")} THEN
{pad_indent(operations)}
END
{put(channel('end.txt'),lit("END"))}"""
    return f"""{start(" --integrated")}
{put(boot,lit('CONNECT'))}
LOOP BootTry FROM 1 TO 25 STEP 1
    WAIT 1
    SET SessionName TO {lit('')}
    {get(boot,'SessionName')}
    ON ERROR
        SET SessionName TO {lit('')}
    END
    IF StartsWith(SessionName, {lit('run_')}, True) THEN
        EXIT LOOP
    END
    IF SessionName = {lit('BUSY')} THEN
        EXIT LOOP
    END
END
IF StartsWith(SessionName, {lit('run_')}, True) THEN
{pad_indent(session)}
ELSE
    Display.ShowMessageDialog.ShowMessage Title: {lit("통합 흐름 시작 보류")} Message: {lit("기존 통합 검토 창이 열려 있는지 확인하세요. 다른 통합 실행을 종료한 뒤 다시 시작하세요. 시작하지 못하면 설치 폴더와 Python 경로를 확인하세요.")} Icon: Display.Icon.Warning Buttons: Display.Buttons.OK DefaultButton: Display.DefaultButton.Button1 IsTopMost: True
END"""

def generate():
    render_helpers(root, HOST)
    reader=set_host((root/'browser.js').read_text(encoding='utf8'), HOST)
    reader=reader.split('const mode="__MODE__";')[1].rsplit("}",1)[0].strip()
    # 보조 확장에는 접수 함수와 접수 준비 파일을 포함하지 않는다.
    ext=root/"목록읽기"
    ext.mkdir(exist_ok=True)
    (ext/"reader.js").write_text("function readDocument(mode){\n"+reader+"\n}\n",encoding="utf8")
    (root/"수집기.js").write_text(reader,encoding="utf8")
    # 목록에는 결재선과 금액 추출 코드가 필요 없다.
    inbox=reader.split('  const docs=')[0]+"  // 목록에서 한 건을 선택"+reader.split('  // 목록에서 한 건을 선택',1)[1]
    # PAD 또는 확장이 줄바꿈을 정리해도 주석이 뒤의 코드를 삼키지 않게 한다.
    inbox=inbox.split("  const detail=")[0]+inbox[inbox.index("  const stop="):inbox.index('  if(mode==="probe")')]+inbox[inbox.index("  const slim="):]
    inbox=" ".join(line.strip() for line in inbox.splitlines() if line.strip() and not line.lstrip().startswith("//"))
    (root/"목록수집.js").write_text(inbox,encoding="utf8")
    # 짧은 주소 검사만 세 가지 연결 방식에서 공통으로 쓴다.
    prefix=reader.split('  const slim=')[0].strip()
    if 'if(mode==="probe")' not in prefix: raise ValueError('주소 검사 분기 누락')
    (root/"연결확인.js").write_text(" ".join(line.strip() for line in prefix.splitlines()
                                      if not line.lstrip().startswith("//")),encoding="utf8")
    receipt=reader.split('if(mode==="title" || mode==="detail")')[0]+set_host((root/"receipt.js").read_text(encoding="utf8"), HOST)
    def joined(s):
        return " ".join(line.strip() for line in s.splitlines() if line.strip() and not line.lstrip().startswith("//"))
    controls=receipt[receipt.index("  const approvalStageKey"):receipt.index("  function receive()")]
    follow=reader.split('  const docs=')[0]+controls+(root/"follow.js").read_text(encoding="utf8")
    (root/"후속결재.js").write_text(joined(follow),encoding="utf8")
    (root/"접수확인.js").write_text(joined(receipt),encoding="utf8")
    if not (root/"접수준비.txt").exists(): (root/"접수준비.txt").write_text("NONE",encoding="utf8")
    individual=receipt_flow()
    (root/"PAD_개별접수.txt").write_text(individual,encoding="utf8")
    continuation=resume_flow()
    (root/'PAD_결재정보부터.txt').write_text(continuation,encoding='utf8')
    page=set_host((root/'start.template').read_text(encoding='utf8'), HOST).replace('@개별접수@',html.escape(individual,quote=False))
    page=page.replace('@결재정보부터@',html.escape(continuation,quote=False))
    for label,solo in [('수신문서함',False),('상세한건',True)]:
        s=flow(solo)
        (root/('PAD_'+label+'.txt')).write_text(s,encoding='utf8')
        page=page.replace('@'+label+'@',html.escape(s,quote=False))
    integrated=integrated_flow()
    (root/'PAD_통합.txt').write_text(integrated,encoding='utf8')
    page=page.replace('@통합@',html.escape(integrated,quote=False))
    (root/'시작하기.html').write_text(page,encoding='utf8')
if __name__=='__main__':generate()
