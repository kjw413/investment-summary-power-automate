"""Windows 사용자별 결재암호 파일과 문서 한 건용 입력 도우미."""
import base64, os, re, secrets, subprocess, tempfile, threading
from pathlib import Path

ROOT = Path(__file__).resolve().parent
FILE = ROOT / "결재암호.txt"
HEADER = b"INVEST-DPAPI-1:"
ENTROPY = b"InvestRPA-Approval-v1"
_worker = None

def validate(value):
    if not value.strip() or len(value)>256 or any(ord(x)<32 for x in value):
        raise ValueError("한 줄의 암호를 확인하세요.")
    return value

def read_line(raw):
    value = raw.decode("utf-8-sig").removesuffix("\n").removesuffix("\r")
    if value.startswith(HEADER.decode()):
        raise ValueError("이미 등록된 파일입니다.")
    return validate(value)

def save(value, path=FILE, expected=None):
    import win32crypt
    plain = validate(value).encode("utf-8")
    blob = win32crypt.CryptProtectData(plain, "InvestRPA", ENTROPY, None, None, 1)
    encoded = HEADER + base64.b64encode(blob)
    if win32crypt.CryptUnprotectData(blob, ENTROPY, None, None, 1)[1]!=plain:
        raise ValueError("암호화 검증 실패")
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False, prefix=".invest-lock-") as f:
        temp=Path(f.name)
    try:
        temp.write_bytes(encoded)
        if path.is_symlink() or (expected is not None and path.read_bytes()!=expected):
            raise ValueError("파일 변경 감지")
        os.replace(temp,path)
    finally:
        temp.unlink(missing_ok=True)

def convert(path=FILE):
    if path.is_symlink() or path.stat().st_size>4096:
        raise ValueError("입력 파일을 확인하세요.")
    raw=path.read_bytes()
    save(read_line(raw),path,raw)

def registered(path=FILE):
    try:
        if path.is_symlink() or not 80<path.stat().st_size<4096:return False
        raw=path.read_bytes()
        return raw.startswith(HEADER) and len(base64.b64decode(raw[len(HEADER):],validate=True))>64
    except (OSError,ValueError):return False

def stop():
    global _worker
    if _worker is not None and _worker.poll() is None:
        _worker.terminate()
        _worker.wait(timeout=3)
    _worker=None

def launch(packet):
    global _worker
    if packet.get("autoScheme") not in ("http","https") or not registered() or not re.fullmatch(r"[0-9]{1,40}",packet["id"]):
        raise ValueError("결재암호 등록 및 문서 ID를 확인하세요.")
    key=secrets.token_hex(16)
    shell=Path(os.environ["SystemRoot"])/"System32/WindowsPowerShell/v1.0/powershell.exe"
    worker=subprocess.Popen([str(shell),"-NoLogo","-NoProfile","-NonInteractive","-WindowStyle","Hidden",
                             "-File",str(ROOT/"자동입력.ps1"),key,packet["id"],str(packet["until"]),packet["autoScheme"]],
                            stdin=subprocess.DEVNULL,stdout=subprocess.PIPE,stderr=subprocess.DEVNULL,
                            creationflags=subprocess.CREATE_NO_WINDOW)
    _worker=worker
    ready=threading.Event()
    def listen():
        if worker.stdout.readline().strip()==b"READY":ready.set()
    threading.Thread(target=listen,daemon=True).start()
    if not ready.wait(6) or worker.poll() is not None:
        stop()
        raise RuntimeError("자동 입력 도우미를 실행하지 못했습니다. 사내 PowerShell 실행 정책을 확인하세요.")
    packet["autoKey"]=key
    return worker

def worker_result(code):
    status={
        0:"암호 칸 입력을 마쳤습니다.",
        2:"지정된 Chrome 암호 창을 제한 시간 안에 찾지 못했습니다.",
        3:"암호 창을 확인하는 중 오류가 발생했습니다.",
        4:"원문 URL 또는 문서 ID를 확인할 수 없습니다.",
        5:"Chrome 암호 입력 칸을 제어할 수 없습니다.",
        6:"등록 파일이 변경됐거나 Windows가 복호화하지 못했습니다.",
        7:"암호 입력 호출이 실패했습니다.",
        8:"Chrome의 표시된 입력 칸을 암호 필드로 확인하지 못했습니다.",
    }
    return "결재암호 자동 입력 · "+status.get(code,"입력 도우미가 종료됐습니다.")
