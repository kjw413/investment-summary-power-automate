"""빌드할 때만 로컬 그룹웨어 설정을 읽고 각 스크립트에 같은 호스트를 사용한다."""
import json
import re
from pathlib import Path


def load_portal(folder: Path) -> tuple[str, str]:
    path = folder / "portal.local.json"
    if not path.is_file():
        raise FileNotFoundError("portal.example.json을 portal.local.json으로 복사하고 host와 title을 설정하세요.")
    settings = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(settings, dict) or set(settings) != {"host", "title"}:
        raise ValueError("portal.local.json에는 host와 title만 입력하세요.")
    host, title = settings["host"], settings["title"]
    label = r"[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?"
    if (not isinstance(host, str) or len(host) > 253
            or not re.fullmatch(rf"{label}(?:\.{label})+", host, flags=re.ASCII)
            or host.rsplit(".", 1)[-1].isdigit()):
        raise ValueError("host는 프로토콜, 포트, 경로가 없는 소문자 도메인으로 입력하세요.")
    # 창 제목은 PAD 작업의 문자열 및 창 검색 패턴으로 사용된다.
    if (not isinstance(title, str) or not title.strip() or title != title.strip()
            or not re.fullmatch(r"[\w .()\[\]·&:/+|\-]{1,180}", title)):
        raise ValueError("title에 포털 탭 제목을 입력하세요. 줄바꿈, 따옴표, 별표는 사용할 수 없습니다.")
    return host, title


def set_host(source: str, host: str) -> str:
    # HTML, JSON, JS 문자열에는 일반 도메인, 정규식에는 이스케이프한 도메인을 넣는다.
    return source.replace("__PORTAL_HOST_RE__", re.escape(host)).replace("__PORTAL_HOST__", host)


def render_helpers(folder: Path, host: str) -> None:
    for name in ("자동입력.ps1", "목록읽기/manifest.json", "목록읽기/start.js", "목록읽기/collector.js"):
        template = (folder / (name + ".in")).read_bytes().decode("utf-8")
        rendered = set_host(template, host).encode("utf-8")
        target = folder / name
        if not target.exists() or target.read_bytes() != rendered:
            target.write_bytes(rendered)
