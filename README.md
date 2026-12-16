# 투자품의 접수 자동화

Power Automate Desktop과 Python으로 전자결재 수신문서함의 투자품의를 Excel 실적 대장에 반영합니다. 등록한 대장 한 개를 사용하며 원안품의에는 상단 총금액과 최종 승인일을, 완료보고에는 집행금액과 완료일을 기록합니다. 부분완료와 금액 또는 대상 행이 불분명한 문서는 수신함에 남깁니다.

**실제 자동 처리 시작**을 누르면 백업과 대장 저장을 검증한 뒤 접수와 결재까지 진행합니다. 처음에는 **수집 후 검토 → 결과 사본 저장 → 모의 검증**으로 시트와 대상 행, 금액을 확인하세요.

## 설치

Windows용 Python 3.11 이상과 Tcl/Tk, Excel 데스크톱 앱, Power Automate Desktop, Chrome 및 Microsoft Power Automate 확장이 필요합니다. 이 프로젝트는 특정 전자결재 화면과 Excel 양식을 기준으로 작성됐습니다. 다른 환경에서는 주소 외에도 화면 구조와 [대장의 열 배치](사용설명서.md)를 확인하세요.

1. 저장소를 복제하거나 압축을 푼 후 해당 폴더에서 PowerShell을 엽니다.
2. 아래 명령으로 의존성을 설치하고 처음 한 번만 설정 파일을 만듭니다.

   ```powershell
   py -m pip install -r requirements.txt
   if (-not (Test-Path -LiteralPath portal.local.json)) {
       Copy-Item -LiteralPath portal.example.json -Destination portal.local.json
   }
   ```

3. `portal.local.json`의 `host`에는 프로토콜과 경로를 제외한 소문자 도메인을, `title`에는 Chrome 포털 탭 제목을 입력합니다. 예시의 `.invalid` 도메인은 오프라인 테스트용입니다. 암호는 이 파일에 입력하지 않습니다.
4. **운영 준비.cmd**를 실행합니다. 생성된 **시작하기.html**에서 **통합 흐름 복사**를 누르고 Power Fx가 꺼진 PAD 흐름의 빈 **Main**에 붙여넣어 저장합니다. 설치 경로나 포털 설정이 바뀌면 이 단계를 반복합니다.
5. 업무용 Chrome에서 수신문서함 첫 페이지를 엽니다. PAD에서 Main을 실행하고 **수집 후 검토**로 업무 대장 사본을 확인합니다. 실제 운영 시에는 [운영안내](운영안내.md)를 따라 결재암호와 업무 대장을 등록합니다.

## 로컬 파일 관리

- 결재암호는 `결재암호등록.pyw`에서 해당 Windows 사용자로 등록합니다. HTTP 연결은 전송 구간이 암호화되지 않습니다. 가능하면 HTTPS를 사용하세요.
- 업무 대장, 백업, 설정, 결재암호, 실행 내역과 생성된 PAD 작업 파일은 Git에서 제외합니다. 재개와 중복 방지에 필요한 기록은 설치 PC에 보관하세요.
- 생성된 파일에는 실제 포털 주소와 설치 경로가 들어갈 수 있습니다. 소스 변경은 원본 스크립트와 `.in` 파일에 적용한 뒤 **운영 준비.cmd**로 다시 생성하세요.

## 오프라인 테스트

테스트에는 Node.js도 필요합니다. 새 복제본에서 예시 설정을 복사한 다음 아래 명령을 실행합니다. 실제 전자결재 요청을 보내지 않습니다. 별도 예시 대장이 필요한 테스트는 파일이 없으면 건너뜁니다.

```powershell
py -B -X utf8 build_flow.py
py -B -X utf8 -m unittest test_portal_config test_approval test_integrated
node test_browser.cjs
node test_integrated_pad.cjs
```
