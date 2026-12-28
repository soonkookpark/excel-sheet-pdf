# 시트 PDF

Windows에 설치된 Microsoft Excel을 이용해 여러 통합문서에서 선택한 시트만 각각 하나의 PDF로 저장하는 로컬 프로그램입니다.

## 실행

- 최신 배포본: `시트 PDF 실행.cmd` 더블 클릭 또는 `실행/SheetPDF/SheetPDF.exe` 실행. 실행 파일을 이동할 때는 SheetPDF 폴더 전체를 함께 보관하세요.
- 이전 배포본은 `보관` 폴더에 분리합니다. 평소에는 위 실행 경로만 사용하세요.
- 소스: `실행.cmd` 더블 클릭. 최초 실행 시 Python 3.12와 인터넷 연결이 필요합니다.
- Windows용 Microsoft Excel 및 Microsoft Edge WebView2 런타임이 필요합니다.

## 사용법

1. **여러 파일 추가**에서 Ctrl/Shift로 여러 Excel 파일을 선택하거나, 탐색기에서 여러 파일을 프로그램에 끌어 놓습니다.
2. 왼쪽 파일 목록에서 파일을 바꾸고, 가운데 목록에서 출력할 시트를 체크합니다.
3. 시트 옆 **보기**로 개별 내용을 확인하거나 **선택 시트 미리보기**로 해당 파일의 출력 결과를 확인합니다.
4. **저장 폴더 선택** 후 **PDF 변환**을 누릅니다.
5. 각 통합문서가 원래 파일명의 PDF 하나로 저장됩니다. 같은 이름이 있으면 `(2)`, `(3)`을 붙여 보존합니다.

## 동작과 제한

- 파일은 외부 서버로 보내지 않습니다. 원본은 읽기 전용으로 열고 저장하지 않습니다.
- Excel 매크로, 이벤트 및 파일 열기 시 외부 링크 갱신은 비활성화합니다.
- 원본 시트 순서, 인쇄 영역, 용지 설정을 사용합니다. 인쇄 설정 변경은 Excel에서 먼저 진행하세요.
- 시트를 하나도 선택하지 않은 파일은 일괄 변환에서 제외됩니다. 숨겨진 시트와 암호 파일은 지원하지 않습니다.
- 큰 파일은 시간이 걸릴 수 있습니다. 작업 중 앱 종료를 피해주세요. 개별 파일 실패 시 나머지 파일 처리를 계속합니다.
- PDF 미리보기는 실제 Excel PDF를 이미지로 보여줍니다. 검색·복사 기능은 포함하지 않습니다.
- 파일 여러 개를 드래그 앤 드롭으로 추가할 수 있습니다. 작업 중에는 작업이 끝난 뒤 다시 추가하세요.
- 동일한 파일·시트의 미리보기는 다시 사용할 수 있습니다. 원본의 수정 시각이나 크기가 바뀌면 새로 변환합니다. 유효한 미리보기가 있으면 PDF 저장에도 같은 결과를 사용합니다.
- 미리보기 캐시는 최대 8개·합계 64MiB로 제한합니다. 이보다 큰 PDF는 현재 미리보기 1개만 임시 보관하며 재사용 캐시에는 넣지 않습니다. 파일을 목록에서 제거하거나 앱을 종료하면 관련 임시 파일도 정리합니다.
- 읽기·미리보기·저장 작업 중 파일별 상태와 경과 시간을 표시합니다. 대기 상태에서는 주기적인 상태 조회를 하지 않습니다.
- 처리 내역은 접거나 펼칠 수 있으며 작업이 끝나면 자동으로 접힙니다. 파일 목록을 먼저 보여주고, 접힌 상태에서도 완료·실패 요약을 확인할 수 있습니다.
- 시작 화면은 화면과 Python 연결을 확인한 후 해제됩니다. 연결이 지연되면 안내와 재시도 버튼이 나타납니다. 시작 표시는 WebView2가 HTML을 표시한 시점부터 제공됩니다.
- 파일 선택 대기, 파일 읽기, 미리보기 이미지 생성, 페이지 이동, PDF 저장에 각각 로딩 상태를 표시합니다. 여러 파일의 진행 막대는 실제 처리 완료 수 기준이며 Excel 내부 변환률을 추정하지 않습니다.

## 개발

Python 3.12에서 `python -m venv .venv` 후 `.venv\Scripts\python -m pip install -r requirements-dev.txt`로 개발·빌드 도구를 설치합니다. 실행만 필요한 경우 `requirements.txt`를 사용합니다. 직접 사용하는 패키지는 검증한 버전으로 고정했습니다.

`build.cmd`로 `실행/SheetPDF`를 생성합니다. 빌드 전 기존 프로그램을 닫으세요. `build`는 다시 생성할 수 있는 빌드 중간 파일입니다.

소스 구성:

- `app.py`: Excel 처리, 미리보기 캐시, 진행 상태, 데스크톱 연결
- `ui/index.html`, `ui/styles.css`, `ui/app.js`: 화면 구조, 스타일, 동작
- `requirements.txt`, `requirements-dev.txt`: 실행 및 빌드 의존성

검증 명령:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -p "test_*.py"
.\.venv\Scripts\python.exe tests\import_status.py
.\.venv\Scripts\python.exe tests\loading_status.py
.\.venv\Scripts\python.exe tests\integration.py
.\.venv\Scripts\python.exe tests\benchmark_preview.py
.\.venv\Scripts\python.exe tests\startup.py 실행\SheetPDF\SheetPDF.exe
node --check ui\app.js
node tests\ui_state.test.js
```

Excel 통합 검증은 임시 통합문서로 선택 시트, 출력 충돌, 원본 보존을 확인합니다. 성능 검증은 `tests/samples`의 샘플로 첫 미리보기·반복 미리보기·캐시 저장 시간을 출력하며, 환경에 따른 시간 차이는 실패로 판정하지 않습니다. 시작 검증은 실제 EXE를 5회 실행해 시작 화면 해제, 화면→Python 응답, 정상 종료를 확인합니다.

파일을 읽는 동안 파일명별 대기/읽는 중/완료/실패와 Excel 처리 단계, 경과 시간이 표시됩니다. Excel 응답이 90초를 넘으면 해당 파일을 실패로 표시하고 다음 파일을 처리합니다.

오류 기록은 `%LOCALAPPDATA%/SheetPDF/app.log`에 저장합니다. 로그는 2MiB마다 교체하고 이전 기록 3개까지 보관합니다.
