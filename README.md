# 불용품 관리 대시보드

Excel에 기록된 불용품 발생일, 품목, 수량, 사유, 최종 처리 결과와 금액을 분석하는 한국어 Streamlit 앱입니다. Python 3.13, Windows 11, VS Code 및 Chrome/Edge에서 실행할 수 있습니다.

> **첨부 데이터 범위:** 제공된 `실습데이터/통합 문서 2.xlsx`는 불용품 기록입니다. 생산라인·생산 목표·불량 수량 데이터는 없으므로 생산실적, 목표 달성률, 불량률을 임의 계산하지 않습니다. 이 프로젝트는 불용품 관리 분석으로 구현했습니다.

## 폴더 구성

```text
BBBPJT/
├── streamlit_app.py                 # Streamlit 실행 진입점
├── inventory_app.py                 # 대시보드 화면 및 상호작용
├── inventory_service.py             # Excel 읽기, 열 찾기, 검증 및 중복 제거
├── inventory_report.py              # 공통 분석, Word/Excel/PPT 내보내기
├── batch.py                         # input 폴더 일괄 처리
├── run_batch.bat                    # Windows 더블클릭 실행
├── requirements.txt                 # 웹앱 실행 라이브러리
├── requirements-dev.txt             # 테스트용 라이브러리
├── templates/
│   └── company_report_template.docx # 회사 표준형 Word 템플릿
├── 실습데이터/
│   └── .gitkeep                     # 실제 Excel 데이터는 GitHub에 올리지 않음
├── input/                            # 일괄 처리 원본 Excel 투입 폴더
├── output/                           # 생성 결과 저장 폴더
└── .github/workflows/ci.yml          # GitHub Actions 자동 검사
```

## 1. Python 가상환경 만들기

1. [Python 3.13 다운로드](https://www.python.org/downloads/)에서 Windows 설치 파일을 설치합니다.
2. 설치 화면에서 **Add python.exe to PATH**를 선택합니다.
3. VS Code에서 `파일 > 폴더 열기`로 프로젝트 폴더를 엽니다.
4. `터미널 > 새 터미널`을 열고 아래 명령을 실행합니다.

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
```

PowerShell이 스크립트 실행을 차단하면 현재 터미널에서 다음을 한 번 실행한 뒤 가상환경을 활성화하세요.

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
```

VS Code 오른쪽 아래 또는 `Ctrl+Shift+P > Python: Select Interpreter`에서 프로젝트의 `.venv` Python을 선택합니다.

## 2. 웹앱 실행하기

```powershell
.\.venv\Scripts\Activate.ps1
$env:INVENTORY_LOCAL_OUTPUT="1"
streamlit run streamlit_app.py
```

브라우저가 열리지 않으면 터미널에 표시되는 로컬 URL(보통 `http://localhost:8501`)을 Chrome 또는 Edge에서 엽니다. 사이드바에서 Excel 파일을 업로드하고 날짜, 품목, 최종 처리 결과, 발생 사유 필터를 지정합니다. 화면의 표·KPI·의견과 Word/Excel/PPT 보고서는 같은 필터 조건을 사용합니다. **Word·Excel·PPT 보고서 생성**을 누르면 세 파일을 다운로드하고 로컬 `output` 폴더에도 날짜·시간이 붙은 파일로 저장합니다. 같은 이름의 파일이 있으면 번호를 덧붙여 보존합니다.

VS Code에서 `실행 및 디버그`를 열고 **Run Streamlit dashboard**를 선택한 뒤 F5를 눌러도 실행할 수 있습니다. 이 설정은 로컬 결과 저장을 활성화하고 포트 8508을 사용합니다.

## 3. 폴더 일괄 처리하기

1. 처리할 `.xlsx` 또는 `.xlsm` 파일을 `input` 폴더에 복사합니다.
2. `run_batch.bat`을 더블클릭합니다. 또는 VS Code 터미널에서 실행합니다.

```powershell
.\.venv\Scripts\python.exe batch.py
```

3. 처리 로그를 확인합니다. 결과는 프로젝트의 `output` 폴더에 Word, Excel, PowerPoint 파일로 저장됩니다. 파일명에는 실행 날짜·시간이 포함되며, 같은 이름이 이미 있으면 번호를 덧붙여 덮어쓰지 않습니다.

입력 폴더를 별도로 지정하려면 `INVENTORY_BATCH_INPUT` 환경변수를 설정합니다. 예를 들어 프로젝트 안의 `실습데이터` 폴더를 처리하려면:

```powershell
$env:INVENTORY_BATCH_INPUT="C:\Users\user\Desktop\BBBPJT\실습데이터"
.\.venv\Scripts\python.exe batch.py
```

## Excel 입력 형식

필수 열: `발생 날짜`, `품목`, `수량`, `최종 폐기 및 활용`, `최종 금액`.

선택 열: `호기`, `CODE`, `규격`, `구매처`, `단위`, `발생사유`. 열 제목은 일부 일반적인 동의어도 인식합니다. 제목 행은 위에서부터 40행 이내에 있어야 합니다. 파일별 첫 번째로 필수 열이 모두 있는 시트를 읽습니다.

중복은 관리번호를 제외한 날짜·코드·품목·수량·처리 내용 등 업무 열이 모두 같은 행으로 판단합니다. 첫 행을 남기고 나머지는 집계에서 제외하여 Excel의 `데이터 검증 결과` 시트와 화면에 기록합니다. 필수값이 없거나 날짜·숫자로 변환할 수 없는 행 역시 집계에서 제외하고 검증 결과에 남깁니다.

## 보고서 및 분석 기준

- Word: 표준 양식의 제목, 작성 시각, 분석 기간, 개요, KPI, 월별·품목별 표, 시각화, 문제점 및 확인 사항, 분석 의견, 후속 조치를 채웁니다.
- Excel: `종합 요약`, `통합 불용품 실적`, `연도별 분석`, `월별 분석`, `처리결과별 분석`, `품목별 분석`, `발생사유별 분석`, `데이터 검증 결과` 시트를 생성합니다.
- PowerPoint: 표지, KPI 요약, 처리 결과 차트, 연·월 추이, 품목별 표, 추가 확인 사항과 후속 조치 슬라이드를 생성합니다.
- 처리 분류는 기록된 최종 결과를 기준으로 재사용, 재활용·매각, 폐기 및 분류 확인 필요로 표시합니다. 재사용 수요, 매각 가격 적정성, 폐기 규정 준수 여부 등 원자료만으로 검증할 수 없는 사항은 **추가 확인 사항**으로 표현합니다.
- 사용자 업로드 파일을 외부 서비스로 전송하지 않습니다. 생성형 AI, API 키, OCR, 외부 데이터베이스를 사용하지 않습니다.

## 테스트

```powershell
python -m pip install -r requirements-dev.txt
python -m pytest -q
```

테스트는 별도로 생성한 안전한 예제 데이터로 중복 제거 및 합계 계산, 필터 반영, 잘못된 Excel의 오류 처리, Word/Excel/PowerPoint 파일 생성과 구성을 확인합니다. 첨부된 실제 Excel 파일은 테스트 코드에 포함하지 않습니다.

## GitHub에 올리기

1. [Git for Windows](https://git-scm.com/download/win)를 설치한 뒤 VS Code를 다시 엽니다.
2. GitHub에서 새 저장소를 만듭니다. 회사 데이터가 들어갈 수 있으므로 저장소 공개 범위를 확인하고, 실제 Excel·보고서 파일을 커밋하지 마세요.
3. VS Code 터미널에서 프로젝트 폴더를 연 다음 아래 명령을 실행합니다. `YOUR-USER`와 `YOUR-REPOSITORY`는 생성한 저장소에 맞게 바꿉니다.

```powershell
git init
git add .
git status
git commit -m "불용품 관리 대시보드 추가"
git branch -M main
git remote add origin https://github.com/YOUR-USER/YOUR-REPOSITORY.git
git push -u origin main
```

`git status`에 `실습데이터` 안의 Excel, `input` 원본, `output` 결과 또는 `.venv`가 보이면 커밋하지 말고 `.gitignore` 규칙을 먼저 확인하세요. 실제 Excel은 저장소의 `.gitignore`에서 제외됩니다.

## Streamlit Community Cloud 배포

1. 위 절차대로 프로젝트 코드를 GitHub 저장소에 push합니다.
2. [Streamlit Community Cloud](https://share.streamlit.io/)에 접속해 GitHub 계정으로 로그인하고 **Create app**을 누릅니다.
3. GitHub 저장소, 배포할 브랜치(보통 `main`), 앱 파일 경로 `streamlit_app.py`를 선택한 뒤 **Deploy**합니다.
4. Cloud가 `requirements.txt`를 기준으로 설치하고 앱을 실행합니다. GitHub Actions는 push 및 pull request 때 `.github/workflows/ci.yml`에서 테스트와 구문 검사를 자동 수행합니다.
5. 배포 후 앱 주소를 열어 Excel 파일 업로드와 보고서 다운로드를 확인합니다. `INVENTORY_LOCAL_OUTPUT`은 설정하지 마세요(기본값은 비활성화). Cloud 서버는 사용자 PC의 파일 시스템을 볼 수 없으며, `batch.py`와 `input` 폴더 방식은 로컬 PC에서만 실행합니다.

GitHub 원격 저장소가 아직 없는 경우 저장소를 먼저 생성해야 합니다. 현재 프로젝트 폴더는 Git 저장소로 초기화되어 있지 않으므로, 위의 `git init`부터 실행하세요.

## 제공 데이터 확인 결과

제공된 `실습데이터/통합 문서 2.xlsx`는 한 시트에 15건의 서로 다른 불용품 기록이 반복 포함된 구조입니다. 업무 열 기준 중복 30행을 제외하면 15건이 남습니다. 로컬에서 검산한 값은 기록 15건, 수량 249, 최종 금액 1,342,000, 재활용 결과 8건(건수 기준 약 53.3%)입니다. 이 실제 파일은 `.gitignore`에 의해 GitHub 업로드 대상에서 제외됩니다.
