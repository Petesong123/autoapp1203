# 제조기업 생산실적 분석 · 업무보고 자동화

엑셀 생산실적 파일을 통합·검증하고, 조건에 맞는 대시보드와 Word·Excel 보고서를 생성하는 Python 3.13 프로젝트입니다. 외부 데이터베이스, 유료 API, API 키, OCR을 사용하지 않습니다.

## 프로젝트 구성

```text
manufacturing_ax/
├── app.py                         # Streamlit 대시보드
├── report_engine.py               # 검증·분석·Word/Excel 생성
├── batch.py                       # 명령행 폴더 일괄 처리
├── requirements.txt
├── run_local.bat                  # Windows 웹앱 실행
├── run_batch.bat                  # Windows 일괄 처리
├── input/                         # 기본 입력 폴더
├── templates/report_template.docx # Word 보고서 양식
├── output/                        # 로컬 생성 결과
├── examples/                      # 실행 결과 예시
└── tests/                         # 계산·검증 자동 테스트
```

## 입력 엑셀 형식

제공된 `production_A.xlsx`, `production_B.xlsx`, `production_C.xlsx`의 `생산실적` 시트를 확인했습니다. 각 파일은 헤더 1행과 2026-11-02~2026-11-30 데이터 21행이며 열은 다음 7개입니다.

| 필수 열 | 설명 |
|---|---|
| 일자 | 생산 기준일 |
| 생산라인 | 생산라인명 |
| 품목 | 생산 품목 |
| 계획수량 | 계획 생산수량 |
| 생산수량 | 실제 생산수량 |
| 불량수량 | 불량 수량 |
| 정지시간(분) | 설비 정지시간(분) |

헤더의 공백을 제거하고 일부 일반적인 한국어·영어 별칭을 허용합니다. 첫 시트의 헤더를 읽습니다. 읽을 수 없는 파일, 필수 열 누락, 결측·잘못된 숫자/날짜, 음수 값, 불량수량이 생산수량보다 큰 행은 사용자에게 알리고 해당 행을 분석에서 제외합니다. 값이 완전히 같은 실적 행은 최초 1건만 남기고 중복을 기록합니다.

## Windows 로컬 설치 및 웹앱 실행

1. [Python 3.13](https://www.python.org/downloads/)을 설치하고 설치 화면에서 **Add Python to PATH**를 선택합니다.
2. `run_local.bat`을 더블클릭합니다. 최초 실행 시 `.venv` 가상환경을 만들고 라이브러리를 설치합니다. 업로드 파일이 없으면 기본 `input` 폴더의 엑셀을 자동으로 불러옵니다.
3. 다른 파일을 분석하려면 브라우저 사이드바에서 업로드하거나, 로컬 폴더 경로를 입력한 뒤 **폴더에서 엑셀 탐색**을 누릅니다.
4. 기간·라인·제품 및 목표 기준을 선택합니다. KPI, 그래프, 표, 의견과 내려받는 보고서는 모두 현재 필터와 기준을 사용합니다.
5. Word 또는 Excel 다운로드 버튼을 누릅니다. 로컬 모드에서는 추가로 **output 폴더에 저장**을 눌러 둘 다 저장할 수 있습니다.

수동 실행을 선호하면 PowerShell에서 프로젝트 폴더로 이동한 뒤 다음을 실행합니다.

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
$env:MANUFACTURING_LOCAL_MODE = "1"
python -m streamlit run app.py
```

## 폴더 일괄 처리

기본으로 `input`의 `.xlsx`와 `.xlsm` 파일을 읽어 Word·Excel 결과를 `output`에 만듭니다. `run_batch.bat` 더블클릭 또는 아래 명령을 사용합니다.

```powershell
.\.venv\Scripts\python.exe batch.py
.\.venv\Scripts\python.exe batch.py --input-dir "D:\생산데이터" --output-dir "D:\생산보고서" --target-rate 96 --defect-limit 1.5
```

처리 파일, 행 단위 오류·주의 사항, 결과 경로를 콘솔에 출력합니다. 생성 파일명에는 시각이 포함되며 같은 초에 이름이 겹치면 번호를 붙여 기존 파일을 덮어쓰지 않습니다.

## 분석 기준

- 생산 달성률 = 생산수량 합계 ÷ 계획수량 합계 × 100
- 불량률 = 불량수량 합계 ÷ 생산수량 합계 × 100
- 양품수량 = 생산수량 합계 − 불량수량 합계
- 분모가 0이면 비율은 0%로 표시합니다.
- 라인·제품·기간 필터 결과를 먼저 선택한 후 집계합니다. 비율은 행별 비율의 평균이 아니라 필터된 수량 합계에서 계산합니다.
- 기본 목표는 달성률 95%, 허용 불량률 2%입니다. 사용자가 변경한 기준은 상태표시 및 Word·Excel 결과에도 반영됩니다.
- 자동 의견은 데이터에 없는 원인을 추정하지 않고, 원인 판단에 필요한 추가 확인 항목을 제안합니다.

## Word 양식 수정

`templates/report_template.docx`의 기존 글꼴·제목·배치를 기준으로 본문을 생성합니다. `{{TITLE}}`, `{{CREATED}}`, `{{PERIOD}}`, `{{OVERVIEW}}`, `{{KPI_TABLE}}`, `{{LINE_SUMMARY}}`, `{{LINE_TABLE}}`, `{{LINE_CHART}}`, `{{PRODUCT_SUMMARY}}`, `{{PRODUCT_TABLE}}`, `{{PRODUCT_CHART}}`, `{{ISSUES}}`, `{{INSIGHTS}}`, `{{ACTIONS}}` 자리표시자를 유지하면 해당 위치에 보고서 내용·표·그래프가 삽입됩니다. 템플릿의 레이아웃을 바꿀 때는 자리표시자 이름을 지우지 마세요.

## 테스트

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

샘플 3개 통합, 수량 가중 비율, 날짜·라인 필터, 결측/오류/중복 행 처리, 손상된 엑셀 파일, Word·Excel 파일 생성과 시트 구성을 검사합니다.

## GitHub 업로드

GitHub 저장소의 루트에 아래 파일과 폴더를 올립니다.

- **필수:** `app.py`, `report_engine.py`, `requirements.txt`, `templates/report_template.docx`
- **권장:** `README.md`, `.gitignore`
- **선택:** `batch.py`, `run_local.bat`, `run_batch.bat`, `tests/`
- **선택 예제:** `examples/`의 보고서 파일은 내용이 외부 공개 가능한지 확인한 뒤 올립니다.

`input/production_A.xlsx`, `input/production_B.xlsx`, `input/production_C.xlsx`는 공개 가능한 실습용 더미 데이터이므로 저장소에 포함할 수 있습니다. `.gitignore`는 이 세 파일만 허용하고 다른 입력 엑셀과 출력물은 제외합니다. 실제 회사 실적 파일이나 고객정보는 더미 데이터와 혼동하지 말고 저장소에 올리지 마세요. 더미 파일은 Streamlit Cloud 앱을 처음 열었을 때 기본 화면에 예시 분석으로 표시되며, 다른 엑셀 파일은 앱에서 직접 업로드할 수 있습니다.

1. GitHub에서 빈 저장소를 만들고, 프로젝트 폴더 **안의 파일과 폴더**를 저장소 루트에 올립니다.
2. `manufacturing_ax/` 폴더 자체를 저장소에 올려 한 단계 감싸는 구조라면 Streamlit 앱 경로는 `manufacturing_ax/app.py`입니다. 프로젝트 내용이 저장소 루트에 있으면 `app.py`를 선택합니다.
3. 프로젝트 폴더에서 다음을 실행합니다.

```powershell
git init
git add .
git commit -m "Add manufacturing production reporting app"
git branch -M main
git remote add origin https://github.com/<계정>/<저장소>.git
git push -u origin main
```

## Streamlit Community Cloud 배포

1. GitHub 저장소에 프로젝트를 올립니다.
2. Streamlit Community Cloud에서 **Create app**을 누르고 저장소·브랜치를 선택한 다음, 저장소에 맞는 앱 경로(`app.py` 또는 `manufacturing_ax/app.py`)를 지정합니다.
3. 앱을 배포하면 브라우저에서 엑셀 파일을 직접 업로드하고 결과를 다운로드할 수 있습니다.
4. Cloud 환경은 사용자 PC의 폴더에 접근할 수 없습니다. 앱의 임의 서버 경로 탐색은 기본 비활성화되어 있으며, `run_local.bat`에서만 `MANUFACTURING_LOCAL_MODE=1`로 켜집니다.

## 제한 및 주의

- 제공된 샘플 데이터는 3개 파일·각 21행으로 확인했습니다. 실제 사업장 데이터의 예외 형식은 파일 업로드 후 검증 결과를 확인하세요.
- 화면에서는 Plotly 그래프를 사용하고, Word에는 정적 그래프를 삽입합니다.
- `templates/report_template.docx`를 저장소에 포함하면 해당 회사 양식을 사용합니다. `templates/` 폴더의 대소문자 및 파일명 차이, 저장소 루트의 파일, `manufacturing_ax/templates/` 구조도 탐색합니다. 그래도 찾지 못하면 기본 Word 양식을 임시 생성해 보고서를 계속 만들고 화면에 안내합니다.
- 원본 파일은 수정하지 않습니다. 이상 행은 통합 데이터 분석에서 제외하고 검증 결과 시트에 사유를 남깁니다.
