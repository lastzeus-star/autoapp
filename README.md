# 제조기업 생산실적 분석·업무 보고서 자동화

엑셀 생산일보를 검증·통합하고, 조건별 KPI·차트·분석 의견과 Word/Excel 보고서를 생성하는 로컬/Streamlit 웹앱입니다. 생성형 AI, API 키, 외부 데이터베이스, OCR은 사용하지 않습니다.

## 프로젝트 구성

```text
manufacturing_ax/
├── app.py
├── report_engine.py
├── batch.py
├── requirements.txt
├── README.md
├── run_local.bat
├── run_batch.bat
├── input/                     # 일괄 처리 원본 Excel
├── templates/
│   └── report_template.docx   # 회사 양식(교체 가능)
├── output/                    # 생성 결과
├── examples/
│   ├── input/                 # 실행 예제 입력 파일
│   └── output/                # 생성된 예제 보고서
└── tests/
```

## 입력 Excel 구조와 처리 기준

각 파일의 첫 번째 시트에서 아래 열을 읽습니다.

| 필수 열 | 허용 별칭 예 |
|---|---|
| 일자 | 날짜, 생산일자, 생산일 |
| 생산라인 | 라인, 생산 라인 |
| 품목 | 제품, 제품명, 품목명 |
| 계획수량 | 생산계획수량 |
| 생산수량 | 실제생산수량, 실적수량 |
| 불량수량 | 불량 수량 |
| 정지시간(분) | 정지시간, 설비정지시간(분) |

필수 열 누락, 변환할 수 없는 날짜·숫자, 빈 라인/품목은 해당 행을 제외하고 검증 시트에 이유를 기록합니다. 음수 수량/정지시간과 불량수량이 생산수량보다 큰 행도 제외합니다. 완전히 동일한 행은 첫 행만 남기며 중복 내역을 기록합니다. 다른 수량을 가진 같은 일자·라인·품목 기록은 별도 행으로 보존합니다.

달성률은 `생산수량 합계 / 계획수량 합계 × 100`, 불량률은 `불량수량 합계 / 생산수량 합계 × 100`, 양품수량은 `생산수량 - 불량수량`입니다. 분모가 0이면 비율은 0으로 표시합니다. 집계 비율은 개별 비율의 평균이 아닌 합계 수량으로 다시 계산합니다.

`examples/input/`에는 서로 다른 생산라인 데이터를 가진 실습용 Excel 3개가 포함되어 있습니다. 통합하면 63행이며 기간은 2026-11-02~2026-11-30입니다. 기준 결과는 계획 63,000, 생산 61,661, 불량 1,107, 양품 60,554, 정지 2,758분, 달성률 97.8746%, 불량률 1.7953%입니다. 이 예제에서 검증·중복 항목은 0건입니다.

## Windows 로컬 설치 및 실행

1. Python 3.13을 설치하고 설치 프로그램에서 **Add Python to PATH**를 선택합니다.
2. 프로젝트 폴더에서 `run_local.bat`을 더블클릭합니다. 최초 실행 시 `.venv` 가상환경과 의존성을 설치합니다.
3. 브라우저에서 안내된 로컬 주소(보통 `http://localhost:8501`)를 엽니다.
4. 여러 Excel 파일을 업로드하거나, **로컬 폴더** 방식에서 분석 폴더 경로를 입력합니다.
5. 기간·라인·제품·목표 기준을 설정하면 KPI, 그래프, 표, 의견이 함께 갱신됩니다. Word/Excel 다운로드 버튼으로 결과를 저장합니다.

수동 설치:

```powershell
cd manufacturing_ax
py -3.13 -m venv .venv
$env:MANUFACTURING_AX_LOCAL_MODE="1"
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
streamlit run app.py
```

## 폴더 일괄 자동화

`input` 폴더에 Excel 파일을 복사하고 `run_batch.bat`을 더블클릭합니다. 정상 파일을 통합·검증하고 `output`에 Word와 Excel 결과를 저장합니다. 파일명은 생성 시각을 포함하며 같은 초에 이미 같은 이름이 있어도 접미사를 붙여 덮어쓰지 않습니다.

명령줄에서 폴더와 기준을 지정할 수도 있습니다.

```powershell
.\.venv\Scripts\python.exe batch.py --input-dir "C:\생산일보" --output-dir "C:\분석결과" --attainment-target 98 --defect-limit 1.5
```

## 회사 Word 양식 적용

`templates/report_template.docx`는 기본 예시 양식입니다. 회사 템플릿으로 교체할 때는 필요한 제목/본문 서식과 함께 아래 자리표시자 문단을 포함하세요. 기존 템플릿의 페이지 설정·스타일·머리글 등은 유지되고 분석 값, 표, 그래프가 지정 위치에 삽입됩니다.

```text
{{REPORT_TITLE}}  {{GENERATED_AT}}  {{PERIOD}}  {{OVERVIEW}}
{{KPI_TABLE}}  {{LINE_TABLE}}  {{PRODUCT_TABLE}}  {{CHARTS}}
{{ISSUES}}  {{OPINION}}  {{ACTIONS}}  {{VALIDATION_SUMMARY}}
```

빠진 자리표시자는 해당 내용을 생략할 수 있으며, 템플릿 파일이 없으면 내장 기본 양식을 사용합니다.

## 테스트

```powershell
.\.venv\Scripts\python.exe -m pytest -q
```

## GitHub 업로드

GitHub에서 빈 저장소를 만든 뒤, 프로젝트 폴더에서 아래 명령을 실행합니다. 민감한 생산 데이터는 업로드하지 말고 `.gitignore`에 포함된 `input/`, `output/`을 확인하세요.

```powershell
git init
git add .
git commit -m "Initial manufacturing production analytics app"
git branch -M main
git remote add origin https://github.com/<사용자명>/<저장소명>.git
git push -u origin main
```

## Streamlit Community Cloud 배포

1. GitHub에 프로젝트를 올립니다.
2. Streamlit Community Cloud에서 **Create app**을 누르고 저장소, 브랜치, `manufacturing_ax/app.py`를 지정합니다.
3. 배포 앱에서는 Excel 업로드와 결과 다운로드를 이용합니다. 클라우드 환경에는 사용자 PC의 파일시스템이 없으므로 로컬 폴더 입력은 비활성화됩니다.
4. `requirements.txt`에 기재된 공개 Python 패키지만 설치됩니다. 회사 자료는 배포 저장소에 넣지 말고 앱에 직접 업로드하세요.

## 데이터와 환경에 관한 참고

이 프로젝트는 Python 3.13 기준으로 작성되었습니다. 현재 제공된 실행 환경은 Python 3.12.10이므로 자동화 테스트는 3.12.10에서 수행했으며, 3.13 검증은 별도로 완료하지 못했습니다. 분석 의견은 관측된 수치만 요약하며 원인을 추정하지 않습니다. 원인 규명은 생산일보·설비 로그·품질 기록을 추가 확인하도록 안내합니다.
