# 정확도 시험 기록 (2026-12)

공개 자료를 넣어 돌린 결과를 그대로 적습니다. 검산 `OK`는 "취합 시트를 다시 세면 원본 - 중복과 같다"는 뜻이고, 원본을 맞게 읽었다는 보장은 아닙니다. 그래서 아래 시험은 원본 CSV를 도구와 별개로(`csv` 모듈 + CP949) 다시 읽어, 숫자가 90% 이상인 열마다 숫자 개수와 합계를 결과 엑셀과 맞춰 봤습니다.

## 공공데이터포털 CSV 10개 (2026-12-21, v0.1.2 → v0.1.3)

모두 [공공데이터포털](https://www.data.go.kr) 파일데이터에서 로그인 없이 받은 CP949 CSV입니다. 파일마다 따로 합쳤습니다(기본 설정, 규칙 없음).

| # | 자료 (공공데이터포털 번호) | 행 × 열 | 검산 | 독립 대조 | 브라우저 = 명령줄 |
|---|---|---|---|---|---|
| 1 | 한국영유아보육교육진흥원 공공형 어린이집 현황 (15003449) | 17 × 17 | 17/17 OK | 통과 | 같음 |
| 2 | 울산광역시 인구 현황 (15005995) | 122 × 14 | 12/12 OK | 통과 | 같음 |
| 3 | 기상청 관광코스별 관광지 날씨 지점 (15007097) | 2,785 × 11 | 8/8 OK | 통과 | 같음 |
| 4 | 서울 광진구 체육시설 (15015554) | 3 × 9 | 3/3 OK | 통과 (`정원` 열의 "강좌별 다름"은 글자로 둠) | 같음 |
| 5 | 한국전력공사 지역별 전기차 충전소 (15039765) | 17 × 11 | 11/11 OK | 통과 | 같음 |
| 6 | 한국도로공사 휴게소 차량정비 시설 (15043715) | 226 × 7 | 5/5 OK | 통과 | 같음 |
| 7 | 한국도로공사 휴게소 주차장 (15043716) | 215 × 7 | 5/5 OK | 통과 | 같음 |
| 8 | 서울교통공사 역사 공중화장실 (15044453) | 304 × 36 | v0.1.2 12/12 OK → v0.1.3 14/14 OK | **v0.1.2 실패 → v0.1.3 통과** | 같음 |
| 9 | 보건복지부 병원·의원 수 시도별 (15127855) | 170 × 15 | 15/15 OK | 통과 | 같음 |
| 10 | 부산 해운대구 도서관 신착도서 (3075601) | 1,416 × 7 | 3/3 OK | 통과 | 같음 |

- **8번 실패(고침)**: `남성용-소변기수` 열 304칸 중 3칸이 `  -  `(없음 표시)였습니다. v0.1.2는 이 3칸 때문에 열 전체를 글자로 보고 합계(1,478)를 검산에서 뺐습니다. 검산은 남은 열끼리만 비교해 `OK`였고, 독립 대조에서 "원본 숫자 301개 / 결과 숫자 셀 0개"로 드러났습니다. v0.1.3은 `-` 한 글자 칸을 숫자 판정에서 빼고 그대로 둡니다. `남성용-장애인용소변기수` 열도 같은 이유로 살아나 검산 항목이 12개에서 14개로 늘었습니다.
- 8번은 `연번`이 다른데 나머지가 모두 같은 행이 없어, 기본 중복 제거(모든 열 기준)는 1행만 지웠습니다. 실제로 원본에 완전히 같은 행이 1개 있었습니다.
- 브라우저 = 명령줄: [합치기 페이지](https://geunwooh.github.io/data-portfolio/merge/)(Pyodide, macOS WebKit)에서 같은 파일을 넣어 내려받은 엑셀이, 명령줄 v0.1.3 결과와 모든 시트의 셀 값이 같았습니다.

### 10개를 한 번에 합치기

열 구성이 모두 다른 위 10개를 한 번에 넣으면(규칙 없음), 열 81개짜리 표 하나에 5,275행을 읽어 중복 1행을 빼고 5,274행이 남았고 검산은 82/82 `OK`였습니다. 원본을 따로 읽어 파일별 행 수와 숫자 열 합계를 대조한 결과 어긋난 곳이 0곳이었습니다. 합치기 페이지에서는 6.0초가 걸렸고, 내려받은 엑셀은 명령줄 결과와 셀 72,525개가 모두 같았습니다. 열 이름이 서로 다른 자료를 맞추려면 규칙 파일(`columns`)을 쓰세요.

### 형식·인코딩이 섞인 경우

7번(휴게소 주차장, 215행)을 셋으로 나눠 엑셀 "CSV UTF-8"(BOM, CRLF) 100행, `.xlsx` 55행(숫자 칸), CP949 CSV 66행으로 저장하고, 앞 두 파일이 6행씩 겹치게 만들어 합쳤습니다. 221행을 읽어 겹친 6행을 빼고 215행이 남았고, 네 숫자 열 합계가 원본 하나를 그대로 합친 결과(합계 45,068, 대형 10,545, 소형 32,959, 장애인 1,564)와 같았습니다. 검산 5/5 `OK`.

### 파일마다 합계 행이 있는 경우 (v0.1.4)

지점 파일 맨 아래에 `합계 3,000` 행이 있으면 v0.1.3까지는 이 행도 데이터로 합쳐 금액이 6,000이 되었고, 검산은 원본(6,000)과 취합(6,000)이 같아 `OK`였습니다. 검산은 "합치면서 잃거나 두 번 센 행이 없는가"를 보는 것이라 원본 안의 합계 행은 잡지 못합니다. v0.1.4는 첫 글자 칸이 `합계`·`소계`·`총계`·`계`·`Total`인 행을 `확인 필요`로 표시합니다(지우지는 않음). 위 공개 CSV 10개에서는 표시가 0건이었고, 결과는 v0.1.3과 같았습니다. 엑셀에서 한 번도 저장하지 않은 `=SUM()` 합계 행은 값이 비어 있어 합계에 들어가지 않습니다.

### 머리글 위에 제목 줄이 있는 경우 (v0.1.5)

`2026년 1월 매출` 한 줄 아래에 `지점,금액` 머리글이 있는 CSV는 v0.1.4까지 제목 줄을 머리글로 읽어 숫자 열이 사라졌습니다(합계 없음, 검산은 행 수만 비교해 `OK`). 탭으로 나눈 TSV는 구분자까지 잘못 골라 모든 행이 한 칸이 됐습니다(@smrdhe가 #3에서 재현). v0.1.5는 처음 5줄 안에서 여러 칸짜리 머리글을 찾아 제목 줄을 건너뛰고 `검산` 시트에 `제목 줄 건너뜀`과 원본 행 번호를 남깁니다. 같은 파일이 2행, 금액 3,000, 검산 2/2가 됩니다. 위 공개 CSV 10개는 하나씩·한꺼번에 모두 v0.1.4와 셀 하나까지 같았고, 한 열짜리 파일과 첫 데이터 행이 비어 있는 파일도 그대로였습니다.

### 영어 라벨 (v0.1.6)

`--lang en`(@kumailx051, #5)을 넣은 뒤 옵션 없이 돌린 결과가 v0.1.5와 같은지 네 가지 입력으로 비교했습니다. 공개 예제 인구 CSV 3개, 형식이 섞인 판매 파일 3개(CSV·CP949 TSV·xlsx, 규칙 파일 포함), UTF-16 TXT와 CSV, 중복 제거를 끈 경우 모두 셀 하나까지 같았습니다(201·179·110·198셀). `--lang en`으로 돌리면 도구가 붙이는 시트 이름·머리글·검산 항목·확인 메시지는 모두 영어가 되고, 한국어로 남는 글자는 원본 파일의 열 이름과 값, 규칙 파일의 열 이름뿐이었습니다. 브라우저 합치기 페이지(v0.1.6)도 공개 예제에서 명령줄과 같은 결과를 냈습니다.

## 실패한 입력에서 나오는 안내 (v0.1.3)

| 입력 | 명령줄 | 합치기 페이지 |
|---|---|---|
| 0바이트 CSV | v0.1.2는 0행짜리 결과를 `OK`로 만듦 → v0.1.3은 "읽을 행이 없습니다" (종료 코드 2) | 파일 목록에 넣지 않고 "빈 파일(0바이트)은 뺐습니다" 안내 |
| 머리글만 있는 CSV | "읽을 행이 없습니다" (종료 코드 2) | 같은 오류 + 확인할 점 한/영 |
| `.docx`, `.pdf`, `.xls` | "지원하지 않는 형식" (종료 코드 2) | 파일을 빼고 이유 안내. PDF는 PDF 변환 데모로, `.xls`는 `.xlsx`로 다시 저장하라고 알려 줌 |
| 인코딩을 모르는 CSV | "글자 인코딩을 읽지 못했습니다" | 같은 오류 + "CSV UTF-8로 다시 저장" 안내 |

---

# Accuracy log (English summary)

10 public CP949 CSVs from data.go.kr, merged one at a time and re-checked against an independent `csv`-module read (count and sum of every mostly-numeric column). 9 passed with v0.1.2. One failed: a subway-toilet CSV wrote "none" as `-` in 3 of 304 cells of a count column, so v0.1.2 treated the whole column as text and left its sum (1,478) out of the checksum, while the checksum sheet still said `OK`. v0.1.3 ignores lone dashes when deciding a column type; all 10 pass, and the browser page gives the same workbook as the CLI for all 10, one at a time and all at once (5,274 rows, 82/82 checks, 72,525 identical cells). v0.1.3 also stops treating an empty or header-only file as a successful merge. v0.1.4 flags per-file total rows (`합계`, `소계`, `Total`, ...) for review, since stacking files would count them twice while the checksum still says `OK`; none were flagged in the 10 public CSVs. v0.1.5 skips title lines above the header (CSV, TSV, XLSX) and lists them on the checksum sheet; the 10 public CSVs are cell-for-cell unchanged.

v0.1.6 adds `--lang en` (@kumailx051, #5). Without the flag the output equals v0.1.5 cell for cell on four input sets (the population example; mixed CSV/CP949 TSV/xlsx with rules; UTF-16 TXT plus CSV; `--no-dedupe`). With `--lang en`, the only Korean left in the workbook is column names and values from the inputs and rules.
