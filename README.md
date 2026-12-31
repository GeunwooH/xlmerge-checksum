# xlmerge-checksum

여러 엑셀(.xlsx)·CSV 파일을 **한 통합 문서로 합치고**, 합친 결과가 원본과 맞는지 보여 주는 **`검산` 시트**를 함께 만드는 파이썬 스크립트입니다.

[English below](#english)

**설치 없이 해 보기:** [브라우저 데모](https://geunwooh.github.io/data-portfolio/merge/)에 파일을 끌어다 놓으면 같은 코드가 브라우저 안(Pyodide)에서 돌아 검산 시트가 붙은 .xlsx를 내려받을 수 있습니다. 파일은 어떤 서버에도 올라가지 않습니다. 파일이 없어도 "공개 예제로 바로 합치기" 버튼 한 번으로 이 저장소의 예제 결과를 볼 수 있습니다.

같은 사람이 만든 도구: [pdf2xlsx-checksum](https://github.com/GeunwooH/pdf2xlsx-checksum) (PDF 표 → 엑셀 + 검산 시트), [webxl-checksum](https://github.com/GeunwooH/webxl-checksum) (공개 웹 표 → 엑셀 + 검산 시트, robots.txt 준수)

## 1분 안에 해 보기

UTF-8과 CP949가 섞인 공개 예제 CSV 3개(`examples/`)를 한 파일로 합칩니다. 빈 폴더에서 아래 네 줄을 그대로 붙여 넣으세요(macOS·Linux, Python 3.10 이상). 맥(M4, Python 3.15, pip 캐시 없음)에서 가상환경 만들기부터 결과 파일까지 4초 걸렸습니다(2026-12-23 측정). Windows는 아래 [설치](#설치)의 zip을 쓰세요.

```bash
python3 -m venv .venv
.venv/bin/pip install -q https://github.com/GeunwooH/xlmerge-checksum/releases/download/v0.1.11/xlmerge_checksum-0.1.11-py3-none-any.whl
for f in pop-2022.csv pop-2023-cp949.csv pop-2024.csv rules.json; do curl -sLO https://raw.githubusercontent.com/GeunwooH/xlmerge-checksum/v0.1.11/examples/$f; done
.venv/bin/xlmerge out.xlsx pop-2022.csv pop-2023-cp949.csv pop-2024.csv --rules rules.json
# out.xlsx: rows_in=19 duplicates=1 rows_out=18 needs_check=0 check_ok=2/2
```

![빈 폴더에서 위 명령을 실행한 결과 엑셀의 앞부분](docs/quickstart.png)

### 긴 주문번호는 텍스트로 보존하기

주문번호처럼 계산하지 않을 값은 합치기 **전에** 규칙 파일에서 `text`로 지정하세요. 다음 예제는 위에서 설치한 가상환경을 사용합니다.

```bash
printf 'order_id,amount\n123456789012345678,60\n123456789012345679,40\n' > long-orders.csv
printf '%s\n' '{"types":{"order_id":"text"}}' > id-as-text.json
.venv/bin/xlmerge orders.xlsx long-orders.csv --rules id-as-text.json --lang en
```

`Merged` 시트의 두 주문번호는 서로 다른 문자열로 남고, `amount`는 숫자로 남아 합계는 100입니다. 이 규칙 없이 실행하면 두 번호가 같은 숫자로 저장되어도 `check_ok=3/3`이 나옵니다. 검산은 행 수와 숫자 합계를 비교할 뿐, 식별번호가 한 자리도 바뀌지 않았다는 뜻은 아닙니다. 입력 파일에서 이미 반올림된 번호는 복원할 수 없습니다.

## 누구를 위한 도구인가요

- 지점·월·담당자별로 따로 받은 엑셀·CSV를 매달 한 파일로 복사해 붙이는 사무·회계 담당자
- 공공데이터포털처럼 CP949와 UTF-8 CSV가 섞여 있어 엑셀로 열면 한글이 깨지는 파일을 합쳐야 하는 사람
- 합친 뒤 "빠진 행이나 두 번 들어간 행이 없나"를 증명해야 하는 사람: `검산` 시트가 원본별 행 수와 숫자 합계를 다시 세어 원본 - 중복 = 취합을 확인합니다.

이럴 때는 맞지 않습니다: 옛 `.xls` 파일, 제목과 머리글을 구분하기 어려운 서식, 계산이 저장되지 않은 수식(아래 [한계](#한계)를 보세요).

## 무엇을 하나요

- `.csv` `.tsv` `.txt` `.xlsx` `.xlsm` 파일, 또는 그 파일이 든 폴더를 받아 `취합` 시트 하나로 이어 붙입니다. 엑셀 파일은 모든 시트를 읽습니다.
- 파일마다 글자 인코딩(UTF-8, CP949/EUC-KR, BOM이 있는 UTF-16)과 구분자(쉼표, 탭, 세미콜론, 세로줄)를 알아냅니다. 엑셀에서 "유니코드 텍스트"로 저장한 탭 구분 `.txt` 파일도 읽을 수 있습니다.
- 규칙 파일(`rules.json`)로 파일마다 다른 열 이름을 한 이름으로 맞춥니다. 예: `업체명`, `고객` → `거래처`.
- `1,234`, `(5,000)`, `△1,200`, `7500원`을 엑셀 숫자로 저장합니다. `001` 같은 코드는 글자로 둡니다. 날짜(`2026.11.20`, `2026년 1월 2일`, 엑셀 일련번호)를 날짜로 바꿉니다.
- 중복 행(기본: 모든 열 값이 같은 행)은 처음 나온 것만 남기고 `중복` 시트로 옮깁니다. 어느 행과 겹쳤는지도 적습니다. 고유번호 열이 없는 자료는 값이 같아도 서로 다른 기록일 수 있습니다(날짜·지역·건수만 있는 사고 기록 1,449행에서 1,315행이 중복으로 빠짐). 이럴 때는 `--no-dedupe`나 `--dedupe-on 주문번호`처럼 기준 열을 정하세요.
- 숫자로 바꿀 수 없는 값이나 필수 열이 빈 행은 지우지 않고 `확인 필요` 열에 이유를 적고 빨갛게 칠합니다.
- 모든 행에 `원본 파일`과 `원본 행` 번호를 붙여, 엑셀에서 원본으로 바로 찾아갈 수 있습니다.

## 설치

**파이썬 없이 Windows에서:** [릴리스](https://github.com/GeunwooH/xlmerge-checksum/releases/latest)의 `xlmerge-<버전>-windows-x64.zip`을 풀고, 합칠 파일들을 `drop-files-here.bat` 위에 끌어다 놓으면 같은 폴더에 `합친결과.xlsx`가 생깁니다. 서명하지 않은 exe라 처음 실행할 때 SmartScreen 경고가 뜰 수 있습니다. 함께 올린 `.sha256` 값과 `Get-FileHash` 결과가 같은지 확인한 뒤 **추가 정보 → 실행**을 누르세요. 그림과 함께 [docs/windows.md](docs/windows.md)에 정리했습니다.

파이썬으로 쓰려면 3.10 이상과 openpyxl만 있으면 됩니다. 아직 PyPI에는 올리지 않았고, GitHub 태그에서 바로 설치합니다. `@v0.1.11`처럼 태그를 붙이면 같은 버전이 설치되고, 버전별 변경 사항은 [CHANGELOG.md](CHANGELOG.md)에 있습니다.

```bash
pip install "git+https://github.com/GeunwooH/xlmerge-checksum@v0.1.11"
xlmerge 결과.xlsx 1월.csv 2월.csv 3월.xlsx
```

git이 없는 PC에서는 릴리스에 올려 둔 wheel 파일 주소로 설치합니다.

```bash
pip install https://github.com/GeunwooH/xlmerge-checksum/releases/download/v0.1.11/xlmerge_checksum-0.1.11-py3-none-any.whl
```

clone해서 쓸 수도 있습니다.

```bash
git clone https://github.com/GeunwooH/xlmerge-checksum.git
cd xlmerge-checksum
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python xlmerge.py 결과.xlsx 폴더/
```

## 사용법

```bash
xlmerge 결과.xlsx 입력1.csv 입력2.xlsx            # 같은 이름의 열끼리 합침
xlmerge 결과.xlsx 매출폴더/ --rules rules.json    # 열 이름 맞춤, 형식, 중복 기준을 규칙으로
xlmerge 결과.xlsx a.csv b.csv --dedupe-on 주문번호  # 주문번호가 같으면 중복
```

| 옵션 | 뜻 |
|---|---|
| `--rules` | 규칙 JSON 파일. 아래 예 참고. |
| `--dedupe-on` | 중복을 판단할 열(쉼표로 구분). 기본은 모든 열. |
| `--no-dedupe` | 중복 행을 지우지 않습니다. |
| `--lang ko` / `--lang en` | 시트 이름, 도구가 붙이는 머리글, 확인 메시지와 명령줄 입력 오류의 언어를 고릅니다. 기본값은 한국어(`ko`)입니다. 원본과 규칙 파일의 열 이름은 그대로 둡니다. |
| `--json` | 검산 결과를 JSON으로 출력합니다. |

실행이 끝나면 다음처럼 출력합니다. 검산이 하나라도 어긋나면 종료 코드 1, 입력 문제는 2입니다. 입력 파일이나 `--rules`에 지정한 파일이 없으면 해당 파일 이름을 표시합니다.

```
결과.xlsx: rows_in=19 duplicates=1 rows_out=18 needs_check=0 check_ok=2/2
  인구: 원본 7,733,080,628 - 중복 1,410,710,000 = 취합 6,322,370,628
```

### 규칙 파일 예 (`examples/rules.json`)

```json
{
  "columns": {"국가": ["Country Name", "국가명", "country"],
              "국가코드": ["Country Code", "코드", "iso3"],
              "연도": ["Year", "year"],
              "인구": ["Value", "인구(명)", "population"]},
  "types": {"연도": "text", "인구": "number"},
  "required": ["국가코드", "연도", "인구"],
  "dedupe_on": ["국가코드", "연도"],
  "group_by": [["연도"]],
  "sum": ["인구"]
}
```

| 키 | 뜻 |
|---|---|
| `columns` | 최종 열 이름과 그 별칭. 이 키가 있으면 여기 적은 열만 남기고 나머지는 검산 시트의 `매핑 안 된 열`에 적습니다. 공백·밑줄·괄호와 대소문자는 무시하고 비교합니다. 별칭에 `*`를 쓰면 여러 이름에 한꺼번에 맞춥니다(예: 달마다 바뀌는 `2026년01월_계`, `2026년02월_계`에는 `"*_계"`). |
| `types` | `number`, `date`, `text`. 적지 않은 열은 모든 값이 숫자일 때 숫자로 봅니다. |
| `required` | 비어 있으면 `확인 필요`로 표시할 열 |
| `dedupe_on` | 중복 기준 열 |
| `group_by` | 열 묶음마다 `요약_<열>` 시트(건수·합계)를 만듭니다. 중복은 빼고 셉니다. |
| `sum` | 검산과 요약에서 합계를 낼 열. 적지 않으면 숫자 열 전부. |

## `검산` 시트 읽는 법

| 열 | 뜻 |
|---|---|
| 원본, 인코딩 | 파일 이름(엑셀은 `파일:시트`)과 읽은 인코딩 |
| 읽은 행, 중복 제거 행, 취합 행 | 원본에서 읽은 데이터 행 수, 그중 중복으로 뺀 수, 남은 수 |
| 확인 필요 행 | 남은 행 가운데 숫자·날짜 변환에 실패했거나 필수 값이 빈 행 수 |
| `<열> 원본 합계 / 중복 합계 / 취합 합계` | 숫자 열마다 원본 합계, 중복으로 뺀 합계, 남은 합계 |

아래쪽 표는 **저장한 `취합` 시트를 다시 읽어 센 값**이 `원본 - 중복`과 같은지 봅니다. 행 수와 숫자 열 합계마다 `OK` 또는 `불일치`가 나옵니다. 합계는 소수점 오차가 없도록 10진수로 더합니다.

공개 예제(`examples/`: 세계은행 국가별 인구 2022~2024, 그중 2023년 파일은 CP949·쉼표 숫자·중복 1행)로 만든 결과:

| 원본 | 인코딩 | 읽은 행 | 중복 제거 행 | 취합 행 | 인구 원본 합계 | 인구 중복 합계 | 인구 취합 합계 |
|---|---|---|---|---|---|---|---|
| pop-2022.csv | utf-8 | 6 | 0 | 6 | 2,105,827,330 | 0 | 2,105,827,330 |
| pop-2023-cp949.csv | cp949 | 7 | 1 | 6 | 3,518,043,786 | 1,410,710,000 | 2,107,333,786 |
| pop-2024.csv | utf-8 | 6 | 0 | 6 | 2,109,209,512 | 0 | 2,109,209,512 |
| 합계 | | 19 | 1 | 18 | 7,733,080,628 | 1,410,710,000 | 6,322,370,628 |

실제 공공 데이터 사례: 행정안전부 주민등록 인구통계에서 그대로 받은 시도별 월간 출생등록 CSV 12개(CP949, 열 이름이 "2026년01월_계"처럼 달마다 다름)를 규칙 파일 하나로 합쳤습니다. 211행, 검산 4/4 OK. 입력 zip·규칙·결과는 [포트폴리오 사례 H](https://geunwooh.github.io/data-portfolio/#h)에 있습니다.

인코딩 감지 실측: 2026-12-21에 공공데이터포털에서 받은 CSV 18개(CP949 16개, UTF-8 2개, 가장 큰 파일 22MB·227,102행)를 넣었을 때 잘못 판정한 파일은 0개였습니다. CP949 3개와 UTF-8 1개가 섞인 약국 현황 CSV를 합친 예: [CSV 한글 깨짐: 인코딩이 섞인 CSV 합치기](https://geunwooh.github.io/data-portfolio/csv-korean-encoding-merge.html). 도구 없이 pandas만으로 파일마다 인코딩을 골라 읽는 코드와 `latin1` 함정은 [velog 글](https://velog.io/@geunwooh/CSV-%EC%97%AC%EB%9F%AC-%EA%B0%9C-%ED%95%A9%EC%B9%A0-%EB%95%8C-%ED%95%9C%EA%B8%80-%EA%B9%A8%EC%A7%90-%ED%8C%8C%EC%9D%BC%EB%A7%88%EB%8B%A4-%EC%9D%B8%EC%BD%94%EB%94%A9%EC%9D%B4-%EB%8B%A4%EB%A5%BC-%EB%95%8C-pandas%EB%A1%9C-%ED%95%A9%EC%B9%98%EB%8A%94-%EB%B2%95)에 정리했습니다.

공개 CSV 10개 실측(2026-12-21): 공공데이터포털 CP949 CSV 10개를 원본과 따로 대조했고, v0.1.2에서 나온 실패 1건(`-`가 섞인 숫자 열)은 v0.1.3에서 고쳤습니다. 파일별 결과는 [ACCURACY.md](ACCURACY.md)에 있습니다.

## 한계

- 엑셀 수식 셀은 마지막으로 저장된 계산값을 읽습니다. 한 번도 엑셀에서 열어 저장하지 않은 수식은 빈 값이 됩니다.
- 첫 5개 비어 있지 않은 행 안에서 여러 칸의 머리글을 찾으면 앞의 한 칸짜리 제목을 건너뛰고, 검산 시트에 원본 행 번호를 남깁니다. 구분이 모호하면 첫 비어 있지 않은 행을 사용합니다.
- `.xls`(옛 형식)는 읽지 않습니다. 엑셀에서 `.xlsx`로 다시 저장해 주세요.

## 개발

```bash
.venv/bin/pip install pytest
.venv/bin/python -m pytest -q
.venv/bin/python tests/regression/check.py   # 직전 릴리스와 결과 셀 비교 / compare with the previous release
```

테스트는 손으로 센 합계와 비교합니다(`tests/data`의 합성 매출 파일 4개: UTF-8 CSV, CP949 탭 구분, 엑셀, UTF-16 탭 구분). 중복 제거, CP949 읽기, 열 이름 맞춤, 괄호 음수, 검산 다시 세기를 하나씩 망가뜨리면 테스트가 실패하는 것을 확인했습니다.

기여: 버그 신고와 수정 제안을 환영합니다. 개발 환경과 규칙은 [CONTRIBUTING.md](CONTRIBUTING.md)에 있고, 처음이라면 [good first issue](https://github.com/GeunwooH/xlmerge-checksum/issues?q=is%3Aissue+is%3Aopen+label%3A%22good+first+issue%22)부터 보세요. 첫 외부 기여(UTF-16 읽기, #2)는 v0.1.2에 들어갔습니다.

감사: [@Sonike](https://github.com/Sonike) (BOM이 있는 UTF-16 CSV·TXT 읽기, [#2](https://github.com/GeunwooH/xlmerge-checksum/pull/2)), [@smrdhe](https://github.com/smrdhe) (머리글 위 제목 줄 건너뛰기, [#6](https://github.com/GeunwooH/xlmerge-checksum/pull/6)), [@kumailx051](https://github.com/kumailx051) (결과 시트 영어 라벨 `--lang en`, [#5](https://github.com/GeunwooH/xlmerge-checksum/pull/5)), [@AAD0098](https://github.com/AAD0098) (`--lang en` 명령줄 오류 영어, [#9](https://github.com/GeunwooH/xlmerge-checksum/pull/9))

라이선스: MIT

---

## English

**Try it in a minute** (3 CSVs → one xlsx): run the four lines under [1분 안에 해 보기](#1분-안에-해-보기) in an empty folder; measured 4 s on a Mac from an empty folder with no pip cache.

`xlmerge` merges many Excel/CSV files into one workbook and adds a **checksum sheet (`검산`)** that reconciles row counts and numeric totals.

**Keep long IDs as text:** In the [copyable two-row example](#긴-주문번호는-텍스트로-보존하기), `123456789012345678` and `123456789012345679` are different orders. Without a rule they end up as the same number in the saved workbook, even though the CLI reports `check_ok=3/3`. Set `{"types":{"order_id":"text"}}` **before merging** to preserve both IDs exactly. The amounts stay numeric and still total 100. This cannot recover digits already rounded in the source file.

**Try it without installing:** the [browser demo](https://geunwooh.github.io/data-portfolio/merge/) runs the same code in your browser (Pyodide). Files never leave your machine. A one-click button merges the public example below.

**Who is this for:** office and accounting staff who paste monthly or per-branch Excel/CSV files into one sheet by hand; anyone merging Korean public-data CSVs where CP949 and UTF-8 files are mixed and Excel shows broken Hangul; anyone who has to show that no row was lost or counted twice (the `검산` sheet re-counts rows and numeric totals per source). Not a fit: old `.xls` files, layouts whose title and header cannot be distinguished, formulas that were never calculated and saved.

**Windows without Python:** unzip `xlmerge-<version>-windows-x64.zip` from the [latest release](https://github.com/GeunwooH/xlmerge-checksum/releases/latest) and drop the files to merge on `drop-files-here.bat`; `합친결과.xlsx` appears in the same folder. The exe is not code-signed, so SmartScreen may warn on first run: compare `Get-FileHash <zip> -Algorithm SHA256` with the `.sha256` file from the same release, then choose More info → Run anyway. Guide with screenshots (Korean): [docs/windows.md](docs/windows.md).

**Install:** Python 3.10+. Not on PyPI yet; pip installs straight from a GitHub tag, so `@v0.1.11` pins the version (changes per version: [CHANGELOG.md](CHANGELOG.md)). No git on the machine? `pip install https://github.com/GeunwooH/xlmerge-checksum/releases/download/v0.1.11/xlmerge_checksum-0.1.11-py3-none-any.whl`

- Reads `.csv/.tsv/.txt/.xlsx/.xlsm` files or folders. Detects the delimiter and encoding per file (UTF-8, CP949 or UTF-16 with a BOM), including Excel’s tab-separated Unicode Text exports.
- Maps different header names to one column with `rules.json` (`columns`; an alias may use `*`, e.g. `"*_계"` for monthly headers like `2026년01월_계`), converts numbers like `1,234`, `(5,000)`, `7500원` and dates.
- Removes duplicate rows (all columns by default, or `--dedupe-on`) and moves them to a `중복` sheet with a pointer to the kept row. If your rows have no ID column, identical rows may be real separate records: merging two days of NYC Open Data crash records with only date, borough and counts removed 1,315 of 1,449 rows this way. Use `--no-dedupe` (all 1,449 rows, injured 362 + 430 = 792, 3/3 OK) or `--dedupe-on` with a real key.
- Rows that fail conversion are kept and marked in `확인 필요` with the reason.
- The `검산` sheet lists, per source: rows read, duplicates removed, rows kept, and for each numeric column the source total, duplicate total and merged total. It then re-reads the saved merged sheet and checks `source - duplicates == merged` for the row count and every numeric total (decimal arithmetic). Exit code 1 if any check fails.

```bash
pip install "git+https://github.com/GeunwooH/xlmerge-checksum@v0.1.11"
xlmerge out.xlsx examples/pop-2022.csv examples/pop-2023-cp949.csv examples/pop-2024.csv --rules examples/rules.json
# out.xlsx: rows_in=19 duplicates=1 rows_out=18 needs_check=0 check_ok=2/2
```

**Workbook and CLI language** — Add `--lang en` to the example command to get `Merged`, `Checksum`, `Duplicates` and `Summary_연도` sheets with English headers and review notes (v0.1.6+). Command-line input errors are also in English (v0.1.7+). Column names from your files and rules stay unchanged. Omit the flag or use `--lang ko` for Korean. A missing input file or `--rules` file is reported by name and exits with code 2.

Example data: World Bank population (SP.POP.TOTL) for six countries, 2022–2024; the 2023 file is CP949 with Korean headers and one duplicate row.

Real public-data case: 12 monthly CSVs of Korean birth registrations by province, downloaded as-is (CP949, column names change every month), merged with one rules file: 211 rows, 4/4 checks OK. Inputs, rules and result: [portfolio case H](https://geunwooh.github.io/data-portfolio/#h). How the checksum sheet works and where an OK can still hide a mistake (English): [A checksum sheet for PDF-to-Excel and CSV merges](https://dev.to/geunwooh/a-checksum-sheet-for-pdf-to-excel-and-csv-merges-5fbg).

Encoding detection check (2026-12-21): 18 CSVs downloaded from data.go.kr (16 CP949, 2 UTF-8; largest 22 MB, 227,102 rows) were all detected correctly. Worked example with mixed encodings: [csv-korean-encoding-merge](https://geunwooh.github.io/data-portfolio/csv-korean-encoding-merge.html) (Korean, English summary at the end). Plain pandas version without this tool (Korean): [velog post](https://velog.io/@geunwooh/CSV-%EC%97%AC%EB%9F%AC-%EA%B0%9C-%ED%95%A9%EC%B9%A0-%EB%95%8C-%ED%95%9C%EA%B8%80-%EA%B9%A8%EC%A7%90-%ED%8C%8C%EC%9D%BC%EB%A7%88%EB%8B%A4-%EC%9D%B8%EC%BD%94%EB%94%A9%EC%9D%B4-%EB%8B%A4%EB%A5%BC-%EB%95%8C-pandas%EB%A1%9C-%ED%95%A9%EC%B9%98%EB%8A%94-%EB%B2%95).

Public CSV check (2026-12-21): 10 CP949 CSVs from data.go.kr, each re-checked against an independent read; one failure in v0.1.2 (a count column with `-` for "none" was read as text) is fixed in v0.1.3. Per-file results: [ACCURACY.md](ACCURACY.md).

Related tool by the same author: [pdf2xlsx-checksum](https://github.com/GeunwooH/pdf2xlsx-checksum) (PDF tables to Excel with a checksum sheet) and [webxl-checksum](https://github.com/GeunwooH/webxl-checksum) (public web tables to Excel with a checksum sheet, robots.txt-respecting).

Contributing: bug reports and fixes are welcome; see [CONTRIBUTING.md](CONTRIBUTING.md) and the [good first issues](https://github.com/GeunwooH/xlmerge-checksum/issues?q=is%3Aissue+is%3Aopen+label%3A%22good+first+issue%22).

Thanks: [@Sonike](https://github.com/Sonike) (reading UTF-16 CSV/TXT files with a BOM, [#2](https://github.com/GeunwooH/xlmerge-checksum/pull/2)), [@smrdhe](https://github.com/smrdhe) (skipping title lines above the header, [#6](https://github.com/GeunwooH/xlmerge-checksum/pull/6)), [@kumailx051](https://github.com/kumailx051) (English workbook labels with `--lang en`, [#5](https://github.com/GeunwooH/xlmerge-checksum/pull/5)), [@AAD0098](https://github.com/AAD0098) (English CLI input errors with `--lang en`, [#9](https://github.com/GeunwooH/xlmerge-checksum/pull/9))

License: MIT

For files with a title above the header, xlmerge looks for a multi-cell header within the first five non-empty rows and records skipped source row numbers on the checksum sheet. When ambiguous, it keeps the first non-empty row.
