# 기여 안내 / Contributing

고맙습니다. 작은 수정도 환영합니다. 처음이라면 [`good first issue`](https://github.com/GeunwooH/xlmerge-checksum/issues?q=is%3Aissue+is%3Aopen+label%3A%22good+first+issue%22) 라벨이 붙은 이슈부터 보세요.

## 개발 환경

파이썬 3.10 이상이 필요합니다.

```bash
git clone https://github.com/GeunwooH/xlmerge-checksum.git
cd xlmerge-checksum
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt pytest
.venv/bin/python -m pytest -q
.venv/bin/python xlmerge.py out.xlsx examples/pop-2022.csv examples/pop-2023-cp949.csv examples/pop-2024.csv --rules examples/rules.json   # check_ok=2/2
```

## 바꿀 때 지킬 것

- 코드는 `xlmerge.py` 한 파일에 있습니다. 새 의존성은 꼭 필요할 때만 추가해 주세요.
- 동작을 바꾸면 `tests/`에 테스트를 하나 넣어 주세요. `tests/data`의 합성 파일로 행 수와 합계를 손으로 센 값과 비교하는 방식이 좋습니다. 그 테스트는 고치기 전 코드에서 실패해야 합니다.
- 검산 결과(`OK`/`확인 필요`)는 이 도구의 약속입니다. 확신할 수 없는 값을 `OK`로 만드는 변경은 받지 않습니다.
- README의 한국어·영어 설명을 함께 고쳐 주세요. 한쪽만 써도 괜찮고, 나머지는 제가 채웁니다.
- CI(GitHub Actions)가 파이썬 3.10과 3.13에서 테스트를 돌립니다. 첫 PR은 제가 실행을 승인해야 돌기 시작합니다.
- PR에서는 회귀 검사(`python tests/regression/check.py`)도 돕니다. `tests/regression/cases.json`의 입력 13가지(공공데이터포털 CSV 7개는 이용허락범위 제한 없음, 나머지는 예제와 합성 파일)를 직전 릴리스 태그의 `xlmerge.py`와 지금 코드로 합친 결과의 셀을 비교하고, 셀 하나라도 다르면 실패합니다. 기본 출력을 바꾸는 것이 목적인 PR이면 본문에 그렇다고 적어 주세요.

## 첫 기여자 PR의 CI를 승인하기 전에 확인하는 것

첫 기여자의 PR은 제가 CI 실행을 승인해야 돕니다. 승인 전에 diff를 한 줄씩 읽고 아래를 확인합니다.

- 네트워크 접속(`socket`, `urllib`, `requests` 등)이나 `subprocess`·`os.system` 호출이 새로 생기지 않았는지. 테스트 안의 것만 예외입니다.
- 새 의존성(`requirements.txt`, `pyproject.toml`)이 없는지. 있으면 이유가 본문에 있는지.
- `.github/workflows/` 파일을 고치지 않았는지. 워크플로 변경은 제가 따로 합니다.
- 새 테스트가 고치기 전 코드에서 실패하고 고친 뒤 통과하는지(제가 새 venv에서 `pytest`와 `tests/regression/check.py`를 직접 돌립니다).
- 기본 출력(한국어, 기본 옵션)이 그대로인지. 회귀 검사가 셀 단위로 확인합니다.

`main`은 보호되어 있어 `test`와 `regression` 체크가 통과해야만 병합됩니다.

## 브라우저 합치기 페이지와 명령줄 결과 비교하기

[브라우저 합치기 페이지](https://geunwooh.github.io/data-portfolio/merge/)는 이 저장소의 `xlmerge.py`를 고치지 않은 사본으로 Pyodide에서 돌립니다([GeunwooH/data-portfolio](https://github.com/GeunwooH/data-portfolio)의 `merge/`). 그래서 같은 파일과 규칙이면 브라우저와 명령줄 결과가 셀 하나까지 같아야 합니다. 합치기 결과를 바꾸는 PR이라면 아래처럼 확인해 주세요.

```bash
git clone https://github.com/GeunwooH/data-portfolio.git
cp xlmerge.py ../data-portfolio/merge/xlmerge.py         # 고친 엔진을 페이지에 얹기
cd ../data-portfolio && python3 -m http.server 8000      # http://localhost:8000/merge/ 에서 공개 예제를 돌리거나 파일을 넣고 결과 내려받기

# 저장소 폴더에서, 같은 파일과 규칙을 명령줄로
.venv/bin/python xlmerge.py cli.xlsx examples/pop-2022.csv examples/pop-2023-cp949.csv examples/pop-2024.csv --rules examples/rules.json
.venv/bin/python tools/compare_xlsx.py ~/Downloads/공개예제_합친결과.xlsx cli.xlsx
# sheets same=True (4)  cells=201  diff=0  merges same=True
```

`compare_xlsx.py`는 시트 이름, 값이 있는 셀, 병합 범위를 비교하고, 하나라도 다르면 다른 셀을 보여 주며 종료 코드 1을 냅니다. 파일 순서가 다르면 `원본 행` 순서도 달라지니 페이지에 넣은 순서대로 명령줄에 적어 주세요. PR 본문에 어떤 파일로 비교했는지와 이 한 줄을 적어 주세요. 새 명령줄 옵션은 페이지 화면에 아직 없을 수 있습니다. 그때는 옵션 없이 비교하면 됩니다.

## 버그 신고

어떤 파일에서 어떤 결과가 나왔는지(명령, 출력, 가능하면 공개해도 되는 작은 예제 파일)를 적어 주세요. 개인정보가 든 파일은 올리지 마세요.

---

## English

Thanks, small fixes are welcome. Issues labelled [`good first issue`](https://github.com/GeunwooH/xlmerge-checksum/issues?q=is%3Aissue+is%3Aopen+label%3A%22good+first+issue%22) are a good place to start.

Setup: Python 3.10+, then the commands above (`pip install -r requirements.txt pytest`, `python -m pytest -q`).

- All code lives in `xlmerge.py`; please avoid new dependencies unless needed.
- A behaviour change needs a test in `tests/` that fails on the old code.
- Never turn an uncertain value into `OK` on the checksum sheet; that promise is the point of the tool.
- Update the README in Korean and/or English; I can fill in the other language.
- CI runs on Python 3.10 and 3.13; I approve the first run of a first-time contributor's PR.
- Pull requests also run the regression check (`python tests/regression/check.py`): the 13 cases in `tests/regression/cases.json` (7 data.go.kr CSVs with no reuse restriction, plus examples and synthetic files) are merged by the latest release tag's `xlmerge.py` and by your code, and any cell difference fails the job. If changing the default output is the point of your PR, say so in the description.

**Before approving CI for a first-time contributor.** I read the diff line by line and check: no new network access (`socket`, `urllib`, `requests`, ...) or `subprocess`/`os.system` calls outside tests; no new dependencies (or the reason is in the description); no changes under `.github/workflows/`; the new test fails on the old code and passes with the change (I rerun `pytest` and `tests/regression/check.py` in a fresh venv); default output (Korean, default options) is unchanged. `main` is protected: the `test` and `regression` checks must pass before a merge.

**Checking the browser merge page against the CLI.** The [browser merge page](https://geunwooh.github.io/data-portfolio/merge/) runs an unchanged copy of `xlmerge.py` in Pyodide (`merge/` in [GeunwooH/data-portfolio](https://github.com/GeunwooH/data-portfolio)), so the same files and rules must give the same workbook in both, cell for cell. If your PR changes merge results: copy your `xlmerge.py` into `data-portfolio/merge/`, serve that repo with `python3 -m http.server 8000`, merge at `http://localhost:8000/merge/` and download the result, merge the same files in the same order with the CLI, then run `python tools/compare_xlsx.py browser.xlsx cli.xlsx`. It compares sheet names, non-empty cells and merged ranges, prints differing cells and exits 1 on any difference. Put the input files and its output line (`diff=0`) in the PR description. New CLI flags may not be in the page yet, so compare without them.

Bug reports: the command, its output, and if possible a small file that can be shared publicly. Please don't attach files with personal data.
