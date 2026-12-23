# Changelog

이 프로젝트의 버전별 변경 사항입니다. 형식은 [Keep a Changelog](https://keepachangelog.com/ko/1.1.0/)를 따릅니다. 모든 버전은 PyPI가 아니라 GitHub 태그로 배포됩니다: `pip install "git+https://github.com/GeunwooH/xlmerge-checksum@<태그>"`.

## [Unreleased]

## [0.1.10] - 2026-12-23
### Fixed
- 숫자를 조용히 잘못 읽거나 합계에서 빠뜨리던 입력을 고쳤습니다. 전각 숫자·쉼표(`１２３，４５６`)를 숫자로 읽고, `12 34`처럼 자리 구분이 틀린 공백 숫자와 짝이 안 맞는 괄호(`1,234)`, `(1,234`)는 숫자로 바꾸지 않고 `확인 필요`로 표시합니다. 숫자 열에 `1,234 567`, `[1,234]`, `1,234(주1)`, `1,234*`처럼 읽을 수 없는 칸이 조금 섞여 있어도 열 전체가 글자가 되어 합계가 검산에서 사라지지 않고, 그 칸만 `확인 필요`로 표시합니다.
- 머리글보다 칸이 많은 행(따옴표 없는 `1,234`가 두 칸으로 갈라진 경우)과 이름이 같은 열의 다른 값은 말없이 버리지 않고 `확인 필요`로 표시합니다.
- 엑셀 머리글이 두 줄이고 위 칸이 가로로 병합된 경우(`매출` 아래 `1분기`·`2분기`)에 `매출 1분기`·`매출 2분기` 열로 합칩니다. 전에는 둘째 줄이 데이터 행이 되어 숫자 열이 글자로 바뀌고 합계가 사라지거나 연도가 합계에 더해졌습니다.

## [0.1.9] - 2026-12-22
### Fixed
- 행이 없는 파일(머리글 한 줄뿐인 CSV, 끌어다 놓은 폴더 안의 한 줄짜리 메모 .txt)의 첫 줄이 취합 시트의 새 열과 중복 기준이 되던 문제를 고쳤습니다. 이런 파일은 검산 시트에 0행으로만 남습니다. Windows 노트북에서 메모가 든 폴더를 `drop-files-here.bat`에 놓았을 때 "그냥 메모입니다" 열이 생긴 데서 찾았습니다.

## [0.1.8] - 2026-12-22
### Added
- 파이썬 없이 쓰는 Windows 실행 파일: 릴리스에 `xlmerge-<버전>-windows-x64.zip`과 `.sha256`을 올립니다. 합칠 파일들을 `drop-files-here.bat` 위에 끌어다 놓으면 같은 폴더에 `합친결과.xlsx`가 생깁니다. GitHub Actions windows-latest에서 PyInstaller로 만들고, 같은 작업에서 회귀 케이스 13가지를 exe로 돌려 Linux 명령줄 결과와 셀 하나까지 같은지 확인합니다(`.github/workflows/windows-exe.yml`, `tests/regression/outputs.py`). 서명하지 않아 SmartScreen이 경고할 수 있고, 확인 방법은 [docs/windows.md](docs/windows.md)에 있습니다.

### Fixed
- `--rules`에 없는 파일을 주면 traceback 대신 입력 파일이 없을 때와 같은 "파일이 없습니다" 오류(종료 코드 2)를 냅니다. `--lang en`이면 영어로 나옵니다. A missing `--rules` file is reported as an input error (#13, #14, thanks @GodBoii).

## [0.1.7] - 2026-12-21
### Changed
- `--lang en`이면 명령줄 입력 오류(파일 없음, 형식, 인코딩, 빈 입력, 규칙 JSON·키, sum·group_by·중복 기준 열, OUT 확장자)와 `error:` 머리말도 영어로 나옵니다. 기본(한국어) 출력은 그대로입니다. English CLI input errors with `--lang en` (#7, #9, thanks @AAD0098).

### Added
- 회귀 검사 `tests/regression/check.py`: 입력 13가지(공공데이터포털 CSV 7개, 예제, 합성 파일)를 직전 릴리스 태그와 지금 코드로 합쳐 셀 하나라도 다르면 실패합니다. PR마다 CI에서 돕니다(#8).
- 한/영 기여 안내 `CONTRIBUTING.md`를 추가했습니다. 브라우저 합치기 페이지와 명령줄 결과를 비교하는 절차와 `tools/compare_xlsx.py`를 넣었습니다.

## [0.1.6] - 2026-12-21
### Added
- `--lang en`(파이썬에서는 `merge(..., lang="en")`)으로 시트 이름, 도구가 붙이는 머리글, 검산 항목, 확인 메시지를 영어로 씁니다. 기본값은 한국어이고 출력은 v0.1.5와 셀 하나까지 같습니다. 원본과 규칙 파일의 열 이름은 그대로 둡니다. v0.1.4·v0.1.5에서 생긴 `합계 행일 수 있음`, `제목 줄 건너뜀` 문구도 영어로 나옵니다. English workbook labels with `--lang en` (#4, #5, thanks @kumailx051).

## [0.1.5] - 2026-12-21
### Added
- 머리글 위에 제목 줄(예: `2026년 1월 매출`)이 있는 CSV·TSV·XLSX를 읽습니다. 처음 5줄 안에서 여러 칸짜리 머리글을 찾아 그 앞의 한 칸짜리 제목 줄을 건너뛰고, 건너뛴 원본 행 번호를 `검산` 시트에 `제목 줄 건너뜀`으로 남깁니다. 제목 줄 때문에 TSV 구분자를 잘못 고르던 문제도 함께 고쳤습니다. Title lines above the header are skipped and listed on the checksum sheet (#3, #6, thanks @smrdhe).

## [0.1.4] - 2026-12-21
### Added
- 첫 글자 칸이 `합계`·`소계`·`총계`·`계`·`Total`인 행을 `확인 필요`로 표시합니다. 지점별·월별 파일마다 맨 아래 합계 행이 있으면 합칠 때 숫자가 두 번 더해지기 때문입니다(합성 지점 파일에서 3,000이 6,000으로 합산되는 것을 확인, 테스트 추가). 행을 지우지는 않습니다. 공공데이터포털 CSV 10개에서는 표시가 0건이었습니다.

## [0.1.3] - 2026-12-21
### Fixed
- 숫자 열에 `-`(없음 표시)가 섞이면 열 전체가 글자로 판정돼 검산 합계에서 빠지던 문제를 고쳤습니다. 공공데이터포털 「지하철 역사 공중화장실」 CSV의 소변기수 열(숫자 301개, 합계 1,478)이 이제 합산됩니다. `-` 칸은 그대로 두고 확인 필요로 표시하지 않습니다(테스트 추가).
- 빈 파일이나 머리글만 있는 파일을 넣으면 0행짜리 결과를 `OK`로 만들던 것을, "읽을 행이 없습니다" 오류(종료 코드 2)로 알립니다(테스트 추가).

## [0.1.2] - 2026-12-21
### Added
- BOM이 있는 UTF-16 CSV·TXT(엑셀 "유니코드 텍스트" 저장, LE·BE)를 읽습니다. 검산 시트 인코딩 열에 `utf-16`으로 남습니다. 첫 외부 기여: @Sonike (#2, #1 해결).
- README에 "누구를 위한 도구인가요 / Who is this for" 절과 GitHub 태그 설치 안내를 추가했습니다.
- `CITATION.cff`와 이 `CHANGELOG.md`를 추가했습니다.
- v0.1.1 릴리스에 wheel과 sdist 파일을 올렸습니다. git이 없는 PC에서도 wheel 주소로 설치할 수 있습니다.

## [0.1.1] - 2026-12-21
### Added
- 열 이름 규칙의 별칭에 `*`를 쓸 수 있습니다. 달마다 바뀌는 `2026년01월_계` 같은 머리글을 규칙 하나로 맞춥니다(테스트 포함).

## [0.1.0] - 2026-12-21
### Added
- 첫 공개: 여러 엑셀·CSV(UTF-8, CP949)를 `취합` 시트로 합치고, 열 이름 맞춤, 중복 제거(`중복` 시트), `확인 필요` 표시, 저장한 결과를 다시 읽어 원본 - 중복 = 취합을 확인하는 `검산` 시트를 만듭니다. `xlmerge` 명령, ubuntu·windows CI.

[Unreleased]: https://github.com/GeunwooH/xlmerge-checksum/compare/v0.1.2...HEAD
[0.1.2]: https://github.com/GeunwooH/xlmerge-checksum/compare/v0.1.1...v0.1.2
[0.1.1]: https://github.com/GeunwooH/xlmerge-checksum/compare/v0.1.0...v0.1.1
[0.1.0]: https://github.com/GeunwooH/xlmerge-checksum/releases/tag/v0.1.0
