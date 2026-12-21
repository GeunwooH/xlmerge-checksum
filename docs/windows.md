# 파이썬 없이 Windows에서 쓰기 (xlmerge)

파이썬을 설치하지 않아도 됩니다. 압축을 풀고 합칠 엑셀·CSV 파일들을 `.bat` 파일 위에 한꺼번에 끌어다 놓으면, 같은 폴더에 검산 시트가 붙은 `합친결과.xlsx`가 생깁니다.

## 1. 내려받기

[릴리스 페이지](https://github.com/GeunwooH/xlmerge-checksum/releases/latest)에서 `xlmerge-<버전>-windows-x64.zip`을 내려받아 원하는 곳에 압축을 풉니다. 같은 이름의 `.sha256` 파일은 내려받은 zip이 올린 것과 같은지 확인할 때 씁니다(아래 4번).

![합칠 CSV 파일이 든 폴더](windows-1-before.png)

## 2. 파일들을 끌어다 놓기

합칠 `.csv`, `.tsv`, `.txt`, `.xlsx` 파일들(또는 그 파일들이 든 폴더)을 한꺼번에 골라 `drop-files-here.bat` 위에 끌어다 놓습니다. 검은 창에 들어온 행 수, 중복, 남은 행 수와 검산 결과가 나오고, 아무 키나 누르면 닫힙니다. 한글 CSV(cp949·UTF-8)는 인코딩을 알아서 읽습니다.

![검은 창에 나온 합치기 결과](windows-2-console.png)

## 3. 결과 확인

첫 번째 파일과 같은 폴더에 `합친결과.xlsx`가 생깁니다. 이미 있으면 덮어쓰지 않고 `합친결과-1.xlsx`처럼 번호를 붙입니다. `검산` 시트에서 원본 파일별 행 수와 합계, 중복으로 뺀 값을 확인하세요. 끌어다 놓기만 하면 열 이름이 글자 그대로 같은 열만 한 열로 합쳐집니다(위 화면처럼 `인구(명)`과 `population`은 따로 남습니다). 이름이 다른 열을 맞추는 규칙 파일은 명령 프롬프트에서 씁니다: `xlmerge\xlmerge.exe 결과.xlsx 파일1.csv 파일2.csv --rules rules.json`.

![같은 폴더에 생긴 합친결과.xlsx](windows-3-after.png)

## 4. "Windows의 PC 보호" 경고가 뜨면

이 exe는 유료 코드 서명 인증서로 서명하지 않았습니다. 그래서 처음 실행할 때 SmartScreen이 "Windows의 PC 보호" 창을 띄울 수 있습니다. 내려받은 파일이 릴리스에 올린 파일과 같은지 먼저 확인한 뒤 **추가 정보 → 실행**을 누르세요. 확인 방법은 PowerShell에서 아래 명령을 실행하는 것입니다. 나온 값이 같은 릴리스의 `.sha256` 파일 안 값과 같아야 합니다.

```powershell
Get-FileHash .\xlmerge-<버전>-windows-x64.zip -Algorithm SHA256
```

exe는 GitHub Actions(windows-latest)가 이 저장소의 코드로 직접 만들었습니다. 같은 작업에서 회귀 시험 13가지를 exe로 돌려 Linux 명령줄 결과와 셀 하나까지 같은지 확인했습니다(`.github/workflows/windows-exe.yml`).

## 깨끗한 Windows PC에서 확인한 결과 (v0.1.8, 2026-12-22)

CI 러너가 아닌 개인 노트북(Windows 11, 파이썬 없이 exe만 사용)에서 한 번 더 확인했습니다.

- 릴리스 페이지에서 `xlmerge-0.1.8-windows-x64.zip`과 `.sha256`을 `curl.exe`로 새로 내려받았습니다(다른 컴퓨터에서 복사하지 않음). `Get-FileHash` 값 `9C7C823B…B66924`가 `.sha256` 안 값과 같았습니다.
- 회귀 시험 13가지 중 규칙 파일이 없는 11가지는 입력 파일을 `drop-files-here.bat`에 넘겨 합쳤고, `--rules`가 필요한 2가지(examples-pop, sales-four-formats)는 같은 폴더의 `xlmerge\xlmerge.exe`를 직접 실행했습니다. 13가지 모두 `합친결과.xlsx`가 생겼습니다.
- 그 13개를 같은 태그(95df92f)의 명령줄 도구 결과, 그리고 릴리스 CI의 Linux 결과와 `tools/compare_xlsx.py`로 비교했습니다. 시트·셀·병합 범위 차이가 13/13 모두 0이었습니다(셀 15,602개).

v0.1.9에서도 같은 노트북으로 확인했습니다: 릴리스 zip의 `Get-FileHash` 값 `5EDD1765…CC82DC20`이 `.sha256`과 같았습니다. CSV 2개와 한 줄짜리 `메모.txt`가 든 폴더를 놓으면 취합 시트 열이 `이름, 금액, 원본 파일, 원본 행, 확인 필요`로 남고, 메모는 검산 시트에 0행으로만 나옵니다(v0.1.8에서는 메모 내용이 열과 중복 기준에 들어갔습니다).

64비트 Windows 10/11용입니다.
