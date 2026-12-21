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

64비트 Windows 10/11용입니다.
