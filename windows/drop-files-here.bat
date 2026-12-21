@echo off
chcp 65001 >nul
setlocal
set "EXE=%~dp0xlmerge\xlmerge.exe"
if "%~1"=="" (
  echo 합칠 엑셀·CSV 파일들이나 폴더를 한꺼번에 이 파일 위에 끌어다 놓으세요.
  echo 결과는 첫 파일과 같은 폴더에 "합친결과.xlsx"로 생깁니다. 이미 있으면 뒤에 번호를 붙입니다.
  pause
  exit /b 0
)
set "OUT=%~dp1합친결과.xlsx"
set N=1
:name
if exist "%OUT%" (
  set "OUT=%~dp1합친결과-%N%.xlsx"
  set /a N+=1
  goto name
)
"%EXE%" "%OUT%" %*
if errorlevel 2 (
  echo 합치지 못했습니다. 위 메시지를 확인하세요.
) else if errorlevel 1 (
  echo 결과 엑셀은 만들었지만 검산에서 확인할 곳이 있습니다. '검산' 시트를 보세요.
) else (
  echo 끝났습니다. 결과 엑셀의 '검산' 시트에서 원본별 행 수와 합계를 확인하세요.
)
pause
