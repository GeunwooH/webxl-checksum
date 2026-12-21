@echo off
chcp 65001 >nul
setlocal
set "EXE=%~dp0webxl\webxl.exe"
if not "%~1"=="" (
  set "OUT=%~dp1수집결과.xlsx"
  goto pick
)
echo 공개 웹 페이지 주소(표가 있는 페이지)를 붙여 넣고 Enter를 누르세요.
echo 브라우저에서 저장한 .html 파일을 이 .bat 위에 끌어다 놓아도 됩니다.
set /p "URL=주소: "
if "%URL%"=="" exit /b 0
set "OUT=%~dp0수집결과.xlsx"
:pick
set "BASE=%OUT:.xlsx=%"
set N=1
:name
if exist "%OUT%" (
  set "OUT=%BASE%-%N%.xlsx"
  set /a N+=1
  goto name
)
if "%~1"=="" (
  "%EXE%" "%OUT%" "%URL%"
) else (
  "%EXE%" "%OUT%" %*
)
if errorlevel 2 (
  echo 엑셀을 만들지 못했습니다. 위 메시지를 확인하세요. robots.txt가 막은 페이지는 수집하지 않습니다.
) else if errorlevel 1 (
  echo 엑셀은 만들었지만 검산에서 확인할 곳이 있습니다. '검산' 시트를 보세요.
) else (
  echo 끝났습니다: %OUT%
)
if not defined WEBXL_NO_PAUSE pause
