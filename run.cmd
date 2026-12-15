@echo off
chcp 65001 >nul
setlocal

set "ROOT=%~dp0"
set /p "ISSUE8=발행일을 8자리로 입력하세요 (YYYYMMDD): "

echo(%ISSUE8%| findstr /r "^20[0-9][0-9][0-9][0-9][0-9][0-9]$" >nul
if errorlevel 1 (
  echo 날짜 형식이 잘못되었습니다. 예: 20261027
  echo 계속하려면 아무 키나 누르세요.
  pause >nul
  exit /b 1
)

set "WORKDIR=%ROOT%newsletter_works\%ISSUE8%"
if not exist "%WORKDIR%\input\" (
  echo 입력 폴더가 없습니다: %WORKDIR%\input
  echo 계속하려면 아무 키나 누르세요.
  pause >nul
  exit /b 1
)

pushd "%WORKDIR%"
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%ROOT%_internal\_common\windows_setup.ps1"
set "EXITCODE=%ERRORLEVEL%"
popd

if not "%EXITCODE%"=="0" (
  echo.
  echo 자동화가 오류로 중단되었습니다.
  echo 계속하려면 아무 키나 누르세요.
  pause >nul
)

exit /b %EXITCODE%
