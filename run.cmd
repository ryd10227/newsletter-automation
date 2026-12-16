REM 저장 방법: 메모장에서 파일 형식은 '모든 파일(*.*)', 인코딩은 'UTF-8', 확장자는 '.cmd'로 저장

@echo off
chcp 65001 >nul
setlocal

set "ROOT=%~dp0"
set "EXITCODE=0"
set "ISSUE8="

echo ==========================================
echo 뉴스레터 자동화 프로그램
echo ==========================================
echo.

set /p "ISSUE8=발행일을 8자리로 입력하세요 (YYYYMMDD): "

echo(%ISSUE8%| findstr /r "^20[0-9][0-9][0-9][0-9][0-9][0-9]$" >nul

if errorlevel 1 (
    echo [오류] 날짜 형식이 잘못되었습니다.
    echo 입력 예시: 20261216
    set "EXITCODE=1"
    goto END
)

set "WORKDIR=%ROOT%newsletter_works\%ISSUE8%"
set "PSFILE=%ROOT%_internal\_common\windows_setup.ps1"

echo.
echo [확인] 작업 폴더: "%WORKDIR%"
echo [확인] 스크립트: "%PSFILE%"
echo.

if not exist "%WORKDIR%\input\" (
    echo [오류] 입력 폴더가 없습니다.
    set "EXITCODE=1"
    goto END
)

if not exist "%PSFILE%" (
    echo [오류] PowerShell 스크립트가 없습니다.
    set "EXITCODE=1"
    goto END
)

pushd "%WORKDIR%"

if errorlevel 1 (
    echo [오류] 작업 폴더에 접근할 수 없습니다.
    set "EXITCODE=1"
    goto END
)

echo [실행] PowerShell 자동화 시작
echo.

powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%PSFILE%"

set "EXITCODE=%ERRORLEVEL%"
popd

echo.

if "%EXITCODE%"=="0" (
    echo [완료] 자동화가 정상적으로 완료되었습니다.
) else (
    echo [오류] 자동화가 오류로 중단되었습니다.
)

:END
echo.
echo ==========================================
echo 종료 코드: %EXITCODE%
echo 계속하려면 아무 키나 누르세요.
echo ==========================================
pause >nul

exit /b %EXITCODE%
