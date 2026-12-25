@echo off
setlocal
echo ============================================================
echo   Excel Doctor v5.0 - Build Native Rust + Slint (.exe)
echo ============================================================

set "PATH=%USERPROFILE%\.cargo\bin;%PATH%"
if exist "C:\BuildTools\VC\Auxiliary\Build\vcvars64.bat" (
    call "C:\BuildTools\VC\Auxiliary\Build\vcvars64.bat" >nul
)

pushd "%~dp0ExcelDoctorRs"
cargo build --release
if errorlevel 1 (
    popd
    echo [ERROR] Build failed!
    exit /b 1
)
popd

if not exist "%~dp0dist-rust" mkdir "%~dp0dist-rust"
copy /Y "%~dp0ExcelDoctorRs\target\release\ExcelDoctor.exe" "%~dp0dist-rust\ExcelDoctor.exe" >nul
echo.
echo [SUCCESS] Built: %~dp0dist-rust\ExcelDoctor.exe
dir "%~dp0dist-rust\ExcelDoctor.exe"
