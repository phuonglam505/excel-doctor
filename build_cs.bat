@echo off
cd /d "%~dp0"
echo === Building Self-Contained Single-File ExcelDoctor.exe (Chay doc lap Win 7/8/10/11) ===
dotnet publish ExcelDoctorCs\ExcelDoctor.csproj -c Release -r win-x64 ^
    --self-contained true ^
    -p:PublishSingleFile=true ^
    -p:IncludeNativeLibrariesForSelfExtract=true ^
    -p:EnableCompressionInSingleFile=true ^
    -p:PublishReadyToRun=true ^
    -p:DebugType=none ^
    -p:DebugSymbols=false ^
    -o dist-standalone

if %ERRORLEVEL% EQU 0 (
    echo.
    echo === BUILD THANH CONG: dist-standalone\ExcelDoctor.exe ===
) else (
    echo.
    echo === BUILD THAT BAI ===
)
pause
