@echo off
chcp 65001 >nul
setlocal

set CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe
if not exist "%CSC%" (
    echo [錯誤] 找不到 .NET Framework 4.x 編譯器：%CSC%
    pause
    exit /b 1
)

if not exist "bin" mkdir "bin"

echo 正在編譯 ExcelSlimmer.exe ...
"%CSC%" /nologo /target:winexe /optimize+ /utf8output ^
    /win32icon:app.ico ^
    /out:"bin\ExcelSlimmer.exe" ^
    /r:System.dll ^
    /r:System.Core.dll ^
    /r:System.Drawing.dll ^
    /r:System.IO.Compression.dll ^
    /r:System.IO.Compression.FileSystem.dll ^
    /r:System.Windows.Forms.dll ^
    /r:System.Xml.dll ^
    /r:System.Xml.Linq.dll ^
    Program.cs MainForm.cs ExcelCompressor.cs AppLogger.cs

if errorlevel 1 (
    echo [失敗] 編譯發生錯誤。
    pause
    exit /b 1
)

echo [成功] 已產生執行檔：%CD%\bin\ExcelSlimmer.exe
endlocal
