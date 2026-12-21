@echo off
chcp 65001 >nul
set CSC=%SystemRoot%\Microsoft.NET\Framework64\v4.0.30319\csc.exe
if not exist "%CSC%" set CSC=%SystemRoot%\Microsoft.NET\Framework\v4.0.30319\csc.exe
"%CSC%" /nologo /target:winexe /optimize+ /out:WordSymbolReplacer.exe /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll /r:System.Xml.dll /r:System.Windows.Forms.dll /r:System.Drawing.dll WordSymbolReplacer.cs
if errorlevel 1 (
    echo Build failed!
    pause
    exit /b 1
)
echo Built WordSymbolReplacer.exe successfully.
