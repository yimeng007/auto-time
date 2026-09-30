@echo off
rem ============================================
rem  自动校时 - 一键编译脚本
rem  双击运行即可重新编译, 无需安装任何开发工具
rem  (使用 Windows 自带的 .NET Framework 编译器)
rem ============================================
setlocal
set "CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%CSC%" set "CSC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe"
if not exist "%CSC%" (
  echo [错误] 未找到 .NET Framework 编译器 csc.exe
  pause
  exit /b 1
)
cd /d "%~dp0"
"%CSC%" /nologo /target:winexe /codepage:65001 /platform:anycpu /optimize+ ^
  /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll ^
  /win32manifest:app.manifest /win32icon:icon.ico /out:"%~dp0自动校时.exe" Program.cs
if errorlevel 1 (
  echo [错误] 编译失败, 请检查 Program.cs
  pause
  exit /b 1
)
echo.
echo [完成] 已生成: 自动校时.exe
pause
