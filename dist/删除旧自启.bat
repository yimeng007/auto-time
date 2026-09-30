@echo off
echo 正在清理旧的开机自启快捷方式...
echo.
set "U=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup"
set "A=%ProgramData%\Microsoft\Windows\Start Menu\Programs\Startup"
if exist "%U%\自动校时.lnk" (
  del /q "%U%\自动校时.lnk"
  echo [已删除] 用户 Startup 里的 自动校时.lnk
) else (
  echo [不存在] 用户 Startup 里没有 自动校时.lnk
)
if exist "%A%\自动校时.lnk" (
  del /q "%A%\自动校时.lnk"
  echo [已删除] 公共 Startup 里的 自动校时.lnk
) else (
  echo [不存在] 公共 Startup 里没有 自动校时.lnk
)
echo.
echo 清理完成。开机自启现在只由程序里的勾选管理。
pause
