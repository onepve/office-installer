@echo off
setlocal
cd /d "%~dp0"
if "%~1"=="" (set "VER=2024") else (set "VER=%~1")
title Office %VER% 激活

echo ============================================================
echo   Office %VER% 正在激活，请稍等
echo ============================================================
echo.
echo   正在激活已经装好的 Office，一般不到一分钟，不要关窗口。
echo.
call "%~dp0mas.cmd" /Z-Office

echo ============================================================
echo   Office %VER% 激活程序已运行结束
echo ============================================================
echo.
echo 上面显示激活成功，Office 就可以正常使用了。
echo 如果显示失败或报错，请把本窗口最下面那几行记下来，
echo 回到首页看「安装激活教程」自己排查。
echo.
if /i "%~2"=="/nopause" exit /b 0
pause
exit /b 0
