@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 从 GitHub 拉取更新

set GIT="C:\Program Files\Git\bin\git.exe"

echo ============================================
echo   从 GitHub 拉取最新代码
echo ============================================
echo.

%GIT% pull

echo.
echo ============================================
echo   拉取完成！
echo ============================================
pause
