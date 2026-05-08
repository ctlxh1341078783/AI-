@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 同步到 GitHub

set GIT="C:\Program Files\Git\bin\git.exe"

echo ============================================
echo   同步到 GitHub — 一键上传所有修改
echo ============================================
echo.

%GIT% status --short
echo.

set /p MSG="输入本次更新内容（直接回车则自动生成）: "
if "%MSG%"=="" set MSG=更新于 %date% %time%

echo.
echo [1/3] 添加修改的文件...
%GIT% add -A

echo [2/3] 保存修改: %MSG%
%GIT% commit -m "%MSG%"

echo [3/3] 推送到 GitHub...
%GIT% push

echo.
echo ============================================
echo   同步完成！
echo ============================================
pause
