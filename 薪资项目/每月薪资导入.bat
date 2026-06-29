@echo off
chcp 65001 >nul
title 顺丰理赔 - 每月薪资导入工具

cd /d "%~dp0"

python import_salary_data.py

echo.
echo 按任意键退出...
pause >nul
