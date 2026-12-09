@echo off
chcp 65001 > nul
cd /d "%~dp0"
py merge_excel.py --group-by 商品名 --sum 数量 売上
echo.
pause
