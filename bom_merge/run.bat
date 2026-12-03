@echo off
chcp 65001 >nul
cd /d "%~dp0"
set ARGS=BOM -o BOM整併報表.xlsx
if exist 成本資料.xlsx set ARGS=%ARGS% --cost 成本資料.xlsx
if exist 物料主檔.xlsx set ARGS=%ARGS% --master 物料主檔.xlsx
python bom_merge.py %ARGS%
pause
