@echo off
chcp 65001 >nul
cd /d "%~dp0"

rem 双击运行：把图纸(xxx.dxf 或 xxx.dwg)和施工方案(xxx.docx)放到同一个文件夹，
rem 然后把其中一个文件拖到本文件上；或者把它们放进本文件所在目录再双击。
rem 结果输出到 out\ 目录，先看 out\summary.md。

set "SRC=%~dp0"
if not "%~1"=="" set "SRC=%~dp1"

echo ================================
echo  基坑支护招标清单
echo  源目录：%SRC%
echo ================================
echo.

python "%~dp0scripts\pipeline.py" --auto --in "%SRC%" --out "%~dp0out" --project "基坑支护工程"

echo.
echo 完成。打开 out\summary.md 查看：读到了哪些量、还有哪几项要人工确认。
pause
