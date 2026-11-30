@echo off
REM Build ToolNest-ExcelMerge.exe on Windows (needs Python 3.10+ installed)
python -m pip install --upgrade openpyxl pyinstaller
python -I tests\test_merge.py || goto :fail
pyinstaller --noconfirm --onefile --windowed --name ToolNest-ExcelMerge app.py || goto :fail
echo.
echo Done: dist\ToolNest-ExcelMerge.exe
pause
exit /b 0
:fail
echo Build failed.
pause
exit /b 1
