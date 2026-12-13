@echo off
rem 打包两个单文件 exe 到 bin\（源码在 src\）
python -m PyInstaller --onefile --name xjian2docx --distpath bin --workpath build --specpath src src\xjian2docx.py
python -m PyInstaller --onefile --name docx2xjian --distpath bin --workpath build --specpath src src\docx2xjian.py
echo.
echo Built: bin\xjian2docx.exe  bin\docx2xjian.exe
pause
