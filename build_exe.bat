@echo off
chcp 65001 >nul
echo 正在打包中文界面的公文排版工具 exe ...
python -m PyInstaller --noconfirm --onefile --windowed --name "公文排版工具" --collect-all docx --collect-all lxml app.py
if errorlevel 1 (
    echo 打包失败
    exit /b 1
)
echo 打包完成: dist\公文排版工具.exe
