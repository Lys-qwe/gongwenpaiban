@echo off
chcp 65001 >nul
echo 正在打包单机离线版中文界面公文排版工具 exe ...
python -m PyInstaller --noconfirm --clean gongwen.spec
if errorlevel 1 (
    echo 打包失败
    exit /b 1
)
echo 打包完成: dist\公文排版工具.exe（已剔除 QtNetwork/socket 等网络组件）
