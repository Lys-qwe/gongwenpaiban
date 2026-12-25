# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller 打包配置：单机离线版中文界面公文排版工具。

在命令行参数之外再兜底剔除网络组件（QtNetwork / socket / ssl 等），
保证 exe 不含任何联网能力。
"""

from PyInstaller.utils.hooks import collect_all

datas, binaries, hiddenimports = [], [], []
for pkg in ("docx", "lxml"):
    d, b, h = collect_all(pkg)
    datas += d
    binaries += b
    hiddenimports += h

NET_EXCLUDES = [
    "PySide6.QtNetwork", "PySide6.QtWebSockets", "PySide6.QtWebChannel",
    "PySide6.QtHttpServer", "PySide6.QtQml", "PySide6.QtQuick",
    "PySide6.QtSql", "PySide6.QtTest",
    "urllib", "http", "socket", "ssl", "asyncio",
    "ftplib", "poplib", "imaplib", "smtplib", "telnetlib", "xmlrpc", "webbrowser",
]

a = Analysis(
    ["app.py"],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=NET_EXCLUDES,
    noarchive=False,
)

# 剔除网络相关二进制：Qt 网络库与 ssl 扩展
# 注: _socket.pyd 不能删，Python 3.13 的 types.CapsuleType 依赖它（typing_extensions 会触发）
_BLOCKED = ("qt6network", "_ssl", "qt6websockets", "qt6http", "qt6qml")
a.binaries = [b for b in a.binaries if not any(k in b[0].lower() for k in _BLOCKED)]

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="公文排版工具",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
