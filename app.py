# -*- coding: utf-8 -*-
"""公文排版工具 - 中文图形界面（Qt）。

一键把 .docx 文档按公文规范排版。
所有按钮与界面文字均为中文。

单机离线：程序不包含也不调用任何网络能力，不发起网络请求，
文档数据只在本地读取与写出，不上传任何网络。
"""

from __future__ import annotations

import os
import sys
import traceback
from pathlib import Path

from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QApplication, QCheckBox, QFileDialog, QGroupBox, QHBoxLayout,
    QLabel, QLineEdit, QMainWindow, QMessageBox, QPlainTextEdit,
    QPushButton, QStatusBar, QVBoxLayout, QWidget,
)

from gongwen_format import format_document

APP_TITLE = "公文排版工具 v1.0"

RULE_TEXT = (
    "公文排版规范\n"
    "──────────────────────────────────\n"
    "标题        方正小标宋简体  二号  居中\n"
    "职务姓名    楷体-GB2312    三号  加粗、居中\n"
    "时间        Times New Roman 三号  加粗（视情况）、居中\n"
    "一级标题    黑体          三号\n"
    "二级标题    楷体-GB2312    三号  加粗\n"
    "三级标题    仿宋-GB2312    三号  加粗\n"
    "正文        仿宋-GB2312    三号  两端对齐、首行缩进 2 字符\n"
    "行距        固定值 28 磅\n"
    "页面        上 3cm、下 2.8cm、左 2.8cm、右 2.8cm\n"
    "页码        宋体 四号（14pt）  页脚外侧  形如 - 1 -"
)

STYLE = """
QMainWindow, QWidget { background: #f5f7fa; }
QGroupBox {
    border: 1px solid #d6dce5; border-radius: 6px;
    margin-top: 12px; padding: 14px 12px 10px 12px;
    background: #ffffff; font-weight: bold;
}
QGroupBox::title { subcontrol-origin: margin; left: 12px; padding: 0 5px; color: #2c4a7c; }
QLabel { color: #333; }
QLineEdit {
    border: 1px solid #c9d2e0; border-radius: 4px;
    padding: 6px 8px; background: #fff; selection-background-color: #3d6fb5;
}
QPushButton {
    border: 1px solid #b9c6d9; border-radius: 4px;
    padding: 6px 16px; background: #ffffff; color: #24406b;
}
QPushButton:hover { background: #eaf1fb; }
QPushButton:pressed { background: #d8e5f8; }
QPushButton:disabled { color: #999; background: #f0f0f0; }
QPushButton#primary {
    background: #2c5aa0; color: #ffffff; border: 1px solid #2c5aa0; font-weight: bold;
}
QPushButton#primary:hover { background: #3a6cba; }
QPlainTextEdit {
    border: 1px solid #c9d2e0; border-radius: 4px;
    background: #fbfcfe; font-family: Consolas, 'Microsoft YaHei'; font-size: 12px;
}
QCheckBox { spacing: 6px; }
QStatusBar { color: #555; }
"""


class FormatWorker(QThread):
    """后台排版线程，避免界面卡死。"""
    finished_ok = Signal(object)
    failed = Signal(str)

    def __init__(self, src: str, dst: str, bold_date: bool, parent=None):
        super().__init__(parent)
        self.src, self.dst, self.bold_date = src, dst, bold_date

    def run(self):
        try:
            result = format_document(self.src, self.dst, bold_date=self.bold_date)
            self.finished_ok.emit(result)
        except Exception as exc:
            self.failed.emit(f"{type(exc).__name__}: {exc}")
            traceback.print_exc()


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_TITLE)
        self.resize(760, 620)
        self.setMinimumSize(680, 560)
        self.worker = None
        self._build_ui()
        self._center()

    def _center(self):
        screen = QApplication.primaryScreen().availableGeometry()
        geo = self.frameGeometry()
        geo.moveCenter(screen.center())
        self.move(geo.topLeft())

    def _build_ui(self):
        root = QWidget()
        self.setCentralWidget(root)
        lay = QVBoxLayout(root)
        lay.setContentsMargins(16, 14, 16, 12)
        lay.setSpacing(10)

        # 标题区
        title = QLabel("公文一键排版")
        f = QFont("Microsoft YaHei", 17)
        f.setBold(True)
        title.setFont(f)
        title.setStyleSheet("color: #1f3f73;")
        lay.addWidget(title)
        sub = QLabel("选择 Word 文档（.docx），自动套用公文格式规范并生成新文件。")
        sub.setStyleSheet("color: #666;")
        lay.addWidget(sub)
        offline = QLabel("单机离线运行 · 不联网 · 不上传任何数据，文档仅在本地处理")
        offline.setStyleSheet("color: #1f6b3a;")
        lay.addWidget(offline)

        # 文件分组
        filebox = QGroupBox("文件")
        fl = QVBoxLayout(filebox)
        fl.setSpacing(8)
        self.input_edit = QLineEdit()
        self.input_edit.setPlaceholderText("请选择待排版的 Word 文档")
        self.output_edit = QLineEdit()
        self.output_edit.setPlaceholderText("排版结果保存位置")
        for label_text, edit, slot in (("输入文件", self.input_edit, self.pick_input),
                                       ("输出文件", self.output_edit, self.pick_output)):
            row = QHBoxLayout()
            lab = QLabel(label_text)
            lab.setFixedWidth(64)
            btn = QPushButton("浏览…" if label_text == "输入文件" else "另存为…")
            btn.setFixedWidth(96)
            btn.clicked.connect(slot)
            row.addWidget(lab)
            row.addWidget(edit, 1)
            row.addWidget(btn)
            fl.addLayout(row)
        self.input_edit.textChanged.connect(self._suggest_output)
        lay.addWidget(filebox)

        # 选项分组
        optbox = QGroupBox("选项")
        ol = QVBoxLayout(optbox)
        self.bold_date = QCheckBox("时间行加粗（规范中标注「视情况」）")
        self.bold_date.setChecked(True)
        ol.addWidget(self.bold_date)
        tip = QLabel("提示：可在段首加【标题】【职务】【时间】【一级】【二级】【三级】【正文】强制指定段落类型，标记会自动去除。")
        tip.setStyleSheet("color: #777;")
        tip.setWordWrap(True)
        ol.addWidget(tip)
        lay.addWidget(optbox)

        # 按钮行
        brow = QHBoxLayout()
        self.run_btn = QPushButton("开始排版")
        self.run_btn.setObjectName("primary")
        self.run_btn.setFixedWidth(130)
        self.run_btn.clicked.connect(self.run_format)
        b_open = QPushButton("打开输出目录")
        b_open.clicked.connect(self.open_output_dir)
        b_rule = QPushButton("查看规范")
        b_rule.clicked.connect(self.show_rules)
        brow.addWidget(self.run_btn)
        brow.addWidget(b_open)
        brow.addWidget(b_rule)
        brow.addStretch(1)
        lay.addLayout(brow)

        # 日志
        logbox = QGroupBox("运行日志")
        ll = QVBoxLayout(logbox)
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setMinimumHeight(150)
        ll.addWidget(self.log)
        lay.addWidget(logbox, 1)

        self.status = QStatusBar()
        self.setStatusBar(self.status)
        self.status.showMessage("就绪")

    # ------------------------------------------------------------------
    def log_line(self, text: str):
        self.log.appendPlainText(text)

    def _suggest_output(self, text: str):
        src = text.strip()
        if not src:
            return
        p = Path(src)
        self.output_edit.setText(str(p.with_name(p.stem + "_公文排版" + p.suffix)))

    def pick_input(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "选择 Word 文档", "", "Word 文档 (*.docx);;所有文件 (*.*)")
        if path:
            self.input_edit.setText(path)
            self._suggest_output(path)

    def pick_output(self):
        path, _ = QFileDialog.getSaveFileName(
            self, "保存排版结果", "", "Word 文档 (*.docx)")
        if path:
            self.output_edit.setText(path)

    def show_rules(self):
        QMessageBox.information(self, "公文排版规范", RULE_TEXT)

    def open_output_dir(self):
        out = self.output_edit.text().strip()
        target = Path(out).parent if out else Path.cwd()
        if target.exists():
            os.startfile(str(target))

    def run_format(self):
        src, dst = self.input_edit.text().strip(), self.output_edit.text().strip()
        if not src or not dst:
            QMessageBox.warning(self, "提示", "请先选择输入文件和输出文件。")
            return
        if not Path(src).exists():
            QMessageBox.critical(self, "错误", f"输入文件不存在：\n{src}")
            return
        if Path(src).resolve() == Path(dst).resolve():
            QMessageBox.warning(self, "提示", "输出文件不能与输入文件相同，请另存为其他文件。")
            return

        self.run_btn.setEnabled(False)
        self.status.showMessage("正在排版…")
        self.log_line(f"输入：{src}")
        self.worker = FormatWorker(src, dst, self.bold_date.isChecked(), self)
        self.worker.finished_ok.connect(self._on_ok)
        self.worker.failed.connect(self._on_fail)
        self.worker.start()

    def _on_ok(self, result):
        self.log_line("✓ " + result.summary())
        self.log_line("✓ 页边距 上 3cm / 下 2.8cm / 左 2.8cm / 右 2.8cm")
        self.log_line("✓ 行距 固定值 28 磅")
        self.log_line("✓ 页码 页脚外侧 宋体四号 - 1 -（奇偶页不同）")
        self.log_line(f"输出：{result.output_path}")
        self.status.showMessage("排版完成")
        self.run_btn.setEnabled(True)
        QMessageBox.information(self, "完成",
                                f"排版完成！\n\n{result.summary()}\n\n输出文件：\n{result.output_path}")

    def _on_fail(self, err: str):
        self.log_line("✗ " + err)
        self.status.showMessage("排版失败")
        self.run_btn.setEnabled(True)
        QMessageBox.critical(self, "失败", err)


def main():
    # 命令行模式: 公文排版工具.exe 输入.docx 输出.docx
    if len(sys.argv) >= 3:
        result = format_document(sys.argv[1], sys.argv[2])
        print(result.summary())
        print("输出:", result.output_path)
        return 0
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setFont(QFont("Microsoft YaHei", 10))
    app.setStyleSheet(STYLE)
    win = MainWindow()
    win.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
