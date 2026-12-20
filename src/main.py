"""
非油品日报助手 — 程序入口
"""

import sys
import traceback
from pathlib import Path

# 确保 src 目录在模块搜索路径中
SRC_DIR = Path(__file__).resolve().parent
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import QApplication, QMessageBox

from ui_main import MainWindow


def main() -> int:
    QApplication.setHighDpiScaleFactorRoundingPolicy(
        Qt.HighDpiScaleFactorRoundingPolicy.PassThrough
    )
    app = QApplication(sys.argv)
    app.setApplicationName("非油品日报助手")
    app.setOrganizationName("HebiOil")
    app.setFont(QFont("思源黑体", 10))

    def _excepthook(exc_type, exc_val, exc_tb):
        err_text = "".join(traceback.format_exception(exc_type, exc_val, exc_tb))
        QMessageBox.critical(None, "程序运行异常", f"发生未捕获异常：\n\n{err_text}")

    sys.excepthook = _excepthook

    win = MainWindow()
    win.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
