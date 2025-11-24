from __future__ import annotations

import sys
from typing import NoReturn

from pathlib import Path

from PyQt5 import QtWidgets

# 将 src 目录加入模块搜索路径，便于运行脚本时导入应用模块
SRC_PATH = Path(__file__).parent / "src"
if str(SRC_PATH) not in sys.path:
    sys.path.append(str(SRC_PATH))

from ui.main_window import MainWindow


def main() -> NoReturn:
    """应用入口。"""

    app = QtWidgets.QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()

