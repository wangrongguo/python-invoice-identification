from __future__ import annotations

from pathlib import Path
from typing import Iterable

import pandas as pd


class ExcelWriter:
    """封装 pandas 导出逻辑。"""

    def __init__(self, output_path: Path):
        self._output_path = output_path

    def write(self, headers: Iterable[str], rows: list[dict[str, str]]) -> Path:
        """将识别结果写入 Excel。"""

        dataframe = pd.DataFrame(rows, columns=list(headers))
        self._output_path.parent.mkdir(parents=True, exist_ok=True)
        dataframe.to_excel(self._output_path, index=False)
        return self._output_path

