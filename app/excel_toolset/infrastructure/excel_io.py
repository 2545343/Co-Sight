"""Excel 文件读写实现。"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Iterable, Mapping

import pandas as pd
from openpyxl.styles import Alignment, Font
from openpyxl.styles.borders import Border


class ExcelReader:
    """封装 pandas Excel 读取能力，支持列类型指定。"""

    def read(
        self,
        file_path: str | Path,
        sheet_name: str | int | Iterable[str | int] | None = None,
        dtype_map: Mapping[str, Any] | None = None,
        usecols: Iterable[str] | None = None,
    ) -> pd.DataFrame | dict[str, pd.DataFrame]:
        path = Path(file_path)
        if not path.exists():
            raise FileNotFoundError(f"未找到 Excel 文件: {path}")

        read_kwargs: dict[str, Any] = {"engine": "openpyxl"}
        if dtype_map:
            read_kwargs["dtype"] = dict(dtype_map)
        if usecols:
            read_kwargs["usecols"] = list(usecols)

        return pd.read_excel(path, sheet_name=sheet_name, **read_kwargs)


class ExcelWriter:
    """封装 pandas Excel 写入能力，统一应用导出样式。"""

    def write(
        self,
        dataframe: pd.DataFrame,
        export_path: str | Path,
        sheet_name: str = "Sheet1",
    ) -> Path:
        path = Path(export_path)
        path.parent.mkdir(parents=True, exist_ok=True)

        df_to_save = dataframe.copy()

        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            df_to_save.to_excel(writer, sheet_name=sheet_name, index=False)
            worksheet = writer.sheets[sheet_name]
            font = Font(name="Microsoft YaHei", size=9)
            alignment = Alignment(horizontal="center", vertical="center")

            for row in worksheet.iter_rows(
                min_row=1,
                max_row=worksheet.max_row,
                min_col=1,
                max_col=worksheet.max_column,
            ):
                for cell in row:
                    cell.font = font
                    cell.alignment = alignment

            for cell in next(
                worksheet.iter_rows(
                    min_row=1,
                    max_row=1,
                    min_col=1,
                    max_col=worksheet.max_column,
                )
            ):
                cell.border = Border()

        return path
