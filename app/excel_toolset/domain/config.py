"""Excel工具集领域层配置数据结构。"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any, Mapping, MutableMapping, Optional


@dataclass(slots=True)
class ExportConfig:
    """导出配置。

    Attributes:
        output_directory: 导出目录，默认为数据源文件所在目录。
        file_name: 导出文件名，默认使用 ``<源文件名>_processed.xlsx``。
        sheet_name: 导出工作表名称。
        rename_map: 字段重命名映射。
    """

    output_directory: Optional[Path] = None
    file_name: Optional[str] = None
    sheet_name: str = "Sheet1"
    rename_map: Optional[Mapping[str, str]] = None

    def resolve_path(self, reference: Path) -> Path:
        """根据参考文件路径生成导出路径。"""

        directory = self.output_directory or reference.parent
        directory.mkdir(parents=True, exist_ok=True)
        if self.file_name:
            file_name = self.file_name if self.file_name.endswith(".xlsx") else f"{self.file_name}.xlsx"
        else:
            file_name = f"{reference.stem}_processed.xlsx"
        return directory / file_name


@dataclass(slots=True)
class FilterCondition:
    """数据筛选条件。"""

    column: str
    operator: str
    value: Any


@dataclass(slots=True)
class DurationRule:
    """时长计算规则配置。"""

    start_column: str
    end_column: str
    target_column: str
    unit: str = "seconds"
    absolute: bool = True
    round_to: Optional[int] = None
    fill_na: Any = None

    def as_timedelta_kwargs(self) -> MutableMapping[str, Any]:
        """将单位转换为 ``timedelta`` 支持的参数。"""

        unit = self.unit.lower()
        if unit not in {"seconds", "minutes", "hours", "days"}:
            msg = (
                "非法的时间单位，仅支持 seconds/minutes/hours/days，"
                f"当前传入: {self.unit}"
            )
            raise ValueError(msg)
        return {unit: 1}
