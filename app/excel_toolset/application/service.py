"""Excel 工具集主服务。"""

from __future__ import annotations

from collections.abc import Iterable, Mapping, Sequence
from pathlib import Path
from typing import Any

import pandas as pd

from ..domain.config import DurationRule, ExportConfig, FilterCondition
from ..infrastructure.excel_io import ExcelReader, ExcelWriter


class ExcelToolsetService:
    """提供单文件与跨文件 Excel 数据处理能力。"""

    def __init__(
        self,
        reader: ExcelReader | None = None,
        writer: ExcelWriter | None = None,
    ) -> None:
        self._reader = reader or ExcelReader()
        self._writer = writer or ExcelWriter()

    # ------------------------------------------------------------------
    # 单文件操作
    # ------------------------------------------------------------------
    def process_single_file(
        self,
        file_path: str | Path,
        *,
        sheet_names: Sequence[str | int] | str | int | None = None,
        axis: str = "rows",
        filters: Sequence[FilterCondition] | None = None,
        select_columns: Sequence[str] | None = None,
        rename_map: Mapping[str, str] | None = None,
        duration_rules: Sequence[DurationRule] | None = None,
        dtype_map: Mapping[str, Any] | None = None,
        export_config: ExportConfig | None = None,
    ) -> Path:
        """对单个 Excel 文件执行合并、筛选、时长计算并导出。"""

        reference = Path(file_path)
        export = export_config or ExportConfig()

        dataframes = self._load_frames(reference, sheet_names, dtype_map)
        combined = self._combine_frames(dataframes, axis=axis)
        processed = self._pipeline(
            combined,
            filters=filters,
            select_columns=select_columns,
            duration_rules=duration_rules,
            rename_map=rename_map,
            export_rename=export.rename_map,
        )

        export_path = export.resolve_path(reference)
        return self._writer.write(processed, export_path, sheet_name=export.sheet_name)

    # ------------------------------------------------------------------
    # 跨文件关联操作
    # ------------------------------------------------------------------
    def join_files(
        self,
        *,
        main_file: str | Path,
        lookup_file: str | Path,
        join_keys: Sequence[str] | Mapping[str, str],
        how: str = "left",
        main_sheet: str | int | None = None,
        lookup_sheet: str | int | None = None,
        main_columns: Sequence[str] | None = None,
        lookup_columns: Sequence[str] | None = None,
        rename_map: Mapping[str, str] | None = None,
        dtype_map_main: Mapping[str, Any] | None = None,
        dtype_map_lookup: Mapping[str, Any] | None = None,
        export_config: ExportConfig | None = None,
    ) -> Path:
        """按关键字关联两个 Excel 文件并导出结果。"""

        main_path = Path(main_file)
        lookup_path = Path(lookup_file)

        main_df = self._ensure_dataframe(
            self._reader.read(main_path, sheet_name=main_sheet, dtype_map=dtype_map_main)
        )
        lookup_df = self._ensure_dataframe(
            self._reader.read(lookup_path, sheet_name=lookup_sheet, dtype_map=dtype_map_lookup)
        )

        merge_kwargs: dict[str, Any]
        if isinstance(join_keys, Mapping):
            left_on = list(join_keys.keys())
            right_on = [join_keys[key] for key in left_on]
            merge_kwargs = {"left_on": left_on, "right_on": right_on}
        else:
            keys = list(join_keys)
            merge_kwargs = {"on": keys}

        merged = pd.merge(
            main_df,
            lookup_df,
            how=how,
            suffixes=("", "_lookup"),
            **merge_kwargs,
        )

        if isinstance(join_keys, Mapping):
            right_on = merge_kwargs.get("right_on", [])
            # 合并后移除关联表的重复关键字列
            redundant_cols = [col for col in right_on if col in merged.columns and col not in merge_kwargs.get("left_on", [])]
            if redundant_cols:
                merged = merged.drop(columns=redundant_cols)

        selected_columns = self._resolve_join_columns(
            merged,
            main_df.columns,
            lookup_df.columns,
            main_columns,
            lookup_columns,
        )

        processed = self._pipeline(
            merged[selected_columns],
            rename_map=rename_map,
            export_rename=(export_config.rename_map if export_config else None),
        )

        reference = main_path
        export = export_config or ExportConfig()
        export_path = export.resolve_path(reference)
        return self._writer.write(processed, export_path, sheet_name=export.sheet_name)

    # ------------------------------------------------------------------
    # 跨文件按行合并
    # ------------------------------------------------------------------
    def merge_files_by_rows(
        self,
        file_paths: Sequence[str | Path],
        *,
        sheet_name: str | int | None = None,
        dtype_map: Mapping[str | Path, Mapping[str, Any]] | None = None,
        select_columns: Sequence[str] | None = None,
        rename_map: Mapping[str, str] | None = None,
        export_config: ExportConfig | None = None,
    ) -> Path:
        """对字段一致的多个 Excel 文件进行按行合并并导出。"""

        if not file_paths:
            raise ValueError("file_paths 不能为空")

        frames: list[pd.DataFrame] = []
        base_columns: Sequence[str] | None = None
        dtype_map = dtype_map or {}

        for path_like in file_paths:
            path = Path(path_like)
            single_dtype = dtype_map.get(path_like) or dtype_map.get(str(path)) or dtype_map.get(path)
            df = self._ensure_dataframe(
                self._reader.read(path, sheet_name=sheet_name, dtype_map=single_dtype)
            )

            if base_columns is None:
                base_columns = list(df.columns)
            else:
                missing = set(base_columns) ^ set(df.columns)
                if missing:
                    raise ValueError(
                        f"文件 {path} 的列集合与其他文件不一致，差异: {sorted(missing)}"
                    )

            frames.append(df)

        merged = pd.concat(frames, ignore_index=True)

        processed = self._pipeline(
            merged,
            select_columns=select_columns,
            rename_map=rename_map,
            export_rename=(export_config.rename_map if export_config else None),
        )

        reference = Path(file_paths[0])
        export = export_config or ExportConfig()
        export_path = export.resolve_path(reference)
        return self._writer.write(processed, export_path, sheet_name=export.sheet_name)

    # ------------------------------------------------------------------
    # 工具方法
    # ------------------------------------------------------------------
    def _load_frames(
        self,
        file_path: Path,
        sheet_names: Sequence[str | int] | str | int | None,
        dtype_map: Mapping[str, Any] | None,
    ) -> Sequence[pd.DataFrame]:
        data = self._reader.read(file_path, sheet_name=sheet_names, dtype_map=dtype_map)
        if isinstance(data, dict):
            return list(data.values())
        return [self._ensure_dataframe(data)]

    @staticmethod
    def _combine_frames(frames: Sequence[pd.DataFrame], *, axis: str) -> pd.DataFrame:
        axis = axis.lower()
        if axis not in {"rows", "columns"}:
            raise ValueError("axis 仅支持 'rows' 或 'columns'")

        if axis == "rows":
            return pd.concat(frames, ignore_index=True)

        base = frames[0].reset_index(drop=True)
        others = [frame.reset_index(drop=True) for frame in frames[1:]]

        for frame in others:
            if len(frame.index) != len(base.index):
                raise ValueError("按列合并要求所有数据的行数一致")

        return pd.concat([base, *others], axis=1)

    @staticmethod
    def _apply_filters(df: pd.DataFrame, filters: Sequence[FilterCondition]) -> pd.DataFrame:
        mask = pd.Series([True] * len(df), index=df.index)
        for condition in filters:
            column = condition.column
            if column not in df.columns:
                raise KeyError(f"筛选列 {column} 不存在")
            series = df[column]
            op = condition.operator.lower().strip()
            value = condition.value

            if op == "==":
                mask &= series == value
            elif op == "!=":
                mask &= series != value
            elif op == ">":
                mask &= series > value
            elif op == ">=":
                mask &= series >= value
            elif op == "<":
                mask &= series < value
            elif op == "<=":
                mask &= series <= value
            elif op == "in":
                if not isinstance(value, Iterable) or isinstance(value, (str, bytes)):
                    raise ValueError("'in' 操作的 value 必须为可迭代对象且非字符串")
                mask &= series.isin(value)
            elif op == "not in":
                if not isinstance(value, Iterable) or isinstance(value, (str, bytes)):
                    raise ValueError("'not in' 操作的 value 必须为可迭代对象且非字符串")
                mask &= ~series.isin(value)
            elif op == "contains":
                mask &= series.astype(str).str.contains(str(value), na=False)
            elif op == "startswith":
                mask &= series.astype(str).str.startswith(str(value), na=False)
            elif op == "endswith":
                mask &= series.astype(str).str.endswith(str(value), na=False)
            else:
                raise ValueError(f"不支持的筛选操作符: {condition.operator}")

        return df[mask]

    @staticmethod
    def _apply_duration_rules(
        df: pd.DataFrame,
        rules: Sequence[DurationRule],
    ) -> pd.DataFrame:
        result = df.copy()
        for rule in rules:
            if rule.start_column not in result.columns or rule.end_column not in result.columns:
                raise KeyError(
                    f"时长计算列缺失: {rule.start_column} 或 {rule.end_column}"
                )

            start_series = pd.to_datetime(result[rule.start_column], errors="coerce")
            end_series = pd.to_datetime(result[rule.end_column], errors="coerce")
            delta = end_series - start_series
            if rule.absolute:
                delta = delta.abs()

            divisor = pd.Timedelta(**rule.as_timedelta_kwargs())
            values = delta / divisor

            if rule.round_to is not None:
                values = values.round(rule.round_to)

            if rule.fill_na is not None:
                values = values.fillna(rule.fill_na)

            result[rule.target_column] = values

        return result

    def _pipeline(
        self,
        df: pd.DataFrame,
        *,
        filters: Sequence[FilterCondition] | None = None,
        select_columns: Sequence[str] | None = None,
        duration_rules: Sequence[DurationRule] | None = None,
        rename_map: Mapping[str, str] | None = None,
        export_rename: Mapping[str, str] | None = None,
    ) -> pd.DataFrame:
        result = df.copy()

        if filters:
            result = self._apply_filters(result, filters)

        if select_columns:
            missing = [col for col in select_columns if col not in result.columns]
            if missing:
                raise KeyError(f"选择的列不存在: {missing}")
            result = result.loc[:, list(select_columns)]

        if duration_rules:
            result = self._apply_duration_rules(result, duration_rules)

        rename_dict: dict[str, str] = {}
        if rename_map:
            rename_dict.update(rename_map)
        if export_rename:
            rename_dict.update(export_rename)
        if rename_dict:
            result = result.rename(columns=rename_dict)

        return result

    @staticmethod
    def _ensure_dataframe(data: pd.DataFrame | dict[str, pd.DataFrame]) -> pd.DataFrame:
        if isinstance(data, dict):
            raise TypeError("期望得到 DataFrame，但读取结果为字典，请指定 sheet_name")
        return data

    @staticmethod
    def _resolve_join_columns(
        merged: pd.DataFrame,
        main_columns: Iterable[str],
        lookup_columns: Iterable[str],
        main_select: Sequence[str] | None,
        lookup_select: Sequence[str] | None,
    ) -> list[str]:
        main_cols = list(main_select or list(main_columns))
        lookup_cols = list(lookup_select or list(lookup_columns))
        available = set(merged.columns)
        for col in main_cols + lookup_cols:
            if col not in available:
                raise KeyError(f"导出列 {col} 不存在于合并结果中")

        ordered = []
        for col in main_cols + [c for c in lookup_cols if c not in main_cols]:
            if col in ordered:
                continue
            ordered.append(col)
        return ordered
