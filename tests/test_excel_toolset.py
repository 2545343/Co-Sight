from pathlib import Path

import pandas as pd

from app.excel_toolset import (
    DurationRule,
    ExcelToolsetService,
    ExportConfig,
    FilterCondition,
)


def _write_excel(file_path: Path, data: dict[str, pd.DataFrame]) -> None:
    with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
        for sheet_name, frame in data.items():
            frame.to_excel(writer, sheet_name=sheet_name, index=False)


def test_process_single_file_rows_merge(tmp_path: Path) -> None:
    file_path = tmp_path / "single.xlsx"
    df1 = pd.DataFrame(
        {
            "id": [1, 2],
            "value": [10, 20],
            "start": ["2025-01-01 08:00:00", "2025-01-01 09:00:00"],
            "end": ["2025-01-01 09:00:00", "2025-01-01 12:30:00"],
        }
    )
    df2 = pd.DataFrame(
        {
            "id": [3],
            "value": [30],
            "start": ["2025-01-01 10:00:00"],
            "end": ["2025-01-01 15:00:00"],
        }
    )
    _write_excel(file_path, {"Sheet1": df1, "Sheet2": df2})

    service = ExcelToolsetService()
    export_path = service.process_single_file(
        file_path,
        sheet_names=["Sheet1", "Sheet2"],
        axis="rows",
        filters=[FilterCondition(column="value", operator=">=", value=20)],
        select_columns=["id", "start", "end"],
        rename_map={"id": "编号"},
        duration_rules=[
            DurationRule(
                start_column="start",
                end_column="end",
                target_column="duration_minutes",
                unit="minutes",
                round_to=0,
            )
        ],
        export_config=ExportConfig(
            file_name="single_output.xlsx",
            rename_map={"duration_minutes": "时长(分钟)"},
        ),
    )

    assert export_path.exists()
    exported = pd.read_excel(export_path, engine="openpyxl")
    assert list(exported.columns) == ["编号", "start", "end", "时长(分钟)"]
    # value>=20 ensures only rows id 2 and 3 retained
    assert exported.shape[0] == 2
    assert exported.loc[0, "编号"] == 2
    assert exported.loc[1, "编号"] == 3
    assert exported.loc[0, "时长(分钟)"] == 210
    assert exported.loc[1, "时长(分钟)"] == 300


def test_join_files_with_column_selection(tmp_path: Path) -> None:
    main_path = tmp_path / "main.xlsx"
    lookup_path = tmp_path / "lookup.xlsx"

    main_df = pd.DataFrame(
        {
            "id": ["001", "002", "003"],
            "name": ["Alice", "Bob", "Carol"],
            "dept": ["Sales", "HR", "IT"],
        }
    )
    lookup_df = pd.DataFrame(
        {
            "编号": ["001", "002"],
            "score": [90, 85],
        }
    )
    _write_excel(main_path, {"Sheet1": main_df})
    _write_excel(lookup_path, {"SheetA": lookup_df})

    service = ExcelToolsetService()
    export_path = service.join_files(
        main_file=main_path,
        lookup_file=lookup_path,
        join_keys={"id": "编号"},
        main_sheet="Sheet1",
        lookup_sheet="SheetA",
        main_columns=["id", "name"],
        lookup_columns=["score"],
        rename_map={"score": "评分"},
        dtype_map_main={"id": str},
        dtype_map_lookup={"编号": str},
        export_config=ExportConfig(file_name="joined.xlsx"),
    )

    assert export_path.exists()
    exported = pd.read_excel(export_path, engine="openpyxl")
    assert list(exported.columns) == ["id", "name", "评分"]
    assert exported.shape[0] == 3
    assert pd.isna(exported.loc[2, "评分"])  # Carol 无匹配


def test_merge_files_by_rows(tmp_path: Path) -> None:
    path_a = tmp_path / "a.xlsx"
    path_b = tmp_path / "b.xlsx"

    df_a = pd.DataFrame({"id": [1, 2], "value": [10, 20]})
    df_b = pd.DataFrame({"id": [3], "value": [30]})
    _write_excel(path_a, {"Sheet1": df_a})
    _write_excel(path_b, {"Sheet1": df_b})

    service = ExcelToolsetService()
    export_path = service.merge_files_by_rows(
        [path_a, path_b],
        sheet_name="Sheet1",
        select_columns=["id"],
        rename_map={"id": "编号"},
        export_config=ExportConfig(file_name="merged.xlsx"),
    )

    assert export_path.exists()
    exported = pd.read_excel(export_path, engine="openpyxl")
    assert list(exported.columns) == ["编号"]
    assert exported.shape[0] == 3
