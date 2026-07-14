from __future__ import annotations

import py_compile
import os
import shutil
import subprocess
import sys
from pathlib import Path

import numpy as np

from archive_generator import generate_archival_script
from ros_parser import aggregate_group, parse_workbook, uniform_time_grid


ROOT = Path(__file__).resolve().parents[1]
SAMPLE = ROOT / "ADS_ROS_200ms_40min_20200801_135259.xlsx"


def test_supplied_workbook_is_discovered_without_fixed_rows():
    datasets = parse_workbook(SAMPLE)
    assert len(datasets) == 1
    dataset = datasets[0]
    assert dataset.sheet_name == "Result sheet"
    assert dataset.header_row == 42
    assert dataset.measurement_name == "Label 2"
    assert len(dataset.time_seconds) == 92
    assert dataset.time_seconds[0] == 0
    assert np.isclose(dataset.time_seconds[-1], 2389.212)
    assert len(dataset.used_wells) == 80
    assert dataset.used_wells[0] == "A1"
    assert dataset.used_wells[-1] == "H10"


def test_time_grid_uses_clean_whole_minutes_and_nominal_endpoint():
    grid = uniform_time_grid([0, 26.3, 2389.212], interval_minutes=1)
    assert np.array_equal(grid, np.arange(41))
    grid_2 = uniform_time_grid([0, 26.3, 2389.212], interval_minutes=2)
    assert np.array_equal(grid_2, np.arange(0, 42, 2))


def test_transposed_tecan_export_and_near_minute_cadence_are_supported():
    sample = next(ROOT.glob("*20260710*.xlsx"))
    datasets = parse_workbook(sample)
    assert len(datasets) == 1
    dataset = datasets[0]
    assert dataset.header_row == 39
    assert dataset.measurement_name == "Label 1"
    assert len(dataset.time_seconds) == 60
    assert len(dataset.used_wells) == 96
    assert np.array_equal(uniform_time_grid(dataset.time_seconds, 1), np.arange(60))


def test_technical_replicates_are_interpolated_before_summary():
    dataset = parse_workbook(SAMPLE)[0].to_dict()
    result = aggregate_group(dataset, ["A1", "B1", "C1"], interval_minutes=1)
    assert result is not None
    assert result["wells"] == ["A1", "B1", "C1"]
    assert result["time_minutes"] == list(range(41))
    assert result["n"] == [3] * 41
    assert np.isclose(result["mean"][0], (3156 + 1561 + 1251) / 3)
    assert all(value >= 0 for value in result["sd"])


def test_generated_archival_script_is_standalone_python(tmp_path):
    dataset = parse_workbook(SAMPLE)[0].to_dict()
    script = generate_archival_script(
        [dataset],
        [dataset["dataset_id"]],
        [{
            "id": "g1", "label": "Control", "color": "#2563EB",
            "wells": ["A1", "B1", "C1"], "dataset_ids": [dataset["dataset_id"]],
        }],
        {"interval_minutes": 1, "error_band": "sd", "title": "ROS", "y_label": "Counts/s"},
    )
    output = tmp_path / "ros_archival_plot.py"
    output.write_text(script, encoding="utf-8")
    assert "ADS_ROS_200ms_40min_20200801_135259.xlsx" in script
    assert "Control" in script
    assert "dataset_refs" in script
    py_compile.compile(str(output), doraise=True)


def test_archival_script_runs_against_transposed_export(tmp_path):
    sample = next(ROOT.glob("*20260710*.xlsx"))
    dataset = parse_workbook(sample)[0].to_dict()
    script = generate_archival_script(
        [dataset],
        [dataset["dataset_id"]],
        [{
            "id": "g1", "label": "Control", "color": "#2563EB",
            "wells": ["A1", "B1", "C1"], "dataset_ids": [dataset["dataset_id"]],
        }],
        {"interval_minutes": 1, "error_band": "sd", "title": "ROS", "y_label": "Counts/s"},
    )
    script_path = tmp_path / "ros_archival_plot.py"
    script_path.write_text(script, encoding="utf-8")
    shutil.copy2(sample, tmp_path / sample.name)
    environment = os.environ.copy()
    environment["MPLBACKEND"] = "Agg"
    completed = subprocess.run(
        [sys.executable, str(script_path)],
        cwd=tmp_path,
        env=environment,
        capture_output=True,
        text=True,
        timeout=90,
        check=False,
    )
    assert completed.returncode == 0, completed.stdout + completed.stderr
    assert (tmp_path / "ros_processed.csv").stat().st_size > 100
    assert (tmp_path / "ros_curves.png").stat().st_size > 1_000
    assert (tmp_path / "ros_cumulative.csv").stat().st_size > 100
    assert (tmp_path / "ros_cumulative_bar.png").stat().st_size > 1_000


def test_archival_script_excludes_groups_from_unselected_sheets():
    first = parse_workbook(next(ROOT.glob("*20260710*.xlsx")))[0].to_dict()
    second = parse_workbook(next(ROOT.glob("*20260712*.xlsx")))[0].to_dict()
    script = generate_archival_script(
        [first, second],
        [first["dataset_id"]],
        [
            {
                "id": "first", "label": "Selected sheet treatment", "color": "#111827",
                "wells": ["A1", "B1"], "dataset_ids": [first["dataset_id"]],
            },
            {
                "id": "second", "label": "Unselected sheet treatment", "color": "#2563EB",
                "wells": ["A1", "B1"], "dataset_ids": [second["dataset_id"]],
            },
        ],
        {"interval_minutes": 1},
    )
    assert "Selected sheet treatment" in script
    assert "Unselected sheet treatment" not in script
