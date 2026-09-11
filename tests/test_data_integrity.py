from __future__ import annotations

from datetime import datetime, time, timedelta
import os
from pathlib import Path
import runpy
import subprocess
import sys

import numpy as np
from openpyxl import Workbook
import pandas as pd
import pytest

import app
from archive_generator import generate_archival_script
from ros_parser import (
    aggregate_group, analysis_warnings, cumulative_group, interpolate_curve,
    parse_workbook, uniform_time_grid,
)


def dataset(times, values, name="run"):
    return {
        "dataset_id": name, "source_name": f"{name}.xlsx", "sheet_name": "Run",
        "measurement_name": "ROS", "display_name": name,
        "time_seconds": times, "values": values,
    }


def group(wells, name="Treatment", **kwargs):
    return {"id": name, "label": name, "color": "#0072B2", "wells": wells, **kwargs}


@pytest.fixture(scope="module")
def archived(tmp_path_factory):
    path = tmp_path_factory.mktemp("archive") / "analysis.py"
    path.write_text(generate_archival_script([], [], [], {}), encoding="utf-8")
    return runpy.run_path(str(path))


@pytest.mark.parametrize("values,expected", [
    ([None, 100, None, None], [np.nan, 100, np.nan, np.nan]),
    ([None, 10, 20, None], [np.nan, 10, 20, np.nan]),
    ([10, None, 30, 40], [10, np.nan, 30, 40]),
])
def test_missing_readings_are_not_fabricated(values, expected):
    result = aggregate_group(dataset([0, 60, 120, 180], {"A1": values}), ["A1"])
    np.testing.assert_allclose(result["mean"], expected, equal_nan=True)
    assert result["n"] == [int(np.isfinite(value)) for value in expected]
    assert np.isnan(np.asarray(result["sd"])[np.isnan(expected)]).all()


def test_single_reading_off_grid_does_not_create_a_curve():
    data = dataset([0, 30, 60], {"A1": [None, 100, None]})
    assert aggregate_group(data, ["A1"]) is None


def test_interpolation_respects_missing_regions_between_grid_points():
    curve = interpolate_curve([0, 60, 120, 180], [0, 10, None, 30], np.arange(0, 3.5, .5))
    np.testing.assert_allclose(curve, [0, 5, 10, np.nan, np.nan, np.nan, 30], equal_nan=True)


def test_endpoint_hold_requires_a_measured_final_reading():
    data = dataset([0, 59.3, 118.6], {"A1": [10, 20, 30], "B1": [10, 20, None]})
    result = aggregate_group(data, ["A1", "B1"])
    assert result["time_minutes"] == [0, 1, 2]
    assert result["curves"][0][-1] == 30
    assert np.isnan(result["curves"][1][-1])
    assert result["n"][-1] == 1


@pytest.mark.parametrize("times,last_minute", [
    ([0, 60, 120, 600, 660], 11),
    ([0, 60, 120, 240, 300], 5),
    (list(np.arange(60) * 45), 44),
    (list(np.arange(60) * 75), 74),
])
def test_time_grid_preserves_duration_when_cycles_are_missing_or_drift_is_large(times, last_minute):
    assert uniform_time_grid(times, 1)[-1] == last_minute


def test_pauses_leave_gaps_and_preserve_measurements_after_pause():
    data = dataset([0, 60, 120, 600, 660], {"A1": [0, 10, 20, 100, 110]})
    result = aggregate_group(data, ["A1"])
    assert result["time_minutes"] == list(range(12))
    assert np.isnan(result["mean"][3:10]).all()
    assert result["mean"][10:] == [100, 110]
    assert cumulative_group(data, ["A1"], 1, 0, 11) is None
    assert cumulative_group(data, ["A1"], 1, 10, 11)["mean"] == 210


def test_cumulative_statistics_exclude_incomplete_replicates():
    data = dataset([0, 60, 120, 180], {
        "A1": [10, 10, 10, 10], "B1": [None, 100, None, None], "C1": [None] * 4,
    })
    result = cumulative_group(data, ["A1", "B1", "C1"], 1, 0, 3)
    assert result["wells"] == ["A1"]
    assert result["n"] == 1
    assert result["mean"] == 40
    assert cumulative_group(data, ["B1"], 1, 2, 3) is None
    # A range containing only the actual B1 observation is usable.
    assert cumulative_group(data, ["B1"], 1, 1, 1)["mean"] == 100


def test_adjacent_headers_end_a_block_without_a_blank_row(tmp_path, archived):
    path = tmp_path / "adjacent.xlsx"
    wb = Workbook()
    for row in [
        ["Time [s]", "A1"], [0, 10], [60, 20],
        ["Time [s]", "A1"], [0, 100], [30, 200], [60, 300], [90, 400],
    ]:
        wb.active.append(row)
    wb.save(path)
    for parser in [parse_workbook, archived["parse_workbook"]]:
        blocks = parser(path)
        assert len(blocks) == 2
        assert blocks[0].time_seconds == [0, 60]
        assert blocks[0].values["A1"] == [10, 20]
        assert blocks[1].time_seconds == [0, 30, 60, 90]


@pytest.mark.parametrize("transposed", [False, True])
@pytest.mark.parametrize("label,times", [
    ("Time [s]", [0, 60, 120]),
    ("Time [ms]", [0, 60000, 120000]),
    ("Time [m]", [0, 1, 2]),
    ("Time [min]", [0, 1, 2]),
    ("Time [h]", [0, 1 / 60, 2 / 60]),
    ("Time", ["00:00:00", "00:01:00", "00:02:00"]),
    ("Time", [time(12, 0), time(12, 1), time(12, 2)]),
    ("Time", [datetime(2026, 1, 1, 12, i) for i in range(3)]),
    ("Time", [timedelta(minutes=i) for i in range(3)]),
])
def test_archived_parser_preserves_supported_time_formats(tmp_path, archived, label, times, transposed):
    path = tmp_path / "formats.xlsx"
    wb = Workbook()
    if transposed:
        wb.active.append(["Cycle", 1, 2, 3])
        wb.active.append([label, *times])
        wb.active.append(["A1", 10, 20, 30])
    else:
        wb.active.append([label, "A1"])
        for timestamp, value in zip(times, [10, 20, 30]):
            wb.active.append([timestamp, value])
    wb.save(path)
    live = parse_workbook(path)[0].to_dict()
    frozen = archived["parse_workbook"](path)[0].to_dict()
    assert live == frozen
    np.testing.assert_allclose(live["time_seconds"], [0, 60, 120])
    assert archived["aggregate_group"](frozen, ["A1"]) == aggregate_group(live, ["A1"])


def test_archived_statistics_match_for_unsorted_duplicate_times_and_missing_values(archived):
    data = dataset([0, 120, 60, 60, 180], {
        "A1": [0, 20, 10, 99, 30], "B1": [None, 20, 10, 99, None],
    })
    expected = aggregate_group(data, ["A1", "B1"])
    actual = archived["aggregate_group"](data, ["A1", "B1"])
    for key in ["time_minutes", "curves", "mean", "sd", "sem", "n"]:
        np.testing.assert_allclose(actual[key], expected[key], equal_nan=True)
    assert actual["curves"][0] == [0, 10, 20, 30]


def test_warnings_explain_truncated_and_unequal_comparison_windows():
    short = dataset([0, 60, 120], {"A1": [10] * 3}, "short")
    long = dataset([0, 60, 120, 180, 240], {"A1": [10] * 5}, "long")
    messages = analysis_warnings([short, long], ["short", "long"], [group(["A1"])], 1, (0, 4))
    assert any("short: requested 0-4 min" in message and "0-2 min" in message for message in messages)
    assert any("Unequal cumulative coverage" in message for message in messages)
    assert analysis_warnings([short, long], ["short", "long"], [group(["A1"])], 1, (0, 2)) == []


def test_warnings_identify_missing_replicates_and_respect_selection_and_visibility():
    data = dataset([0, 60, 120], {"A1": [10] * 3, "B1": [None, 100, None]})
    groups = [group(["A1", "B1"])]
    messages = analysis_warnings([data], ["run"], groups, 1, (0, 2))
    assert any("missing readings in B1" in message for message in messages)
    assert any("excluded B1" in message for message in messages)
    assert analysis_warnings([data], [], groups, 1, (0, 2)) == []
    assert analysis_warnings([data], ["run"], [group(["B1"], visible=False)], 1, (0, 2)) == []
    assert analysis_warnings([data], ["run"], [group(["B1"], dataset_ids=["other"])], 1, (0, 2)) == []


def test_warnings_survive_empty_graphs_and_are_returned_by_dash_callbacks():
    data = dataset([0, 60, 120], {"A1": [None, 100, None]})
    _, _, line_warnings = app.update_plot([data], ["run"], [group(["A1"])], 1, "sd", [], "ROS", "Signal", None, None)
    assert "missing readings in A1" in str(line_warnings)
    figure, _, bar_warnings = app.update_cumulative_plot([data], ["run"], [group(["A1"])], 1, 0, 2, "sd")
    assert not figure.data
    assert "excluded A1" in str(bar_warnings)


def test_july_10_sample_missing_tail_is_excluded_from_full_run_totals():
    path = next(Path(__file__).resolve().parents[1].glob("*20260710*.xlsx"))
    data = parse_workbook(path)[0].to_dict()
    assert data["values"]["B1"][-1] is None
    result = aggregate_group(data, ["A1", "B1", "C1"])
    assert result["n"] == [3] * 58 + [1] * 2
    summary = cumulative_group(data, ["A1", "B1", "C1"], 1, 0, 59)
    assert summary["wells"] == ["A1"]
    # The earlier, fully observed window retains every replicate.
    assert cumulative_group(data, ["A1", "B1", "C1"], 1, 0, 57)["n"] == 3


@pytest.mark.parametrize("graph", ["ros-graph", "cumulative-graph"])
def test_dash_http_callbacks_serialize_missing_values_and_warning_panels(graph):
    data = dataset([0, 60, 120], {"A1": [None, 100, None]})
    values = {
        "datasets-store": [data], "selected-datasets": ["run"],
        "groups-store": [group(["A1"])], "minute-interval": 1,
        "error-band": "sd", "plot-options": ["uncertainty"],
        "chart-title": "ROS", "y-axis-label": "Signal",
        "y-axis-min": None, "y-axis-max": None,
        "cumulative-start": 0, "cumulative-end": 2, "cumulative-error": "sd",
    }
    key, callback = next((key, callback) for key, callback in app.app.callback_map.items()
                         if key.startswith(f"..{graph}.figure"))
    response = app.app.server.test_client().post("/_dash-update-component", json={
        "output": key,
        "outputs": [{"id": output.component_id, "property": output.component_property}
                    for output in callback["output"]],
        "inputs": [dict(spec, value=values[spec["id"]]) for spec in callback["inputs"]],
        "state": [], "changedPropIds": ["groups-store.data"],
    })
    assert response.status_code == 200
    content = response.get_json()["response"]
    warning_id = "plot-warnings" if graph == "ros-graph" else "cumulative-warnings"
    assert "Data warnings" in str(content[warning_id])
    assert "missing readings in A1" in str(content[warning_id])
    assert graph in content


def test_generated_script_csv_matches_app_and_prints_warnings(tmp_path):
    path = tmp_path / "input.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append(["Time [ms]", "A1", "B1"])
    for row in [[0, 10, None], [60000, 20, 100], [120000, 30, None]]:
        ws.append(row)
    wb.save(path)
    data = parse_workbook(path)[0].to_dict()
    ids = [data["dataset_id"]]
    groups = [group(["A1", "B1"], dataset_ids=ids)]
    script = tmp_path / "ros_archival_plot.py"
    script.write_text(generate_archival_script([data], ids, groups, {
        "interval_minutes": 1, "cumulative_start": 0, "cumulative_end": 4,
    }), encoding="utf-8")
    env = dict(os.environ, MPLBACKEND="Agg")
    env.pop("PYTHONPATH", None)
    result = subprocess.run([sys.executable, str(script)], cwd=tmp_path, env=env,
                            capture_output=True, text=True, timeout=90)
    assert result.returncode == 0, result.stdout + result.stderr
    assert "Warning:" in result.stdout and "excluded B1" in result.stdout
    assert "changing the minute interval changes totals" in result.stdout
    expected = pd.DataFrame(app._processed_rows([data], ids, groups, 1))
    actual = pd.read_csv(tmp_path / "ros_processed.csv")
    pd.testing.assert_frame_equal(actual, expected[actual.columns], check_dtype=False)
    expected = pd.DataFrame(app._cumulative_rows([data], ids, groups, 1, 0, 4))
    actual = pd.read_csv(tmp_path / "ros_cumulative.csv")
    pd.testing.assert_frame_equal(actual, expected[actual.columns], check_dtype=False)
