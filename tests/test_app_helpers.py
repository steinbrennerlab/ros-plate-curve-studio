from __future__ import annotations

from types import SimpleNamespace

import pytest

import app as app_module
from app import (
    COLOR_SCHEMES,
    GROUPED_PALETTE,
    PALETTE,
    _add_layout_groups,
    _apply_repeating_palette,
    _apply_group_card_values,
    _build_cumulative_figure,
    _build_figure,
    _cumulative_group,
    _cumulative_rows,
    _group_summary,
    _groups_for_layout,
    _line_error_mode,
    _processed_rows,
    _remove_group_by_id,
    edit_groups,
)
from ros_parser import aggregate_group, parse_workbook


def test_plot_and_csv_rows_share_the_same_normalized_data():
    dataset = parse_workbook("ADS_ROS_200ms_40min_20200801_135259.xlsx")[0].to_dict()
    groups = [{"id": "group", "label": "Replicates", "color": "#059669", "wells": ["A1", "B1"]}]
    figure, traces, points = _build_figure(
        [dataset],
        [dataset["dataset_id"]],
        groups,
        1,
        "sd",
        False,
        "ROS curves",
        "Counts/s",
        False,
    )
    rows = _processed_rows([dataset], [dataset["dataset_id"]], groups, 1)
    assert traces == 1
    assert points == 41
    assert len(rows) == 41
    assert rows[-1]["time_minutes"] == 40
    assert figure.layout.xaxis.dtick >= 1


def test_line_graph_accepts_linear_and_log_y_axis_ranges():
    dataset = parse_workbook("ADS_ROS_200ms_40min_20200801_135259.xlsx")[0].to_dict()
    groups = [{"id": "g", "label": "Treatment", "color": PALETTE[0], "wells": ["A1", "B1"]}]
    linear, _, _ = _build_figure(
        [dataset], [dataset["dataset_id"]], groups, 1, "sd", False,
        "ROS", "Counts/s", False, 100, 5000,
    )
    logarithmic, _, _ = _build_figure(
        [dataset], [dataset["dataset_id"]], groups, 1, "sd", False,
        "ROS", "Counts/s", True, 10, 10000,
    )
    automatic, _, _ = _build_figure(
        [dataset], [dataset["dataset_id"]], groups, 1, "sd", False,
        "ROS", "Counts/s", False, 5000, 100,
    )
    assert tuple(linear.layout.yaxis.range) == (100, 5000)
    assert tuple(logarithmic.layout.yaxis.range) == (1, 4)
    assert automatic.layout.yaxis.range is None


def test_line_error_band_toggle_is_independent_of_sd_sem_choice():
    assert _line_error_mode("sd", ["uncertainty"]) == "sd"
    assert _line_error_mode("sem", ["uncertainty", "replicates"]) == "sem"
    assert _line_error_mode("sd", ["replicates"]) == "none"
    assert _line_error_mode("sem", []) == "none"


@pytest.mark.parametrize(
    ("preset", "replicate_count", "last_well"),
    [
        ("a_d", 4, "D12"),
        ("a_f", 6, "F12"),
        ("a_h", 8, "H12"),
        ("c_h", 6, "H12"),
        ("e_h", 4, "H12"),
        ("g_h", 2, "H12"),
    ],
)
def test_default_layouts_create_twelve_treatments_with_vertical_replicates(preset, replicate_count, last_well):
    groups = _groups_for_layout(preset)
    assert len(groups) == 12
    assert groups[0]["label"].startswith("Treatment 1 (")
    assert len(groups[0]["wells"]) == replicate_count
    assert len(groups[-1]["wells"]) == replicate_count
    assert groups[-1]["wells"][-1] == last_well
    assert len({group["id"] for group in groups}) == 12
    assert [group["color"] for group in groups] == [PALETTE[index % 3] for index in range(12)]


def test_layouts_add_without_replacing_nonoverlapping_groups():
    top = _groups_for_layout("a_d")
    bottom = _groups_for_layout("e_h")
    combined, replaced = _add_layout_groups(top, bottom)
    assert replaced == 0
    assert len(combined) == 24
    assert combined[0]["wells"] == ["A1", "B1", "C1", "D1"]
    assert combined[12]["wells"] == ["E1", "F1", "G1", "H1"]


def test_layouts_replace_only_groups_with_overlapping_wells():
    existing = _groups_for_layout("a_d")
    existing.append({"id": "custom", "label": "Unrelated", "color": "#000000", "wells": ["E1"]})
    additions = _groups_for_layout("c_h")
    combined, replaced = _add_layout_groups(existing, additions)
    assert replaced == 13
    assert len(combined) == 12
    assert all(group["id"] != "custom" for group in combined)


@pytest.mark.parametrize("group_size", [2, 3, 4])
def test_palettes_alternate_and_repeat_per_data_source(group_size):
    first = _groups_for_layout("a_d", "first", "First")
    second = _groups_for_layout("a_d", "second", "Second")
    colored = _apply_repeating_palette(first + second, group_size)
    for offset in (0, 12):
        expected = [
            GROUPED_PALETTE[index % group_size]
            for index in range(12)
        ]
        assert [group["color"] for group in colored[offset : offset + 12]] == expected


@pytest.mark.parametrize("scheme_name", COLOR_SCHEMES)
def test_each_color_scheme_can_be_applied_as_a_repeating_cycle(scheme_name):
    groups = _groups_for_layout("a_d", "source", "Source")
    colored = _apply_repeating_palette(groups, 4, scheme_name)
    colors = COLOR_SCHEMES[scheme_name]["colors"]
    assert [group["color"] for group in colored] == [colors[index % 4] for index in range(12)]


def test_sheet_specific_layouts_do_not_replace_or_cross_plot_other_sheets():
    datasets = [
        parse_workbook("ADS_ROS_lum_1hr_Method_20190919095851741_20260710_170755.xlsx")[0].to_dict(),
        parse_workbook("ADS_ROS_lum_1hr_Method_20190919095851741_20260712_155627.xlsx")[0].to_dict(),
    ]
    first_groups = _groups_for_layout("a_d", datasets[0]["dataset_id"], datasets[0]["display_name"])
    second_groups = _groups_for_layout("a_d", datasets[1]["dataset_id"], datasets[1]["display_name"])
    combined, replaced = _add_layout_groups(first_groups, second_groups)
    assert replaced == 0
    assert len(combined) == 24
    figure, traces, _ = _build_figure(
        datasets,
        [dataset["dataset_id"] for dataset in datasets],
        [first_groups[0], second_groups[0]],
        1,
        "none",
        False,
        "ROS",
        "Counts/s",
        False,
    )
    assert traces == 2
    assert len(figure.data) == 2
    rendered = "\n".join(str(card) for card in _group_summary([first_groups[0], second_groups[0]]))
    assert datasets[0]["display_name"] in rendered
    assert datasets[1]["display_name"] in rendered


def test_saved_group_controls_update_name_color_and_visibility():
    groups = _groups_for_layout("a_d")
    first_id, second_id = groups[0]["id"], groups[1]["id"]
    updated, changed = _apply_group_card_values(
        groups,
        {first_id: "Vehicle", second_id: "Treatment"},
        {first_id: "#ABCDEF"},
        {second_id: False},
    )
    assert changed is True
    assert updated[0]["label"] == "Vehicle"
    assert updated[0]["color"] == "#ABCDEF"
    assert updated[1]["label"] == "Treatment"
    assert updated[1]["visible"] is False


def test_saving_a_group_clears_selection_and_exits_edit_mode(monkeypatch):
    dataset = parse_workbook("ADS_ROS_200ms_40min_20200801_135259.xlsx")[0].to_dict()
    monkeypatch.setattr(app_module, "ctx", SimpleNamespace(triggered_id="save-group"))
    result = edit_groups(
        [], [], 0, 0, 0, 0, 0, 0, 1, [],
        "a_d", "okabe_ito", 2, None, None,
        ["A1", "B1"], [], "Vehicle", "#2563EB",
        [dataset], [dataset["dataset_id"]], None,
    )
    assert result[0] == []
    assert result[2] is None
    assert result[3] == "Group 2"
    assert result[1][0]["wells"] == ["A1", "B1"]
    assert "Selection cleared" in result[5]


def test_all_treatments_render_as_cards_with_display_and_trash_controls():
    groups = _groups_for_layout("a_d")
    cards = _group_summary(groups)
    rendered = "\n".join(str(card) for card in cards)
    assert len(cards) == 12
    assert "group-visible-editor" in rendered
    assert "group-trash" in rendered
    assert "group-edit-wells" in rendered


def test_trash_removes_only_the_selected_treatment():
    groups = _groups_for_layout("a_d")
    updated, removed = _remove_group_by_id(groups, groups[4]["id"])
    assert removed is True
    assert len(updated) == 11
    assert groups[4]["id"] not in {group["id"] for group in updated}
    assert groups[3]["id"] in {group["id"] for group in updated}
    assert groups[5]["id"] in {group["id"] for group in updated}


def test_cumulative_signal_sums_each_replicate_before_statistics():
    dataset = parse_workbook("ADS_ROS_200ms_40min_20200801_135259.xlsx")[0].to_dict()
    wells = ["A1", "B1", "C1"]
    aggregate = aggregate_group(dataset, wells, interval_minutes=1)
    summary = _cumulative_group(dataset, wells, 1, 0, 2)
    expected_sums = [sum(curve[:3]) for curve in aggregate["curves"]]
    assert summary is not None
    assert summary["point_count"] == 3
    assert summary["replicate_sums"] == pytest.approx(expected_sums)
    assert summary["mean"] == pytest.approx(sum(expected_sums) / 3)
    assert summary["n"] == 3
    assert summary["sd"] > 0
    assert summary["sem"] == pytest.approx(summary["sd"] / 3**0.5)


def test_cumulative_bar_and_csv_use_the_selected_inclusive_range():
    dataset = parse_workbook("ADS_ROS_200ms_40min_20200801_135259.xlsx")[0].to_dict()
    groups = [{"id": "g1", "label": "Treatment", "color": PALETTE[0], "wells": ["A1", "B1"]}]
    figure, bars = _build_cumulative_figure(
        [dataset], [dataset["dataset_id"]], groups, 1, 5, 10, "sem"
    )
    rows = _cumulative_rows([dataset], [dataset["dataset_id"]], groups, 1, 5, 10)
    assert bars == 1
    assert len(figure.data) == 1
    assert figure.data[0].error_y.visible is True
    assert len(rows) == 2
    assert {row["summed_points"] for row in rows} == {6}
    assert {row["start_minute"] for row in rows} == {5.0}
    assert {row["end_minute"] for row in rows} == {10.0}


def test_hidden_treatments_are_excluded_from_both_graphs_and_csv_exports():
    dataset = parse_workbook("ADS_ROS_200ms_40min_20200801_135259.xlsx")[0].to_dict()
    groups = [
        {"id": "shown", "label": "Shown", "color": PALETTE[0], "wells": ["A1", "B1"], "visible": True},
        {"id": "hidden", "label": "Hidden", "color": PALETTE[1], "wells": ["C1", "D1"], "visible": False},
    ]
    line_figure, line_traces, _ = _build_figure(
        [dataset], [dataset["dataset_id"]], groups, 1, "none", False,
        "ROS", "Counts/s", False,
    )
    bar_figure, bars = _build_cumulative_figure(
        [dataset], [dataset["dataset_id"]], groups, 1, 0, 5, "sd"
    )
    processed = _processed_rows([dataset], [dataset["dataset_id"]], groups, 1)
    cumulative = _cumulative_rows([dataset], [dataset["dataset_id"]], groups, 1, 0, 5)
    assert line_traces == 1
    assert len(line_figure.data) == 1
    assert bars == 1
    assert len(bar_figure.data[0].x) == 1
    assert {row["group"] for row in processed} == {"Shown"}
    assert {row["group"] for row in cumulative} == {"Shown"}
