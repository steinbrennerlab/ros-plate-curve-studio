"""Interactive 96-well ROS curve explorer.

Run with:
    python app.py
Then open http://127.0.0.1:8050 in a browser.
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import math
import uuid
from pathlib import Path
from typing import Any, Mapping, Sequence

import numpy as np
import plotly.graph_objects as go
from dash import ALL, Dash, Input, Output, State, ctx, dcc, html, no_update

from archive_generator import generate_archival_script
from ros_parser import aggregate_group, load_workbooks, parse_upload, plate_wells


APP_DIR = Path(__file__).resolve().parent
ROWS = "ABCDEFGH"
COLUMNS = range(1, 13)
WELLS = plate_wells()
PALETTE = [
    "#111827",  # black
    "#2563EB",  # blue
    "#059669",  # green
]
COLOR_SCHEMES = {
    "okabe_ito": {
        "label": "Okabe-Ito (accessible)",
        "colors": ["#0072B2", "#D55E00", "#009E73", "#E69F00", "#CC79A7", "#56B4E9"],
    },
    "grand_budapest": {
        "label": "Wes Anderson - Grand Budapest",
        "colors": ["#F1BB7B", "#FD6467", "#5B1A18", "#D67236"],
    },
    "zissou": {
        "label": "Wes Anderson - Zissou",
        "colors": ["#3B9AB2", "#78B7C5", "#EBCC2A", "#F21A00"],
    },
    "viridis": {
        "label": "Viridis (vivid)",
        "colors": ["#440154", "#31688E", "#35B779", "#FDE725"],
    },
    "pastel_garden": {
        "label": "Pastel garden",
        "colors": ["#66C2A5", "#FC8D62", "#8DA0CB", "#E78AC3"],
    },
    "deep_ocean": {
        "label": "Deep ocean",
        "colors": ["#003F5C", "#00A6A6", "#2F80ED", "#7FDBDA"],
    },
    "bold_contrast": {
        "label": "Bold contrast",
        "colors": ["#E63946", "#1D3557", "#F4A261", "#2A9D8F"],
    },
}
DEFAULT_COLOR_SCHEME = "okabe_ito"
GROUPED_PALETTE = COLOR_SCHEMES[DEFAULT_COLOR_SCHEME]["colors"]


def _initial_data() -> tuple[list[dict[str, Any]], list[str]]:
    return load_workbooks(sorted(APP_DIR.glob("*.xlsx")))


INITIAL_DATASETS, INITIAL_ERRORS = _initial_data()


def _dataset_options(datasets: Sequence[Mapping[str, Any]]) -> list[dict[str, str]]:
    return [
        {"label": dataset.get("display_name", dataset["dataset_id"]), "value": dataset["dataset_id"]}
        for dataset in datasets
    ]


def _groups_for_layout(
    preset: str,
    dataset_id: str | None = None,
    source_label: str | None = None,
) -> list[dict[str, Any]]:
    """Create one treatment group per column, using plate rows as replicates."""

    rows_by_preset = {
        "a_d": "ABCD",
        "a_f": "ABCDEF",
        "a_h": "ABCDEFGH",
        "c_h": "CDEFGH",
        "e_h": "EFGH",
        "g_h": "GH",
    }
    rows = rows_by_preset.get(preset)
    if rows is None:
        return []
    row_range = f"{rows[0]}–{rows[-1]}"
    scope_key = uuid.uuid5(uuid.NAMESPACE_URL, dataset_id).hex[:10] if dataset_id else "global"
    return [
        {
            "id": f"preset-{preset}-{scope_key}-column-{column}",
            "label": f"Treatment {column} ({row_range})",
            "color": PALETTE[(column - 1) % len(PALETTE)],
            "wells": [f"{row}{column}" for row in rows],
            "visible": True,
            "dataset_ids": [dataset_id] if dataset_id else [],
            "source_label": source_label or "All selected data blocks",
        }
        for column in COLUMNS
    ]


def _add_layout_groups(
    existing_groups: Sequence[Mapping[str, Any]],
    new_groups: Sequence[Mapping[str, Any]],
) -> tuple[list[dict[str, Any]], int]:
    """Add a layout, replacing only existing groups that overlap its wells."""

    kept = []
    for existing in existing_groups:
        overlaps = any(
            _group_scopes_overlap(existing, new)
            and not set(existing.get("wells", [])).isdisjoint(new.get("wells", []))
            for new in new_groups
        )
        if not overlaps:
            kept.append(dict(existing))
    removed_count = len(existing_groups) - len(kept)
    kept.extend(dict(group) for group in new_groups)
    return kept, removed_count


def _apply_repeating_palette(
    groups: Sequence[Mapping[str, Any]], palette_size: Any, scheme_name: str = DEFAULT_COLOR_SCHEME
) -> list[dict[str, Any]]:
    """Alternate through two, three, or four colors within each data block."""

    try:
        cycle_size = int(palette_size)
    except (TypeError, ValueError):
        return [dict(group) for group in groups]
    if cycle_size not in {2, 3, 4}:
        return [dict(group) for group in groups]
    scheme = COLOR_SCHEMES.get(scheme_name, COLOR_SCHEMES[DEFAULT_COLOR_SCHEME])
    colors = scheme["colors"]

    positions_by_scope: dict[tuple[str, ...], int] = {}
    updated = []
    for source_group in groups:
        group = dict(source_group)
        scope = tuple(group.get("dataset_ids", [])) or ("__global__",)
        position = positions_by_scope.get(scope, 0)
        group["color"] = colors[position % cycle_size]
        positions_by_scope[scope] = position + 1
        updated.append(group)
    return updated


def _group_scopes_overlap(first: Mapping[str, Any], second: Mapping[str, Any]) -> bool:
    first_ids = set(first.get("dataset_ids", []))
    second_ids = set(second.get("dataset_ids", []))
    return not first_ids or not second_ids or bool(first_ids & second_ids)


def _group_applies_to_dataset(group: Mapping[str, Any], dataset_id: str) -> bool:
    dataset_ids = set(group.get("dataset_ids", []))
    return not dataset_ids or dataset_id in dataset_ids


def _safe_interval(value: Any) -> float:
    try:
        value = float(value)
    except (TypeError, ValueError):
        return 1.0
    return max(1.0, value)


def _safe_minute_range(start: Any, end: Any) -> tuple[float, float]:
    try:
        start_value = max(0.0, float(start))
    except (TypeError, ValueError):
        start_value = 0.0
    try:
        end_value = max(0.0, float(end))
    except (TypeError, ValueError):
        end_value = start_value
    return tuple(sorted((start_value, end_value)))


def _safe_y_axis_range(y_min: Any, y_max: Any, log_y: bool = False) -> tuple[float, float] | None:
    """Validate raw-unit Y limits; Plotly conversion for log axes happens later."""

    if y_min in (None, "") or y_max in (None, ""):
        return None
    try:
        minimum, maximum = float(y_min), float(y_max)
    except (TypeError, ValueError):
        return None
    if not math.isfinite(minimum) or not math.isfinite(maximum) or minimum >= maximum:
        return None
    if log_y and minimum <= 0:
        return None
    return minimum, maximum


def _line_error_mode(error_stat: str, plot_options: Sequence[str] | None) -> str:
    """Return the active line uncertainty statistic or disable the band."""

    return error_stat if "uncertainty" in set(plot_options or []) and error_stat in {"sd", "sem"} else "none"


def _hex_rgba(color: str, alpha: float) -> str:
    color = str(color or "#2563EB").lstrip("#")
    if len(color) == 3:
        color = "".join(character * 2 for character in color)
    try:
        red, green, blue = (int(color[index : index + 2], 16) for index in (0, 2, 4))
    except (ValueError, TypeError):
        red, green, blue = 37, 99, 235
    return f"rgba({red},{green},{blue},{alpha})"


def _contrast_text(color: str) -> str:
    color = str(color or "#FFFFFF").lstrip("#")
    if len(color) == 3:
        color = "".join(character * 2 for character in color)
    try:
        red, green, blue = (int(color[index : index + 2], 16) for index in (0, 2, 4))
    except ValueError:
        return "#172033"
    luminance = (0.299 * red + 0.587 * green + 0.114 * blue) / 255
    return "#FFFFFF" if luminance < 0.62 else "#172033"


def _used_wells(datasets: Sequence[Mapping[str, Any]], selected_ids: Sequence[str] | None) -> set[str]:
    selected = set(selected_ids or [])
    return {
        well
        for dataset in datasets
        if dataset.get("dataset_id") in selected
        for well in dataset.get("used_wells", [])
    }


def _empty_figure(message: str) -> go.Figure:
    figure = go.Figure()
    figure.add_annotation(
        text=message,
        x=0.5,
        y=0.5,
        xref="paper",
        yref="paper",
        showarrow=False,
        font={"size": 16, "color": "#627084"},
    )
    figure.update_layout(
        template="plotly_white",
        height=610,
        margin={"l": 70, "r": 30, "t": 55, "b": 65},
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        xaxis={"visible": False},
        yaxis={"visible": False},
    )
    return figure


def _build_figure(
    datasets: Sequence[Mapping[str, Any]],
    selected_ids: Sequence[str] | None,
    groups: Sequence[Mapping[str, Any]],
    interval_minutes: float,
    error_band: str,
    show_replicates: bool,
    title: str,
    y_label: str,
    log_y: bool,
    y_min: Any = None,
    y_max: Any = None,
) -> tuple[go.Figure, int, int]:
    chosen = [dataset for dataset in datasets if dataset.get("dataset_id") in set(selected_ids or [])]
    visible_groups = [group for group in groups if group.get("visible", True)]
    if not chosen:
        return _empty_figure("Select at least one data block."), 0, 0
    if not visible_groups:
        return _empty_figure("Turn on at least one treatment in the treatment list."), 0, 0

    figure = go.Figure()
    dash_styles = ["solid", "dash", "dot", "dashdot"]
    trace_count = 0
    point_count = 0
    for dataset_index, dataset in enumerate(chosen):
        for group in visible_groups:
            if not _group_applies_to_dataset(group, dataset.get("dataset_id", "")):
                continue
            result = aggregate_group(dataset, group.get("wells", []), interval_minutes)
            if not result:
                continue
            times = np.asarray(result["time_minutes"], dtype=float)
            mean = np.asarray(result["mean"], dtype=float)
            color = group.get("color", "#2563EB")
            label = group.get("label", "Group")
            if len(chosen) > 1:
                label = f'{label} · {dataset.get("display_name", dataset.get("sheet_name", "Data"))}'
            line_dash = dash_styles[dataset_index % len(dash_styles)]

            if show_replicates:
                for well, curve in zip(result["wells"], result["curves"]):
                    figure.add_trace(
                        go.Scatter(
                            x=times,
                            y=curve,
                            mode="lines",
                            line={"color": _hex_rgba(color, 0.27), "width": 1, "dash": line_dash},
                            hovertemplate=f"{well}<br>%{{x:g}} min<br>%{{y:.4g}}<extra></extra>",
                            name=f"{label} · {well}",
                            legendgroup=f'{dataset["dataset_id"]}:{group["id"]}',
                            showlegend=False,
                        )
                    )

            error = None
            if error_band in {"sd", "sem"}:
                error = np.asarray(result[error_band], dtype=float)
            if error is not None:
                figure.add_trace(
                    go.Scatter(
                        x=times,
                        y=mean + error,
                        mode="lines",
                        line={"width": 0},
                        hoverinfo="skip",
                        showlegend=False,
                        legendgroup=f'{dataset["dataset_id"]}:{group["id"]}',
                    )
                )
                figure.add_trace(
                    go.Scatter(
                        x=times,
                        y=mean - error,
                        mode="lines",
                        line={"width": 0},
                        fill="tonexty",
                        fillcolor=_hex_rgba(color, 0.16),
                        hoverinfo="skip",
                        showlegend=False,
                        legendgroup=f'{dataset["dataset_id"]}:{group["id"]}',
                    )
                )

            figure.add_trace(
                go.Scatter(
                    x=times,
                    y=mean,
                    mode="lines+markers",
                    line={"color": color, "width": 2.6, "dash": line_dash},
                    marker={"color": color, "size": 5},
                    customdata=np.column_stack((result["sd"], result["sem"], result["n"])),
                    hovertemplate=(
                        "%{x:g} min<br>Mean %{y:.4g}<br>SD %{customdata[0]:.4g}"
                        "<br>SEM %{customdata[1]:.4g}<br>n=%{customdata[2]:.0f}<extra>" + label + "</extra>"
                    ),
                    name=label,
                    legendgroup=f'{dataset["dataset_id"]}:{group["id"]}',
                )
            )
            trace_count += 1
            point_count += len(times)

    if trace_count == 0:
        return _empty_figure("The saved groups do not overlap data-bearing wells in the selected blocks."), 0, 0

    maximum_time = max((max(trace.x) for trace in figure.data if trace.x is not None and len(trace.x)), default=1)
    approx_tick = max(interval_minutes, maximum_time / 10)
    tick_multiple = max(1, math.ceil(approx_tick / interval_minutes))
    custom_y_range = _safe_y_axis_range(y_min, y_max, log_y)
    y_axis: dict[str, Any] = {
        "title": y_label or "Signal (counts/s)",
        "type": "log" if log_y else "linear",
        "gridcolor": "#E8EDF3",
        "zeroline": False,
    }
    if custom_y_range:
        y_axis["range"] = (
            [math.log10(custom_y_range[0]), math.log10(custom_y_range[1])]
            if log_y
            else list(custom_y_range)
        )
    figure.update_layout(
        template="plotly_white",
        height=610,
        title={"text": title or "ROS curves over time", "x": 0.02, "xanchor": "left"},
        margin={"l": 80, "r": 30, "t": 70, "b": 70},
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        hovermode="x unified",
        legend={"orientation": "h", "y": -0.18, "x": 0, "title": None},
        legend_groupclick="toggleitem",
        xaxis={
            "title": f"Elapsed time (min; {interval_minutes:g}-min interpolated grid)",
            "tick0": 0,
            "dtick": interval_minutes * tick_multiple,
            "gridcolor": "#E8EDF3",
            "zeroline": False,
        },
        yaxis=y_axis,
        font={"family": "Inter, Segoe UI, Arial, sans-serif", "color": "#172033"},
        uirevision="ros-figure",
    )
    return figure, trace_count, point_count


def _processed_rows(
    datasets: Sequence[Mapping[str, Any]],
    selected_ids: Sequence[str] | None,
    groups: Sequence[Mapping[str, Any]],
    interval_minutes: float,
) -> list[dict[str, Any]]:
    selected = set(selected_ids or [])
    rows: list[dict[str, Any]] = []
    for dataset in datasets:
        if dataset.get("dataset_id") not in selected:
            continue
        for group in groups:
            if not group.get("visible", True):
                continue
            if not _group_applies_to_dataset(group, dataset.get("dataset_id", "")):
                continue
            result = aggregate_group(dataset, group.get("wells", []), interval_minutes)
            if not result:
                continue
            for index, minute in enumerate(result["time_minutes"]):
                rows.append(
                    {
                        "source": dataset.get("source_name"),
                        "sheet": dataset.get("sheet_name"),
                        "measurement": dataset.get("measurement_name"),
                        "group": group.get("label"),
                        "color": group.get("color"),
                        "time_minutes": minute,
                        "mean": result["mean"][index],
                        "sd": result["sd"][index],
                        "sem": result["sem"][index],
                        "n": result["n"][index],
                        "wells": ";".join(result["wells"]),
                    }
                )
    return rows


def _cumulative_group(
    dataset: Mapping[str, Any],
    wells: Sequence[str],
    interval_minutes: float,
    start_minute: float,
    end_minute: float,
) -> dict[str, Any] | None:
    """Sum each interpolated replicate independently over an inclusive range."""

    result = aggregate_group(dataset, wells, interval_minutes)
    if not result:
        return None
    start, end = sorted((float(start_minute), float(end_minute)))
    times = np.asarray(result["time_minutes"], dtype=float)
    mask = (times >= start) & (times <= end)
    if not mask.any():
        return None
    curves = np.asarray(result["curves"], dtype=float)
    replicate_sums = np.nansum(curves[:, mask], axis=1)
    valid = np.isfinite(replicate_sums)
    replicate_sums = replicate_sums[valid]
    wells_used = [well for well, keep in zip(result["wells"], valid) if keep]
    if replicate_sums.size == 0:
        return None
    mean = float(np.mean(replicate_sums))
    sd = float(np.std(replicate_sums, ddof=1)) if replicate_sums.size > 1 else 0.0
    sem = sd / math.sqrt(replicate_sums.size)
    selected_times = times[mask]
    return {
        "mean": mean,
        "sd": sd,
        "sem": sem,
        "n": int(replicate_sums.size),
        "wells": wells_used,
        "replicate_sums": replicate_sums.tolist(),
        "first_minute": float(selected_times[0]),
        "last_minute": float(selected_times[-1]),
        "point_count": int(mask.sum()),
    }


def _build_cumulative_figure(
    datasets: Sequence[Mapping[str, Any]],
    selected_ids: Sequence[str] | None,
    groups: Sequence[Mapping[str, Any]],
    interval_minutes: float,
    start_minute: float,
    end_minute: float,
    error_stat: str,
) -> tuple[go.Figure, int]:
    chosen = [dataset for dataset in datasets if dataset.get("dataset_id") in set(selected_ids or [])]
    visible_groups = [group for group in groups if group.get("visible", True)]
    if not chosen:
        return _empty_figure("Select at least one data block."), 0
    if not visible_groups:
        return _empty_figure("Turn on at least one treatment in the treatment list."), 0

    labels: list[str] = []
    means: list[float] = []
    errors: list[float] = []
    colors: list[str] = []
    custom: list[list[Any]] = []
    for dataset in chosen:
        for group in visible_groups:
            if not _group_applies_to_dataset(group, dataset.get("dataset_id", "")):
                continue
            summary = _cumulative_group(
                dataset,
                group.get("wells", []),
                interval_minutes,
                start_minute,
                end_minute,
            )
            if not summary:
                continue
            label = group.get("label", "Treatment")
            if len(chosen) > 1:
                label = f'{label}<br><span style="font-size:10px">{dataset.get("display_name", "Data")}</span>'
            labels.append(label)
            means.append(summary["mean"])
            errors.append(summary.get(error_stat, 0.0) if error_stat in {"sd", "sem"} else 0.0)
            colors.append(group.get("color", PALETTE[0]))
            custom.append(
                [
                    summary["sd"],
                    summary["sem"],
                    summary["n"],
                    summary["first_minute"],
                    summary["last_minute"],
                    summary["point_count"],
                    ", ".join(summary["wells"]),
                ]
            )
    if not means:
        return _empty_figure("The selected minute range does not overlap the grouped data."), 0

    figure = go.Figure(
        go.Bar(
            x=labels,
            y=means,
            marker={"color": colors, "line": {"color": "#FFFFFF", "width": 0.7}},
            error_y={
                "type": "data",
                "array": errors,
                "visible": error_stat in {"sd", "sem"},
                "color": "#475569",
                "thickness": 1.4,
                "width": 4,
            },
            customdata=custom,
            hovertemplate=(
                "Mean sum %{y:.4g}<br>SD %{customdata[0]:.4g}<br>SEM %{customdata[1]:.4g}"
                "<br>n=%{customdata[2]:.0f}<br>Minutes %{customdata[3]:g}–%{customdata[4]:g}"
                "<br>%{customdata[5]:.0f} summed points<br>%{customdata[6]}<extra>%{x}</extra>"
            ),
        )
    )
    figure.update_layout(
        template="plotly_white",
        height=540,
        title={"text": "Cumulative signal by treatment", "x": 0.02, "xanchor": "left"},
        margin={"l": 85, "r": 30, "t": 70, "b": 145},
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        showlegend=False,
        xaxis={"title": "Treatment group", "tickangle": -35, "gridcolor": "#E8EDF3"},
        yaxis={"title": "Cumulative signal (sum)", "gridcolor": "#E8EDF3", "zeroline": False},
        font={"family": "Inter, Segoe UI, Arial, sans-serif", "color": "#172033"},
        uirevision="ros-cumulative-figure",
    )
    return figure, len(means)


def _cumulative_rows(
    datasets: Sequence[Mapping[str, Any]],
    selected_ids: Sequence[str] | None,
    groups: Sequence[Mapping[str, Any]],
    interval_minutes: float,
    start_minute: float,
    end_minute: float,
) -> list[dict[str, Any]]:
    """Return one auditable CSV row for every independently summed replicate."""

    selected = set(selected_ids or [])
    rows: list[dict[str, Any]] = []
    for dataset in datasets:
        if dataset.get("dataset_id") not in selected:
            continue
        for group in groups:
            if not group.get("visible", True):
                continue
            if not _group_applies_to_dataset(group, dataset.get("dataset_id", "")):
                continue
            summary = _cumulative_group(
                dataset,
                group.get("wells", []),
                interval_minutes,
                start_minute,
                end_minute,
            )
            if not summary:
                continue
            for well, cumulative_signal in zip(summary["wells"], summary["replicate_sums"]):
                rows.append(
                    {
                        "source": dataset.get("source_name"),
                        "sheet": dataset.get("sheet_name"),
                        "measurement": dataset.get("measurement_name"),
                        "group": group.get("label"),
                        "well": well,
                        "start_minute": summary["first_minute"],
                        "end_minute": summary["last_minute"],
                        "interval_minutes": interval_minutes,
                        "summed_points": summary["point_count"],
                        "cumulative_signal": cumulative_signal,
                        "group_mean": summary["mean"],
                        "group_sd": summary["sd"],
                        "group_sem": summary["sem"],
                        "n": summary["n"],
                    }
                )
    return rows


def _group_summary(groups: Sequence[Mapping[str, Any]]) -> list[Any]:
    if not groups:
        return [html.Div("No replicate groups yet.", className="empty-note")]
    cards = []
    for group in groups:
        cards.append(
            html.Div(
                [
                    html.Div(
                        dcc.Checklist(
                            id={"type": "group-visible-editor", "group": group["id"]},
                            options=[{"label": "", "value": "shown"}],
                            value=["shown"] if group.get("visible", True) else [],
                            className="group-visible-toggle",
                        ),
                        title="Show this treatment on both graphs",
                    ),
                    dcc.Input(
                        id={"type": "group-color-editor", "group": group["id"]},
                        value=group.get("color", PALETTE[0]),
                        type="color",
                        className="group-card-color",
                    ),
                    html.Div(
                        [
                            dcc.Input(
                                id={"type": "group-name-editor", "group": group["id"]},
                                value=group.get("label", "Group"),
                                type="text",
                                debounce=True,
                                className="group-name-input",
                            ),
                            html.Small(
                                f'Data: {group.get("source_label", "All selected data blocks")}',
                                className="group-source-label",
                            ),
                            html.Small(
                                "Wells: " + ", ".join(group.get("wells", [])),
                                className="group-well-label",
                            ),
                        ],
                        className="group-card-copy",
                    ),
                    html.Button(
                        "Edit wells",
                        id={"type": "group-edit-wells", "group": group["id"]},
                        n_clicks=0,
                        className="group-card-action",
                        title="Load these wells into the plate editor",
                    ),
                    html.Button(
                        html.Span("\N{WASTEBASKET}", **{"aria-hidden": "true"}),
                        id={"type": "group-trash", "group": group["id"]},
                        n_clicks=0,
                        className="group-trash-button",
                        title="Remove this treatment",
                        **{"aria-label": f'Remove {group.get("label", "treatment")}'},
                    ),
                ],
                className="group-card" + (" group-card-hidden" if not group.get("visible", True) else ""),
            )
        )
    return cards


def _apply_group_card_values(
    groups: Sequence[Mapping[str, Any]],
    requested_names: Mapping[str, str],
    requested_colors: Mapping[str, str],
    requested_visibility: Mapping[str, bool],
) -> tuple[list[dict[str, Any]], bool]:
    """Apply the always-visible treatment-list controls to stored groups."""

    updated = [dict(group) for group in groups]
    changed = False
    for group in updated:
        group_id = group.get("id")
        requested_name = requested_names.get(group_id)
        requested_color = requested_colors.get(group_id)
        requested_visible = requested_visibility.get(group_id)
        if requested_name is not None and requested_name != group.get("label"):
            group["label"] = requested_name
            changed = True
        if requested_color and requested_color != group.get("color"):
            group["color"] = requested_color
            changed = True
        if requested_visible is not None and requested_visible != group.get("visible", True):
            group["visible"] = requested_visible
            changed = True
    return updated, changed


def _remove_group_by_id(
    groups: Sequence[Mapping[str, Any]], group_id: str
) -> tuple[list[dict[str, Any]], bool]:
    updated = [dict(group) for group in groups if group.get("id") != group_id]
    return updated, len(updated) != len(groups)


def _plate() -> html.Div:
    cells: list[Any] = [html.Div("", className="plate-corner")]
    cells.extend(
        html.Button(
            str(column),
            id={"type": "column-button", "column": column},
            n_clicks=0,
            className="plate-header-button",
            title=f"Toggle column {column}",
        )
        for column in COLUMNS
    )
    for row in ROWS:
        cells.append(
            html.Button(
                row,
                id={"type": "row-button", "row": row},
                n_clicks=0,
                className="plate-header-button",
                title=f"Toggle row {row}",
            )
        )
        cells.extend(
            html.Button(
                f"{row}{column}",
                id={"type": "well-button", "well": f"{row}{column}"},
                n_clicks=0,
                className="well-button",
                title=f"Toggle well {row}{column}",
            )
            for column in COLUMNS
        )
    return html.Div(cells, className="plate-grid")


def make_layout() -> html.Div:
    initial_options = _dataset_options(INITIAL_DATASETS)
    initial_values = [option["value"] for option in initial_options]
    load_message = (
        f"Loaded {len(INITIAL_DATASETS)} data block(s) from the app folder."
        if INITIAL_DATASETS
        else "Upload one or more .xlsx files to begin."
    )
    if INITIAL_ERRORS:
        load_message += " " + " | ".join(INITIAL_ERRORS)
    return html.Div(
        [
            dcc.Store(id="datasets-store", data=INITIAL_DATASETS),
            dcc.Store(id="selected-wells-store", data=[]),
            html.Div(id="plate-selection-sync", style={"display": "none"}),
            dcc.Store(id="groups-store", data=[]),
            dcc.Store(id="active-group-store", data=None),
            dcc.Download(id="download-script"),
            dcc.Download(id="download-csv"),
            dcc.Download(id="download-cumulative-csv"),
            html.Header(
                [
                    html.Div("ROS", className="brand-mark"),
                    html.Div(
                        [
                            html.H1("Plate curve studio"),
                            html.P("Technical-replicate grouping and reproducible kinetic plots"),
                        ]
                    ),
                ],
                className="app-header",
            ),
            html.Main(
                [
                    html.Aside(
                        [
                            html.Section(
                                [
                                    html.Div([html.Span("1", className="step-number"), html.H2("Load data")], className="section-title"),
                                    dcc.Upload(
                                        id="upload-workbooks",
                                        children=html.Div([html.Strong("Drop Excel files"), html.Span(" or click to browse")]),
                                        multiple=True,
                                        accept=".xlsx",
                                        className="upload-box",
                                    ),
                                    html.Div(load_message, id="load-status", className="status-text"),
                                    html.Button("Clear loaded data", id="clear-data", n_clicks=0, className="button ghost small"),
                                    html.Label("Data blocks to plot", className="field-label"),
                                    dcc.Checklist(
                                        id="selected-datasets",
                                        options=initial_options,
                                        value=initial_values,
                                        className="dataset-list",
                                    ),
                                ],
                                className="panel-section",
                            ),
                            html.Section(
                                [
                                    html.Div([html.Span("2", className="step-number"), html.H2("Group replicates")], className="section-title"),
                                    html.Label("Default column layout", className="field-label preset-label"),
                                    html.Div(
                                        [
                                            dcc.Dropdown(
                                                id="layout-preset",
                                                options=[
                                                    {"label": "12 treatments · rows A–D (4 replicates)", "value": "a_d"},
                                                    {"label": "12 treatments · rows A–F (6 replicates)", "value": "a_f"},
                                                    {"label": "12 treatments · rows A–H (8 replicates)", "value": "a_h"},
                                                    {"label": "12 treatments · rows C–H (6 replicates)", "value": "c_h"},
                                                    {"label": "12 treatments · rows E–H (4 replicates)", "value": "e_h"},
                                                    {"label": "12 treatments · rows G–H (2 replicates)", "value": "g_h"},
                                                ],
                                                value="a_d",
                                                clearable=False,
                                            ),
                                            html.Button(
                                                "Add layout groups",
                                                id="apply-layout",
                                                n_clicks=0,
                                                className="button secondary small",
                                            ),
                                        ],
                                        className="preset-row",
                                    ),
                                    html.P(
                                        "Adds one treatment group per column for each selected data block. Existing groups remain unless they overlap within the same sheet.",
                                        className="helper-text preset-help",
                                    ),
                                    html.Div(className="section-divider"),
                                    html.P("Click or drag across wells, use a row/column header, or add a rectangular range.", className="helper-text"),
                                    html.Div(
                                        [
                                            dcc.Dropdown(id="range-start", options=WELLS, placeholder="Start well", className="compact-dropdown"),
                                            dcc.Dropdown(id="range-end", options=WELLS, placeholder="End well", className="compact-dropdown"),
                                            html.Button("Add range", id="add-range", n_clicks=0, className="button secondary small"),
                                        ],
                                        className="range-row",
                                    ),
                                    html.Div(
                                        [
                                            html.Button("Use all measured wells", id="select-used", n_clicks=0, className="text-button"),
                                            html.Button("Clear selection", id="clear-selection", n_clicks=0, className="text-button"),
                                        ],
                                        className="inline-actions",
                                    ),
                                    _plate(),
                                    html.Div(id="selection-count", className="selection-count"),
                                    html.Div(
                                        "New groups will be created for the selected data blocks.",
                                        id="group-scope-note",
                                        className="group-scope-note",
                                    ),
                                    html.Div(
                                        [
                                            html.Div(
                                                [
                                                    html.Label("Legend label", className="field-label"),
                                                    dcc.Input(id="group-label", value="Group 1", type="text", debounce=True),
                                                ],
                                                className="grow-field",
                                            ),
                                            html.Div(
                                                [
                                                    html.Label("Color", className="field-label"),
                                                    dcc.Input(id="group-color", value=PALETTE[0], type="color", className="color-input"),
                                                ]
                                            ),
                                        ],
                                        className="label-color-row",
                                    ),
                                    html.Div(
                                        [
                                            html.Button("New", id="new-group", n_clicks=0, className="button ghost"),
                                            html.Button("Save group", id="save-group", n_clicks=0, className="button primary"),
                                        ],
                                        className="button-row",
                                    ),
                                    html.Div(id="group-message", className="status-text"),
                                    html.Div(
                                        [
                                            dcc.Dropdown(
                                                id="palette-scheme",
                                                options=[
                                                    {"label": scheme["label"], "value": scheme_name}
                                                    for scheme_name, scheme in COLOR_SCHEMES.items()
                                                ],
                                                value=DEFAULT_COLOR_SCHEME,
                                                clearable=False,
                                                className="compact-dropdown",
                                            ),
                                            dcc.Dropdown(
                                                id="palette-group-size",
                                                options=[
                                                    {"label": "2-color cycle (A-B-A-B)", "value": 2},
                                                    {"label": "3-color cycle (A-B-C)", "value": 3},
                                                    {"label": "4-color cycle (A-B-C-D)", "value": 4},
                                                ],
                                                value=2,
                                                clearable=False,
                                                className="compact-dropdown",
                                            ),
                                            html.Button(
                                                "Apply color palette",
                                                id="apply-palette",
                                                n_clicks=0,
                                                className="button secondary small",
                                            ),
                                        ],
                                        className="palette-row",
                                    ),
                                    html.Div(id="group-summary", children=_group_summary([]), className="group-summary"),
                                ],
                                className="panel-section",
                            ),
                        ],
                        className="control-panel",
                    ),
                    html.Section(
                        [
                            html.Div(
                                [
                                    html.Div(
                                        [
                                            html.Label("Chart title", className="field-label"),
                                            dcc.Input(id="chart-title", value="ROS curves over time", type="text", debounce=True),
                                        ],
                                        className="plot-field wide",
                                    ),
                                    html.Div(
                                        [
                                            html.Label("Y-axis label", className="field-label"),
                                            dcc.Input(id="y-axis-label", value="Signal (counts/s)", type="text", debounce=True),
                                        ],
                                        className="plot-field wide",
                                    ),
                                    html.Div(
                                        [
                                            html.Label("Minute interval", className="field-label"),
                                            dcc.Input(id="minute-interval", value=1, min=1, step=1, type="number"),
                                        ],
                                        className="plot-field compact",
                                    ),
                                    html.Div(
                                        [
                                            html.Label("Line uncertainty", className="field-label"),
                                            dcc.Dropdown(
                                                id="error-band",
                                                options=[
                                                    {"label": "SD", "value": "sd"},
                                                    {"label": "SEM", "value": "sem"},
                                                ],
                                                value="sd",
                                                clearable=False,
                                            ),
                                        ],
                                        className="plot-field compact",
                                    ),
                                    html.Div(
                                        [
                                            html.Label("Y-axis range (optional)", className="field-label"),
                                            html.Div(
                                                [
                                                    dcc.Input(
                                                        id="y-axis-min",
                                                        value=None,
                                                        type="number",
                                                        placeholder="Min",
                                                    ),
                                                    dcc.Input(
                                                        id="y-axis-max",
                                                        value=None,
                                                        type="number",
                                                        placeholder="Max",
                                                    ),
                                                ],
                                                className="axis-range-inputs",
                                            ),
                                        ],
                                        className="plot-field axis-range-field",
                                    ),
                                    dcc.Checklist(
                                        id="plot-options",
                                        options=[
                                            {"label": "Show line error band", "value": "uncertainty"},
                                            {"label": "Show replicate curves", "value": "replicates"},
                                            {"label": "Log Y axis", "value": "log"},
                                        ],
                                        value=["uncertainty"],
                                        className="plot-checks",
                                    ),
                                ],
                                className="plot-toolbar",
                            ),
                            dcc.Graph(
                                id="ros-graph",
                                figure=_empty_figure("Create a replicate group to begin."),
                                config={
                                    "displaylogo": False,
                                    "toImageButtonOptions": {"format": "svg", "filename": "ros_curves"},
                                },
                                className="graph-card",
                            ),
                            html.Div(
                                [
                                    html.Div(
                                        [
                                            html.Strong("Time normalization"),
                                            html.Span(
                                                "Curves are linearly interpolated to exact whole-minute points. A near-nominal sampling cadence or endpoint is snapped to the clean schedule."
                                            ),
                                        ],
                                        className="method-note",
                                    ),
                                    html.Div(
                                        [
                                            html.Div(id="plot-status", className="plot-status"),
                                            html.Button(
                                                "Download SVG",
                                                id="export-line-svg",
                                                n_clicks=0,
                                                className="button secondary small",
                                            ),
                                            html.Span(id="line-svg-export-status", className="export-status"),
                                        ],
                                        className="graph-export-actions",
                                    ),
                                ],
                                className="under-graph",
                            ),
                            html.Section(
                                [
                                    html.Div(
                                        [
                                            html.Div(
                                                [
                                                    html.H2("Cumulative signal comparison"),
                                                    html.P(
                                                        "Each technical replicate is summed independently over the inclusive minute range, then treatment means and SD/SEM are calculated."
                                                    ),
                                                ]
                                            ),
                                            html.Div(
                                                [
                                                    html.Div(
                                                        [
                                                            html.Label("Start minute", className="field-label"),
                                                            dcc.Input(id="cumulative-start", type="number", value=0, min=0, step=1),
                                                        ],
                                                        className="cumulative-field",
                                                    ),
                                                    html.Div(
                                                        [
                                                            html.Label("End minute", className="field-label"),
                                                            dcc.Input(id="cumulative-end", type="number", value=60, min=0, step=1),
                                                        ],
                                                        className="cumulative-field",
                                                    ),
                                                    html.Div(
                                                        [
                                                            html.Label("Error bars", className="field-label"),
                                                            dcc.Dropdown(
                                                                id="cumulative-error",
                                                                options=[
                                                                    {"label": "SD", "value": "sd"},
                                                                    {"label": "SEM", "value": "sem"},
                                                                    {"label": "None", "value": "none"},
                                                                ],
                                                                value="sd",
                                                                clearable=False,
                                                            ),
                                                        ],
                                                        className="cumulative-field error-field",
                                                    ),
                                                ],
                                                className="cumulative-controls",
                                            ),
                                        ],
                                        className="cumulative-heading",
                                    ),
                                    dcc.Graph(
                                        id="cumulative-graph",
                                        figure=_empty_figure("Create replicate groups to compare cumulative signal."),
                                        config={
                                            "displaylogo": False,
                                            "toImageButtonOptions": {
                                                "format": "svg",
                                                "filename": "ros_cumulative_signal",
                                            },
                                        },
                                        className="graph-card",
                                    ),
                                    html.Div(
                                        [
                                            html.Div(id="cumulative-status", className="plot-status"),
                                            html.Div(
                                                [
                                                    html.Button(
                                                        "Download cumulative CSV",
                                                        id="export-cumulative-csv",
                                                        n_clicks=0,
                                                        className="button secondary",
                                                    ),
                                                    html.Button(
                                                        "Download SVG",
                                                        id="export-cumulative-svg",
                                                        n_clicks=0,
                                                        className="button secondary",
                                                    ),
                                                    html.Span(id="cumulative-svg-export-status", className="export-status"),
                                                ],
                                                className="graph-export-actions",
                                            ),
                                        ],
                                        className="cumulative-footer",
                                    ),
                                ],
                                className="cumulative-panel",
                            ),
                            html.Div(
                                [
                                    html.Div(
                                        [
                                            html.H2("Archive this analysis"),
                                            html.P("Export the normalized summary or a standalone Python script with the current files, groups, colors, and plot settings embedded."),
                                        ]
                                    ),
                                    html.Div(
                                        [
                                            html.Button("Download processed CSV", id="export-csv", n_clicks=0, className="button secondary"),
                                            html.Button("Download archival script", id="export-script", n_clicks=0, className="button primary"),
                                        ],
                                        className="export-actions",
                                    ),
                                ],
                                className="archive-panel",
                            ),
                        ],
                        className="plot-panel",
                    ),
                ],
                className="workspace",
            ),
        ],
        className="app-shell",
    )


app = Dash(__name__, title="ROS Plate Curve Studio", suppress_callback_exceptions=True)
app.layout = make_layout


app.clientside_callback(
    """
    function(selectedWells) {
        const selected = Array.isArray(selectedWells) ? selectedWells.slice() : [];
        window.rosPlateSelection = selected;
        document.querySelectorAll('.well-button').forEach(function(button) {
            let well = null;
            try { well = JSON.parse(button.id).well; } catch (error) { return; }
            const isSelected = selected.includes(well);
            button.classList.toggle('drag-selected', isSelected);
            button.classList.toggle('drag-deselected', !isSelected);
        });
        return selected.length;
    }
    """,
    Output("plate-selection-sync", "children"),
    Input("selected-wells-store", "data"),
)


def _svg_export_callback(graph_id: str, filename: str) -> str:
    return f"""
    function(nClicks) {{
        if (!nClicks) {{ return window.dash_clientside.no_update; }}
        const graph = document.querySelector('#{graph_id} .js-plotly-plot');
        if (!graph || !window.Plotly) {{ return 'Build the figure before exporting SVG.'; }}
        try {{
            window.Plotly.downloadImage(graph, {{format: 'svg', filename: '{filename}'}});
            return '';
        }} catch (error) {{
            return 'SVG export failed. Please try again.';
        }}
    }}
    """


app.clientside_callback(
    _svg_export_callback("ros-graph", "ros_curves"),
    Output("line-svg-export-status", "children"),
    Input("export-line-svg", "n_clicks"),
    prevent_initial_call=True,
)


app.clientside_callback(
    _svg_export_callback("cumulative-graph", "ros_cumulative_signal"),
    Output("cumulative-svg-export-status", "children"),
    Input("export-cumulative-svg", "n_clicks"),
    prevent_initial_call=True,
)


@app.callback(
    Output("datasets-store", "data"),
    Output("load-status", "children"),
    Output("selected-datasets", "options"),
    Output("selected-datasets", "value"),
    Input("upload-workbooks", "contents"),
    Input("clear-data", "n_clicks"),
    State("upload-workbooks", "filename"),
    State("datasets-store", "data"),
    prevent_initial_call=True,
)
def load_data(contents, _clear_clicks, filenames, current_datasets):
    trigger = ctx.triggered_id
    if trigger == "clear-data":
        return [], "Loaded data cleared.", [], []
    if not contents:
        return no_update, no_update, no_update, no_update
    if isinstance(contents, str):
        contents, filenames = [contents], [filenames]
    datasets = list(current_datasets or [])
    errors = []
    loaded_count = 0
    for content, filename in zip(contents, filenames or []):
        try:
            parsed = [dataset.to_dict() for dataset in parse_upload(content, filename)]
            parsed_ids = {dataset["dataset_id"] for dataset in parsed}
            datasets = [dataset for dataset in datasets if dataset.get("dataset_id") not in parsed_ids]
            datasets.extend(parsed)
            loaded_count += len(parsed)
        except Exception as exc:
            errors.append(f"{filename}: {exc}")
    options = _dataset_options(datasets)
    status = f"Loaded {loaded_count} new data block(s); {len(datasets)} total."
    if errors:
        status += " Could not load: " + " | ".join(errors)
    return datasets, status, options, [option["value"] for option in options]


@app.callback(
    Output("selected-wells-store", "data"),
    Output("groups-store", "data"),
    Output("active-group-store", "data"),
    Output("group-label", "value"),
    Output("group-color", "value"),
    Output("group-message", "children"),
    Input({"type": "row-button", "row": ALL}, "n_clicks"),
    Input({"type": "column-button", "column": ALL}, "n_clicks"),
    Input("add-range", "n_clicks"),
    Input("select-used", "n_clicks"),
    Input("clear-selection", "n_clicks"),
    Input("apply-layout", "n_clicks"),
    Input("apply-palette", "n_clicks"),
    Input("new-group", "n_clicks"),
    Input("save-group", "n_clicks"),
    Input({"type": "group-edit-wells", "group": ALL}, "n_clicks"),
    State("layout-preset", "value"),
    State("palette-scheme", "value"),
    State("palette-group-size", "value"),
    State("range-start", "value"),
    State("range-end", "value"),
    State("selected-wells-store", "data"),
    State("groups-store", "data"),
    State("group-label", "value"),
    State("group-color", "value"),
    State("datasets-store", "data"),
    State("selected-datasets", "value"),
    State("active-group-store", "data"),
    prevent_initial_call=True,
)
def edit_groups(
    _row_clicks,
    _column_clicks,
    _range_clicks,
    _used_clicks,
    _clear_clicks,
    _apply_layout_clicks,
    _apply_palette_clicks,
    _new_clicks,
    _save_clicks,
    _edit_well_clicks,
    layout_preset,
    palette_scheme,
    palette_group_size,
    range_start,
    range_end,
    selected_wells,
    groups,
    label,
    color,
    datasets,
    selected_datasets,
    active_group,
):
    trigger = ctx.triggered_id
    selected = set(selected_wells or [])
    groups = [dict(group) for group in (groups or [])]

    if isinstance(trigger, dict) and trigger.get("type") == "row-button":
        row_wells = {f'{trigger["row"]}{column}' for column in COLUMNS}
        selected = selected - row_wells if row_wells <= selected else selected | row_wells
        return sorted(selected, key=WELLS.index), no_update, no_update, no_update, no_update, ""
    if isinstance(trigger, dict) and trigger.get("type") == "column-button":
        column_wells = {f'{row}{trigger["column"]}' for row in ROWS}
        selected = selected - column_wells if column_wells <= selected else selected | column_wells
        return sorted(selected, key=WELLS.index), no_update, no_update, no_update, no_update, ""
    if trigger == "add-range":
        if not range_start or not range_end:
            return no_update, no_update, no_update, no_update, no_update, "Choose both ends of the rectangular range."
        start_row, start_column = ROWS.index(range_start[0]), int(range_start[1:])
        end_row, end_column = ROWS.index(range_end[0]), int(range_end[1:])
        for row_index in range(min(start_row, end_row), max(start_row, end_row) + 1):
            for column in range(min(start_column, end_column), max(start_column, end_column) + 1):
                selected.add(f"{ROWS[row_index]}{column}")
        return sorted(selected, key=WELLS.index), no_update, no_update, no_update, no_update, "Range added to the current selection."
    if trigger == "select-used":
        selected = _used_wells(datasets or [], selected_datasets)
        return sorted(selected, key=WELLS.index), no_update, no_update, no_update, no_update, "Selected all measured wells in the active data blocks."
    if trigger == "clear-selection":
        return [], no_update, no_update, no_update, no_update, "Selection cleared."
    if trigger == "apply-layout":
        selected_lookup = {
            dataset.get("dataset_id"): dataset
            for dataset in (datasets or [])
            if dataset.get("dataset_id") in set(selected_datasets or [])
        }
        if not selected_lookup:
            return no_update, no_update, no_update, no_update, no_update, "Select at least one data block before adding a layout."
        new_groups = []
        for dataset_id in selected_datasets or []:
            dataset = selected_lookup.get(dataset_id)
            if not dataset:
                continue
            new_groups.extend(
                _groups_for_layout(
                    layout_preset,
                    dataset_id=dataset_id,
                    source_label=dataset.get("display_name", dataset.get("sheet_name", "Data block")),
                )
            )
        replicate_count = len(new_groups[0]["wells"]) if new_groups else 0
        groups, replaced_count = _add_layout_groups(groups, new_groups)
        replacement_note = (
            f" Replaced {replaced_count} overlapping group(s)."
            if replaced_count
            else " Existing groups were preserved."
        )
        return (
            [],
            groups,
            None,
            f"Group {len(groups) + 1}",
            PALETTE[len(groups) % len(PALETTE)],
            f"Added {len(new_groups)} sheet-specific treatments with {replicate_count} technical replicates each."
            + replacement_note,
        )
    if trigger == "apply-palette":
        if not groups:
            return no_update, no_update, no_update, no_update, no_update, "Create treatment groups before applying a palette."
        try:
            group_size = int(palette_group_size)
        except (TypeError, ValueError):
            group_size = 2
        scheme_name = palette_scheme if palette_scheme in COLOR_SCHEMES else DEFAULT_COLOR_SCHEME
        groups = _apply_repeating_palette(groups, group_size, scheme_name)
        scheme_label = COLOR_SCHEMES[scheme_name]["label"]
        return no_update, groups, no_update, no_update, no_update, f"Applied {scheme_label} as a repeating {group_size}-color palette."
    if isinstance(trigger, dict) and trigger.get("type") == "group-edit-wells":
        if not ctx.triggered[0].get("value"):
            return no_update, no_update, no_update, no_update, no_update, no_update
        group = next((item for item in groups if item.get("id") == trigger.get("group")), None)
        if group:
            return group.get("wells", []), no_update, group.get("id"), group.get("label"), group.get("color"), "Editing treatment wells."
    if trigger == "new-group":
        return [], no_update, None, f"Group {len(groups) + 1}", PALETTE[len(groups) % len(PALETTE)], "Creating a new group."
    if trigger == "save-group":
        if not selected:
            return no_update, no_update, no_update, no_update, no_update, "Select at least one well before saving."
        clean_label = (label or "").strip()
        if not clean_label:
            return no_update, no_update, no_update, no_update, no_update, "Enter a legend label before saving."
        dataset_lookup = {dataset.get("dataset_id"): dataset for dataset in (datasets or [])}
        existing = next((group for group in groups if group.get("id") == active_group), None)
        if existing:
            scope_ids = list(existing.get("dataset_ids", []))
            scope_label = existing.get("source_label", "All selected data blocks")
            candidates = [
                {
                    "id": existing["id"],
                    "label": clean_label,
                    "color": color or existing.get("color", PALETTE[0]),
                    "wells": sorted(selected, key=WELLS.index),
                    "visible": existing.get("visible", True),
                    "dataset_ids": scope_ids,
                    "source_label": scope_label,
                }
            ]
        else:
            selected_scope = [dataset_id for dataset_id in (selected_datasets or []) if dataset_id in dataset_lookup]
            if not selected_scope:
                return no_update, no_update, no_update, no_update, no_update, "Select at least one data block before saving a group."
            candidates = []
            for dataset_id in selected_scope:
                dataset = dataset_lookup[dataset_id]
                candidates.append(
                    {
                        "id": uuid.uuid4().hex[:10],
                        "label": clean_label,
                        "color": color or PALETTE[len(groups) % len(PALETTE)],
                        "wells": sorted(selected, key=WELLS.index),
                        "visible": True,
                        "dataset_ids": [dataset_id],
                        "source_label": dataset.get("display_name", dataset.get("sheet_name", "Data block")),
                    }
                )

        candidate_ids = {candidate["id"] for candidate in candidates}
        for group in groups:
            if group.get("id") in candidate_ids:
                continue
            if any(_group_scopes_overlap(group, candidate) for candidate in candidates):
                group["wells"] = [well for well in group.get("wells", []) if well not in selected]
        groups = [group for group in groups if group.get("wells") or group.get("id") in candidate_ids]
        for candidate in candidates:
            existing_index = next((index for index, group in enumerate(groups) if group.get("id") == candidate["id"]), None)
            if existing_index is None:
                groups.append(candidate)
            else:
                groups[existing_index] = candidate
        save_note = f" across {len(candidates)} data blocks" if len(candidates) > 1 else ""
        return (
            [],
            groups,
            None,
            f"Group {len(groups) + 1}",
            PALETTE[len(groups) % len(PALETTE)],
            f'Saved “{clean_label}”{save_note}. Selection cleared.',
        )
    return no_update, no_update, no_update, no_update, no_update, no_update


@app.callback(
    Output({"type": "well-button", "well": ALL}, "style"),
    Output({"type": "well-button", "well": ALL}, "disabled"),
    Output("selection-count", "children"),
    Input("selected-wells-store", "data"),
    Input("groups-store", "data"),
    Input("datasets-store", "data"),
    Input("selected-datasets", "value"),
)
def style_plate(selected_wells, groups, datasets, selected_datasets):
    selected = set(selected_wells or [])
    available = _used_wells(datasets or [], selected_datasets)
    assignments = {
        well: group
        for group in (groups or [])
        for well in group.get("wells", [])
    }
    styles, disabled = [], []
    for well in WELLS:
        style: dict[str, Any] = {}
        if well in assignments:
            color = assignments[well].get("color", "#2563EB")
            style.update({"backgroundColor": color, "color": _contrast_text(color), "borderColor": color})
        if well in selected:
            style.update({"outline": "3px solid #111827", "outlineOffset": "2px", "transform": "scale(1.04)"})
        if well not in available:
            style.update({"opacity": 0.32})
        styles.append(style)
        disabled.append(well not in available)
    measured_selected = len(selected & available)
    return styles, disabled, f"{measured_selected} measured well(s) selected"


@app.callback(Output("group-summary", "children"), Input("groups-store", "data"))
def show_groups(groups):
    return _group_summary(groups or [])


@app.callback(
    Output("group-scope-note", "children"),
    Input("datasets-store", "data"),
    Input("selected-datasets", "value"),
    Input("active-group-store", "data"),
    Input("groups-store", "data"),
)
def show_group_scope(datasets, selected_ids, active_group, groups):
    if active_group:
        group = next((item for item in (groups or []) if item.get("id") == active_group), None)
        if group:
            return f'Editing data block: {group.get("source_label", "All selected data blocks")}'
    labels = [
        dataset.get("display_name", dataset.get("sheet_name", "Data block"))
        for dataset in (datasets or [])
        if dataset.get("dataset_id") in set(selected_ids or [])
    ]
    if not labels:
        return "Select one or more data blocks before creating treatment groups."
    return "New groups will be created separately for: " + " | ".join(labels)


@app.callback(
    Output("groups-store", "data", allow_duplicate=True),
    Output("active-group-store", "data", allow_duplicate=True),
    Output("selected-wells-store", "data", allow_duplicate=True),
    Output("group-label", "value", allow_duplicate=True),
    Output("group-color", "value", allow_duplicate=True),
    Output("group-message", "children", allow_duplicate=True),
    Input({"type": "group-name-editor", "group": ALL}, "value"),
    Input({"type": "group-color-editor", "group": ALL}, "value"),
    Input({"type": "group-visible-editor", "group": ALL}, "value"),
    Input({"type": "group-trash", "group": ALL}, "n_clicks"),
    State({"type": "group-name-editor", "group": ALL}, "id"),
    State({"type": "group-color-editor", "group": ALL}, "id"),
    State({"type": "group-visible-editor", "group": ALL}, "id"),
    State("groups-store", "data"),
    State("active-group-store", "data"),
    prevent_initial_call=True,
)
def update_group_cards(
    names,
    colors,
    visibility_values,
    _trash_clicks,
    name_ids,
    color_ids,
    visibility_ids,
    groups,
    active_group,
):
    """Persist inline treatment controls and remove trashed treatments."""

    if not groups:
        return no_update, no_update, no_update, no_update, no_update, no_update
    trigger = ctx.triggered_id
    if isinstance(trigger, dict) and trigger.get("type") == "group-trash":
        if not ctx.triggered[0].get("value"):
            return no_update, no_update, no_update, no_update, no_update, no_update
        deleted_id = trigger.get("group")
        updated, removed = _remove_group_by_id(groups, deleted_id)
        if not removed:
            return no_update, no_update, no_update, no_update, no_update, no_update
        if active_group == deleted_id:
            return (
                updated,
                None,
                [],
                f"Group {len(updated) + 1}",
                PALETTE[len(updated) % len(PALETTE)],
                "Treatment removed.",
            )
        return updated, no_update, no_update, no_update, no_update, "Treatment removed."

    requested_names = {
        editor_id["group"]: (str(name or "").strip() or "Unnamed treatment")
        for editor_id, name in zip(name_ids or [], names or [])
    }
    requested_colors = {
        editor_id["group"]: color
        for editor_id, color in zip(color_ids or [], colors or [])
    }
    requested_visibility = {
        editor_id["group"]: "shown" in (value or [])
        for editor_id, value in zip(visibility_ids or [], visibility_values or [])
    }
    updated, changed = _apply_group_card_values(
        groups,
        requested_names,
        requested_colors,
        requested_visibility,
    )
    if not changed:
        return no_update, no_update, no_update, no_update, no_update, no_update
    active_updated = next((group for group in updated if group.get("id") == active_group), None)
    active_original = next((group for group in groups if group.get("id") == active_group), None)
    active_label = (
        active_updated.get("label")
        if active_updated and active_original and active_updated.get("label") != active_original.get("label")
        else no_update
    )
    active_color = (
        active_updated.get("color")
        if active_updated and active_original and active_updated.get("color") != active_original.get("color")
        else no_update
    )
    return updated, no_update, no_update, active_label, active_color, ""


@app.callback(
    Output("ros-graph", "figure"),
    Output("plot-status", "children"),
    Input("datasets-store", "data"),
    Input("selected-datasets", "value"),
    Input("groups-store", "data"),
    Input("minute-interval", "value"),
    Input("error-band", "value"),
    Input("plot-options", "value"),
    Input("chart-title", "value"),
    Input("y-axis-label", "value"),
    Input("y-axis-min", "value"),
    Input("y-axis-max", "value"),
)
def update_plot(datasets, selected_ids, groups, interval, error_band, plot_options, title, y_label, y_min, y_max):
    interval = _safe_interval(interval)
    options = set(plot_options or [])
    active_error = _line_error_mode(error_band or "sd", plot_options)
    figure, traces, points = _build_figure(
        datasets or [],
        selected_ids,
        groups or [],
        interval,
        active_error,
        "replicates" in options,
        title or "ROS curves over time",
        y_label or "Signal (counts/s)",
        "log" in options,
        y_min,
        y_max,
    )
    if traces:
        range_note = " · custom Y range" if _safe_y_axis_range(y_min, y_max, "log" in options) else ""
        return figure, f"{traces} mean curve(s) · {points} normalized time points{range_note}"
    return figure, "Waiting for a plottable replicate group."


@app.callback(
    Output("cumulative-graph", "figure"),
    Output("cumulative-status", "children"),
    Input("datasets-store", "data"),
    Input("selected-datasets", "value"),
    Input("groups-store", "data"),
    Input("minute-interval", "value"),
    Input("cumulative-start", "value"),
    Input("cumulative-end", "value"),
    Input("cumulative-error", "value"),
)
def update_cumulative_plot(datasets, selected_ids, groups, interval, start, end, error_stat):
    interval = _safe_interval(interval)
    start, end = _safe_minute_range(start, end)
    figure, bars = _build_cumulative_figure(
        datasets or [],
        selected_ids,
        groups or [],
        interval,
        start,
        end,
        error_stat or "sd",
    )
    if bars:
        return figure, f"{bars} treatment bar(s) · inclusive range {start:g}–{end:g} min · {interval:g}-min grid"
    return figure, "Waiting for a plottable treatment group and minute range."


@app.callback(
    Output("download-csv", "data"),
    Input("export-csv", "n_clicks"),
    State("datasets-store", "data"),
    State("selected-datasets", "value"),
    State("groups-store", "data"),
    State("minute-interval", "value"),
    prevent_initial_call=True,
)
def export_csv(_clicks, datasets, selected_ids, groups, interval):
    rows = _processed_rows(datasets or [], selected_ids, groups or [], _safe_interval(interval))
    if not rows:
        return no_update
    buffer = io.StringIO()
    writer = csv.DictWriter(buffer, fieldnames=list(rows[0]))
    writer.writeheader()
    writer.writerows(rows)
    return dcc.send_string(buffer.getvalue(), "ros_processed.csv")


@app.callback(
    Output("download-cumulative-csv", "data"),
    Input("export-cumulative-csv", "n_clicks"),
    State("datasets-store", "data"),
    State("selected-datasets", "value"),
    State("groups-store", "data"),
    State("minute-interval", "value"),
    State("cumulative-start", "value"),
    State("cumulative-end", "value"),
    prevent_initial_call=True,
)
def export_cumulative_csv(_clicks, datasets, selected_ids, groups, interval, start, end):
    interval = _safe_interval(interval)
    start, end = _safe_minute_range(start, end)
    rows = _cumulative_rows(datasets or [], selected_ids, groups or [], interval, start, end)
    if not rows:
        return no_update
    buffer = io.StringIO()
    writer = csv.DictWriter(buffer, fieldnames=list(rows[0]))
    writer.writeheader()
    writer.writerows(rows)
    return dcc.send_string(buffer.getvalue(), "ros_cumulative_signal.csv")


@app.callback(
    Output("download-script", "data"),
    Input("export-script", "n_clicks"),
    State("datasets-store", "data"),
    State("selected-datasets", "value"),
    State("groups-store", "data"),
    State("minute-interval", "value"),
    State("error-band", "value"),
    State("plot-options", "value"),
    State("chart-title", "value"),
    State("y-axis-label", "value"),
    State("y-axis-min", "value"),
    State("y-axis-max", "value"),
    State("cumulative-start", "value"),
    State("cumulative-end", "value"),
    State("cumulative-error", "value"),
    prevent_initial_call=True,
)
def export_script(
    _clicks,
    datasets,
    selected_ids,
    groups,
    interval,
    error_band,
    plot_options,
    title,
    y_label,
    y_min,
    y_max,
    cumulative_start,
    cumulative_end,
    cumulative_error,
):
    options = set(plot_options or [])
    cumulative_start, cumulative_end = _safe_minute_range(cumulative_start, cumulative_end)
    y_range = _safe_y_axis_range(y_min, y_max, "log" in options)
    script = generate_archival_script(
        datasets or [],
        selected_ids or [],
        groups or [],
        {
            "interval_minutes": _safe_interval(interval),
            "error_band": _line_error_mode(error_band or "sd", plot_options),
            "show_replicates": "replicates" in options,
            "title": title or "ROS curves over time",
            "y_label": y_label or "Signal (counts/s)",
            "log_y": "log" in options,
            "y_min": y_range[0] if y_range else None,
            "y_max": y_range[1] if y_range else None,
            "cumulative_start": cumulative_start,
            "cumulative_end": cumulative_end,
            "cumulative_error": cumulative_error or "sd",
        },
    )
    return dcc.send_string(script, "ros_archival_plot.py")


def main() -> None:
    parser = argparse.ArgumentParser(description="Run the ROS plate curve GUI.")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", default=8050, type=int)
    parser.add_argument("--debug", action="store_true")
    args = parser.parse_args()
    app.run(host=args.host, port=args.port, debug=args.debug)


if __name__ == "__main__":
    main()
