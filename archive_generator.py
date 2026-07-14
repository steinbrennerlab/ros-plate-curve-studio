"""Generate a self-contained extraction and plotting script for archiving."""

from __future__ import annotations

import pprint
from typing import Any, Mapping, Sequence


def generate_archival_script(
    datasets: Sequence[Mapping[str, Any]],
    selected_ids: Sequence[str],
    groups: Sequence[Mapping[str, Any]],
    settings: Mapping[str, Any],
) -> str:
    """Return a standalone Python script containing the current GUI choices."""

    selected = [dataset for dataset in datasets if dataset.get("dataset_id") in selected_ids]
    selected_by_id = {dataset.get("dataset_id"): dataset for dataset in selected}
    config = {
        "inputs": sorted({dataset.get("source_name", "") for dataset in selected}),
        "datasets": [
            {
                "source_name": dataset.get("source_name"),
                "sheet_name": dataset.get("sheet_name"),
                "header_row": dataset.get("header_row"),
                "measurement_name": dataset.get("measurement_name"),
            }
            for dataset in selected
        ],
        "groups": [
            {
                "label": group.get("label", "Group"),
                "color": group.get("color", "#2563EB"),
                "wells": group.get("wells", []),
                "dataset_refs": [
                    {
                        "source_name": selected_by_id[dataset_id].get("source_name"),
                        "sheet_name": selected_by_id[dataset_id].get("sheet_name"),
                        "header_row": selected_by_id[dataset_id].get("header_row"),
                    }
                    for dataset_id in group.get("dataset_ids", [])
                    if dataset_id in selected_by_id
                ],
            }
            for group in groups
            if group.get("visible", True)
            and (
                not group.get("dataset_ids", [])
                or any(dataset_id in selected_by_id for dataset_id in group.get("dataset_ids", []))
            )
        ],
        "interval_minutes": float(settings.get("interval_minutes", 1)),
        "error_band": settings.get("error_band", "sd"),
        "show_replicates": bool(settings.get("show_replicates", False)),
        "title": settings.get("title", "ROS curves over time"),
        "y_label": settings.get("y_label", "Signal (counts/s)"),
        "log_y": bool(settings.get("log_y", False)),
        "y_min": settings.get("y_min"),
        "y_max": settings.get("y_max"),
        "cumulative_start": float(settings.get("cumulative_start", 0)),
        "cumulative_end": float(settings.get("cumulative_end", 60)),
        "cumulative_error": settings.get("cumulative_error", "sd"),
    }
    config_python = pprint.pformat(config, sort_dicts=False, width=100)
    return _SCRIPT_TEMPLATE.replace("__CONFIG_JSON__", config_python)


_SCRIPT_TEMPLATE = r'''#!/usr/bin/env python
"""Archived ROS plate-reader extraction and plotting workflow.

Place this script beside the Excel files listed in CONFIG["inputs"], then run:
    python ros_archival_plot.py

Dependencies: openpyxl, numpy, pandas, matplotlib
Outputs: ros_processed.csv, ros_curves.png, ros_cumulative.csv, and
ros_cumulative_bar.png
Time handling: raw elapsed times are linearly interpolated to the configured
whole-minute schedule. A sampling cadence or final timestamp within 25% of the
chosen interval is snapped to the nominal schedule; interpolation holds the
final observed value for a small endpoint difference.
"""

from __future__ import annotations

import math
import re
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from openpyxl import load_workbook


CONFIG = __CONFIG_JSON__
WELL_RE = re.compile(r"^[A-H](?:[1-9]|1[0-2])$", re.I)
TIME_RE = re.compile(r"^\s*time\s*(?:\[([^\]]+)\])?", re.I)


def is_number(value):
    try:
        return value is not None and not isinstance(value, bool) and math.isfinite(float(value))
    except (TypeError, ValueError):
        return False


def parse_workbook(path):
    workbook = load_workbook(path, read_only=True, data_only=True)
    blocks = []
    try:
        for sheet in workbook.worksheets:
            rows = [tuple(row) for row in sheet.iter_rows(values_only=True)]
            for header_index, header in enumerate(rows):
                labels = [str(value).strip() if value is not None else "" for value in header]
                time_columns = [i for i, label in enumerate(labels) if TIME_RE.match(label)]
                well_columns = {label.upper(): i for i, label in enumerate(labels) if WELL_RE.fullmatch(label)}
                if not time_columns or not well_columns:
                    continue
                time_column = time_columns[0]
                match = TIME_RE.match(labels[time_column])
                unit = (match.group(1) or "s").lower()
                factor = 60.0 if unit.startswith("min") else 3600.0 if unit.startswith("h") else 1.0
                data_rows = []
                for row in rows[header_index + 1:]:
                    time_value = row[time_column] if time_column < len(row) else None
                    well_values = [row[i] if i < len(row) else None for i in well_columns.values()]
                    if time_value in (None, "") and not any(is_number(value) for value in well_values):
                        break
                    if is_number(time_value):
                        data_rows.append(row)
                if len(data_rows) < 2:
                    continue
                times = np.asarray([float(row[time_column]) * factor for row in data_rows])
                times -= times[0]
                values = {
                    well: np.asarray([
                        float(row[column]) if column < len(row) and is_number(row[column]) else np.nan
                        for row in data_rows
                    ])
                    for well, column in well_columns.items()
                }
                blocks.append({
                    "source_name": path.name,
                    "sheet_name": sheet.title,
                    "header_row": header_index + 1,
                    "time_seconds": times,
                    "values": values,
                })
            # Newer SparkControl exports transpose the same block: cycles and
            # times run across columns, with one well per row.
            for cycle_index, cycle_row in enumerate(rows[:-1]):
                cycle_label = str(cycle_row[0]).strip() if cycle_row else ""
                if not cycle_label.lower().startswith("cycle"):
                    continue
                time_row = rows[cycle_index + 1]
                time_label = str(time_row[0]).strip() if time_row else ""
                match = TIME_RE.match(time_label)
                if not match:
                    continue
                unit = (match.group(1) or "s").lower()
                factor = 60.0 if unit.startswith("min") else 3600.0 if unit.startswith("h") else 1.0
                valid_columns = [i for i, value in enumerate(time_row[1:], 1) if is_number(value)]
                if len(valid_columns) < 2:
                    continue
                times = np.asarray([float(time_row[i]) * factor for i in valid_columns])
                times -= times[0]
                values = {}
                for row in rows[cycle_index + 2:]:
                    row_label = str(row[0]).strip() if row and row[0] is not None else ""
                    if WELL_RE.fullmatch(row_label):
                        values[row_label.upper()] = np.asarray([
                            float(row[i]) if i < len(row) and is_number(row[i]) else np.nan
                            for i in valid_columns
                        ])
                    elif values and row_label:
                        break
                if values:
                    blocks.append({
                        "source_name": path.name,
                        "sheet_name": sheet.title,
                        "header_row": cycle_index + 1,
                        "time_seconds": times,
                        "values": values,
                    })
    finally:
        workbook.close()
    return blocks


def uniform_grid(times, interval):
    maximum = float(np.nanmax(times) / 60.0)
    elapsed = np.unique(np.sort(times / 60.0))
    deltas = np.diff(elapsed)
    median_delta = float(np.nanmedian(deltas)) if len(deltas) else float("nan")
    if len(deltas) and abs(median_delta - interval) <= interval * 0.25:
        endpoint = (len(elapsed) - 1) * interval
    else:
        nearest = round(maximum / interval) * interval
        endpoint = nearest if abs(nearest - maximum) <= interval * 0.25 else math.floor(maximum / interval) * interval
    return np.arange(int(round(endpoint / interval)) + 1, dtype=float) * interval


def aggregate(block, wells, interval):
    grid = uniform_grid(block["time_seconds"], interval)
    raw_minutes = block["time_seconds"] / 60.0
    curves, valid_wells = [], []
    for well in wells:
        if well not in block["values"]:
            continue
        values = block["values"][well]
        valid = np.isfinite(raw_minutes) & np.isfinite(values)
        if not valid.any():
            continue
        curves.append(np.interp(grid, raw_minutes[valid], values[valid]))
        valid_wells.append(well)
    if not curves:
        return None
    curves = np.vstack(curves)
    mean = np.nanmean(curves, axis=0)
    sd = np.nanstd(curves, axis=0, ddof=1) if len(curves) > 1 else np.zeros_like(mean)
    sem = sd / np.sqrt(len(curves))
    return grid, curves, mean, sd, sem, valid_wells


def matches_config(block, spec):
    return (
        block["source_name"] == spec["source_name"]
        and block["sheet_name"] == spec["sheet_name"]
        and block["header_row"] == spec["header_row"]
    )


def group_matches_block(group, block):
    references = group.get("dataset_refs", [])
    return not references or any(matches_config(block, reference) for reference in references)


def main():
    base = Path(__file__).resolve().parent
    blocks = []
    for filename in CONFIG["inputs"]:
        path = base / filename
        if not path.exists():
            raise FileNotFoundError(f"Place {filename!r} beside this script: {path}")
        blocks.extend(parse_workbook(path))
    selected = [block for block in blocks if any(matches_config(block, spec) for spec in CONFIG["datasets"])]
    if not selected:
        raise RuntimeError("No configured data blocks were found in the input workbooks.")

    figure, axis = plt.subplots(figsize=(10, 6), constrained_layout=True)
    output_rows = []
    cumulative_rows = []
    bar_labels, bar_means, bar_errors, bar_colors = [], [], [], []
    line_styles = ["-", "--", "-.", ":"]
    for dataset_index, block in enumerate(selected):
        source_label = f'{block["source_name"]} · {block["sheet_name"]}'
        for group in CONFIG["groups"]:
            if not group_matches_block(group, block):
                continue
            result = aggregate(block, group["wells"], CONFIG["interval_minutes"])
            if result is None:
                continue
            grid, curves, mean, sd, sem, wells = result
            trace_label = group["label"] if len(selected) == 1 else f'{group["label"]} · {source_label}'
            axis.plot(grid, mean, color=group["color"], linestyle=line_styles[dataset_index % len(line_styles)], linewidth=2.2, label=trace_label)
            error = sd if CONFIG["error_band"] == "sd" else sem if CONFIG["error_band"] == "sem" else None
            if error is not None:
                axis.fill_between(grid, mean - error, mean + error, color=group["color"], alpha=0.16, linewidth=0)
            if CONFIG["show_replicates"]:
                for curve in curves:
                    axis.plot(grid, curve, color=group["color"], alpha=0.22, linewidth=0.8)
            cumulative_mask = (
                (grid >= min(CONFIG["cumulative_start"], CONFIG["cumulative_end"]))
                & (grid <= max(CONFIG["cumulative_start"], CONFIG["cumulative_end"]))
            )
            if cumulative_mask.any():
                replicate_sums = np.nansum(curves[:, cumulative_mask], axis=1)
                cumulative_mean = float(np.mean(replicate_sums))
                cumulative_sd = float(np.std(replicate_sums, ddof=1)) if len(replicate_sums) > 1 else 0.0
                cumulative_sem = cumulative_sd / np.sqrt(len(replicate_sums))
                cumulative_error = (
                    cumulative_sd if CONFIG["cumulative_error"] == "sd"
                    else cumulative_sem if CONFIG["cumulative_error"] == "sem"
                    else 0.0
                )
                bar_labels.append(trace_label)
                bar_means.append(cumulative_mean)
                bar_errors.append(cumulative_error)
                bar_colors.append(group["color"])
                selected_grid = grid[cumulative_mask]
                for well, replicate_sum in zip(wells, replicate_sums):
                    cumulative_rows.append({
                        "source": block["source_name"], "sheet": block["sheet_name"],
                        "group": group["label"], "well": well,
                        "start_minute": selected_grid[0], "end_minute": selected_grid[-1],
                        "interval_minutes": CONFIG["interval_minutes"],
                        "summed_points": len(selected_grid), "cumulative_signal": replicate_sum,
                        "group_mean": cumulative_mean, "group_sd": cumulative_sd,
                        "group_sem": cumulative_sem, "n": len(replicate_sums),
                    })
            for index, minute in enumerate(grid):
                output_rows.append({
                    "source": block["source_name"], "sheet": block["sheet_name"],
                    "group": group["label"], "time_minutes": minute,
                    "mean": mean[index], "sd": sd[index], "sem": sem[index],
                    "n": len(wells), "wells": ";".join(wells),
                })

    if not output_rows:
        raise RuntimeError("Configured groups did not contain data-bearing wells.")
    axis.set(title=CONFIG["title"], xlabel="Elapsed time (min)", ylabel=CONFIG["y_label"])
    if CONFIG["log_y"]:
        axis.set_yscale("log")
    if CONFIG.get("y_min") is not None and CONFIG.get("y_max") is not None:
        axis.set_ylim(CONFIG["y_min"], CONFIG["y_max"])
    axis.grid(True, color="#DCE3EA", linewidth=0.7, alpha=0.8)
    axis.spines[["top", "right"]].set_visible(False)
    axis.legend(frameon=False)
    pd.DataFrame(output_rows).to_csv(base / "ros_processed.csv", index=False)
    figure.savefig(base / "ros_curves.png", dpi=300)
    cumulative_columns = [
        "source", "sheet", "group", "well", "start_minute", "end_minute",
        "interval_minutes", "summed_points", "cumulative_signal", "group_mean",
        "group_sd", "group_sem", "n",
    ]
    pd.DataFrame(cumulative_rows, columns=cumulative_columns).to_csv(base / "ros_cumulative.csv", index=False)
    bar_width = min(20, max(10, len(bar_means) * 0.48))
    bar_figure, bar_axis = plt.subplots(figsize=(bar_width, 6.5), constrained_layout=True)
    if bar_means:
        positions = np.arange(len(bar_means))
        yerr = bar_errors if CONFIG["cumulative_error"] in {"sd", "sem"} else None
        bar_axis.bar(positions, bar_means, yerr=yerr, color=bar_colors, capsize=4, edgecolor="white")
        bar_axis.set_xticks(positions, bar_labels, rotation=45, ha="right")
    else:
        bar_axis.text(0.5, 0.5, "No grouped data in the selected minute range", ha="center", va="center", transform=bar_axis.transAxes)
    bar_axis.set(
        title="Cumulative signal by treatment",
        xlabel="Treatment group",
        ylabel="Cumulative signal (sum)",
    )
    bar_axis.grid(True, axis="y", color="#DCE3EA", linewidth=0.7, alpha=0.8)
    bar_axis.spines[["top", "right"]].set_visible(False)
    bar_figure.savefig(base / "ros_cumulative_bar.png", dpi=300)
    print(f'Wrote {base / "ros_processed.csv"}')
    print(f'Wrote {base / "ros_curves.png"}')
    print(f'Wrote {base / "ros_cumulative.csv"}')
    print(f'Wrote {base / "ros_cumulative_bar.png"}')


if __name__ == "__main__":
    main()
'''
