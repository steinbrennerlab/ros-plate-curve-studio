"""Generate a self-contained extraction and plotting script for archiving."""

from __future__ import annotations

import inspect
import pprint
from typing import Any, Mapping, Sequence

import ros_parser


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
    # Freeze the actual analysis module into the downloadable script. There is
    # one parser/statistics implementation, and the archive needs no local code.
    analysis_source = inspect.getsource(ros_parser).replace(
        "from __future__ import annotations\n", "", 1
    )
    return (_SCRIPT_TEMPLATE.replace("__ANALYSIS_SOURCE__", analysis_source, 1)
            .replace("__CONFIG_JSON__", config_python, 1))


_SCRIPT_TEMPLATE = r'''#!/usr/bin/env python
"""Archived ROS plate-reader extraction and plotting workflow.

Place this script beside the Excel files listed in CONFIG["inputs"], then run:
    python ros_archival_plot.py

Dependencies: openpyxl, numpy, pandas, matplotlib
Outputs: ros_processed.csv, ros_curves.png, ros_cumulative.csv, and
ros_cumulative_bar.png
Time handling: raw elapsed times are linearly interpolated to the configured
whole-minute schedule. Only a consistent cadence with small total drift is
snapped to the nominal schedule. Missing readings and long gaps remain blank;
cumulative sums exclude incomplete replicates and warn about unequal coverage.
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


# Embedded analysis code from ROS Plate Curve Studio.
__ANALYSIS_SOURCE__

CONFIG = __CONFIG_JSON__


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
        blocks.extend(dataset.to_dict() for dataset in parse_workbook(path))
    selected = [block for block in blocks if any(matches_config(block, spec) for spec in CONFIG["datasets"])]
    missing = [spec for spec in CONFIG["datasets"] if not any(matches_config(block, spec) for block in selected)]
    if missing or not selected:
        raise RuntimeError(f"Configured data blocks are missing from the input workbooks: {missing}")
    warning_groups = [dict(group, dataset_ids=[
        block["dataset_id"] for block in selected if group_matches_block(group, block)
    ]) for group in CONFIG["groups"]]
    messages = analysis_warnings(
        selected, [block["dataset_id"] for block in selected], warning_groups,
        CONFIG["interval_minutes"], (CONFIG["cumulative_start"], CONFIG["cumulative_end"]),
    )
    print("Cumulative values are point sums, not time-integrated AUC; changing the minute interval changes totals.")
    for message in messages:
        print(f"Warning: {message}")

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
            result = aggregate_group(block, group["wells"], CONFIG["interval_minutes"])
            if result is None:
                continue
            grid = np.asarray(result["time_minutes"])
            curves = np.asarray(result["curves"])
            mean, sd, sem = (np.asarray(result[key]) for key in ("mean", "sd", "sem"))
            wells = result["wells"]
            trace_label = group["label"] if len(selected) == 1 else f'{group["label"]} · {source_label}'
            axis.plot(grid, mean, color=group["color"], linestyle=line_styles[dataset_index % len(line_styles)], linewidth=2.2, label=trace_label)
            error = sd if CONFIG["error_band"] == "sd" else sem if CONFIG["error_band"] == "sem" else None
            if error is not None:
                axis.fill_between(grid, mean - error, mean + error, color=group["color"], alpha=0.16, linewidth=0)
            if CONFIG["show_replicates"]:
                for curve in curves:
                    axis.plot(grid, curve, color=group["color"], alpha=0.22, linewidth=0.8)
            summary = cumulative_group(
                block, group["wells"], CONFIG["interval_minutes"],
                CONFIG["cumulative_start"], CONFIG["cumulative_end"],
            )
            if summary:
                bar_labels.append(trace_label)
                bar_means.append(summary["mean"])
                bar_errors.append(summary.get(CONFIG["cumulative_error"], 0.0))
                bar_colors.append(group["color"])
                for well, replicate_sum in zip(summary["wells"], summary["replicate_sums"]):
                    cumulative_rows.append({
                        "source": block["source_name"], "sheet": block["sheet_name"],
                        "measurement": block["measurement_name"],
                        "group": group["label"], "well": well,
                        "start_minute": summary["first_minute"], "end_minute": summary["last_minute"],
                        "interval_minutes": CONFIG["interval_minutes"],
                        "summed_points": summary["point_count"], "cumulative_signal": replicate_sum,
                        "group_mean": summary["mean"], "group_sd": summary["sd"],
                        "group_sem": summary["sem"], "n": summary["n"],
                    })
            for index, minute in enumerate(grid):
                output_rows.append({
                    "source": block["source_name"], "sheet": block["sheet_name"],
                    "measurement": block["measurement_name"], "color": group["color"],
                    "group": group["label"], "time_minutes": minute,
                    "mean": mean[index], "sd": sd[index], "sem": sem[index],
                    "n": result["n"][index], "wells": ";".join(wells),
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
        "source", "sheet", "measurement", "group", "well", "start_minute", "end_minute",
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
