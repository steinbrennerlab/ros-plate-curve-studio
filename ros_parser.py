"""Excel extraction and time-normalization helpers for ROS plate-reader data.

The parser intentionally discovers kinetic data blocks from their headers instead
of depending on a fixed worksheet or row number.  Raw measurements are never
modified; normalization returns a new, evenly spaced time grid.
"""

from __future__ import annotations

import base64
import io
import math
import re
from dataclasses import dataclass, asdict
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any, Iterable, Mapping, Sequence

import numpy as np
from openpyxl import load_workbook


WELL_RE = re.compile(r"^[A-H](?:[1-9]|1[0-2])$", re.IGNORECASE)
TIME_RE = re.compile(r"^\s*time\s*(?:\[([^\]]+)\])?", re.IGNORECASE)


@dataclass
class PlateDataset:
    """Serializable representation of one kinetic measurement block."""

    dataset_id: str
    source_name: str
    sheet_name: str
    measurement_name: str
    header_row: int
    time_seconds: list[float]
    temperature_c: list[float | None]
    values: dict[str, list[float | None]]
    metadata: dict[str, Any]

    @property
    def display_name(self) -> str:
        parts = [self.source_name, self.sheet_name]
        if self.measurement_name and self.measurement_name != self.sheet_name:
            parts.append(self.measurement_name)
        return " · ".join(parts)

    @property
    def used_wells(self) -> list[str]:
        return [well for well, values in self.values.items() if any(_is_number(v) for v in values)]

    def to_dict(self) -> dict[str, Any]:
        result = asdict(self)
        result["display_name"] = self.display_name
        result["used_wells"] = self.used_wells
        return result


def plate_wells() -> list[str]:
    """Return wells in visual row-major order (A1..A12, B1..H12)."""

    return [f"{row}{column}" for row in "ABCDEFGH" for column in range(1, 13)]


def _is_number(value: Any) -> bool:
    if value is None or isinstance(value, bool):
        return False
    try:
        return math.isfinite(float(value))
    except (TypeError, ValueError):
        return False


def _json_safe(value: Any) -> Any:
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, timedelta):
        return value.total_seconds()
    if isinstance(value, (str, int, float, bool)) or value is None:
        return value
    return str(value)


def _elapsed_seconds(values: Sequence[Any], unit: str | None) -> list[float | None]:
    """Convert numeric, timedelta, time, or datetime values to elapsed seconds."""

    unit_key = (unit or "s").strip().lower()
    numeric_factor = 1.0
    if unit_key.startswith("min") or unit_key in {"m", "minute", "minutes"}:
        numeric_factor = 60.0
    elif unit_key.startswith("h"):
        numeric_factor = 3600.0
    elif unit_key.startswith("ms"):
        numeric_factor = 0.001

    origin_datetime: datetime | None = None
    result: list[float | None] = []
    for value in values:
        seconds: float | None
        if value is None or value == "":
            seconds = None
        elif isinstance(value, timedelta):
            seconds = value.total_seconds()
        elif isinstance(value, datetime):
            origin_datetime = origin_datetime or value
            seconds = (value - origin_datetime).total_seconds()
        elif isinstance(value, time):
            seconds = value.hour * 3600 + value.minute * 60 + value.second + value.microsecond / 1e6
        elif _is_number(value):
            seconds = float(value) * numeric_factor
        else:
            text = str(value).strip()
            try:
                parts = [float(part) for part in text.split(":")]
                if len(parts) == 3:
                    seconds = parts[0] * 3600 + parts[1] * 60 + parts[2]
                elif len(parts) == 2:
                    seconds = parts[0] * 60 + parts[1]
                else:
                    seconds = float(text) * numeric_factor
            except (ValueError, TypeError):
                seconds = None
        result.append(seconds)

    finite = [item for item in result if item is not None and math.isfinite(item)]
    if finite and isinstance(next((v for v in values if v is not None), None), time):
        offset = finite[0]
        result = [None if item is None else item - offset for item in result]
    return result


def _measurement_name(rows: Sequence[Sequence[Any]], header_index: int, sheet_name: str) -> str:
    """Find the nearest short label above a detected data block."""

    ignored = {
        "start time",
        "end time",
        "mode",
        "name",
        "output",
        "part of plate",
        "plate area",
    }
    for row_index in range(header_index - 1, max(-1, header_index - 9), -1):
        nonempty = [str(value).strip() for value in rows[row_index] if value not in (None, "")]
        if len(nonempty) == 1 and nonempty[0].lower() not in ignored:
            return nonempty[0]
    return sheet_name


def _sheet_metadata(rows: Sequence[Sequence[Any]], header_index: int) -> dict[str, Any]:
    metadata: dict[str, Any] = {}
    for row in rows[:header_index]:
        nonempty = [(index, value) for index, value in enumerate(row) if value not in (None, "")]
        if not nonempty:
            continue
        key = str(nonempty[0][1]).strip().rstrip(":")
        if not key or key.lower() in {"list of actions in this measurement script"}:
            continue
        value = nonempty[1][1] if len(nonempty) > 1 else None
        if value is not None:
            metadata[key] = _json_safe(value)
    return metadata


def parse_workbook(source: str | Path | bytes | bytearray | io.BytesIO, source_name: str | None = None) -> list[PlateDataset]:
    """Parse every discoverable kinetic plate block in an .xlsx workbook."""

    if isinstance(source, (str, Path)):
        path = Path(source)
        source_name = source_name or path.name
        workbook_source: Any = path
    elif isinstance(source, io.BytesIO):
        source_name = source_name or "uploaded.xlsx"
        source.seek(0)
        workbook_source = source
    else:
        source_name = source_name or "uploaded.xlsx"
        workbook_source = io.BytesIO(bytes(source))

    workbook = load_workbook(workbook_source, read_only=True, data_only=True)
    datasets: list[PlateDataset] = []

    try:
        for sheet in workbook.worksheets:
            rows = [tuple(row) for row in sheet.iter_rows(values_only=True)]
            detected_rows: set[int] = set()
            for header_index, header in enumerate(rows):
                normalized = [str(value).strip() if value is not None else "" for value in header]
                time_candidates = [index for index, value in enumerate(normalized) if TIME_RE.match(value)]
                well_columns = {
                    value.upper(): index
                    for index, value in enumerate(normalized)
                    if WELL_RE.fullmatch(value)
                }
                if not time_candidates or not well_columns:
                    continue

                time_column = time_candidates[0]
                match = TIME_RE.match(normalized[time_column])
                time_unit = match.group(1) if match else "s"
                data_rows: list[Sequence[Any]] = []
                for row in rows[header_index + 1 :]:
                    time_value = row[time_column] if time_column < len(row) else None
                    well_values = [row[index] if index < len(row) else None for index in well_columns.values()]
                    if time_value in (None, "") and not any(_is_number(value) for value in well_values):
                        break
                    if time_value not in (None, ""):
                        data_rows.append(row)

                raw_times = [row[time_column] if time_column < len(row) else None for row in data_rows]
                converted_times = _elapsed_seconds(raw_times, time_unit)
                valid_indices = [
                    index
                    for index, value in enumerate(converted_times)
                    if value is not None and math.isfinite(value)
                ]
                if len(valid_indices) < 2:
                    continue

                first_time = float(converted_times[valid_indices[0]])
                time_seconds = [float(converted_times[index]) - first_time for index in valid_indices]
                values: dict[str, list[float | None]] = {}
                for well in plate_wells():
                    column = well_columns.get(well)
                    if column is None:
                        continue
                    well_data: list[float | None] = []
                    for index in valid_indices:
                        value = data_rows[index][column] if column < len(data_rows[index]) else None
                        well_data.append(float(value) if _is_number(value) else None)
                    values[well] = well_data

                temperature_column = next(
                    (index for index, value in enumerate(normalized) if "temp" in value.lower()),
                    None,
                )
                temperature: list[float | None] = []
                for index in valid_indices:
                    value = (
                        data_rows[index][temperature_column]
                        if temperature_column is not None and temperature_column < len(data_rows[index])
                        else None
                    )
                    temperature.append(float(value) if _is_number(value) else None)

                measurement_name = _measurement_name(rows, header_index, sheet.title)
                dataset_id = f"{source_name}::{sheet.title}::r{header_index + 1}"
                datasets.append(
                    PlateDataset(
                        dataset_id=dataset_id,
                        source_name=source_name,
                        sheet_name=sheet.title,
                        measurement_name=measurement_name,
                        header_row=header_index + 1,
                        time_seconds=time_seconds,
                        temperature_c=temperature,
                        values=values,
                        metadata=_sheet_metadata(rows, header_index),
                    )
                )
                detected_rows.add(header_index + 1)

            # Some Tecan/SparkControl exports transpose the kinetic block: the
            # cycle numbers and times run across columns while wells run down
            # rows. Detect that form independently so mixed workbook versions
            # can be analyzed together.
            for cycle_index, cycle_row in enumerate(rows[:-1]):
                first_label = str(cycle_row[0]).strip() if cycle_row else ""
                if not first_label.lower().startswith("cycle"):
                    continue
                time_row = rows[cycle_index + 1]
                time_label = str(time_row[0]).strip() if time_row else ""
                time_match = TIME_RE.match(time_label)
                if not time_match or cycle_index + 1 in detected_rows:
                    continue
                time_unit = time_match.group(1) if time_match else "s"
                raw_times = list(time_row[1:])
                converted_times = _elapsed_seconds(raw_times, time_unit)
                valid_indices = [
                    index
                    for index, value in enumerate(converted_times)
                    if value is not None and math.isfinite(value)
                ]
                if len(valid_indices) < 2:
                    continue
                first_time = float(converted_times[valid_indices[0]])
                time_seconds = [float(converted_times[index]) - first_time for index in valid_indices]

                values: dict[str, list[float | None]] = {}
                temperature: list[float | None] = [None] * len(valid_indices)
                for row in rows[cycle_index + 2 :]:
                    row_label = str(row[0]).strip() if row and row[0] is not None else ""
                    if "temp" in row_label.lower():
                        temperature = [
                            float(row[index + 1])
                            if index + 1 < len(row) and _is_number(row[index + 1])
                            else None
                            for index in valid_indices
                        ]
                        continue
                    if WELL_RE.fullmatch(row_label):
                        values[row_label.upper()] = [
                            float(row[index + 1])
                            if index + 1 < len(row) and _is_number(row[index + 1])
                            else None
                            for index in valid_indices
                        ]
                        continue
                    if values and row_label:
                        break
                if not values:
                    continue

                measurement_name = _measurement_name(rows, cycle_index, sheet.title)
                dataset_id = f"{source_name}::{sheet.title}::r{cycle_index + 1}"
                datasets.append(
                    PlateDataset(
                        dataset_id=dataset_id,
                        source_name=source_name,
                        sheet_name=sheet.title,
                        measurement_name=measurement_name,
                        header_row=cycle_index + 1,
                        time_seconds=time_seconds,
                        temperature_c=temperature,
                        values=values,
                        metadata=_sheet_metadata(rows, cycle_index),
                    )
                )
    finally:
        workbook.close()
    return datasets


def parse_upload(contents: str, filename: str) -> list[PlateDataset]:
    """Parse one Dash upload data URL."""

    _, encoded = contents.split(",", 1)
    return parse_workbook(base64.b64decode(encoded), source_name=Path(filename).name)


def load_workbooks(paths: Iterable[str | Path]) -> tuple[list[dict[str, Any]], list[str]]:
    """Load workbook paths, returning serializable data and non-fatal errors."""

    datasets: list[dict[str, Any]] = []
    errors: list[str] = []
    for path in paths:
        try:
            datasets.extend(dataset.to_dict() for dataset in parse_workbook(path))
        except Exception as exc:  # surfaced in the GUI with the source path
            errors.append(f"{Path(path).name}: {exc}")
    return datasets, errors


def uniform_time_grid(time_seconds: Sequence[float], interval_minutes: float = 1.0) -> np.ndarray:
    """Create an even elapsed-minute grid, snapping a near-nominal schedule.

    If the observed sampling cadence is within 25% of the requested interval,
    cycle positions define the nominal schedule. Otherwise, a final observation
    within one quarter interval of the nearest grid point includes that endpoint.
    These rules turn a 60-cycle, ~59.3-second cadence into 0..59 minutes and a
    39.82-minute run into 0..40 minutes without stretching unrelated cadences.
    """

    if interval_minutes <= 0:
        raise ValueError("interval_minutes must be greater than zero")
    times = np.asarray(time_seconds, dtype=float)
    times = times[np.isfinite(times)]
    if times.size == 0:
        return np.asarray([], dtype=float)
    elapsed_minutes = (times - np.nanmin(times)) / 60.0
    maximum = float(np.nanmax(elapsed_minutes))
    unique_times = np.unique(np.sort(elapsed_minutes))
    deltas = np.diff(unique_times)
    median_delta = float(np.nanmedian(deltas)) if deltas.size else float("nan")
    if deltas.size and abs(median_delta - interval_minutes) <= interval_minutes * 0.25:
        endpoint = (unique_times.size - 1) * interval_minutes
    else:
        nearest = round(maximum / interval_minutes) * interval_minutes
        if abs(nearest - maximum) <= interval_minutes * 0.25:
            endpoint = nearest
        else:
            endpoint = math.floor(maximum / interval_minutes) * interval_minutes
    count = max(1, int(round(endpoint / interval_minutes)) + 1)
    return np.arange(count, dtype=float) * interval_minutes


def interpolate_curve(
    time_seconds: Sequence[float],
    values: Sequence[float | None],
    target_minutes: Sequence[float],
) -> np.ndarray:
    """Linearly interpolate a curve to an elapsed-minute target grid."""

    times = np.asarray(time_seconds, dtype=float) / 60.0
    curve = np.asarray([np.nan if value is None else value for value in values], dtype=float)
    target = np.asarray(target_minutes, dtype=float)
    valid = np.isfinite(times) & np.isfinite(curve)
    if valid.sum() == 0:
        return np.full(target.shape, np.nan)
    times = times[valid]
    curve = curve[valid]
    order = np.argsort(times)
    times = times[order]
    curve = curve[order]
    unique_times, unique_indices = np.unique(times, return_index=True)
    curve = curve[unique_indices]
    if unique_times.size == 1:
        return np.full(target.shape, curve[0])
    # np.interp holds the nearest measured endpoint when the nominal schedule is
    # only slightly beyond the final recorded timestamp.
    return np.interp(target, unique_times, curve)


def aggregate_group(
    dataset: Mapping[str, Any],
    wells: Sequence[str],
    interval_minutes: float = 1.0,
) -> dict[str, Any] | None:
    """Interpolate technical replicates, then calculate mean, SD, and SEM."""

    selected = [well for well in wells if well in dataset.get("values", {})]
    if not selected:
        return None
    grid = uniform_time_grid(dataset["time_seconds"], interval_minutes)
    curves = np.vstack(
        [interpolate_curve(dataset["time_seconds"], dataset["values"][well], grid) for well in selected]
    )
    valid_wells = [well for well, curve in zip(selected, curves) if np.isfinite(curve).any()]
    curves = np.asarray([curve for curve in curves if np.isfinite(curve).any()])
    if curves.size == 0:
        return None
    counts = np.sum(np.isfinite(curves), axis=0)
    mean = np.nanmean(curves, axis=0)
    sd = np.zeros_like(mean)
    multi = counts > 1
    if np.any(multi):
        sd[multi] = np.nanstd(curves[:, multi], axis=0, ddof=1)
    sem = np.divide(sd, np.sqrt(counts), out=np.zeros_like(sd), where=counts > 0)
    return {
        "time_minutes": grid.tolist(),
        "wells": valid_wells,
        "curves": curves.tolist(),
        "mean": mean.tolist(),
        "sd": sd.tolist(),
        "sem": sem.tolist(),
        "n": counts.astype(int).tolist(),
    }
