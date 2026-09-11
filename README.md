# ROS Plate Curve Studio

ROS Plate Curve Studio is a local graphical application for exploring kinetic
ROS measurements from 96-well plate-reader Excel exports. It can:

- load multiple Excel workbooks and measurement sheets;
- define treatment groups and technical replicates on a 96-well plate;
- align measurements to clean, evenly spaced minute intervals;
- plot treatment means over time with optional SD or SEM bands;
- compare cumulative signal over a selected minute range; and
- export processed data and a self-contained archival Python script.

The application runs locally on your computer. It does not modify the source
Excel files or upload them to an external service.

## Example interface and output

The screenshots below show a typical analysis using the sample plate-reader
workbooks.

### Load one or more measurements

<kbd><img src="docs/images/ROS_example1.png" alt="Load data panel with multiple Excel measurement blocks selected"></kbd>

*Excel workbooks placed beside `app.py` are loaded automatically. Additional
workbooks can be dragged into the application.*

### Create and manage treatment groups

<kbd><img src="docs/images/ROS_example2.png" alt="96-well plate editor with an A-F replicate preset and editable treatment list"></kbd>

*This example creates one treatment per plate column with rows A-F as six
technical replicates. Every treatment has its own display checkbox, name,
color, well editor, and remove button.*

### Compare normalized curves over time

<kbd><img src="docs/images/ROS_example3.png" alt="Normalized ROS treatment curves with SD uncertainty bands"></kbd>

*Treatment means are plotted on a clean minute grid. The example shows SD
uncertainty bands and the repeating black, blue, and green treatment colors.*

### Compare cumulative signal

<kbd><img src="docs/images/ROS_example4.png" alt="Cumulative ROS signal bar chart with SD error bars"></kbd>

*Each technical replicate is summed independently over the selected minute
range before the treatment mean and SD or SEM are calculated.*

## Quick start

### 1. Install Python

Install Python 3.10 or newer. Python 3.12 is known to work. Confirm that Python
is available:

```powershell
python --version
```

### 2. Open a terminal in the project folder

For example, in PowerShell:

```powershell
cd C:\path\to\ROS-Plate-Curve-Studio
```

### 3. Create an environment and install dependencies

Using a virtual environment is recommended:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

### 4. Start the application

```powershell
python app.py
```

Open <http://127.0.0.1:8050> in a browser. Keep the terminal open while using
the application. Press `Ctrl+C` in the terminal to stop it.

On Windows, `launch_ros_gui.ps1` is also provided:

```powershell
.\launch_ros_gui.ps1
```

If PowerShell blocks local scripts, use:

```powershell
powershell -ExecutionPolicy Bypass -File .\launch_ros_gui.ps1
```

## macOS

The application works on both Intel and Apple Silicon Macs with Python 3.10
or newer. The PowerShell launcher is Windows-only, so start the application
directly with Python on macOS:

```bash
git clone https://github.com/steinbrennerlab/ros-plate-curve-studio.git
cd ros-plate-curve-studio
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python app.py
```

Open <http://127.0.0.1:8050> in a browser. The Excel importer, interactive
plate controls, plots, SVG downloads, CSV exports, and archival script work
the same way as on Windows.

## Git Bash and WSL

From Git Bash, activate a Windows virtual environment and launch the app with:

```bash
cd /c/path/to/ROS-Plate-Curve-Studio
source .venv/Scripts/activate
python app.py
```

From WSL, use a Python environment installed inside WSL:

```bash
cd /mnt/c/path/to/ROS-Plate-Curve-Studio
python3 -m venv .venv-wsl
source .venv-wsl/bin/activate
python -m pip install -r requirements.txt
python app.py
```

The application can still be opened from a Windows browser at
<http://127.0.0.1:8050>.

## Sample workbooks and loading data

Any `.xlsx` workbook stored beside `app.py` is loaded automatically at startup.
The repository includes three example workbooks for trying the application.
If they are not present, drag one or more `.xlsx` files into the **Load data**
box.

Every detected kinetic measurement block becomes a selectable data block. The
importer supports both Tecan/SparkControl layouts represented by the sample
files:

- time points down rows with wells across columns; and
- time points across columns with wells down rows.

Use the **Data blocks to plot** checkboxes to choose which workbooks or sheets
are overlaid. The source workbooks are read-only from the application's point
of view.

## First analysis walkthrough

### 1. Create treatment groups

The standard plate assumption is:

- each numbered plate column is one treatment; and
- wells down that column are technical replicates.

Choose a default layout and click **Add layout groups**. Presets are available
for these replicate ranges across all 12 columns:

| Replicate rows | Replicates per treatment |
| --- | ---: |
| A-D | 4 |
| A-F | 6 |
| A-H | 8 |
| C-H | 6 |
| E-H | 4 |
| G-H | 2 |

Presets are additive and data-block-specific. If multiple workbooks or sheets
are selected, the application creates a separate treatment set for each one.
Existing groups remain unless a new group from the same data block shares a
well with them; an overlapping existing group is replaced.

For a custom group, click individual wells, drag across wells to paint the
selection, use a row or column header, or add a rectangular range. Starting a
drag on a selected well removes wells; starting on an unselected well adds
them. Enter a label and color, then click **Save group**. Saving clears the
selection and returns the editor to a new-group state.

### 2. Manage the treatment list

All treatments are listed at once. Each treatment row contains:

- its source workbook, sheet, and measurement label;
- a checkbox that shows or hides it on both graphs;
- an editable treatment name;
- an editable color;
- **Edit wells**, which loads its wells into the plate editor; and
- a trash button that removes only that treatment.

Labels and colors are independently editable for each source sheet. Hidden
treatments remain configured and can be turned on again. Hidden
treatments are excluded from graphs, CSV downloads, and the archival script.
Preset colors repeat black, blue, and green across columns 1-12.
The **Apply color palette** control can recolor the current treatment list with
a repeating two-, three-, or four-color cycle. Colors alternate treatment by
treatment, and the cycle restarts for each data block. Available schemes include
Okabe-Ito, Wes Anderson-inspired Grand Budapest and Zissou palettes, Viridis,
Pastel garden, Deep ocean, and Bold contrast.

### 3. Configure the line graph

The line graph shows the mean of each treatment's technical replicates. Its
controls include:

- the normalized minute interval;
- SD or SEM as the uncertainty statistic;
- a separate checkbox to show or hide the uncertainty band;
- optional individual replicate curves;
- optional log-Y scaling;
- chart and Y-axis labels; and
- optional Y-axis minimum and maximum values.

Enter both Y-axis limits to apply a fixed range. Leave either field blank for
automatic scaling. When several data blocks are selected, line style identifies
the data block while treatment color remains consistent.

### 4. Configure the cumulative bar chart

Enter an inclusive start and end minute in the **Cumulative signal comparison**
panel. For each treatment, the application:

1. sums every technical-replicate curve separately over the selected points;
2. calculates the mean of those replicate sums; and
3. calculates SD and SEM between the replicate sums.

A replicate must have a valid value at every normalized point in its comparison
window to contribute to the cumulative statistics. Incomplete replicates are
excluded and listed in a warning; missing values are never counted as zero.

Choose SD, SEM, or no error bars. The calculation uses the normalized minute
interval selected for the line graph. For example, a range of 5-10 minutes on a
1-minute grid sums six points: 5, 6, 7, 8, 9, and 10.

These are point sums, rather than time-integrated area under the curve (AUC).
Changing the minute interval changes the total. Use the same grid spacing and
time window when comparing treatments. Warnings identify requested ranges that
extend beyond a recording and bars calculated from unequal windows or point
counts. Choose a range covered by every selected block for a fair comparison.

## Time normalization

Recorded timestamps can differ slightly between workbook sheets. The
application converts each block to elapsed seconds and linearly interpolates
each well onto a common grid:

```text
0, interval, 2 * interval, 3 * interval, ... minutes
```

Cycle positions define the nominal schedule only when **every** sampling
interval is within 25% of the requested interval and the total duration differs
from that schedule by at most one requested interval. For example, 60 readings
at about 59.3-second intervals become 0-59 minutes. Pauses and dropped cycles
retain their actual elapsed duration instead of shortening the time axis.

Otherwise, a final reading within 25% of the nearest nominal endpoint includes
that endpoint. A 39.82-minute run therefore becomes 0-40 minutes. For this
small endpoint difference, the final observed value is held. The same hold
applies to the bounded drift of a consistent nominal schedule. A hold is allowed
only when the well has at least two valid readings and was measured at the end
of the block; it never fills trailing missing measurements.

Interpolation uses adjacent valid readings. Missing measurements and gaps longer
than 1.5 times the median observed sampling interval remain blank. A single
reading contributes only if its timestamp matches a grid point. Duplicate
timestamps use the first reading in workbook order and trigger a warning.

Technical-replicate means, SD, and SEM are calculated after every well has
been placed on the common time grid. Replicate counts reflect the valid values
at each point; points with no valid replicates have missing summary statistics.

## Downloads and archival output

The application provides these downloads:

| Download | Contents |
| --- | --- |
| **Download processed CSV** | Normalized time points, treatment means, SD, SEM, replicate count, and well assignments |
| **Download cumulative CSV** | One row per independently summed technical replicate, plus treatment mean, SD, and SEM |
| **Download SVG** / Plotly camera button | An SVG of the currently displayed line or bar chart |
| **Download archival script** | A self-contained Python script that reproduces the current selections and both analyses |

The archival script stores the selected workbook basenames, sheets, currently
visible treatment names, colors, wells, time settings, axis settings, and
cumulative range. Put the downloaded `ros_archival_plot.py` beside its input
workbooks and run:

```powershell
python ros_archival_plot.py
```

It writes:

- `ros_processed.csv`
- `ros_curves.png`
- `ros_cumulative.csv`
- `ros_cumulative_bar.png`

Both images are saved at 300 DPI.

The script embeds the same parser, normalization, and replicate statistics code
used by the application, including all supported time formats and missing-data
rules. It prints data and coverage warnings to the terminal. Download a new
archival script after updating the application to include these fixes; previously
downloaded scripts retain their original code.

## Troubleshooting

### The browser did not open automatically

Open <http://127.0.0.1:8050> manually. The application intentionally starts a
local server but does not force a browser window to open.

### Port 8050 is already in use

Choose another port:

```powershell
python app.py --port 8060
```

Then open <http://127.0.0.1:8060>.

### The graph is blank

Check that:

- at least one data block is selected;
- at least one treatment has measured wells in that block; and
- the treatment's display checkbox is selected.

For the cumulative chart, also confirm that the selected minute range overlaps
the measurement.

### An Excel workbook is not detected

The importer currently expects `.xlsx` files with a kinetic time row or column
and standard well labels such as `A1` through `H12`. Review the message under
**Load data** for the filename and parsing error.

### PowerShell cannot activate the virtual environment

You may temporarily allow local scripts for the current terminal:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\.venv\Scripts\Activate.ps1
```

## Running the tests

With the project environment active:

```powershell
python -m pytest -q
```

## Main project files

| File | Purpose |
| --- | --- |
| `app.py` | Dash interface, treatment controls, plots, and downloads |
| `ros_parser.py` | Excel block detection, time normalization, and replicate aggregation |
| `archive_generator.py` | Generates the standalone archival analysis script |
| `assets/style.css` | Application styling |
| `launch_ros_gui.ps1` | Windows launcher |
| `requirements.txt` | Python dependencies |
| `tests/` | Parser, plotting, layout, export, and archival tests |
| `docs/images/ROS_example1.png` through `ROS_example4.png` | README interface and output examples |
