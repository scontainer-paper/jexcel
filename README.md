# JExcel

JExcel generates linked Excel worksheets from a JSON Schema, validates entered
values, and reconstructs nested JSON records. It includes a local browser editor
and a command-line interface.

This repository accompanies *JExcel: Schema-Driven Data Collection in Excel for
FAIR Research Data Sharing*. To use JExcel on its own, follow the first two
sections. To repeat the paper's comparison, install ObjTables and DataHarmonizer
separately and follow the [manual procedure](#manual-comparison).

## Install and start JExcel

Use Python 3.11 or later. The evaluation used Python 3.12 and JExcel 0.1.0.
Run the commands from the directory containing `pyproject.toml`.

With [uv](https://docs.astral.sh/uv/getting-started/installation/), install the
versions in `uv.lock` and start the editor.

```sh
uv sync --locked --python 3.12
uv run --locked jexcel-web
```

Alternatively, use a virtual environment and pip.

```sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install .
jexcel-web
```

On Windows PowerShell, create the environment with `py -3.12 -m venv .venv` and
activate it with `.\.venv\Scripts\Activate.ps1`. With pip, omit `uv run --locked`
from the commands below and keep the environment active.

Open [http://127.0.0.1:8765](http://127.0.0.1:8765). Select **Load example
schema** or paste the contents of [the ISA schema](datasets/isa-files/schema.json).
Select **Generate Excel template**, then enter data or choose **Generate example
data**. Use **Validate & export JSON** to save records. Press Ctrl+C in the
terminal to stop the server.

The editor saves drafts locally in SQLite. To change the port and storage
directory, run `uv run --locked jexcel-web --port 8766 --data-dir ./outputs/drafts`.
See the [editor guide](src/jexcel/web/README.md) for supported schema features
and data entry controls. The browser assets are bundled with JExcel.

## Work with Excel files

The CLI works without a running web server. This example creates a blank workbook,
exports the two ISA records to a separate workbook, checks that file, and imports it.

```sh
mkdir -p outputs
uv run --locked jexcel template datasets/isa-files/schema.json outputs/blank.xlsx
uv run --locked jexcel export datasets/isa-files/schema.json datasets/isa-files/records.json outputs/isa.xlsx
uv run --locked jexcel validate outputs/isa.xlsx
uv run --locked jexcel import outputs/isa.xlsx outputs/restored.json
```

Each key in `records.json` is a Data ID. The schema describes one record under
that key. Compare `outputs/restored.json` with the original records. When editing
a JExcel workbook, keep its headers and hidden schema sheet intact.

## Evaluation datasets

| Input folder | Selected records | JExcel state columns | Data sheets |
| --- | --- | --- | ---: |
| [ISA JSON, BII-S-3](datasets/isa-files/) | Two assays, 30 files, six comments and 24 empty comment arrays | Enabled | 3 |
| [USGS Ridgecrest, ci38457511](datasets/usgs-rupture/) | One GeoJSON feature collection with 11 rings and 101 positions | Disabled | 6 |
| [IDR image 6001240](datasets/ome-ngff/) | OME-NGFF metadata with three resolution levels, four axes and two channels | Disabled | 8 |

In each folder, `records.json` contains the selected records and `schema.json`
is the corresponding JSON Schema. The `source/` folder holds the public source
documents. See `provenance.json` for source locations, field selections and
checksums. The OME-NGFF test schema closes the scale and translation branches
to additional fields.

The `objtables/` and `dataharmonizer/` folders contain the declarations and
row values for each comparison tool. Use `rows.json` as a worksheet-by-worksheet
entry guide. Each key names a table and each array lists its rows.

## Manual comparison

Use the same dataset in all three systems. The commands below assume a POSIX
shell. Keep each system in its own environment.

### JExcel 0.1.0

1. Paste the selected dataset's `schema.json` into the editor. Leave **Scalar
   arrays in one cell (@)** unchecked. Enable **Preserve empty values and null**
   only for ISA JSON. For CLI template generation or export, use the default
   profile for ISA and append `--state omit` for the other two datasets.
2. Generate a blank template and fill it from `records.json`. Enter each array
   item on a separate row. Start its index at 1 within each parent and retain
   the parent indices. Use `emptyArr` for empty ISA comment arrays.
3. Import the completed workbook and export JSON keyed by Data ID. Separately,
   use the CLI to export the original records and import that workbook.

### ObjTables 1.0.14

Use a separate Python 3.8 environment for [ObjTables](https://github.com/KarrLab/obj_tables).
The dependency file pins the packages in the comparison environment.

```sh
uv venv --python 3.8 .venv-objtables
uv pip install --python .venv-objtables/bin/python --no-deps -r requirements-objtables.txt
mkdir -p outputs
.venv-objtables/bin/obj-tables gen-template datasets/isa-files/objtables/schema.tsv outputs/obj-isa.xlsx --unprotected
```

Fill the generated sheet for each table using the corresponding
`objtables/rows.json`. Keep the metadata and header rows. Match each `parent`
to the parent row's `id`. In OME-NGFF, `window.id` and the other `window.*`
values go under the grouped window heading on the channel sheet. Save the
workbook, then validate and convert it.

```sh
.venv-objtables/bin/obj-tables validate datasets/isa-files/objtables/schema.tsv outputs/obj-isa.xlsx
.venv-objtables/bin/obj-tables convert datasets/isa-files/objtables/schema.tsv outputs/obj-isa.xlsx outputs/obj-isa.json
```

Repeat with the `schema.tsv` and `rows.json` in the other two dataset folders,
using a separate output file for each.

### DataHarmonizer 1.9.7

Use Git, Node.js and npm. In a separate directory, check out the DataHarmonizer
revision used for the comparison and start its local server.

```sh
git clone https://github.com/cidgoh/DataHarmonizer.git
cd DataHarmonizer
git checkout 0a3a25546cac7f56eae32084904656f8a76d2aa2
npx --yes yarn@1.22.22 install --frozen-lockfile --non-interactive
node_modules/.bin/webpack serve --mode=development --config web/webpack.config.js --host 127.0.0.1 --port 8081
```

Open [http://127.0.0.1:8081](http://127.0.0.1:8081). Select **File → Upload
Template** and load the `schema.json` under the dataset's `dataharmonizer/`
folder. Fill the tables from the adjacent `rows.json`, select **Validate**, then
use **File → Save As** to save Excel and JSON copies.

For OME-NGFF, repeat this process for the `scale/`, `translation/`, `axis/` and
`channel/` folders. Keep the shared parent IDs and the type prefixes in the
supplied rows. The original image contains scale transforms, so the translation
value table starts empty.

### What to compare

- **Preparation.** Count distinct data sheets, user-declared tables, auxiliary
  IDs and parent bindings. Count tables shared across DataHarmonizer workbooks
  once. Exclude hidden metadata sheets.
- **Reconstruction.** In a copy of each filled workbook, reverse the complete
  populated data rows on every data sheet. Keep headers, IDs, indices and parent
  references with their respective rows. Reimport and inspect the native JSON
  output without sorting by ID. For JExcel, compare the independently filled,
  CLI-exported and row-reversed workbooks with `records.json` for each dataset.
  Check field names, JSON types, values and array order. Object key order is
  immaterial. The original OME-NGFF axes are `c, z, y, x`.
- **Editing.** Change a numeric value or add a channel with a display window,
  then check the corresponding JSON entry. Start again from the valid workbook
  for each error case.
- **Error feedback.** For OME-NGFF, clear a required window value, replace it
  with text, duplicate an axis key, reference a nonexistent transform, or
  remove a transform while keeping its child rows. Try each change separately.
  For the branch conflict, attach two translation values to an existing scale
  transform. Compare import diagnostics and the feedback after correction.
  In DataHarmonizer, use the translation workbook for the branch conflict and
  a correctly prefixed missing ID for the nonexistent-parent case.

Keep string identifiers and numeric-looking text such as `0` in dataset paths
as text. For numeric fields with long decimals, preserve all digits when
transferring values to the workbook.
