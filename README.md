# Universal Excel Table Reader & Melter

Reads a wide statistical table from an Excel sheet and melts it into a
normalised long/tidy table. The table layout is described entirely in a
YAML/Python config, so a new source template should usually need only a new
config, not new Python code.

The engine is intentionally small: it reads workbook cells, resolves merged
cells, builds row and column labels, classifies data cells, applies optional
code mappings, and returns a pandas DataFrame or plain records.

## Core Idea

Most wide statistical tables can be described as two axes:

- **column_axis**: labels that describe each data column, such as fiscal year,
  month, commodity, flow type, or indicator.
- **row_axis**: labels that describe each data row, such as item, sector,
  province, district, or component.

Each axis has one or more **levels**. A single-level table might have only
`cpi_component` across columns. A multi-level table might have `fiscal_year`
on one header row and `flow_type` on the next header row.

Every level points to a row or column in Excel:

```yaml
levels:
  - name: fiscal_year
    row: 5
  - name: flow_type
    row: 6
```

Merged cells are handled automatically. If `FY 2081/82` is merged across
three columns in Excel, the melter treats all three columns as having the
same `FY 2081/82` label.

## Minimal Usage

```python
import yaml
from excel_melter import melt_table, melt_table_to_records

with open("config.yaml") as f:
    config = yaml.safe_load(f)

df = melt_table("source.xlsx", config)
records = melt_table_to_records("source.xlsx", config)
```

`source` can be an Excel file path, raw bytes, or a file-like object.

For quick local testing, edit `run.py` and run:

```bash
python run.py
```

## Config Shape

```yaml
metadata:
  dataflow_name: "A1"
  frequency: "A2"
  unit: "A3"

table:
  sheet: 0

  column_axis:
    start_col: "B"
    end_col: "D"
    levels:
      - name: indicator
        row: 5

  row_axis:
    start_row: 6
    end_row: null
    levels:
      - name: fiscal_year
        col: "A"

  data:
    value_name: observation_value
    status_name: data_status
    dash_markers: ["-", "–", "—"]
```

This produces columns like:

```text
dataflow_name, frequency, unit, fiscal_year, indicator, observation_value, data_status
```

## Metadata

`metadata` pulls constant values from fixed cells and attaches them to every
output row.

```yaml
metadata:
  dataflow_name: "B1"
  month: "B2"
  currency: "B3"
```

You can also provide literal values:

```yaml
metadata:
  dataflow_name: "B1"
  source_system: NRB
```

## Axis Ranges

`start_col`/`end_col` define the data columns. `start_row`/`end_row` define
the data rows.

When `end_col` or `end_row` is `null` or omitted, the melter auto-detects
the range by scanning the first level's row or column until the first blank.

```yaml
row_axis:
  start_row: 7
  end_row: null
  levels:
    - name: component
      col: "B"
```

If the first level is unreliable for auto-detection, choose a better probe:

```yaml
row_axis:
  start_row: 7
  end_row: null
  auto_detect_col: "B"
  levels:
    - name: serial_no
      col: "A"
    - name: component
      col: "B"
```

## Multi-Level Headers

A table with years grouped above debit/credit/net can be represented as two
column levels:

```yaml
column_axis:
  start_col: "B"
  end_col: "G"
  levels:
    - name: fiscal_year
      row: 5
    - name: flow_type
      row: 6
```

If row 5 has merged cells, no special config is needed. The melter expands
merged header labels internally.

## Multiple Blocks

Some sheets have one table area, then a new header further down, then another
table area. Use `table.blocks` when the row ranges or column headers differ
inside the same sheet.

```yaml
table:
  sheet: 0
  data:
    value_name: observation_value
    status_name: data_status

  blocks:
    - column_axis:
        start_col: "C"
        end_col: "K"
        levels:
          - name: fiscal_year
            row: 5
          - name: flow_type
            row: 6
      row_axis:
        start_row: 7
        end_row: 66
        levels:
          - name: component
            col: "B"

    - column_axis:
        start_col: "C"
        end_col: "K"
        levels:
          - name: fiscal_year
            row: 5
          - name: flow_type
            row: 67
      row_axis:
        start_row: 68
        end_row: 113
        levels:
          - name: component
            col: "B"
```

Each block is melted separately, then the results are concatenated.

## Data Status

Every configured data cell emits one output row. The melter does not silently
drop blanks, because blanks and dashes often mean different things in
statistical tables.

| Cell content | `data_status` | Value column |
| --- | --- | --- |
| Number or text value, including `0` | `AVAILABLE` | original value |
| Dash marker such as `-`, `–`, `—` | `NOT_AVAILABLE` | `null` |
| Blank or empty string | `NOT_APPLICABLE` | `null` |

The default value column is `observation_value`; the default status column is
`data_status`. Both can be changed under `table.data`.

## Filters

Use `filters.exclude` when the table range contains rows that should not be
loaded, such as annual totals inside a monthly table.

Filters run after melting and before mappings, so they refer to raw output
column names and raw source labels.

```yaml
table:
  row_axis:
    start_row: 5
    end_row: null
    auto_detect_col: "B"
    levels:
      - name: fiscal_year
        col: "A"
      - name: month
        col: "B"

  filters:
    exclude:
      - column: month
        values: ["Annual Average"]
```

Supported exclude rules:

```yaml
filters:
  exclude:
    - column: month
      equals: "Annual Average"
    - column: month
      values: ["Annual Average", "Total"]
    - column: component
      is_blank: true
```

## Mappings

Use `mappings` to translate source labels into codes.

```yaml
mappings:
  flow_type:
    Credit: C
    "Credit ": C
    Debit: D
    Net: N

  dataflow_name:
    "Summary of Balance of Payments as per BPM6": BOP_BPM6
```

By default, mappings are strict. If a mapped column contains a value that is
not listed, the melter raises `MappingError`. This is useful for controlled
SDMX-style loading because new source labels do not silently pass through.

To allow unmapped values:

```yaml
mappings_strict: false
```

## Combining Columns

Use `combine_columns` when the natural output dimension is built from more
than one source column. A common case is fiscal year plus month.

```yaml
mappings:
  month:
    Baishakh: "01"
    Jestha: "02"
    Ashadh: "03"

combine_columns:
  - into: period
    from: [fiscal_year, month]
    separator: "-"
    drop_source: true
```

This turns:

```text
fiscal_year = 2081/82
month       = Baishakh
```

into:

```text
period = 2081/82-01
```

Mappings are applied before combining, so recode month names first, then
combine.

## Common Patterns

**Plain table**

One row/column level on each axis. Use one `column_axis.levels` entry and one
`row_axis.levels` entry.

**Merged column headers**

Point a level to the merged header row. The engine expands the merged value.

**Merged row labels**

Point a level to the merged label column. The engine expands the merged value
down the rows.

**Sub-indexed rows**

Add more row levels:

```yaml
row_axis:
  levels:
    - name: province
      col: "A"
    - name: district
      col: "B"
```

**Sideways tables**

There is no special time-series assumption. If time runs across columns, put
time in `column_axis`. If time runs down rows, put time in `row_axis`.

## Full Loader Pattern

For production use, keep one YAML config per source template and loop over
configs:

```python
import glob
import yaml
from excel_melter import melt_table

for cfg_path in glob.glob("configs/*.yaml"):
    with open(cfg_path) as f:
        cfg = yaml.safe_load(f)

    df = melt_table(cfg["source_file"], cfg)
    df.to_parquet(f"normalized/{cfg['dataflow_id']}.parquet")
```

New source template, new YAML. The Python engine should remain mostly
unchanged.
