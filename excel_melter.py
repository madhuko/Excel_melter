"""
Universal Excel Table Reader & Melter
======================================

Reads a "wide" statistical table out of an arbitrary Excel sheet and melts
it into a normalised long/tidy table, entirely driven by a config dict.

Core ideas
----------
1. Every wide table has a column_axis (labels the columns) and a row_axis
   (labels the rows). Each axis is a list of `levels`. Each level reads
   labels from a specific sheet row/column. Merged cells are resolved
   automatically, so a merged header spanning several data columns behaves
   like the same label repeated in each column.

2. A single sheet can contain multiple stacked sub-tables with DIFFERENT
   headers (e.g. a "Credit/Debit/Net" section followed by a "Net
   acquisition/Net incurrence/Net" section further down). Config supports
   this via `table.blocks`: a list of independent column_axis/row_axis
   pairs, each melted separately and then concatenated into one long
   output. You give each block's row range explicitly in the config.

3. Every data cell is classified into one of three states, recorded in a
   `data_status` column alongside the `observation_value`:
     - AVAILABLE      -- a real value is present (including 0)
     - NOT_AVAILABLE  -- the cell holds a dash (data not collected/reported)
     - NOT_APPLICABLE -- the cell is blank (the concept doesn't apply here)
   observation_value is set to None whenever data_status isn't AVAILABLE.

Metadata cells (dataflow name, series variant/base year, frequency, etc.)
are pulled from arbitrary single cells and attached as constant columns.

Value mapping (optional): a `mappings` block in the config can translate
raw sheet text into codes, applied automatically after the melt.

See config_ncpi.yaml, config_bop.yaml, and config_bop_bpm6.yaml for worked
examples of increasing complexity.
"""

from __future__ import annotations
import io
import re
from typing import Any

import openpyxl
from openpyxl.utils import column_index_from_string
import pandas as pd


class ConfigError(ValueError):
    """Raised when a config dict is missing required keys or is malformed."""


class MappingError(ValueError):
    """Raised when a value has no entry in a configured mapping and
    mappings_strict is True (the default)."""


# --------------------------------------------------------------------------
# Data status classification
# --------------------------------------------------------------------------

STATUS_AVAILABLE = "AVAILABLE"
STATUS_NOT_AVAILABLE = "NOT_AVAILABLE"     # dash: not collected/reported
STATUS_NOT_APPLICABLE = "NOT_APPLICABLE"   # blank: concept doesn't apply

DEFAULT_DASH_MARKERS = {"-", "–", "—"}


def _classify_cell(raw: Any, dash_markers: set) -> tuple[str, Any]:
    """Returns (status, observation_value)."""
    if raw is None:
        return STATUS_NOT_APPLICABLE, None
    if isinstance(raw, str):
        s = raw.strip()
        if s == "":
            return STATUS_NOT_APPLICABLE, None
        if s in dash_markers:
            return STATUS_NOT_AVAILABLE, None
        return STATUS_AVAILABLE, raw
    return STATUS_AVAILABLE, raw   # numbers, including 0, are real values


# --------------------------------------------------------------------------
# Cell reference helpers
# --------------------------------------------------------------------------

_CELL_RE = re.compile(r"^([A-Za-z]+)(\d+)$")


def cell_to_rc(ref: str) -> tuple[int, int]:
    """'B5' -> (row=5, col=2), 1-indexed."""
    m = _CELL_RE.match(ref.strip())
    if not m:
        raise ValueError(f"Bad cell reference: {ref!r}")
    col_letters, row_str = m.groups()
    return int(row_str), column_index_from_string(col_letters.upper())


def col_to_idx(col: str | int) -> int:
    if isinstance(col, int):
        return col
    return column_index_from_string(str(col).upper())


# --------------------------------------------------------------------------
# Sheet wrapper: resolves merged cells by returning the top-left value for
# every cell inside the merged range.
# --------------------------------------------------------------------------

class ResolvedSheet:
    def __init__(self, ws):
        self.ws = ws
        self.max_row = ws.max_row
        self.max_col = ws.max_column
        self._merge_map: dict[tuple[int, int], Any] = {}
        for merged_range in ws.merged_cells.ranges:
            top_val = ws.cell(row=merged_range.min_row, column=merged_range.min_col).value
            for r in range(merged_range.min_row, merged_range.max_row + 1):
                for c in range(merged_range.min_col, merged_range.max_col + 1):
                    self._merge_map[(r, c)] = top_val

    def get(self, row: int, col: int):
        if (row, col) in self._merge_map:
            return self._merge_map[(row, col)]
        return self.ws.cell(row=row, column=col).value

    def get_ref(self, ref: str):
        r, c = cell_to_rc(ref)
        return self.get(r, c)


# --------------------------------------------------------------------------
# Metadata extraction
# --------------------------------------------------------------------------

def extract_metadata(sheet: ResolvedSheet, cfg: dict) -> dict:
    out = {}
    for field_name, spec in (cfg or {}).items():
        if isinstance(spec, dict) and "cell" in spec:
            out[field_name] = sheet.get_ref(spec["cell"])
        elif isinstance(spec, str):
            out[field_name] = sheet.get_ref(spec)
        else:
            out[field_name] = spec
    return out


# --------------------------------------------------------------------------
# Blocks: a table is either a single column_axis/row_axis pair, or a list
# of independent ones under table.blocks (for a sheet whose header changes
# partway down).
# --------------------------------------------------------------------------

def _get_blocks(table_cfg: dict) -> list[dict]:
    if "blocks" in table_cfg:
        blocks = table_cfg["blocks"]
        if not blocks:
            raise ConfigError("table.blocks must be a non-empty list")
        return blocks
    if "column_axis" in table_cfg and "row_axis" in table_cfg:
        return [table_cfg]
    raise ConfigError(
        "config['table'] must have either 'blocks' (a list of "
        "column_axis/row_axis pairs) or 'column_axis'+'row_axis' directly"
    )


# --------------------------------------------------------------------------
# Config validation
# --------------------------------------------------------------------------

def _validate_levels(levels: list, context: str, cell_key: str) -> None:
    if not levels:
        raise ConfigError(f"{context}.levels must be a non-empty list")
    for lv in levels:
        if "name" not in lv:
            raise ConfigError(f"every {context} level needs 'name'")
        if cell_key not in lv:
            raise ConfigError(
                f"{context} level '{lv['name']}' is missing '{cell_key}'"
            )


def validate_config(config: dict) -> None:
    """Raises ConfigError with a specific, actionable message if the config
    dict is missing anything melt_table() needs."""
    if "table" not in config:
        raise ConfigError("config is missing required top-level key: 'table'")
    table = config["table"]
    blocks = _get_blocks(table)
    multi = "blocks" in table

    for i, block in enumerate(blocks):
        prefix = f"table.blocks[{i}]" if multi else "table"
        if "column_axis" not in block:
            raise ConfigError(f"{prefix} is missing required key: 'column_axis'")
        if "row_axis" not in block:
            raise ConfigError(f"{prefix} is missing required key: 'row_axis'")

        col_cfg = block["column_axis"]
        row_cfg = block["row_axis"]

        if "start_col" not in col_cfg:
            raise ConfigError(f"{prefix}.column_axis.start_col is required")
        _validate_levels(col_cfg.get("levels"), f"{prefix}.column_axis", "row")

        if "start_row" not in row_cfg:
            raise ConfigError(f"{prefix}.row_axis.start_row is required")
        _validate_levels(row_cfg.get("levels"), f"{prefix}.row_axis", "col")


# --------------------------------------------------------------------------
# Axis range resolution (start/end column or row of a block's DATA area)
# --------------------------------------------------------------------------

def _column_range(cfg: dict, sheet: ResolvedSheet) -> tuple[int, int]:
    start_col = col_to_idx(cfg["start_col"])
    end_col = cfg.get("end_col")
    if end_col is not None:
        return start_col, col_to_idx(end_col)

    probe_row = cfg.get("auto_detect_row")
    if probe_row is None:
        probe_row = cfg["levels"][0]["row"]

    c = start_col
    last_nonblank = start_col - 1
    while c <= sheet.max_col:
        v = sheet.get(probe_row, c)
        if v is None or (isinstance(v, str) and not v.strip()):
            break
        last_nonblank = c
        c += 1
    return start_col, last_nonblank


def _row_range(cfg: dict, sheet: ResolvedSheet) -> tuple[int, int]:
    start_row = cfg["start_row"]
    end_row = cfg.get("end_row")
    if end_row is not None:
        return start_row, end_row

    probe_col = cfg.get("auto_detect_col")
    if probe_col is not None:
        probe_col = col_to_idx(probe_col)
    else:
        probe_col = col_to_idx(cfg["levels"][0]["col"])

    r = start_row
    last_nonblank = start_row - 1
    while r <= sheet.max_row:
        v = sheet.get(r, probe_col)
        if v is None or (isinstance(v, str) and not v.strip()):
            break
        last_nonblank = r
        r += 1
    return start_row, last_nonblank


# --------------------------------------------------------------------------
# Label construction
# --------------------------------------------------------------------------

def _build_column_labels(levels: list, col_range: tuple[int, int], sheet: ResolvedSheet):
    start, end = col_range
    col_indices = list(range(start, end + 1))
    level_arrays = []
    for lv in levels:
        row = lv["row"]
        values = [sheet.get(row, c) for c in col_indices]
        level_arrays.append(values)
    labels_per_col = list(zip(*level_arrays))
    return col_indices, labels_per_col


def _build_row_labels(levels: list, row_range: tuple[int, int], sheet: ResolvedSheet):
    start, end = row_range
    row_indices = list(range(start, end + 1))
    level_arrays = []
    for lv in levels:
        col = col_to_idx(lv["col"])
        values = [sheet.get(r, col) for r in row_indices]
        level_arrays.append(values)
    labels_per_row = list(zip(*level_arrays))
    return row_indices, labels_per_row


# --------------------------------------------------------------------------
# Value mapping (raw label -> code), applied after the melt
# --------------------------------------------------------------------------

def apply_mappings(df: pd.DataFrame, config: dict) -> pd.DataFrame:
    """Translates raw sheet text into codes for any column named in
    config['mappings']. Unmapped values raise MappingError unless
    mappings_strict is set to false."""
    mappings = config.get("mappings")
    if not mappings:
        return df

    strict = config.get("mappings_strict", True)
    df = df.copy()

    for col, mapping in mappings.items():
        if col not in df.columns:
            import warnings
            warnings.warn(
                f"config['mappings']['{col}'] doesn't match any output column "
                f"(available columns: {list(df.columns)}). This mapping will "
                f"have no effect -- check for a typo or wrong nesting level.",
                stacklevel=2,
            )
            continue

        unmapped = sorted(set(df[col].dropna().unique()) - set(mapping.keys()))
        if unmapped and strict:
            raise MappingError(
                f"Column '{col}' has value(s) with no mapping: {unmapped}. "
                f"Add them to config['mappings']['{col}'], or set "
                f"mappings_strict: false to pass unmapped values through unchanged."
            )
        df[col] = df[col].map(lambda v: mapping.get(v, v))

    return df


def apply_filters(df: pd.DataFrame, config: dict) -> pd.DataFrame:
    """Drops melted rows using simple config rules before mappings run.

    Config:
        filters:
          exclude:
            - column: month
              values: ["Annual Average"]
            - column: component
              is_blank: true
    """
    filters = config.get("filters") or config.get("table", {}).get("filters")
    if not filters:
        return df

    df = df.copy()
    for rule in filters.get("exclude", []):
        col = rule["column"]
        if col not in df.columns:
            raise ConfigError(
                f"filters.exclude references missing column '{col}' -- "
                f"available columns: {list(df.columns)}"
            )

        mask = pd.Series(False, index=df.index)
        if "equals" in rule:
            mask = mask | (df[col] == rule["equals"])
        if "values" in rule:
            mask = mask | df[col].isin(rule["values"])
        if rule.get("is_blank"):
            mask = mask | df[col].isna() | (
                df[col].map(lambda v: isinstance(v, str) and not v.strip())
            )

        df = df.loc[~mask]

    return df


def apply_combine(df: pd.DataFrame, config: dict) -> pd.DataFrame:
    """Merges two or more already-melted (and already-mapped) columns into
    one, e.g. a 'year' column ("2081/82") and a 'month' column already
    recoded to "01".."12" via `mappings` -> a single 'period' column
    ("2081/82-01"). Runs after apply_mappings, so put any needed recoding
    (e.g. month name -> "01") in `mappings` first.

    Config:
        combine_columns:
          - into: period            # name of the new column
            from: [year, month]     # existing columns, in join order
            separator: "-"          # optional, default "-"
            drop_source: true       # optional, default true -- remove the
                                     # original columns after combining

    If any source column is null/blank for a row, the combined value is
    null for that row too (rather than producing a string like "2081/82-nan").
    """
    specs = config.get("combine_columns")
    if not specs:
        return df

    df = df.copy()
    for spec in specs:
        into = spec["into"]
        cols = spec["from"]
        sep = spec.get("separator", "-")
        drop_source = spec.get("drop_source", True)

        missing = [c for c in cols if c not in df.columns]
        if missing:
            raise ConfigError(
                f"combine_columns entry '{into}' references missing column(s) "
                f"{missing} -- available columns: {list(df.columns)}"
            )

        def _combine_row(row, cols=cols, sep=sep):
            vals = [row[c] for c in cols]
            if any(v is None or (isinstance(v, float) and pd.isna(v)) for v in vals):
                return None
            return sep.join(str(v) for v in vals)

        df[into] = df.apply(_combine_row, axis=1)
        if drop_source:
            df = df.drop(columns=cols)

    return df


# --------------------------------------------------------------------------
# Source loading -- accepts a path, bytes, or any file-like object
# --------------------------------------------------------------------------

def _open_workbook(source):
    if isinstance(source, (bytes, bytearray)):
        source = io.BytesIO(source)
    return openpyxl.load_workbook(source, data_only=True)


# --------------------------------------------------------------------------
# Per-block melt (internal)
# --------------------------------------------------------------------------

def _melt_block(sheet: ResolvedSheet, metadata: dict, block_cfg: dict,
                 value_name: str, status_name: str, dash_markers: set) -> list[dict]:
    col_cfg = block_cfg["column_axis"]
    row_cfg = block_cfg["row_axis"]

    col_range = _column_range(col_cfg, sheet)
    row_range = _row_range(row_cfg, sheet)

    col_indices, col_labels = _build_column_labels(col_cfg["levels"], col_range, sheet)
    row_indices, row_labels = _build_row_labels(row_cfg["levels"], row_range, sheet)

    col_level_names = [lv["name"] for lv in col_cfg["levels"]]
    row_level_names = [lv["name"] for lv in row_cfg["levels"]]

    records = []
    for ri, r in enumerate(row_indices):
        row_lv = row_labels[ri]
        for ci, c in enumerate(col_indices):
            col_lv = col_labels[ci]
            raw = sheet.get(r, c)
            status, obs_value = _classify_cell(raw, dash_markers)

            rec = dict(metadata)
            for name, v in zip(row_level_names, row_lv):
                rec[name] = v
            for name, v in zip(col_level_names, col_lv):
                rec[name] = v
            rec[value_name] = obs_value
            rec[status_name] = status
            records.append(rec)

    return records


# --------------------------------------------------------------------------
# Main entry points
# --------------------------------------------------------------------------

def melt_table(source, config: dict) -> pd.DataFrame:
    """Read + melt every block in the table, classify each cell's data
    status, apply any configured value mappings, and return one long
    pandas DataFrame."""
    validate_config(config)

    wb = _open_workbook(source)
    table_cfg = config["table"]
    sheet_spec = table_cfg.get("sheet", 0)
    try:
        ws = wb[sheet_spec] if isinstance(sheet_spec, str) else wb.worksheets[sheet_spec]
    except (KeyError, IndexError) as e:
        raise ConfigError(f"table.sheet={sheet_spec!r} not found in workbook") from e
    sheet = ResolvedSheet(ws)

    metadata = extract_metadata(sheet, config.get("metadata", {}))

    data_cfg = table_cfg.get("data", {})
    value_name = data_cfg.get("value_name", "observation_value")
    status_name = data_cfg.get("status_name", "data_status")
    dash_markers = set(data_cfg.get("dash_markers", DEFAULT_DASH_MARKERS))

    blocks = _get_blocks(table_cfg)

    all_records = []
    level_name_order = list(metadata.keys())
    seen = set(level_name_order)
    for block_cfg in blocks:
        all_records.extend(
            _melt_block(sheet, metadata, block_cfg, value_name, status_name, dash_markers)
        )
        for lv in block_cfg["row_axis"]["levels"] + block_cfg["column_axis"]["levels"]:
            if lv["name"] not in seen:
                level_name_order.append(lv["name"])
                seen.add(lv["name"])

    df = pd.DataFrame.from_records(all_records)

    ordered = level_name_order + [value_name, status_name]
    ordered = [c for c in ordered if c in df.columns]
    df = df[ordered]

    df = apply_filters(df, config)
    df = apply_mappings(df, config)
    df = apply_combine(df, config)
    return df


def melt_table_to_records(source, config: dict) -> list[dict]:
    """Same as melt_table(), but returns a list of plain dicts -- the form
    you generally want for Django's Model.objects.bulk_create()."""
    df = melt_table(source, config)
    return df.to_dict(orient="records")


def melt_from_yaml(xlsx_path: str, yaml_path: str) -> pd.DataFrame:
    """Convenience wrapper for local dev/testing: load a config from a YAML
    file on disk, then melt."""
    import yaml
    with open(yaml_path) as f:
        config = yaml.safe_load(f)
    return melt_table(xlsx_path, config)
