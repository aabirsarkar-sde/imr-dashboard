"""
IMR (Individual Module Report) parser.

Ingests every monthly `.xlsx` workbook in an input folder and flattens the
messy, per-plant worksheets into a single tidy "long" table — one row per
(month, plant, stage, module) — written to consolidated.parquet + .csv.

The source format is inconsistent across tabs (header row 9/10/11, 2 or 3
stage blocks, missing stage-3 conductivity, "Mo no." vs "Mod No", bypass
rows, TOTAL/AVERAGE summary rows, varied colour spellings, varied time
volumes). Everything here is defensive: positions are *detected*, never
hard-coded, and one bad tab can never abort the whole run.

Run directly:
    python -m src.parser            # uses ./input and ./data
    python src/parser.py --input input --out data
"""

from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from dataclasses import dataclass, asdict
from pathlib import Path
from typing import Any, Optional

import openpyxl
import pandas as pd

# --------------------------------------------------------------------------- #
# Constants describing the (detected) layout
# --------------------------------------------------------------------------- #

# Stage blocks start at these 1-indexed columns: A=1, H=8, O=15.
STAGE_START_COLS = {1: 1, 2: 8, 3: 15}

# Within a block, columns are laid out in this fixed order relative to start.
COL_OFFSET = {
    "mo_no": 0,
    "inst_date": 1,
    "time": 2,
    "colour": 3,
    "flow": 4,
    "cond": 5,
}

# How far down/across to scan. Plants top out around ~100 modules per stage.
MAX_DATA_ROWS = 400
MAX_COLS = 25
HEADER_SCAN_ROWS = 16  # header row is 9/10/11 in real data; scan generously

MONTHS = {
    "january": 1, "february": 2, "march": 3, "april": 4, "may": 5, "june": 6,
    "july": 7, "august": 8, "september": 9, "october": 10, "november": 11,
    "december": 12,
}

# Tabs that are never module data.
SKIP_TABS = {"mis"}


# --------------------------------------------------------------------------- #
# Tidy output schema
# --------------------------------------------------------------------------- #

@dataclass
class ModuleRow:
    month: str
    report_date: Optional[dt.date]
    plant_id: str
    plant_name: str
    zone: Optional[str]
    zm_name: Optional[str]
    stage: int
    module_no: int
    install_date: Optional[dt.date]
    age_months: Optional[int]
    flow_lph: Optional[float]
    conductivity: Optional[float]
    colour: Optional[str]
    bypassed: bool


@dataclass
class TabReport:
    """Per-tab parse outcome, for the loud parse report the PRD asks for."""
    plant_name: str
    plant_id: str
    stages: int
    modules: int
    bypassed: int
    skipped_rows: int
    status: str           # "ok" | "empty" | "error"
    message: str = ""


# --------------------------------------------------------------------------- #
# Small value-normalisation helpers (each tolerant of garbage input)
# --------------------------------------------------------------------------- #

def _norm_text(v: Any) -> str:
    """Lower-cased, whitespace-collapsed string (or '' for blanks)."""
    if v is None:
        return ""
    return re.sub(r"\s+", " ", str(v)).strip().lower()


def _alpha(v: Any) -> str:
    """Only the letters of a value, lower-cased. 'Mo no.' -> 'mono'."""
    return re.sub(r"[^a-z]", "", str(v).lower()) if v is not None else ""


def is_header_mono(v: Any) -> bool:
    """True for the module-number header, in any spelling ('Mo no.', 'Mod No')."""
    return _alpha(v) in {"mono", "modno", "monos", "modnos"}


def is_cond_header(v: Any) -> bool:
    return "cond" in _norm_text(v)


def is_summary(v: Any) -> bool:
    """TOTAL / AVERAGE summary marker (seen as 'TOTAL', 'TOTAL - ', 'AVERAGE')."""
    t = _norm_text(v)
    return t.startswith("total") or t.startswith("average") or t.startswith("avg")


def is_bypass(v: Any) -> bool:
    """'By Pass' / 'BY PASS' / 'bypass' marker (module isolated / offline)."""
    return "bypass" in _norm_text(v).replace(" ", "")


def norm_colour(v: Any) -> Optional[str]:
    """
    Normalise the colour code to 'C' (colour = membrane breakthrough, bad),
    'NC' (non-colour = normal), or None.

    Seen values: 'NC', 'C', 'COLOUR', 'Non Colour', 'NON COLOUR'.
    """
    t = _norm_text(v)
    if not t:
        return None
    compact = t.replace(" ", "")
    if compact.startswith("nc") or compact.startswith("non"):
        return "NC"
    if compact.startswith("c"):
        return "C"
    return None


def to_float(v: Any) -> Optional[float]:
    """Coerce a cell to float, tolerating strings; None on failure."""
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        f = float(v)
        return f
    s = str(v).strip().replace(",", "")
    if not s:
        return None
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group(0)) if m else None


def to_int_module(v: Any) -> Optional[int]:
    """
    A module number is an integer (sometimes stored as 8.0). Return the int,
    or None if the cell is not a clean integer module number.
    """
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        return int(v) if v.is_integer() else None
    s = str(v).strip()
    if re.fullmatch(r"\d+(?:\.0+)?", s):
        return int(float(s))
    return None


def to_date(v: Any) -> Optional[dt.date]:
    """Coerce datetime / date / common date strings to a date."""
    if v is None:
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).strip()
    m = re.search(r"(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})", s)
    if not m:
        return None
    d, mo, y = (int(x) for x in m.groups())
    if y < 100:
        y += 2000
    try:
        return dt.date(y, mo, d)
    except ValueError:
        return None


def parse_time_volume(header_text: Any) -> Optional[int]:
    """
    Extract the timing volume in ml from a 'Time for X ml' header so timings
    are comparable across plants. Handles '500 ml', '1000ml', '2000 ml',
    '250ml', '2 ltr' / '2 litre' (-> 2000 ml).
    """
    t = _norm_text(header_text)
    if not t:
        return None
    m = re.search(r"(\d+(?:\.\d+)?)\s*(l(?:tr|itre|iter)?|ml)?", t.split("for", 1)[-1])
    if not m:
        return None
    num = float(m.group(1))
    unit = (m.group(2) or "").strip()
    if unit.startswith("l"):  # litres
        return int(num * 1000)
    return int(num)


def month_diff(later: Optional[dt.date], earlier: Optional[dt.date]) -> Optional[int]:
    """Whole months between two dates (later - earlier). None if not computable."""
    if later is None or earlier is None:
        return None
    months = (later.year - earlier.year) * 12 + (later.month - earlier.month)
    # Negative means install date is after the report date -> data entry error.
    return months if months >= 0 else None


# --------------------------------------------------------------------------- #
# Filename / tab-name parsing
# --------------------------------------------------------------------------- #

def month_from_filename(path: Path) -> tuple[str, dt.date]:
    """
    Derive report month from filename, e.g.
    '01- IMR January - 2024 Ank,JH,Panoli.xlsx' -> ('2024-01', date(2024,1,1)).

    Falls back to file mtime only if no month name / year is found.
    """
    name = path.name.lower()
    month_num = next((n for k, n in MONTHS.items() if k in name), None)
    ym = re.search(r"(19|20)\d{2}", name)
    year = int(ym.group(0)) if ym else None
    if month_num and year:
        return f"{year:04d}-{month_num:02d}", dt.date(year, month_num, 1)
    # Last resort: leading number prefix '01-' as month of an unknown year.
    lead = re.match(r"\s*(\d{1,2})\b", path.stem)
    if lead and year:
        mn = int(lead.group(1))
        if 1 <= mn <= 12:
            return f"{year:04d}-{mn:02d}", dt.date(year, mn, 1)
    raise ValueError(f"Could not derive report month from filename: {path.name!r}")


def extract_plant_id(tab_name: str) -> str:
    """
    Plant ID: number in parentheses if present, else the trailing number,
    else the full (trimmed) tab name.
    """
    paren = re.search(r"\((\d+)\)", tab_name)
    if paren:
        return paren.group(1)
    trailing = re.search(r"(\d+)\s*$", tab_name.strip())
    if trailing:
        return trailing.group(1)
    return tab_name.strip()


def zone_from_name(tab_name: str) -> Optional[str]:
    """
    Best-effort zone guess from the tab name, used only when the MIS roster
    has no zone for the plant (MIS is unreliable metadata, and some tabs use
    a plant id that doesn't match the roster, e.g. 'UPL 1').
    """
    t = tab_name.lower()
    if "jhagad" in t or "jaghad" in t:
        return "Jhagadia"
    if "panoli" in t:
        return "Panoli"
    if "ank" in t:  # Ankleshwar (also matches 'Ank', 'Ankleshwer')
        return "Ankleshwar"
    return None


def report_date_from_header(grid: list[list[Any]], fallback: dt.date) -> dt.date:
    """
    Find 'Date : dd/mm/yyyy' in the header text block (rows ~1-9). Handles
    'Date : ...', 'Date :- ...', 'Date     :-   ...'. Falls back to month date.
    """
    for row in grid[:HEADER_SCAN_ROWS]:
        for cell in row:
            if not isinstance(cell, str):
                continue
            m = re.search(r"date\s*[:\-]+\s*(\d{1,2}/\d{1,2}/\d{2,4})", cell, re.I)
            if m:
                d = to_date(m.group(1))
                if d:
                    return d
    return fallback


# --------------------------------------------------------------------------- #
# Grid access
# --------------------------------------------------------------------------- #

def sheet_to_grid(ws) -> list[list[Any]]:
    """Materialise a worksheet into a 0-indexed list-of-lists (bounded)."""
    grid: list[list[Any]] = []
    for row in ws.iter_rows(min_row=1, max_row=MAX_DATA_ROWS,
                            max_col=MAX_COLS, values_only=True):
        grid.append(list(row))
        # openpyxl read-only can report inflated dimensions; stop early once
        # we are well past any plausible data if rows are entirely empty.
    return grid


def cell(grid: list[list[Any]], r: int, c: int) -> Any:
    """1-indexed cell accessor; None if out of range."""
    if 1 <= r <= len(grid):
        row = grid[r - 1]
        if 1 <= c <= len(row):
            return row[c - 1]
    return None


def find_header_row(grid: list[list[Any]]) -> Optional[int]:
    """Scan early rows for a cell containing the module-number header."""
    for r in range(1, min(HEADER_SCAN_ROWS, len(grid)) + 1):
        for c in (1, 8, 15):
            if is_header_mono(cell(grid, r, c)):
                return r
    # Broader sweep in case the block does not start exactly at 1/8/15.
    for r in range(1, min(HEADER_SCAN_ROWS, len(grid)) + 1):
        for c in range(1, MAX_COLS + 1):
            if is_header_mono(cell(grid, r, c)):
                return r
    return None


def detect_stages(grid: list[list[Any]], header_row: int) -> list[int]:
    """Return list of stage start-columns that actually carry a 'Mo no.' header."""
    return [c for c in (1, 8, 15) if is_header_mono(cell(grid, header_row, c))]


# --------------------------------------------------------------------------- #
# Block parsing
# --------------------------------------------------------------------------- #

def parse_block(grid: list[list[Any]], header_row: int, start_col: int,
                stage: int, ctx: dict) -> tuple[list[ModuleRow], int, int]:
    """
    Parse one stage block. Returns (rows, bypassed_count, skipped_count).

    Iterates rows below the header. A block ends at a TOTAL/AVERAGE summary
    row or after two consecutive non-module rows (handles the occasional
    single blank gap before a summary, e.g. Aarti 1959 stage I).
    """
    mo_col = start_col + COL_OFFSET["mo_no"]
    inst_col = start_col + COL_OFFSET["inst_date"]
    time_col = start_col + COL_OFFSET["time"]
    colour_col = start_col + COL_OFFSET["colour"]
    flow_col = start_col + COL_OFFSET["flow"]
    cond_col = start_col + COL_OFFSET["cond"]

    has_cond = is_cond_header(cell(grid, header_row, cond_col))

    rows: list[ModuleRow] = []
    bypassed = 0
    skipped = 0
    blanks = 0

    for r in range(header_row + 1, len(grid) + 1):
        mo_raw = cell(grid, r, mo_col)
        time_raw = cell(grid, r, time_col)

        # Summary row anywhere in the module or time cell -> block is done.
        if is_summary(mo_raw) or is_summary(time_raw):
            break

        module_no = to_int_module(mo_raw)
        if module_no is None:
            # Not a module row: a gap or trailing junk.
            blanks += 1
            if blanks >= 2:
                break
            continue
        blanks = 0

        bypass = is_bypass(time_raw) or is_bypass(cell(grid, r, flow_col)) \
            or is_bypass(cell(grid, r, colour_col))

        install = to_date(cell(grid, r, inst_col))
        colour = norm_colour(cell(grid, r, colour_col))

        if bypass:
            flow = None
            cond = None
            bypassed += 1
        else:
            flow = to_float(cell(grid, r, flow_col))
            cond = to_float(cell(grid, r, cond_col)) if has_cond else None
            # A module number with no install date and no readings is an
            # empty placeholder line -> skip it (counted as skipped).
            if flow is None and cond is None and install is None and colour is None:
                skipped += 1
                continue

        rows.append(ModuleRow(
            month=ctx["month"],
            report_date=ctx["report_date"],
            plant_id=ctx["plant_id"],
            plant_name=ctx["plant_name"],
            zone=ctx["zone"],
            zm_name=ctx["zm_name"],
            stage=stage,
            module_no=module_no,
            install_date=install,
            age_months=month_diff(ctx["report_date"], install),
            flow_lph=flow,
            conductivity=cond,
            colour=colour,
            bypassed=bypass,
        ))

    return rows, bypassed, skipped


def parse_plant_tab(ws, tab_name: str, month: str, fallback_date: dt.date,
                    mis_map: dict) -> tuple[list[ModuleRow], TabReport]:
    """Parse a single plant worksheet into tidy module rows + a tab report."""
    plant_id = extract_plant_id(tab_name)
    grid = sheet_to_grid(ws)

    header_row = find_header_row(grid)
    if header_row is None:
        return [], TabReport(tab_name, plant_id, 0, 0, 0, 0,
                             "error", "no 'Mo no.' header row found")

    stage_cols = detect_stages(grid, header_row)
    if not stage_cols:
        return [], TabReport(tab_name, plant_id, 0, 0, 0, 0,
                             "error", "header row found but no stage blocks")

    report_date = report_date_from_header(grid, fallback_date)
    meta = mis_map.get(str(plant_id), {})
    ctx = {
        "month": month,
        "report_date": report_date,
        "plant_id": str(plant_id),
        "plant_name": tab_name.strip(),
        "zone": meta.get("zone") or zone_from_name(tab_name),
        "zm_name": meta.get("zm_name"),
    }

    all_rows: list[ModuleRow] = []
    total_bypassed = 0
    total_skipped = 0
    for stage_idx, start_col in enumerate(stage_cols, start=1):
        rows, byp, skp = parse_block(grid, header_row, start_col, stage_idx, ctx)
        all_rows.extend(rows)
        total_bypassed += byp
        total_skipped += skp

    status = "ok" if all_rows else "empty"
    report = TabReport(tab_name, str(plant_id), len(stage_cols), len(all_rows),
                       total_bypassed, total_skipped, status)
    return all_rows, report


# --------------------------------------------------------------------------- #
# MIS roster (plant_id -> zone / zm name)
# --------------------------------------------------------------------------- #

def read_mis_map(ws) -> dict:
    """
    Build {plant_id(str): {zone, zm_name, site_name}} from the MIS roster.

    ZONE and ZM NAME are only filled on the first row of each block, so both
    are forward-filled down the roster.
    """
    grid = sheet_to_grid(ws)
    # Locate the header row (the one containing 'PLANT SR NO').
    header_row = None
    for r in range(1, min(8, len(grid)) + 1):
        joined = " ".join(_norm_text(c) for c in grid[r - 1])
        if "plant sr no" in joined:
            header_row = r
            break
    if header_row is None:
        return {}

    # Map column letters by header text.
    cols = {}
    for c in range(1, MAX_COLS + 1):
        t = _norm_text(cell(grid, header_row, c))
        if t.startswith("zone"):
            cols["zone"] = c
        elif "zm name" in t:
            cols["zm"] = c
        elif "plant sr" in t:
            cols["pid"] = c
        elif "site name" in t:
            cols["site"] = c
    if "pid" not in cols:
        return {}

    out: dict = {}
    zone = zm = None
    for r in range(header_row + 1, len(grid) + 1):
        pid_raw = cell(grid, r, cols["pid"])
        z = cell(grid, r, cols.get("zone", -1))
        zmv = cell(grid, r, cols.get("zm", -1))
        if z not in (None, "", " "):
            zone = str(z).strip()
        if zmv not in (None, "", " "):
            zm = str(zmv).strip()
        pid = to_int_module(pid_raw)
        if pid is None:
            continue
        site = cell(grid, r, cols.get("site", -1))
        out[str(pid)] = {
            "zone": zone,
            "zm_name": zm,
            "site_name": str(site).strip() if site else None,
        }
    return out


# --------------------------------------------------------------------------- #
# Workbook + folder orchestration
# --------------------------------------------------------------------------- #

def parse_workbook(path: Path) -> tuple[list[ModuleRow], list[TabReport]]:
    """Parse one monthly workbook into rows + per-tab reports."""
    month, fallback_date = month_from_filename(path)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)

    mis_map: dict = {}
    for name in wb.sheetnames:
        if _norm_text(name) in SKIP_TABS:
            try:
                mis_map = read_mis_map(wb[name])
            except Exception as exc:  # never let MIS abort the run
                print(f"  ! MIS tab unreadable ({exc}); continuing without zones")
            break

    rows: list[ModuleRow] = []
    reports: list[TabReport] = []
    for name in wb.sheetnames:
        if _norm_text(name) in SKIP_TABS:
            continue
        try:
            tab_rows, report = parse_plant_tab(
                wb[name], name, month, fallback_date, mis_map)
            rows.extend(tab_rows)
            reports.append(report)
        except Exception as exc:  # robustness: one weird tab must not crash
            reports.append(TabReport(name, extract_plant_id(name), 0, 0, 0, 0,
                                     "error", f"{type(exc).__name__}: {exc}"))
    wb.close()
    return rows, reports


def ingest(input_dir: Path, out_dir: Path) -> pd.DataFrame:
    """Parse every .xlsx in input_dir, write consolidated parquet + csv."""
    files = sorted(p for p in input_dir.glob("*.xlsx") if not p.name.startswith("~$"))
    if not files:
        raise SystemExit(f"No .xlsx files found in {input_dir}/")

    all_rows: list[ModuleRow] = []
    print(f"Ingesting {len(files)} file(s) from {input_dir}/\n")
    for path in files:
        rows, reports = parse_workbook(path)
        all_rows.extend(rows)
        _print_file_report(path, rows, reports)

    df = pd.DataFrame(asdict(r) for r in all_rows)
    df = _finalise_types(df)

    out_dir.mkdir(parents=True, exist_ok=True)
    parquet_path = out_dir / "consolidated.parquet"
    csv_path = out_dir / "consolidated.csv"
    df.to_parquet(parquet_path, index=False)
    df.to_csv(csv_path, index=False)

    print(f"\nWrote {len(df):,} rows -> {parquet_path}")
    print(f"Wrote {len(df):,} rows -> {csv_path}")
    return df


def _finalise_types(df: pd.DataFrame) -> pd.DataFrame:
    """Enforce the documented dtypes; keep nullable ints for age/module."""
    if df.empty:
        return df
    df["report_date"] = pd.to_datetime(df["report_date"], errors="coerce")
    df["install_date"] = pd.to_datetime(df["install_date"], errors="coerce")
    df["module_no"] = df["module_no"].astype("Int64")
    df["age_months"] = df["age_months"].astype("Int64")
    df["stage"] = df["stage"].astype("Int64")
    df["flow_lph"] = pd.to_numeric(df["flow_lph"], errors="coerce")
    df["conductivity"] = pd.to_numeric(df["conductivity"], errors="coerce")
    df["bypassed"] = df["bypassed"].astype(bool)
    return df


# --------------------------------------------------------------------------- #
# Parse report printing
# --------------------------------------------------------------------------- #

def _print_file_report(path: Path, rows: list[ModuleRow],
                       reports: list[TabReport]) -> None:
    ok = [r for r in reports if r.status == "ok"]
    empty = [r for r in reports if r.status == "empty"]
    errors = [r for r in reports if r.status == "error"]
    modules = sum(r.modules for r in reports)
    bypassed = sum(r.bypassed for r in reports)
    skipped = sum(r.skipped_rows for r in reports)

    print(f"  {path.name}")
    print(f"    plants parsed : {len(ok)}/{len(reports)}"
          f"   modules: {modules:,}   bypassed: {bypassed}   skipped rows: {skipped}")
    if empty:
        print(f"    empty tabs ({len(empty)}): "
              + ", ".join(f"{r.plant_name!r}" for r in empty))
    if errors:
        print(f"    !! COULD NOT PARSE ({len(errors)}):")
        for r in errors:
            print(f"       - {r.plant_name!r}: {r.message}")
    print()


# --------------------------------------------------------------------------- #
# Public loader used by the dashboard
# --------------------------------------------------------------------------- #

def load_consolidated(out_dir: Path) -> pd.DataFrame:
    """Load the consolidated parquet (preferred) or csv; empty df if neither."""
    parquet_path = out_dir / "consolidated.parquet"
    csv_path = out_dir / "consolidated.csv"
    if parquet_path.exists():
        return pd.read_parquet(parquet_path)
    if csv_path.exists():
        df = pd.read_csv(csv_path, parse_dates=["report_date", "install_date"])
        return _finalise_types(df)
    return pd.DataFrame()


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #

def main(argv: Optional[list[str]] = None) -> int:
    ap = argparse.ArgumentParser(description="Ingest IMR workbooks into a tidy dataset.")
    ap.add_argument("--input", default="input", help="folder of monthly .xlsx files")
    ap.add_argument("--out", default="data", help="output folder for parquet/csv")
    args = ap.parse_args(argv)

    df = ingest(Path(args.input), Path(args.out))

    if not df.empty:
        print("\nSummary:")
        print(f"  months      : {sorted(df['month'].unique())}")
        print(f"  plants      : {df['plant_id'].nunique()}")
        print(f"  total rows  : {len(df):,}")
        print(f"  bypassed    : {int(df['bypassed'].sum()):,}")
        print(f"  w/ cond     : {int(df['conductivity'].notna().sum()):,}")
        print(f"  cond range  : {df['conductivity'].min():.0f}"
              f" - {df['conductivity'].max():.0f} us/cm")
    return 0


if __name__ == "__main__":
    sys.exit(main())
