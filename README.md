# IMR Portfolio Dashboard

A local-first dashboard that consolidates the monthly **Individual Module
Report (IMR)** Excel workbooks for ~59 industrial RO plants into one tidy
dataset and lets leadership scan plant/module health at a glance.

It surfaces which membrane modules look bad (high permeate conductivity, low
flow, colour breakthrough, bypassed) using **simple, tunable rules** — not ML,
not predictive maintenance.

> **Important caveat shown throughout the UI:** these are effluent ROs. Permeate
> conductivity baselines are legitimately high (tens to thousands of µS/cm), and
> the source files contain **no feed temperature / pressure / TDS**, so values
> are trended and flagged **raw and un-normalised**. Treat everything as
> indicative, not as true salt-passage / normalised-flow.

---

## Quick start

```bash
# 1. (optional) create a virtualenv
python3 -m venv .venv && source .venv/bin/activate

# 2. install dependencies (Python 3.11+)
pip install -r requirements.txt

# 3. build the consolidated dataset from the workbooks in input/
python src/parser.py

# 4. launch the dashboard
streamlit run app.py
```

The dashboard opens in your browser, defaults to the **latest month**, and shows
all plants colour-coded on one screen.

---

## Adding next month's file (no code changes)

1. Drop the new monthly workbook (e.g. `03- IMR March - 2024 ...xlsx`) into
   `input/`.
2. Re-run ingestion:
   ```bash
   python src/parser.py
   ```
3. Refresh the dashboard. The new month appears in the **Month** selector and
   the **Trends** tab populates automatically (it activates once ≥2 months
   exist).

Re-running ingestion always rebuilds `data/consolidated.parquet` from *all*
files in `input/`, so it is safe and idempotent.

---

## Project layout

```
imr-dashboard/
  input/                    # drop monthly .xlsx files here
  data/consolidated.parquet # tidy long table (rebuilt on every ingest)
  data/consolidated.csv     # same data, human-readable
  src/parser.py             # Excel ingest -> tidy schema (defensive)
  src/health.py             # pure flagging logic + plant traffic light
  app.py                    # Streamlit dashboard
  config.yaml               # tunable thresholds
  requirements.txt
  README.md
```

---

## What the parser produces

One row per **(month, plant, stage, module)** with columns:

| column | meaning |
|---|---|
| `month` | report month from filename, e.g. `2024-01` |
| `report_date` | reading date parsed from each tab's header, else month fallback |
| `plant_id` | number in parentheses, else trailing number, else tab name |
| `plant_name` | full tab name (human label) |
| `zone`, `zm_name` | from the MIS roster (forward-filled), else inferred from name |
| `stage` | 1 / 2 / 3 |
| `module_no` | integer module number |
| `install_date`, `age_months` | install date and `report_date − install_date` |
| `flow_lph` | permeate flow (L/hr); null if bypassed |
| `conductivity` | permeate conductivity (µS/cm); null if bypassed or no column |
| `colour` | `C` (colour breakthrough = bad) / `NC` / null |
| `bypassed` | module isolated/offline |

The ingest prints a **parse report**: per file, plants parsed, total modules,
bypassed count, skipped rows, and **any tab it could not read** — so format
drift surfaces loudly instead of silently dropping data. One malformed tab never
aborts the run.

### Parser results on the two sample files

```
01- IMR January  - 2024 : 59/59 plants, 2,559 modules, 181 bypassed
02- IMR February - 2024 : 59/59 plants, 2,571 modules, 182 bypassed
Total: 5,130 rows · conductivity range 4 – 24,000 µS/cm (all legitimate)
```

---

## Flagging rules (`config.yaml`)

Because conductivity baselines are high and **plant-specific**, flagging is
**relative by default** — each module is compared to the median of its own stage
on its own plant for that month. All thresholds live in `config.yaml` and can
also be edited **live** in the dashboard's sidebar *Settings* panel.

- **High conductivity** — `> 2× the stage median` *and* in the worst 25% of the
  stage (optional absolute ceiling, off by default).
- **Low flow** — `< 60%` of the stage median flow.
- **Colour breakthrough** — `colour == 'C'` is always flagged.
- **Bypassed** — shown as offline / likely-failed.
- **Age watch** — modules older than `age_watch_months` get an informational
  badge.
- **Plant traffic light** — green / amber / red by share of modules flagged
  high-conductivity or low-flow (`amber_pct`, `red_pct`).

---

## Dashboard views

1. **Overview** – every plant in one sortable, colour-coded table.
2. **Heatmap** – a plant's modules as a grid coloured by conductivity (toggle to
   flow); bad modules light up red. Hover for full readings.
3. **Plant detail** – the raw tidy rows with flag columns, exportable.
4. **Replacement list** – flagged modules across the portfolio, worst-first;
   exports to Excel/CSV. This replaces the manual "Membrane Required" MIS column.
5. **Trends** – per-plant and per-module conductivity/flow over months
   (activates at ≥2 months), with the raw-readings caveat shown.
6. **Age** – age vs conductivity scatter across the portfolio.

Every view has month + zone + client filters and one-click CSV/Excel export.

---

## Implementation decisions where the PRD was ambiguous

- **`Mod No` header variant.** Three tabs use `Mod No` instead of `Mo no.`. The
  header detector matches the letters `mono`/`modno`, so both spellings work.
- **Stage-3 instrumentation columns.** Some 2-stage tabs (Aarti, Sajjan) carry
  pressure-instrument text (`PI - 121 -`, `bar`) starting at column O. Because
  the header at O is **not** a `Mo no.` cell, those are correctly treated as
  *not* a third stage and ignored.
- **Colour spellings.** `COLOUR` / `Non Colour` / `NC` / `C` are all normalised
  to `C` / `NC`.
- **Bypass spellings.** `By Pass` / `BY PASS` / `bypass` all detected
  (whitespace/case-insensitive).
- **Block end detection.** A stage block ends at a `TOTAL`/`AVERAGE` row or after
  two consecutive non-module rows — this tolerates the occasional single blank
  gap before a summary (e.g. Aarti 1959 stage I has 3 modules, a blank, then
  TOTAL).
- **Empty placeholder rows.** A module number with no install date and no
  readings (and not bypassed) is skipped and counted as a skipped row.
- **`age_months` when install > report date.** Treated as a data-entry error and
  left null rather than emitting a negative age.
- **Zone fallback.** The MIS roster is unreliable metadata and a few tabs use a
  plant id that doesn't match it (e.g. `UPL 1`). When MIS has no zone, the zone
  is inferred from the tab name (`Jhagadia` / `Panoli` / `Ankleshwar`).
- **Client grouping.** Derived as the leading word of the tab name (e.g.
  `Lupin`, `Sun`, `Aarti`) purely to power the client filter.
- **Time volume.** Parsed from the `Time for X ml` header (handles `500 ml`,
  `1000ml`, `2 ltr` → 2000 ml) for validation only; the pre-computed
  `Total flow` column is used as the primary flow metric, per the PRD.
- **Excel export engine.** Uses `openpyxl` (already required) rather than
  `xlsxwriter`.

---

## Non-goals (by design)

No ML, no anomaly detection, no LLM-in-the-loop, no normalised-flow / salt-passage
maths, no cloud uploads or external APIs. This is client plant data — everything
runs locally.
