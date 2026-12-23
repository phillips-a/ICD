"""Load the 'Weights Budget' sheet into SQL

Usage (from the uv project folder, next to .env):
    uv run python src\\database\\load_weights.py "Vertigo ICD.xlsx"
    uv run python src\\database\\load_weights.py "Vertigo ICD.xlsx" --dry-run

Requires openpyxl **must install** 
Re-running replaces the table contents with the sheet's current values.
"""
import os, sys
try: import openpyxl
except ImportError: sys.exit("ERROR: openpyxl is not installed. Run:  uv add openpyxl")

SHEET = "Weights Budget"
FIRST_ROW = 3                      # row 1-2 are headers
STOP_AT = "Dry Mass"               # summary rows below this are derived, so skipped
TOL = 0.005
NEAR = 0.05

COLS = ("length", "top plane distance", "mass", "margin")
ENV = {"host": "PGHOST", "port": "PGPORT", "dbname": "PGDATABASE", "user": "PGUSER", "password": "PGPASSWORD"}


#SEE CONFLUENCE FOR OTHER FORMATTING DETAILS ** that are not addressed here**
SCHEMA = """
CREATE TABLE IF NOT EXISTS weight_budget (
    position               integer PRIMARY KEY,    -- row order down the rocket
    name                   text    NOT NULL,
    rolls_up_into          integer REFERENCES weight_budget(position),
                                                   -- set if the parent's mass already includes this row
    length_in              numeric(7,2),
    top_plane_distance_in  numeric(7,2),
    mass_lb                numeric(8,3),
    margin_lb              numeric(8,3)
);

ALTER TABLE weight_budget DROP COLUMN IF EXISTS is_sub_item;

-- Dry mass totals; skips rows already counted inside their parent.
CREATE OR REPLACE VIEW dry_mass_summary AS
SELECT SUM(mass_lb)                  AS dry_mass_lb,
       SUM(margin_lb)                AS margin_lb,
       SUM(mass_lb) + SUM(margin_lb) AS dry_mass_with_margin_lb
FROM weight_budget
WHERE rolls_up_into IS NULL;

-- Overall length: the lowest edge of any section.
CREATE OR REPLACE VIEW length_summary AS
SELECT MAX(top_plane_distance_in + length_in)                   AS length_in,
       ROUND(MAX(top_plane_distance_in + length_in) / 12.0, 2) AS length_ft
FROM weight_budget;
"""

def fail(msg): sys.exit(f"ERROR: {msg}")


def num(v):  # numbers stay numbers; '-', blanks and text become None (empty)
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None

# Open the workbook twice and return the 'Weights Budget' sheet from each copy:
#   data_only=True  -> cells hold the results Excel last saved for each formula (105.55)
#   data_only=False -> cells hold the formulas themselves ("=SUM(D3:D8)")
# Comparing the two lets the parser spot a formula whose saved result is empty.
# Stops with a plain-English error if the file or the sheet can't be found.
def open_sheets(path):  # values sheet (saved formula results) + formulas sheet
    try: vals, forms = (openpyxl.load_workbook(path, data_only=d) for d in (True, False))
    except FileNotFoundError: fail(f"file not found: {path}  (check the name, quotes around names with spaces, and the folder)")
    except Exception as e: fail(f"can't read '{path}' as an Excel .xlsx workbook ({type(e).__name__}: {e}). Is it a real .xlsx file?")
    if SHEET not in vals.sheetnames: fail(f"no sheet named '{SHEET}'. Sheets found: {', '.join(vals.sheetnames)}")
    
    return vals[SHEET], forms[SHEET]

# No plain text or negative numbers are allowed in data columns 
def cell_problem(n, name, col, v):  # one cell's problem as text, or None if fine
    if isinstance(v, str) and v.strip() not in ("", "-"): return f"row {n} ({name}): {col} is text '{v}' (expected a number, '-' or blank)"
    if isinstance(v, (int, float)) and v < 0: return f"row {n} ({name}): {col} is negative ({v})"

# Groups sub-items ('>") under the parent row above them
# Returns groups
# A note on rollups: a '>' does not automatically mean it is a roll-up; only of the total mass is a sum of its parts
# In the db, the value of rolls_up_into is set to the parent row's position if the parent mass is a sum of its '>' rows' masses. Otherwise, it is None and the '>' rows are treated as separate additions.
def mark_rollups(rows):  # rows are [pos, name, is_sub, rolls_up_into, length, top, mass, margin]
    groups, parent = {}, None
    for r in rows:
        if not r[2]: parent = r
        elif parent: groups.setdefault(parent[0], (parent, []))[1].append(r)

    for p, kids in groups.values():
        total = sum(k[6] or 0 for k in kids)
        if p[6] is not None and total and abs(p[6] - total) < TOL:
            for k in kids: k[3] = p[0]

    return groups

# Confirm the roll-up groupings made by mark_rollups. Returns (errors, warnings).
# Warnings (load continues): a parent with '>' rows but no mass of its own; a rolled-up parent whose
#   margin isn't the sum of its '>' rows' margins; a parent whose mass is within 5% of, but not equal to,
#   its '>' rows total (typo proofing).
# Errors (load stops): the dry mass computed from the roll-ups (mass, and mass + margin) doesn't match
#   the sheet's own 'Dry Mass' row. Rows inside a parent are skipped when computing it.
# '>' rows are NOT required to add up to their parent; if they don't, they are considered as separate additions.
def check_rollups(rows, groups, totals):  # -> (errors, warnings)

    errs, warns = [], []

    for p, kids in groups.values():
        total, kmargin, rolled = sum(k[6] or 0 for k in kids), sum(k[7] or 0 for k in kids), kids[0][3] is not None
        if p[6] is None: warns.append(f"'{p[1]}' has '>' rows but no mass of its own, so they are counted as separate additions")
        elif rolled and abs((p[7] or 0) - kmargin) > TOL: warns.append(f"'{p[1]}' rolls up its '>' rows by mass, but its margin ({p[7]}) is not their margin total ({round(kmargin, 3)})")
        elif not rolled and total and abs(p[6] - total) <= NEAR * p[6]: warns.append(f"'{p[1]}' mass ({p[6]}) is close to, but not equal to, its '>' rows total ({round(total, 3)}) - typo? They are counted as separate additions")

    if totals and None not in totals:
        mass, margin = (sum(r[i] or 0 for r in rows if r[3] is None) for i in (6, 7))
        for label, got, want in (("mass", mass, totals[0]), ("mass + margin", mass + margin, totals[1])):
            if abs(got - want) > 0.01: errs.append(f"computed dry {label} is {round(got, 3)} but the sheet's '{STOP_AT}' row says {round(want, 3)}: the roll-up detection disagrees with the sheet (check which '>' rows are inside their parent)")
    else: warns.append(f"couldn't read numbers from the '{STOP_AT}' row, so the roll-ups were not cross-checked")
    
    return errs, warns


def parse(ws, wf):  # -> (rows, groups, errors, warnings)
    rows, errs, warns, totals, parent, seen, stale = [], [], [], None, None, set(), []
    for n, r in enumerate(ws.iter_rows(min_row=FIRST_ROW, max_col=5, values_only=True), FIRST_ROW):
        if all(v is None for v in r): warns.append(f"row {n} is blank (skipped)"); continue
        if not isinstance(r[0], str): errs.append(f"row {n}: column A should be a name (text), found {r[0]!r}"); continue
        label = r[0].strip()
        if label.startswith(STOP_AT): totals = (num(r[3]), num(r[4])); break
        name, sub = label.lstrip("> ").strip(), label.startswith(">")
        if label.startswith(">>"): warns.append(f"row {n} ('{name}'): '>>' is treated as a single '>' level")
        if sub and parent is None: errs.append(f"row {n} ('{name}'): '>' row with no section above it")
        if name in seen: warns.append(f"row {n}: duplicate name '{name}'")
        seen.add(name)
        errs += [p for i, c in enumerate(COLS) if (p := cell_problem(n, name, c, r[i + 1]))]
        stale += [f"row {n} {c}" for i, c in enumerate(COLS) if r[i + 1] is None and str(wf.cell(n, i + 2).value).startswith("=")]
        rows.append([len(rows) + 1, name, sub, None, *map(num, r[1:5])])
        parent = parent if sub else rows[-1]
    else: return [], {}, [f"no row starting with '{STOP_AT}' was found, so the sheet doesn't look like the expected layout"], []
    if stale: errs.append(f"{len(stale)} formula cells have no saved result ({', '.join(stale[:3])}{'...' if len(stale) > 3 else ''}): open the workbook in Excel, save it, and run again")
    if not rows: errs.append("no data rows were found under the headers")
    groups = mark_rollups(rows)
    if not errs: e, w = check_rollups(rows, groups, totals); errs, warns = errs + e, warns + w
    return [tuple(r) for r in rows], groups, errs, warns


def load(rows):
    import psycopg
    from dotenv import load_dotenv
    load_dotenv()
    if missing := [v for v in ENV.values() if v not in os.environ]: fail(f"missing from .env: {', '.join(missing)}")
    try:
        with psycopg.connect(**{k: os.environ[v] for k, v in ENV.items()}) as conn, conn.cursor() as cur:
            cur.execute(SCHEMA); cur.execute("DELETE FROM weight_budget")
            cur.executemany( "INSERT INTO weight_budget (position, name, rolls_up_into, length_in, top_plane_distance_in, mass_lb, margin_lb)"
                "VALUES (%s,%s,%s,%s,%s,%s,%s)",
                [r[:2] + r[3:] for r in rows])
            print("dry_mass_summary:", cur.execute("SELECT * FROM dry_mass_summary").fetchone())
    except psycopg.OperationalError as e: fail(f"can't connect to PostgreSQL - is the server running, and are the .env values right? Nothing was saved.\n{str(e).strip()}")
    except psycopg.Error as e: fail(f"database error, nothing was saved: {str(e).strip()}")


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    if not args: sys.exit(__doc__)
    rows, groups, errs, warns = parse(*open_sheets(args[0]))
    print(f"Parsed {len(rows)} rows"); [print(r) for r in rows]
    for p, kids in ([] if errs else groups.values()): print(f"{'ROLLS UP ' if kids[0][3] else 'separate  '}{p[1]}: {', '.join(k[1] for k in kids)}")
    [print("WARNING:", w) for w in warns]
    if errs: sys.exit("\n".join(f"ERROR: {e}" for e in errs) + "\nNothing was loaded. Fix the workbook and run again.")
    if "--dry-run" not in sys.argv: load(rows); print("Loaded into PostgreSQL.")


if __name__ == "__main__":
    main()