"""Load the engine simulation sheet ('3.5 MR - 1800 lbf - 6.5s')

Usage (from the uv project folder, next to .env):
    uv run python src\\database\\load_engine_sim.py "Vertigo ICD.xlsx"
    uv run python src\\database\\load_engine_sim.py "Vertigo ICD.xlsx" --dry-run
"""
import os, re, sys
try: import openpyxl
except ImportError: sys.exit("ERROR: openpyxl is not installed. Run:  uv add openpyxl")

DEFAULT_SHEET, TABLE, TOL = "3.5 MR - 1800 lbf - 6.5s", "engine_sim", 1e-6
PSI, LB, G = 6894.76, 2.20462262, 9.81  # Pa per psi (the sheet's value), lb per kg, gravity used by the sheet's TWR
# View lines: (name, expression). first(x)/last(x) = first/last time step; avg/sum/max/min(x) = whole burn; x = column starting with that name.

# In the ICD, there is a chunk of data in the middle; this is that data
SUMMARY = [
    ("startup_thrust_n", "first(thrusts)"), ("avg_thrust_n", "avg(thrusts)"), ("total_impulse_ns", "sum(dl)"),
    ("initial_fuel_kg", "first(mass_fuels)"), ("initial_liquid_ox_kg", "first(mass_ox_liquids)"),
    ("initial_vapor_ox_kg", "first(mass_oxs) - first(mass_ox_liquids)"),
    ("prop_mass_kg", "first(mass_oxs) + first(mass_fuels)"), ("prop_mass_lb", f"(first(mass_oxs) + first(mass_fuels)) * {LB}"),
    ("max_chamber_psia", f"max(chamber_pressures) / {PSI}"), ("min_chamber_psia", f"min(chamber_pressures) / {PSI}"),
    ("max_nitrous_psia", f"max(ox_tank_pressures) / {PSI}"), ("min_nitrous_psia", f"min(ox_tank_pressures) / {PSI}"),
    ("max_fuel_psia", f"max(fuel_tank_pressures) / {PSI}"), ("min_fuel_psia", f"min(fuel_tank_pressures) / {PSI}"),
    ("avg_mr", "avg(mr)"), ("startup_mr", "first(mr)"), ("shutdown_mr", "last(mr)"),
    ("startup_fuel_stiffness", "first(fuel_stiffness)"), ("shutdown_fuel_stiffness", "last(fuel_stiffness)"),
    ("startup_ox_stiffness", "first(ox_stiffness)"), ("shutdown_ox_stiffness", "last(ox_stiffness)"),
    ("startup_chamber_temp_k", "first(chamber_temps)"), ("shutdown_chamber_temp_k", "last(chamber_temps)"),
    ("startup_mdot_kg_s", "first(ox_mdots) + first(core_fuel_mdots)"), ("shutdown_mdot_kg_s", "last(ox_mdots) + last(core_fuel_mdots)")]
TOTALS = f"""CREATE VIEW engine_sim_totals AS
SELECT d.dry_mass_with_margin_lb AS dry_mass_lb, s.prop_mass_lb, d.dry_mass_with_margin_lb + s.prop_mass_lb AS total_mass_lb,
       (d.dry_mass_with_margin_lb + s.prop_mass_lb) / {LB} AS total_mass_kg,
       s.startup_thrust_n / ((d.dry_mass_with_margin_lb + s.prop_mass_lb) / {LB} * {G}) AS startup_twr
FROM engine_sim_summary s, dry_mass_summary d"""
ENV = {"host": "PGHOST", "port": "PGPORT", "dbname": "PGDATABASE", "user": "PGUSER", "password": "PGPASSWORD"}


def fail(msg): sys.exit(f"ERROR: {msg}")


def sample(items, k=3): return ", ".join(items[:k]) + (f" and {len(items) - k} more" if len(items) > k else "")

# There is no set schema for this sheet because of the way the Excel is; it is easier to just follow the exact data format of the sheet.
# Slug the column headers to make them valid SQL column names. Lowercase, replace non-alphanumeric with _, and prefix with c_ if it starts with a number.
def slug(h):  # 'ox_tank_pressures (Pa)' -> 'ox_tank_pressures_pa'
    s = re.sub(r"[^0-9a-z]+", "_", h.lower()).strip("_")
    return s if s and not s[0].isdigit() else f"c_{s}"


def open_sheets(path, sheet):  # values sheet (saved formula results) + formulas sheet
    try: vals, forms = (openpyxl.load_workbook(path, data_only=d) for d in (True, False))
    except FileNotFoundError: fail(f"file not found: {path}  (check the name, quotes around names with spaces, and the folder)")
    except Exception as e: fail(f"can't read '{path}' as an Excel .xlsx workbook ({type(e).__name__}: {e}). Is it a real .xlsx file?")
    if sheet not in vals.sheetnames: fail(f"no sheet named '{sheet}'. Sheets found: {', '.join(vals.sheetnames)}  (pick one with --sheet \"name\")")
    return vals[sheet], forms[sheet]


def find_label(ws, ncols, start):  # the number beside a label such as 'Average Thrust (N)', right of the table
    for row in ws.iter_rows(min_col=ncols + 1):
        for c in row:
            if isinstance(c.value, str) and c.value.strip().lower().startswith(start):
                v = ws.cell(c.row, c.column + 1).value
                return v if isinstance(v, (int, float)) else None

# Warnings: blank cells, uneven time steps, summary values that couldn't be found for the cross-check, view lines skipped because a column they need is missing.
def cross_check(ws, cols, rows):  # compare the loaded data with the sheet's own summary numbers -> (errors, warnings)
    errs, warns = [], []
    for label, prefix, fn in (("average thrust", "thrust", lambda xs: sum(xs) / len(xs)), ("total impulse", "dl", sum)):
        want, i = find_label(ws, len(cols), label), next((i for i, c in enumerate(cols) if c.startswith(prefix)), None)
        if want is None or i is None: warns.append(f"couldn't cross-check {label}: its label beside the table or the '{prefix}...' column was not found"); continue
        got = fn([r[i + 1] for r in rows if r[i + 1] is not None])
        if abs(got - want) > TOL * max(abs(want), 1): errs.append(f"the loaded data gives {label} {round(got, 3)} but the sheet's own summary says {round(want, 3)}: rows may be missing or changed")
    return errs, warns


def read_table(ws, wf):  # -> (columns, rows, errors, warnings)
    heads = []
    for c in range(1, ws.max_column + 1):  # the table's headers run right from A1 to the first blank header
        h = ws.cell(1, c).value
        if h is None or not str(h).strip(): break
        heads.append(str(h).strip())
    cols = [slug(h) for h in heads]
    if not heads or not heads[0].lower().startswith("time"): return [], [], [f"A1 should be the time column header (starting with 'time'), found {heads[:1] or None}"], []
    if dups := sorted({c for c in cols if cols.count(c) > 1}): return [], [], [f"duplicate column names after cleaning the headers: {', '.join(dups)}"], []
    rows, bad, stale, blanks, shape, gap = [], [], [], [], [], None
    pairs = zip(ws.iter_rows(min_row=2, max_col=len(cols), values_only=True), wf.iter_rows(min_row=2, max_col=len(cols), values_only=True))
    for n, (r, fr) in enumerate(pairs, 2):
        if r[0] is None:  # a blank time ends the table; anything after it is a gap
            if any(v is not None for v in r[1:]): shape.append(f"row {n}: has values but no time in column A")
            gap = gap or n; continue
        if gap: shape.append(f"row {n}: data continues after a blank row ({gap}); the table must have no gaps"); break
        for k, (v, f) in enumerate(zip(r, fr)):
            if isinstance(v, (int, float)) and not isinstance(v, bool): continue
            if v is None: (stale if isinstance(f, str) and f.startswith("=") else blanks).append((n, cols[k]))
            else: bad.append(f"row {n} {cols[k]}: '{v}'")
        rows.append((len(rows), *[v if isinstance(v, (int, float)) and not isinstance(v, bool) else None for v in r]))
    errs, warns, last = shape, [], len(rows) + 1
    if bad: errs.append(f"{len(bad)} cell(s) are not numbers ({sample(bad)})")
    if stale: errs.append(f"{len(stale)} formula cell(s) have no saved result ({sample([f'row {n} {c}' for n, c in stale])}): open the workbook in Excel, save it, and run again")
    if not rows: errs.append("no data rows were found under the headers")
    if errs: return cols, rows, errs, warns
    t = [r[1] for r in rows]
    if (k := next((i for i in range(1, len(t)) if t[i] <= t[i - 1]), None)) is not None: errs.append(f"row {k + 2}: time {t[k]} is not after the previous time {t[k - 1]}; times must strictly increase")
    steps = sorted(t[i] - t[i - 1] for i in range(1, len(t))); med = steps[len(steps) // 2] if steps else 0
    if not errs and med and (odd := [i for i in range(1, len(t)) if abs(t[i] - t[i - 1] - med) > 0.01 * med]): warns.append(f"uneven time steps (usual step {round(med, 6)} s), e.g. at row {odd[0] + 2} (t={t[odd[0]]})")
    if mid := [(n, c) for n, c in blanks if n != last]: warns.append(f"{len(mid)} blank cell(s) will be stored empty ({sample([f'row {n} {c}' for n, c in mid])})")
    e, w = cross_check(ws, cols, rows)
    return cols, rows, errs + e, warns + w


def build_views(cols):  # -> (engine_sim_summary SQL or None, warnings); each line finds its columns by name start, so renamed units still work
    def col(p): return next((c for c in cols if c == p or c.startswith(p + "_")), None)
    agg, lines, skipped = {"first": "(SELECT {c} FROM " + TABLE + " ORDER BY step LIMIT 1)", "last": "(SELECT {c} FROM " + TABLE + " ORDER BY step DESC LIMIT 1)"}, [], []
    for name, expr in SUMMARY:
        names = re.findall(r"\w+\((\w+)\)", expr)
        if (gone := [n for n in names if not col(n)]): skipped.append(f"{name} (needs {', '.join(gone)})"); continue
        sql = re.sub(r"(\w+)\((\w+)\)", lambda m: (agg.get(m[1]) or m[1] + "({c})").format(c=f'"{col(m[2])}"'), expr)
        lines.append(f"{sql} AS {name}")
    warns = [f"view engine_sim_summary skips {len(skipped)} value(s) because columns are missing: {sample(skipped)}"] if skipped else []
    return (f"CREATE VIEW engine_sim_summary AS SELECT {', '.join(lines)} FROM {TABLE}" if lines else None), warns

# This is where the schema declaration is built and data is loaded
def load(cols, rows, summary):
    import psycopg
    from dotenv import load_dotenv
    load_dotenv()
    if missing := [v for v in ENV.values() if v not in os.environ]: fail(f"missing from .env: {', '.join(missing)}")
    ddl = f"CREATE TABLE {TABLE} (step integer PRIMARY KEY, " + ", ".join(f'"{c}" double precision' + (" NOT NULL" if i == 0 else "") for i, c in enumerate(cols)) + ")"
    try:
        with psycopg.connect(**{k: os.environ[v] for k, v in ENV.items()}) as conn, conn.cursor() as cur:
            for v in ("engine_sim_totals", "engine_sim_summary"): cur.execute(f"DROP VIEW IF EXISTS {v}")
            cur.execute(f"DROP TABLE IF EXISTS {TABLE}"); cur.execute(ddl)  # rebuilt each run so it always matches the sheet's headers
            cur.executemany(f"INSERT INTO {TABLE} VALUES ({', '.join(['%s'] * (len(cols) + 1))})", rows)
            if not summary: return "none (no matching columns)"
            cur.execute(summary); cur.execute("SELECT to_regclass('dry_mass_summary')")
            if cur.fetchone()[0] is None: return "engine_sim_summary (engine_sim_totals skipped: load the weights sheet first)"
            cur.execute(TOTALS); return "engine_sim_summary, engine_sim_totals"
    except psycopg.OperationalError as e: fail(f"can't connect to PostgreSQL - is the server running, and are the .env values right? Nothing was saved.\n{str(e).strip()}")
    except psycopg.Error as e: fail(f"database error, nothing was saved (if it says other objects depend on {TABLE}, drop your own views on it first): {str(e).strip()}")


def main():
    a, sheet = sys.argv[1:], DEFAULT_SHEET
    if "--sheet" in a: i = a.index("--sheet"); sheet = a[i + 1] if i + 1 < len(a) else fail("--sheet needs a sheet name"); del a[i:i + 2]
    args = [x for x in a if not x.startswith("--")]
    if not args: sys.exit(__doc__)
    ws, wf = open_sheets(args[0], sheet)
    cols, rows, errs, warns = read_table(ws, wf)
    summary, vwarns = build_views(cols) if not errs else (None, [])
    warns += vwarns
    print(f"Parsed {len(rows)} rows x {len(cols)} columns from '{sheet}'" + (f", time {rows[0][1]} to {rows[-1][1]} s" if rows else ""))
    if cols: print("Columns:", ", ".join(cols))
    [print("WARNING:", w) for w in warns]
    if errs: sys.exit("\n".join(f"ERROR: {e}" for e in errs) + "\nNothing was loaded. Fix the workbook and run again.")
    if "--dry-run" not in a: made = load(cols, rows, summary); print(f"Loaded into PostgreSQL table {TABLE}; views created: {made}.")


if __name__ == "__main__":
    main()