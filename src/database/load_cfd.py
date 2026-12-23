"""Load the 'Manifold+Pintle CFD Results' sheet 

Usage (from the uv project folder, next to .env):
    uv run python src\\database\\load_cfd.py "Vertigo ICD.xlsx"
    uv run python src\\database\\load_cfd.py "Vertigo ICD.xlsx" --dry-run
"""
import os, re, sys
try: import openpyxl
except ImportError: sys.exit("ERROR: openpyxl is not installed. Run:  uv add openpyxl")

# Creates 3 tables: cfd_parameters, manifold_slots, manifold_probes and 1 view: manifold_slot_summary.
DEFAULT_SHEET, TOL, FLOW_UNIT = "Manifold+Pintle CFD Results", 1e-6, "kg/s"
ENV = {"host": "PGHOST", "port": "PGPORT", "dbname": "PGDATABASE", "user": "PGUSER", "password": "PGPASSWORD"}
NAMES = {"flux": "average mass flux", "pos": "relative position", "flow": "mass flow rate"}
HEADS = {"slot": "slot #", "probe": "probe #", "vel": "velocity", "flux": "avg. mass flux", "pos": "rel. position"}  # table headers (start of text)
SCHEMA = """
CREATE TABLE IF NOT EXISTS cfd_parameters (
    position    integer PRIMARY KEY,
    section     text NOT NULL,
    result_date text,
    parameter   text NOT NULL,
    value       double precision,
    unit        text,
    UNIQUE (section, parameter)
);
CREATE TABLE IF NOT EXISTS manifold_slots (
    slot                  integer PRIMARY KEY,
    avg_mass_flux_kg_s_m2 double precision,
    rel_position          text,
    mass_flow_rate_kg_s   double precision
);
CREATE TABLE IF NOT EXISTS manifold_probes (
    slot        integer REFERENCES manifold_slots (slot),
    probe       integer,
    velocity_m_s double precision,
    PRIMARY KEY (slot, probe)
);
CREATE OR REPLACE VIEW manifold_slot_summary AS
SELECT s.slot, s.rel_position, s.avg_mass_flux_kg_s_m2, s.mass_flow_rate_kg_s,
       AVG(p.velocity_m_s) AS mean_velocity_m_s, MIN(p.velocity_m_s) AS min_velocity_m_s, MAX(p.velocity_m_s) AS max_velocity_m_s
FROM manifold_slots s LEFT JOIN manifold_probes p USING (slot)
GROUP BY s.slot, s.rel_position, s.avg_mass_flux_kg_s_m2, s.mass_flow_rate_kg_s;
"""


def fail(msg): sys.exit(f"ERROR: {msg}")


def sample(items, k=3): return ", ".join(items[:k]) + (f" and {len(items) - k} more" if len(items) > k else "")


def split_unit(s):  # 'Statepoint temp (K)' -> ('Statepoint temp', 'K'); copes with 'Viscosity (kg/(m*s)' (missing bracket)
    s = s.strip()
    if not s.endswith(")") or "(" not in s: return s, None
    name, unit = s.split("(", 1)
    if unit.count(")") > unit.count("("): unit = unit[:-1]
    return name.strip(), unit.strip() or None


def split_title(t):  # 'Manifold Results 6/30/26' -> ('Manifold Results', '6/30/26')
    m = re.match(r"^(.*?)\s*(\d{1,2}/\d{1,2}/\d{2,4})\s*$", str(t).strip())
    return (m[1], m[2]) if m else (str(t).strip(), None)


def open_sheets(path, sheet):  # values sheet (saved formula results) + formulas sheet
    try: vals, forms = (openpyxl.load_workbook(path, data_only=d) for d in (True, False))
    except FileNotFoundError: fail(f"file not found: {path}  (check the name, quotes around names with spaces, and the folder)")
    except Exception as e: fail(f"can't read '{path}' as an Excel .xlsx workbook ({type(e).__name__}: {e}). Is it a real .xlsx file?")
    if sheet not in vals.sheetnames: fail(f"no sheet named '{sheet}'. Sheets found: {', '.join(vals.sheetnames)}  (pick one with --sheet \"name\")")
    return vals[sheet], forms[sheet]


def parse(ws, wf):  # -> (params, slots, probes, errors, warnings)
    errs, bad, stale, warns, flags = [], [], [], [], {"ref": [], "ext": []}
    merged = {(g.min_row, g.min_col): (g.max_col, ws.cell(g.min_row, g.min_col).value) for g in ws.merged_cells.ranges}

    def read(r, c, label):  # number cell -> float / None; problems are collected and reported together
        v, f = ws.cell(r, c).value, wf.cell(r, c).value
        formula = isinstance(f, str) and f.startswith("=")
        if formula and "#REF!" in f: flags["ref"].append(label)
        elif formula and re.search(r"\[\d+\]", f): flags["ext"].append(label)
        if v is None:
            if formula: stale.append(label)
            return None
        if isinstance(v, (int, float)) and not isinstance(v, bool): return float(v)
        bad.append(f"{label} = '{v}'"); return None

    hdr = next(((r, c) for r in range(1, ws.max_row + 1) for c in range(1, ws.max_column + 1) if str(ws.cell(r, c).value or "").strip().lower().startswith(HEADS["slot"])), None)
    if not hdr: return [], {}, [], ["no slot table found (looking for a header starting with 'Slot #')"], []
    hr, sc = hdr
    cols = {k: next((c for c in range(1, ws.max_column + 1) if str(ws.cell(hr, c).value or "").strip().lower().startswith(p)), None) for k, p in HEADS.items()}
    if (gone := [HEADS[k] for k, c in cols.items() if c is None]): return [], {}, [], [f"slot table is missing column(s): {', '.join(gone)}"], []
    lc = max(cols.values()) + 1  # label/value/unit pairs sit just right of the table

    def title_over(col, row):  # nearest merged title above `row` that spans `col`
        return next((merged[(r, c)][1] for r in range(row - 1, 0, -1) for c in range(1, col + 1) if (r, c) in merged and merged[(r, c)][0] >= col), None)

    params, sec, date, seen_head = [], "Parameters", None, False
    for r in range(1, ws.max_row + 1):  # block 1: names in column A, values in column B
        a, b = ws.cell(r, 1).value, ws.cell(r, 2).value
        if a is None or not str(a).strip():
            if b is not None: errs.append(f"row {r}: has a value ('{b}') but no name in column A")
            continue
        if (r, 1) in merged: sec, date = split_title(a); continue
        if str(a).strip().lower() == "property": seen_head = True; continue
        name, unit = split_unit(str(a)); params.append([sec, date, name, read(r, 2, f"{name} (row {r})"), unit])
    if not seen_head: errs.append("no 'Property' / 'Value' header row found in columns A:B")
    t = title_over(sc, hr); tsec, tdate = split_title(t) if t else ("Slot data", None)
    unit_bad, slots, probes, seen, ended = [], {}, [], set(), False
    for r in range(hr, ws.max_row + 1):  # starts ON the header row: the first label (Slot Area) sits beside it
        lab, sl = ws.cell(r, lc).value, ws.cell(r, cols["slot"]).value
        if isinstance(lab, str) and lab.strip() and not lab.lower().startswith("mass flow rate"):  # block 3: label / value / unit
            n = lab.strip().rstrip(":").strip(); u = ws.cell(r, lc + 2).value
            params.append([tsec, tdate, n, read(r, lc + 1, f"{n} (row {r})"), str(u).strip() if u else None])
        if r == hr: continue
        if sl is None:
            if ws.cell(r, cols["probe"]).value is not None: errs.append(f"row {r}: has a probe number but no slot")
            ended = True; continue
        if ended: errs.append(f"row {r}: slot table continues after a blank row; the table must have no gaps"); break
        pr = ws.cell(r, cols["probe"]).value
        if not all(isinstance(x, (int, float)) and not isinstance(x, bool) and x == int(x) for x in (sl, pr)): errs.append(f"row {r}: slot and probe must be whole numbers (got slot '{sl}', probe '{pr}')"); continue
        sl, pr = int(sl), int(pr)
        if (sl, pr) in seen: errs.append(f"row {r}: slot {sl} probe {pr} appears twice")
        seen.add((sl, pr)); probes.append([sl, pr, read(r, cols["vel"], f"velocity slot {sl} probe {pr}")])
        flux, pos = read(r, cols["flux"], f"avg. mass flux slot {sl}"), ws.cell(r, cols["pos"]).value
        flow = read(r, lc + 1, f"mass flow rate slot {sl}") if str(lab or "").lower().startswith("mass flow rate") else None
        if str(lab or "").lower().startswith("mass flow rate") and (u := ws.cell(r, lc + 2).value) and str(u).strip() != FLOW_UNIT: unit_bad.append(f"row {r}: '{u}'")
        d = slots.setdefault(sl, {"flux": None, "pos": None, "flow": None})
        for k, v in (("flux", flux), ("pos", str(pos).strip() if pos is not None else None), ("flow", flow)):
            if v is None: continue
            if d[k] is not None: errs.append(f"row {r}: slot {sl} has its {NAMES[k]} given more than once (it belongs on the slot's first row only)")
            d[k] = v
    if bad: errs.append(f"{len(bad)} cell(s) are not numbers ({sample(bad)})")
    if stale: errs.append(f"{len(stale)} formula cell(s) have no saved result ({sample(stale)}): open the workbook in Excel, save it, and run again")
    if unit_bad: errs.append(f"mass flow rate unit is not {FLOW_UNIT} ({sample(unit_bad)}); values would be stored in the wrong unit")
    if dup := sorted({(p[0], p[2]) for p in params if [(q[0], q[2]) for q in params].count((p[0], p[2])) > 1}): errs.append(f"duplicate parameter name(s): {sample([f'{s} / {n}' for s, n in dup])}")
    if not params: errs.append("no property / value rows were found")
    if not slots: errs.append("no slot rows were found under the 'Slot #' header")
    if errs: return params, slots, probes, errs, warns
    if (nv := [f"slot {s} probe {p}" for s, p, v in probes if v is None]): warns.append(f"{len(nv)} probe velocity cell(s) are blank and will be stored empty ({sample(nv)})")
    if (nf := [str(s) for s, d in slots.items() if d["flux"] is None or d["flow"] is None]): warns.append(f"slot(s) {', '.join(nf)} have no average mass flux or no mass flow rate")
    if (nn := [f"{p[0]} / {p[2]}" for p in params if p[3] is None]): warns.append(f"{len(nn)} parameter(s) have no value yet ({sample(nn)})")
    for k, msg in (("ref", "formula(s) are '#REF!' (broken reference) but still hold an old value, which will be loaded"), ("ext", "value(s) come from an external workbook link")): flags[k] and warns.append(f"{len(flags[k])} {msg} ({sample(flags[k])})")
    area = next((p[3] for p in params if p[0] == tsec and p[2].lower().startswith("slot area")), None)
    if area and (off := [str(s) for s, d in slots.items() if d["flux"] is not None and d["flow"] is not None and abs(d["flux"] * area - d["flow"]) > 1e-4 * abs(d["flow"])]): warns.append(f"slot(s) {', '.join(off)}: mass flow rate is not average mass flux x slot area (a formula may have been overwritten)")
    fl, fx = [d["flow"] for d in slots.values() if d["flow"] is not None], [d["flux"] for d in slots.values() if d["flux"] is not None]
    checks = {"total mdot": sum(fl) if fl else None, "avg mass flux": sum(fx) / len(fx) if fx else None, "max": max(fx, default=None), "min": min(fx, default=None)}  # sheet's own summary vs the slots read
    for label, got in checks.items():
        want = next((p[3] for p in params if p[0] == tsec and p[2].lower() == label), None)
        if want is None or got is None: warns.append(f"couldn't cross-check '{label}': not found beside the slot table"); continue
        if abs(got - want) > TOL * max(abs(want), 1): errs.append(f"the slots read give {label} = {round(got, 6)} but the sheet's own summary says {round(want, 6)}: rows may be missing, changed or outside the sheet's formula range")
    return params, slots, probes, errs, warns


def load(params, slots, probes):
    import psycopg
    from dotenv import load_dotenv
    load_dotenv()
    if missing := [v for v in ENV.values() if v not in os.environ]: fail(f"missing from .env: {', '.join(missing)}")
    try:
        with psycopg.connect(**{k: os.environ[v] for k, v in ENV.items()}) as conn, conn.cursor() as cur:
            cur.execute(SCHEMA)
            for t in ("manifold_probes", "manifold_slots", "cfd_parameters"): cur.execute(f"DELETE FROM {t}")  # refilled below
            cur.executemany("INSERT INTO cfd_parameters VALUES (%s, %s, %s, %s, %s, %s)", [(i, *p[:2], p[2], p[3], p[4]) for i, p in enumerate(params, 1)])
            cur.executemany("INSERT INTO manifold_slots VALUES (%s, %s, %s, %s)", [(s, d["flux"], d["pos"], d["flow"]) for s, d in sorted(slots.items())])
            cur.executemany("INSERT INTO manifold_probes VALUES (%s, %s, %s)", probes)
    except psycopg.OperationalError as e: fail(f"can't connect to PostgreSQL - is the server running, and are the .env values right? Nothing was saved.\n{str(e).strip()}")
    except psycopg.Error as e: fail(f"database error, nothing was saved: {str(e).strip()}")


# Warnings: 
# - parameters with no value yet 
# - blank velocities, slots with no flux or flow rate 
# - a slot's flow rate not equal to its flux times the slot area
# - '#REF!' formulas still holding an old value, external links.
def main():
    a, sheet = sys.argv[1:], DEFAULT_SHEET
    if "--sheet" in a: i = a.index("--sheet"); sheet = a[i + 1] if i + 1 < len(a) else fail("--sheet needs a sheet name"); del a[i:i + 2]
    args = [x for x in a if not x.startswith("--")]
    if not args: sys.exit(__doc__)
    params, slots, probes, errs, warns = parse(*open_sheets(args[0], sheet))
    sections = {}
    for p in params: sections[p[0]] = sections.get(p[0], 0) + 1
    print(f"Parsed {len(params)} parameters ({', '.join(f'{n} in {s}' for s, n in sections.items())}), {len(slots)} slots, {len(probes)} probe readings")
    [print("WARNING:", w) for w in warns]
    if errs: sys.exit("\n".join(f"ERROR: {e}" for e in errs) + "\nNothing was loaded. Fix the workbook and run again.")
    if "--dry-run" not in a: load(params, slots, probes); print("Loaded into PostgreSQL tables cfd_parameters, manifold_slots, manifold_probes (+ view manifold_slot_summary).")


if __name__ == "__main__":
    main()
