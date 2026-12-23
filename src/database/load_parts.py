"""Load the 'Part Numbers' sheet into SQL

Usage (from the uv project folder, next to .env):
    uv run python src\\database\\load_parts.py "Vertigo ICD.xlsx"
    uv run python src\\database\\load_parts.py "Vertigo ICD.xlsx" --dry-run
 
Section / Sub-assembly / Part columns hold ONE name per row; each part belongs to the sub-assembly above
it, and each sub-assembly to the section above it. Blank rows are ignored.

"""
import os, re, sys
from collections import Counter
try: import openpyxl
except ImportError: sys.exit("ERROR: openpyxl is not installed. Run:  uv add openpyxl")

# Sections, sub assemblies, and parts are seperate tables under tables.
# To see the full sheet (like the Excel right now), use part_full in View
SHEET = "Part Numbers"
HEADERS = ("section", "sub-assembly", "part", "part number", "re", "cost", "weight", "manufa", "status")  # each header must START with this
TABLES = [  # (table, key column, columns)
    ("sections", "code", ("code", "name", "re")),
    ("subassemblies", "code", ("code", "section_code", "name", "re")),
    ("parts", "part_number", ("part_number", "subassembly_code", "name", "re", "cost", "weight_lbs", "manufacturer", "status")),
]
ENV = {"host": "PGHOST", "port": "PGPORT", "dbname": "PGDATABASE", "user": "PGUSER", "password": "PGPASSWORD"}
SCHEMA = """
CREATE TABLE IF NOT EXISTS sections (
    code  text PRIMARY KEY,                -- 100, 200, ..., D00
    name  text NOT NULL,
    re    text                             -- responsible engineer
);

CREATE TABLE IF NOT EXISTS subassemblies (
    code          text PRIMARY KEY,        -- 101, 102, ..., 300-000, D01
    section_code  text NOT NULL REFERENCES sections(code),
    name          text NOT NULL,
    re            text
);

CREATE TABLE IF NOT EXISTS parts (
    part_number       text PRIMARY KEY,    -- 101-001, BB38F-06N, 8109552, ...
    subassembly_code  text NOT NULL REFERENCES subassemblies(code),
    name              text NOT NULL,
    re                text,
    cost              numeric(10,2),
    weight_lbs        numeric(8,3),
    manufacturer      text,
    status            text
);

CREATE INDEX IF NOT EXISTS parts_subassembly_idx ON parts (subassembly_code);
CREATE INDEX IF NOT EXISTS subassemblies_section_idx ON subassemblies (section_code);

-- One row per part with its full hierarchy.
CREATE OR REPLACE VIEW parts_full AS
SELECT p.part_number, p.name AS part, s.name AS subassembly, sec.name AS section,
       COALESCE(p.re, s.re, sec.re) AS re,
       p.cost, p.weight_lbs, p.manufacturer, p.status
FROM parts p
JOIN subassemblies s   ON s.code   = p.subassembly_code
JOIN sections      sec ON sec.code = s.section_code;
"""

# Auto stop if error; such as negative numbers or invalid data types
def fail(msg): sys.exit(f"ERROR: {msg}")


def val(v):  # strip text; blanks and '-' become None (Null)
    v = v.strip() if isinstance(v, str) else v
    return None if v in ("", "-") else v


def code(v):  # codes are text, even when Excel stored 100 as a number
    v = val(v)
    return None if v is None else str(int(v) if isinstance(v, float) and v.is_integer() else v)


def num(v):
    v = val(v)
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None

# Make sure everything exists
def open_sheets(path):  # values sheet (saved formula results) + formulas sheet
    try: vals, forms = (openpyxl.load_workbook(path, data_only=d) for d in (True, False))
    except FileNotFoundError: fail(f"file not found: {path}  (check the name, quotes around names with spaces, and the folder)")
    except Exception as e: fail(f"can't read '{path}' as an Excel .xlsx workbook ({type(e).__name__}: {e}). Is it a real .xlsx file?")
    if SHEET not in vals.sheetnames: fail(f"no sheet named '{SHEET}'. Sheets found: {', '.join(vals.sheetnames)}")
    return vals[SHEET], forms[SHEET]


def cell_problem(n, name, col, v):  # one cell's problem as text, or None if fine
    if isinstance(v, str): return f"row {n} ({name}): {col} is text '{v}' (expected a number, '-' or blank)"
    if isinstance(v, (int, float)) and v < 0: return f"row {n} ({name}): {col} is negative ({v})"


def check_headers(ws):  # -> list of errors if the column headers aren't where the parser expects
    head = next(ws.iter_rows(min_row=1, max_row=1, max_col=len(HEADERS), values_only=True))
    bad = [f"column {chr(65 + i)} is {head[i]!r} (expected '{h}...')" for i, h in enumerate(HEADERS) if not str(head[i] or "").strip().lower().startswith(h)]
    return [f"row 1 headers don't match: {'; '.join(bad[:3])}{'; ...' if len(bad) > 3 else ''}. Columns must be, in order: {', '.join(HEADERS)} (were columns inserted or moved?)"] if bad else []


def parse(ws, wf):  # -> (sections, subassemblies, parts, errors, warnings)
    if errs := check_headers(ws): return [], [], [], errs, []
    secs, subs, parts, errs, warns, stale, at, own, orph, sec, sub = [], [], [], [], [], [], {}, {}, {}, None, None
    for n, r in enumerate(ws.iter_rows(min_row=2, max_col=9, values_only=True), 2):
        if all(val(v) is None for v in r): continue  # blank spacer row
        a, b, c, d, e, f, g, h, i = map(val, r)
        stale += [f"row {n} {HEADERS[k - 1]}" for k in (4, 6, 7) if r[k - 1] is None and str(wf.cell(n, k).value).startswith("=")]
        names = [x for x in (a, b, c) if x is not None]
        if not names and d is None and e is None and h is None and i is None:  # only cost/weight: a stray subtotal, so skip it
            warns.append(f"row {n}: cost/weight ({', '.join(str(round(v, 3)) for v in (f, g) if v is not None)}) with no name or number was ignored (looks like a subtotal)"); continue
        if len(names) != 1: errs.append(f"row {n}: " + ("has data but no Section, Sub-assembly or Part name" if not names else f"has more than one of Section / Sub-assembly / Part filled ({', '.join(map(str, names))}); use one row each")); continue
        kind, name, cd = ("section", a, code(d)) if a else ("sub-assembly", b, code(d)) if b else ("part", c, code(d))
        if cd is None: errs.append(f"row {n}: {kind} '{name}' has no number in column D"); continue
        if cd in at.setdefault(kind, {}): errs.append(f"row {n}: duplicate {kind} number '{cd}' (first used on row {at[kind][cd]}); numbers must be unique"); continue
        at[kind][cd] = n
        errs += [p for p in (cell_problem(n, name, "cost", f), cell_problem(n, name, "weight", g)) if p]
        if kind == "section": sec = cd; sub = None; secs.append((cd, name, e))
        elif kind == "sub-assembly" and sec is None: orph.setdefault(kind, []).append((n, name))
        elif kind == "sub-assembly": sub = cd; subs.append((cd, sec, name, e)); own[cd] = (n, name, num(f), num(g))
        elif sub is None: orph.setdefault(kind, []).append((n, name))
        else: parts.append((cd, sub, name, e, num(f), num(g), h, i))
    for kind, above in (("sub-assembly", "section"), ("part", "sub-assembly")):  # one message per kind, not one per row
        if o := orph.get(kind): errs.append(f"row {o[0][0]}: {len(o)} {kind}(s) have no {above} above them, starting with '{o[0][1]}' (check the {above.title()} column above that row)")
    if stale: errs.append(f"{len(stale)} formula cells have no saved result ({', '.join(stale[:3])}{'...' if len(stale) > 3 else ''}): open the workbook in Excel, save it, and run again")
    if not parts: errs.append("no parts were found")
    return secs, subs, parts, errs, warns + ([] if errs else check_conventions(secs, subs, parts, own))

# Warnings:
# - A row only has a cost or weight but no name or number will be ignored
# - numbers that don't follow the apparent numbering pattern 
#  - a sub-assembly's own cost/weight that doesn't match the total of its parts. (!!)
def check_conventions(secs, subs, parts, own):  # -> warnings only (these never stop the load)
    warns, seen = [], {}
    for b in subs:  # a sub-assembly number normally starts like its section's (101 under 100, D01 under D00)
        if b[1][:1] != b[0][:1]: warns.append(f"sub-assembly '{b[2]}' ({b[0]}) is under section {b[1]}: its number doesn't start like the section's")
    for p in parts:  # a part number like 101-004 normally starts with its sub-assembly's number
        m = re.fullmatch(r"(\w+)-(\d{3})", p[0])
        if m and m[1] != p[1].split("-")[0]: warns.append(f"part {p[0]} ('{p[2]}') is under sub-assembly {p[1]} but its number starts with {m[1]}: misfiled?")
        if (p[1], p[2]) in seen: warns.append(f"part '{p[2]}' appears twice under sub-assembly {p[1]} ({seen[(p[1], p[2])]} and {p[0]})")
        seen[(p[1], p[2])] = p[0]
    have_sub, have_part = {b[1] for b in subs}, {p[1] for p in parts}
    warns += [f"section '{s[1]}' ({s[0]}) has no sub-assemblies" for s in secs if s[0] not in have_sub]
    warns += [f"sub-assembly '{b[2]}' ({b[0]}) has no parts" for b in subs if b[0] not in have_part]
    for cd, (n, name, cost, wt) in own.items():  # a cost/weight typed on the sub-assembly row should equal its parts' total
        for label, mine, i in (("cost", cost, 4), ("weight", wt, 5)):
            total = sum(p[i] or 0 for p in parts if p[1] == cd)
            if mine is not None and abs(mine - total) > 0.01: warns.append(f"row {n} ('{name}'): {label} {mine} doesn't match its parts' total ({round(total, 3)}); only the parts' values are stored")
    return warns


def upsert(cur, table, key, cols, rows):
    sets = ", ".join(f"{c}=EXCLUDED.{c}" for c in cols if c != key)
    cur.executemany(f"INSERT INTO {table} ({', '.join(cols)}) VALUES ({', '.join(['%s'] * len(cols))}) "
                    f"ON CONFLICT ({key}) DO UPDATE SET {sets}", rows)


def load(data):
    import psycopg
    from dotenv import load_dotenv
    load_dotenv()
    if missing := [v for v in ENV.values() if v not in os.environ]: fail(f"missing from .env: {', '.join(missing)}")
    try:
        with psycopg.connect(**{k: os.environ[v] for k, v in ENV.items()}) as conn, conn.cursor() as cur:
            cur.execute(SCHEMA)
            for (t, k, cols), rows in zip(TABLES, data): upsert(cur, t, k, cols, rows)
    except psycopg.OperationalError as e: fail(f"can't connect to PostgreSQL - is the server running, and are the .env values right? Nothing was saved.\n{str(e).strip()}")
    except psycopg.Error as e: fail(f"database error, nothing was saved: {str(e).strip()}")


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    if not args: sys.exit(__doc__)
    secs, subs, parts, errs, warns = parse(*open_sheets(args[0]))
    print(f"Parsed {len(secs)} sections, {len(subs)} subassemblies, {len(parts)} parts")
    n = Counter(p[1] for p in parts)
    for s in ([] if errs else secs): print(f"  {s[1]}: " + ", ".join(f"{b[2]} ({n[b[0]]})" for b in subs if b[1] == s[0]))
    [print("WARNING:", w) for w in warns]
    if errs: sys.exit("\n".join(f"ERROR: {e}" for e in errs) + "\nNothing was loaded. Fix the workbook and run again.")
    if "--dry-run" not in sys.argv: load((secs, subs, parts)); print("Loaded into PostgreSQL.")


if __name__ == "__main__":
    main()