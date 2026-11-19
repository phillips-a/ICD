"""Load the 'Weights Budget' sheet of the Vertigo ICD workbook into PostgreSQL.

Usage (from the uv project folder, next to .env):
    uv run python src\\database\\load_weights.py "Vertigo ICD.xlsx"
    uv run python src\\database\\load_weights.py "Vertigo ICD.xlsx" --dry-run

Requires: uv add openpyxl
Re-running replaces the table contents with the sheet's current values.
"""
import os
import sys

import openpyxl

SHEET = "Weights Budget"
FIRST_ROW = 3                      # row 1-2 are headers
STOP_AT = "Dry Mass"               # summary rows below this are derived, so skipped
# Parents whose mass already INCLUDES their '>' sub-items (the sheet's Dry Mass
# total skips those sub-items). Other '>' rows are added to the total separately.
ROLLUP_PARENTS = {"Aft Bay"}

SCHEMA = """
CREATE TABLE IF NOT EXISTS weight_budget (
    position               integer PRIMARY KEY,   -- row order down the rocket
    name                   text NOT NULL,
    is_sub_item            boolean NOT NULL,      -- had a '>' in the sheet
    rolls_up_into          integer REFERENCES weight_budget(position),
                                                  -- set if parent's mass already includes this row
    length_in              numeric(7,2),
    top_plane_distance_in  numeric(7,2),
    mass_lb                numeric(8,3),
    margin_lb              numeric(8,3)
);

-- Dry mass totals; skips rows already counted inside their parent.
CREATE OR REPLACE VIEW dry_mass_summary AS
SELECT SUM(mass_lb)                  AS dry_mass_lb,
       SUM(margin_lb)                AS margin_lb,
       SUM(mass_lb) + SUM(margin_lb) AS dry_mass_with_margin_lb
FROM weight_budget
WHERE rolls_up_into IS NULL;
"""


def num(v):
    """Numbers stay numbers; '-', blanks and text become None."""
    return float(v) if isinstance(v, (int, float)) else None


def parse(path):
    # data_only=True reads Excel's saved formula results (e.g. Top Plane Distance).
    ws = openpyxl.load_workbook(path, data_only=True)[SHEET]
    rows, parent = [], None            # parent = (position, name) of last top-level row
    for pos, row in enumerate(ws.iter_rows(min_row=FIRST_ROW, max_col=5, values_only=True), 1):
        raw = row[0]
        if not isinstance(raw, str) or raw.strip().startswith(STOP_AT):
            break
        name = raw.strip()
        is_sub = name.startswith(">")
        name = name.lstrip("> ").strip()
        rolls_up = parent[0] if is_sub and parent and parent[1] in ROLLUP_PARENTS else None
        if not is_sub:
            parent = (pos, name)
        rows.append((pos, name, is_sub, rolls_up, num(row[1]), num(row[2]), num(row[3]), num(row[4])))
    return rows


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    if not args:
        sys.exit(__doc__)
    rows = parse(args[0])
    print(f"Parsed {len(rows)} rows")
    for r in rows:
        print(r)
    if "--dry-run" in sys.argv:
        return

    import psycopg
    from dotenv import load_dotenv

    load_dotenv()
    with psycopg.connect(
        host=os.environ["PGHOST"],
        port=os.environ["PGPORT"],
        dbname=os.environ["PGDATABASE"],
        user=os.environ["PGUSER"],
        password=os.environ["PGPASSWORD"],
    ) as conn:                          # commits on success, rolls back on error
        with conn.cursor() as cur:
            cur.execute(SCHEMA)
            cur.execute("DELETE FROM weight_budget")
            cur.executemany(
                "INSERT INTO weight_budget VALUES (%s,%s,%s,%s,%s,%s,%s,%s)", rows)
            cur.execute("SELECT * FROM dry_mass_summary")
            print("dry_mass_summary:", cur.fetchone())
    print("Loaded into PostgreSQL.")


if __name__ == "__main__":
    main()