import re
from datetime import date, datetime, timedelta
from pathlib import Path

import openpyxl

FOLDER = Path(r"C:\Users\KirstenLiu\OneDrive - HV Randall Foods LLC\Documents\python\blend_cards\OneDriveSnap_2026-10-08\Blend Cards")

# "20260924 Blend Cards v3.xlsx" -> date=2026-09-24, version=3
# "20261005 Blend Cards.xlsx"    -> date=2026-10-05, version=0 (no v# -> the only file for that date)
DATE_RE = re.compile(r"^(?P<date>\d{8})")
VERSION_RE = re.compile(r"v\s*(?P<ver>\d+)\s*$", re.IGNORECASE)


def latest_versions(folder: Path) -> dict[date, Path]:
    """Newest-version blend card file for each date found in the folder."""
    latest: dict[date, tuple[int, Path]] = {}
    for f in folder.glob("*.xlsx"):
        if f.name.startswith("~$"):  # skip Excel lock files
            continue
        m = DATE_RE.match(f.stem)
        if not m:
            print(f"Skipping (no yyyymmdd date in name): {f.name}")
            continue
        d = datetime.strptime(m.group("date"), "%Y%m%d").date()
        v = VERSION_RE.search(f.stem)
        ver = int(v.group("ver")) if v else 0
        if d not in latest or ver > latest[d][0]:
            latest[d] = (ver, f)
    return {d: path for d, (_, path) in sorted(latest.items())}


def daily_files(folder: Path) -> dict[date, Path | None]:
    """Every calendar day from the first to the last file date; None where no file exists."""
    latest = latest_versions(folder)
    if not latest:
        return {}
    start, end = min(latest), max(latest)
    return {
        start + timedelta(days=i): latest.get(start + timedelta(days=i))
        for i in range((end - start).days + 1)
    }


SKIP_SHEETS = {"cards summary", "blend detail"}
TARGET_TEXT = "formula code"


def find_formula_code_cells(path: Path) -> list[dict]:
    """Locations of cells whose whole content is 'Formula Code' (any case), excluding SKIP_SHEETS."""
    locations = []
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            if ws.title.strip().lower() in SKIP_SHEETS:
                continue
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.strip().lower() == TARGET_TEXT:
                        locations.append({
                            "file": path.name,
                            "sheet": ws.title,
                            "cell": cell.coordinate,
                            "row": cell.row,
                            "col": cell.column,
                        })
    finally:
        wb.close()
    return locations


# aiming for Date, Formula Code, Formula Lbs, Raw Material ID, Raw Material Lbs, Raw material % of total
if __name__ == "__main__":
    formula_code_cells = []
    for date, path in daily_files(FOLDER).items():
        if path is None:
            print(date, "MISSING - no blend card file for this date")
            continue
        found = find_formula_code_cells(path)
        for loc in found:
            loc["date"] = date
        formula_code_cells.extend(found)
        print(date, path.name, f"-> {len(found)} 'Formula Code' cells")

    print(f"\nTotal: {len(formula_code_cells)}")
    for loc in formula_code_cells:
        print(loc["date"], loc["file"], loc["sheet"], loc["cell"])

