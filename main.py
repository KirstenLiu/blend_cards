import re
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from functools import lru_cache
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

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


SKIP_SHEETS = {"cards summary", "blend detail", "summary"}


@dataclass(frozen=True)
class CellRef:
    """A cell in a specific workbook + tab. Carries the full path so lookups never depend on the cwd."""
    path: Path
    sheet: str
    row: int
    col: int

    @property
    def cell(self) -> str:
        return f"{get_column_letter(self.col)}{self.row}"

    def __str__(self) -> str:
        return f"{self.path.name} | {self.sheet}!{self.cell}"


@lru_cache(maxsize=4)
def _load_workbook(path: Path) -> openpyxl.Workbook:
    # Full (non read-only) load so random cell access is fast; cached so the scan and the
    # lookups that follow share one load per file.
    return openpyxl.load_workbook(path, data_only=True)


def find_cells(path: Path, target_text: str) -> list[CellRef]:
    """Cells whose whole content is `target_text` (any case, surrounding spaces ignored), excluding SKIP_SHEETS."""
    target = target_text.strip().lower()
    wb = _load_workbook(path)
    return [
        CellRef(path, ws.title, cell.row, cell.column)
        for ws in wb.worksheets
        if ws.title.strip().lower() not in SKIP_SHEETS
        for row in ws.iter_rows()
        for cell in row
        if isinstance(cell.value, str) and cell.value.strip().lower() == target
    ]


def match_labels_to_blocks(anchors: list[CellRef], labels: list[CellRef]) -> dict[CellRef, CellRef | None]:
    """For each anchor (e.g. a 'Formula Code' cell), the first label cell below it in the same sheet + column,
    stopping at the next anchor so a block never borrows its neighbour's label. None if the block has no label.
    """
    matches: dict[CellRef, CellRef | None] = {}
    for anchor in anchors:
        next_anchor_row = min(
            (a.row for a in anchors if (a.sheet, a.col) == (anchor.sheet, anchor.col) and a.row > anchor.row),
            default=float("inf"),
        )
        matches[anchor] = min(
            (lbl for lbl in labels
             if (lbl.sheet, lbl.col) == (anchor.sheet, anchor.col) and anchor.row < lbl.row < next_anchor_row),
            key=lambda lbl: lbl.row,
            default=None,
        )
    return matches


def get_relative_value(ref: CellRef, x: int = 0, y: int = 0):
    """Value of the cell x columns to the right and y rows up from `ref`.

    Negative x goes left, negative y goes down.
    """
    target_row, target_col = ref.row - y, ref.col + x
    if target_row < 1 or target_col < 1:
        raise ValueError(f"Offset (x={x}, y={y}) from {ref} goes off the sheet: row {target_row}, col {target_col}")
    return _load_workbook(ref.path)[ref.sheet].cell(row=target_row, column=target_col).value


@dataclass
class RawMaterial:
    raw_material_id: str
    lbs: float | None = None
    pct_of_total: float | None = None


@dataclass
class FormulaBlock:
    """One 'Formula Code' block on a blend card.

    The same formula code can appear more than once on a date (e.g. WAG75 twice on 2026-10-01),
    so blocks are kept in a list per date; `ref` tells duplicates apart. Raw material IDs are
    distinct within a block, so they're keyed by ID.
    """
    day: date
    formula_code: str
    ref: CellRef
    formula_lbs: float | None = None
    raw_materials: dict[str, RawMaterial] = field(default_factory=dict)


BlendCards = dict[date, list[FormulaBlock]]


def _is_label(value, text: str) -> bool:
    return isinstance(value, str) and value.strip().lower() == text.lower()


def read_raw_materials(rm_sku_ref: CellRef | None) -> dict[str, RawMaterial]:
    """Raw materials listed under an 'RM SKU' header (x=0, y=-1, -2, ...) until the 'Total' row.

    Columns right of the ID: x=2 is LBS, x=3 is %.
    """
    if rm_sku_ref is None:
        return {}
    max_row = _load_workbook(rm_sku_ref.path)[rm_sku_ref.sheet].max_row
    raw_materials: dict[str, RawMaterial] = {}
    for y in range(-1, rm_sku_ref.row - max_row - 1, -1):
        rm_id = get_relative_value(rm_sku_ref, x=0, y=y)
        if _is_label(rm_id, "Total"):
            return raw_materials
        if _is_label(rm_id, "Formula Code"):
            break  # ran into the next block without seeing 'Total'
        if rm_id is None:
            continue
        rm_id = str(rm_id).strip()
        if rm_id in raw_materials:
            print(f"WARNING: duplicate raw material {rm_id} under {rm_sku_ref}")
        raw_materials[rm_id] = RawMaterial(
            raw_material_id=rm_id,
            lbs=get_relative_value(rm_sku_ref, x=2, y=y),
            pct_of_total=get_relative_value(rm_sku_ref, x=3, y=y),
        )
    print(f"WARNING: no 'Total' row found under {rm_sku_ref}")
    return raw_materials


def load_blend_cards(folder: Path) -> BlendCards:
    """Formula blocks per date, for every date that has a blend card file."""
    cards: BlendCards = {}
    for day, path in daily_files(folder).items():
        if path is None:
            continue
        code_refs = find_cells(path, "Formula Code")
        lbs_refs = match_labels_to_blocks(code_refs, find_cells(path, "Blended LBS"))
        rm_sku_refs = match_labels_to_blocks(code_refs, find_cells(path, "RM SKU"))
        cards[day] = [
            FormulaBlock(
                day=day,
                formula_code=get_relative_value(code_ref, x=1, y=0),
                ref=code_ref,
                formula_lbs=get_relative_value(lbs_refs[code_ref], x=1, y=0) if lbs_refs[code_ref] else None,
                raw_materials=read_raw_materials(rm_sku_refs[code_ref]),
            )
            for code_ref in code_refs
        ]
    return cards


def to_rows(cards: BlendCards) -> list[dict]:
    """Flatten to one row per (date, formula block, raw material) -- ready for pd.DataFrame(rows)."""
    return [
        {
            "Date": block.day,
            "Formula Code": block.formula_code,
            "Formula Lbs": block.formula_lbs,
            "Raw Material ID": rm.raw_material_id,
            "Raw Material Lbs": rm.lbs,
            "Raw Material % of Total": rm.pct_of_total,
            "Source": str(block.ref),
        }
        for blocks in cards.values()
        for block in blocks
        for rm in block.raw_materials.values()
    ]


# aiming for Date, Formula Code, Formula Lbs, Raw Material ID, Raw Material Lbs, Raw material % of total
if __name__ == "__main__":
    cards = load_blend_cards(FOLDER)

    for day, path in daily_files(FOLDER).items():
        if path is None:
            print(day, "MISSING - no blend card file for this date\n")
            continue
        blocks = cards[day]
        for block in blocks:
            print(block.ref, "->", [day, block.formula_code, block.formula_lbs])
            total = 0
            for rm in block.raw_materials.values():
                total = total + rm.lbs
            for rm in block.raw_materials.values():
                rm.pct_of_total = rm.lbs/total*100
                print("    ", [rm.raw_material_id, rm.lbs, rm.pct_of_total])
        print(f"{len(blocks)} formula code for {day}\n")

    rows = to_rows(cards)
    print(f"Total: {sum(len(blocks) for blocks in cards.values())} formula blocks, {len(rows)} raw material rows")



