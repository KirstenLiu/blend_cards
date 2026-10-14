import re
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from functools import lru_cache
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

import logging

import tomllib
import snowflake.connector

import io, os
from urllib.parse import quote

import msal, requests
from dotenv import load_dotenv

load_dotenv(Path(__file__).parent / ".env")
env = os.environ

# Where the Excel output and log file go; the container points this at a mounted volume.
DATA_DIR = Path(env.get("DATA_DIR", Path(__file__).parent))
DATA_DIR.mkdir(parents=True, exist_ok=True)
SNOWFLAKE_CONFIG = Path(env.get("SNOWFLAKE_CONFIG", Path(__file__).parent / "config.toml"))

console = logging.StreamHandler()  # INFO and up to stdout, so `docker logs` shows each run
console.setLevel(logging.INFO)
logging.basicConfig(
    level=logging.DEBUG, # Capture INFO, WARNING, ERROR, and CRITICAL
    format='%(asctime)s - %(levelname)s - %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S',
    handlers=[
        logging.FileHandler(DATA_DIR / "blend_cards.log", mode="w"),  # full DEBUG log, overwritten each run
        console,
    ],
)


def sharepoint_login() -> msal.ConfidentialClientApplication:
    """App-only (client credentials) login with the Azure app registration in .env."""
    return msal.ConfidentialClientApplication(
        client_id=env["AZURE_CLIENT_ID"],
        client_credential=env["AZURE_CLIENT_SECRET"],
        authority=f'{env["AZURE_AUTHORITY_HOST"].rstrip("/")}/{env["AZURE_TENANT_ID"]}',
    )


def get_token(app: msal.ConfidentialClientApplication, scope: str = env.get("MS_GRAPH_SCOPES", "")) -> str:
    result = app.acquire_token_for_client(scopes=[scope])   # msal caches it until it expires
    if "access_token" not in result:
        raise RuntimeError(f'{result.get("error")}: {result.get("error_description")}')
    return result["access_token"]


GRAPH = env.get("MS_GRAPH_ENDPOINT", "https://graph.microsoft.com/v1.0").rstrip("/")


@dataclass(frozen=True)
class SharePointFolder:
    """A folder in a SharePoint document library, read through Microsoft Graph."""
    drive_id: str
    folder: str                                                      # path inside the library, e.g. "Formulation/Blend Cards"
    app: msal.ConfidentialClientApplication = field(compare=False, repr=False)

    def get(self, url: str) -> requests.Response:
        # Token fetched per request: msal returns the cached one and renews it when it expires.
        r = requests.get(url, headers={"Authorization": f"Bearer {get_token(self.app)}"}, timeout=60)
        r.raise_for_status()
        return r

    def list_xlsx(self) -> list[str]:
        """Names of the .xlsx files in the folder (follows paging)."""
        url = f'{GRAPH}/drives/{self.drive_id}/root:/{quote(self.folder)}:/children?$select=name,file'
        names = []
        while url:
            page = self.get(url).json()
            names += [f["name"] for f in page["value"] if "file" in f and f["name"].lower().endswith(".xlsx")]
            url = page.get("@odata.nextLink")
        return names

    def download(self, name: str) -> io.BytesIO:
        return io.BytesIO(self.get(f'{GRAPH}/drives/{self.drive_id}/root:/{quote(f"{self.folder}/{name}")}:/content').content)


def connect_sharepoint(folder: str = env.get("SHAREPOINT_FOLDER_PATH", "")) -> SharePointFolder:
    """Log in and resolve site -> document library -> folder from the SHAREPOINT_* settings in .env."""
    app = sharepoint_login()
    get_token(app)  # fail fast here if the login itself is wrong
    lookup = SharePointFolder(drive_id="", folder=folder, app=app)

    site = lookup.get(f'{GRAPH}/sites/{env["SHAREPOINT_DOMAIN_URL"]}:{env["SHAREPOINT_SITE_PATH"]}').json()
    drives = lookup.get(f'{GRAPH}/sites/{site["id"]}/drives').json()["value"]
    # The default library is "Documents" in Graph but "Shared Documents" in the browser URL.
    drive = next((d for d in drives if d["name"] in ("Documents", env.get("SHAREPOINT_LIBRARY"))), None)
    if drive is None:
        raise RuntimeError(f'Library {env.get("SHAREPOINT_LIBRARY")!r} not found; site has {[d["name"] for d in drives]}')
    logging.info("SharePoint: %s / %s / %s", site["displayName"], drive["name"], folder)
    return SharePointFolder(drive_id=drive["id"], folder=folder, app=app)


@dataclass(frozen=True)
class SharePointFile:
    """One blend card file in a SharePointFolder. Hashable, so it can key caches and CellRefs like a Path did."""
    source: SharePointFolder
    name: str

    @property
    def stem(self) -> str:
        return Path(self.name).stem

    def open(self) -> io.BytesIO:
        return self.source.download(self.name)


# "20260924 Blend Cards v3.xlsx" -> date=2026-09-24, version=3
# "20261005 Blend Cards.xlsx"    -> date=2026-10-05, version=0 (no v# -> the only file for that date)
DATE_RE = re.compile(r"^(?P<date>\d{8})")
VERSION_RE = re.compile(r"v\s*(?P<ver>\d+)\s*$", re.IGNORECASE)


def latest_versions(folder: SharePointFolder) -> dict[date, SharePointFile]:
    """Newest-version blend card file for each date found in the folder."""
    latest: dict[date, tuple[int, SharePointFile]] = {}
    for name in folder.list_xlsx():
        f = SharePointFile(folder, name)
        if f.name.startswith("~$"):  # skip Excel lock files
            continue
        m = DATE_RE.match(f.stem)
        if not m:
            logging.warning(f"Skipping (no yyyymmdd date in name): {f.name}")
            continue
        d = datetime.strptime(m.group("date"), "%Y%m%d").date()
        v = VERSION_RE.search(f.stem)
        ver = int(v.group("ver")) if v else 0
        if d not in latest or ver > latest[d][0]:
            latest[d] = (ver, f)
    return {d: path for d, (_, path) in sorted(latest.items())}


def daily_files(folder: SharePointFolder) -> dict[date, SharePointFile | None]:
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
    """A cell in a specific workbook + tab. Carries its file so lookups never depend on a current folder."""
    path: SharePointFile
    sheet: str
    row: int
    col: int

    @property
    def cell(self) -> str:
        return f"{get_column_letter(self.col)}{self.row}"

    def __str__(self) -> str:
        return f"{self.path.name} | {self.sheet}!{self.cell}"


@lru_cache(maxsize=4)
def _load_workbook(path: SharePointFile) -> openpyxl.Workbook:
    # Full (non read-only) load so random cell access is fast; cached so the scan and the
    # lookups that follow share one download + load per file.
    return openpyxl.load_workbook(path.open(), data_only=True)


def find_cells(path: SharePointFile, target_text: str) -> list[CellRef]:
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
            logging.warning(f"WARNING: duplicate raw material {rm_id} under {rm_sku_ref}")
        raw_materials[rm_id] = RawMaterial(
            raw_material_id=rm_id,
            lbs=get_relative_value(rm_sku_ref, x=2, y=y),
            pct_of_total=get_relative_value(rm_sku_ref, x=3, y=y),
        )
    logging.warning(f"WARNING: no 'Total' row found under {rm_sku_ref}")
    return raw_materials


def load_blend_cards(folder: SharePointFolder) -> BlendCards:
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
                raw_materials=fill_pct_of_total(read_raw_materials(rm_sku_refs[code_ref])),
            )
            for code_ref in code_refs
        ]
    return cards


def fill_pct_of_total(raw_materials: dict[str, RawMaterial]) -> dict[str, RawMaterial]:
    """Set each raw material's share of the block's total lbs, as 0-100. Left as 0 when the total is 0."""
    total = sum(rm.lbs or 0 for rm in raw_materials.values())
    for rm in raw_materials.values():
        rm.pct_of_total = (rm.lbs or 0) / total * 100 if total else 0
    return raw_materials


# Excel header -> Snowflake column name. Single source of truth for column order in both outputs.
COLUMNS = {
    "Date": "DATE",
    "Formula Code": "FORMULA_CODE",
    "Formula Lbs": "FORMULA_LBS",
    "Raw Material ID": "RAW_MATERIAL_ID",
    "Raw Material Lbs": "RAW_MATERIAL_LBS",
    "Raw material % of total": "RAW_MATERIAL_PCT_OF_TOTAL",
    "Sheet": "SHEET",
}
# The Excel output keeps the six requested headers; Sheet is only needed to make the Snowflake key unique.
EXCEL_HEADERS = [h for h in COLUMNS if h != "Sheet"]
OUTPUT_PATH = DATA_DIR / "blend_cards_all.xlsx"


def to_rows(cards: BlendCards) -> list[dict]:
    """Flatten to one row per (date, formula block, raw material), keyed by the Excel headers in COLUMNS."""
    return [
        {
            "Date": block.day,
            "Formula Code": block.formula_code,
            "Formula Lbs": block.formula_lbs,
            "Raw Material ID": rm.raw_material_id,
            "Raw Material Lbs": rm.lbs,
            "Raw material % of total": rm.pct_of_total,
            "Sheet": block.ref.sheet,
        }
        for blocks in cards.values()
        for block in blocks
        for rm in block.raw_materials.values()
    ]


def to_dataframe(cards: BlendCards) -> pd.DataFrame:
    """All cards as one typed DataFrame with the Excel headers, in COLUMNS order."""
    df = pd.DataFrame(to_rows(cards), columns=list(COLUMNS))
    return df.astype({
        "Date": "datetime64[ns]",
        "Formula Code": "string",
        "Formula Lbs": "float64",
        "Raw Material ID": "string",
        "Raw Material Lbs": "float64",
        "Raw material % of total": "float64",
        "Sheet": "string",
    })


def write_excel(df: pd.DataFrame, path: Path = OUTPUT_PATH, sheet_name: str = "Blend Cards") -> Path:
    """Write df as a formatted Excel table. If `path` is locked (open in Excel), write a timestamped copy instead."""
    try:
        return _write_excel(df, path, sheet_name)
    except PermissionError:
        fallback = path.with_stem(f"{path.stem}_{datetime.now():%Y%m%d_%H%M%S}")
        logging.warning("%s is locked (probably open in Excel); writing %s instead", path, fallback)
        return _write_excel(df, fallback, sheet_name)


def _write_excel(df: pd.DataFrame, path: Path, sheet_name: str) -> Path:
    df = df[EXCEL_HEADERS]
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
        ws = writer.sheets[sheet_name]
        ws.add_table(Table(
            displayName="BlendCards",
            ref=f"A1:{get_column_letter(len(df.columns))}{max(len(df) + 1, 2)}",
            tableStyleInfo=TableStyleInfo(name="TableStyleMedium2", showRowStripes=True),
        ))
        ws.freeze_panes = "A2"
        for col_idx, header in enumerate(df.columns, start=1):
            letter = get_column_letter(col_idx)
            ws.column_dimensions[letter].width = max(len(header), 12) + 2
            number_format = {"Date": "yyyy-mm-dd", "Raw material % of total": "0.00"}.get(header, "#,##0.0")
            if header in ("Formula Code", "Raw Material ID"):
                continue
            for (cell,) in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
                cell.number_format = number_format
    return path


def to_snowflake_frame(df: pd.DataFrame) -> pd.DataFrame:
    """Same data with Snowflake-safe UPPER_SNAKE column names and a plain DATE column."""
    out = df.rename(columns=COLUMNS)
    out["DATE"] = out["DATE"].dt.date
    return out


SNOWFLAKE_TABLE = "KIRSTEN_RANDALLFOODS_COM_BLEND_CARDS_ALL"
# A row is identified by these columns; an incoming row whose key already exists in the table is skipped.
SNOWFLAKE_KEY = ["DATE", "FORMULA_CODE", "RAW_MATERIAL_ID", "SHEET"]
DATA_COLUMNS = list(COLUMNS.values())


def connect_snowflake(config_path: Path = SNOWFLAKE_CONFIG,
                      connection_name: str | None = None,
                      schema: str | None = None) -> snowflake.connector.SnowflakeConnection:
    """Open a connection using a [connections.<name>] section of config.toml (default_connection_name if not given),
    then USE SCHEMA so unqualified table names resolve.

    `schema` is "DATABASE.SCHEMA"; defaults to the connection's database + schema from config.toml.
    Snowflake silently leaves the session without a schema when the configured one is missing or not
    granted to the role, so USE SCHEMA is run explicitly to fail loudly with the real reason instead.
    """
    with open(config_path, "rb") as config_f:
        config = tomllib.load(config_f)
    name = connection_name or config.get("default_connection_name", "myconnection")
    params = config["connections"][name]
    schema = schema or f'{params["database"]}.{params["schema"]}'

    conn = snowflake.connector.connect(**params)
    try:
        conn.cursor().execute(f"USE SCHEMA {schema}")
    except snowflake.connector.errors.ProgrammingError:
        conn.close()
        logging.error("USE SCHEMA %s failed for role %s", schema, params.get("role"))
        raise
    logging.info("Connected to Snowflake as %s, using schema %s", params.get("role"), schema)
    return conn


def create_blend_cards_table(conn, table: str = SNOWFLAKE_TABLE) -> None:
    """Create the table if it doesn't exist. ROW_ID gives each stored row a number to point at in warnings."""
    conn.cursor().execute(f"""
        CREATE TABLE IF NOT EXISTS {table} (
            ROW_ID                    NUMBER AUTOINCREMENT START 1 INCREMENT 1 ORDER,
            DATE                      DATE    NOT NULL,
            FORMULA_CODE              VARCHAR NOT NULL,
            FORMULA_LBS               FLOAT,
            RAW_MATERIAL_ID           VARCHAR NOT NULL,
            RAW_MATERIAL_LBS          FLOAT,
            RAW_MATERIAL_PCT_OF_TOTAL FLOAT,
            SHEET                     VARCHAR NOT NULL,
            LOADED_AT                 TIMESTAMP_NTZ DEFAULT CURRENT_TIMESTAMP(),
            CONSTRAINT PK_BLEND_CARDS PRIMARY KEY ({", ".join(SNOWFLAKE_KEY)})  -- not enforced by Snowflake; see upload_blend_cards
        )
    """)


def _key(row: dict) -> tuple:
    return tuple(row[col] for col in SNOWFLAKE_KEY)


def _fetch_existing(conn, table: str, start: date, end: date) -> dict[tuple, dict]:
    """Existing rows in [start, end], keyed by SNOWFLAKE_KEY."""
    cur = conn.cursor(snowflake.connector.DictCursor)
    cur.execute(
        f"SELECT ROW_ID, {', '.join(DATA_COLUMNS)} FROM {table} WHERE DATE BETWEEN %s AND %s",
        (start, end),
    )
    return {_key(row): row for row in cur.fetchall()}


def upload_blend_cards(df: pd.DataFrame, conn, table: str = SNOWFLAKE_TABLE) -> int:
    """Insert df's rows into `table` (creating it if needed), skipping keys that already exist.

    Each skipped row is logged as a warning with the existing ROW_ID, the table path, the existing row and the new row.
    Returns the number of rows inserted.
    """
    sf = to_snowflake_frame(df)
    dupes_in_batch = sf[sf.duplicated(SNOWFLAKE_KEY, keep=False)]
    if not dupes_in_batch.empty:
        raise ValueError(f"Rows share a {SNOWFLAKE_KEY} key within this upload:\n{dupes_in_batch.to_string()}")
    if sf.empty:
        return 0

    # NaN -> None so the connector sends SQL NULL.
    new_rows = sf.astype(object).where(sf.notna(), None).to_dict("records")

    create_blend_cards_table(conn, table)
    existing = _fetch_existing(conn, table, min(r["DATE"] for r in new_rows), max(r["DATE"] for r in new_rows))

    to_insert = []
    for row in new_rows:
        match = existing.get(_key(row))
        if match is None:
            to_insert.append(row)
            continue
        logging.warning(
            "Skipped duplicate key %s: already in %s at ROW_ID=%s. existing=%s new=%s",
            dict(zip(SNOWFLAKE_KEY, _key(row))), table, match["ROW_ID"],
            {col: match[col] for col in DATA_COLUMNS}, row,
        )

    if to_insert:
        conn.cursor().executemany(
            f"INSERT INTO {table} ({', '.join(DATA_COLUMNS)}) "
            f"VALUES ({', '.join(f'%({col})s' for col in DATA_COLUMNS)})",
            to_insert,
        )
    logging.info("%s: inserted %s rows, skipped %s existing", table, len(to_insert), len(new_rows) - len(to_insert))
    return len(to_insert)


# aiming for Date, Formula Code, Formula Lbs, Raw Material ID, Raw Material Lbs, Raw material % of total
if __name__ == "__main__":
    folder = connect_sharepoint()
    cards = load_blend_cards(folder)

    for day, path in daily_files(folder).items():
        if path is None:
            logging.warning("%s MISSING - no blend card file for this date", day)
            continue
        logging.debug(f"{day}: {len(cards[day])} formula code")

    df = to_dataframe(cards)
    logging.info(
        "Total: %s formula blocks, %s raw material rows",
        sum(len(blocks) for blocks in cards.values()), len(df),
    )
    logging.debug(f"Wrote {write_excel(df)}")

    with connect_snowflake() as conn:
        upload_blend_cards(df, conn)
        logging.info(f"Wrote into {conn.database}.{conn.schema}.{SNOWFLAKE_TABLE}")





