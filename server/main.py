from __future__ import annotations

import hmac
import json
import os
import re
import sqlite3
import zipfile
from contextlib import asynccontextmanager, contextmanager
from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Any

from fastapi import FastAPI, File, Header, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

MAX_UPLOAD_BYTES = 25 * 1024 * 1024
MAX_WORKSHEET_ROWS = 50_000
MAX_WORKSHEET_COLUMNS = 200
FILENAME_DATE = re.compile(
    r"(?P<day>\d{1,2})(?P<month>Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)"
    r"(?P<year>\d{4})_(?P<time>\d{6})(?=\.xlsx$)",
    re.IGNORECASE,
)
MONTH_NUMBERS = {
    "jan": 1,
    "feb": 2,
    "mar": 3,
    "apr": 4,
    "may": 5,
    "jun": 6,
    "jul": 7,
    "aug": 8,
    "sep": 9,
    "oct": 10,
    "nov": 11,
    "dec": 12,
}


def database_path() -> Path:
    configured_path = os.environ.get("STOCKTAKE_DB_PATH")
    if not configured_path:
        raise RuntimeError("STOCKTAKE_DB_PATH must point to persistent storage.")
    return Path(configured_path)


def connect_database() -> sqlite3.Connection:
    path = database_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(path, timeout=30)
    connection.row_factory = sqlite3.Row
    return connection


@contextmanager
def database_connection():
    connection = connect_database()
    try:
        yield connection
        connection.commit()
    except BaseException:
        connection.rollback()
        raise
    finally:
        connection.close()


def initialize_database() -> None:
    with database_connection() as connection:
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS imported_tables (
                store TEXT NOT NULL,
                month TEXT NOT NULL,
                source_filename TEXT NOT NULL,
                uploaded_at TEXT NOT NULL,
                table_json TEXT NOT NULL,
                PRIMARY KEY (store, month)
            )
            """
        )


@asynccontextmanager
async def lifespan(_: FastAPI):
    initialize_database()
    yield


app = FastAPI(title="Stocktake Import API", lifespan=lifespan)

allowed_origins = [
    origin.strip()
    for origin in os.environ.get("STOCKTAKE_ALLOWED_ORIGINS", "*").split(",")
    if origin.strip()
]
app.add_middleware(
    CORSMiddleware,
    allow_origins=allowed_origins,
    allow_methods=["GET", "POST"],
    allow_headers=["Authorization", "Content-Type"],
)


def parse_month_from_filename(filename: str) -> str:
    basename = filename.replace("\\", "/").rsplit("/", 1)[-1]
    match = FILENAME_DATE.search(basename)
    if not match:
        raise ValueError(
            "Filename must end with a date and time such as "
            "RC_15Dec2026_150857.xlsx."
        )

    try:
        parsed_date = datetime(
            int(match.group("year")),
            MONTH_NUMBERS[match.group("month").casefold()],
            int(match.group("day")),
            int(match.group("time")[0:2]),
            int(match.group("time")[2:4]),
            int(match.group("time")[4:6]),
        )
    except ValueError as error:
        raise ValueError("Filename contains an invalid date or time.") from error
    except KeyError as error:
        raise ValueError("Filename contains an invalid month abbreviation.") from error
    return parsed_date.strftime("%Y-%m")


def json_cell_value(value: Any, *, is_barcode: bool = False) -> Any:
    if value is None:
        return ""
    if is_barcode:
        return str(value)
    if isinstance(value, datetime):
        return value.isoformat()
    if isinstance(value, float) and value.is_integer():
        return int(value)
    if isinstance(value, (str, int, float, bool)):
        return value
    return str(value)


def parse_workbook(contents: bytes, filename: str) -> dict[str, Any]:
    month = parse_month_from_filename(filename)
    try:
        workbook = load_workbook(
            BytesIO(contents),
            read_only=True,
            data_only=True,
            keep_links=False,
        )
    except (
        InvalidFileException,
        OSError,
        ValueError,
        zipfile.BadZipFile,
        KeyError,
        EOFError,
    ) as error:
        raise ValueError("The uploaded file is not a readable .xlsx workbook.") from error

    try:
        if not workbook.worksheets:
            raise ValueError("The workbook has no worksheets.")

        data_sheet = workbook.worksheets[0]
        if (
            (data_sheet.max_row or 0) > MAX_WORKSHEET_ROWS
            or (data_sheet.max_column or 0) > MAX_WORKSHEET_COLUMNS
        ):
            raise ValueError("The first worksheet exceeds the supported size.")

        header_cells = next(
            data_sheet.iter_rows(min_row=1, max_row=1, values_only=True),
            (),
        )
        headers = [str(value).strip() if value is not None else "" for value in header_cells]
        header_indexes = {
            header.casefold(): index
            for index, header in enumerate(headers)
            if header
        }
        required_headers = ("product", "barcode", "theory")
        if any(header not in header_indexes for header in required_headers):
            raise ValueError(
                "The first worksheet must contain Product, Barcode, and Theory columns."
            )

        criteria_sheet = next(
            (
                sheet
                for sheet in workbook.worksheets
                if sheet.title.casefold().startswith("criteria")
            ),
            None,
        )
        if criteria_sheet is None:
            raise ValueError("A Criteria worksheet is required.")
        store_value = criteria_sheet["B3"].value
        store = str(store_value).strip() if store_value is not None else ""
        if not store:
            raise ValueError("Criteria!B3 must contain the Store name.")

        rows: list[list[Any]] = [headers]
        product_index = header_indexes["product"]
        barcode_index = header_indexes["barcode"]
        product_count = 0
        for cells in data_sheet.iter_rows(min_row=2, values_only=True):
            if not any(value is not None for value in cells):
                rows.append([""] * len(headers))
                continue
            values = list(cells[: len(headers)])
            values.extend([""] * (len(headers) - len(values)))
            if values[product_index] is not None and str(values[product_index]).strip():
                product_count += 1
            rows.append(
                [
                    json_cell_value(value, is_barcode=index == barcode_index)
                    for index, value in enumerate(values)
                ]
            )
        if product_count == 0:
            raise ValueError("The first worksheet contains no product rows.")

        return {
            "store": store,
            "month": month,
            "rows": rows,
        }
    finally:
        workbook.close()


def require_upload_token(authorization: str | None) -> None:
    expected_token = os.environ.get("STOCKTAKE_UPLOAD_TOKEN")
    if not expected_token:
        raise HTTPException(
            status_code=503,
            detail="Upload authentication is not configured.",
        )
    scheme, separator, supplied_token = (authorization or "").partition(" ")
    if (
        not separator
        or scheme.casefold() != "bearer"
        or not hmac.compare_digest(supplied_token, expected_token)
    ):
        raise HTTPException(
            status_code=401,
            detail="A valid Bearer upload token is required.",
            headers={"WWW-Authenticate": "Bearer"},
        )


@app.get("/health")
def health() -> dict[str, str]:
    with database_connection() as connection:
        connection.execute("SELECT 1")
    return {"status": "ok"}


@app.get("/api/tables")
def list_tables() -> dict[str, list[dict[str, str]]]:
    with database_connection() as connection:
        records = connection.execute(
            """
            SELECT store, month, uploaded_at
            FROM imported_tables
            ORDER BY store COLLATE NOCASE ASC, month DESC
            """
        ).fetchall()
    return {
        "tables": [
            {
                "store": record["store"],
                "month": record["month"],
                "uploaded_at": record["uploaded_at"],
            }
            for record in records
        ]
    }


@app.get("/api/tables/{store}/{month}")
def get_table(store: str, month: str) -> dict[str, Any]:
    with database_connection() as connection:
        record = connection.execute(
            """
            SELECT store, month, source_filename, uploaded_at, table_json
            FROM imported_tables
            WHERE store = ? AND month = ?
            """,
            (store, month),
        ).fetchone()
    if record is None:
        raise HTTPException(status_code=404, detail="Imported table not found.")
    return {
        "store": record["store"],
        "month": record["month"],
        "source_filename": record["source_filename"],
        "uploaded_at": record["uploaded_at"],
        "rows": json.loads(record["table_json"]),
    }


@app.post("/api/imports", status_code=201)
async def import_workbook(
    file: UploadFile = File(...),
    authorization: str | None = Header(default=None),
) -> dict[str, str]:
    require_upload_token(authorization)
    try:
        filename = file.filename or ""
        if not filename.lower().endswith(".xlsx"):
            raise HTTPException(
                status_code=422,
                detail="Only .xlsx files are supported.",
            )

        contents = await file.read(MAX_UPLOAD_BYTES + 1)
        if len(contents) > MAX_UPLOAD_BYTES:
            raise HTTPException(
                status_code=413,
                detail="Workbook exceeds the 25 MiB limit.",
            )
        if not contents:
            raise HTTPException(
                status_code=422,
                detail="The uploaded workbook is empty.",
            )

        try:
            parsed = parse_workbook(contents, filename)
        except ValueError as error:
            raise HTTPException(
                status_code=422,
                detail=str(error),
            ) from error
        except (
            InvalidFileException,
            OSError,
            zipfile.BadZipFile,
            KeyError,
            EOFError,
        ) as error:
            raise HTTPException(
                status_code=422,
                detail="The uploaded file is not a readable .xlsx workbook.",
            ) from error
    finally:
        await file.close()

    uploaded_at = datetime.now().astimezone().isoformat()
    with database_connection() as connection:
        connection.execute(
            """
            INSERT INTO imported_tables (
                store, month, source_filename, uploaded_at, table_json
            )
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(store, month) DO UPDATE SET
                source_filename = excluded.source_filename,
                uploaded_at = excluded.uploaded_at,
                table_json = excluded.table_json
            """,
            (
                parsed["store"],
                parsed["month"],
                filename.replace("\\", "/").rsplit("/", 1)[-1],
                uploaded_at,
                json.dumps(parsed["rows"], ensure_ascii=False),
            ),
        )
    return {
        "store": parsed["store"],
        "month": parsed["month"],
        "uploaded_at": uploaded_at,
    }
