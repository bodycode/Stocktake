from __future__ import annotations

from io import BytesIO

import pytest
from fastapi.testclient import TestClient
from openpyxl import Workbook

from server.main import app

UPLOAD_TOKEN = "test-upload-token"
XLSX_MIME_TYPE = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)


@pytest.fixture
def client(tmp_path, monkeypatch):
    monkeypatch.setenv(
        "STOCKTAKE_DB_PATH",
        str(tmp_path / "persistent" / "stocktake.db"),
    )
    monkeypatch.setenv("STOCKTAKE_UPLOAD_TOKEN", UPLOAD_TOKEN)
    with TestClient(app) as test_client:
        yield test_client


def workbook_bytes(
    store: str | None,
    product: str = "Product A",
    headers: tuple[str, ...] = ("Product", "Barcode", "Theory"),
) -> bytes:
    workbook = Workbook()
    data_sheet = workbook.active
    data_sheet.title = "Stocktake- 1. Export"
    data_sheet.append(list(headers))
    data_sheet.append(["", "", 170.8][: len(headers)])
    data_sheet.append([product, "0012345", 0.5][: len(headers)])

    criteria = workbook.create_sheet(
        "Criteria Stocktake- 1. Export"
    )
    criteria["A3"] = "Store:"
    if store is not None:
        criteria["B3"] = store

    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def upload(
    client: TestClient,
    store: str,
    product: str = "Product A",
    filename: str = "Stocktake- 1. Export Count RC_15Dec2026_150857.xlsx",
):
    return client.post(
        "/api/imports",
        headers={"Authorization": f"Bearer {UPLOAD_TOKEN}"},
        files={
            "file": (
                filename,
                workbook_bytes(store, product),
                XLSX_MIME_TYPE,
            )
        },
    )


def test_upload_stores_store_month_and_product_rows(client):
    response = upload(client, "Mello House")

    assert response.status_code == 201
    assert response.json()["store"] == "Mello House"
    assert response.json()["month"] == "2026-12"

    table_response = client.get(
        "/api/tables/Mello%20House/2026-12"
    )
    assert table_response.status_code == 200
    table = table_response.json()
    assert table["rows"] == [
        ["Product", "Barcode", "Theory"],
        ["", "", 170.8],
        ["Product A", "0012345", 0.5],
    ]


def test_store_list_is_dynamic_and_uploads_replace_same_month(client):
    first_upload = upload(client, "Pooles Temple", "Older product")
    second_upload = upload(client, "Mello House")
    replacement = upload(client, "Pooles Temple", "Newer product")

    assert first_upload.status_code == 201
    assert second_upload.status_code == 201
    assert replacement.status_code == 201

    tables = client.get("/api/tables").json()["tables"]
    assert [(table["store"], table["month"]) for table in tables] == [
        ("Mello House", "2026-12"),
        ("Pooles Temple", "2026-12"),
    ]
    pooles_table = client.get(
        "/api/tables/Pooles%20Temple/2026-12"
    ).json()
    assert pooles_table["rows"][2][0] == "Newer product"


def test_same_store_keeps_separate_month_snapshots(client):
    december = upload(
        client,
        "Mello House",
        "December product",
        "Stocktake RC_15Dec2026_150857.xlsx",
    )
    january = upload(
        client,
        "Mello House",
        "January product",
        "Stocktake RC_15Jan2027_150857.xlsx",
    )

    assert december.status_code == 201
    assert january.status_code == 201
    tables = client.get("/api/tables").json()["tables"]
    assert [(table["store"], table["month"]) for table in tables] == [
        ("Mello House", "2027-01"),
        ("Mello House", "2026-12"),
    ]


def test_upload_requires_bearer_token(client):
    response = client.post(
        "/api/imports",
        files={
            "file": (
                "RC_15Dec2026_150857.xlsx",
                workbook_bytes("Mello House"),
                XLSX_MIME_TYPE,
            )
        },
    )

    assert response.status_code == 401
    assert response.headers["www-authenticate"] == "Bearer"


def test_upload_requires_server_token_configuration(client, monkeypatch):
    monkeypatch.delenv("STOCKTAKE_UPLOAD_TOKEN")
    response = upload(client, "Mello House")

    assert response.status_code == 503


def test_upload_rejects_non_workbook_content(client):
    response = client.post(
        "/api/imports",
        headers={"Authorization": f"Bearer {UPLOAD_TOKEN}"},
        files={
            "file": (
                "RC_15Dec2026_150857.xlsx",
                b"not an Excel workbook",
                XLSX_MIME_TYPE,
            )
        },
    )

    assert response.status_code == 422
    assert "readable .xlsx" in response.json()["detail"]


def test_upload_requires_bepoz_headers_and_store_target(client):
    headers_response = client.post(
        "/api/imports",
        headers={"Authorization": f"Bearer {UPLOAD_TOKEN}"},
        files={
            "file": (
                "RC_15Dec2026_150857.xlsx",
                workbook_bytes(
                    "Mello House",
                    headers=("Product", "Barcode"),
                ),
                XLSX_MIME_TYPE,
            )
        },
    )
    store_response = client.post(
        "/api/imports",
        headers={"Authorization": f"Bearer {UPLOAD_TOKEN}"},
        files={
            "file": (
                "RC_15Dec2026_150857.xlsx",
                workbook_bytes(None),
                XLSX_MIME_TYPE,
            )
        },
    )

    assert headers_response.status_code == 422
    assert "Product, Barcode, and Theory" in headers_response.json()["detail"]
    assert store_response.status_code == 422
    assert "Criteria!B3" in store_response.json()["detail"]


@pytest.mark.parametrize(
    ("filename", "expected_detail"),
    [
        (
            "Stocktake- 1. Export Count RC.xlsx",
            "Filename must end with a date and time",
        ),
        (
            "Stocktake- 1. Export Count RC_32Dec2026_150857.xlsx",
            "invalid date or time",
        ),
    ],
)
def test_upload_rejects_missing_or_invalid_filename_date(
    client,
    filename,
    expected_detail,
):
    response = upload(
        client,
        "Mello House",
        filename=filename,
    )

    assert response.status_code == 422
    assert expected_detail in response.json()["detail"]


def test_reading_unknown_table_returns_not_found(client):
    response = client.get(
        "/api/tables/Mello%20House/2026-12"
    )

    assert response.status_code == 404
