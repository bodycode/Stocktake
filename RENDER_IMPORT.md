# Render stocktake import service

The API is a separate service in this repository; it does not replace the static stocktake page or its manual Excel upload. Imported tables are public read-only data. Uploads require a Bearer token.

## Workbook format

- The first worksheet must contain `Product`, `Barcode`, and `Theory` headers in row 1.
- The Store is read from `Criteria!B3`.
- The filename must end in a date and time, for example `Stocktake- 1. Export Count RC_15Dec2026_150857.xlsx`. The date sets the monthly snapshot key (`2026-12`); the HTML page displays it as `Dec 2026`.
- Row 2 is retained in the API response for compatibility with the current page, which skips that summary row. Product rows follow it.
- If the same Store/month is uploaded again, it replaces that monthly snapshot.

## Run locally

Install Python 3.11 or newer, then:

```powershell
uv sync --extra test
$env:STOCKTAKE_DB_PATH = "$PWD\data\stocktake.db"
$env:STOCKTAKE_UPLOAD_TOKEN = "replace-with-a-local-test-secret"
uv run uvicorn server.main:app --reload
```

In another terminal:

```powershell
uv run pytest
```

The API refuses to start without `STOCKTAKE_DB_PATH`; use a local data directory for development and never use an ephemeral path in production.

## Render service configuration

Create a separate Python Web Service from this repository, with the repository root as its root directory:

- Build command: `pip install .`
- Start command: `uvicorn server.main:app --host 0.0.0.0 --port $PORT`
- Attach a persistent disk mounted at `/var/data`.
- Set `STOCKTAKE_DB_PATH=/var/data/stocktake.db`.
- Set `STOCKTAKE_UPLOAD_TOKEN` to a long, random secret.
- Set `STOCKTAKE_ALLOWED_ORIGINS` to the static site's exact origin (comma-separated if needed). The default `*` is convenient for local testing, not recommended for deployment.

The service intentionally requires the database path to be configured; it will not silently store production data on Render's ephemeral filesystem. Do not put the upload token in `stocktake-config.js`, the HTML, or any other browser-delivered file.

## API

`GET /health` checks service and database availability.

`GET /api/tables` returns the available Store/month pairs and upload times. The page builds its Store dropdown from these values, sorts Stores alphabetically, and lists months for the selected Store.

`GET /api/tables/{store}/{month}` returns the imported table rows. Read endpoints are unauthenticated by design so the static page can use them without a browser secret; anyone who can reach the API can read the imported products and barcodes.

`POST /api/imports` accepts `multipart/form-data` with a `file` field and the header `Authorization: Bearer <STOCKTAKE_UPLOAD_TOKEN>`. Only `.xlsx` files up to 25 MiB are accepted. Invalid filename dates, missing Store metadata, or missing required headers return HTTP 422. Missing server token configuration returns HTTP 503; an invalid/missing upload token returns HTTP 401.

Example request:

```sh
curl -X POST "https://<service>.onrender.com/api/imports" \
  -H "Authorization: Bearer $STOCKTAKE_UPLOAD_TOKEN" \
  -F "file=@Stocktake- 1. Export Count RC_15Dec2026_150857.xlsx"
```

Configure the Power Automate HTTP action to POST the email attachment as the `file` multipart field, retain its dated filename, and supply the Bearer token from a secure environment/secret store. The API derives the Store from `Criteria!B3` and the month from the filename; it needs no frontend or user-supplied secret.

## Static page configuration and local counts

After the Render service is deployed, set the public base URL in `stocktake-config.js`:

```js
window.STOCKTAKE_API_BASE_URL = 'https://<service>.onrender.com';
```

This URL is public configuration, not a secret. The page keeps count and manually entered barcode values in browser `localStorage`, keyed by Store and `YYYY-MM`. Changing Store or month reloads that selection's saved local values and does not clear anything. **Clear All Data** clears the browser's local data; it does not delete imported tables from Render. Manual Excel upload remains available.
