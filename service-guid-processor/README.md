# Service GUID Processor

This local web interface runs the same API request flow as `NG failed orders.py`.
It supports:

- Bearer token entry per processing session
- BD and PK processing-region presets (BD: U002/D600/D600; PK: U001/D601/D601)
- Input table for Date, serviceguid, document_number, tenant_code, route_code, document_date, failure_reason, Status, and Response
- Pasting tab-separated spreadsheet rows from the first Date cell; pasted values are read-only and Date plus serviceguid are required for every row
- One batch per table: clear the table to paste another batch; clearing cancels active processing and removes the current results
- Stops and highlights the token when the first GUID returns an upstream failure other than a network error, or when the API explicitly reports an authentication failure
- Marks the token field with a red Expired indicator when an authentication error is confirmed
- Live progress, cancellation, retry of failed IDs, and CSV result download
- Automatic Google Sheets save after processing: new serviceGUIDs are appended, while existing GUID rows keep their metadata and have Status/Response refreshed
- Failure dashboard with inclusive Date From/Date To filters and a dynamic pivot table of trimmed failure reasons, daily totals, and grand totals
- Report view with date-filtered Google Sheets rows and an Excel workbook download
- Azure access-token generation through the locally signed-in Azure CLI

## Run on localhost (Windows)

### One-command startup

From Command Prompt, run:

```cmd
D:\Uzair\service-guid-processor\run.bat
```

Or, if Command Prompt is already open in this project folder, run:

```powershell
run.bat
```

The script creates `.venv` if needed, installs the dependencies, starts the
server, and opens the application in your browser. You can also press
`Ctrl+Shift+B` in VS Code and select **Run Service GUID Processor**.

The PowerShell equivalent is:

```powershell
.\run.ps1
```

If PowerShell blocks the script, allow local scripts once:

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
```

### Manual startup

Open PowerShell in this folder:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python -m uvicorn app:app --host 127.0.0.1 --port 8000
```

Open http://127.0.0.1:8000 in a browser. When `NG failed orders.py` is present
next to this folder, the web app reads its exact API URL, including query
credentials, so both flows use the same endpoint. Otherwise configure
`API_URL`, `API_USERNAME`, and `API_PASSWORD` in `.env`. The bearer token must
also be the same token used by that script; save it in the page before starting
a job.

The application sends API, dashboard, report, job, and progress requests to
the local app at `http://127.0.0.1:8000`. The local app must be running.

**Generate** uses the Azure CLI account signed in on
this PC. Install Azure CLI and run `az login` in Command Prompt if needed. The
local app must be running at `http://127.0.0.1:8000`; the button calls its
loopback-only `/api/azure-token` endpoint.

The **Generate** button uses the Azure CLI account signed in on this PC. When
the page is opened locally, it requests a token from the local app. When the
page is opened from Render, it requests a token directly from the standalone
helper at `127.0.0.1:8765`; the token is returned to the browser. Users who need
the helper can click **Download helper** in the Credentials panel, extract the
ZIP, and run `install-azure-token-helper.cmd` once. The installer copies the
helper and both setup scripts into the user's local application data folder,
then starts it automatically at Windows sign-in. The extracted download folder
can be removed after installation.

### Set up the local token helper on another PC

The downloadable portable helper consists of
[azure_token_helper.py](./azure_token_helper.py),
[install-azure-token-helper.ps1](./install-azure-token-helper.ps1),
[install-azure-token-helper.cmd](./install-azure-token-helper.cmd), and setup
instructions. It does not include `app.py`, the processor UI, or the project
virtual environment. On the other PC:

1. Install Python 3 and Azure CLI, then sign in to the intended Azure account
   with `az login`.
2. In the app's Credentials panel, click **Download helper** and extract the ZIP.
3. Double-click `install-azure-token-helper.cmd` in the extracted folder. It
   installs a persistent helper copy, creates a shortcut in the current
   Windows user's Startup folder, and starts the helper at `http://127.0.0.1:8765`.
   If startup fails, the CMD window remains open and shows the startup details.
4. The helper starts automatically at Windows sign-in. Keep the PC signed in
   and running while using it. To remove it, run the copied installer with the
   `-Uninstall` option.

The helper source contains only token-generation code, not the processor
application. Python and Azure CLI must still be installed on the other PC.
The helper uses the Azure CLI account on that PC.

Paste one serviceGUID per line into the page. The web app sends the same POST URL, query parameters, JSON payload, and
`Authorization: Bearer <token>` header as the script. If the API returns
`"User is not allowed to perform this action"`, the API username/password or
bearer token does not match the working script.

### Configure automatic Google Sheets export

The exporter writes to the `Failed Orders` tab of the configured Google
spreadsheet using the Google Sheets API. Enable the Google Sheets API in a
Google Cloud project, create a service account, and grant its email address
**Editor** access to the spreadsheet. Public link access is not a substitute
for API authentication. Keep the service-account JSON private.

Set these variables in the local `.env` file:

- `GOOGLE_SERVICE_ACCOUNT_JSON`: the complete service-account JSON credential
- `GOOGLE_SHEET_ID`: spreadsheet ID
- `GOOGLE_SHEET_NAME`: worksheet tab name (defaults to `Failed Orders`)

Never commit `.env`, `.env.local`, or put service-account credentials in
frontend code. The sheet must have a header row containing
`Date`, `serviceguid`, `document_number`,
`tenant_code`, `route_code`, `document_date`, `failure_reason`, `Reason`,
`Status`, and `Response`. If the sheet is completely blank, the exporter
creates this header row before saving the first batch. It adds missing
`Reason` and `Response` headers to an otherwise recognized sheet. Existing
`Reson` headers are renamed to `Reason` on the next save. It does not
add headers to a non-empty sheet with an unrecognized layout. Each completed
job appends new GUIDs and stores the API response.
When a processed GUID already exists, its Status and Response are refreshed
in place while the other existing cells are preserved. New records and
existing-row updates are sent together in a single Sheets batch update. The job
status reports export errors so failed saves are visible.
For new rows, `failure_reason` is kept as supplied and `Reason` is populated
from its JSON `message` field when present (or from the original text otherwise).
`Reason` trims `PrematureCloseException` details to the connection-close message
and reduces `Duplicate product and batch found` errors to that phrase. When an
existing GUID is refreshed, only its derived `Reason`, `Status`, and `Response`
are updated; the original `failure_reason` and other metadata are preserved.

For local CSV testing, set `LOCAL_DATA_CSV_PATH` in the ignored `.env.local`
file. The local CSV is used for dashboard/report reads and processing-result
saves. Without it, the app uses the
configured Google Sheet.

Anyone-with-link editor access lets anyone with the link change the spreadsheet.
Restrict sharing to intended users and the service account if the data should
not be publicly editable.

The app uses the [Google Sheets API](https://developers.google.com/sheets/api/reference/rest/v4/spreadsheets/batchUpdate)
to update the worksheet.

### Failure dashboard

Select **Dashboard** in the app to view failure counts by date. The Date From
and Date To filters default to today and update the pivot table inclusively.
The table displays a loading indicator while data is being retrieved.
Each distinct
`Reason` value (after trimming surrounding spaces) gets its own column, with
one row per distinct date, daily totals, and a grand-total row. Existing rows
with an empty `Reason` value use `failure_reason` as a fallback. The dashboard
reads from the configured data source (Google Sheets by default, or the local
CSV when configured) and refreshes after a processing batch is saved.

### Report

Select **Report** to see configured data-source rows for a date range. Search
the `document_number` column using a case-insensitive partial match. The table
fits the available width with long headers and values wrapping as needed; the
`Response` column is omitted from the on-screen table. Date filters default to
the current local date, and changing a filter reloads the report with a loading
indicator. **Download Excel** exports the selected date range and
`document_number` search as an `.xlsx` workbook.

### Admin control panel

Click the green **Admin panel** button in the sidebar. The first-use
login is `admin` / `123`; change the password from the panel after signing in.
The new password is stored as a salted hash. Page visibility, icon visibility,
button settings, and the freeze state are saved in the app data directory's
`admin-settings.json` file and apply again after refresh or restart. The
directory defaults to `results`; set `APP_DATA_DIR` to a persistent mount path
on a hosted deployment to retain these settings across restarts and deploys.
Allowed app users start as `uzair.azam`, `talha`, `raqib`, and `asad`. Admins can add
or remove names in the control panel. Each allowed name is cached in that
browser after the first sign-in and checked again when the app opens.

### Shared Azure tokens

The **User tokens** screen shows the latest Azure token for every configured
user to all signed-in users. Generating another token replaces that user's
saved token; token history is not kept. Because sign-in is name-only, users can
select another allowed name and replace that user's token. Tokens are stored in
`azure-tokens.json` in the app data directory by default. Set `APP_DATA_DIR` to
a persistent mount path on a hosted deployment. You can also set
`AZURE_TOKEN_STORE_PATH` to override the token file path directly. Render's
default service filesystem is ephemeral, so saved data is lost on restart or
deploy unless a persistent disk or database is configured.
