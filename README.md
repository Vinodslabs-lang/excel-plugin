# Bulk SMS Excel Add-in

Production-oriented source package for sending templated bulk SMS messages from Microsoft Excel.

## What is included

- `addin/taskpane`: Office JS task pane UI for the right sidebar workflow
- `addin/vba`: VBA helper module source for Excel-side automation support
- `backend`: Node.js proxy for secure session management and SMS provider calls
- `installer`: Inno Setup and PowerShell registration assets
- `docs`: architecture and deployment notes

## Core flow

1. User logs in with `username` and `API key`
2. Backend validates the SMS provider account and stores an encrypted local session
3. Task pane loads templates, sender IDs, and Excel headers
4. User maps the mobile column and template variables
5. Add-in sends SMS in batches and writes status columns back into the sheet

## Backend setup

```powershell
cd backend
copy .env.example .env
npm install
npm start
```

The backend serves the task pane at `http://localhost:3200/taskpane/index.html`.

## Sideload the task pane

1. Start the backend.
2. Open Excel.
3. Sideload [`addin/manifest.xml`](addin/manifest.xml) using your Office add-in sideloading flow.
4. Open the `Bulk SMS` button from the Excel ribbon.

## Build the XLAM companion

Follow [`installer/Build-Xlam.md`](installer/Build-Xlam.md) to compile `dist/BulkSms.xlam`, then build the installer with Inno Setup using [`installer/BulkSmsExcel.iss`](installer/BulkSmsExcel.iss).

## Notes

- The provider does not expose a dedicated `getTemplateDetails` endpoint, so the backend derives template details from the template list and serves them through `/api/templates/:templateId`.
- Message sending is throttled to `10` requests per second and processed in batches of `100`.
- Output columns added to Excel are `SMS Status`, `SMS Response`, and `SMS Error`.
