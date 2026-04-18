# Bulk SMS Excel Add-in Architecture

## Overview

The solution is split into three production-oriented layers:

- `addin/taskpane`: Office JS task pane UI that runs inside Excel and provides the right sidebar experience.
- `backend`: Node.js proxy that validates users, stores encrypted sessions locally, fetches templates and sender IDs, and sends throttled SMS requests to the provider.
- `installer`: Packaging assets for the `.xlam` companion and optional Inno Setup installer.

## Security Model

- The user enters `username` and `API key` only during login.
- The backend validates credentials directly with `https://smslogin.co/v3/api.php`.
- After login, the backend stores the API key only inside the encrypted session store at `%AppData%\Roaming\BulkSmsExcel\sessions.json`.
- The task pane stores only an opaque `sessionId` in `OfficeRuntime.storage`.
- All outbound provider requests stay server-side, so the task pane never needs the API key after sign-in.

## Excel Workflow

1. User opens the task pane and logs in.
2. Task pane restores headers from row `1` of the active sheet.
3. User selects template, sender ID, mobile column, and row window.
4. Variable mappings are generated automatically from `{#variable#}` tokens.
5. Excel data is read in one pass, previewed client-side, and sent to the backend as prepared jobs.
6. The backend processes the jobs in batches of `100`, with a limit of `10` sends per second.
7. Excel writes back `SMS Status`, `SMS Response`, and `SMS Error` columns.

## Provider Compatibility Notes

- Login uses `?username=...&apikey=...`
- Templates use `?template-list=1`
- Sender IDs use `?senderid-list=1`
- Send requests use the provider format with the message URL encoded by `URLSearchParams`
- Some provider responses use invalid single-quoted JSON; the backend normalizes that format before parsing
