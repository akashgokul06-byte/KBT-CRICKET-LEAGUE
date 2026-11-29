# KBT Cricket League — Native GitHub Pages frontend

This repository hosts the native web frontend for KBT Cricket League. The interface is served directly by GitHub Pages; it does **not** embed the Apps Script UI in an iframe. Google Apps Script remains the data/scoring backend and Google Sheets remains the database.

## Current files
- `index.html` — full KBT Cricket League interface adapted from the supplied project source.
- `Code.gs` — Apps Script backend with a JSONP API route for cross-origin GitHub Pages calls, while retaining the Apps Script HTML preview route.
- `manifest.webmanifest`, `icon.svg`, `sw.js` — installable PWA shell and offline caching of the app shell.

## Deployment steps
1. In the existing Apps Script project, replace the contents of `Code.gs` with this repository's `Code.gs`. Keep the existing spreadsheet and its data; do not run any migration script.
2. Deploy Apps Script as a **Web app**, execute as the project owner, and allow access to anyone who should use the league app. Update the deployment (or create a new deployment) and keep the `/exec` URL aligned with `KBT_API_URL` in `index.html`.
3. In GitHub, open **Settings → Pages**, choose **Deploy from a branch**, select `main` and `/ (root)`, then Save.
4. Open the Pages URL and test read-only bootstrap first, then create a test team/player/match before using live scoring.

## Important integration notes
- The API uses JSONP GET requests to avoid browser CORS preflight issues with Apps Script. Apps Script is still the authority for writes.
- The API router uses an explicit allow-list. The existing backend is preserved; this update adds typed rule storage and a `switchPlayerTeam` alias.
- PDF rule-book upload/deletion are intentionally shown as unavailable in this initial native deployment because a secure chunked upload endpoint is not yet implemented. Existing match/statistics PDF generation and download functions remain in the backend.
- Do not run the separate Players migration script. This frontend does not require it.
- PWA offline support caches the app shell only. Live data and scoring require an internet connection.

## Safety
The Apps Script deployment URL is configured in the frontend. Do not publish private credentials or spreadsheet IDs in this repository. The current Apps Script app's sharing/access policy governs who can invoke the backend.