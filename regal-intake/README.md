# Regal Patient Intake Form

A patient-facing web form that saves every submission as a row in an Excel workbook you can view or download.

## What's in here
- `public/index.html` — the form patients see (single page, no build step needed)
- `server.js` — Express server: receives submissions, writes them into `data/patient-intake.xlsx`
- `data/` — where the Excel workbook lives (created automatically on first submission)

## Running it
```
npm install
npm start
```
The form is then live at `http://localhost:3000`.

## Set your admin password
By default the admin key is `change-me` — **change this before sending the link to anyone**.
Set it as an environment variable before starting the server:
```
ADMIN_KEY=your-real-password npm start
```
(On most hosts you'll set `ADMIN_KEY` in the platform's environment variables panel instead of typing it in a terminal.)

## Viewing submissions
- `http://your-domain/admin?key=your-real-password` — a live table of every submission, newest first
- `http://your-domain/admin/download?key=your-real-password` — downloads the actual `.xlsx` file

## Sending the link to patients
Once deployed, share `http://your-domain/` (the root URL) — that's the form itself.
Never share the `/admin` link with patients.

## Deploying
This is a plain Node/Express app, so it runs on Render, Railway, a VPS, or Regal's own server if it can run Node —
same as any other Node app. Point it at a domain or subdomain of your choosing, then set `ADMIN_KEY` there.

## Editing the fields
All the form fields are in `public/index.html`, and the matching Excel columns are the `COLUMNS` array
near the top of `server.js` — add/remove a field in both places to keep the sheet in sync.
