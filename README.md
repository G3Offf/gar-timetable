# Timetable Web App

This project is a web interface for managing stocktake scheduling instead of maintaining the process in Excel.

## What It Does

- Stores outlets in a SQLite database
- Keeps outlet details, contacts, notes, due dates, assignments, and job status in one place
- Imports outlet data from Excel `.xlsx`, Excel `.xls`, or CSV
- Shows a dashboard of overdue work, due-this-week work, and open follow-ups
- Creates a weekly follow-up queue from outlets that are due soon
- Tracks outlet activity such as emails sent, replies received, bookings, and completed stocktakes
- Exports the outlet list and weekly report to CSV
- Protects the app with a login page

## Main Files

- [src/server.js](/Users/geoffpatterson/Documents/Projects/Timetable%20/src/server.js)
- [src/build-schedule.js](/Users/geoffpatterson/Documents/Projects/Timetable%20/src/build-schedule.js)
- [static/styles.css](/Users/geoffpatterson/Documents/Projects/Timetable%20/static/styles.css)
- [render.yaml](/Users/geoffpatterson/Documents/Projects/Timetable%20/render.yaml)

## Run Locally

```bash
npm install
npm run dev
```

Or:

```bash
npm start
```

Then open `http://localhost:3000`.

Default local login:

- username: `admin`
- password: `password`

Override them with environment variables:

- `TIMETABLE_APP_USER`
- `TIMETABLE_APP_PASSWORD`
- `TIMETABLE_APP_SECRET`

## Data Storage

By default, the app stores SQLite data under the local `data/` folder.

You can override the storage location with:

- `TIMETABLE_DATA_DIR`

This is what the Render deployment uses so the database survives restarts.

## Deploy To Render

This repo includes [render.yaml](/Users/geoffpatterson/Documents/Projects/Timetable%20/render.yaml) for a basic Render web service.

### Render Setup

1. Push this project to GitHub.
2. In Render, create a new Blueprint deployment from the repo.
3. Render will read `render.yaml` and create:
   - a Node web service
   - a persistent disk
4. Set these environment variables in Render:
   - `TIMETABLE_APP_USER`
   - `TIMETABLE_APP_PASSWORD`
5. `TIMETABLE_APP_SECRET` is generated automatically by Render in the blueprint config.

### Render Notes

- The app listens on `PORT`, which Render provides automatically.
- Health checks use `/health`.
- SQLite data is stored on the Render disk under `/var/data/timetable-data`.
- Because this is a prototype, it is best treated as a temporary demo deployment until the workflow and data model are fully confirmed.

## Current Workflow

1. Import an Excel or CSV file from the `Import` screen.
2. Review outlet records and tidy missing emails/contact names if needed.
3. Use `Weekly Report` to create the weekly follow-up list.
4. Assign jobs, update statuses, and add notes as replies or bookings come in.

## Current Limitations

- This is still an early prototype and some dummy data may still be present.
- The exact spreadsheet logic has not been fully confirmed yet, so some behaviour is based on assumptions.
- It has not been fully tested against the live business process.
- Email sending is not wired up yet.
