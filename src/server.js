const fs = require("fs");
const path = require("path");
const crypto = require("crypto");
const express = require("express");
const Database = require("better-sqlite3");
const XLSX = require("xlsx");
const multer = require("multer");

const PORT = Number(process.env.PORT || 3000);
const ROOT_DIR = path.resolve(__dirname, "..");
const DATA_DIR = process.env.TIMETABLE_DATA_DIR
  ? path.resolve(process.env.TIMETABLE_DATA_DIR)
  : (process.env.RENDER && process.env.RENDER_DISK_MOUNT_PATH
      ? path.join(process.env.RENDER_DISK_MOUNT_PATH, "timetable-data")
      : path.join(ROOT_DIR, "data"));
const UPLOAD_DIR = path.join(DATA_DIR, "uploads");
const DB_PATH = path.join(DATA_DIR, "timetable.db");
const DEFAULT_TIMETABLE = "/Users/geoffpatterson/Documents/GAR/Timetable 180226.xls";
const DEFAULT_STOCK_REPORT = "/Users/geoffpatterson/Documents/GAR/StocksRep.xlsx";
const APP_USERNAME = process.env.TIMETABLE_APP_USER || "admin";
const APP_PASSWORD = process.env.TIMETABLE_APP_PASSWORD || "password";
const AUTH_COOKIE = "timetable_auth";
const AUTH_SECRET = process.env.TIMETABLE_APP_SECRET || "timetable-local-secret";

ensureDir(DATA_DIR);
ensureDir(UPLOAD_DIR);
const db = new Database(DB_PATH);
db.pragma("journal_mode = WAL");
initDb();

if (process.argv.includes("--check")) {
  console.log(`Database ready: ${DB_PATH}`);
  process.exit(0);
}

const app = express();
app.use(express.urlencoded({ extended: true }));
app.use("/static", express.static(path.join(ROOT_DIR, "static")));
const upload = multer({ dest: UPLOAD_DIR });

app.get("/health", (req, res) => {
  res.type("text/plain").send("ok");
});

app.get("/login", (req, res) => {
  const invalid = req.query.error === "1";
  res.send(loginPage(invalid));
});

app.post("/login", (req, res) => {
  const username = String(req.body.username || "").trim();
  const password = String(req.body.password || "");
  if (username === APP_USERNAME && password === APP_PASSWORD) {
    res.setHeader("Set-Cookie", `${AUTH_COOKIE}=${buildAuthToken()}; Path=/; HttpOnly; SameSite=Lax`);
    res.redirect("/");
    return;
  }
  res.redirect("/login?error=1");
});

app.post("/logout", (req, res) => {
  res.setHeader("Set-Cookie", `${AUTH_COOKIE}=; Path=/; HttpOnly; Max-Age=0; SameSite=Lax`);
  res.redirect("/login");
});

app.use((req, res, next) => {
  if (req.path === "/login" || req.path.startsWith("/static/")) {
    next();
    return;
  }
  const cookies = parseCookies(req.headers.cookie || "");
  if (cookies[AUTH_COOKIE] === buildAuthToken()) {
    next();
    return;
  }
  res.redirect("/login");
});

app.get("/exports/outlets.csv", (req, res) => {
  const rows = db.prepare(`
    SELECT outlet_code AS "Outlet ID",
           outlet_name AS "Outlet Name",
           liquor_id AS "Liquor ID",
           liquor_day AS "Liquor Day",
           contact_name AS "Contact Name",
           email AS "Email Address",
           phone AS "Telephone Number",
           year_end AS "YE",
           preferred_days AS "Days",
           frequency_value AS "Frequency Value",
           frequency_unit AS "Frequency Unit",
           frequency_text AS "Frequency",
           last_stocktake_date AS "Liquor Date",
           next_due_date AS "Stocktake Date Due",
           assigned_staff AS "Assigned Staff",
           status AS "Job Status",
           comments AS "Comments"
    FROM outlets
    ORDER BY outlet_name COLLATE NOCASE ASC
  `).all();
  sendCsv(res, "outlets-export.csv", rows);
});

app.get("/exports/weekly-report.csv", (req, res) => {
  const rows = db.prepare(`
    SELECT o.outlet_code AS "Outlet ID",
           o.outlet_name AS "Outlet Name",
           o.liquor_id AS "Liquor ID",
           o.contact_name AS "Contact Name",
           o.email AS "Email Address",
           o.phone AS "Telephone Number",
           o.year_end AS "YE",
           o.preferred_days AS "Days",
           o.frequency_text AS "Frequency",
           o.last_stocktake_date AS "Liquor Date",
           o.next_due_date AS "Stocktake Date Due",
           COALESCE(f.assigned_staff, o.assigned_staff) AS "Assigned Staff",
           COALESCE(f.status, o.status) AS "Job Status",
           COALESCE(f.note, '') AS "Weekly Note",
           o.comments AS "Comments"
    FROM outlets o
    LEFT JOIN follow_ups f
      ON f.outlet_id = o.id
     AND f.week_start = ?
    WHERE o.next_due_date IS NOT NULL
      AND date(o.next_due_date) <= date('now', '+7 day')
    ORDER BY date(o.next_due_date) ASC, o.outlet_name COLLATE NOCASE ASC
  `).all(weeklyReportStartDate());
  sendCsv(res, `weekly-report-${weeklyReportStartDate()}.csv`, rows);
});

app.get("/", (req, res) => {
  const stats = {
    outlets: db.prepare("SELECT COUNT(*) AS count FROM outlets").get().count,
    overdue: db.prepare("SELECT COUNT(*) AS count FROM outlets WHERE next_due_date IS NOT NULL AND date(next_due_date) < date('now')").get().count,
    dueThisWeek: db.prepare("SELECT COUNT(*) AS count FROM outlets WHERE next_due_date IS NOT NULL AND date(next_due_date) BETWEEN date('now') AND date('now', '+7 day')").get().count,
    openFollowUps: db.prepare("SELECT COUNT(*) AS count FROM follow_ups WHERE status IN ('open','emailed','awaiting-reply')").get().count,
  };

  const upcoming = db.prepare(`
    SELECT id, outlet_name, phone, contact_name, email, frequency_text, year_end, next_due_date, status, assigned_staff
    FROM outlets
    WHERE next_due_date IS NOT NULL
    ORDER BY date(next_due_date) ASC
    LIMIT 15
  `).all();

  const recentFollowUps = db.prepare(`
    SELECT f.id, f.status, f.week_start, f.proposed_date, f.note, o.outlet_name, o.email
    FROM follow_ups f
    JOIN outlets o ON o.id = f.outlet_id
    ORDER BY datetime(f.updated_at) DESC
    LIMIT 12
  `).all();

  res.send(layout("Dashboard", `
    <section class="hero">
      <div>
        <p class="eyebrow">Timetable Control</p>
        <h1>Stocktake scheduling without the spreadsheet churn.</h1>
        <p class="lede">Store outlets once, calculate stocktake due dates automatically, and run a weekly follow-up list from the browser.</p>
      </div>
      <div class="hero-actions">
        <a class="button" href="/import">Import from Excel</a>
        <a class="button button-secondary" href="/weekly-report">Weekly Follow-Up</a>
      </div>
    </section>

    <section class="stats-grid">
      ${statCard("Outlets", stats.outlets)}
      ${statCard("Overdue", stats.overdue)}
      ${statCard("Due This Week", stats.dueThisWeek)}
      ${statCard("Open Follow-Ups", stats.openFollowUps)}
    </section>

    <section class="panel">
      <div class="panel-header">
        <h2>Earliest Stocktake Date Due</h2>
        <div class="inline-actions">
          <a class="button button-secondary" href="/exports/weekly-report.csv">Export weekly report CSV</a>
          <a href="/outlets">View all outlets</a>
        </div>
      </div>
      ${renderTable(upcoming, [
        ["Outlet", (row) => `<a href="/outlets/${row.id}">${escapeHtml(row.outlet_name)}</a>`],
        ["Stocktake Date Due", (row) => formatDate(row.next_due_date)],
        ["Frequency", (row) => escapeHtml(row.frequency_text || "")],
        ["Contact", (row) => escapeHtml(row.contact_name || row.email || row.phone || "")],
        ["Assigned", (row) => escapeHtml(row.assigned_staff || "")],
        ["Status", (row) => statusBadge(row.status || "active")],
      ], "No outlets have been imported yet.")}
    </section>

    <section class="panel">
      <div class="panel-header">
        <h2>Recent Follow-Up Activity</h2>
        <a href="/follow-ups">Open queue</a>
      </div>
      ${renderTable(recentFollowUps, [
        ["Outlet", (row) => escapeHtml(row.outlet_name)],
        ["Week", (row) => formatDate(row.week_start)],
        ["Proposed Date", (row) => formatDate(row.proposed_date)],
        ["Status", (row) => statusBadge(row.status)],
        ["Note", (row) => escapeHtml(row.note || "")],
      ], "No follow-up runs yet.")}
    </section>
  `));
});

app.get("/outlets", (req, res) => {
  const query = String(req.query.q || "").trim();
  const where = query
    ? "WHERE outlet_name LIKE @term OR outlet_code LIKE @term OR liquor_id LIKE @term OR email LIKE @term OR phone LIKE @term OR contact_name LIKE @term"
    : "";
  const outlets = db.prepare(`
    SELECT id, outlet_code, outlet_name, liquor_id, liquor_day, preferred_days, phone, email, contact_name,
           frequency_value, frequency_unit, frequency_text, year_end, last_stocktake_date, next_due_date, status, assigned_staff
    FROM outlets
    ${where}
    ORDER BY outlet_name COLLATE NOCASE ASC
  `).all(query ? { term: `%${query}%` } : {});

  res.send(layout("Outlets", `
    <section class="panel">
      <div class="panel-header">
        <h1>Outlets</h1>
        <div class="inline-actions">
          <a class="button button-secondary" href="/exports/outlets.csv">Export outlets CSV</a>
          <a class="button" href="/outlets/new">Add outlet</a>
        </div>
      </div>
      <form class="search" method="get" action="/outlets">
        <input type="text" name="q" placeholder="Search by outlet name, outlet ID, liquor ID, email, contact, phone" value="${escapeHtml(query)}" />
        <button type="submit">Search</button>
      </form>
      ${renderTable(outlets, [
        ["Outlet ID", (row) => escapeHtml(row.outlet_code || "")],
        ["Outlet", (row) => `<a href="/outlets/${row.id}">${escapeHtml(row.outlet_name)}</a>`],
        ["Liquor ID", (row) => escapeHtml(row.liquor_id || "")],
        ["Contact", (row) => escapeHtml(row.contact_name || "")],
        ["Email", (row) => escapeHtml(row.email || "")],
        ["Telephone", (row) => escapeHtml(row.phone || "")],
        ["Year End", (row) => escapeHtml(row.year_end || "")],
        ["Days", (row) => escapeHtml(row.preferred_days || row.liquor_day || "")],
        ["Frequency", (row) => escapeHtml(displayFrequency(row))],
        ["Last Stocktake", (row) => formatDate(row.last_stocktake_date)],
        ["Stocktake Date Due", (row) => formatDate(row.next_due_date)],
        ["Assigned", (row) => escapeHtml(row.assigned_staff || "")],
        ["Status", (row) => statusBadge(row.status || "active")],
      ], "No outlets found.")}
    </section>
  `));
});

app.get("/outlets/new", (req, res) => {
  res.send(layout("New Outlet", renderOutletForm({
    id: "",
    outlet_code: "",
    outlet_name: "",
    liquor_id: "",
    liquor_day: "",
    phone: "",
    email: "",
    contact_name: "",
    preferred_days: "",
    frequency_value: "",
    frequency_unit: "months",
    assigned_staff: "",
    contact_notes: "",
    frequency_text: "",
    year_end: "",
    last_stocktake_date: "",
    next_due_date: "",
    status: "active",
    comments: "",
  }, "/outlets/new", "Create outlet")));
});

app.post("/outlets/new", (req, res) => {
  const payload = outletPayload(req.body);
  db.prepare(`
    INSERT INTO outlets (
      outlet_code, outlet_name, liquor_id, liquor_day, phone, email, contact_name, preferred_days,
      frequency_value, frequency_unit, assigned_staff, contact_notes, frequency_text, year_end, last_stocktake_date,
      next_due_date, status, comments, source
    ) VALUES (
      @outlet_code, @outlet_name, @liquor_id, @liquor_day, @phone, @email, @contact_name, @preferred_days,
      @frequency_value, @frequency_unit, @assigned_staff, @contact_notes, @frequency_text, @year_end, @last_stocktake_date,
      @next_due_date, @status, @comments, 'manual'
    )
  `).run(payload);
  res.redirect("/outlets");
});

app.get("/outlets/:id", (req, res) => {
  const outlet = db.prepare("SELECT * FROM outlets WHERE id = ?").get(req.params.id);
  if (!outlet) {
    res.status(404).send(layout("Not Found", `<section class="panel"><h1>Outlet not found</h1></section>`));
    return;
  }
  const activeTab = ["details", "activity", "notes", "follow-ups"].includes(String(req.query.tab || "details"))
    ? String(req.query.tab || "details")
    : "details";

  const history = db.prepare(`
    SELECT action_type, action_date, detail
    FROM activity_log
    WHERE outlet_id = ?
    ORDER BY date(action_date) DESC, id DESC
    LIMIT 20
  `).all(req.params.id);

  const followUps = db.prepare(`
    SELECT id, week_start, proposed_date, status, note, last_emailed_at, updated_at, assigned_staff
    FROM follow_ups
    WHERE outlet_id = ?
    ORDER BY date(week_start) DESC, id DESC
  `).all(req.params.id);

  const notes = db.prepare(`
    SELECT id, note_title, note_body, created_at, updated_at
    FROM outlet_notes
    WHERE outlet_id = ?
    ORDER BY datetime(updated_at) DESC, id DESC
  `).all(req.params.id);

  res.send(layout(outlet.outlet_name, `
    <section class="panel">
      <div class="panel-header">
        <div>
          <h1>${escapeHtml(outlet.outlet_name)}</h1>
          <p>${escapeHtml(outlet.contact_name || outlet.email || outlet.phone || "")}</p>
        </div>
      </div>
      <nav class="tabs">
        ${outletTabs(outlet.id, activeTab)}
      </nav>
    </section>

    ${activeTab === "details" ? renderOutletForm(outlet, `/outlets/${outlet.id}`, "Save changes") : ""}

    ${activeTab === "activity" ? `
      <section class="panel split">
        <div>
          <h2>Add Activity</h2>
          <form method="post" action="/outlets/${outlet.id}/activity" class="stack-form">
            <label>Type
              <select name="action_type">
                <option value="stocktake-completed">Stocktake completed</option>
                <option value="email-sent">Email sent</option>
                <option value="reply-received">Reply received</option>
                <option value="booking-confirmed">Booking confirmed</option>
                <option value="note">General note</option>
              </select>
            </label>
            <label>Date
              <input type="date" name="action_date" value="${escapeHtml(todayIso())}" />
            </label>
            <label>Detail
              <textarea name="detail" rows="4" placeholder="What happened?"></textarea>
            </label>
            <button type="submit">Add activity</button>
          </form>
        </div>
        <div>
          <h2>Activity History</h2>
          ${renderTable(history, [
            ["Date", (row) => formatDate(row.action_date)],
            ["Type", (row) => escapeHtml(row.action_type)],
            ["Detail", (row) => escapeHtml(row.detail || "")],
          ], "No activity yet.")}
        </div>
      </section>
    ` : ""}

    ${activeTab === "notes" ? `
      <section class="panel split notes-layout">
        <div>
          <h2>Add Note</h2>
          <form method="post" action="/outlets/${outlet.id}/notes" class="stack-form">
            <label>Title
              <input type="text" name="note_title" placeholder="Email thread, call note, customer reply" />
            </label>
            <label>Correspondence
              <textarea name="note_body" rows="12" placeholder="Paste the email or correspondence here"></textarea>
            </label>
            <button type="submit">Save note</button>
          </form>
        </div>
        <div>
          <h2>Saved Notes</h2>
          ${notes.length ? `
            <div class="note-list">
              ${notes.map((note) => `
                <article class="note-card">
                  <div class="note-meta">
                    <strong>${escapeHtml(note.note_title || "Untitled note")}</strong>
                    <span>${escapeHtml(formatDateTime(note.updated_at))}</span>
                  </div>
                  <pre class="note-body">${escapeHtml(note.note_body || "")}</pre>
                </article>
              `).join("")}
            </div>
          ` : `<p>No notes yet.</p>`}
        </div>
      </section>
    ` : ""}

    ${activeTab === "follow-ups" ? `
      <section class="panel">
        <div class="panel-header">
          <h2>Follow-Ups</h2>
        </div>
        ${renderTable(followUps, [
          ["Week", (row) => formatDate(row.week_start)],
          ["Stocktake Date Due", (row) => formatDate(row.proposed_date)],
          ["Assigned", (row) => escapeHtml(row.assigned_staff || "")],
          ["Emailed", (row) => formatDate(row.last_emailed_at)],
          ["Status", (row) => statusBadge(row.status)],
          ["Note", (row) => escapeHtml(row.note || "")],
        ], "No follow-up entries yet.")}
      </section>
    ` : ""}
  `));
});

app.post("/outlets/:id", (req, res) => {
  const outlet = db.prepare("SELECT * FROM outlets WHERE id = ?").get(req.params.id);
  if (!outlet) {
    res.status(404).send("Outlet not found");
    return;
  }

  const payload = { ...outletPayload(req.body), id: req.params.id };
  db.prepare(`
    UPDATE outlets
    SET outlet_code = @outlet_code,
        outlet_name = @outlet_name,
        liquor_id = @liquor_id,
        liquor_day = @liquor_day,
        phone = @phone,
        email = @email,
        contact_name = @contact_name,
        preferred_days = @preferred_days,
        frequency_value = @frequency_value,
        frequency_unit = @frequency_unit,
        assigned_staff = @assigned_staff,
        contact_notes = @contact_notes,
        frequency_text = @frequency_text,
        year_end = @year_end,
        last_stocktake_date = @last_stocktake_date,
        next_due_date = @next_due_date,
        status = @status,
        comments = @comments,
        updated_at = datetime('now')
    WHERE id = @id
  `).run(payload);

  res.redirect(`/outlets/${req.params.id}`);
});

app.post("/outlets/:id/activity", (req, res) => {
  const outlet = db.prepare("SELECT * FROM outlets WHERE id = ?").get(req.params.id);
  if (!outlet) {
    res.status(404).send("Outlet not found");
    return;
  }

  const actionType = String(req.body.action_type || "").trim();
  const actionDate = sanitizeDate(req.body.action_date);
  const detail = String(req.body.detail || "").trim();
  db.prepare(`
    INSERT INTO activity_log (outlet_id, action_type, action_date, detail)
    VALUES (?, ?, ?, ?)
  `).run(req.params.id, actionType, actionDate || todayIso(), detail);

  if (actionType === "stocktake-completed" && actionDate) {
    const nextDue = computeDueDate(actionDate, outlet.frequency_text, outlet.frequency_value, outlet.frequency_unit);
    db.prepare(`
      UPDATE outlets
      SET last_stocktake_date = ?, next_due_date = ?, status = 'active', updated_at = datetime('now')
      WHERE id = ?
    `).run(actionDate, nextDue, req.params.id);
  }

  if (actionType === "email-sent") {
    db.prepare(`
      UPDATE follow_ups
      SET status = 'emailed', last_emailed_at = datetime('now'), updated_at = datetime('now')
      WHERE outlet_id = ? AND status = 'open'
    `).run(req.params.id);
  }

  if (actionType === "booking-confirmed") {
    db.prepare(`
      UPDATE follow_ups
      SET status = 'booked', updated_at = datetime('now')
      WHERE outlet_id = ? AND status IN ('open', 'emailed', 'awaiting-reply')
    `).run(req.params.id);
    db.prepare("UPDATE outlets SET status = 'booked', updated_at = datetime('now') WHERE id = ?").run(req.params.id);
  }

  res.redirect(`/outlets/${req.params.id}?tab=activity`);
});

app.post("/outlets/:id/notes", (req, res) => {
  const outlet = db.prepare("SELECT id FROM outlets WHERE id = ?").get(req.params.id);
  if (!outlet) {
    res.status(404).send("Outlet not found");
    return;
  }

  const noteTitle = String(req.body.note_title || "").trim();
  const noteBody = String(req.body.note_body || "").trim();
  if (!noteBody) {
    res.redirect(`/outlets/${req.params.id}?tab=notes`);
    return;
  }

  db.prepare(`
    INSERT INTO outlet_notes (outlet_id, note_title, note_body)
    VALUES (?, ?, ?)
  `).run(req.params.id, noteTitle, noteBody);

  res.redirect(`/outlets/${req.params.id}?tab=notes`);
});

app.get("/weekly-report", (req, res) => {
  const upcoming = db.prepare(`
    SELECT o.id, o.outlet_name, o.contact_name, o.email, o.phone, o.next_due_date, o.frequency_text, o.comments,
           o.assigned_staff, o.status, f.id AS follow_up_id, f.assigned_staff AS follow_up_assigned_staff,
           f.status AS follow_up_status, f.note AS follow_up_note, f.week_start
    FROM outlets o
    LEFT JOIN follow_ups f
      ON f.outlet_id = o.id
     AND f.week_start = ?
    WHERE o.next_due_date IS NOT NULL AND date(o.next_due_date) <= date('now', '+7 day')
    ORDER BY date(o.next_due_date) ASC, o.outlet_name COLLATE NOCASE ASC
  `).all(weeklyReportStartDate());

  res.send(layout("Weekly Report", `
    <section class="panel">
      <div class="panel-header">
        <div>
          <h1>Weekly Follow-Up Report</h1>
          <p>Create follow-up tasks for everything overdue or due in the next 7 days, ordered by the earliest stocktake date due first.</p>
        </div>
        <div class="inline-actions">
          <a class="button button-secondary" href="/exports/weekly-report.csv">Export CSV</a>
          <form method="post" action="/weekly-report">
            <button type="submit">Create follow-up list</button>
          </form>
        </div>
      </div>
      ${upcoming.length ? `
        <div class="card-list">
          ${upcoming.map((row) => `
            <article class="follow-card weekly-card">
              <div>
                <p class="eyebrow">${formatDate(row.next_due_date)}</p>
                <h2><a href="/outlets/${row.id}">${escapeHtml(row.outlet_name)}</a></h2>
                <p>${escapeHtml(row.contact_name || row.email || row.phone || "No contact set")}</p>
                <p>Frequency: <strong>${escapeHtml(row.frequency_text || "")}</strong></p>
                <p>Stocktake Date Due: <strong>${formatDate(row.next_due_date)}</strong></p>
                <p>Assigned: <strong>${escapeHtml(row.follow_up_assigned_staff || row.assigned_staff || "Unassigned")}</strong></p>
                <p>Status: ${statusBadge(row.follow_up_status || row.status || "active")}</p>
                <p class="muted-copy">${escapeHtml(row.comments || "")}</p>
              </div>
              <form method="post" action="/weekly-report/${row.id}" class="stack-form compact">
                <label>Assigned staff
                  <input type="text" name="assigned_staff" value="${escapeHtml(row.follow_up_assigned_staff || row.assigned_staff || "")}" placeholder="Who is handling this?" />
                </label>
                <label>Job status
                  <select name="status">
                    ${jobStatusOptions(row.follow_up_status || row.status || "follow-up")}
                  </select>
                </label>
                <label>Weekly note
                  <textarea name="note" rows="4">${escapeHtml(row.follow_up_note || "")}</textarea>
                </label>
                <div class="inline-actions">
                  <button type="submit">Save weekly update</button>
                </div>
              </form>
            </article>
          `).join("")}
        </div>
      ` : `<p>Nothing is due in the next 7 days.</p>`}
    </section>
  `));
});

app.post("/weekly-report", (req, res) => {
  const weekStart = weeklyReportStartDate();
  const dueOutlets = db.prepare(`
    SELECT id, next_due_date
    FROM outlets
    WHERE next_due_date IS NOT NULL AND date(next_due_date) <= date('now', '+7 day')
  `).all();

  const existing = db.prepare("SELECT outlet_id FROM follow_ups WHERE week_start = ?").all(weekStart);
  const existingIds = new Set(existing.map((row) => row.outlet_id));
  const insert = db.prepare(`
    INSERT INTO follow_ups (outlet_id, week_start, proposed_date, status, note, assigned_staff)
    VALUES (?, ?, ?, 'open', '', ?)
  `);
  const getOutlet = db.prepare("SELECT assigned_staff FROM outlets WHERE id = ?");
  const updateStatus = db.prepare("UPDATE outlets SET status = 'follow-up', updated_at = datetime('now') WHERE id = ?");
  const tx = db.transaction(() => {
    for (const row of dueOutlets) {
      if (existingIds.has(row.id)) {
        continue;
      }
      const outlet = getOutlet.get(row.id);
      insert.run(row.id, weekStart, row.next_due_date, outlet?.assigned_staff || "");
      updateStatus.run(row.id);
    }
  });
  tx();

  res.redirect("/weekly-report");
});

app.post("/weekly-report/:id", (req, res) => {
  const outlet = db.prepare("SELECT id FROM outlets WHERE id = ?").get(req.params.id);
  if (!outlet) {
    res.status(404).send("Outlet not found");
    return;
  }

  const weekStart = weeklyReportStartDate();
  const assignedStaff = cleanText(req.body.assigned_staff);
  const status = cleanText(req.body.status) || "follow-up";
  const note = cleanText(req.body.note);

  db.prepare(`
    INSERT INTO follow_ups (outlet_id, week_start, proposed_date, status, note, assigned_staff)
    SELECT id, ?, next_due_date, ?, ?, ?
    FROM outlets
    WHERE id = ?
    ON CONFLICT(outlet_id, week_start) DO UPDATE SET
      status = excluded.status,
      note = excluded.note,
      assigned_staff = excluded.assigned_staff,
      updated_at = datetime('now')
  `).run(weekStart, status, note, assignedStaff, req.params.id);

  db.prepare(`
    UPDATE outlets
    SET assigned_staff = ?, status = ?, updated_at = datetime('now')
    WHERE id = ?
  `).run(assignedStaff, status, req.params.id);

  res.redirect("/weekly-report");
});

app.get("/follow-ups", (req, res) => {
  const items = db.prepare(`
    SELECT f.id, f.week_start, f.proposed_date, f.status, f.note, f.last_emailed_at, f.assigned_staff,
           o.id AS outlet_id, o.outlet_name, o.contact_name, o.email, o.phone
    FROM follow_ups f
    JOIN outlets o ON o.id = f.outlet_id
    WHERE f.status IN ('open','emailed','awaiting-reply')
    ORDER BY date(f.proposed_date) ASC, o.outlet_name COLLATE NOCASE ASC
  `).all();

  res.send(layout("Follow-Ups", `
    <section class="panel">
      <div class="panel-header">
        <h1>Follow-Up Queue</h1>
        <a class="button button-secondary" href="/weekly-report">Run weekly list</a>
      </div>
      ${items.length ? `
        <div class="card-list">
          ${items.map((row) => `
            <article class="follow-card">
              <div>
                <p class="eyebrow">${formatDate(row.week_start)}</p>
                <h2><a href="/outlets/${row.outlet_id}">${escapeHtml(row.outlet_name)}</a></h2>
                <p>${escapeHtml(row.contact_name || row.email || row.phone || "No contact set")}</p>
                <p>Due: <strong>${formatDate(row.proposed_date)}</strong></p>
                <p>Assigned: <strong>${escapeHtml(row.assigned_staff || "Unassigned")}</strong></p>
                <p>Status: ${statusBadge(row.status)}</p>
              </div>
              <form method="post" action="/follow-ups/${row.id}" class="stack-form compact">
                <label>Assigned staff
                  <input type="text" name="assigned_staff" value="${escapeHtml(row.assigned_staff || "")}" />
                </label>
                <label>Status
                  <select name="status">
                    ${jobStatusOptions(row.status)}
                  </select>
                </label>
                <label>Note
                  <textarea name="note" rows="3">${escapeHtml(row.note || "")}</textarea>
                </label>
                <label>Email subject
                  <input type="text" name="email_subject" value="Next stocktake date for ${escapeHtml(row.outlet_name)}" />
                </label>
                <label>Email body
                  <textarea name="email_body" rows="5">${escapeHtml(defaultEmailBody(row))}</textarea>
                </label>
                <div class="inline-actions">
                  <button type="submit" name="action" value="save">Save</button>
                  <button type="submit" name="action" value="mark-emailed">Mark emailed</button>
                </div>
              </form>
            </article>
          `).join("")}
        </div>
      ` : `<p>No open follow-ups.</p>`}
    </section>
  `));
});

app.post("/follow-ups/:id", (req, res) => {
  const followUp = db.prepare("SELECT * FROM follow_ups WHERE id = ?").get(req.params.id);
  if (!followUp) {
    res.status(404).send("Follow-up not found");
    return;
  }

  const status = String(req.body.status || "open");
  const note = String(req.body.note || "").trim();
  const assignedStaff = String(req.body.assigned_staff || "").trim();
  const action = String(req.body.action || "save");
  const lastEmailedAt = action === "mark-emailed" ? new Date().toISOString() : followUp.last_emailed_at;
  const nextStatus = action === "mark-emailed" ? "emailed" : status;

  db.prepare(`
    UPDATE follow_ups
    SET status = ?, note = ?, assigned_staff = ?, last_emailed_at = ?, updated_at = datetime('now')
    WHERE id = ?
  `).run(nextStatus, note, assignedStaff, lastEmailedAt, req.params.id);

  db.prepare("UPDATE outlets SET status = ?, assigned_staff = ?, updated_at = datetime('now') WHERE id = ?").run(
    nextStatus === "booked" ? "booked" : "follow-up",
    assignedStaff,
    followUp.outlet_id,
  );

  const subject = String(req.body.email_subject || "").trim();
  const body = String(req.body.email_body || "").trim();
  if (subject || body) {
    db.prepare(`
      INSERT INTO activity_log (outlet_id, action_type, action_date, detail)
      VALUES (?, 'follow-up-note', ?, ?)
    `).run(followUp.outlet_id, todayIso(), [subject, body].filter(Boolean).join("\n\n"));
  }

  res.redirect("/follow-ups");
});

app.get("/import", (req, res) => {
  res.send(layout("Import", `
    <section class="panel split">
      <div>
        <h1>Import Outlet Data</h1>
        <p>Browse for an Excel or CSV file and import the outlet data directly from your computer.</p>
        <form method="post" action="/import/upload" class="stack-form" enctype="multipart/form-data">
          <label>Outlet file
            <input type="file" name="outlet_file" accept=".xlsx,.xls,.csv" required />
          </label>
          <button type="submit">Import file</button>
        </form>
        <hr class="section-rule" />
        <p>Legacy import: use your current timetable workbook and stock report paths.</p>
        <form method="post" action="/import" class="stack-form">
          <label>Timetable workbook path
            <input type="text" name="timetable_path" value="${escapeHtml(DEFAULT_TIMETABLE)}" />
          </label>
          <label>Stock report path
            <input type="text" name="stock_report_path" value="${escapeHtml(DEFAULT_STOCK_REPORT)}" />
          </label>
          <button type="submit">Import now</button>
        </form>
      </div>
      <div>
        <h2>What gets imported</h2>
        <ul class="plain-list">
          <li>Excel .xlsx / .xls or CSV via file browse</li>
          <li>Outlet name and phone</li>
          <li>Frequency text and year end</li>
          <li>Liquor date and stocktake date due</li>
          <li>Any comments from the latest timetable tab</li>
          <li>First email address found in the notes, where available</li>
        </ul>
      </div>
    </section>
  `));
});

app.post("/import", (req, res) => {
  const timetablePath = String(req.body.timetable_path || DEFAULT_TIMETABLE).trim();
  const stockReportPath = String(req.body.stock_report_path || DEFAULT_STOCK_REPORT).trim();
  importFromWorkbooks({ timetablePath, stockReportPath });
  res.redirect("/outlets");
});

app.post("/import/upload", upload.single("outlet_file"), (req, res) => {
  if (!req.file) {
    res.status(400).send("No file uploaded");
    return;
  }

  try {
    importFromOutletFile(req.file.path, req.file.originalname);
    res.redirect("/outlets");
  } finally {
    fs.rmSync(req.file.path, { force: true });
  }
});

if (require.main === module) {
  app.listen(PORT, () => {
    console.log(`Timetable app running at http://localhost:${PORT}`);
  });
}

function initDb() {
  db.exec(`
    CREATE TABLE IF NOT EXISTS outlets (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      outlet_code TEXT DEFAULT '',
      outlet_name TEXT NOT NULL UNIQUE,
      liquor_id TEXT DEFAULT '',
      liquor_day TEXT DEFAULT '',
      assigned_staff TEXT DEFAULT '',
      phone TEXT DEFAULT '',
      email TEXT DEFAULT '',
      contact_name TEXT DEFAULT '',
      preferred_days TEXT DEFAULT '',
      frequency_value TEXT DEFAULT '',
      frequency_unit TEXT DEFAULT '',
      contact_notes TEXT DEFAULT '',
      frequency_text TEXT DEFAULT '',
      year_end TEXT DEFAULT '',
      last_stocktake_date TEXT,
      next_due_date TEXT,
      status TEXT DEFAULT 'active',
      comments TEXT DEFAULT '',
      source TEXT DEFAULT 'manual',
      created_at TEXT DEFAULT (datetime('now')),
      updated_at TEXT DEFAULT (datetime('now'))
    );

    CREATE TABLE IF NOT EXISTS follow_ups (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      outlet_id INTEGER NOT NULL,
      week_start TEXT NOT NULL,
      proposed_date TEXT,
      assigned_staff TEXT DEFAULT '',
      status TEXT DEFAULT 'open',
      note TEXT DEFAULT '',
      last_emailed_at TEXT,
      created_at TEXT DEFAULT (datetime('now')),
      updated_at TEXT DEFAULT (datetime('now')),
      UNIQUE(outlet_id, week_start),
      FOREIGN KEY(outlet_id) REFERENCES outlets(id)
    );

    CREATE TABLE IF NOT EXISTS activity_log (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      outlet_id INTEGER NOT NULL,
      action_type TEXT NOT NULL,
      action_date TEXT NOT NULL,
      detail TEXT DEFAULT '',
      created_at TEXT DEFAULT (datetime('now')),
      FOREIGN KEY(outlet_id) REFERENCES outlets(id)
    );

    CREATE TABLE IF NOT EXISTS outlet_notes (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      outlet_id INTEGER NOT NULL,
      note_title TEXT DEFAULT '',
      note_body TEXT NOT NULL,
      created_at TEXT DEFAULT (datetime('now')),
      updated_at TEXT DEFAULT (datetime('now')),
      FOREIGN KEY(outlet_id) REFERENCES outlets(id)
    );
  `);

  ensureColumn("outlets", "outlet_code", "TEXT DEFAULT ''");
  ensureColumn("outlets", "liquor_id", "TEXT DEFAULT ''");
  ensureColumn("outlets", "liquor_day", "TEXT DEFAULT ''");
  ensureColumn("outlets", "assigned_staff", "TEXT DEFAULT ''");
  ensureColumn("outlets", "preferred_days", "TEXT DEFAULT ''");
  ensureColumn("outlets", "frequency_value", "TEXT DEFAULT ''");
  ensureColumn("outlets", "frequency_unit", "TEXT DEFAULT ''");
  ensureColumn("follow_ups", "assigned_staff", "TEXT DEFAULT ''");
  backfillOutletFields();
}

function ensureColumn(tableName, columnName, definition) {
  const columns = db.prepare(`PRAGMA table_info(${tableName})`).all();
  if (!columns.some((column) => column.name === columnName)) {
    db.exec(`ALTER TABLE ${tableName} ADD COLUMN ${columnName} ${definition}`);
  }
}

function backfillOutletFields() {
  const outlets = db.prepare(`
    SELECT id, frequency_text, contact_notes, preferred_days, frequency_value, frequency_unit, last_stocktake_date
    FROM outlets
  `).all();
  const update = db.prepare(`
    UPDATE outlets
    SET preferred_days = @preferred_days,
        frequency_value = @frequency_value,
        frequency_unit = @frequency_unit,
        next_due_date = @next_due_date
    WHERE id = @id
  `);
  const tx = db.transaction(() => {
    for (const outlet of outlets) {
      const preferredDays = outlet.preferred_days || extractNoteValue(outlet.contact_notes, "Preferred Days");
      const split = (outlet.frequency_value || outlet.frequency_unit)
        ? { value: outlet.frequency_value || "", unit: outlet.frequency_unit || "months" }
        : splitFrequency(outlet.frequency_text);
      update.run({
        id: outlet.id,
        preferred_days: preferredDays,
        frequency_value: split.value,
        frequency_unit: split.unit,
        next_due_date: computeDueDate(outlet.last_stocktake_date, outlet.frequency_text, split.value, split.unit),
      });
    }
  });
  tx();
}

function importFromWorkbooks({ timetablePath, stockReportPath }) {
  if (!fs.existsSync(timetablePath)) {
    throw new Error(`Timetable workbook not found: ${timetablePath}`);
  }
  if (!fs.existsSync(stockReportPath)) {
    throw new Error(`Stock report not found: ${stockReportPath}`);
  }

  const timetableWorkbook = XLSX.readFile(timetablePath, { cellDates: true });
  const stockWorkbook = XLSX.readFile(stockReportPath, { cellDates: true });
  const latestSheetName = findLatestSheetName(timetableWorkbook);
  const commentsMap = extractCommentsMap(timetableWorkbook.Sheets[latestSheetName]);
  const stockRows = XLSX.utils.sheet_to_json(stockWorkbook.Sheets[stockWorkbook.SheetNames[0]], {
    raw: true,
    defval: "",
  });

  const insert = db.prepare(`
    INSERT INTO outlets (
      outlet_code, outlet_name, liquor_id, liquor_day, phone, email, contact_name, preferred_days,
      frequency_value, frequency_unit, contact_notes, frequency_text, year_end, last_stocktake_date,
      next_due_date, status, comments, source, updated_at
    ) VALUES (
      @outlet_code, @outlet_name, @liquor_id, @liquor_day, @phone, @email, @contact_name, @preferred_days,
      @frequency_value, @frequency_unit, @contact_notes, @frequency_text, @year_end, @last_stocktake_date,
      @next_due_date, 'active', @comments, 'excel-import', datetime('now')
    )
    ON CONFLICT(outlet_name) DO UPDATE SET
      outlet_code = excluded.outlet_code,
      liquor_id = excluded.liquor_id,
      liquor_day = excluded.liquor_day,
      phone = excluded.phone,
      email = CASE WHEN trim(excluded.email) <> '' THEN excluded.email ELSE outlets.email END,
      contact_name = CASE WHEN trim(excluded.contact_name) <> '' THEN excluded.contact_name ELSE outlets.contact_name END,
      preferred_days = excluded.preferred_days,
      frequency_value = excluded.frequency_value,
      frequency_unit = excluded.frequency_unit,
      contact_notes = excluded.contact_notes,
      frequency_text = excluded.frequency_text,
      year_end = excluded.year_end,
      last_stocktake_date = excluded.last_stocktake_date,
      next_due_date = excluded.next_due_date,
      comments = excluded.comments,
      source = excluded.source,
      updated_at = datetime('now')
  `);

  const tx = db.transaction(() => {
    for (const row of stockRows) {
      if (!row.OutletName) {
        continue;
      }
      const period = cleanText(row.Period);
      const comments = commentsMap.get(normalizeName(row.OutletName)) || "";
      const combinedNotes = [period, comments].filter(Boolean).join("\n\n");
      const email = extractFirstEmail(combinedNotes);
      const lastStocktake = parseExcelDate(row.LiquorDate);
      const frequency = splitFrequency(period);
      insert.run({
        outlet_code: cleanText(row.OutletID),
        outlet_name: cleanText(row.OutletName),
        liquor_id: cleanText(row.LiquorID),
        liquor_day: cleanText(row.LiquorDay),
        phone: cleanText(row.Telephone),
        email,
        contact_name: "",
        preferred_days: "",
        frequency_value: frequency.value,
        frequency_unit: frequency.unit,
        contact_notes: combinedNotes,
        frequency_text: period,
        year_end: extractYearEnd(period),
        last_stocktake_date: lastStocktake,
        next_due_date: computeDueDate(lastStocktake, period),
        comments,
      });
    }
  });

  tx();
}

function importFromOutletFile(filePath, originalName = "") {
  if (!fs.existsSync(filePath)) {
    throw new Error(`Uploaded file not found: ${filePath}`);
  }

  const extension = path.extname(originalName || filePath).toLowerCase();
  const workbook = XLSX.readFile(filePath, { cellDates: true, raw: true, codepage: 65001 });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const rows = extension === ".csv"
    ? XLSX.utils.sheet_to_json(sheet, { raw: false, defval: "" })
    : XLSX.utils.sheet_to_json(sheet, { raw: true, defval: "" });

  importOutletRows(rows);
}

function importOutletRows(rows) {
  const insert = db.prepare(`
    INSERT INTO outlets (
      outlet_code, outlet_name, liquor_id, liquor_day, phone, email, contact_name, preferred_days,
      frequency_value, frequency_unit, assigned_staff, contact_notes, frequency_text, year_end, last_stocktake_date,
      next_due_date, status, comments, source, updated_at
    ) VALUES (
      @outlet_code, @outlet_name, @liquor_id, @liquor_day, @phone, @email, @contact_name, @preferred_days,
      @frequency_value, @frequency_unit, @assigned_staff, @contact_notes, @frequency_text, @year_end, @last_stocktake_date,
      @next_due_date, @status, @comments, 'file-import', datetime('now')
    )
    ON CONFLICT(outlet_name) DO UPDATE SET
      outlet_code = excluded.outlet_code,
      liquor_id = excluded.liquor_id,
      liquor_day = excluded.liquor_day,
      phone = excluded.phone,
      email = excluded.email,
      contact_name = excluded.contact_name,
      preferred_days = excluded.preferred_days,
      frequency_value = excluded.frequency_value,
      frequency_unit = excluded.frequency_unit,
      assigned_staff = excluded.assigned_staff,
      contact_notes = excluded.contact_notes,
      frequency_text = excluded.frequency_text,
      year_end = excluded.year_end,
      last_stocktake_date = excluded.last_stocktake_date,
      next_due_date = excluded.next_due_date,
      status = excluded.status,
      comments = excluded.comments,
      source = excluded.source,
      updated_at = datetime('now')
  `);

  const tx = db.transaction(() => {
    for (const rawRow of rows) {
      const row = normalizeImportedRow(rawRow);
      if (!row.outlet_name) {
        continue;
      }
      insert.run(row);
    }
  });

  tx();
}

function normalizeImportedRow(rawRow) {
  const get = (...keys) => {
    for (const key of keys) {
      const value = rawRow[key];
      if (value !== undefined && value !== null && String(value).trim() !== "") {
        return value;
      }
    }
    return "";
  };

  const frequencyValue = cleanText(get("Frequency Value", "Months", "Weeks", "Annual", "Days"));
  const explicitFrequencyUnit = inferFrequencyUnit(rawRow);
  const fallbackFrequencyText = cleanText(get("Frequency", "Period"));
  const frequencyText = buildImportedFrequencyText(rawRow, fallbackFrequencyText);
  const split = frequencyText ? splitFrequency(frequencyText) : { value: frequencyValue, unit: explicitFrequencyUnit };
  const liquorDate = parseFlexibleDate(get("Liquor Date", "LiquorDate", "Last Stocktake", "last_stocktake_date"));

  return {
    outlet_code: cleanText(get("Outlet ID", "OutletID", "outlet_code")),
    outlet_name: cleanText(get("Outlet Name", "OutletName", "outlet_name")),
    liquor_id: cleanText(get("Liquor ID", "LiquorID", "liquor_id")),
    liquor_day: cleanText(get("Liquor Day", "LiquorDay", "liquor_day")),
    phone: cleanText(get("Telephone Number", "Telephone", "phone")),
    email: cleanImportedEmails(get("Email Address", "Email", "email")),
    contact_name: cleanText(get("Contact Name", "name", "contact_name")),
    preferred_days: cleanText(get("Days", "preferred_days")),
    frequency_value: split.value || cleanText(frequencyValue),
    frequency_unit: split.unit || explicitFrequencyUnit || "months",
    assigned_staff: cleanText(get("Assigned Staff", "assigned_staff")),
    contact_notes: cleanText(get("Contact Notes", "contact_notes")),
    frequency_text: frequencyText || buildFrequencyText(split.value, split.unit, ""),
    year_end: cleanText(get("YE", "Year End", "year_end")),
    last_stocktake_date: liquorDate,
    next_due_date: computeDueDate(liquorDate, frequencyText, split.value, split.unit),
    status: cleanText(get("Job Status", "status")) || "active",
    comments: cleanText(get("Comments", "comments")),
  };
}

function buildImportedFrequencyText(rawRow, fallback) {
  const months = cleanText(rawRow.Months);
  const weeks = cleanText(rawRow.Weeks);
  const annual = cleanText(rawRow.Annual);
  const days = cleanText(rawRow.Days);
  if (months && Number(months) > 0) {
    return `${months} Monthly`;
  }
  if (weeks && Number(weeks) > 0) {
    return `${weeks} Weekly`;
  }
  if (annual && Number(annual) > 0) {
    return "Annual";
  }
  if (fallback) {
    return fallback;
  }
  if (days && /^\d+$/.test(days)) {
    return `${days} Daily`;
  }
  return "";
}

function inferFrequencyUnit(rawRow) {
  if (Number(rawRow.Weeks) > 0) {
    return "weeks";
  }
  if (Number(rawRow.Months) > 0) {
    return "months";
  }
  if (Number(rawRow.Annual) > 0) {
    return "annual";
  }
  return "";
}

function cleanImportedEmails(value) {
  const matches = String(value || "").match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/ig);
  return matches ? matches.join(", ") : "";
}

function parseFlexibleDate(value) {
  return parseExcelDate(value) || sanitizeDate(value);
}

function findLatestSheetName(workbook) {
  const candidates = workbook.SheetNames.filter((name) => /outlets report/i.test(name));
  if (!candidates.length) {
    throw new Error("No timetable sheet found.");
  }

  const ranked = candidates.map((name, index) => {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[name], {
      header: 1,
      raw: true,
      defval: "",
      blankrows: false,
    });
    return {
      name,
      index,
      stamp: parseExcelDate(rows[0]?.[2]) || parseExcelDate(rows[0]?.[1]),
      sequence: Number((name.match(/\((\d+)\)/) || [])[1] || 0),
    };
  });

  ranked.sort((a, b) => {
    const aTime = a.stamp ? new Date(a.stamp).getTime() : -1;
    const bTime = b.stamp ? new Date(b.stamp).getTime() : -1;
    if (aTime !== bTime) {
      return aTime - bTime;
    }
    if (a.sequence !== b.sequence) {
      return a.sequence - b.sequence;
    }
    return a.index - b.index;
  });

  return ranked[ranked.length - 1].name;
}

function extractCommentsMap(sheet) {
  const rows = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    raw: true,
    defval: "",
    blankrows: false,
  });
  const map = new Map();
  for (let i = 3; i < rows.length; i += 1) {
    const row = rows[i];
    if (!row[1]) {
      continue;
    }
    map.set(normalizeName(row[1]), cleanText(row[7]));
  }
  return map;
}

function outletPayload(body) {
  const frequencyValue = cleanText(body.frequency_value);
  const frequencyUnit = cleanText(body.frequency_unit).toLowerCase();
  const frequencyText = buildFrequencyText(frequencyValue, frequencyUnit, cleanText(body.frequency_text));
  const liquorDate = sanitizeDate(body.last_stocktake_date);
  return {
    outlet_code: cleanText(body.outlet_code),
    outlet_name: cleanText(body.outlet_name),
    liquor_id: cleanText(body.liquor_id),
    liquor_day: cleanText(body.liquor_day),
    phone: cleanText(body.phone),
    email: cleanText(body.email),
    contact_name: cleanText(body.contact_name),
    preferred_days: cleanText(body.preferred_days),
    frequency_value: frequencyValue,
    frequency_unit: frequencyUnit,
    assigned_staff: cleanText(body.assigned_staff),
    contact_notes: cleanText(body.contact_notes),
    frequency_text: frequencyText,
    year_end: cleanText(body.year_end),
    last_stocktake_date: liquorDate,
    next_due_date: computeDueDate(liquorDate, frequencyText, frequencyValue, frequencyUnit),
    status: cleanText(body.status) || "active",
    comments: cleanText(body.comments),
  };
}

function sanitizeDate(value) {
  const date = String(value || "").trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(date) ? date : null;
}

function computeDueDate(dateValue, frequencyText, frequencyValue = "", frequencyUnit = "") {
  const base = parseIsoLikeDate(dateValue);
  if (!base) {
    return null;
  }

  const structuredValue = Number(frequencyValue);
  const structuredUnit = cleanText(frequencyUnit).toLowerCase();
  if (!Number.isNaN(structuredValue) && structuredValue > 0) {
    if (structuredUnit === "weeks") {
      return addDaysIso(base, structuredValue * 7);
    }
    if (structuredUnit === "months") {
      return addMonthsIso(base, structuredValue);
    }
    if (structuredUnit === "annual") {
      return addMonthsIso(base, structuredValue * 12);
    }
  }

  const text = cleanText(frequencyText).toLowerCase();

  const weekMatch = text.match(/(\d+)\s*(?:\/\s*\d+\s*)?week(?:ly|s)?/i);
  if (weekMatch) {
    return addDaysIso(base, Number(weekMatch[1]) * 7);
  }

  const monthMatch = text.match(/(\d+)\s*month(?:ly|s)?/i);
  if (monthMatch) {
    return addMonthsIso(base, Number(monthMatch[1]));
  }

  if (text.includes("monthly")) {
    return addMonthsIso(base, 1);
  }
  if (text.includes("annual") || text.includes("annually")) {
    return addMonthsIso(base, 12);
  }
  return null;
}

function splitFrequency(text) {
  const cleaned = cleanText(text);
  const weekly = cleaned.match(/(\d+)\s*(?:\/\s*\d+\s*)?week(?:ly|s)?/i);
  if (weekly) {
    return { value: weekly[1], unit: "weeks" };
  }
  const monthly = cleaned.match(/(\d+)\s*month(?:ly|s)?/i);
  if (monthly) {
    return { value: monthly[1], unit: "months" };
  }
  if (/annual|annually/i.test(cleaned)) {
    return { value: "1", unit: "annual" };
  }
  return { value: "", unit: "months" };
}

function buildFrequencyText(value, unit, fallback) {
  if (value && unit) {
    const number = Number(value);
    if (!Number.isNaN(number) && number > 0) {
      if (unit === "annual") {
        return number === 1 ? "Annual" : `${number} Annual`;
      }
      const label = unit === "weeks" ? "Weekly" : "Monthly";
      return `${number} ${label}`;
    }
  }
  return fallback;
}

function parseExcelDate(value) {
  if (!value) {
    return null;
  }
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return isoDate(value);
  }
  if (typeof value === "number") {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (!parsed) {
      return null;
    }
    return isoDate(new Date(parsed.y, parsed.m - 1, parsed.d));
  }
  if (typeof value === "string") {
    const trimmed = value.trim();
    if (!trimmed) {
      return null;
    }
    const direct = new Date(trimmed);
    if (!Number.isNaN(direct.getTime())) {
      return isoDate(direct);
    }
    const match = trimmed.match(/^(\d{1,2})[-/](\d{1,2}|[A-Za-z]{3,9})[-/](\d{2,4})$/);
    if (match) {
      const day = Number(match[1]);
      const month = parseMonth(match[2]);
      const year = match[3].length === 2 ? 2000 + Number(match[3]) : Number(match[3]);
      if (month !== null) {
        return isoDate(new Date(year, month, day));
      }
    }
  }
  return null;
}

function parseMonth(value) {
  if (/^\d+$/.test(value)) {
    return Number(value) - 1;
  }
  const lookup = {
    jan: 0, january: 0, feb: 1, february: 1, mar: 2, march: 2,
    apr: 3, april: 3, may: 4, jun: 5, june: 5, jul: 6, july: 6,
    aug: 7, august: 7, sep: 8, sept: 8, september: 8,
    oct: 9, october: 9, nov: 10, november: 10, dec: 11, december: 11,
  };
  return Object.prototype.hasOwnProperty.call(lookup, String(value).toLowerCase())
    ? lookup[String(value).toLowerCase()]
    : null;
}

function parseIsoLikeDate(value) {
  const date = sanitizeDate(value);
  if (!date) {
    return null;
  }
  const [year, month, day] = date.split("-").map(Number);
  return new Date(year, month - 1, day);
}

function addDaysIso(date, days) {
  const result = new Date(date);
  result.setDate(result.getDate() + days);
  return isoDate(result);
}

function addMonthsIso(date, months) {
  const result = new Date(date);
  const originalDay = result.getDate();
  result.setMonth(result.getMonth() + months);
  if (result.getDate() < originalDay) {
    result.setDate(0);
  }
  return isoDate(result);
}

function isoDate(date) {
  return [
    date.getFullYear(),
    String(date.getMonth() + 1).padStart(2, "0"),
    String(date.getDate()).padStart(2, "0"),
  ].join("-");
}

function extractYearEnd(text) {
  const match = cleanText(text).match(/\bYE\s*([A-Z]{3,4}|[A-Za-z]+)\b/i);
  return match ? match[1].toUpperCase() : "";
}

function extractFirstEmail(text) {
  const match = cleanText(text).match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i);
  return match ? match[0] : "";
}

function extractNoteValue(text, label) {
  const match = cleanText(text).match(new RegExp(`${label}:\\s*(.+)`, "i"));
  return match ? match[1].trim() : "";
}

function normalizeName(value) {
  return cleanText(value).toLowerCase();
}

function cleanText(value) {
  return String(value || "").replace(/\r/g, "\n").replace(/\s+\n/g, "\n").trim();
}

function weeklyReportStartDate() {
  const now = new Date();
  const day = now.getDay();
  const delta = day === 0 ? -6 : 1 - day;
  const weekStart = new Date(now);
  weekStart.setDate(now.getDate() + delta);
  return isoDate(weekStart);
}

function todayIso() {
  return isoDate(new Date());
}

function defaultEmailBody(row) {
  const name = row.contact_name || "Hi";
  return `${name},\n\nYour next proposed stocktake date is ${formatDate(row.proposed_date)}.\n\nPlease let us know if that date works for you.\n\nRegards,`;
}

function jobStatuses() {
  return ["open", "active", "follow-up", "emailed", "awaiting-reply", "booked", "completed", "paused", "closed"];
}

function jobStatusOptions(current) {
  return jobStatuses()
    .map((value) => `<option value="${value}" ${value === current ? "selected" : ""}>${value}</option>`)
    .join("");
}

function statusOptions(current) {
  return jobStatusOptions(current);
}

function layout(title, content) {
  return `
    <!doctype html>
    <html lang="en">
      <head>
        <meta charset="utf-8" />
        <meta name="viewport" content="width=device-width, initial-scale=1" />
        <title>${escapeHtml(title)} | Timetable</title>
        <link rel="stylesheet" href="/static/styles.css" />
      </head>
      <body>
        <div class="shell">
          <aside class="sidebar">
            <a class="brand" href="/">Timetable</a>
            <nav>
              <a href="/">Dashboard</a>
              <a href="/outlets">Outlets</a>
              <a href="/follow-ups">Follow-Ups</a>
              <a href="/weekly-report">Weekly Report</a>
              <a href="/import">Import</a>
            </nav>
            <form method="post" action="/logout" class="logout-form">
              <button type="submit" class="button button-secondary logout-button">Log out</button>
            </form>
          </aside>
          <main class="main">${content}</main>
        </div>
      </body>
    </html>
  `;
}

function loginPage(invalid) {
  return `
    <!doctype html>
    <html lang="en">
      <head>
        <meta charset="utf-8" />
        <meta name="viewport" content="width=device-width, initial-scale=1" />
        <title>Login | Timetable</title>
        <link rel="stylesheet" href="/static/styles.css" />
      </head>
      <body>
        <main class="login-shell">
          <section class="login-card">
            <p class="eyebrow">Timetable</p>
            <h1>Sign in</h1>
            <p class="muted-copy">Use your app login to access the scheduling system.</p>
            ${invalid ? `<p class="login-error">Incorrect username or password.</p>` : ""}
            <form method="post" action="/login" class="stack-form">
              <label>Username
                <input type="text" name="username" autocomplete="username" required />
              </label>
              <label>Password
                <input type="password" name="password" autocomplete="current-password" required />
              </label>
              <button type="submit">Login</button>
            </form>
          </section>
        </main>
      </body>
    </html>
  `;
}

function renderOutletForm(outlet, action, buttonLabel) {
  return `
    <section class="panel">
      <div class="panel-header">
        <h1>${escapeHtml(outlet.outlet_name || "Outlet")}</h1>
      </div>
      <form method="post" action="${action}" class="stack-form grid-form">
        <label>Outlet ID
          <input type="text" name="outlet_code" value="${escapeHtml(outlet.outlet_code || "")}" />
        </label>
        <label>Outlet name
          <input type="text" name="outlet_name" required value="${escapeHtml(outlet.outlet_name || "")}" />
        </label>
        <label>Liquor ID
          <input type="text" name="liquor_id" value="${escapeHtml(outlet.liquor_id || "")}" />
        </label>
        <label>Liquor day
          <input type="text" name="liquor_day" value="${escapeHtml(outlet.liquor_day || "")}" />
        </label>
        <label>Phone
          <input type="text" name="phone" value="${escapeHtml(outlet.phone || "")}" />
        </label>
        <label>Email
          <input type="email" name="email" value="${escapeHtml(outlet.email || "")}" />
        </label>
        <label>Contact name
          <input type="text" name="contact_name" value="${escapeHtml(outlet.contact_name || "")}" />
        </label>
        <label>Assigned staff
          <input type="text" name="assigned_staff" value="${escapeHtml(outlet.assigned_staff || "")}" />
        </label>
        <label>Days
          <input type="text" name="preferred_days" value="${escapeHtml(outlet.preferred_days || "")}" />
        </label>
        <label>Frequency value
          <input type="text" name="frequency_value" value="${escapeHtml(outlet.frequency_value || "")}" />
        </label>
        <label>Frequency unit
          <select name="frequency_unit">
            ${["months", "weeks", "annual"].map((value) => `<option value="${value}" ${value === (outlet.frequency_unit || "months") ? "selected" : ""}>${value}</option>`).join("")}
          </select>
        </label>
        <label>Frequency text
          <input type="text" name="frequency_text" value="${escapeHtml(outlet.frequency_text || "")}" />
        </label>
        <label>Year end
          <input type="text" name="year_end" value="${escapeHtml(outlet.year_end || "")}" />
        </label>
        <label>Last stocktake
          <input type="date" name="last_stocktake_date" value="${escapeHtml(outlet.last_stocktake_date || "")}" />
        </label>
        <label>Stocktake Date Due
          <input type="date" name="next_due_date" value="${escapeHtml(outlet.next_due_date || "")}" readonly />
        </label>
        <label>Status
          <select name="status">
            ${jobStatusOptions(outlet.status || "active")}
          </select>
        </label>
        <label class="wide">Contact notes
          <textarea name="contact_notes" rows="5">${escapeHtml(outlet.contact_notes || "")}</textarea>
        </label>
        <label class="wide">Comments
          <textarea name="comments" rows="4">${escapeHtml(outlet.comments || "")}</textarea>
        </label>
        <div class="wide inline-actions">
          <button type="submit">${buttonLabel}</button>
        </div>
      </form>
    </section>
  `;
}

function renderTable(rows, columns, emptyMessage) {
  if (!rows.length) {
    return `<p>${escapeHtml(emptyMessage)}</p>`;
  }
  return `
    <div class="table-wrap">
      <table>
        <thead>
          <tr>${columns.map(([label]) => `<th>${escapeHtml(label)}</th>`).join("")}</tr>
        </thead>
        <tbody>
          ${rows.map((row) => `
            <tr>${columns.map(([, render]) => `<td>${render(row)}</td>`).join("")}</tr>
          `).join("")}
        </tbody>
      </table>
    </div>
  `;
}

function statCard(label, value) {
  return `
    <article class="stat-card">
      <p>${escapeHtml(label)}</p>
      <strong>${escapeHtml(String(value))}</strong>
    </article>
  `;
}

function outletTabs(outletId, activeTab) {
  const tabs = [
    ["details", "Details"],
    ["activity", "Activity"],
    ["notes", "Notes"],
    ["follow-ups", "Follow-Ups"],
  ];
  return tabs.map(([value, label]) => `
    <a class="tab-link ${value === activeTab ? "tab-link-active" : ""}" href="/outlets/${outletId}?tab=${value}">${label}</a>
  `).join("");
}

function displayFrequency(row) {
  if (row.frequency_value && row.frequency_unit) {
    return `${row.frequency_value} ${row.frequency_unit}`;
  }
  return row.frequency_text || "";
}

function statusBadge(status) {
  return `<span class="status status-${escapeHtml(status)}">${escapeHtml(status)}</span>`;
}

function formatDate(value) {
  if (!value) {
    return "";
  }
  const date = parseIsoLikeDate(value);
  if (!date) {
    return escapeHtml(String(value));
  }
  return date.toLocaleDateString("en-GB", { day: "2-digit", month: "short", year: "numeric" });
}

function formatDateTime(value) {
  if (!value) {
    return "";
  }
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) {
    return escapeHtml(String(value));
  }
  return date.toLocaleString("en-GB", {
    day: "2-digit",
    month: "short",
    year: "numeric",
    hour: "2-digit",
    minute: "2-digit",
  });
}

function sendCsv(res, filename, rows) {
  const csv = toCsv(rows);
  res.setHeader("Content-Type", "text/csv; charset=utf-8");
  res.setHeader("Content-Disposition", `attachment; filename="${filename}"`);
  res.send(csv);
}

function toCsv(rows) {
  if (!rows.length) {
    return "";
  }
  const headers = Object.keys(rows[0]);
  const lines = [
    headers.map(csvCell).join(","),
    ...rows.map((row) => headers.map((header) => csvCell(row[header])).join(",")),
  ];
  return lines.join("\n");
}

function csvCell(value) {
  const text = String(value ?? "");
  if (/[",\n]/.test(text)) {
    return `"${text.replace(/"/g, "\"\"")}"`;
  }
  return text;
}

function buildAuthToken() {
  return crypto
    .createHash("sha256")
    .update(`${APP_USERNAME}:${APP_PASSWORD}:${AUTH_SECRET}`)
    .digest("hex");
}

function parseCookies(cookieHeader) {
  return cookieHeader
    .split(";")
    .map((part) => part.trim())
    .filter(Boolean)
    .reduce((acc, part) => {
      const index = part.indexOf("=");
      if (index === -1) {
        return acc;
      }
      const key = part.slice(0, index);
      const value = part.slice(index + 1);
      acc[key] = decodeURIComponent(value);
      return acc;
    }, {});
}

function ensureDir(dir) {
  fs.mkdirSync(dir, { recursive: true });
}

function escapeHtml(value) {
  return String(value || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

module.exports = {
  app,
  db,
  importFromWorkbooks,
  computeDueDate,
  weeklyReportStartDate,
};
