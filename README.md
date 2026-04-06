# Opportunity Intelligence Hub

A responsive, no-backend web app to manage and analyze your business opportunities from Excel data.

## What you get

- 📥 Import `.xlsx`, `.xls`, and `.csv`
- 🗂️ Multi-sheet workbook support (switch sheet or combine all)
- ✍️ Excel-like inline table editing for Super Admin + Specialist/Manager (including inline row add)
- 📨 Request-based new opportunity submission for Technologist users (approval workflow)
- 🔎 Search + filters (stage, owner, priority)
- ↕️ Sort table columns
- 📊 KPI dashboard + charts (stage, owner, trend, probability)
- 🧭 App-style tab navigation (Overview / Workbench / Insights / Workflow / Security)
- 🆚 Sheet Compare Mode (side-by-side sheet KPI deltas + stage comparison chart)
- 🧾 Compare report export (CSV + print/PDF friendly report)
- 🔮 Forecast studio (horizon + probability boost + forecast chart)
- 🎯 Forecast scenario presets (Conservative / Base / Aggressive / Custom)
- 🧭 Kanban board with drag-and-drop stage movement
- 💾 Local autosave with undo/redo support
- 📤 Export updated data to XLSX and CSV
- 💱 Currency selector (INR / USD / EUR / GBP / AED)
- 🗜️ Density toggle (comfortable/compact) for tighter data views
- 🎯 Focus mode for exec/demo presentations (hides non-essential controls)
- 🔒 Presentation Lock mode for true read-only demos (blocks all mutating actions)
- 🔐 Inactivity session timeout (super-admin configurable: 15/30/60 minutes)
- 🔑 In-app password controls (self-service change + super-admin reset)
- 🎨 Full-app theme selector (Light / Dark / Midnight / Emerald)
- 📱 Fully responsive UI for mobile, tablet, desktop

## Authentication and roles

- Default super-admin login:
  - Email: `mindbridge.management@mbi.com`
  - Password: available via **Show password** on the login screen (local demo setup)
- Roles:
  - `super_admin` → full control, user management, approvals, direct inline edits
  - `specialist/manager` → review approvals + direct inline opportunity updates
  - `technologist` → cannot directly edit; can submit status/new-opportunity requests for approval
- Security rules:
  - Default super-admin password requires change after first login.
  - New/reset users are marked for password change on next login.
  - Super admin can reset passwords for specialist/manager and technologist users.
  - Super admin can set session timeout policy to 15, 30, or 60 minutes.
  - Active sessions auto-expire based on the selected inactivity policy.
  - Timeout policy updates generate audit notifications for super admin and specialist/manager reviewers.

## Review workflow

1. Technologist submits status/stage change request.
2. Specialist/Manager (or Super Admin) reviews in queue.
3. On approval, opportunity status updates and requester gets notification.
4. On rejection, status stays unchanged and requester gets feedback notification.
5. Technologist can also submit a **new opportunity creation request**; manager/admin approval creates the record.

## Files

- `index.html` — app UI shell
- `styles.css` — responsive design and theme styles
- `app.js` — all business logic, analytics, CRUD, charts, workflow
- `FULL_APP_PROMPT.md` — reusable master prompt/spec for future AI iterations
- `vercel.json` — static deployment configuration

## Run locally

Use any static server (recommended) so `Load Default File` can fetch files from the project root.

Example options:

- VS Code Live Server extension
- `npx serve .`
- `python -m http.server`

Then open the app in browser and:
1. Click **Load Default File** (uses `Business Opportunities.xlsx` in root), or
2. Click **Import Excel/CSV** and choose any spreadsheet.

## Deploy to Vercel

1. Push this folder to a Git repository.
2. Import that repository in Vercel.
3. Framework preset: **Other** (or no framework).
4. Build command: *(none)*
5. Output directory: project root (`.`)
6. Deploy.

That’s it — it’s a static app.

## Keyboard shortcuts

- `Ctrl/Cmd + S` → save to local storage
- `Ctrl/Cmd + Z` → undo
- `Ctrl/Cmd + Shift + Z` or `Ctrl/Cmd + Y` → redo
- `Alt + 1..5` → quick switch between app tabs (Overview, Workbench, Insights, Workflow, Security)
- `Alt + 0` → toggle Focus mode
- `Alt + L` → toggle Presentation Lock mode

## Notes

- Data persists in browser local storage on the same device/browser.
- Charts and KPIs update automatically after every change.
- Import engine auto-adjusts for merged title/header rows in Excel (helps avoid `_EMPTY`-style column noise).
- Import cleanup now also drops placeholder columns such as `__EMPTY*` when they are mostly blank.
- Focus mode is optimized for demos and hides editing-heavy controls/action columns.
- Presentation Lock blocks mutating actions (CRUD, workflow approvals/requests, admin changes, import/reset, undo/redo).
- When Presentation Lock is active, the topbar shows a visible `🔒 Locked` badge and action cells display explicit locked chips.
- Theme selector changes the entire app palette (including cards, charts container styling, and controls) across four presets.
- Forecasting uses close date, current probability, and adjustable uplift to model weighted projections.
- Scenario presets auto-tune forecast horizon and probability uplift for quick what-if analysis.
- Compare mode can export a structured CSV summary and open a print view for PDF download.
- The app uses client-side CDN libraries:
  - SheetJS (`xlsx`) for import/export
  - Chart.js for analytics charts

## Known limitations

- Local storage is browser-specific and not shared across devices.
- Drag-and-drop UX on some mobile browsers can be limited; use stage dropdown on cards as fallback.
- Forecast calculations depend on availability and quality of close-date/value/probability columns.

## Next enhancements (optional)

- Team/user role support with backend
- Cloud sync and authentication
- Custom formula builder for advanced analytics
- AI-assisted data-cleaning and auto-field mapping suggestions
