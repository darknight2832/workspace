# Master Prompt — Business Opportunities Analytics App (HTML/CSS/JS only)

You are a senior frontend engineer and product designer.
Build a production-ready, **responsive**, single-page web app for sales pipeline and business-opportunity analytics.

## Project Goal
Create a clean and intuitive app that helps users:
1. Import and analyze `Business Opportunities.xlsx`
2. Add, edit, delete, and track company opportunities
3. Visualize progress with charts and KPI cards
4. Filter and search quickly
5. Manage stage-based workflow (pipeline/kanban)
6. Export updated data back to Excel/CSV
7. Persist data locally for continuity
8. Compare workbook sheets side-by-side
9. Run forecast what-if scenarios quickly

## Hard Constraints
- Use **only**: HTML, CSS, JavaScript (vanilla)
- No backend
- Must deploy on **Vercel static hosting**
- Mobile-first and fully responsive
- Accessible keyboard and screen-reader friendly UI
- Fast load and smooth interactions

## Data Source and Flexibility
- Main source file: `Business Opportunities.xlsx`
- Support drag-and-drop or manual upload of `.xlsx`/`.xls`/`.csv`
- App must handle unknown/variable column names by using intelligent column mapping.
- If expected columns are missing, app should still work and show guidance.

## Core Features

### 1) Dashboard Overview
- KPI cards:
  - Total opportunities
  - Total pipeline value
  - Weighted pipeline value = sum(value * probability/100)
  - Average win probability
  - Upcoming follow-ups (if date column exists)
  - Closed won vs closed lost (if stage/status exists)
- Last updated timestamp

### 2) Analytics Visualizations
- Stage distribution (Doughnut/Pie)
- Value by owner (Bar)
- Monthly pipeline trend (Line)
- Probability distribution or value buckets (Bar)
- Sheet compare stage chart (Sheet A vs Sheet B)
- Empty-state messages when data insufficient

### 2.1) Sheet Compare Mode
- Allow selecting two sheets from workbook (Sheet A and Sheet B)
- Show KPI deltas (A − B) for:
  - Opportunity count
  - Total pipeline value
  - Weighted value
  - Average probability
- Add quick swap button for A/B
- Disable gracefully when workbook has fewer than 2 sheets
- Add report actions:
  - Export compare summary to CSV
  - Open print-friendly compare report (for Save as PDF)

### 2.2) Forecast Studio
- Scenario presets: Conservative, Base, Aggressive, Custom
- Presets should auto-adjust horizon + probability uplift
- Keep manual slider/horizon edits as Custom scenario
- Forecast chart should show Base vs Adjusted series

### 3) Opportunity Management (CRUD)
- Data table with:
  - Sorting
  - Search
  - Filters (stage, owner, priority)
  - Pagination (if needed)
- Add opportunity modal/form
- Edit existing rows
- Delete row with confirmation
- Bulk actions (optional but preferred)

### 4) Pipeline/Kanban Board
- Columns by stage (Lead, Qualified, Proposal, Negotiation, Closed Won, Closed Lost)
- Cards show company, value, probability, owner
- Drag-and-drop between stages
- Stage change updates table and analytics in real time

### 5) Import/Export & Persistence
- Import Excel/CSV from file input
- Auto-load local `Business Opportunities.xlsx` if available in root
- Multi-sheet support with:
  - single-sheet view
  - combined all-sheets view
- Export current dataset to:
  - `.xlsx`
  - `.csv`
- Save all edits to localStorage
- Provide reset/clear data option

### 6) UX Excellence
- Modern, clean UI
- Light/Dark mode toggle
- Sticky header actions
- Toast notifications for success/error
- Helpful empty states and onboarding hints
- Confirm destructive actions
- Keyboard shortcuts:
  - Ctrl/Cmd + S: save
  - Ctrl/Cmd + Z: undo
  - Ctrl/Cmd + Shift + Z: redo

## Technical Requirements
- Use CDN libraries only when helpful:
  - SheetJS (xlsx parsing/export)
  - Chart.js (charts)
- Add currency selector and localized number/currency formatting
- Organize code clearly with reusable functions
- Avoid global chaos; keep a single app state object
- Implement robust normalization + type coercion (number/date)
- Map field names using aliases (e.g., amount/value/deal value)
- Ensure formulas are safe for missing/null data

## Suggested File Structure
- `index.html`
- `styles.css`
- `app.js`
- `README.md`
- `vercel.json` (optional for static rewrite settings)

## Design & Responsiveness
- Breakpoints for mobile, tablet, desktop
- On mobile:
  - KPI cards become stacked grid
  - table horizontally scrollable
  - controls collapse gracefully
- Use CSS variables for theme tokens

## Acceptance Criteria
- Works offline after initial load (except external CDN dependencies)
- Loads spreadsheet and displays records in table
- User can add/edit/delete opportunities
- Filters, search, and sorting work together
- Charts update instantly after any data change
- Kanban drag-and-drop updates stage and analytics
- Data persists on refresh
- Exported files contain latest edits
- No console errors in normal flow

## Deliverables
1. Complete source code (HTML/CSS/JS)
2. Clear comments in critical logic sections
3. README with run/deploy instructions for Vercel
4. Short “known limitations” section

## Tone and Quality
- Prioritize clarity, maintainability, and user delight.
- Build practical features that feel polished.
- Avoid overengineering; keep it robust and clean.
