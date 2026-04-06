# Enterprise Prompt — Flexible Opportunity Platform with Role-Based Workflow (HTML/CSS/JS + localStorage)

You are a senior product engineer and UX architect.
Build a robust, **fully flexible**, role-based opportunity management app using only **HTML, CSS, JavaScript** (no backend), deployable on **Vercel static hosting**.

## Primary Goal
Transform a spreadsheet-driven analytics app into a role-secured workflow platform with:
- login/authentication,
- super-admin user management,
- submit-for-review opportunity status workflow,
- specialist/manager approval/rejection,
- notifications,
- and all existing analytics features intact.

## Mandatory Roles and Credentials
Implement these roles:
1. `super_admin`
2. `specialist/manager`
3. `technologist`

Seed default super-admin account on first app run:
- Email: `mindbridge.management@mbi.com`
- Password: `mindbridge.management@123`

## Core Functional Requirements

### 1) Authentication Layer
- Add login screen before entering app.
- Use session persistence in localStorage (suitable for static demo app).
- Show current logged-in user (name/email/role) in the top area.
- Add logout functionality.
- Prevent unauthorized app usage until login succeeds.

### 2) Super Admin Capabilities
- Only `super_admin` can create unlimited users.
- User creation form fields:
  - Name
  - Email
  - Password
  - Role (`specialist/manager` or `technologist`)
- Show existing users in an admin table.
- Prevent duplicate email creation.
- Keep super admin account protected from accidental deletion.

### 3) Status Submission Workflow
- `technologist` role should be able to:
  - select an opportunity,
  - propose status/stage change,
  - add optional review note,
  - submit for review.
- Submitted request should **not** directly update final status.
- Create workflow records with status:
  - `pending`
  - `approved`
  - `rejected`

### 4) Specialist/Manager Review Flow
- `specialist/manager` and `super_admin` should have a review queue.
- Queue must display:
  - opportunity/company
  - current status
  - proposed status
  - submitted by
  - submitted date
  - note
- Specialist/Manager actions:
  - Approve → apply status update to opportunity
  - Reject → keep original status; store rejection reason optional

### 5) Notifications
- Add in-app notifications module.
- Trigger notifications for:
  - specialist/managers when new submission arrives,
  - submitter when request is approved/rejected.
- Include read/unread state and timestamp.
- Show unread badge/count in UI.

### 6) Role-Based Permissions
- `super_admin`:
  - full access
  - user management
  - can approve/reject
  - can edit/delete opportunities
- `specialist/manager`:
  - can review approvals
  - can edit opportunities
  - no user creation
- `technologist`:
  - can view analytics and records
  - can submit status update requests
  - cannot directly finalize status changes or manage users

### 7) Flexibility Expectations
- Keep dynamic column mapping from Excel imports.
- Maintain multi-sheet support, compare mode, and forecasting.
- Status/stage lists should adapt to dataset values where possible.
- Workflow should work whether data comes from single sheet or merged sheets.

### 8) Data Model Guidance (localStorage)
Use stable local structures like:
- `users[]`
- `session.currentUserId`
- `reviewRequests[]`
- `notifications[]`
- `opportunities[]` (existing)
- `workbook` + existing analytics state

### 9) UX and Safety
- Show clear success/error toasts.
- Confirm destructive actions.
- Display “Access Denied” style fallback for unauthorized panels.
- Keep interface responsive and mobile-friendly.
- Keep existing analytics and chart behavior unaffected.

### 10) Non-Functional Constraints
- No backend/API.
- Keep logic modular and readable.
- Minimize breaking changes to existing features.
- Ensure no console errors in normal usage.

## Deliverables
1. Updated `index.html`, `styles.css`, `app.js` with auth + workflow features.
2. Updated `README.md` with login credentials and role workflow usage.
3. Validation pass with no errors in modified files.

## Notes
- This static version is for workflow simulation and internal prototyping.
- Passwords in localStorage are not production-grade security.
- Architecture should make future backend migration straightforward.
