# Simpliaxis Dashboard

A browser-based live dashboard for tracking leads, payments, campaigns and sales-team performance. It reads published Google Sheets (CSV) and runs entirely in the browser: open `index.html` from any web host.

## Files

| File | Purpose |
|---|---|
| `index.html` | The whole application: Home page, login, dashboard, reports, settings |
| `help.html` | Help Center (opens in a new tab from the Home page **Help** link) |
| `about.html` | About page (opens from the Home page **About** link) |
| `firebase-config.js`, `firebase-db.js` | Firebase connection and helpers, loaded by `index.html` |

Keep these files in the same folder. The Help link needs `help.html` beside `index.html`.

## Running it

1. Upload the files above to any static web host (or serve the folder locally, e.g. `python3 -m http.server`).
2. Open `index.html`. Visitors see the Home page; **Login** opens the sign-in screen.
3. Use `index.html#login` to link straight to the login screen.

Use a secure (`https://` or `localhost`) address; sign-in relies on browser crypto features that need it.

## Home page

- Navigation: **Home | About | Help | Login**.
- Preview cards show live **Total Leads**, **Conversions** and **Total Payments**, worked out with the same functions as the main dashboard (current month, plus any saved filters). If the sheet can't be reached they show "—" and "Live data unavailable". They refresh every 60 seconds while the Home page is open.
- The "Performance Overview" bars on the preview card are decorative, not live data.
- Background: choose one of four backgrounds in **Settings → Home Page Background** (Apply, Reset to Default, Cancel, with a live preview). The choice is saved in that browser only and affects only the Home page.

## Dashboard modules

Dashboard, Analytics, Data Table, Yearly Graph, Comparison, Marketing, CPC Report, Meta Report, Sales vs Target, Premium & Elite Plan, Refund Dashboard, Target Management, Insights, Upload, Saved Files, Reports, Updates, User Management, Settings and Help. Which ones a user sees depends on their role and per-user permissions.

### CPC and Meta reports

CPC and Meta are separate: each uses its own CSV and never mixes data.

- **KPI Summary (CPC):** Valid Leads (every lead whose Lead Stage is not Invalid or Junk), Chat/Direct Closed, Sales Team Closed, Invalid/Junk, Records (all lead rows, including Invalid/Junk) and Deal Value (All Leads).
- **KPI Summary (Meta):** Valid Leads, Sales Team Closed (Status = Paid), Invalid/Junk, plus any other numeric columns in the sheet.
- **Breakdown:** grouped table with a searchable multi-select filter (Search, Select All, Clear, Apply, Reset Filters).
- **Lead Records:** paged table with a **Filters** panel (pick a column, search values, multi-select, Apply, Reset).

## Keyboard shortcuts

Press **Shift + ?** inside the dashboard for the full list. Shortcuts pause while you type in a field. On Mac, ⌘ works in place of Ctrl.

| Shortcut | Action |
|---|---|
| Shift + ? | Open Keyboard Shortcuts |
| Esc | Close popup |
| Ctrl + K | Open dashboard search |
| Ctrl + H | Go to Home (top of the main dashboard) |
| Ctrl + D | Go to Main Dashboard |
| Ctrl + R | Refresh dashboard data |
| Alt + 1 to 5 | CPC Report, Meta Report, Sales vs Target, Insights, Yearly Graph |
| Ctrl + Shift + F | Open dashboard filters |
| R / F / D | Refresh data / focus search / switch light-dark theme |

## Data and performance

- Data comes from published Google Sheets CSV links set in `index.html` and in Settings. Changing a link only requires editing that setting; the app has no build step.
- The last data is cached in the browser (IndexedDB) and shown immediately while fresh data loads ("Saved copy — refreshing…").
- An unchanged sheet is not re-parsed or re-rendered on refresh. Auto-refresh and **Manual Refresh** don't overlap.
- Dashboard charts, Analytics and the Data Table render only when their page is opened.
- Firebase and the export libraries (Excel, PDF, image) load without blocking the page.

## What is stored in the browser

`localStorage` keys include `pulse_session` (sign-in), `pulse_filters` (saved filters), `pulse_sheet_url` (custom data link) and `pulse_home_bg` (Home background). Clearing site data resets them.

## Troubleshooting

- **Numbers look too low:** a filter or month selection may be active. Choose Clear and check the month selector.
- **Data looks old:** use Manual Refresh (Ctrl + R) and check the last-updated time in the sidebar.
- **"Google Sheets is temporarily blocking this request":** the dashboard retries automatically. Wait a minute, then refresh.
- **Help link shows "not found":** `help.html` is missing from the folder.
- **Cannot sign in:** try Email OTP or Forgot Password; otherwise ask an administrator.

## Notes for maintainers

- All the logic lives in `index.html`. Make changes in small, targeted edits and keep the CPC and Meta code paths separate.
- Total Leads, Total Payments and Conversion Rate on the Home page call the dashboard's own `computeKPIs`, so a change to those formulas shows up in both places.
- The Home page KPI cards load before sign-in, so anyone who opens the page can see those three totals.
