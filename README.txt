TVP Incoming Trip Intelligence - Updated KPI Package

Files included:
- app.js: updated calculations and dashboard logic
- index.html: required TVP Details and Overall Count KPI layout
- styles.css: styling for the two KPI groups and consigner search/filter controls

Installation:
1. Make a backup copy of your current project folder.
2. Open your existing project folder in VS Code.
3. Replace the existing app.js, index.html, and styles.css with the three files in this package.
4. Keep your existing server.js, package.json, and all other project files unchanged.
5. Save all files and run: node --check app.js
6. Start the project using your usual command and upload the ERP Excel report.

TVP Details calculation:
- Includes every parsed report row whose Route Name starts with TVP (case-insensitive).
- Does not filter by trip mode, region, unloading, or empty-region details.
- Cars lifted = sum of Cars.
- Distinct vehicles = unique nonblank Vehicle No. values.
- Incoming trip records = matching rows.
- Average cars/trip = Cars lifted / matching records.
- TVP Details is calculated from the full uploaded sheet and is not changed by dashboard filters.

Overall Count:
- Retains the existing qualifying-route logic and current dashboard-filter behavior.

Consigner chart:
- Clicking a consigner opens only the vehicle summary.
- Includes search by vehicle number or route and a route dropdown filter.
- Trip-level details are not displayed.

Validation:
- app.js passed `node --check` after the changes.
