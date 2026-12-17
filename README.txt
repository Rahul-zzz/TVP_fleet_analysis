TVP INCOMING TRIP INTELLIGENCE - CHATBOT UPDATE

Replace these four files in your existing project:
  index.html
  styles.css
  app.js
  server.js

The files retain the existing Excel parsing, dashboard filters, KPI calculations (except the already removed Consigners KPI card), charts, tabs and trip-mode/vehicle detail modals. The chatbot now has a larger UI and safely renders headings, lists and Markdown tables. The server built-in assistant now provides structured vehicle and consigner reports.

LOCAL RUN:
1. Back up your current four files.
2. Copy these four updated files into the same project root, replacing the old versions.
3. Open PowerShell in the project folder.
4. Run: npm.cmd install
5. Run: npm.cmd start
6. Open: http://localhost:3000
7. Hard refresh with Ctrl + Shift + R, upload the Excel report again, and test a vehicle and consigner.

If your existing project already has node_modules installed, npm.cmd install can be skipped.

AI:
The existing Anthropic integration and built-in fallback remain. No API key is needed for built-in vehicle/consigner calculations. Anthropic AI remains enabled only when ANTHROPIC_API_KEY is configured in the server environment.
