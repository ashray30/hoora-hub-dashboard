# Hoora HUB — Live Automated Performance Report Dashboard

A **zero-dependency dashboard** connected directly to your **3 live Hoora public Metabase links** — no daily Excel downloads or uploads needed!

## Quick Start (Live Metabase Auto-Fetch)

1. Double-click **`Start Hoora HUB Dashboard.bat`** (uses Node.js built-in modules — no `npm install` needed).
2. Your browser opens **`http://localhost:4173`** and **automatically fetches all 3 Metabase links**:
   - **Card 1:** Detail summary of HUB - Partner Count (`past7days` / `past14days` / `past30days`)
   - **Card 2:** Detail summary of HUB - Modified - ModifiedV1
   - **Card 3:** Off hour logic
3. Pick any date from the top **Report Date** dropdown (or calendar picker) to instantly fetch that date's complete 6-section report, KPIs, and charts.
4. *(Optional)* Manual Excel upload remains available under the collapsible **Manual Excel Upload** section as an offline fallback.

## Deploying Live Online (Netlify)

This folder already includes `netlify.toml` and `netlify/functions/metabase.js` so the exact same `/api/metabase` live auto-fetch works automatically on Netlify (no CORS errors) once deployed via GitHub or Netlify CLI.

*(Note: Drag-and-drop Netlify Drop only uploads static files and skips serverless functions — connect via GitHub or deploy via the Netlify plugin/CLI so `netlify/functions/metabase.js` goes live too!)*
