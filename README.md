# Dress2Prod Live Dashboard

Development-ready repository scaffold built around the deployed Dress 2 dashboard snapshot.

## Project contents

- `index.html` — deployed dashboard snapshot, including its inline CSS and JavaScript.
- `package.json` — npm scripts and Vite development dependency.
- `vite.config.js` — Vite configuration.
- `vercel.json` — Vercel build and output configuration.
- `.gitignore` — ignores generated and local-only files.

## Run locally

Requires Node.js 18 or newer.

```bash
npm install
npm run dev
```

Open the local URL printed by Vite.

Create a production build:

```bash
npm run build
npm run preview
```

The generated static site is written to `dist/`.

## Backend target and isolation

The current `index.html` is configured to use the separate Supabase project **Dress2 Staging** (project ref: `juprltzbtoozcsjbofqa`, region: Singapore).

The production Supabase project **Dress2 Throughput Time** has a different project ref (`plikepymnxoillnaqfuw`). The production project URL was not found in the repository HTML during the latest audit. The HTML also did not contain a service-role/secret key pattern; it uses the staging project's publishable key.

The staging database is **not empty**. At the time of the audit it contained 102 `dress2_live_entries` rows, 17 `production_lines` rows, and 2 Auth users (one `admin`, one `ie`). Avoid treating it as disposable test data.

The app subscribes to Supabase Realtime changes on `dress2_live_entries` and `production_lines`. Both tables are now enabled in the `supabase_realtime` publication on the **staging project only**. The TV page also retains a 4-second polling fallback. No Realtime publication changes were made to the production project.

## Deploy as a staging website

Import this repository into a separate Vercel project and use the settings from `vercel.json`. Do not connect this repository to the existing production Vercel project if the intention is to keep production isolated. Keep the Vercel project name, domains, and environment variables separate from production.

## Source and test limitations

This is a runnable Vite scaffold around the captured deployment HTML. It is **not** a recovery of the original modular source project: the captured deployment asset did not contain the original component tree, source modules, or original dependency manifest. The dashboard logic and styles remain inside `index.html`.

The Supabase project URL and publishable key are currently hard-coded in the HTML for the staging backend. If the backend target is changed, update and review that configuration deliberately. Never place a Supabase `service_role` or secret key in browser code.

The repository's source configuration and staging backend target have been audited, but a full Vite build, browser-based login test, data-write test, and end-to-end TV verification still need to be run before declaring the staging copy fully tested.

This repository setup and the staging-only Realtime publication changes do not change the live production deployment or production database.
