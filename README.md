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

## Deploy as a staging website

Import this repository into a separate Vercel project and use the default settings from `vercel.json`. Do not connect this repository to the existing production Vercel project if the intention is to keep production isolated.

## Important: source and database scope

This is a runnable Vite scaffold around the captured deployment HTML. It is **not** a recovery of the original modular source project: the captured deployment asset did not contain the original component tree, source modules, or original dependency manifest. The dashboard logic and styles remain inside `index.html`.

The current HTML contains the Supabase project URL and publishable key directly in its JavaScript. Consequently, a new Vercel deployment will still connect to that configured Supabase project unless the application is deliberately changed to use a separate staging backend. Do not use this staging deployment for test writes while it points at production data.

This repository setup does not change the live production deployment or Supabase database.
