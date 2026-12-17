# Dress2Prod Live Dashboard

Snapshot of the deployed Dress 2 live production dashboard, extracted from the `app.gz` asset served by the active Dress2Prod deployment.

## Contents

- `index.html` — self-contained deployed dashboard HTML, including its inline CSS and JavaScript.

## Important scope note

This repository contains a deployment snapshot, not the original modular development project. The captured deployment asset did not include a source tree, package manifest, or separate component files. The dashboard loads Supabase JS v2 from jsDelivr and connects to the configured Supabase backend at runtime.

This upload does not change the live Vercel deployment or the Supabase database.

## Local use

Open `index.html` in a browser. Runtime access to the configured Supabase project and its authentication/data policies is required for live functionality.
