# Hugger Tailoring '76 — Workroom System

Web-based inventory and order system for a uniform & custom tailoring shop in the Philippines.

- **Sign-in:** 6-digit staff PIN (`index.html`), backed by Supabase Auth
- **Overview:** payments collected, stock levels, latest people, calendar, active clients, charts
- **Inventory, Clients, People, Stock activity** pages
- Per-person measurements, Cash / GCash payments, field or course
- Professional Excel exports per page (with business letterhead and logo)

## Run locally
Open `index.html` with VS Code Live Server (or any static server).

## Database
`npm install`, then `npm run db:setup` creates the Supabase tables and sets the staff PIN.
The database password is asked for at the prompt and is never saved.

## Deploy
`npm run build` copies the site into `dist/` — drag that folder onto Netlify Drop.
