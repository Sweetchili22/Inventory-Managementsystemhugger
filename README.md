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

## Website connection
The **Website** page shows orders and quote requests from the public website
(Hugger76 site) in real time, and controls the products the website shows:
prices, ready-made sizes, out-of-stock sizes, photos and show/hide.

- Tables: `web_orders`, `web_products` and the `product-images` storage bucket — created by
  `supabase/website.sql` (run automatically by `npm run db:setup`, or paste it into Supabase → SQL Editor).
- The website can only **add** orders (it can never read them) and **read** visible products.
- **Add to People** copies a website order into People (walk-ins), with measurements and the
  order number as the receipt no.
