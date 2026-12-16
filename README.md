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

## Working offline
- The app saves its pages, styles, libraries, fonts and logo on each device (`sw.js`), so it opens with no internet. This needs the deployed https site or `localhost`, not a `file://` page.
- Each device must be unlocked online **once**. After that the PIN also works offline: only a salted PBKDF2 hash of the PIN is stored on the device, never the PIN itself.
- With no internet, every change is saved on the device straight away and queued (`hugger-outbox-v1` in localStorage). A banner shows how many changes are waiting.
- When the internet is back, the queued changes are sent in order automatically. If the app was unlocked offline, it first asks for the PIN once.
- If two devices edit the same record while one is offline, the last change saved wins.
- Website orders, payment proofs and product photos still need the internet.

## Automatic "ready for pick-up" SMS and email
When a person or walk-in is set to **Ready** and saved, the app calls the Supabase function `notify-ready` ([supabase/functions/notify-ready/index.ts](supabase/functions/notify-ready/index.ts)).
- It texts the customer from the shop's own phone (SMS Gateway for Android) or through **Semaphore** (Philippine SMS) and emails them through **Brevo**, depending on which contact details are saved.
- Phone numbers and emails are read from the database, and only the staff account can call the function.
- Offline, the message waits in the outbox and sends when the device is back online.
- If sending isn't set up, the app opens a window to send the message from the staff's own SMS or email app.

One-time setup:
1. **Database.** Run `npm run db:setup`. It adds the `email`, `notified_at` and `notified_via` columns.
2. **SMS from the shop's own number** (recommended, free apart from load).
   - Put the shop SIM in an Android phone (Android 5 or newer).
   - Install **SMS Gateway for Android** (sms-gate.app).
   - Open the app, turn on **Cloud server**, and start the service. It creates an account automatically.
   - Copy the **username** and **password** it shows.
   - Keep the phone on, charged, online and loaded. Turn off battery optimisation for the app (see dontkillmyapp.com).
   - Texts come from that phone's number and use its load. Messages wait up to 24 hours if the phone is offline.
   - **Semaphore** is an optional backup, used only if the phone gateway isn't set up.
   **Semaphore** (semaphore.co):
   - Sign up, buy credits, and copy your API key.
   - Optional: request a sender name such as `HUGGER76`. Until it's approved, texts come from Semaphore's default sender.
   - A message costs about ₱0.50 per 160 characters. The default message fits in one.
3. **Brevo** (brevo.com).
   - Sign up for the free plan (300 emails a day).
   - Under *Senders*, add and verify the email address the messages should come from.
   - Under *SMTP & API → API keys*, create a key.
4. **Deploy the function.** In the Supabase dashboard, go to **Edge Functions → Deploy a new function → Via editor**.
   - Name it `notify-ready`, paste the contents of `index.ts`, and deploy.
   - Leave "Verify JWT" on.
5. **Add the keys.** In **Edge Functions → Secrets**, add:
   - `SMSGATE_USERNAME` and `SMSGATE_PASSWORD` (texts from the shop phone), or `SEMAPHORE_API_KEY` (and optionally `SEMAPHORE_SENDER_NAME`)
   - `BREVO_API_KEY`, `BREVO_SENDER_EMAIL` (and optionally `BREVO_SENDER_NAME`)

Keys belong only in Supabase secrets. Never put them in the app files or the chat. If only one service is set up, the function uses that one.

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
