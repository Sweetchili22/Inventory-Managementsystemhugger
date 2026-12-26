-- Hugger Inventory: run this once in Supabase → SQL Editor → New query → Run.

create table if not exists items (
  id text primary key,
  name text not null,
  variant text not null default '',
  category text not null,
  location text not null default '',
  quantity numeric not null default 0 check (quantity >= 0),
  unit text not null,
  minimum numeric not null default 0 check (minimum >= 0),
  cost numeric not null default 0 check (cost >= 0)
);

create table if not exists clients (
  id text primary key,
  name text not null,
  type text not null default 'Other',
  status text not null default 'Active',
  contact text not null default '',
  phone text not null default '',
  email text not null default '',
  address text not null default '',
  notes text not null default ''
);

create table if not exists activity (
  id bigint generated always as identity primary key,
  text text not null,
  type text not null,
  at bigint not null
);

-- PIN lock: only signed-in staff (people who entered the PIN) can read or change data.
alter table items enable row level security;
alter table clients enable row level security;
alter table activity enable row level security;

-- Only the staff account (the PIN) may use the data. Any other signed-in user gets nothing,
-- even if sign-ups are ever switched on. The email must match HUGGER_STAFF_EMAIL in
-- supabase-config.js (npm run db:setup fills it in from there).
create or replace function public.is_staff() returns boolean
  language sql stable
  as $$ select coalesce(auth.jwt() ->> 'email', '') = 'staff@hugger.example' $$;
revoke all on function public.is_staff() from public;
grant execute on function public.is_staff() to authenticated, anon;

-- Let the app's publishable key use these tables (newer projects don't grant this automatically).
grant usage on schema public to authenticated;
grant select, insert, update, delete on items, clients, activity to authenticated;
grant usage, select on all sequences in schema public to authenticated;
revoke all on items, clients, activity from anon;

drop policy if exists "staff full access" on items;
drop policy if exists "staff full access" on clients;
drop policy if exists "staff full access" on activity;
drop policy if exists "app full access" on items;
drop policy if exists "app full access" on clients;
drop policy if exists "app full access" on activity;
create policy "app full access" on items for all to authenticated using (public.is_staff()) with check (public.is_staff());
create policy "app full access" on clients for all to authenticated using (public.is_staff()) with check (public.is_staff());
create policy "app full access" on activity for all to authenticated using (public.is_staff()) with check (public.is_staff());

-- Live updates between staff screens (skipped quietly if already set up).
do $$
declare t text;
begin
  foreach t in array array['items', 'clients', 'activity'] loop
    begin
      execute format('alter publication supabase_realtime add table %I', t);
    exception when others then
      raise notice 'Realtime not added for %: %', t, sqlerrm;
    end;
  end loop;
end $$;

-- Starter materials.
insert into items (id, name, variant, category, location, quantity, unit, minimum, cost) values
  ('seed-linen', 'European linen', 'Natural · 180 gsm', 'Fabric', 'Fabric rack · A1', 42, 'm', 12, 450),
  ('seed-cotton', 'Cotton poplin', 'Soft white · 120 gsm', 'Fabric', 'Fabric rack · A2', 28, 'm', 10, 180),
  ('seed-thread', 'All-purpose thread', 'Ivory · No. 120', 'Thread', 'Thread drawer · B1', 8, 'spools', 10, 65),
  ('seed-buttons', 'Horn buttons', 'Warm tortoise · 18 mm', 'Notions', 'Notions cabinet · C3', 64, 'pcs', 24, 12),
  ('seed-interfacing', 'Lightweight interfacing', 'Fusible · White', 'Interfacing', 'Fabric rack · A4', 6, 'm', 8, 120),
  ('seed-zippers', 'Invisible zipper', 'Sand · 22 cm', 'Notions', 'Notions cabinet · C2', 31, 'pcs', 12, 25),
  ('seed-linen-blue', 'Washed linen', 'Dusty blue · 160 gsm', 'Fabric', 'Fabric rack · A3', 19, 'm', 8, 520),
  ('seed-labels', 'Woven care labels', 'Hugger · Natural', 'Packaging', 'Packing shelf · D1', 115, 'pcs', 30, 4)
on conflict (id) do nothing;

-- Total pieces to make for each client (added later; safe to re-run).
alter table clients add column if not exists quantity integer not null default 0 check (quantity >= 0);
alter table clients add column if not exists project_amount numeric not null default 0 check (project_amount >= 0);
alter table clients add column if not exists amount_collected numeric not null default 0 check (amount_collected >= 0);

-- People under each client: measurements, field/course and payment (Cash or GCash).
create table if not exists people (
  id text primary key,
  client_id text not null references clients(id) on delete cascade,
  name text not null,
  course text not null default '',
  size text not null default '',
  quantity integer not null default 1 check (quantity >= 0),
  unit text not null default 'cm',
  measurements jsonb not null default '{}'::jsonb,
  payment_method text not null default 'Cash',
  amount_due numeric not null default 0 check (amount_due >= 0),
  amount_paid numeric not null default 0 check (amount_paid >= 0),
  gcash_ref text not null default '',
  notes text not null default '',
  created_at bigint not null default 0
);
-- Walk-in customers have no client.
alter table people alter column client_id drop not null;
alter table people add column if not exists status text not null default 'Pending';
alter table people add column if not exists receipt_no text not null default '';
-- Walk-in customers' phone number.
alter table people add column if not exists phone text not null default '';
-- Email, for "ready for pick-up" messages.
alter table people add column if not exists email text not null default '';
-- When the customer was told their order is ready (set by the notify-ready function).
alter table people add column if not exists notified_at bigint not null default 0;
alter table people add column if not exists notified_via text not null default '';
create index if not exists people_client_id on people (client_id);

-- Bookings on the overview calendar: fittings, measurements, pick-ups, payment dates.
create table if not exists bookings (
  id text primary key,
  at bigint not null default 0,
  type text not null default 'Other' check (char_length(type) <= 30),
  person_id text,
  title text not null default '' check (char_length(title) <= 120),
  notes text not null default '' check (char_length(notes) <= 140),
  created_at bigint not null default 0
);
create index if not exists bookings_at on bookings (at);
alter table bookings enable row level security;
grant select, insert, update, delete on bookings to authenticated;
revoke all on bookings from anon;
drop policy if exists "app full access" on bookings;
create policy "app full access" on bookings for all to authenticated using (public.is_staff()) with check (public.is_staff());
do $$ begin
  alter publication supabase_realtime add table bookings;
exception when others then raise notice 'Realtime not added for bookings: %', sqlerrm;
end $$;
alter table people enable row level security;
grant select, insert, update, delete on people to authenticated;
revoke all on people from anon;
drop policy if exists "app full access" on people;
create policy "app full access" on people for all to authenticated using (public.is_staff()) with check (public.is_staff());
do $$ begin
  alter publication supabase_realtime add table people;
exception when others then raise notice 'Realtime not added for people: %', sqlerrm;
end $$;

-- Example clients (made up — edit or delete them in the app).
insert into clients (id, name, type, status, contact, phone, email, address, notes) values
  ('client-riverside', 'Riverside General Hospital', 'Hospital', 'Active', 'Ana Cruz, nursing supervisor', '555 0142', 'purchasing@riverside.example', '12 River Rd', 'Scrubs and lab coats, about 120 sets a year'),
  ('client-maple', 'Maple Grove Elementary', 'School', 'Active', 'Mr. Dela Rosa, admin office', '555 0178', 'office@maplegrove.example', '48 Maple Ave', 'Pupil uniforms before each school year'),
  ('client-sunrise', 'Sunrise National High School', 'School', 'Prospect', 'Ms. Reyes, PTA treasurer', '555 0115', 'pta@sunrisehs.example', '3 Sunrise Blvd', 'Quote sent for PE shirts and blouses'),
  ('client-northpoint', 'Northpoint Dental Clinic', 'Clinic', 'Active', 'Dr. Santos', '555 0190', 'hello@northpoint.example', '77 North St', 'Clinic tunics, embroidered logo'),
  ('client-harbor', 'Harbor View Hotel', 'Hotel', 'Inactive', 'Front office manager', '555 0163', 'hr@harborview.example', '1 Pier Rd', 'Housekeeping uniforms, last order 2025'),
  ('client-cityhealth', 'City Health Office', 'Government', 'Active', 'Procurement desk', '555 0101', 'procurement@cityhealth.example', 'City Hall, 2nd floor', 'Barangay health worker vests')
on conflict (id) do nothing;

-- Make the API see the new tables right away.
notify pgrst, 'reload schema';
