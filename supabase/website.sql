-- =====================================================================
-- Hugger Tailoring '76 — WEBSITE CONNECTION
-- Run once in Supabase → SQL Editor → New query → paste → Run.
-- Safe to run again.
--
--   web_orders   : orders and quote requests sent from the public website.
--                  The website can ONLY ADD rows (it can never read them back).
--                  Staff (PIN sign-in) can read and manage them.
--   web_products : the website catalogue. The website reads visible products;
--                  only staff can add / edit / hide them.
--   product-images storage bucket: product photos uploaded by staff.
-- =====================================================================

create table if not exists web_orders (
  id text primary key check (char_length(id) between 6 and 40),
  kind text not null default 'order' check (kind in ('order', 'quote')),
  status text not null default 'New',
  name text not null check (char_length(name) between 1 and 120),
  phone text not null default '' check (char_length(phone) <= 40),
  email text not null default '' check (char_length(email) <= 160),
  org text not null default '' check (char_length(org) <= 160),
  sector text not null default '' check (char_length(sector) <= 60),
  delivery text not null default 'pickup' check (delivery in ('pickup', 'delivery')),
  address text not null default '' check (char_length(address) <= 400),
  payment text not null default '' check (char_length(payment) <= 20),
  items jsonb not null default '[]'::jsonb check (jsonb_typeof(items) = 'array' and jsonb_array_length(items) <= 50),
  subtotal numeric not null default 0 check (subtotal >= 0),
  delivery_fee numeric check (delivery_fee >= 0),
  total numeric not null default 0 check (total >= 0),
  has_quote boolean not null default false,
  needed_by text not null default '' check (char_length(needed_by) <= 20),
  message text not null default '' check (char_length(message) <= 4000),
  -- staff-only fields
  payment_status text not null default 'Unpaid',
  amount_paid numeric not null default 0 check (amount_paid >= 0),
  final_total numeric check (final_total >= 0),
  admin_notes text not null default '',
  person_id text not null default '',
  created_at bigint not null
);
create index if not exists web_orders_created on web_orders (created_at desc);

alter table web_orders enable row level security;
grant usage on schema public to anon, authenticated;
revoke all on web_orders from anon;
grant insert on web_orders to anon;
grant select, insert, update, delete on web_orders to authenticated;
drop policy if exists "website can send orders" on web_orders;
drop policy if exists "staff full access" on web_orders;
-- Visitors can only create brand-new orders; they can't set staff fields.
create policy "website can send orders" on web_orders for insert to anon
  with check (status = 'New' and payment_status = 'Unpaid' and amount_paid = 0
              and final_total is null and admin_notes = '' and person_id = '');
create policy "staff full access" on web_orders for all to authenticated using (public.is_staff()) with check (public.is_staff());

create table if not exists web_products (
  id text primary key,
  collection text not null check (collection in ('uniforms', 'custom')),
  category text not null,
  name text not null,
  price numeric not null default 0 check (price >= 0),
  unit text not null default '',
  note text not null default '',
  image text not null default '',
  sizes jsonb,                                   -- null = website default sizes; [] = custom-made only
  sold_out jsonb not null default '[]'::jsonb,
  custom boolean not null default true,          -- also offer custom-made
  measure text not null default 'full',          -- top | bottom | full | dress | none
  visible boolean not null default true,         -- shown on the website
  featured integer not null default 0,           -- order on the website (lower first)
  gallery jsonb not null default '[]'::jsonb,    -- extra photos
  created_at bigint not null default 0
);
alter table web_products add column if not exists gallery jsonb not null default '[]'::jsonb;

alter table web_products enable row level security;
revoke all on web_products from anon;
grant select on web_products to anon;
grant select, insert, update, delete on web_products to authenticated;
drop policy if exists "website reads visible products" on web_products;
drop policy if exists "staff full access" on web_products;
create policy "website reads visible products" on web_products for select to anon using (visible);
create policy "staff full access" on web_products for all to authenticated using (public.is_staff()) with check (public.is_staff());

-- Live updates in the management system.
do $$
declare t text;
begin
  foreach t in array array['web_orders', 'web_products'] loop
    begin
      execute format('alter publication supabase_realtime add table %I', t);
    exception when others then
      raise notice 'Realtime not added for %: %', t, sqlerrm;
    end;
  end loop;
end $$;

-- Product photos: public to view, only staff can upload or delete.
insert into storage.buckets (id, name, public) values ('product-images', 'product-images', true)
  on conflict (id) do update set public = true;
drop policy if exists "staff upload product images" on storage.objects;
drop policy if exists "staff update product images" on storage.objects;
drop policy if exists "staff delete product images" on storage.objects;
create policy "staff upload product images" on storage.objects for insert to authenticated with check (bucket_id = 'product-images' and public.is_staff());
create policy "staff update product images" on storage.objects for update to authenticated using (bucket_id = 'product-images' and public.is_staff());
create policy "staff delete product images" on storage.objects for delete to authenticated using (bucket_id = 'product-images' and public.is_staff());

-- Starting catalogue (copied from the website). Edit it in the management system → Website → Products.
insert into web_products (id, collection, category, name, price, unit, note, image, sizes, sold_out, custom, measure, visible, featured, created_at) values
  ('s1', 'uniforms', 'School', 'Polo & Blouse School Uniform', 0, '', 'Embroidered school logo', 'school-polo-blouse.jpg', null, '[]'::jsonb, true, 'top', true, 1, 1790812800000),
  ('s2', 'uniforms', 'School', 'Skirts, Pants & Shorts', 0, '', 'Pleated or straight cut', 'school-bottoms.jpg', null, '[]'::jsonb, true, 'bottom', true, 6, 1789171200000),
  ('s3', 'uniforms', 'School', 'PE Shirts & Jogging Pants', 0, '', 'Printed or embroidered', 'school-pe.jpg', null, '[]'::jsonb, true, 'full', true, 11, 1787184000000),
  ('s4', 'uniforms', 'School', 'Faculty & Staff Uniforms', 0, '', 'Blazers, vests, polos', 'school-faculty.jpg', null, '[]'::jsonb, true, 'top', true, 14, 1782950400000),
  ('h1', 'uniforms', 'Medical', 'Scrub Suits', 0, '', 'Hospital colour coding', 'medical-scrubs.jpg', null, '[]'::jsonb, true, 'full', true, 2, 1791763200000),
  ('h2', 'uniforms', 'Medical', 'Doctor''s Lab Coats', 0, '', 'Name & department embroidery', 'medical-labcoat.jpg', null, '[]'::jsonb, true, 'top', true, 7, 1789689600000),
  ('h3', 'uniforms', 'Medical', 'Nurse Uniforms', 0, '', 'Dress or tunic & pants', 'medical-nurse.jpg', null, '[]'::jsonb, true, 'full', true, 12, 1785888000000),
  ('c1', 'uniforms', 'Corporate', 'Office Blazers & Vests', 0, '', 'Men''s & women''s cuts', 'corporate-blazer.jpg', null, '[]'::jsonb, true, 'top', true, 3, 1792454400000),
  ('c2', 'uniforms', 'Corporate', 'Corporate Polo & Blouses', 0, '', 'Company logo embroidery', 'corporate-polo.jpg', null, '[]'::jsonb, true, 'top', true, 8, 1790294400000),
  ('c3', 'uniforms', 'Corporate', 'Bank & Front-Desk Sets', 0, '', 'Coordinated full sets', 'corporate-frontdesk.jpg', null, '[]'::jsonb, true, 'full', true, 13, 1781395200000),
  ('r1', 'uniforms', 'Hospitality', 'Chef Coats & Aprons', 0, '', 'Heat-resistant fabrics', 'hospitality-chef.jpg', null, '[]'::jsonb, true, 'top', true, 4, 1793577600000),
  ('r2', 'uniforms', 'Hospitality', 'Hotel & Restaurant Staff', 0, '', 'Waitstaff, housekeeping, front office', 'hospitality-staff.jpg', null, '[]'::jsonb, true, 'full', true, 9, 1787875200000),
  ('i1', 'uniforms', 'Industrial', 'Work Shirts & Coveralls', 0, '', 'Reflective tape options', 'industrial-coverall.jpg', null, '[]'::jsonb, true, 'full', true, 5, 1793318400000),
  ('i2', 'uniforms', 'Industrial', 'Security Guard Uniforms', 0, '', 'Patches & badges sewn on', 'industrial-security.jpg', null, '[]'::jsonb, true, 'full', true, 10, 1784419200000),
  ('b1', 'custom', 'Barong', 'Piña Barong Tagalog', 14500, '', '', 'custom-barong-pina.jpg', null, '["2XL"]'::jsonb, true, 'top', true, 1, 1789171200000),
  ('b2', 'custom', 'Barong', 'Jusi Barong, Hand-Embroidered', 9800, '', '', 'custom-barong-jusi.jpg', null, '[]'::jsonb, true, 'top', true, 2, 1787184000000),
  ('b3', 'custom', 'Barong', 'Linen Polo Barong', 4200, '', '', 'custom-polo-barong.jpg', null, '[]'::jsonb, true, 'top', true, 4, 1793577600000),
  ('f1', 'custom', 'Filipiniana', 'Modern Filipiniana Top', 6800, '', '', 'custom-filipiniana.jpg', null, '[]'::jsonb, true, 'top', true, 3, 1791158400000),
  ('f2', 'custom', 'Filipiniana', 'Butterfly-Sleeve Terno Dress', 16500, '', '', 'custom-terno.jpg', null, '[]'::jsonb, true, 'dress', true, 6, 1786406400000),
  ('t1', 'custom', 'Suits', 'Classic Suit', 18500, '', '', 'custom-suit.jpg', '[]'::jsonb, '[]'::jsonb, true, 'full', true, 5, 1790812800000),
  ('t2', 'custom', 'Suits', 'Wedding Entourage Sets', 0, '', '', 'custom-entourage.jpg', '[]'::jsonb, '[]'::jsonb, true, 'full', true, 7, 1778371200000)
on conflict (id) do nothing;

-- Alterations is no longer offered on the website.
delete from public.web_products where id = 't3';

-- Men & Women pieces are sold in sizes only.
update public.web_products set name = 'Classic Suit' where id = 't1' and name = 'Made-to-Measure Suit';

notify pgrst, 'reload schema';

-- =====================================================================
-- PAYMENT PROOFS — reference numbers and receipt photos sent from the website
--   web_payments    : the website can only ADD rows; staff read/manage them.
--   payment-proofs  : PRIVATE storage bucket. The website can upload a photo
--                     but can never list or view photos; only staff can.
-- =====================================================================
create table if not exists web_payments (
  id text primary key check (char_length(id) between 6 and 40),
  order_id text not null check (char_length(order_id) between 3 and 40),
  method text not null default '' check (char_length(method) <= 20),
  reference text not null default '' check (char_length(reference) <= 60),
  proof_path text not null default '' check (char_length(proof_path) <= 200),
  note text not null default '' check (char_length(note) <= 300),
  checked boolean not null default false,          -- staff ticked it as verified
  created_at bigint not null
);
create index if not exists web_payments_order on web_payments (order_id);

alter table web_payments enable row level security;
revoke all on web_payments from anon;
grant insert on web_payments to anon;
grant select, insert, update, delete on web_payments to authenticated;
drop policy if exists "website can send payment proof" on web_payments;
drop policy if exists "staff full access" on web_payments;
create policy "website can send payment proof" on web_payments for insert to anon
  with check (checked = false and (reference <> '' or proof_path <> ''));
create policy "staff full access" on web_payments for all to authenticated using (public.is_staff()) with check (public.is_staff());

do $$ begin
  alter publication supabase_realtime add table web_payments;
exception when others then raise notice 'Realtime not added for web_payments: %', sqlerrm;
end $$;

insert into storage.buckets (id, name, public, file_size_limit, allowed_mime_types)
  values ('payment-proofs', 'payment-proofs', false, 5242880,
          array['image/jpeg', 'image/png', 'image/webp', 'image/heic', 'image/heif', 'image/gif'])
  on conflict (id) do update set public = false, file_size_limit = 5242880,
    allowed_mime_types = array['image/jpeg', 'image/png', 'image/webp', 'image/heic', 'image/heif', 'image/gif'];
drop policy if exists "website uploads payment proofs" on storage.objects;
drop policy if exists "staff read payment proofs" on storage.objects;
drop policy if exists "staff delete payment proofs" on storage.objects;
create policy "website uploads payment proofs" on storage.objects for insert to anon, authenticated
  with check (bucket_id = 'payment-proofs');
create policy "staff read payment proofs" on storage.objects for select to authenticated using (bucket_id = 'payment-proofs' and public.is_staff());
create policy "staff delete payment proofs" on storage.objects for delete to authenticated using (bucket_id = 'payment-proofs' and public.is_staff());

notify pgrst, 'reload schema';
