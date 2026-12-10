-- আল মাক্বাম ফার্মেসী — Supabase ডাটাবেস স্কিমা (সংস্করণ ২)
-- Supabase ড্যাশবোর্ড → SQL Editor-এ পুরোটা পেস্ট করে Run করুন। আবার চালালেও সমস্যা নেই।

-- সব ডেটা একটি টেবিলে। collection-এর মান:
-- meds, suppliers, purchases, payments, sales, returns, customers, custpays,
-- expenses, cashdays, staff, meta
create table if not exists public.records (
  collection text not null,
  id         text not null,
  data       jsonb not null,
  updated_at timestamptz not null default now(),
  primary key (collection, id)
);
create index if not exists records_collection_idx on public.records (collection);

create or replace function public.touch_updated_at() returns trigger
language plpgsql as $$ begin new.updated_at = now(); return new; end $$;
drop trigger if exists records_touch on public.records;
create trigger records_touch before update on public.records
for each row execute function public.touch_updated_at();

-- ভূমিকা: collection = 'staff', id = ইমেইল (ছোট হাতে), data->>'role' = 'manager' বা 'seller'
-- কোনো staff সারি না থাকলে লগইন করা সবাই ম্যানেজার (প্রথমবার সেটআপের জন্য)।
create or replace function public.my_role() returns text
language sql stable security definer set search_path = public as $$
  select case
    when not exists (select 1 from records where collection = 'staff') then 'manager'
    else coalesce((select data->>'role' from records
                   where collection = 'staff' and id = lower(auth.jwt()->>'email')), 'none')
  end
$$;

alter table public.records enable row level security;

drop policy if exists "staff read"   on public.records;
drop policy if exists "staff insert" on public.records;
drop policy if exists "staff update" on public.records;
drop policy if exists "staff delete" on public.records;

-- পড়া: তালিকাভুক্ত যেকোনো কর্মী
create policy "staff read" on public.records for select to authenticated
  using (public.my_role() in ('manager','seller'));

-- লেখা: বিক্রয়কর্মী শুধু বিক্রয়-সংশ্লিষ্ট তথ্য; বাকি সব ম্যানেজার
create policy "staff insert" on public.records for insert to authenticated
  with check (public.my_role() = 'manager'
    or (public.my_role() = 'seller' and collection in ('meds','sales','returns','customers','custpays','cashdays')));

create policy "staff update" on public.records for update to authenticated
  using (public.my_role() = 'manager'
    or (public.my_role() = 'seller' and collection in ('meds','sales','returns','customers','custpays','cashdays')))
  with check (public.my_role() = 'manager'
    or (public.my_role() = 'seller' and collection in ('meds','sales','returns','customers','custpays','cashdays')));

-- মোছা: শুধু ম্যানেজার
create policy "staff delete" on public.records for delete to authenticated
  using (public.my_role() = 'manager');

-- রিয়েলটাইম: এক কম্পিউটারে বিক্রি হলে অন্যটিতে সাথে সাথে দেখাবে
alter table public.records replica identity full;
do $$ begin
  alter publication supabase_realtime add table public.records;
exception when duplicate_object then null; end $$;
