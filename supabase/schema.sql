-- আল মাক্বাম ফার্মেসী — Supabase ডাটাবেস স্কিমা
-- Supabase ড্যাশবোর্ড → SQL Editor-এ পুরোটা পেস্ট করে Run করুন।

-- সব ডেটা একটি টেবিলে: collection = meds / suppliers / purchases / payments / sales / expenses / meta
create table if not exists public.records (
  collection text not null,
  id         text not null,
  data       jsonb not null,
  updated_at timestamptz not null default now(),
  primary key (collection, id)
);

create index if not exists records_collection_idx on public.records (collection);

-- প্রতিবার পরিবর্তনে updated_at হালনাগাদ
create or replace function public.touch_updated_at() returns trigger
language plpgsql as $$ begin new.updated_at = now(); return new; end $$;

drop trigger if exists records_touch on public.records;
create trigger records_touch before update on public.records
for each row execute function public.touch_updated_at();

-- নিরাপত্তা: শুধু লগইন করা ব্যবহারকারী পড়তে ও লিখতে পারবেন
alter table public.records enable row level security;

drop policy if exists "staff read"   on public.records;
drop policy if exists "staff insert" on public.records;
drop policy if exists "staff update" on public.records;
drop policy if exists "staff delete" on public.records;

create policy "staff read"   on public.records for select to authenticated using (true);
create policy "staff insert" on public.records for insert to authenticated with check (true);
create policy "staff update" on public.records for update to authenticated using (true) with check (true);
create policy "staff delete" on public.records for delete to authenticated using (true);

-- রিয়েলটাইম: এক কম্পিউটারে বিক্রি হলে অন্যটিতে সাথে সাথে দেখাবে
alter table public.records replica identity full;
do $$ begin
  alter publication supabase_realtime add table public.records;
exception when duplicate_object then null; end $$;
