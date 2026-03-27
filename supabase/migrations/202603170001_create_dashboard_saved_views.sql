create extension if not exists pgcrypto;

create table if not exists public.dashboard_saved_views (
  id uuid primary key default gen_random_uuid(),
  file_name text not null,
  imported_at timestamptz not null default timezone('utc', now()),
  payload jsonb not null,
  created_at timestamptz not null default timezone('utc', now())
);

create index if not exists dashboard_saved_views_created_at_idx
  on public.dashboard_saved_views (created_at desc);

create index if not exists dashboard_saved_views_imported_at_idx
  on public.dashboard_saved_views (imported_at desc);

alter table public.dashboard_saved_views enable row level security;

drop policy if exists "dashboard_saved_views_public_read" on public.dashboard_saved_views;
create policy "dashboard_saved_views_public_read"
  on public.dashboard_saved_views
  for select
  using (true);

drop policy if exists "dashboard_saved_views_public_insert" on public.dashboard_saved_views;
create policy "dashboard_saved_views_public_insert"
  on public.dashboard_saved_views
  for insert
  with check (true);
