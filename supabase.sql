-- À coller une seule fois dans Supabase > SQL Editor > New query, puis "Run".
create table if not exists public.oltm_data (
  user_id    uuid primary key references auth.users (id) on delete cascade,
  data       jsonb not null,
  updated_at timestamptz not null default now()
);
alter table public.oltm_data enable row level security;
drop policy if exists "lire mes donnees" on public.oltm_data;
drop policy if exists "creer mes donnees" on public.oltm_data;
drop policy if exists "modifier mes donnees" on public.oltm_data;
create policy "lire mes donnees"     on public.oltm_data for select using (auth.uid() = user_id);
create policy "creer mes donnees"    on public.oltm_data for insert with check (auth.uid() = user_id);
create policy "modifier mes donnees" on public.oltm_data for update using (auth.uid() = user_id) with check (auth.uid() = user_id);
