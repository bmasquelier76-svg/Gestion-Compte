-- Mon Budget Zen : table des données (à coller dans Supabase → SQL Editor → New query → Run)
create table if not exists public.budget (
  user_id    uuid primary key references auth.users(id) on delete cascade,
  data       jsonb not null,
  updated_at timestamptz not null default now()
);
alter table public.budget enable row level security;
-- chaque utilisateur ne voit et ne modifie que sa propre ligne
create policy "budget_select_own" on public.budget for select using (auth.uid() = user_id);
create policy "budget_insert_own" on public.budget for insert with check (auth.uid() = user_id);
create policy "budget_update_own" on public.budget for update using (auth.uid() = user_id) with check (auth.uid() = user_id);
