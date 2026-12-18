-- Mon Budget Zen : historique automatique sur le serveur
-- À coller UNE fois dans Supabase → SQL Editor → New query → Run.
-- À chaque envoi, l'ancienne version est gardée (au plus une toutes les 10 minutes,
-- et toujours si la nouvelle version est beaucoup plus petite). Les 60 dernières sont conservées.

create table if not exists public.budget_history (
  id         bigserial primary key,
  user_id    uuid not null references auth.users(id) on delete cascade,
  data       jsonb not null,
  saved_at   timestamptz not null,              -- date de cette version
  created_at timestamptz not null default now(),
  taille     integer not null default 0          -- taille en caractères, pour l'affichage
);
create index if not exists budget_history_user on public.budget_history (user_id, id desc);
alter table public.budget_history enable row level security;
drop policy if exists "history_select_own" on public.budget_history;
create policy "history_select_own" on public.budget_history for select using (auth.uid() = user_id);

create or replace function public.budget_keep_history() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if old.data is not null and old.data is distinct from new.data and (
       not exists (select 1 from public.budget_history h
                   where h.user_id = old.user_id and h.created_at > now() - interval '10 minutes')
       or length(new.data::text) < length(old.data::text) / 2) then
    insert into public.budget_history (user_id, data, saved_at, taille)
      values (old.user_id, old.data, old.updated_at, length(old.data::text));
    delete from public.budget_history
      where user_id = old.user_id
        and id not in (select id from public.budget_history where user_id = old.user_id order by id desc limit 60);
  end if;
  return new;
end $$;

drop trigger if exists budget_history_trg on public.budget;
create trigger budget_history_trg before update on public.budget
  for each row execute function public.budget_keep_history();
