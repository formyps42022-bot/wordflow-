create table if not exists public.wordflow_state (
 user_id uuid primary key references auth.users(id) on delete cascade,
 data jsonb not null check (jsonb_typeof(data) = 'object'),
 revision bigint not null default 1 check (revision > 0)
);
alter table public.wordflow_state enable row level security;
revoke all on public.wordflow_state from anon;
grant select,insert,update on public.wordflow_state to authenticated;
create policy "read own state" on public.wordflow_state for select to authenticated using ((select auth.uid())=user_id);
create policy "insert own state" on public.wordflow_state for insert to authenticated with check ((select auth.uid())=user_id);
create policy "update own state" on public.wordflow_state for update to authenticated using ((select auth.uid())=user_id) with check ((select auth.uid())=user_id);
