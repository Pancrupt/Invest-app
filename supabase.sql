-- Хранилище данных бота (Supabase, проект basen2-bot). Уже применено; файл нужен, чтобы создать такое же в новом проекте.
create schema if not exists bot;
revoke all on schema bot from public, anon, authenticated;
create table bot.state (id text primary key, rev bigint not null default 1, data jsonb not null, updated_at timestamptz not null default now());
create table bot.state_daily (id text not null references bot.state(id) on delete cascade, day date not null, data jsonb not null, primary key (id, day));
alter table bot.state enable row level security;
alter table bot.state_daily enable row level security;

create function public.bot_load(p_key text) returns jsonb language sql security definer set search_path = '' as $$
  select jsonb_build_object('rev', coalesce(max(s.rev), 0), 'data', (array_agg(s.data))[1])
  from bot.state s where length(p_key) = 64 and s.id = encode(sha256(convert_to(p_key, 'UTF8')), 'hex')
$$;

create function public.bot_save(p_key text, p_rev bigint, p_data jsonb) returns bigint language plpgsql security definer set search_path = '' as $$
declare v_id text := encode(sha256(convert_to(p_key, 'UTF8')), 'hex'); v_rev bigint;
begin
  if p_key is null or length(p_key) <> 64 or p_data is null or jsonb_typeof(p_data) <> 'object' or length(p_data::text) > 20000000 then
    raise exception 'bad request';
  end if;
  if p_rev = 0 then
    perform pg_advisory_xact_lock(4242);
    if (select count(*) from bot.state) >= 3 then raise exception 'store is full'; end if;
    insert into bot.state (id, data) values (v_id, p_data) on conflict (id) do nothing returning rev into v_rev;
  else
    update bot.state set data = p_data, rev = rev + 1, updated_at = now() where id = v_id and rev = p_rev returning rev into v_rev;
  end if;
  if v_rev is null then return -1; end if;
  insert into bot.state_daily (id, day, data) values (v_id, current_date, p_data) on conflict (id, day) do nothing;
  delete from bot.state_daily where id = v_id and day < current_date - 14;
  return v_rev;
end $$;
revoke all on function public.bot_load(text), public.bot_save(text, bigint, jsonb) from public, authenticated;
grant execute on function public.bot_load(text), public.bot_save(text, bigint, jsonb) to anon;
