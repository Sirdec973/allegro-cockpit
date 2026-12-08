-- Allegro · scénarios : à coller dans Supabase > SQL Editor > Run (une seule fois)
create table if not exists public.scenarios (id bigserial primary key, name text not null, by_name text, at timestamptz not null default now(), roles jsonb not null, kpis jsonb not null default '{}'::jsonb);
alter table public.scenarios enable row level security;
revoke all on public.scenarios from anon, authenticated;

create or replace function public.list_scenarios(p_code text) returns jsonb
language plpgsql security definer set search_path = public stable as $$
begin
  if not check_code(p_code) then raise exception 'code invalide'; end if;
  return coalesce((select jsonb_agg(jsonb_build_object('id',id,'name',name,'by',by_name,'at',at,'kpis',kpis) order by at desc) from scenarios), '[]'::jsonb);
end $$;

create or replace function public.save_scenario(p_code text, p_name text, p_by text, p_roles jsonb, p_kpis jsonb) returns bigint
language plpgsql security definer set search_path = public as $$
declare i bigint;
begin
  if not check_code(p_code) then raise exception 'code invalide'; end if;
  if length(p_roles::text) > 600000 then raise exception 'trop gros'; end if;
  insert into scenarios(name, by_name, roles, kpis) values (left(p_name,80), left(p_by,40), p_roles, p_kpis) returning id into i;
  delete from scenarios where id in (select id from scenarios order by at desc offset 100);
  return i;
end $$;

create or replace function public.get_scenario(p_code text, p_id bigint) returns jsonb
language plpgsql security definer set search_path = public stable as $$
begin
  if not check_code(p_code) then raise exception 'code invalide'; end if;
  return (select roles from scenarios where id=p_id);
end $$;

revoke all on function public.list_scenarios(text), public.save_scenario(text,text,text,jsonb,jsonb), public.get_scenario(text,bigint) from public;
grant execute on function public.list_scenarios(text), public.save_scenario(text,text,text,jsonb,jsonb), public.get_scenario(text,bigint) to anon, authenticated;
