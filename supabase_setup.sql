-- Control de campo alcantarillado: pegar completo en Supabase > SQL Editor > Run
-- Códigos de acceso (puedes cambiarlos antes de ejecutar):
--   campo  = lo usa el personal de campo en la página
--   admin  = lo usa solo el programa de tu PC (no lo compartas)
create table if not exists public.config (k text primary key, v text not null);
insert into public.config(k,v) values ('codigo_campo','CAMBIAR_CODIGO_CAMPO'),('codigo_admin','CAMBIAR_CODIGO_ADMIN')
  on conflict (k) do update set v = excluded.v;

create table if not exists public.registros (
  id text primary key default replace(gen_random_uuid()::text,'-',''),
  data jsonb not null,
  autor text,
  creado timestamptz not null default now(),
  aplicado boolean not null default false,
  conflicto boolean not null default false,
  resultado text,
  escritos jsonb,
  intentos int not null default 0,
  aplicado_en timestamptz
);
create table if not exists public.catalogo (id int primary key, data jsonb not null, actualizado timestamptz not null default now());

alter table public.config enable row level security;
alter table public.registros enable row level security;
alter table public.catalogo enable row level security;
revoke all on public.config, public.registros, public.catalogo from anon, authenticated;

create or replace function public._codigo_ok(p text, tipo text) returns boolean
language sql security definer set search_path = public stable as $$
  select exists(select 1 from config where (k = 'codigo_admin' or (tipo = 'campo' and k = 'codigo_campo')) and v = p);
$$;

create or replace function public.campo_entrar(p_codigo text) returns boolean
language sql security definer set search_path = public stable as $$ select _codigo_ok(p_codigo,'campo'); $$;

create or replace function public.campo_catalogo(p_codigo text) returns jsonb
language plpgsql security definer set search_path = public stable as $$
begin
  if not _codigo_ok(p_codigo,'campo') then raise exception 'codigo invalido'; end if;
  return (select data from catalogo where id = 1);
end $$;

create or replace function public.campo_registros(p_codigo text) returns jsonb
language plpgsql security definer set search_path = public stable as $$
begin
  if not _codigo_ok(p_codigo,'campo') then raise exception 'codigo invalido'; end if;
  return coalesce((select jsonb_agg(x order by x.creado desc) from (
      (select * from registros where not aplicado)
      union all
      (select * from registros where aplicado order by aplicado_en desc nulls last limit 300)) x), '[]'::jsonb);
end $$;

create or replace function public.campo_guardar(p_codigo text, p_data jsonb, p_autor text) returns text
language plpgsql security definer set search_path = public as $$
declare nid text;
begin
  if not _codigo_ok(p_codigo,'campo') then raise exception 'codigo invalido'; end if;
  if pg_column_size(p_data) > 20000 then raise exception 'registro muy grande'; end if;
  insert into registros(data, autor) values (p_data, left(p_autor,60)) returning id into nid;
  return nid;
end $$;

create or replace function public.campo_quitar(p_codigo text, p_id text, p_autor text) returns boolean
language plpgsql security definer set search_path = public as $$
begin
  if not _codigo_ok(p_codigo,'campo') then raise exception 'codigo invalido'; end if;
  delete from registros where id = p_id and not aplicado and (autor = p_autor or _codigo_ok(p_codigo,'admin'));
  return found;
end $$;

create or replace function public.admin_pendientes(p_codigo text) returns jsonb
language plpgsql security definer set search_path = public stable as $$
begin
  if not exists(select 1 from config where k='codigo_admin' and v=p_codigo) then raise exception 'codigo invalido'; end if;
  return coalesce((select jsonb_agg(jsonb_build_object('id',id,'autor',autor,'creado',(extract(epoch from creado)*1000)::bigint,'intentos',intentos) || data order by creado)
                   from registros where not aplicado), '[]'::jsonb);
end $$;

create or replace function public.admin_marcar(p_codigo text, p_items jsonb) returns int
language plpgsql security definer set search_path = public as $$
declare it jsonb; n int := 0;
begin
  if not exists(select 1 from config where k='codigo_admin' and v=p_codigo) then raise exception 'codigo invalido'; end if;
  for it in select * from jsonb_array_elements(p_items) loop
    update registros set
      aplicado = coalesce((it->>'aplicado')::boolean, aplicado),
      conflicto = coalesce((it->>'conflicto')::boolean, conflicto),
      resultado = it->>'resultado',
      escritos = it->'escritos',
      intentos = coalesce((it->>'intentos')::int, intentos),
      aplicado_en = now()
    where id = it->>'id';
    n := n + 1;
  end loop;
  return n;
end $$;

create or replace function public.admin_catalogo(p_codigo text, p_data jsonb) returns boolean
language plpgsql security definer set search_path = public as $$
begin
  if not exists(select 1 from config where k='codigo_admin' and v=p_codigo) then raise exception 'codigo invalido'; end if;
  insert into catalogo(id,data,actualizado) values (1,p_data,now()) on conflict (id) do update set data = excluded.data, actualizado = now();
  return true;
end $$;

revoke all on function public._codigo_ok(text,text) from public, anon, authenticated;
grant execute on function public.campo_entrar(text), public.campo_catalogo(text), public.campo_registros(text),
  public.campo_guardar(text,jsonb,text), public.campo_quitar(text,text,text),
  public.admin_pendientes(text), public.admin_marcar(text,jsonb), public.admin_catalogo(text,jsonb) to anon;
