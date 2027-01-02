-- Aplicativo de campo: base de datos completa. Pegar TODO en Supabase > SQL Editor > Run.
-- Sirve para instalar desde cero y para actualizar. Se puede ejecutar otra vez sin perder registros, usuarios ni códigos.
-- Al terminar muestra una tabla. Si dice "clave temporal" o "código nuevo", anótalo: no se vuelve a mostrar.
-- Aquí no va ningún código ni contraseña real.
begin;
create schema if not exists extensions;
create extension if not exists pgcrypto with schema extensions;

-- ===== Tablas =====
create table if not exists public.config (k text primary key, v text not null);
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

-- El esquema "privado" no se publica en la API: nadie llega a él desde internet.
create schema if not exists privado;
create table if not exists privado.usuarios (
  id uuid primary key default gen_random_uuid(),
  usuario text not null unique check (usuario ~ '^[a-z0-9][a-z0-9._-]{2,29}$'),
  nombre text not null check (length(nombre) between 2 and 60),
  clave text not null,                       -- cifrada con bcrypt, nunca en texto
  rol text not null default 'campo' check (rol in ('campo','responsable')),
  activo boolean not null default true,
  debe_cambiar boolean not null default true,
  creado timestamptz not null default now(),
  ultimo_ingreso timestamptz
);
create unique index if not exists usuarios_nombre on privado.usuarios (lower(nombre));
create table if not exists privado.sesiones (
  token text primary key,                    -- huella SHA-256 del token, no el token
  usuario uuid not null references privado.usuarios(id) on delete cascade,
  creada timestamptz not null default now(),
  vista timestamptz not null default now()
);
create index if not exists sesiones_usuario on privado.sesiones (usuario);
create table if not exists privado.limites (k text primary key, desde timestamptz not null, n int not null);
alter table public.registros add column if not exists usuario uuid references privado.usuarios(id) on delete set null;
create index if not exists registros_usuario on public.registros (usuario, aplicado);

alter table public.config enable row level security;
alter table public.registros enable row level security;
alter table public.catalogo enable row level security;
alter table privado.usuarios enable row level security;
alter table privado.sesiones enable row level security;
alter table privado.limites enable row level security;
revoke all on public.config, public.registros, public.catalogo from public, anon, authenticated;
revoke all on schema privado from public, anon, authenticated;
revoke all on all tables in schema privado from public, anon, authenticated;

-- ===== Códigos: se guardan cifrados. Nunca se reemplaza uno que ya existe =====
drop table if exists pg_temp._aviso;
create temp table _aviso (orden int, dato text, valor text) on commit preserve rows;
insert into _aviso select 1, 'AVISO: el código de administrador es corto o es el de ejemplo', 'Cámbialo con pc\cambiar_codigo_admin.ps1'
  from public.config where k = 'codigo_admin' and v not like '$2%' and (length(v) < 20 or v like 'CAMBIAR%');
do $$
declare c text;
begin
  if not exists (select 1 from public.config where k = 'codigo_admin') then
    c := encode(extensions.gen_random_bytes(24), 'hex');
    insert into public.config values ('codigo_admin', c);
    insert into _aviso values (1, 'Código nuevo de administrador (va solo en config.json de la PC)', c);
  end if;
end $$;
update public.config set v = extensions.crypt(v, extensions.gen_salt('bf', 10)) where k in ('codigo_admin','codigo_campo') and v not like '$2%';

-- ===== Funciones internas =====
-- Dirección de internet de quien llama. cf-connecting-ip la pone Cloudflare y el visitante no la puede falsificar.
create or replace function privado.ip() returns text
language plpgsql stable set search_path = '' as $$
declare h jsonb;
begin
  h := nullif(current_setting('request.headers', true), '')::jsonb;
  return left(coalesce(h->>'cf-connecting-ip', trim(split_part(h->>'x-forwarded-for', ',', -1)), 'sin-ip'), 64);
exception when others then return 'sin-ip';
end $$;

-- Suma uno al contador y dice si sigue dentro del límite. Se cuenta ANTES de comprobar la clave,
-- para que muchos intentos a la vez no se salten el límite.
create or replace function privado.contar(p_k text, p_max int, p_seg int) returns boolean
language plpgsql set search_path = '' as $$
declare v int;
begin
  insert into privado.limites as l (k, desde, n) values (p_k, now(), 1)
  on conflict (k) do update set
    n = case when l.desde < now() - make_interval(secs => p_seg) then 1 else l.n + 1 end,
    desde = case when l.desde < now() - make_interval(secs => p_seg) then now() else l.desde end
  returning n into v;
  return v <= p_max;
end $$;
create or replace function privado.descontar(p_k text) returns void
language sql set search_path = '' as $$ update privado.limites set n = greatest(n - 1, 0) where k = p_k $$;

create or replace function privado.clave_temporal() returns text
language sql volatile set search_path = '' as $$
  select string_agg(substr('abcdefghjkmnpqrstuvwxyz23456789', 1 + get_byte(b, i) % 31, 1), '' order by i)
  from (select extensions.gen_random_bytes(12) b) x, generate_series(0, 11) i;
$$;

-- Comprueba un código fijo (PC o, mientras dure el cambio, el código de campo antiguo).
-- Si falla responde 401 sin cancelar la operación, para que el intento quede contado.
create or replace function privado.codigo_ok(p text, p_k text) returns boolean
language plpgsql set search_path = '' as $$
declare k1 text := p_k || ':' || privado.ip(); ok boolean := false;
begin
  if privado.contar(k1, 10, 900) then
    select extensions.crypt(coalesce(p, ''), v) = v into ok from public.config where k = p_k;
  end if;
  if coalesce(ok, false) then perform privado.descontar(k1); return true; end if;
  perform set_config('response.status', '401', true);
  return false;
end $$;

-- Usuario dueño de la sesión. Toda función de la página empieza por aquí.
create or replace function privado.sesion(p_token text, p_rol text default null, p_cambiando boolean default false) returns privado.usuarios
language plpgsql set search_path = '' as $$
declare u privado.usuarios; h text := encode(extensions.digest(coalesce(p_token, ''), 'sha256'), 'hex');
begin
  select x.* into u from privado.sesiones s join privado.usuarios x on x.id = s.usuario
    where s.token = h and s.vista > now() - interval '30 days' and x.activo;
  if u.id is null then raise exception 'sesion vencida' using errcode = 'PT401'; end if;
  if u.debe_cambiar and not p_cambiando then raise exception 'cambia tu clave' using errcode = 'PT403'; end if;
  if p_rol is not null and u.rol <> p_rol then raise exception 'sin permiso' using errcode = 'PT403'; end if;
  if not privado.contar('api:' || u.id, 240, 60) then raise exception 'demasiadas peticiones, espera un minuto' using errcode = 'PT429'; end if;
  update privado.sesiones set vista = now() where token = h and vista < now() - interval '1 hour';
  return u;
end $$;

-- Texto o número suelto de un registro: sin caracteres de control y con largo máximo.
create or replace function privado.valor(p jsonb, p_max int) returns jsonb
language plpgsql immutable set search_path = '' as $$
begin
  if p is null or jsonb_typeof(p) in ('null','number','boolean') then return p; end if;
  if jsonb_typeof(p) <> 'string' then raise exception 'registro con formato no válido'; end if;
  if length(p #>> '{}') > p_max then raise exception 'texto muy largo (máximo % letras)', p_max; end if;
  return to_jsonb(regexp_replace(p #>> '{}', '[\x01-\x09\x0b-\x1f\x7f]', ' ', 'g'));
end $$;

-- Deja pasar solo los tipos de registro y los campos que el aplicativo conoce.
create or replace function privado.limpiar(p jsonb) returns jsonb
language plpgsql stable set search_path = '' as $$
declare r jsonb := '{}'; k text; c jsonb; cs jsonb := '[]'; t text; o jsonb; ms numeric;
begin
  if p is null or jsonb_typeof(p) <> 'object' then raise exception 'registro con formato no válido'; end if;
  if pg_column_size(p) > 20000 then raise exception 'registro muy grande'; end if;
  t := p->>'tipo';
  if t is null or t not in ('cambios','dom_cambios','nuevo_buzon','nuevo_tramo','dom_nuevo') then raise exception 'tipo de registro no válido'; end if;
  foreach k in array array['tipo','objeto','nombre','ini','fin','repetido','uid','denominacion','numero','cuadrante','estadoRed',
      'cotaTapa','cotaFondo','lh','frente','sector','calle','cred','cconexion','tipoConexion','autorCelular'] loop
    if p ? k then r := r || jsonb_build_object(k, privado.valor(p->k, 150)); end if;
  end loop;
  if p ? 'obs' then r := r || jsonb_build_object('obs', privado.valor(p->'obs', 1000)); end if;
  if coalesce(trim(r->>'nombre'), '') = '' then raise exception 'falta el nombre'; end if;
  if coalesce(r->>'objeto', '') <> (case when t like 'dom%' then 'dom' when t = 'nuevo_buzon' then 'buzon' when t = 'nuevo_tramo' then 'tramo'
      when p->>'objeto' in ('tramo','buzon') then p->>'objeto' else '-' end) then raise exception 'tipo de registro no válido'; end if;
  ms := case when jsonb_typeof(p->'creado') = 'number' then (p->>'creado')::numeric end;
  if ms is null or ms < 1700000000000 or ms > extract(epoch from now()) * 1000 + 86400000 then ms := extract(epoch from now()) * 1000; end if;
  r := r || jsonb_build_object('creado', floor(ms)::bigint);
  if t in ('cambios','dom_cambios') then
    if jsonb_typeof(p->'cambios') is distinct from 'array' or jsonb_array_length(p->'cambios') not between 1 and 100 then raise exception 'registro sin cambios'; end if;
    for c in select * from jsonb_array_elements(p->'cambios') loop
      if jsonb_typeof(c) <> 'object' or coalesce(c->>'h', '') not in ('TOPOGRAFIA','MECANICA DE SUELOS','ALCANTARILLADO','DATA BUZONES','DOMICILIARIAS ALCANTARILLADO')
        or coalesce(c->>'c', '') = '' then raise exception 'campo no válido'; end if;
      o := '{}';
      foreach k in array array['h','c','t','d','l','v','antes'] loop
        if c ? k then o := o || jsonb_build_object(k, privado.valor(c->k, 1000)); end if;
      end loop;
      cs := cs || jsonb_build_array(o);
    end loop;
    r := r || jsonb_build_object('cambios', cs);
  end if;
  return r;
end $$;

create or replace function privado.clave_valida(p text, p_usuario text) returns void
language plpgsql immutable set search_path = '' as $$
begin
  if length(coalesce(p, '')) < 8 then raise exception 'La contraseña debe tener al menos 8 caracteres.'; end if;
  if octet_length(p) > 72 then raise exception 'La contraseña es muy larga (máximo 72 caracteres).'; end if;
  if lower(p) = p_usuario or lower(p) in ('12345678','123456789','1234567890','password','contraseña','contrasena','qwertyuiop','alcantarillado') or p ~ '^(.)\1*$' then
    raise exception 'Esa contraseña es muy fácil de adivinar. Elige otra.'; end if;
end $$;

-- ===== Página: entrar y salir =====
create or replace function public.app_entrar(p_usuario text, p_clave text) returns jsonb
language plpgsql security definer set search_path = '' as $$
declare u privado.usuarios; us text := left(lower(trim(coalesce(p_usuario, ''))), 60); i text := privado.ip();
  k_ip text := 'entrar-ip:' || i; k_ui text := 'entrar:' || us || ':' || i; k_u text := 'entrar-usuario:' || us;
  ok boolean; tk text; mal constant text := 'Usuario o contraseña incorrectos.';
begin
  delete from privado.limites where desde < now() - interval '1 day';
  -- por internet, por usuario desde un mismo internet y por usuario en total
  if not privado.contar(k_ip, 40, 900) or not privado.contar(k_ui, 6, 900) or not privado.contar(k_u, 60, 3600) then
    return jsonb_build_object('ok', false, 'error', 'Demasiados intentos. Espera 15 minutos y vuelve a probar.'); end if;
  select * into u from privado.usuarios where usuario = us;
  -- si el usuario no existe se hace el mismo cálculo, para que el tiempo de respuesta no lo delate
  ok := extensions.crypt(left(coalesce(p_clave, ''), 200), coalesce(u.clave, '$2a$10$abcdefghijklmnopqrstuuW1x0vUeKcGmJ6ZJxE0lH3Yd5cQpQ1Wa')) = u.clave;
  if not coalesce(ok, false) or not u.activo then return jsonb_build_object('ok', false, 'error', mal); end if;
  perform privado.descontar(k_ip); perform privado.descontar(k_u);
  delete from privado.limites where k = k_ui;
  delete from privado.sesiones where vista < now() - interval '30 days';
  tk := encode(extensions.gen_random_bytes(32), 'hex');
  insert into privado.sesiones (token, usuario) values (encode(extensions.digest(tk, 'sha256'), 'hex'), u.id);
  update privado.usuarios set ultimo_ingreso = now() where id = u.id;
  return jsonb_build_object('ok', true, 'token', tk, 'usuario', u.usuario, 'nombre', u.nombre, 'rol', u.rol, 'cambiar', u.debe_cambiar);
end $$;

create or replace function public.app_salir(p_token text) returns boolean
language plpgsql security definer set search_path = '' as $$
begin
  delete from privado.sesiones where token = encode(extensions.digest(coalesce(p_token, ''), 'sha256'), 'hex');
  return true;
end $$;

-- Cambia la contraseña y cierra las sesiones abiertas en otros celulares.
create or replace function public.app_cambiar_clave(p_token text, p_actual text, p_nueva text) returns jsonb
language plpgsql security definer set search_path = '' as $$
declare u privado.usuarios := privado.sesion(p_token, null, true); k1 text := 'clave:' || u.id;
begin
  if not privado.contar(k1, 6, 900) then return jsonb_build_object('ok', false, 'error', 'Demasiados intentos. Espera 15 minutos y vuelve a probar.'); end if;
  if extensions.crypt(left(coalesce(p_actual, ''), 200), u.clave) <> u.clave then return jsonb_build_object('ok', false, 'error', 'La contraseña actual no es correcta.'); end if;
  perform privado.clave_valida(p_nueva, u.usuario);
  if p_nueva = p_actual then raise exception 'La contraseña nueva debe ser distinta de la actual.'; end if;
  update privado.usuarios set clave = extensions.crypt(p_nueva, extensions.gen_salt('bf', 10)), debe_cambiar = false where id = u.id;
  delete from privado.sesiones where usuario = u.id and token <> encode(extensions.digest(p_token, 'sha256'), 'hex');
  delete from privado.limites where k = k1;
  return jsonb_build_object('ok', true);
end $$;

-- ===== Página: catálogo y registros =====
create or replace function public.app_catalogo(p_token text) returns jsonb
language plpgsql security definer set search_path = '' as $$
begin
  perform privado.sesion(p_token);
  return (select data from public.catalogo where id = 1);
end $$;

-- El personal de campo ve solo lo suyo; el responsable ve todo.
create or replace function public.app_registros(p_token text) returns jsonb
language plpgsql security definer set search_path = '' as $$
declare u privado.usuarios := privado.sesion(p_token);
begin
  return coalesce((select jsonb_agg(to_jsonb(x) - 'usuario' order by x.creado desc) from (
      (select * from public.registros r where not r.aplicado and (u.rol = 'responsable' or r.usuario = u.id))
      union all
      (select * from public.registros r where r.aplicado and (u.rol = 'responsable' or r.usuario = u.id) order by r.aplicado_en desc nulls last limit 300)) x), '[]'::jsonb);
end $$;

-- Nombre sin tildes, mayúsculas ni espacios de más, para reconocer los registros hechos antes de que hubiera usuarios.
create or replace function privado.nombre_igual(p text) returns text
language sql immutable set search_path = '' as $$
  select translate(regexp_replace(lower(trim(coalesce(p, ''))), '\s+', ' ', 'g'), 'áéíóúüñ', 'aeiouun') $$;
revoke all on function privado.nombre_igual(text) from public, anon, authenticated;

-- Historial completo para descargar, del más antiguo al más nuevo y de 1000 en 1000.
-- Mismo permiso que app_registros: el personal de campo recibe solo lo suyo y el responsable todo.
-- Los registros antiguos (sin usuario) son de quien tenga exactamente ese nombre; el nombre solo lo pone el responsable.
create or replace function public.app_historial(p_token text, p_desde timestamptz default null, p_id text default '') returns jsonb
language plpgsql security definer set search_path = '' as $$
declare u privado.usuarios := privado.sesion(p_token); nm text := privado.nombre_igual(u.nombre);
begin
  return coalesce((select jsonb_agg(jsonb_build_object('id', x.id, 'data', x.data, 'autor', x.autor, 'creado', x.creado, 'aplicado', x.aplicado,
      'conflicto', x.conflicto, 'resultado', x.resultado, 'aplicado_en', x.aplicado_en) order by x.creado, x.id)
    from (select * from public.registros r
      where (u.rol = 'responsable' or r.usuario = u.id or (r.usuario is null and privado.nombre_igual(r.autor) = nm))
        and (p_desde is null or (r.creado, r.id) > (p_desde, coalesce(p_id, '')))
      order by r.creado, r.id limit 1000) x), '[]'::jsonb);
end $$;

create or replace function public.app_guardar(p_token text, p_data jsonb) returns text
language plpgsql security definer set search_path = '' as $$
declare u privado.usuarios := privado.sesion(p_token); d jsonb := privado.limpiar(p_data); nid text;
begin
  -- el mismo registro enviado dos veces (se cortó la señal) se guarda una sola vez
  if d->>'uid' is not null then
    perform pg_advisory_xact_lock(hashtext(d->>'uid'));
    select id into nid from public.registros where usuario = u.id and data->>'uid' = d->>'uid' limit 1;
    if nid is not null then return nid; end if;
  end if;
  if not privado.contar('guardar:' || u.id, 2000, 86400) then raise exception 'demasiados registros hoy' using errcode = 'PT429'; end if;
  insert into public.registros (data, autor, usuario) values (d, u.nombre, u.id) returning id into nid;
  return nid;
end $$;

create or replace function public.app_quitar(p_token text, p_id text) returns boolean
language plpgsql security definer set search_path = '' as $$
declare u privado.usuarios := privado.sesion(p_token);
begin
  delete from public.registros where id = p_id and not aplicado and (usuario = u.id or u.rol = 'responsable');
  return found;
end $$;

-- ===== Usuarios: solo el responsable =====
create or replace function public.usuarios_lista(p_token text) returns jsonb
language plpgsql security definer set search_path = '' as $$
begin
  perform privado.sesion(p_token, 'responsable');
  return (select coalesce(jsonb_agg(jsonb_build_object('id', id, 'usuario', usuario, 'nombre', nombre, 'rol', rol, 'activo', activo, 'pendiente', debe_cambiar, 'ultimo', ultimo_ingreso) order by activo desc, nombre), '[]') from privado.usuarios);
end $$;

create or replace function public.usuarios_crear(p_token text, p_usuario text, p_nombre text, p_rol text) returns jsonb
language plpgsql security definer set search_path = '' as $$
declare us text := lower(trim(coalesce(p_usuario, ''))); nm text := regexp_replace(trim(coalesce(p_nombre, '')), '\s+', ' ', 'g'); c text := privado.clave_temporal();
begin
  perform privado.sesion(p_token, 'responsable');
  if us !~ '^[a-z0-9][a-z0-9._-]{2,29}$' then raise exception 'El usuario lleva de 3 a 30 letras sin tilde, números, punto o guion.'; end if;
  if length(nm) not between 2 and 60 then raise exception 'Escribe el nombre y apellido.'; end if;
  if coalesce(p_rol, '') not in ('campo','responsable') then raise exception 'rol no válido'; end if;
  if exists (select 1 from privado.usuarios where usuario = us) then raise exception 'Ese usuario ya existe.'; end if;
  if exists (select 1 from privado.usuarios where lower(nombre) = lower(nm)) then raise exception 'Ya hay una persona con ese nombre.'; end if;
  insert into privado.usuarios (usuario, nombre, clave, rol) values (us, nm, extensions.crypt(c, extensions.gen_salt('bf', 10)), p_rol);
  return jsonb_build_object('usuario', us, 'clave', c);
end $$;

create or replace function public.usuarios_restablecer(p_token text, p_id uuid) returns jsonb
language plpgsql security definer set search_path = '' as $$
declare u privado.usuarios := privado.sesion(p_token, 'responsable'); c text := privado.clave_temporal(); us text;
begin
  if p_id = u.id then raise exception 'Para tu propia cuenta usa Cambiar contraseña.'; end if;
  update privado.usuarios set clave = extensions.crypt(c, extensions.gen_salt('bf', 10)), debe_cambiar = true where id = p_id returning usuario into us;
  if us is null then raise exception 'No existe ese usuario.'; end if;
  delete from privado.sesiones where usuario = p_id;
  return jsonb_build_object('usuario', us, 'clave', c);
end $$;

create or replace function public.usuarios_activar(p_token text, p_id uuid, p_activo boolean) returns boolean
language plpgsql security definer set search_path = '' as $$
declare u privado.usuarios := privado.sesion(p_token, 'responsable');
begin
  if p_id = u.id then raise exception 'No puedes desactivar tu propia cuenta.'; end if;
  update privado.usuarios set activo = coalesce(p_activo, false) where id = p_id;
  if not found then raise exception 'No existe ese usuario.'; end if;
  if not coalesce(p_activo, false) then delete from privado.sesiones where usuario = p_id; end if;
  return true;
end $$;

-- ===== Programa de la PC (código de administrador) =====
drop function if exists public.admin_pendientes(text);
create function public.admin_pendientes(p_codigo text) returns jsonb
language plpgsql security definer set search_path = '' as $$
begin
  if not privado.codigo_ok(p_codigo, 'codigo_admin') then return jsonb_build_object('message', 'codigo invalido'); end if;
  -- lo que manda el celular va primero, para que no pueda reemplazar el id, el autor ni los intentos
  return coalesce((select jsonb_agg(data || jsonb_build_object('id', id, 'autor', autor, 'intentos', intentos,
      'creado', coalesce(case when jsonb_typeof(data->'creado') = 'number' then data->'creado' end, to_jsonb((extract(epoch from creado) * 1000)::bigint))) order by creado)
    from public.registros where not aplicado), '[]'::jsonb);
end $$;

create or replace function public.admin_marcar(p_codigo text, p_items jsonb) returns int
language plpgsql security definer set search_path = '' as $$
declare it jsonb; n int := 0;
begin
  if not privado.codigo_ok(p_codigo, 'codigo_admin') then return 0; end if;
  for it in select * from jsonb_array_elements(p_items) loop
    update public.registros set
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
language plpgsql security definer set search_path = '' as $$
begin
  if not privado.codigo_ok(p_codigo, 'codigo_admin') then return false; end if;
  insert into public.catalogo (id, data, actualizado) values (1, p_data, now()) on conflict (id) do update set data = excluded.data, actualizado = now();
  return true;
end $$;

create or replace function public.admin_cambiar_codigo(p_codigo text, p_nuevo text) returns boolean
language plpgsql security definer set search_path = '' as $$
begin
  if not privado.codigo_ok(p_codigo, 'codigo_admin') then return false; end if;
  if length(coalesce(p_nuevo, '')) < 32 or octet_length(p_nuevo) > 72 then raise exception 'el código nuevo debe tener entre 32 y 72 caracteres'; end if;
  update public.config set v = extensions.crypt(p_nuevo, extensions.gen_salt('bf', 10)) where k = 'codigo_admin';
  return true;
end $$;

-- ===== Acceso antiguo con código de campo =====
-- Solo se mantiene si ya existía, para que nadie se quede sin entrar mientras se publica la página nueva.
-- Ahora también tiene límite de intentos. Se elimina con supabase_cerrar_acceso_antiguo.sql.
do $do$
begin
if exists (select 1 from public.config where k = 'codigo_campo') then
execute $ex$
create or replace function public.campo_entrar(p_codigo text) returns boolean
language plpgsql security definer set search_path = '' as $$ begin
  if privado.codigo_ok(p_codigo, 'codigo_campo') then return true; end if;
  perform set_config('response.status', '200', true); return false; end $$;
create or replace function public.campo_catalogo(p_codigo text) returns jsonb
language plpgsql security definer set search_path = '' as $$ begin
  if not privado.codigo_ok(p_codigo, 'codigo_campo') then return jsonb_build_object('message', 'codigo invalido'); end if;
  return (select data from public.catalogo where id = 1); end $$;
create or replace function public.campo_registros(p_codigo text) returns jsonb
language plpgsql security definer set search_path = '' as $$ begin
  if not privado.codigo_ok(p_codigo, 'codigo_campo') then return jsonb_build_object('message', 'codigo invalido'); end if;
  return coalesce((select jsonb_agg(to_jsonb(x) - 'usuario' order by x.creado desc) from (
      (select * from public.registros where not aplicado)
      union all
      (select * from public.registros where aplicado order by aplicado_en desc nulls last limit 300)) x), '[]'::jsonb); end $$;
create or replace function public.campo_guardar(p_codigo text, p_data jsonb, p_autor text) returns text
language plpgsql security definer set search_path = '' as $$ declare nid text; begin
  if not privado.codigo_ok(p_codigo, 'codigo_campo') then return 'codigo invalido'; end if;
  if not privado.contar('guardar-ip:' || privado.ip(), 2000, 86400) then raise exception 'demasiados registros hoy' using errcode = 'PT429'; end if;
  insert into public.registros (data, autor) values (privado.limpiar(p_data), left(p_autor, 60)) returning id into nid;
  return nid; end $$;
create or replace function public.campo_quitar(p_codigo text, p_id text, p_autor text) returns boolean
language plpgsql security definer set search_path = '' as $$ begin
  if not privado.codigo_ok(p_codigo, 'codigo_campo') then return false; end if;
  delete from public.registros where id = p_id and not aplicado and usuario is null and autor = p_autor;
  return found; end $$;
$ex$;
end if;
end $do$;
drop function if exists public._codigo_ok(text, text);

-- ===== Permisos: todo cerrado, y se abre solo lo que usan la página y la PC =====
revoke all on all functions in schema privado from public, anon, authenticated;
do $$
declare f record;
begin
  for f in select p.oid::regprocedure s from pg_proc p join pg_namespace n on n.oid = p.pronamespace
           where n.nspname = 'public' and p.proname ~ '^(app|usuarios|admin|campo)_' loop
    execute format('revoke all on function %s from public, authenticated', f.s);
    execute format('grant execute on function %s to anon', f.s);
  end loop;
end $$;

-- ===== Cuenta del responsable =====
-- Solo para el dueño, desde este editor, si olvida su contraseña:  select privado.recuperar('responsable');
create or replace function privado.recuperar(p_usuario text) returns text
language plpgsql set search_path = '' as $$
declare c text := privado.clave_temporal(); i uuid;
begin
  update privado.usuarios set clave = extensions.crypt(c, extensions.gen_salt('bf', 10)), debe_cambiar = true, activo = true where usuario = lower(p_usuario) returning id into i;
  if i is null then raise exception 'No existe ese usuario'; end if;
  delete from privado.sesiones where usuario = i;
  delete from privado.limites where k like 'entrar%';
  return c;
end $$;
revoke all on function privado.recuperar(text) from public, anon, authenticated;
do $$
declare c text := privado.clave_temporal();
begin
  if not exists (select 1 from privado.usuarios where rol = 'responsable') then
    insert into privado.usuarios (usuario, nombre, clave, rol) values ('responsable', 'Responsable de control', extensions.crypt(c, extensions.gen_salt('bf', 10)), 'responsable');
    insert into _aviso values (2, 'Tu usuario', 'responsable'), (3, 'Tu clave temporal (la cambias al entrar)', c);
  end if;
end $$;
insert into _aviso values (9, 'Resultado', 'Base de datos lista');
notify pgrst, 'reload schema';
commit;
select dato, valor from _aviso order by orden;
