-- Elimina el acceso antiguo con código de campo. Pegar en Supabase > SQL Editor > Run
-- cuando la página nueva ya esté publicada y todo el personal tenga su usuario.
begin;
drop function if exists public.campo_entrar(text), public.campo_catalogo(text), public.campo_registros(text),
  public.campo_guardar(text, jsonb, text), public.campo_quitar(text, text, text);
delete from public.config where k = 'codigo_campo';
notify pgrst, 'reload schema';
commit;
select 'Acceso antiguo cerrado' as resultado;
