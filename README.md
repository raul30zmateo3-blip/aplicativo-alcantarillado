# Aplicativo Alcantarillado

Página web para registrar en campo el avance de redes de alcantarillado (tramos y buzones) desde el celular.
Los registros se guardan en Supabase, protegidos con un código de acceso, y un programa en la PC del responsable
los escribe en el Excel de control con respaldo, simulación y sin pisar lo ya aprobado.

- `index.html`: la página (GitHub Pages).
- `pc/`: programa de la PC (tarea de Windows) que aplica la cola al Excel y sube el catálogo actualizado.
- `supabase_setup.sql`: tablas y funciones de la base de datos.

La página no contiene datos del Excel: el catálogo de tramos y buzones se descarga de Supabase solo con el código de acceso.
