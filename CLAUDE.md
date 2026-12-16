# Aplicativo Alcantarillado – contexto para Claude

Responder siempre en español, claro y sin tecnicismos.

## Qué es
Página para el celular (`index.html`, GitHub Pages, rama main) donde el personal de campo registra el avance de tramos y buzones. Los registros van a Supabase (`supabase_setup.sql`) y la tarea de Windows **ControlCampoALC** (`pc/sync_campo.ps1`, cada 5 min) los escribe en el Excel `V. CONTROL REDES ALCANTARILLADO - PASCO.xlsx` con `pc/aplicar_cola.ps1`, y sube el catálogo cuando el Excel cambia.

Hojas: TOPOGRAFIA, MECANICA DE SUELOS, ALCANTARILLADO (clave NOMBRE TRAMO) y DATA BUZONES (clave BZ), encabezados en fila 2. Mapeo campo → columna en `pc/schema.json`.

## Reglas
- Nunca pisar un APROBADO del Excel. Datos ya llenos solo se corrigen si el Excel no cambió desde que la app lo leyó; si no, conflicto.
- APROBADO lleva fecha: la que puso el usuario o la del día (Perú).
- Orden al aplicar: buzones nuevos, tramos nuevos, recalcular, fichas en orden de llegada. Sin filas repetidas.
- No escribir si el Excel tiene cambios sin guardar (sale con código 3 y reintenta).
- Buscar por nombre normalizado, nunca por número de fila.
- Probar cambios de `pc/` primero en simulación (`aplicar_cola.ps1 -Cola cola_prueba.json`, sin `-Aplicar`).
- Secretos: el código de administrador y la clave secret de Supabase nunca van al repo. El SQL del repo usa `CAMBIAR_CODIGO_*`.

El trabajo de ArcMap (shapes BUZON, LINEAS, CACHIMBA, LOTES) es de otro proyecto y del plugin `pasco-gis`.
