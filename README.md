# Aplicativo Alcantarillado

Página web para registrar en campo el avance de redes de alcantarillado (tramos y buzones) y de conexiones domiciliarias (por lote) desde el celular.
Cada persona entra con su usuario y contraseña. Los registros se guardan en Supabase y un programa en la PC del responsable
los escribe en su Excel de control (redes o domiciliarias) con respaldo, simulación y sin pisar lo ya aprobado.

- `index.html`, `app.js`, `estilo.css`, `fuentes/`: la página (GitHub Pages).
- `sw.js`, `manifest.webmanifest`, `icono-*.png`: permiten abrir la página sin internet e instalarla en el celular.
- `pc/`: programa de la PC (tarea de Windows) que aplica la cola al Excel y sube el catálogo actualizado.
- `supabase_setup.sql`: tablas y funciones de la base de datos. Se puede ejecutar otra vez sin perder datos.
- `supabase_cerrar_acceso_antiguo.sql`: quita el acceso anterior con código de campo.

La página no contiene datos del Excel: el catálogo de tramos y buzones se descarga de Supabase solo después de ingresar.

## Sin internet

Después de entrar una vez con señal, la página, el catálogo y la última cola quedan guardados en el celular.
Cada registro se guarda primero en el celular y se envía al haber señal con la página abierta. Lleva un identificador (`uid`)
para no enviarlo dos veces si la conexión se corta a mitad del envío.

## Dos Excel a la vez

Cada registro va a su propio Excel: tramos y buzones con `pc/aplicar_cola.ps1`, domiciliarias con `pc/aplicar_domiciliarias.ps1`
(hoja DOMICILIARIAS ALCANTARILLADO, campos en `pc/schema_dom.json`). Si uno está ocupado o falla, el otro se llena igual.
Las domiciliarias se buscan por lote; si un lote tiene dos conexiones, también por su tramo.
La opción "Domiciliaria" aparece en la página cuando la PC sube por primera vez los lotes.
Si el Excel de domiciliarias está en otra ruta, se indica en `config.json` con `excel_dom`.

## Terreno, excavación y cama

En la ficha del tramo se elige el terreno (rocoso, normal o ambos). La excavación total es la longitud inclinada menos 1.60 m
y es la suma de rocoso y normal: con ambos se escribe uno y el otro sale por diferencia. Cama: 0.15 rocoso, 0.10 normal, 0.125 ambos.
Altura de excavación: altura de topografía (promedio de los dos buzones) más la cama. Las alturas escritas a mano en el Excel se conservan.
`TERRENO` no es una columna del Excel: `aplicar_cola.ps1` lo convierte en TIPO DE SUELO, LONG EXCA, CAMA DE ARENA y alturas
(1 = rocoso, 2 = normal), con las mismas fórmulas de las filas llenadas a mano.

## Historial

En la pestaña Cola, "Descargar en Excel" baja todos los registros desde el primer día: el personal de campo los suyos y el responsable los de todos.
El permiso lo aplica la base de datos (`app_historial`). Los registros hechos antes de que hubiera usuarios se reconocen por el nombre:
si no es igual al del usuario, solo los descarga el responsable. Un registro que se quitó de la cola no queda en el historial.

## Seguridad

- El personal de campo ve y quita solo sus registros; el responsable ve todo y crea usuarios en la pestaña Usuarios. Lo comprueba la base de datos, no la página.
- Contraseñas y códigos se guardan cifrados (bcrypt). En el celular solo queda un pase que vence a los 30 días sin uso.
- Hay límite de intentos de ingreso y de peticiones. Las tablas están cerradas: solo se llega a los datos por las funciones de `supabase_setup.sql`.
- La clave *publishable* de `app.js` es pública por diseño. Nunca subir la clave *secret* de Supabase, el código de administrador ni `config.json`.
- La PC valida cada registro contra `schema.json` y `schema_dom.json`, y escribe como texto lo que parezca una fórmula.

## Al cambiar la página

- Si cambia `app.js` o `estilo.css`, subir el número `?v=` en `index.html`; si no, los celulares siguen con la versión guardada.
- `index.html` tiene una política (Content-Security-Policy) que bloquea código, estilos y eventos escritos dentro del HTML y cualquier servidor que no sea el de la base de datos.
- Todo dato que se muestre con `innerHTML` pasa antes por `esc()`.
